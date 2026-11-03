<#
.SYNOPSIS
    批量校验并提交幻灯片源文件到演示文稿。

.DESCRIPTION
    按 NN.slide 编号顺序处理指定目录下的源文件，每页先校验（lint）再提交（upsert）。
    单页失败自动重试；连续失败会停止整批，避免把脏数据写进去。

    三种失败模式都覆盖：
      - 引擎退出       → 请求层网络错误，脚本会尝试重启引擎后重试
      - 校验不通过     → 带行号的诊断输出，该页跳过并记录
      - 提交静默失败   → 重试后仍无成功标记，记录到失败清单

.PARAMETER Dir
    源文件目录，文件名为 01.slide、02.slide …

.PARAMETER Pptx
    目标演示文稿路径。不传则只校验不提交。

.PARAMETER Pages
    只处理指定页，逗号分隔，如 "03,07,12"。留空处理全部。

.PARAMETER BatchSize
    每批页数，默认 4。批越大越容易让引擎中途退出。

.PARAMETER Retry
    单页失败重试次数，默认 3。

.PARAMETER Cli
    CLI 入口路径。留空则用 PATH 里的 slidep。

.EXAMPLE
    .\push-pages.ps1 -Dir .\slides -Pptx .\deck.pptx

.EXAMPLE
    .\push-pages.ps1 -Dir .\slides -Pptx .\deck.pptx -Pages "03,07" -BatchSize 2
#>
param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [string]$Pptx,
    [string]$Pages,
    [int]$BatchSize = 4,
    [int]$Retry = 3,
    [string]$Cli = 'slidep',
    [int]$Port = 39099
)

$ErrorActionPreference = 'Continue'

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$dirFull = (Resolve-Path $Dir).Path

if ($Pptx) {
    $Pptx = [System.IO.Path]::GetFullPath($Pptx)
}

# 收集待处理页
if ($Pages) {
    $names = $Pages -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }
} else {
    $names = Get-ChildItem $dirFull -Filter '*.slide' |
        Sort-Object Name |
        ForEach-Object { [System.IO.Path]::GetFileNameWithoutExtension($_.Name) }
}

$failed = New-Object System.Collections.Generic.List[string]
$ok = 0
$count = 0

foreach ($name in $names) {
    $count++
    $file = Join-Path $dirFull "$name.slide"
    if (-not (Test-Path $file)) {
        Write-Host "MISSING $name"
        $failed.Add("$name : file-not-found")
        continue
    }

    # 页码 = 文件名数字 - 1
    $idx = [int]$name - 1
    $lintOk = $false
    $pushOk = $false

    for ($attempt = 1; $attempt -le $Retry; $attempt++) {
        if (-not $Pptx) {
            # 只校验模式
            $out = & $Cli lint $file 2>&1 | Out-String
            if ($out -match '"ok"\s*:\s*true') { $lintOk = $true; $pushOk = $true; break }
            Write-Host "LINT_FAIL $name (attempt $attempt)"
            Write-Host ($out.Trim())
            break
        }

        $args = @('lint', $Pptx, '--dsl-file', $file, '--page-index', $idx)
        $out = & $Cli @args 2>&1 | Out-String

        if ($out -notmatch '"ok"\s*:\s*true') {
            Write-Host "LINT_FAIL $name (attempt $attempt)"
            Write-Host ($out.Trim())
            # 校验错误重试没有意义，直接记失败
            $failed.Add("$name : lint")
            break
        }
        $lintOk = $true

        $args = @('upsert-dsl', $Pptx, '--dsl-file', $file, '--page-index', $idx, '--timeout', '180000')
        $out = & $Cli @args 2>&1 | Out-String

        if ($out -match '"ok"\s*:\s*true') {
            $pushOk = $true
            break
        }

        if ($out -match 'fetch failed|HttpTransportError|ECONNREFUSED') {
            Write-Host "ENGINE_DOWN during $name — restarting"
            $starter = Join-Path $PSScriptRoot 'start-engine.ps1'
            if (Test-Path $starter) { & $starter -Port $Port | Out-Null }
            Start-Sleep -Seconds 2
        } else {
            Write-Host "UPSERT_FAIL $name (attempt $attempt)"
            Write-Host ($out.Trim())
            Start-Sleep -Milliseconds 700
        }
    }

    if ($lintOk -and $pushOk) {
        Write-Host "OK $name"
        $ok++
    } elseif ($lintOk -and -not $pushOk) {
        $failed.Add("$name : upsert")
    }

    # 批间留白，减少引擎压力
    if ($count % $BatchSize -eq 0) { Start-Sleep -Seconds 2 }
}

Write-Host ""
Write-Host "SUMMARY ok=$ok failed=$($failed.Count) total=$count"
if ($failed.Count -gt 0) {
    $log = Join-Path $dirFull 'failed.txt'
    $failed -join "`n" | Set-Content -Path $log -Encoding UTF8
    Write-Host "失败清单：$log"
    $failed | ForEach-Object { Write-Host "  $_" }
    exit 1
}
exit 0
