<#
.SYNOPSIS
    按页码校验或更新 .slide 文件，失败页写入 failed.txt。

.EXAMPLE
    .\push-pages.ps1 -Dir .\slides

.EXAMPLE
    .\push-pages.ps1 -Dir .\slides -Pptx .\deck.pptx -Pages '03,07'
#>
param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [string]$Pptx,
    [string]$Pages,
    [ValidateRange(1, 1000)][int]$BatchSize = 4,
    [ValidateRange(1, 20)][int]$Retry = 3,
    [string]$Cli = 'slidep',
    [ValidateRange(1, 65535)][int]$Port = 39099
)

$ErrorActionPreference = 'Stop'
$command = Get-Command $Cli -CommandType Application,ExternalScript
$source = Get-Item -LiteralPath $Dir
if (-not $source.PSIsContainer) { throw '-Dir 必须是目录。' }
if ($Pptx) { $Pptx = (Get-Item -LiteralPath $Pptx).FullName }

if ($Pages) {
    $names = @($Pages -split ',' | ForEach-Object { $_.Trim() })
} else {
    $names = @(Get-ChildItem -LiteralPath $source.FullName -Filter '*.slide' -File |
        Select-Object -ExpandProperty BaseName)
}
if ($names.Count -eq 0) { throw '没有找到 .slide 文件。' }

$indices = @{}
foreach ($name in $names) {
    $number = 0
    if ($name -notmatch '^[0-9]+$' -or -not [int]::TryParse($name, [ref]$number) -or $number -lt 1) {
        throw "页名必须是正整数：$name"
    }
    if ($indices.ContainsKey($number)) { throw "页编号重复：$number" }
    $indices[$number] = $name
}

function Invoke-SlideCli {
    param([string[]]$Arguments)
    # Windows PowerShell 会把原生命令的 stderr 包装成 ErrorRecord。
    $ErrorActionPreference = 'Continue'
    $output = & $command.Source @Arguments 2>&1 | Out-String
    $exitCode = $LASTEXITCODE
    [pscustomobject]@{
        Output = $output.Trim()
        Ok = $exitCode -eq 0 -and $output -match '"ok"\s*:\s*true'
        TransportError = $output -match 'fetch failed|HttpTransportError|ECONNREFUSED'
    }
}

$failed = New-Object 'System.Collections.Generic.List[string]'
$seen = 0
foreach ($number in ($indices.Keys | Sort-Object)) {
    if ($seen -gt 0 -and $seen % $BatchSize -eq 0) { Start-Sleep -Seconds 2 }
    $seen++
    $name = $indices[$number]
    $file = Join-Path $source.FullName "$name.slide"
    if (-not (Test-Path -LiteralPath $file -PathType Leaf)) {
        $failed.Add("$name : file-not-found")
        continue
    }

    $status = 'lint'
    for ($attempt = 1; $attempt -le $Retry; $attempt++) {
        $status = 'lint'
        if ($Pptx) {
            $target = @($Pptx, '--dsl-file', $file, '--page-index', ($number - 1).ToString())
        } else {
            $target = @($file)
        }

        $result = Invoke-SlideCli (@('lint') + $target)
        if ($result.Ok -and $Pptx) {
            $status = 'upsert'
            $result = Invoke-SlideCli (@('upsert-dsl') + $target + @('--timeout', '180000'))
        }
        if ($result.Ok) { $status = 'ok'; break }

        Write-Host "$status failed for $name (attempt $attempt)"
        Write-Host $result.Output
        if ($attempt -eq $Retry -or ($status -eq 'lint' -and -not $result.TransportError)) { break }
        if ($result.TransportError) {
            try { & (Join-Path $PSScriptRoot 'start-engine.ps1') -Port $Port }
            catch { Write-Warning $_.Exception.Message; break }
            Start-Sleep -Seconds 2
        } else {
            Start-Sleep -Milliseconds 700
        }
    }

    if ($status -eq 'ok') { Write-Host "OK $name" }
    else { $failed.Add("$name : $status") }
}

Write-Host "SUMMARY ok=$($seen - $failed.Count) failed=$($failed.Count) total=$seen"
if ($failed.Count -gt 0) {
    $log = Join-Path $source.FullName 'failed.txt'
    Set-Content -LiteralPath $log -Value $failed -Encoding UTF8
    Write-Host "失败清单：$log"
    exit 1
}
exit 0
