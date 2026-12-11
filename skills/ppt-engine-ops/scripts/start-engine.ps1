<#
.SYNOPSIS
    启动本机演示文稿引擎并等待端口就绪。

.PARAMETER ExePath
    引擎路径。未指定时使用 PPT_ENGINE_EXE，再查找 PATH 和系统安装目录。

.PARAMETER Port
    端口号，默认为 39099。

.EXAMPLE
    .\start-engine.ps1 -ExePath $env:PPT_ENGINE_EXE
#>
param(
    [string]$ExePath,
    [ValidateRange(1, 65535)][int]$Port = 39099,
    [ValidateRange(1, 600)][int]$TimeoutSec = 20
)

$ErrorActionPreference = 'Stop'

$listener = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if ($listener) {
    $owners = @($listener | Select-Object -ExpandProperty OwningProcess -Unique)
    $engine = Get-Process -Id $owners -ErrorAction SilentlyContinue |
        Where-Object { $_.ProcessName -eq 'editor_sdk' }
    if ($owners.Count -eq 1 -and $engine) {
        Write-Host "ENGINE=already-listening port=$Port pid=$($engine.Id)"
        exit 0
    }
    throw "端口 $Port 已被其他进程占用。请检查 CLI 与引擎端口配置。"
}

if (-not $ExePath) { $ExePath = $env:PPT_ENGINE_EXE }
if (-not $ExePath) {
    $command = Get-Command editor_sdk.exe -CommandType Application -ErrorAction SilentlyContinue
    if ($command) { $ExePath = $command.Source }
}
if (-not $ExePath) {
    $roots = @("$env:LOCALAPPDATA\Programs", $env:ProgramFiles)
    foreach ($root in $roots) {
        if (-not (Test-Path -LiteralPath $root -PathType Container)) { continue }
        $hit = Get-ChildItem -LiteralPath $root -Filter editor_sdk.exe -File -Recurse -Depth 8 -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if ($hit) { $ExePath = $hit.FullName; break }
    }
}
if (-not $ExePath -or -not (Test-Path -LiteralPath $ExePath -PathType Leaf)) {
    throw '找不到 editor_sdk.exe。请用 -ExePath 或 PPT_ENGINE_EXE 指定路径。'
}

$engine = Start-Process -FilePath $ExePath -PassThru -WindowStyle Hidden `
    -ArgumentList '--port', "$Port", "--cors_origin=http://localhost:$Port"

$deadline = (Get-Date).AddSeconds($TimeoutSec)
while ((Get-Date) -lt $deadline -and -not $engine.HasExited) {
    $listener = Get-NetTCPConnection -LocalPort $Port -State Listen -OwningProcess $engine.Id -ErrorAction SilentlyContinue
    if ($listener) {
        Write-Host "ENGINE=ready port=$Port pid=$($engine.Id)"
        exit 0
    }
    Start-Sleep -Milliseconds 500
}

if (-not $engine.HasExited) { Stop-Process -InputObject $engine -ErrorAction SilentlyContinue }
throw "引擎未在 $TimeoutSec 秒内就绪。请检查引擎启动输出和端口 $Port。"
