<#
.SYNOPSIS
    启动或重启幻灯片渲染引擎，并等待端口就绪。

.DESCRIPTION
    引擎是幻灯片源文件转换为 PPTX 的后台服务。它容易在长时间批量操作后退出，
    表现为后续所有请求都返回网络错误。这个脚本负责：杀掉残留进程 → 重新拉起 →
    轮询端口直到就绪。

.PARAMETER ExePath
    引擎可执行文件路径。留空则从常见安装位置自动探测。

.PARAMETER Port
    监听端口，默认 39099。

.PARAMETER TimeoutSec
    等待就绪的最长秒数，默认 20。

.EXAMPLE
    .\start-engine.ps1

.EXAMPLE
    .\start-engine.ps1 -Port 39099 -TimeoutSec 30
#>
param(
    [string]$ExePath,
    [int]$Port = 39099,
    [int]$TimeoutSec = 20
)

$ErrorActionPreference = 'Stop'

function Find-EngineExe {
    $candidates = @(
        "$env:LOCALAPPDATA\Programs\editor-sdk\editor_sdk.exe",
        "D:\workbuddy\resources\app.asar.unpacked\node_modules\@tencent\tencent-docs-ai-engine\bin\win32-x64\editor_sdk.exe"
    )
    foreach ($c in $candidates) {
        if (Test-Path $c) { return $c }
    }
    # 兜底：在常见根目录下浅层搜索
    foreach ($root in @('C:\Program Files', 'D:\workbuddy', "$env:LOCALAPPDATA\Programs")) {
        if (-not (Test-Path $root)) { continue }
        $hit = Get-ChildItem -Path $root -Filter 'editor_sdk.exe' -Recurse -Depth 6 -ErrorAction SilentlyContinue |
            Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    return $null
}

function Test-Port {
    param([int]$P)
    try {
        $client = New-Object System.Net.Sockets.TcpClient
        $iar = $client.BeginConnect('127.0.0.1', $P, $null, $null)
        $ok = $iar.AsyncWaitHandle.WaitOne(600)
        if ($ok -and $client.Connected) { $client.Close(); return $true }
        $client.Close()
    } catch { }
    return $false
}

if (-not $ExePath) { $ExePath = Find-EngineExe }
if (-not $ExePath -or -not (Test-Path $ExePath)) {
    Write-Error "找不到引擎可执行文件。请用 -ExePath 指定完整路径。"
    exit 2
}

# 已有实例在监听就不重复启动
if (Test-Port $Port) {
    Write-Host "ENGINE=already-listening port=$Port"
    exit 0
}

# 清理残留
Get-Process editor_sdk -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 1500

Start-Process -FilePath $ExePath `
    -ArgumentList "--port", "$Port", "--cors_origin=http://localhost:$Port" `
    -WindowStyle Hidden

$deadline = (Get-Date).AddSeconds($TimeoutSec)
$ready = $false
while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 800
    if (Test-Port $Port) { $ready = $true; break }
}

if ($ready) {
    # 端口通了之后服务内部还要几秒完成初始化
    Start-Sleep -Seconds 2
    Write-Host "ENGINE=ready port=$Port exe=$ExePath"
    exit 0
}

Write-Error "引擎在 $TimeoutSec 秒内未就绪。检查 $ExePath 是否可执行，或换一个端口。"
exit 1
