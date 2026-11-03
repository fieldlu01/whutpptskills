<#
.SYNOPSIS
    把演示文稿每一页导出为 PNG，供逐页目检。

.DESCRIPTION
    用 PowerPoint COM 导出整页位图。导出前会先关掉渲染引擎进程，否则文件被占用
    会导出成旧内容或直接失败。这一步是「看得见的问题」的唯一可靠来源——
    命令行校验器只检查结构，检查不了「文字压到卡片外」这种视觉问题。

.PARAMETER Pptx
    演示文稿路径。

.PARAMETER Out
    输出目录，会自动创建并清空旧的 p*.png。

.PARAMETER Width
    导出宽度，默认 1280；高度按 16:9 推算。

.PARAMETER KillEngine
    导出前是否杀掉引擎进程，默认开启。

.EXAMPLE
    .\export-preview.ps1 -Pptx .\deck.pptx -Out .\preview
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Width = 1280,
    [switch]$KeepEngine
)

$ErrorActionPreference = 'Stop'

$Pptx = (Resolve-Path $Pptx).Path
if (-not (Test-Path $Out)) { New-Item -ItemType Directory -Path $Out -Force | Out-Null }
$Out = (Resolve-Path $Out).Path

Get-ChildItem $Out -Filter 'p*.png' -ErrorAction SilentlyContinue | Remove-Item -Force

if (-not $KeepEngine) {
    Get-Process editor_sdk -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 1200
}

Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$height = [int]($Width * 9 / 16)

$ppt = New-Object -ComObject PowerPoint.Application
try { $ppt.Visible = 1 } catch { }

# Open(路径, 只读, 无标题, 窗口)
$pres = $ppt.Presentations.Open($Pptx, $true, $false, $false)
$n = $pres.Slides.Count
Write-Host "SLIDES=$n"

for ($i = 1; $i -le $n; $i++) {
    $file = Join-Path $Out ('p{0:d2}.png' -f $i)
    $pres.Slides.Item($i).Export($file, 'PNG', $Width, $height)
}

$pres.Close()
$ppt.Quit()

# 释放 COM，避免下次导出拿到僵尸实例
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
[GC]::Collect()

Write-Host "OUT=$Out"
Write-Host 'DONE'
