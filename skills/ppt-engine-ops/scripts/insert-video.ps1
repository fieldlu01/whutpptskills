<#
.SYNOPSIS
    在指定页嵌入视频，并配置进入自动播放与循环。

.DESCRIPTION
    用 PowerPoint COM 插入媒体。插入后必须立刻跑 verify-deck.ps1——
    COM 保存会重写幻灯片 XML，偶尔把已有媒体部件挤掉。

    坐标单位是像素（按 1280×720 画布），脚本内部换算为磅（pt = px × 0.75），
    这样可以直接用页面设计稿上的数值。

.PARAMETER Pptx
    演示文稿路径（会被就地修改）。

.PARAMETER Slide
    目标页码，从 1 开始。

.PARAMETER Video
    视频文件路径（mp4 / wmv / avi）。

.PARAMETER Left / Top / Width / Height
    位置与尺寸，像素单位，对应 1280×720 画布。

.PARAMETER AutoPlay
    进入该页时自动播放，默认开启。

.PARAMETER Loop
    循环播放，默认开启。

.EXAMPLE
    .\insert-video.ps1 -Pptx .\deck.pptx -Slide 9 -Video .\demo.mp4 `
        -Left 60 -Top 300 -Width 560 -Height 315
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][int]$Slide,
    [Parameter(Mandatory = $true)][string]$Video,
    [int]$Left = 60,
    [int]$Top = 300,
    [int]$Width = 560,
    [int]$Height = 315,
    [switch]$NoAutoPlay,
    [switch]$NoLoop
)

$ErrorActionPreference = 'Stop'

$Pptx = (Resolve-Path $Pptx).Path
if (-not (Test-Path $Video)) { throw "视频不存在：$Video" }
$Video = (Resolve-Path $Video).Path

# 引擎会锁文件，保存前必须关掉
Get-Process editor_sdk -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 1200

Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 800

$scale = 0.75
$ptLeft = [single]($Left * $scale)
$ptTop = [single]($Top * $scale)
$ptWidth = [single]($Width * $scale)
$ptHeight = [single]($Height * $scale)

$ppt = New-Object -ComObject PowerPoint.Application
try { $ppt.Visible = 1 } catch { }

$pres = $ppt.Presentations.Open($Pptx, $false, $false, $false)

if ($Slide -lt 1 -or $Slide -gt $pres.Slides.Count) {
    $pres.Close(); $ppt.Quit()
    throw "页码超出范围：$Slide（共 $($pres.Slides.Count) 页）"
}

$slideObj = $pres.Slides.Item($Slide)

# AddMediaObject2(文件名, 链接, 全屏播放, 左, 上, 宽, 高)
$shape = $slideObj.Shapes.AddMediaObject2($Video, $false, $true, $ptLeft, $ptTop, $ptWidth, $ptHeight)
$shape.Name = 'EMBEDDED_VIDEO'

if (-not $NoAutoPlay) {
    try { $shape.AnimationSettings.PlaySettings.PlayOnEntry = $true; Write-Host 'PLAY_ON_ENTRY=ok' }
    catch { Write-Host 'PLAY_ON_ENTRY=failed' }
}
if (-not $NoLoop) {
    try { $shape.AnimationSettings.PlaySettings.LoopUntilStopped = $true; Write-Host 'LOOP=ok' }
    catch { Write-Host 'LOOP=failed' }
}

$pres.Save()

Write-Host "SHAPES_ON_SLIDE=$($slideObj.Shapes.Count)"
Write-Host "PLACED left=$($shape.Left) top=$($shape.Top) w=$($shape.Width) h=$($shape.Height)"

$pres.Close()
$ppt.Quit()

[System.Runtime.InteropServices.Marshal]::ReleaseComObject($shape) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($slideObj) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
[GC]::Collect()

Write-Host 'DONE — 记得跑 verify-deck.ps1 确认媒体还在'
