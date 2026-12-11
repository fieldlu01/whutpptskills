<#
.SYNOPSIS
    在 Windows PowerPoint 中就地嵌入视频。请传入工作副本。

.DESCRIPTION
    位置与尺寸用幻灯片坐标表示，宽度基准为 1280，高度随页面比例变化。
    默认入页播放并循环。再次运行会替换本脚本在该页嵌入的视频。

.EXAMPLE
    .\insert-video.ps1 -Pptx .\deck.pptx -Slide 9 -Video .\demo.mp4 -NoLoop
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][ValidateRange(1, 2147483647)][int]$Slide,
    [Parameter(Mandatory = $true)][string]$Video,
    [ValidateRange(0, 1280)][int]$Left = 60,
    [ValidateRange(0, 10000)][int]$Top = 300,
    [ValidateRange(1, 1280)][int]$Width = 560,
    [ValidateRange(1, 10000)][int]$Height = 315,
    [switch]$NoAutoPlay,
    [switch]$NoLoop
)

$ErrorActionPreference = 'Stop'
$Pptx = (Resolve-Path -LiteralPath $Pptx).ProviderPath
$Video = (Resolve-Path -LiteralPath $Video).ProviderPath

$existingPowerPoint = Get-Process POWERPNT -ErrorAction SilentlyContinue
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $slideObj = $shape = $null
$play = $sequence = $playEffect = $null
try {
    foreach ($open in $ppt.Presentations) {
        if ($open.FullName -eq $Pptx) { throw '请先保存并关闭目标演示文稿。' }
    }
    $pres = $ppt.Presentations.Open($Pptx, 0, 0, 0)
    if ($pres.ReadOnly -eq -1) { throw '演示文稿是只读的。请释放文件占用或使用工作副本。' }
    $count = $pres.Slides.Count
    if ($Slide -gt $count) { throw "页码超出范围：$Slide（共 $count 页）" }

    $scale = $pres.PageSetup.SlideWidth / 1280.0
    if (($Left + $Width) -gt 1280 -or (($Top + $Height) * $scale) -gt ($pres.PageSetup.SlideHeight + 0.01)) {
        throw '视频区域超出画布。请检查位置和尺寸。'
    }

    $slideObj = $pres.Slides.Item($Slide)
    $previous = @($slideObj.Shapes | Where-Object { $_.Name -eq 'EMBEDDED_VIDEO' -and $_.Type -eq 16 })
    # LinkToFile = msoFalse，SaveWithDocument = msoTrue。
    $shape = $slideObj.Shapes.AddMediaObject2($Video, 0, -1, [single]($Left * $scale),
        [single]($Top * $scale), [single]($Width * $scale), [single]($Height * $scale))

    $play = $shape.AnimationSettings.PlaySettings
    $play.PlayOnEntry = -[int](-not $NoAutoPlay)
    $play.LoopUntilStopped = -[int](-not $NoLoop)

    foreach ($old in $previous) { $old.Delete() }
    if (-not $NoAutoPlay) {
        # PlayOnEntry alone can leave the modern media effect on click.
        # MediaPlay = 83, WithPrevious = 2. Put it first so it runs on slide entry.
        $sequence = $slideObj.TimeLine.MainSequence
        $playEffect = $sequence | Where-Object { $_.EffectType -eq 83 -and $_.Shape.Id -eq $shape.Id } |
            Select-Object -First 1
        if ($playEffect) {
            $playEffect.MoveTo(1)
            $playEffect.Timing.TriggerType = 2
        } else {
            $playEffect = $sequence.AddEffect($shape, 83, 0, 2, 1)
        }
    }
    $shape.Name = 'EMBEDDED_VIDEO'
    $pres.Save()
    Write-Host "VIDEO=embedded slide=$Slide"
} finally {
    foreach ($obj in @($playEffect, $sequence, $play, $shape, $slideObj)) {
        if ($obj) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) }
    }
    try {
        if ($pres) {
            try {
                # 失败时丢弃本次的未保存修改，避免触发保存对话框。
                $pres.Saved = -1
                $pres.Close()
            } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
        }
        if (-not $existingPowerPoint -and $ppt.Presentations.Count -eq 0) { $ppt.Quit() }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
}
