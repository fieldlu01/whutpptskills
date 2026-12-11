<#
.SYNOPSIS
    用 Windows PowerPoint 将当前 PPTX 导出为逐页 PNG。

.PARAMETER KeepEngine
    兼容旧调用。现在默认保留外部进程。

.EXAMPLE
    .\export-preview.ps1 -Pptx .\deck.pptx -Out .\preview -Width 1280
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$Out,
    [ValidateRange(1, 10000)][int]$Width = 1280,
    [switch]$KeepEngine
)

$ErrorActionPreference = 'Stop'
$Pptx = (Resolve-Path -LiteralPath $Pptx).ProviderPath
$Out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out)
$null = [IO.Directory]::CreateDirectory($Out)

$existingPowerPoint = Get-Process POWERPNT -ErrorAction SilentlyContinue
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
    foreach ($open in $ppt.Presentations) {
        if ($open.FullName -eq $Pptx) { throw '请先保存并关闭目标演示文稿，再导出。' }
    }
    $pres = $ppt.Presentations.Open($Pptx, -1, 0, 0)
    $count = $pres.Slides.Count
    if ($count -lt 1) { throw '演示文稿没有页面。' }

    $height = [Math]::Max(1, [int]($Width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth))
    $digits = [Math]::Max(2, $count.ToString().Length)
    $written = @{}
    for ($i = 1; $i -le $count; $i++) {
        $name = 'p{0}.png' -f $i.ToString("D$digits")
        $slide = $pres.Slides.Item($i)
        try { $slide.Export((Join-Path $Out $name), 'PNG', $Width, $height) }
        finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($slide) }
        $written[$name] = $true
    }

    # 仅清理此脚本命名的过期整页图。建议每个版本使用独立输出目录。
    Get-ChildItem -LiteralPath $Out -File -Filter 'p*.png' |
        Where-Object { $_.Name -match '^p[0-9]{2,}\.png$' -and -not $written.ContainsKey($_.Name) } |
        ForEach-Object { Remove-Item -LiteralPath $_.FullName }
    Write-Host "SLIDES=$count OUT=$Out"
} finally {
    try {
        if ($pres) {
            try { $pres.Close() }
            finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
        }
        if (-not $existingPowerPoint -and $ppt.Presentations.Count -eq 0) { $ppt.Quit() }
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
}
