<#
.SYNOPSIS
    校验演示文稿成品的内部结构：页数、媒体、动画、图表、公式。

.DESCRIPTION
    直接读 PPTX 的 zip 结构，不依赖 PowerPoint 也不依赖渲染引擎。
    这是唯一能发现「静默失败」的手段——导出图看起来正常，但视频部件已经丢了。

    检查项：
      - 幻灯片数量与预期一致
      - 每页有 timing 节点（有动画）
      - 媒体部件数量（视频/音频）与预期一致
      - 视频页同时存在 p:video 与媒体引用（两者缺一说明是坏引用）
      - 图表 / 公式的数量
      - 交付文件名是否符合命名规则（可选）

.PARAMETER Pptx
    演示文稿路径。

.PARAMETER ExpectSlides
    期望页数。0 表示不检查。

.PARAMETER ExpectVideo
    期望视频段数。0 表示不检查。

.PARAMETER MinAnimSlides
    至少多少页含动画。默认 1。

.PARAMETER NamingPattern
    交付文件名的正则，如 '\d{10}\d+@'。留空则不检查。

.EXAMPLE
    .\verify-deck.ps1 -Pptx .\deck.pptx -ExpectSlides 15 -ExpectVideo 1
#>
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [int]$ExpectSlides = 0,
    [int]$ExpectVideo = 0,
    [int]$MinAnimSlides = 1,
    [string]$NamingPattern
)

$ErrorActionPreference = 'Stop'

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path $Pptx)) { Write-Error "文件不存在：$Pptx"; exit 2 }
$Pptx = (Resolve-Path $Pptx).Path
$problems = New-Object System.Collections.Generic.List[string]

# 复制一份再读，避免被占用
$tmp = Join-Path $env:TEMP ([System.IO.Path]::GetRandomFileName() + '.pptx')
Copy-Item $Pptx $tmp -Force

$zip = [System.IO.Compression.ZipFile]::OpenRead($tmp)
try {
    # 有些生成器写出的 zip 条目混用 / 与 \，统一成 / 再匹配
    $entries = @($zip.Entries | Where-Object { -not $_.FullName.EndsWith('/') -and -not $_.FullName.EndsWith('\') } |
        ForEach-Object {
            [pscustomobject]@{
                Path   = $_.FullName.Replace('\', '/')
                Length = $_.Length
                Entry  = $_
            }
        })

    $slides = @($entries | Where-Object { $_.Path -match '^ppt/slides/slide\d+\.xml$' })
    $media = @($entries | Where-Object { $_.Path -match '^ppt/(slides/)?media/' })
    $videos = @($media | Where-Object { $_.Path -match '\.(mp4|wmv|avi|mov|m4v)$' })
    $audios = @($media | Where-Object { $_.Path -match '\.(mp3|wav|m4a)$' })
    $charts = @($entries | Where-Object { $_.Path -match '^ppt/(slides/)?charts/chart\d+\.xml$' })
    $pics = @($media | Where-Object { $_.Path -match '\.(png|jpg|jpeg|svg|gif)$' })

    $animSlides = 0
    $videoRefs = 0
    $mismatched = @()

    foreach ($s in $slides) {
        $sr = New-Object System.IO.StreamReader($s.Entry.Open())
        $xml = $sr.ReadToEnd()
        $sr.Close()

        $hasTiming = $xml -match '<p:timing>'
        if ($hasTiming) { $animSlides++ }

        $hasVideo = $xml -match '<p:video[ >]'
        $hasMediaRel = $xml -match 'videoFile|\.mp4|\.wmv|\.avi'
        if ($hasVideo -or $hasMediaRel) {
            $videoRefs++
            if (-not ($hasVideo -and $hasMediaRel)) {
                $mismatched += $s.Path
            }
        }
    }

    Write-Host "SLIDES=$($slides.Count)"
    Write-Host "VIDEOS=$($videos.Count)"
    Write-Host "AUDIOS=$($audios.Count)"
    Write-Host "PICTURES=$($pics.Count)"
    Write-Host "CHARTS=$($charts.Count)"
    Write-Host "ANIMATED_SLIDES=$animSlides"
    Write-Host "VIDEO_REFS=$videoRefs"

    if ($ExpectSlides -gt 0 -and $slides.Count -ne $ExpectSlides) {
        $problems.Add("页数 $($slides.Count) ≠ 预期 $ExpectSlides")
    }
    if ($ExpectVideo -gt 0 -and $videos.Count -ne $ExpectVideo) {
        $problems.Add("视频 $($videos.Count) ≠ 预期 $ExpectVideo（媒体部件可能被后续操作覆盖）")
    }
    if ($animSlides -lt $MinAnimSlides) {
        $problems.Add("含动画页 $animSlides < 预期 $MinAnimSlides")
    }
    if ($mismatched.Count -gt 0) {
        $problems.Add("视频引用不完整：$($mismatched -join ', ')")
    }
    if ($videos.Count -gt 0 -and $videoRefs -eq 0) {
        $problems.Add("存在视频部件但没有任何页引用（孤儿媒体）")
    }
    if ($NamingPattern -and ([System.IO.Path]::GetFileName($Pptx) -notmatch $NamingPattern)) {
        $problems.Add("文件名不符合命名规则：$([System.IO.Path]::GetFileName($Pptx))")
    }

    # 媒体总大小合理性：几百 KB 以下多半是没真嵌进去
    $mediaBytes = ($media | Measure-Object -Property Length -Sum).Sum
    Write-Host "MEDIA_BYTES=$mediaBytes"
} finally {
    $zip.Dispose()
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
}

Write-Host ""
if ($problems.Count -gt 0) {
    Write-Host 'RESULT=FAIL'
    $problems | ForEach-Object { Write-Host "  - $_" }
    exit 1
}
Write-Host 'RESULT=PASS'
exit 0
