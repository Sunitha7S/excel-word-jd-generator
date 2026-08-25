<#
.SYNOPSIS
    Draws the fictional "Helvara Group" placeholder logo used by the demo template.

.DESCRIPTION
    The logo is generated rather than committed as an opaque binary so that the
    repository contains no third-party or client artwork of any kind - the mark
    is a rounded square and two words, drawn here in about forty lines of
    System.Drawing.

    Replace this script (or simply overwrite templates/assets/demo_logo.png) to
    brand the template for a real organisation.
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'templates\assets\demo_logo.png')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Drawing

$width  = 900
$height = 180

# The logo sits on the dark brand band at the top of page one, so it is drawn
# light-on-transparent. A white-backed PNG would print as a white rectangle
# punched out of the band - which is exactly what the first version did.
$ink    = [System.Drawing.Color]::FromArgb(31, 41, 51)      # #1F2933  the band itself
$accent = [System.Drawing.Color]::FromArgb(20, 160, 148)    # brightened for a dark ground
$paper  = [System.Drawing.Color]::FromArgb(255, 255, 255)
$muted  = [System.Drawing.Color]::FromArgb(168, 182, 192)

$bmp = New-Object System.Drawing.Bitmap($width, $height)
$g   = [System.Drawing.Graphics]::FromImage($bmp)
try {
    $g.SmoothingMode     = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    # --- the mark: a rounded square with a cut corner and an H --------------
    $markSize = 150
    $markRect = New-Object System.Drawing.Rectangle(10, 15, $markSize, $markSize)

    $path   = New-Object System.Drawing.Drawing2D.GraphicsPath
    $radius = 28
    $d      = $radius * 2
    $path.AddArc($markRect.X, $markRect.Y, $d, $d, 180, 90)
    $path.AddArc($markRect.Right - $d, $markRect.Y, $d, $d, 270, 90)
    $path.AddArc($markRect.Right - $d, $markRect.Bottom - $d, $d, $d, 0, 90)
    $path.AddArc($markRect.X, $markRect.Bottom - $d, $d, $d, 90, 90)
    $path.CloseFigure()

    $brushMark = New-Object System.Drawing.SolidBrush($paper)
    $g.FillPath($brushMark, $path)

    # accent wedge across the lower third of the mark
    $g.SetClip($path)
    $wedge = New-Object System.Drawing.SolidBrush($accent)
    $left   = [int]$markRect.X
    $right  = [int]$markRect.Right
    $bottom = [int]$markRect.Bottom
    $slope  = [int]($bottom - 55)
    [System.Drawing.Point[]]$pts = @(
        (New-Object System.Drawing.Point -ArgumentList $left,  $bottom),
        (New-Object System.Drawing.Point -ArgumentList $right, $slope),
        (New-Object System.Drawing.Point -ArgumentList $right, $bottom)
    )
    $g.FillPolygon($wedge, $pts)
    $g.ResetClip()

    $markFont  = New-Object System.Drawing.Font('Segoe UI', 76, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $brushGlyph = New-Object System.Drawing.SolidBrush($ink)
    $fmt       = New-Object System.Drawing.StringFormat
    $fmt.Alignment     = [System.Drawing.StringAlignment]::Center
    $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
    $g.DrawString('H', $markFont, $brushGlyph, [System.Drawing.RectangleF]$markRect, $fmt)

    # --- the wordmark --------------------------------------------------------
    $nameFont = New-Object System.Drawing.Font('Segoe UI', 62, [System.Drawing.FontStyle]::Bold, [System.Drawing.GraphicsUnit]::Pixel)
    $subFont  = New-Object System.Drawing.Font('Segoe UI', 30, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Pixel)
    $brushName  = New-Object System.Drawing.SolidBrush($paper)
    $brushMuted = New-Object System.Drawing.SolidBrush($muted)

    $g.DrawString('HELVARA', $nameFont, $brushName, 182, 24)
    $g.DrawString('G R O U P', $subFont, $brushMuted, 187, 100)

    $dir = Split-Path $OutputPath -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $bmp.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
}
finally {
    $g.Dispose()
    $bmp.Dispose()
}

Write-Host "Logo written: $OutputPath"
