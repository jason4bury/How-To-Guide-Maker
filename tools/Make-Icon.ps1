<#
.SYNOPSIS
    Draws How-To Guide Maker's icon: a white page of numbered steps on a solid rounded tile in the app's colour.

.DESCRIPTION
    Writes assets\How-To-Guide-Maker.ico (16, 20, 24, 32, 40, 48 and 64 pixels as bitmaps, 256 as PNG, each
    drawn at its own size so small ones stay sharp) and assets\How-To-Guide-Maker.png (256 pixels, for the
    README and About box). The tile fills the whole square, so the taskbar icon is full size and solid. Run it
    again with -Colour when the app's colour changes ($script:AccentColour in src\How-To-Guide-Maker.ps1).

.EXAMPLE
    .\tools\Make-Icon.ps1 -Colour '#2F5D7C'

.NOTES
    Copyright (c) 2026 Jason Rhodes - MIT licence (see LICENSE)
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidatePattern('^#[0-9A-Fa-f]{6}$')][string]$Colour = '#2F5D7C',
    [string]$OutDir
)

$ErrorActionPreference = 'Stop'
if (-not $OutDir) { $OutDir = Join-Path (Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)) 'assets' }
Add-Type -AssemblyName System.Drawing

function New-RoundRect([single]$X, [single]$Y, [single]$W, [single]$H, [single]$R) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $d = 2 * $R
    $p.AddArc($X, $Y, $d, $d, 180, 90); $p.AddArc($X + $W - $d, $Y, $d, $d, 270, 90)
    $p.AddArc($X + $W - $d, $Y + $H - $d, $d, $d, 0, 90); $p.AddArc($X, $Y + $H - $d, $d, $d, 90, 90); $p.CloseFigure()
    return $p
}

function New-IconImage([int]$Size) {
    $bmp = New-Object Drawing.Bitmap $Size, $Size, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'; $g.PixelOffsetMode = 'HighQuality'
    $g.Clear([Drawing.Color]::Transparent)
    $s = [single]$Size
    $base = [Drawing.ColorTranslator]::FromHtml($Colour)
    $top  = [Drawing.Color]::FromArgb(255, [Math]::Min(255, $base.R + 30), [Math]::Min(255, $base.G + 30), [Math]::Min(255, $base.B + 30))
    $line = [Drawing.Color]::FromArgb(255, 150, 158, 170)

    # The tile: the whole square, rounded corners (less rounded when tiny, so the corners stay filled).
    $r = if ($Size -le 24) { $s * 0.16 } else { $s * 0.2 }
    $tile = New-RoundRect 0 0 $s $s $r
    $brush = New-Object Drawing.Drawing2D.LinearGradientBrush (New-Object Drawing.RectangleF 0, 0, $s, $s), $top, $base, 90.0
    $g.FillPath($brush, $tile)

    # The page: white, with a soft shadow on bigger sizes; wider when tiny so it reads.
    $px = if ($Size -le 20) { $s * 0.14 } else { $s * 0.19 }
    $py = if ($Size -le 20) { $s * 0.10 } else { $s * 0.13 }
    $pw = $s - 2 * $px; $ph = $s - 2 * $py
    if ($Size -ge 32) { $g.FillPath((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(70, 0, 0, 0))), (New-RoundRect ($px + $s * 0.02) ($py + $s * 0.03) $pw $ph ($s * 0.05))) }
    $g.FillPath([Drawing.Brushes]::White, (New-RoundRect $px $py $pw $ph ([Math]::Max(1, $s * 0.05))))

    # Three numbered steps (two when tiny): a box in the app's colour and a grey line of words.
    $rows = if ($Size -le 20) { 2 } else { 3 }
    $gap = $ph / ($rows + 1)
    $box = if ($Size -le 20) { $gap * 0.62 } else { $gap * 0.55 }
    $numBrush = New-Object Drawing.SolidBrush $base
    $lineBrush = New-Object Drawing.SolidBrush $line
    $fontPx = [single]($box * 0.78)
    $font = if ($Size -ge 32) { New-Object Drawing.Font 'Segoe UI', $fontPx, ([Drawing.FontStyle]::Bold), ([Drawing.GraphicsUnit]::Pixel) } else { $null }
    $fmt = New-Object Drawing.StringFormat; $fmt.Alignment = 'Center'; $fmt.LineAlignment = 'Center'
    $g.TextRenderingHint = 'AntiAliasGridFit'
    for ($i = 1; $i -le $rows; $i++) {
        $cy = $py + $gap * $i
        $bx = $px + $pw * 0.12
        $rect = New-Object Drawing.RectangleF $bx, ($cy - $box / 2), $box, $box
        $g.FillPath($numBrush, (New-RoundRect $rect.X $rect.Y $box $box ([Math]::Max(0.5, $box * 0.18))))
        if ($font) { $g.DrawString("$i", $font, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF $rect.X, ($rect.Y + $box * 0.03), $box, $box), $fmt) }
        $lx = $bx + $box + $pw * 0.09
        $lw = ($px + $pw * 0.9) - $lx
        if ($i -eq $rows) { $lw *= 0.65 }
        $lh = [Math]::Max(1.5, $box * 0.36)
        $g.FillPath($lineBrush, (New-RoundRect $lx ($cy - $lh / 2) $lw $lh ($lh / 2)))
    }
    $g.Dispose()
    return $bmp
}

function Get-DibBytes([Drawing.Bitmap]$Bmp) {
    <# One .ico entry as a 32-bit bitmap (BITMAPINFOHEADER, the pixels bottom-up, then an all-clear AND mask). #>
    $n = $Bmp.Width
    $ms = New-Object IO.MemoryStream; $bw = New-Object IO.BinaryWriter $ms
    $bw.Write([uint32]40); $bw.Write([int32]$n); $bw.Write([int32]($n * 2)); $bw.Write([uint16]1); $bw.Write([uint16]32)
    $bw.Write([uint32]0); $bw.Write([uint32]0); $bw.Write([int32]0); $bw.Write([int32]0); $bw.Write([uint32]0); $bw.Write([uint32]0)
    for ($y = $n - 1; $y -ge 0; $y--) { for ($x = 0; $x -lt $n; $x++) { $c = $Bmp.GetPixel($x, $y); $bw.Write([byte]$c.B); $bw.Write([byte]$c.G); $bw.Write([byte]$c.R); $bw.Write([byte]$c.A) } }
    $maskRow = [int]([Math]::Ceiling($n / 32.0) * 4)
    $bw.Write((New-Object byte[] ($maskRow * $n)))
    $bw.Flush()
    return , $ms.ToArray()
}

$sizes = 16, 20, 24, 32, 40, 48, 64, 256
$parts = foreach ($sz in $sizes) {
    $img = New-IconImage $sz
    if ($sz -eq 256) {
        $ms = New-Object IO.MemoryStream
        $img.Save($ms, [Drawing.Imaging.ImageFormat]::Png)
        $img.Save((Join-Path $OutDir 'How-To-Guide-Maker.png'), [Drawing.Imaging.ImageFormat]::Png)
        , $ms.ToArray()
    } else { , (Get-DibBytes $img) }
    $img.Dispose()
}
$out = New-Object IO.MemoryStream
$bw = New-Object IO.BinaryWriter $out
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $sz = $sizes[$i]; $len = $parts[$i].Length
    $bw.Write([byte]($sz % 256)); $bw.Write([byte]($sz % 256)); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$len); $bw.Write([uint32]$offset)
    $offset += $len
}
foreach ($pn in $parts) { $bw.Write($pn) }
$bw.Flush()
[IO.File]::WriteAllBytes((Join-Path $OutDir 'How-To-Guide-Maker.ico'), $out.ToArray())
Write-Output "How-To-Guide-Maker.ico ($($sizes -join ', ') px) and How-To-Guide-Maker.png in $OutDir, colour $Colour"
