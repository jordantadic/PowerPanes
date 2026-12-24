#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-swap.ps1
#
# Measures the PowerSwap glyph: the two yellow arrows must not touch or overlap the circle
# or the triangle they run between.
#
# WHY A HARNESS FOR A DRAWING. This one is arithmetic pretending to be taste. The arrows
# ride a circle centred in the box and the shapes sit in two of its corners, so whether an
# arrowhead lands ON a shape depends on the sweep, the orbit radius, the head size and the
# shape radius together -- four numbers, and changing any one of them can bury a head
# inside the circle while the picture still looks broadly right at 22 pixels. That is
# exactly what happened twice: 106 degrees of sweep ran each head through its target, and
# 96 still put the lower head INSIDE the circle, where the owner saw it and no check did.
#
# HOW IT MEASURES. The glyph is drawn two-tone -- the shapes in the theme's ink, the arrows
# in the theme's Paint yellow -- so the two can be told apart pixel by pixel without
# knowing any of the geometry. Every yellow pixel is compared against every ink pixel and
# the smallest gap between the two sets is the answer. A gap of zero means they touch.
#
# Rendered at the real cell size rather than blown up, because a large render thins the
# strokes relative to the drawing and so reports a clearance the owner will never get.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $env:TEMP ('pp-swap-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$inst = [Reflection.BindingFlags]'Instance,NonPublic,Public'
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'

$themeT = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme', $true)
$iconsT = $asm.GetType('PowerPanes.AddIn.Panes.Icons', $true)
$iconT  = $asm.GetType('PowerPanes.AddIn.Panes.Icon', $true)
$draw   = $iconsT.GetMethod('Draw', $stat)
$swap   = [Enum]::Parse($iconT, 'SwapObjects')

# The Copy & Paste tools are drawn at PainterSection.BigCell, not at the ordinary cell.
$sectionT = $asm.GetType('PowerPanes.AddIn.Panes.PainterSection', $true)
$bigCell = [int]$sectionT.GetField('BigCell', $stat).GetRawConstantValue()

$fails = 0
function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

# THE CLEARANCE THE ARROWS MUST KEEP, in device pixels. One is not enough: a single pixel
# of gap between two antialiased edges reads as a touch on screen, which is what the owner
# was looking at. Two is a visible channel at every scale.
$least = 2

foreach ($scale in @(100, 125, 150)) {
    $theme = $themeT.GetMethod('Current', $stat).Invoke($null, @())
    $themeT.GetField('Scale', $inst).SetValue($theme, [int]$scale)
    $ink = $themeT.GetField('Text', $inst).GetValue($theme)
    $paint = $themeT.GetField('Paint', $inst).GetValue($theme)

    # THE CELL IS HANDED TO Icons.Draw ALREADY SCALED -- it divides it back down to
    # recover the logical square the glyph was drawn for. Passing the logical 33 here
    # drew a 150% glyph two thirds of the size it should be, and the first run of this
    # harness measured that instead of the real thing.
    $arg = [object[]]::new(1); $arg[0] = [int]$bigCell
    $px = [int]$themeT.GetMethod('S', $inst).Invoke($theme, $arg)
    $side = $px + 8
    $bmp = New-Object System.Drawing.Bitmap $side, $side
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear($themeT.GetField('Background', $inst).GetValue($theme))
    $cell = New-Object System.Drawing.Rectangle 0, 0, $px, $px
    $draw.Invoke($null, @($g, $swap, $cell, $ink, $theme))
    $g.Dispose()

    # CLASSIFY BY WHICH REFERENCE COLOUR IS NEARER, not by a hue threshold. The edges are
    # antialiased into the background, so most pixels are a blend; taking the nearer of the
    # two inks and ignoring anything still closer to the background is what separates the
    # arrows from the shapes without hand-tuned cutoffs.
    $bg = $themeT.GetField('Background', $inst).GetValue($theme)
    $yellow = New-Object 'System.Collections.Generic.List[object]'
    $white = New-Object 'System.Collections.Generic.List[object]'
    for ($y = 0; $y -lt $side; $y++) {
        for ($x = 0; $x -lt $side; $x++) {
            $p = $bmp.GetPixel($x, $y)
            $dB = [Math]::Pow($p.R - $bg.R, 2) + [Math]::Pow($p.G - $bg.G, 2) + [Math]::Pow($p.B - $bg.B, 2)
            $dI = [Math]::Pow($p.R - $ink.R, 2) + [Math]::Pow($p.G - $ink.G, 2) + [Math]::Pow($p.B - $ink.B, 2)
            $dP = [Math]::Pow($p.R - $paint.R, 2) + [Math]::Pow($p.G - $paint.G, 2) + [Math]::Pow($p.B - $paint.B, 2)
            if ($dB -le $dI -and $dB -le $dP) { continue }
            if ($dP -lt $dI) { $yellow.Add(@($x, $y)) } else { $white.Add(@($x, $y)) }
        }
    }
    $bmp.Save((Join-Path $env:TEMP "powerpanes-swap-$scale.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()

    $gap = [double]::MaxValue
    $where = ''
    foreach ($a in $yellow) {
        foreach ($b in $white) {
            $dx = $a[0] - $b[0]; $dy = $a[1] - $b[1]
            $d = $dx * $dx + $dy * $dy
            if ($d -lt $gap) { $gap = $d; $where = "$($a[0]),$($a[1]) to $($b[0]),$($b[1])" }
        }
    }
    $gap = [Math]::Round([Math]::Sqrt($gap), 2)

    "=== at $scale% (cell $bigCell logical = ${px}px) ==="
    Check "the arrows are drawn ($($yellow.Count) px)" ($yellow.Count -gt 40) "True"
    Check "the shapes are drawn ($($white.Count) px)" ($white.Count -gt 40) "True"
    Check "nothing yellow is within ${least}px of a shape (gap $gap)" ($gap -ge $least) "True"
    "        closest: $where (0,0 is the top-left of the cell)"
    $png = Join-Path $env:TEMP "powerpanes-swap-$scale.png"
    "        $png"
}

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
