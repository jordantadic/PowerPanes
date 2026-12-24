#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-play.ps1
#
# Tests the PowerPlay animation list by READING PIXELS off the divider lines, and by
# driving the mouse handler rather than the selection methods.
#
# Both halves are here because of the same lesson the picture strip taught: a test that
# asks the control what it thinks would have passed on every broken version of it. The
# dividers are a PAINT change -- the only honest question is what color ended up on which
# pixel -- and "clicking empty space deselects" is a question about OnMouseDown, not about
# ClearPicked, which worked all along.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $env:TEMP ('pp-play-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$inst = [Reflection.BindingFlags]'Instance,NonPublic,Public'
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'
$make = [Reflection.BindingFlags]'Instance,NonPublic,Public,CreateInstance'

$themeT = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme', $true)
$theme  = $themeT.GetMethod('Current', $stat).Invoke($null, @())
$listT  = $asm.GetType('PowerPanes.AddIn.Panes.AnimationList', $true)
$rowT   = $asm.GetType('PowerPanes.AddIn.Panes.AnimationList+Row', $true)
$iconT  = $asm.GetType('PowerPanes.AddIn.Panes.Icon', $true)

$list = [Activator]::CreateInstance($listT, $make, $null, @($theme), $null)
$list.Width = 320

# Triggers: 1 = On click, 2 = With previous, 3 = After previous.
#
# FOUR ROWS, AND THE ORDER IS THE TEST. Row 0 never draws a divider (nothing above it to
# divide from), so the three cases have to sit at rows 1, 2 and 3.
$want = @(1, 1, 2, 3)
$listOfRow = [System.Collections.Generic.List[object]].GetGenericTypeDefinition().MakeGenericType($rowT)
$rows = [Activator]::CreateInstance($listOfRow)
foreach ($t in $want) {
    $r = [Activator]::CreateInstance($rowT, $make, $null, @(), $null)
    $rowT.GetField('Shape', $inst).SetValue($r, "Shape $t")
    $rowT.GetField('Trigger', $inst).SetValue($r, [int]$t)
    $rowT.GetField('Delay', $inst).SetValue($r, "0.0")
    $rowT.GetField('Duration', $inst).SetValue($r, "0.5")
    $rowT.GetField('Effect', $inst).SetValue($r, [Enum]::Parse($iconT, 'EffectFade'))
    $rowT.GetField('Start', $inst).SetValue($r, [Enum]::Parse($iconT, 'StartOnClick'))
    $rows.Add($r)
}
# ONE ARGUMENT, PASSED AS AN ARRAY OF ONE. PowerShell unrolls @($rows) into the List's own
# elements, so Invoke sees four arguments and reports a parameter count mismatch.
$one = [object[]]::new(1); $one[0] = $rows
$listT.GetMethod('SetRows', $inst).Invoke($list, $one)

# RowHeight IS INTERNAL, so $list.RowHeight is $null and reads as 0 -- which made every
# scan line land at y=1 and every divider report absent. Reflection, like everything else
# this harness touches.
$rowHeight = [int]$listT.GetProperty('RowHeight', $inst).GetValue($list, $null)
$fails = 0
"PowerPlay: $($rows.Count) rows at ${rowHeight}px"

function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

$bmp = New-Object System.Drawing.Bitmap $list.Width, $list.Height
$list.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle 0,0,$list.Width,$list.Height))

$muted  = $themeT.GetField('Muted', $inst).GetValue($theme)
$back   = $themeT.GetField('Background', $inst).GetValue($theme)
$border = $themeT.GetField('FieldBorder', $inst).GetValue($theme)
function Dist($a, $b) {
    return [Math]::Abs($a.R - $b.R) + [Math]::Abs($a.G - $b.G) + [Math]::Abs($a.B - $b.B)
}
$argFour = [object[]]::new(1); $argFour[0] = [int]4
$scale4 = $themeT.GetMethod('S', $inst).Invoke($theme, $argFour)

# Walks the separator line across the row and MEASURES ITS RUN LENGTHS. A solid line is
# all ink; no line is all background; anything else is reported as "dash:<on>/<off>".
#
# COUNTING INK AND GAPS WAS NOT ENOUGH, which is the whole reason this got rewritten. The
# owner corrected dotted to dashed on 2026-12-03, and a 1-on-1-off dot pattern and a
# 3-on-3-off dash pattern both come out as "a mix" -- so the old check would have passed
# on the code it was written for and on the code it was meant to replace. The run length
# IS the difference between the two, so the run length is what gets measured.
#
# INK IS "NOT THE BACKGROUND", NOT "CLOSE TO MUTED". The list paints with
# SmoothingMode.AntiAlias, so a 1px horizontal line at an integer y is spread over two
# scanlines at about half alpha each -- in the dark theme that lands exactly halfway
# between Muted and Background, and a nearest-color test counted the whole line as gaps.
function Scan([int]$index) {
    $y = 1 + $index * $rowHeight
    $ink = 0; $gap = 0; $run = 0; $hole = 0
    $runs = New-Object System.Collections.ArrayList
    $gaps = New-Object System.Collections.ArrayList
    for ($x = $scale4 + 1; $x -lt $list.Width - $scale4 - 1; $x++) {
        # THE PIXEL GOES INTO A VARIABLE FIRST. `Dist $bmp.GetPixel($x, $y) $back` in
        # argument mode does not call the method -- PowerShell reads it as two arguments
        # and Dist compares nonsense, silently, reporting every line as absent.
        $p = $bmp.GetPixel($x, $y)
        $d = Dist $p $back
        if ($d -gt 24) {
            $ink++; $run++
            if ($hole -gt 0) { $null = $gaps.Add($hole); $hole = 0 }
        } else {
            $gap++; $hole++
            if ($run -gt 0) { $null = $runs.Add($run); $run = 0 }
        }
    }
    if ($ink -eq 0) { return "none" }
    if ($gap -le 2) { return "solid" }
    # THE MOST COMMON RUN, NOT THE LONGEST. The scan starts a pixel inside the line and
    # stops a pixel short of its end, so the first and last run are clipped by the
    # measurement itself -- taking the longest would report whatever the clipping did.
    $onRun  = ($runs | Group-Object | Sort-Object Count -Descending | Select-Object -First 1).Name
    $offRun = ($gaps | Group-Object | Sort-Object Count -Descending | Select-Object -First 1).Name
    return "dash:$onRun/$offRun"
}

"=== the dividers ==="
Check "row 0, nothing above it" (Scan 0) "none"
Check "On click draws a solid line" (Scan 1) "solid"
Check "With previous draws nothing" (Scan 2) "none"
# 3 ON AND 5 OFF, not 3 and 3 (owner, 2026-12-04: "can you space out the gaps between the
# dashes in the dashed lines a bit more"). The ON run is what makes it read as a dash and
# did not move; only the gap did.
Check "After previous is dashed, 3 on and 5 off" (Scan 3) "dash:3/5"

# AND THE SAME COLOR, WHICH WAS THE ACTUAL REQUEST. The After Previous line used to be
# FieldBorder, a fainter gray, so "dotted" on its own would have passed on the old code
# too. The strongest pixel on each line is compared, because antialiasing means no pixel
# carries the pen's color exactly.
function InkAt([int]$index) {
    $y = 1 + $index * $rowHeight
    $best = $null; $far = -1
    for ($x = $scale4 + 1; $x -lt $list.Width - $scale4 - 1; $x++) {
        $p = $bmp.GetPixel($x, $y)
        $d = Dist $p $back
        if ($d -gt $far) { $far = $d; $best = $p }
    }
    return $best
}
$inkClick = InkAt 1
$inkAfter = InkAt 3
Check "both lines are the same color" ((Dist $inkClick $inkAfter) -le 2) "True"
Check "nearer Muted than FieldBorder" `
      ((Dist $inkClick $muted) -lt (Dist $inkClick $border)) "True"
$bmp.Dispose()

"=== clicking past the last row ==="
$down = $listT.GetMethod('OnMouseDown', $inst)
$picked = $listT.GetProperty('PickedRows', $inst)
$two = [object[]]::new(2); $two[0] = [int]1; $two[1] = [int]2
$listT.GetMethod('PickRange', $inst).Invoke($list, $two)
Check "two rows picked to begin with" ($picked.GetValue($list).Count) 2

# Below every row. The control is exactly rows*RowHeight+2 tall, so this is the sliver at
# the bottom -- the rest of "off in space" belongs to PlayPane's scroll host, which clears
# the same way.
$below = New-Object System.Windows.Forms.MouseEventArgs ([System.Windows.Forms.MouseButtons]::Left), 1, 60, ($rowHeight * 4 + 1), 0
$argBelow = [object[]]::new(1); $argBelow[0] = [System.Windows.Forms.MouseEventArgs]$below
$down.Invoke($list, $argBelow)
Check "pressing below them lets go" ($picked.GetValue($list).Count) 0

# And a press ON a row still picks, which is the thing the change could have broken.
$onRow = New-Object System.Windows.Forms.MouseEventArgs ([System.Windows.Forms.MouseButtons]::Left), 1, 60, ($rowHeight * 2 + 4), 0
$argOn = [object[]]::new(1); $argOn[0] = [System.Windows.Forms.MouseEventArgs]$onRow
$down.Invoke($list, $argOn)
Check "pressing on a row still picks it" ($picked.GetValue($list).Count) 1

"=== the new shape icons ==="
# A MISSING `case` IN Icons.Draw IS SILENT: the switch falls through, nothing is drawn, and
# the button is simply blank. Both new glyphs are drawn into a bitmap and their ink counted.
$iconsT = $asm.GetType('PowerPanes.AddIn.Panes.Icons', $true)
$drawIcon = $iconsT.GetMethod('Draw', $stat)
# THE CELL HAS TO BE THE SIZE THE STRIP ACTUALLY USES. Icons.Draw divides the cell back
# down by the theme scale and DrawCore then insets it by 4 on every side, so a 16px cell at
# 150% leaves a 3x3 box -- in which a rectangle of Width-1 by Height-3 is zero pixels tall
# and draws nothing at all. The first version of this check read that as two missing
# glyphs. The Shapes strip uses Cell = 26, so that is what is measured.
$argCell = [object[]]::new(1); $argCell[0] = [int]26
$cell = [int]$themeT.GetMethod('S', $inst).Invoke($theme, $argCell)
$canvas = $cell + 8

function Render([string]$name) {
    $b = New-Object System.Drawing.Bitmap $canvas, $canvas
    $g = [System.Drawing.Graphics]::FromImage($b)
    $g.Clear([System.Drawing.Color]::White)
    $a = [object[]]::new(5)
    $a[0] = $g
    $a[1] = [Enum]::Parse($iconT, $name)
    # [System.Drawing.Rectangle] ON THE WAY IN. New-Object hands back a PSObject wrapper
    # and reflection will not unwrap it for a value type.
    $a[2] = [System.Drawing.Rectangle](New-Object System.Drawing.Rectangle 4,4,$cell,$cell)
    $a[3] = [System.Drawing.Color]::Black
    $a[4] = $theme
    # $null = ..., because a reflected void call still puts $null on the pipeline and the
    # function would return an ARRAY of $null and the count.
    $null = $drawIcon.Invoke($null, $a)
    $g.Dispose()
    return $b
}

function Count([string]$name, [int]$below) {
    $b = Render $name
    $hits = 0
    for ($x = 0; $x -lt $canvas; $x++) { for ($y = 0; $y -lt $canvas; $y++) {
        if ($b.GetPixel($x, $y).R -lt $below) { $hits++ }
    } }
    $b.Dispose()
    return $hits
}

# STROKES ONLY. 160 counts a line and not a wash: Icons.Draw's `faint` brush is alpha 90,
# which lands at R=165 over white and is deliberately NOT ink.
function Ink([string]$name) { return (Count $name 160) }

# ANYTHING THAT IS NOT PAPER, which is what a filled glyph has to be measured by. The
# first cut of the Produce Spotlight check used Ink and read 153 against the aim glyph's
# 149 -- the sheet it exists to draw was invisible to the measurement, so a glyph that
# drew nothing but its outline would have passed.
function Shade([string]$name) { return (Count $name 250) }
# The rounded rectangle is the nearest existing glyph, so it sets the scale for what a
# plausible amount of ink looks like.
$reference = [int](Ink 'ShapeRounded')
"ink: rounded=$reference rect=$([int](Ink 'ShapeRect')) textbox=$([int](Ink 'ShapeTextBox')) oval=$([int](Ink 'ShapeOval'))"
$inkRect = [int](Ink 'ShapeRect')
$inkText = [int](Ink 'ShapeTextBox')
Check "Rectangle draws something" ($inkRect -gt ($reference / 3)) "True"
Check "Text box draws something" ($inkText -gt ($reference / 3)) "True"
Check "and they are not the same glyph" ($inkRect -ne $inkText) "True"

"=== the spotlight glyphs ==="
$inkAim  = [int](Ink 'SpotlightAim')
$inkMake = [int](Ink 'SpotlightMake')
"ink: aim=$inkAim make=$inkMake"
Check "Position Spotlight draws something" ($inkAim -gt ($reference / 3)) "True"
Check "Produce Spotlight draws something" ($inkMake -gt ($reference / 3)) "True"
# THE FILLED ONE MUST BE THE FILLED ONE. Both are a rounded rectangle in a box, and the
# only thing telling them apart is that Produce shades the sheet around the hole -- so if
# the FillMode.Alternate winding were wrong, the hole would fill instead and the two
# glyphs would still both "draw something".
$shadeAim  = [int](Shade 'SpotlightAim')
$shadeMake = [int](Shade 'SpotlightMake')
"shaded area: aim=$shadeAim make=$shadeMake"
Check "and the produced one shades the sheet" ($shadeMake -gt ($shadeAim * 2)) "True"

# THE HOLE HAS TO BE A HOLE. Both glyphs are a rounded rectangle inside a box, and the
# only thing that distinguishes them is which side of that rectangle gets shaded. Get
# FillMode.Alternate wrong and the rectangle fills while the sheet stays clear -- the
# inverse picture, still "drawing something", still shading more than the aim glyph.
$made = Render 'SpotlightMake'
$mid = [int]($canvas / 2)
$middle = $made.GetPixel($mid, $mid)

# A WALL, A HOLE, A WALL -- read off the middle row rather than from a pixel worked out
# by hand. The first cut sampled canvas/6, which is outside the sheet altogether, so it
# measured the paper and reported the glyph broken. Scanning says what is there.
$walls = New-Object System.Collections.ArrayList
$run = 0
for ($x = 0; $x -lt $canvas; $x++) {
    if ($made.GetPixel($x, $mid).R -lt 240) { $run++ }
    elseif ($run -gt 0) { $null = $walls.Add($run); $run = 0 }
}
if ($run -gt 0) { $null = $walls.Add($run) }
$made.Dispose()
"middle row of the produced glyph: $($walls -join ', ') shaded run(s)"
Check "the middle of it is clear" ($middle.R -gt 240) "True"
Check "with a shaded wall each side" ($walls.Count) 2
Check "and each wall is a sheet, not a line" `
      ((($walls | Measure-Object -Minimum).Minimum) -ge 3) "True"

"=== the orange nudge ==="
# The nudged tile must be ORANGE and not the pane's Accent blue, which is what it was
# before. Sampled just inside the tile, clear of the glyph and the label.
$tileT = $asm.GetType('PowerPanes.AddIn.Panes.TileStrip', $true)
$strip = [Activator]::CreateInstance($tileT, $make, $null, @($theme), $null)
# Tips.New TAKES THE THEME NOW. It used to take nothing; since the tooltips became
# owner-drawn (PaneTip) they have to be told what the pane's colours are, and reflection
# reports that as a bare "Parameter count mismatch" with no hint of which call it means.
$tip = $asm.GetType('PowerPanes.AddIn.Panes.Tips', $true).GetMethod('New', $stat).Invoke($null, @($theme))
$items = [object[]]::new(6)
$items[0] = [Enum]::Parse($iconT, 'Roadmap');     $items[1] = "One"; $items[2] = "one"
$items[3] = [Enum]::Parse($iconT, 'GridCenter');  $items[4] = "Two"; $items[5] = "two"
$setItems = $tileT.GetMethod('SetItems', $inst)
$si = [object[]]::new(2); $si[0] = $tip; $si[1] = $items
$null = $setItems.Invoke($strip, $si)
$strip.Width = 240
$strip.Height = [int]$tileT.GetField('Height2Line', $stat).GetValue($null) * 2

$nudgeP = $tileT.GetProperty('Nudge', $inst)
$boundsM = $tileT.GetMethod('TileBounds', $inst)
$nudgeCol = $themeT.GetField('Nudge', $inst).GetValue($theme)
$accent = $themeT.GetField('Accent', $inst).GetValue($theme)

function TilePixel() {
    $b = New-Object System.Drawing.Bitmap $strip.Width, $strip.Height
    $strip.DrawToBitmap($b, [System.Drawing.Rectangle](New-Object System.Drawing.Rectangle 0,0,$strip.Width,$strip.Height))
    $one = [object[]]::new(1); $one[0] = [int]1
    $r = $boundsM.Invoke($strip, $one)
    # Two pixels in from the left edge and a third of the way down: inside the border,
    # above the glyph.
    $p = $b.GetPixel($r.Left + 4, $r.Top + 3)
    $b.Dispose()
    return $p
}

$nudgeP.SetValue($strip, [int]-1, $null)
$plain = TilePixel
$nudgeP.SetValue($strip, [int]1, $null)
$lit = TilePixel

Check "a nudged tile changes color" ((Dist $plain $lit) -gt 12) "True"
Check "and it is orange, not Accent" `
      ((Dist $lit $nudgeCol) -lt (Dist $lit $accent)) "True"

"=== the next-step tooltip ==="
# THE TIP DOES NOT FOLLOW THE THEME, so its readability is arithmetic rather than taste:
# a bright orange with dark text. GlyphButton.Blend weights its FIRST argument, which is
# easy to read backwards and did produce a near-black tip with a near-white border on the
# first cut of this. WCAG contrast, measured.
$loudT = $asm.GetType('PowerPanes.AddIn.Panes.LoudTip', $true)
$loud = [Activator]::CreateInstance($loudT, $make, $null, @($theme), $null)
$fill = $loudT.GetField('_fill', $inst).GetValue($loud)
$edge = $loudT.GetField('_edge', $inst).GetValue($loud)
$ink  = $loudT.GetField('_ink', $inst).GetValue($loud)

function Lum($c) {
    $v = @()
    foreach ($ch in @($c.R, $c.G, $c.B)) {
        $x = $ch / 255.0
        if ($x -le 0.03928) { $v += $x / 12.92 } else { $v += [Math]::Pow(($x + 0.055) / 1.055, 2.4) }
    }
    return 0.2126 * $v[0] + 0.7152 * $v[1] + 0.0722 * $v[2]
}
$hi = [Math]::Max((Lum $fill), (Lum $ink))
$lo = [Math]::Min((Lum $fill), (Lum $ink))
$contrast = ($hi + 0.05) / ($lo + 0.05)
Check "the tip text clears 4.5 to 1" ($contrast -ge 4.5) "True"
"  (contrast {0:N2} to 1, fill {1},{2},{3})" -f $contrast, $fill.R, $fill.G, $fill.B

# The border has to differ from the fill, or the rim disappears into it.
Check "the border stands out from the fill" ((Dist $edge $fill) -gt 60) "True"
# ...and the fill is actually ORANGE: red well above green, green well above blue.
$orange = ($fill.R -gt $fill.G + 60) -and ($fill.G -gt $fill.B + 60)
Check "the fill is orange" $orange "True"
$loud.Dispose()

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
