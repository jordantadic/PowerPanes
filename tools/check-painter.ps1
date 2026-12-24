#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-painter.ps1
#
# Measures the Copy & Paste section's layout: all four tools in one row across the top at
# 150% of an ordinary cell, with the six ticks in two rows underneath.
#
# WHY A HARNESS FOR A LAYOUT. Two claims here are arithmetic rather than taste, and both
# are the kind that look fine in a screenshot and wrong on the screen.
#
#   1. THE FOUR BUTTONS ARE EVENLY SPACED. They are two IconStrips side by side, so the
#      gaps inside a strip come from IconStrip.Gap and the seam in the middle comes from
#      RowStack's own. Those are two different numbers in two different files that happen
#      to agree, and nothing but this check would notice if one of them moved or started
#      being scaled.
#
#   2. THE SECTION FITS THE PANE'S FLOOR. The owner measured 285px as the width he wants
#      (FormatPane.FloorWidth) and reported that the old layout cropped "Format" and
#      swallowed "Name" there. A RowStack lays its children out left to right at fixed
#      widths and lets the last one run off the end -- it does not wrap and it does not
#      complain -- so a row wider than its pane loses its TAIL, silently. Comparing the
#      width this section asks for against the width it will get is the only thing that
#      catches that before the owner does.
#
# Checked at all three button scales, because every size above goes through the owner's
# scale and S(33) is not S(22) * 1.5 at every one of them.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $env:TEMP ('pp-painter-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$inst = [Reflection.BindingFlags]'Instance,NonPublic,Public'
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'
$make = [Reflection.BindingFlags]'Instance,NonPublic,Public,CreateInstance'

$themeT   = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme', $true)
$sectionT = $asm.GetType('PowerPanes.AddIn.Panes.PainterSection', $true)
$labeledT = $asm.GetType('PowerPanes.AddIn.Panes.LabeledSection', $true)
$stripT   = $asm.GetType('PowerPanes.AddIn.Panes.IconStrip', $true)
$stackT   = $asm.GetType('PowerPanes.AddIn.Panes.RowStack', $true)
$formatT  = $asm.GetType('PowerPanes.AddIn.Panes.FormatPane', $true)

# PreferredWidth and RowHeight are declared on the BASE class and are not public, and
# GetProperty does not walk base types for non-public members -- asking PainterSection
# for them returns $null, which reads as a width of zero and passes every comparison.
$widthP  = $labeledT.GetProperty('PreferredWidth', $inst)
$rowHP   = $labeledT.GetProperty('RowHeight', $inst)
$stackWP = $stackT.GetProperty('PreferredWidth', $inst)
$countP  = $stripT.GetProperty('Count', $inst)
$gapF    = $stripT.GetField('Gap', $inst)
$scaleM  = $themeT.GetMethod('S', $inst)

# Consts are compile-time, so there is no value to read off an instance; the metadata is
# the only place they exist.
$stackGap = [int]$stackT.GetField('Gap', $stat).GetRawConstantValue()
$bigCell  = [int]$sectionT.GetField('BigCell', $stat).GetRawConstantValue()
$bigGap   = [int]$sectionT.GetField('BigGap', $stat).GetRawConstantValue()
$floor    = [int]$formatT.GetField('FloorWidth', $stat).GetRawConstantValue()

$fails = 0
function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

# NOT "Measure". `measure` is a built-in ALIAS for Measure-Object, and an alias BEATS a
# function in PowerShell's command precedence -- so `Measure 100` silently piped the
# number 100 into Measure-Object and handed back a measurement object. Every property
# read off it was empty, which reported the whole block as missing while it was sitting
# there. Verb-Noun, like every other helper in this repo.
function Read-Layout([int]$scale) {
    $theme = $themeT.GetMethod('Current', $stat).Invoke($null, @())
    $themeT.GetField('Scale', $inst).SetValue($theme, [int]$scale)
    $section = [Activator]::CreateInstance($sectionT, $make, $null, @($theme), $null)

    $arg = [object[]]::new(1)
    $arg[0] = [int]$floor
    $scaledFloor = [int]$scaleM.Invoke($theme, $arg)
    $arg[0] = [int]$bigCell
    $cell = [int]$scaleM.Invoke($theme, $arg)

    # THE WIDTH THE SECTION WILL REALLY GET: the pane's floor, less the scrollbar and the
    # inset PaneHost.WidthFor allows for. Laying it out at some other width would measure
    # a layout nobody ever sees.
    $content = $scaledFloor - 18
    $section.Width = $content

    # TYPE NAMES, NOT Type.IsInstanceOfType. PowerShell hands a control out of a
    # ControlCollection wrapped in a PSObject, and IsInstanceOfType answers False for
    # every one of them -- so the first cut of this reported the whole block missing
    # while the controls were sitting right there.
    $stacks = @()
    foreach ($c in $section.Controls) { if ($c.GetType().Name -eq 'RowStack') { $stacks += $c } }
    $stacks = @($stacks | Sort-Object Top)

    $strips = @()
    if ($stacks.Count -gt 0) {
        foreach ($c in $stacks[0].Controls) { if ($c.GetType().Name -eq 'IconStrip') { $strips += $c } }
    }
    $strips = @($strips | Sort-Object Left)

    return [pscustomobject]@{
        Scale = $scale; Section = $section; Theme = $theme
        RowH = [int]$rowHP.GetValue($section, $null)
        Stacks = $stacks; Strips = $strips
        Content = $content; Cell = $cell
        Width = [int]$widthP.GetValue($section, $null)
    }
}

foreach ($scale in @(100, 125, 150)) {
    $m = Read-Layout $scale
    "=== at $scale% (ordinary row $($m.RowH)px, tool cell $($m.Cell)px) ==="

    Check "three rows: the tools and two rows of ticks" $m.Stacks.Count 3
    Check "two strips in the top row" $m.Strips.Count 2
    $cells = @($m.Strips | ForEach-Object { [int]$countP.GetValue($_, $null) })
    Check "four buttons between them" (($cells | Measure-Object -Sum).Sum) 4

    # THE CLAIM: 150% of an ordinary cell, at every scale's rounding.
    Check "the tools are as tall as their cell" $m.Strips[0].Height $m.Cell
    $ratio = [Math]::Round($m.Cell / $m.RowH, 2)
    Check "which is about 150% of an ordinary row ($ratio)" ($ratio -ge 1.45 -and $ratio -le 1.55) "True"
    Check "both strips are the same height" ($m.Strips[0].Height -eq $m.Strips[1].Height) "True"
    Check "and sit on the same line" ($m.Strips[0].Top -eq $m.Strips[1].Top) "True"

    # EVENLY SPACED, which is two numbers from two files agreeing.
    $inner = [int]$gapF.GetValue($m.Strips[0])
    $seam = $m.Strips[1].Left - $m.Strips[0].Right
    Check "the gap inside a strip matches the seam between them" "$inner,$seam" "$bigGap,$stackGap"

    # The ticks are UNDER the tools now, not beside them -- which is the whole change.
    Check "the ticks are below the tools" ($m.Stacks[1].Top -ge $m.Stacks[0].Bottom) "True"
    Check "and both tick rows start where the tools do" `
        (($m.Stacks[1].Left -eq $m.Stacks[0].Left) -and ($m.Stacks[2].Left -eq $m.Stacks[0].Left)) "True"

    # THE OWNER'S COMPLAINT, AS A MEASUREMENT. A row wider than its pane loses its tail.
    foreach ($i in 0..2) {
        $need = [int]$stackWP.GetValue($m.Stacks[$i], $null)
        $room = $m.Stacks[$i].Width
        Check "row $($i + 1) fits at ${floor}px ($need of $room)" ($need -le $room) "True"
    }
    "        section wants $($m.Width)px; at the ${floor}px floor it gets $($m.Content)px"
    Check "the whole section fits the floor" ($m.Width -le $m.Content) "True"
    $m.Section.Dispose()
}

"=== a picture of it, at the owner's 150% ==="
$m = Read-Layout 150
$png = Join-Path $env:TEMP 'powerpanes-painter.png'
$b = New-Object System.Drawing.Bitmap $m.Section.Width, $m.Section.Height
$m.Section.DrawToBitmap($b, [System.Drawing.Rectangle](New-Object System.Drawing.Rectangle 0,0,$m.Section.Width,$m.Section.Height))
$b.Save($png, [System.Drawing.Imaging.ImageFormat]::Png)
$b.Dispose()
"        $png  ($($m.Section.Width) x $($m.Section.Height))"
$m.Section.Dispose()

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
