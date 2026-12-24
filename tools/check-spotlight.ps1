#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-spotlight.ps1
#
# Drives Position Spotlight and Produce Spotlight against a COPY of the owner's own
# example deck, in a PowerPoint this script starts and quits itself.
#
# IT HAS TO BE LIVE. Every line of SpotlightCommand is a COM call -- a slide export, a
# duplicate, a ribbon Subtract, a z-order, an animation trigger -- and none of them can be
# checked by reasoning about the code. The one premise the whole design rests on (that a
# slide export renders a video as its POSTER frame, so the next slide's export is the
# frame this slide freezes on) is a fact about PowerPoint and nothing else.
#
# A COPY, NEVER HIS FILE. The deck is opened from the temp folder and closed with
# Saved = true, so nothing is written back anywhere.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -TypeDefinition @'
using System; using System.Drawing; using System.Runtime.InteropServices;
public static class Stamp {
    [DllImport("user32.dll")] static extern IntPtr LoadCursor(IntPtr h, int name);
    [DllImport("user32.dll")] static extern bool DrawIconEx(IntPtr hdc, int x, int y, IntPtr icon,
        int cx, int cy, int step, IntPtr brush, int flags);
    public static void On(Bitmap bmp, string which, int x, int y, int size) {
        IntPtr cur = LoadCursor(IntPtr.Zero, which == "hand" ? 32649 : 32512);
        using (Graphics g = Graphics.FromImage(bmp)) {
            IntPtr hdc = g.GetHdc();
            try { DrawIconEx(hdc, x, y, cur, size, size, 0, IntPtr.Zero, 0x0003); }
            finally { g.ReleaseHdc(hdc); }
        }
    }
}
'@ -ReferencedAssemblies System.Drawing
$source = $env:POWERPANES_SPOTLIGHT_DECK
if (-not $source -or -not (Test-Path $source)) {
    "Set POWERPANES_SPOTLIGHT_DECK to the full path of the example Spotlight deck first."
    exit 2
}

$work = Join-Path $env:TEMP ('pp-spotlight-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$copy = Join-Path $work 'spotlight-test.pptx'
Copy-Item $source $copy

$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $work 'PowerPanes.AddIn.dll'
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'
$cmdT = $asm.GetType('PowerPanes.AddIn.VideoSegments.SpotlightCommand', $true)
$position = $cmdT.GetMethod('Position', $stat)
$produce  = $cmdT.GetMethod('Produce', $stat)

$fails = 0
function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}
function Call($method, $app) {
    $a = [object[]]::new(1); $a[0] = $app
    return $method.Invoke($null, $a)
}

$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
$deck = $null
try {
    $deck = $pp.Presentations.Open($copy, 0, 0, -1)
    "opened a copy: $($deck.Slides.Count) slides, $([int]$deck.PageSetup.SlideWidth) x $([int]$deck.PageSetup.SlideHeight) pt"

    # Produce must refuse a slide that already carries a Spotlight, rather than stack a
    # second sheet of 50% black on the first -- which reads as 75% and looks like a
    # rendering fault rather than two shapes.
    #
    # THE PRECONDITION IS BUILT HERE, NOT BORROWED FROM THE DECK. This check used to rely
    # on slide 1 of the owner's example already having one, and it silently became a
    # different test the day he saved that deck without it: Produce then refused for the
    # unrelated reason that there was nothing to cut out of, the message did not match,
    # and the check failed with no hint that its premise had moved. A check that asserts
    # its own setup cannot rot like that.
    $pp.ActiveWindow.View.GotoSlide(1) | Out-Null
    $slide = $deck.Slides(1)
    $decoy = $slide.Shapes.AddShape(5, 100, 100, 100, 100)   # msoShapeRoundedRectangle
    $decoy.Name = 'Spotlight'
    $refused = $false
    try { Call $produce $pp } catch { $refused = "$($_.Exception.InnerException.Message)" -like '*already has a shape called Spotlight*' }
    Check "Produce refuses a slide that already has one" $refused "True"

    # Strip slide 1 back to the video and the gradient, which is what a freshly split
    # slide looks like, and build a spotlight on it from nothing.
    $slide = $deck.Slides(1)
    for ($i = $slide.Shapes.Count; $i -ge 1; $i--) {
        if ($slide.Shapes($i).Name -eq 'Spotlight') { $slide.Shapes($i).Delete() }
    }
    $before = $slide.Shapes.Count
    "slide 1 stripped to $before shape(s)"

    "=== Position Spotlight ==="
    $report = Call $position $pp
    ($report -split "`n")[0..2] | ForEach-Object { "        $_" }
    $guide = $null; $aim = $null
    foreach ($sh in $slide.Shapes) {
        if ($sh.Name -eq 'Spotlight Guide') { $guide = $sh }
        if ($sh.Name -eq 'Spotlight Aim')   { $aim = $sh }
    }
    Check "it laid a frame on the slide" ($guide -ne $null) "True"
    Check "full bleed" ("$([int]$guide.Left),$([int]$guide.Top),$([int]$guide.Width)") "0,0,$([int]$deck.PageSetup.SlideWidth)"
    Check "and armed a shape to drag" ($aim -ne $null) "True"
    Check "which is on top of the frame" ($aim.ZOrderPosition -gt $guide.ZOrderPosition) "True"
    Check "orange at 25%" ("$([int]$aim.Fill.ForeColor.RGB),$([Math]::Round($aim.Fill.Transparency,2))") "27647,0.25"
    Check "with no outline" ([int]$aim.Line.Visible) 0
    # SQUARE, AND 2.5 INCHES. Square is the load-bearing half: the yellow adjustment handle
    # turns a square rounded rectangle into a circle and anything else into a stadium.
    Check "2.5 inches square" ("$([Math]::Round($aim.Width,1))x$([Math]::Round($aim.Height,1))") "180x180"
    Check "with the instruction in it" ($aim.TextFrame.TextRange.Text -like '*area of focus*') "True"

    # Move it somewhere specific, the way he would.
    $aim.Left = 120; $aim.Top = 90; $aim.Width = 420; $aim.Height = 260

    "=== Produce Spotlight ==="
    $report = Call $produce $pp
    ($report -split "`n")[0] | ForEach-Object { "        $_" }
    $spot = $null; $guide = $null
    foreach ($sh in $slide.Shapes) {
        if ($sh.Name -eq 'Spotlight')       { $spot = $sh }
        if ($sh.Name -eq 'Spotlight Guide') { $guide = $sh }
    }
    Check "the frame is gone" ($guide -eq $null) "True"
    Check "there is a Spotlight" ($spot -ne $null) "True"
    Check "it covers the whole slide" ("$([int]$spot.Left),$([int]$spot.Top),$([int]$spot.Width)") "0,0,$([int]$deck.PageSetup.SlideWidth)"
    Check "black" ([int]$spot.Fill.ForeColor.RGB) 0
    Check "at 50%" ([Math]::Round($spot.Fill.Transparency, 2)) 0.5
    Check "no outline" ([int]$spot.Line.Visible) 0
    Check "front of the z-order" ($spot.ZOrderPosition) $slide.Shapes.Count
    Check "and no leftover sheet or aim" ($slide.Shapes.Count) ($before + 1)

    # IT MUST BE A FREEFORM WITH A HOLE, not a rectangle. msoFreeform is 5, and that is
    # the one thing that says the Subtract actually ran rather than quietly doing nothing.
    Check "it is a freeform, so the subtract ran" ([int]$spot.Type) 5

    $effect = $null
    for ($i = 1; $i -le $slide.TimeLine.MainSequence.Count; $i++) {
        $e = $slide.TimeLine.MainSequence($i)
        if ($e.Shape.Id -eq $spot.Id) { $effect = $e; $index = $i }
    }
    Check "it has an animation" ($effect -ne $null) "True"
    Check "After Previous" ([int]$effect.Timing.TriggerType) 3
    Check "half a second" ([Math]::Round($effect.Timing.Duration, 2)) 0.5
    Check "and it runs after the video" ($index -gt 1) "True"

    # ABOVE THE GRADIENT BAR, NOT BELOW IT. AddEffect appends and the bar is already
    # there, so a new effect lands last -- and since both are After Previous, last means
    # the spotlight waits for the bar to fly in before it starts.
    $barAt = 0
    for ($i = 1; $i -le $slide.TimeLine.MainSequence.Count; $i++) {
        $e = $slide.TimeLine.MainSequence($i)
        if ($e.Shape.Name -eq 'Gradient (bottom)') { $barAt = $i; break }
    }
    Check "there is a gradient bar to order against" ($barAt -gt 0) "True"
    if ($barAt -gt 0) { Check "the spotlight comes before the gradient bar" ($index -lt $barAt) "True" }

    $png = Join-Path $work 'slide1.png'
    $slide.Export($png, "PNG", 960, 540)
    "        rendered: $png"

    # ================================================================ the pointer placement
    #
    # THE ONE THING THE RUN ABOVE CANNOT PROVE. His example deck has no live mouse pointer
    # in any chapter's opening frame -- the only arrow in them is a toolbar's select
    # tool, which the dropdown rule now rejects on purpose. So the chain from "a pointer at
    # these pixels" to "the shape's centre at these points" has never been exercised, and
    # it is arithmetic across three coordinate systems: image pixels, the export's scale,
    # and slide points.
    #
    # So a frame is MADE: a plain picture with a real Windows cursor stamped at a known
    # fraction of it, laid full bleed on a new last slide. Position Spotlight on the slide
    # before it then exports that slide as its guide -- the no-video path -- searches it,
    # and must put the shape's centre on the stamped hotspot.
    "`n=== the pointer placement, on a frame with a cursor planted at a known spot ==="
    $sw = [double]$deck.PageSetup.SlideWidth
    $shH = [double]$deck.PageSetup.SlideHeight
    $shareX = 0.30; $shareY = 0.62

    $plant = New-Object Drawing.Bitmap -ArgumentList 1920, ([int][Math]::Round(1920 * $shH / $sw))
    $gp = [Drawing.Graphics]::FromImage($plant)
    $gp.Clear([Drawing.Color]::FromArgb(255, 236, 238, 242))
    # a little content, so the frame is not a flat field the matcher cannot score against
    $ink = New-Object Drawing.SolidBrush -ArgumentList ([Drawing.Color]::FromArgb(255, 120, 130, 150))
    for ($r = 0; $r -lt 14; $r++) { $gp.FillRectangle($ink, 120, (80 + $r * 60), (400 + $r * 37), 18) }
    $gp.Dispose()
    [Stamp]::On($plant, 'arrow', ([int][Math]::Round($plant.Width * $shareX)), ([int][Math]::Round($plant.Height * $shareY)), 32)
    $plantPath = Join-Path $work 'planted-frame.png'
    $plant.Save($plantPath, [Drawing.Imaging.ImageFormat]::Png)
    $plant.Dispose()

    $last = $deck.Slides.Add(($deck.Slides.Count + 1), 12)    # ppLayoutBlank
    $pic = $last.Shapes.AddPicture($plantPath, 0, -1, 0, 0, $sw, $shH)
    $before2 = $deck.Slides.Add(($deck.Slides.Count), 12)
    $pp.ActiveWindow.View.GotoSlide($before2.SlideIndex)
    Call $position $pp | Out-Null

    $aim2 = $null
    foreach ($sh in $before2.Shapes) { if ($sh.Name -eq 'Spotlight Aim') { $aim2 = $sh } }
    Check "it armed a shape on the planted slide" ($aim2 -ne $null) "True"
    if ($aim2) {
        $wantX = $shareX * $sw
        $wantY = $shareY * $shH
        $gotX = [double]$aim2.Left + [double]$aim2.Width / 2
        $gotY = [double]$aim2.Top + [double]$aim2.Height / 2
        $off = [Math]::Sqrt([Math]::Pow($gotX - $wantX, 2) + [Math]::Pow($gotY - $wantY, 2))
        "        wanted centre $([Math]::Round($wantX,1)),$([Math]::Round($wantY,1)) pt ; got $([Math]::Round($gotX,1)),$([Math]::Round($gotY,1)) pt"
        # Two points is a fortieth of an inch -- the rounding of one image pixel back into
        # points, not a placement error.
        "        off by $([Math]::Round($off,2)) pt"
        Check "the shape is centred on the planted pointer" ($off -lt 3) "True"
    }
}
finally {
    if ($deck -ne $null) { $deck.Saved = -1; $deck.Close() }
    $pp.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null
}

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
