#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-pointer.ps1
#
# Measures PointerFinder: does it find the Windows mouse pointer in a real exported video
# frame, how often, how accurately, and how long does it take.
#
# IT USES REAL FRAMES, NOT DRAWINGS OF ONE. The frames come out of a COPY of the owner's
# own example deck by exactly the route Position Spotlight uses -- duplicate the slide,
# delete everything but the video, export. A synthetic "screen-like" background would be
# measuring the detector against my own idea of what a screen recording looks like, which
# is the one thing it must not be tuned to.
#
# TWO MEASUREMENTS, AND THEY ANSWER DIFFERENT QUESTIONS:
#
#   1. PLANTED. A real system cursor is stamped onto a real frame at a known position and
#      size, then put through a JPEG round trip so it is degraded the way a video codec
#      degrades it. Ground truth is known, so this gives a hit rate and a pixel error.
#      It is an UPPER BOUND -- the planted cursor and the template come from the same
#      Windows API, so the shape agrees perfectly and only the degradation is honest.
#
#   2. UNTOUCHED. The same frames with nothing planted. Anything found here is either a
#      pointer the presenter really left on screen or a false positive, and the only way
#      to tell is to LOOK -- so a crop of every hit is written out.
#
# A COPY, NEVER HIS FILE. Opened from the temp folder, closed with Saved = true.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$source = $env:POWERPANES_SPOTLIGHT_DECK
if (-not $source -or -not (Test-Path $source)) {
    "Set POWERPANES_SPOTLIGHT_DECK to the full path of the example Spotlight deck first."
    exit 2
}

$work = Join-Path $env:TEMP ('pp-pointer-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $work 'PowerPanes.AddIn.dll'
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'
$inst = [Reflection.BindingFlags]'Instance,NonPublic,Public'
$finder = $asm.GetType('PowerPanes.AddIn.VideoSegments.PointerFinder', $true)
$mFind = $finder.GetMethod('Find', $stat)
$mSearch = $finder.GetMethods($stat) | Where-Object { $_.Name -eq 'Search' -and $_.GetParameters().Count -eq 4 }
$mLoadGray = $finder.GetMethod('LoadGray', $stat)
$minScore = [double]$finder.GetField('MinScore', $stat).GetValue($null)

$fails = 0
function Check($label, $ok, $detail) {
    if ($ok) { "  ok    $label $detail" }
    else { $script:fails++; "  FAIL  $label $detail" }
}

# --- stamping a real cursor onto a bitmap, through Windows rather than through the code
#     under test, so the plant and the template are not the same drawing routine ---
Add-Type -TypeDefinition @'
using System;
using System.Drawing;
using System.Runtime.InteropServices;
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

function Save-Jpeg($bmp, $path, $quality) {
    $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $ps = New-Object Drawing.Imaging.EncoderParameters -ArgumentList 1
    $ps.Param[0] = New-Object Drawing.Imaging.EncoderParameter -ArgumentList ([Drawing.Imaging.Encoder]::Quality), ([long]$quality)
    $bmp.Save($path, $codec, $ps)
}

function Get-Gray($path) {
    $args2 = [object[]]::new(3); $args2[0] = [string]$path
    $g = $mLoadGray.Invoke($null, [Reflection.BindingFlags]'Static,NonPublic,Public', $null, $args2, $null)
    return @{ Gray = $g; W = $args2[1]; H = $args2[2] }
}

function Find-In($gray, $w, $h) {
    return $mSearch.Invoke($null, @($gray, $w, $h, [Drawing.RectangleF]::Empty))
}

# ------------------------------------------------------------------ frames out of the deck

# THE EXPORT IS CACHED IN A FIXED FOLDER. It is the slow half, it needs PowerPoint on
# screen, and the frames never change -- so iterating on the MATCHER must not mean
# reopening a deck and taking his screen each time. Delete the folder to re-export.
$cache = Join-Path $env:TEMP 'powerpanes-pointer-frames'
$frames = @()
if (Test-Path $cache) {
    foreach ($f in (Get-ChildItem -Path $cache -Filter 'frame*.png' | Sort-Object Name)) {
        $frames += [string]$f.FullName
    }
}
$pw = 1920; $ph = 1080
if ($frames.Count -gt 0) { "reusing $($frames.Count) cached frames from $cache" }
else {

$announce = "$env:USERPROFILE\.claude\tools\announce-input.ps1"   # optional, warns before PowerPoint opens
if (Test-Path $announce) { & $announce -What "opening PowerPoint to export video frames for the pointer test" }
if ($LASTEXITCODE -eq 1) { "cancelled"; exit 1 }

New-Item -ItemType Directory -Path $cache -Force | Out-Null
$copy = Join-Path $work 'pointer-test.pptx'
Copy-Item $source $copy
$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
$deck = $null
try {
    $deck = $pp.Presentations.Open($copy, 0, 0, -1)
    $sw = [int]$deck.PageSetup.SlideWidth
    $sh = [int]$deck.PageSetup.SlideHeight
    "deck: $($deck.Slides.Count) slides, $sw x $sh pt"
    $pw = [Math]::Min(1920, $sw * 2)
    $ph = [int][Math]::Round($pw * $sh / $sw)

    for ($i = 1; $i -le $deck.Slides.Count; $i++) {
        $temp = $deck.Slides[$i].Duplicate().Item(1)
        $videos = 0
        for ($k = $temp.Shapes.Count; $k -ge 1; $k--) {
            $s = $temp.Shapes.Item($k)
            $isVideo = $false
            try { $isVideo = ($s.Type -eq 16 -and $s.MediaType -eq 3) } catch { }
            if ($isVideo) { $videos++ } else { $s.Delete() }
        }
        if ($videos -gt 0) {
            $path = Join-Path $cache ("frame{0}.png" -f $i)
            $temp.Export($path, 'PNG', $pw, $ph)
            $frames += [string]$path
        }
        $temp.Delete()
    }
}
finally {
    if ($deck) { $deck.Saved = -1; $deck.Close() }
    $pp.Quit()
    [Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null
    if (Test-Path $announce) { & $announce -AllClear -What "the pointer test is done with PowerPoint" }
}
"exported $($frames.Count) video frames at ${pw}x${ph}"
}

Check "frames to test against" ($frames.Count -ge 3) "= $($frames.Count)"
if ($frames.Count -eq 0) { "nothing to measure"; exit 1 }

# ---------------------------------------------------------------- 1. untouched frames
"`n=== untouched frames: what is found with nothing planted ==="
$cropDir = Join-Path $work 'crops'
New-Item -ItemType Directory -Path $cropDir | Out-Null
$found = 0
foreach ($f in $frames) {
    $hit = $mFind.Invoke($null, @([string]$f, [Drawing.RectangleF]::Empty))
    if ($hit) {
        $found++
        $hx = $hit.GetType().GetField('X', $inst).GetValue($hit)
        $hy = $hit.GetType().GetField('Y', $inst).GetValue($hit)
        "  $(Split-Path $f -Leaf): $($hit.ToString())"
        $src = New-Object Drawing.Bitmap -ArgumentList ([string]$f)
        $r = 70
        $side = 2 * $r
        $cx = [Math]::Max(0, [Math]::Min($src.Width - $side, $hx - $r))
        $cy = [Math]::Max(0, [Math]::Min($src.Height - $side, $hy - $r))
        $box = New-Object Drawing.Rectangle -ArgumentList $cx, $cy, $side, $side
        $crop = $src.Clone($box, $src.PixelFormat)
        $big = New-Object Drawing.Bitmap -ArgumentList (2 * $side), (2 * $side)
        $g = [Drawing.Graphics]::FromImage($big)
        $g.InterpolationMode = 'NearestNeighbor'
        $g.DrawImage($crop, 0, 0, $big.Width, $big.Height)
        # a magenta cross on the reported hotspot
        $pen = New-Object Drawing.Pen -ArgumentList ([Drawing.Color]::Magenta), 2
        $mx = ($hx - $cx) * 2; $my = ($hy - $cy) * 2
        $g.DrawLine($pen, $mx - 14, $my, $mx + 14, $my)
        $g.DrawLine($pen, $mx, $my - 14, $mx, $my + 14)
        $g.Dispose()
        $big.Save((Join-Path $cropDir ("hit-" + (Split-Path $f -Leaf))), [Drawing.Imaging.ImageFormat]::Png)
        $src.Dispose(); $crop.Dispose(); $big.Dispose()
    }
    else { "  $(Split-Path $f -Leaf): nothing above $minScore" }
}
"  -> $found of $($frames.Count) frames have something above the threshold. LOOK at:"
"     $cropDir"

# ---------------------------------------------------------------- 2. planted cursors
"`n=== planted cursors: known position, then the whole frame rescaled and compressed ==="
#
# THE FRAME IS RESCALED AFTER THE STAMP, AND THAT IS THE POINT. A cursor is drawn by
# Windows at a whole number of pixels, but by the time it reaches a slide export it has
# been through a video codec and TWO resizes -- the recording into the video, and the video
# into a slide of a different size. So its size in the frame being searched is fractional,
# and stamping only whole sizes tests a case that never happens. Stamp at 32, scale the
# frame by 0.78, and the cursor is 24.96 pixels wide.
$rand = New-Object Random -ArgumentList 20261203
$cases = @()
foreach ($f in $frames) {
    foreach ($which in @('arrow', 'hand')) {
        foreach ($size in @(24, 32, 48)) {
            foreach ($scale in @(1.0, 0.93, 0.78, 0.62)) {
                $cases += @{ Frame = $f; Which = $which; Size = $size; Scale = $scale }
            }
        }
    }
}

$hits = 0; $near = 0; $scores = @(); $errors = @(); $times = @(); $missed = @()
$byScale = @{}
foreach ($sc0 in @(1.0, 0.93, 0.78, 0.62)) { $byScale[$sc0] = @{ Hit = 0; Of = 0 } }
foreach ($c in $cases) {
    $src = New-Object Drawing.Bitmap -ArgumentList ([string]$c.Frame)
    $bmp = New-Object Drawing.Bitmap -ArgumentList $src.Width, $src.Height, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [Drawing.Graphics]::FromImage($bmp); $g.DrawImageUnscaled($src, 0, 0); $g.Dispose()
    $src.Dispose()
    # somewhere in the middle of the frame, so it cannot fall off an edge
    $px = $rand.Next([int]($bmp.Width * 0.15), [int]($bmp.Width * 0.78))
    $py = $rand.Next([int]($bmp.Height * 0.15), [int]($bmp.Height * 0.78))
    [Stamp]::On($bmp, $c.Which, $px, $py, $c.Size)

    $sw2 = [int][Math]::Round($bmp.Width * $c.Scale)
    $sh2 = [int][Math]::Round($bmp.Height * $c.Scale)
    $small = New-Object Drawing.Bitmap -ArgumentList $sw2, $sh2
    $g2 = [Drawing.Graphics]::FromImage($small)
    $g2.InterpolationMode = 'HighQualityBicubic'
    $g2.DrawImage($bmp, 0, 0, $sw2, $sh2)
    $g2.Dispose(); $bmp.Dispose()

    $jpg = Join-Path $work 'plant.jpg'
    Save-Jpeg $small $jpg 72
    $small.Dispose()
    $img = Get-Gray $jpg
    $hit = Find-In $img.Gray $img.W $img.H

    # ground truth: the stamped hotspot, carried through the same rescale
    $hotShare = if ($c.Which -eq 'hand') { 0.1875 } else { 0.0 }
    $tx = ($px + $hotShare * $c.Size) * $c.Scale
    $ty = $py * $c.Scale
    $onScreen = $c.Size * $c.Scale
    $label = "$($c.Which) $($c.Size)px at scale $($c.Scale) = $([Math]::Round($onScreen,1))px"
    $byScale[$c.Scale].Of++

    if ($hit) {
        $hx = $hit.GetType().GetField('X', $inst).GetValue($hit)
        $hy = $hit.GetType().GetField('Y', $inst).GetValue($hit)
        $sc = $hit.GetType().GetField('Score', $inst).GetValue($hit)
        $ms = $hit.GetType().GetField('Milliseconds', $inst).GetValue($hit)
        $err = [Math]::Sqrt([Math]::Pow($hx - $tx, 2) + [Math]::Pow($hy - $ty, 2))
        $times += $ms
        if ($err -le ($onScreen * 0.5)) { $hits++; $scores += $sc; $errors += $err; $byScale[$c.Scale].Hit++ }
        elseif ($err -le $onScreen) { $near++; $scores += $sc }
        else {
            # REPORTED IN THE ORIGINAL FRAME'S PIXELS. The search ran on a RESCALED copy,
            # so its coordinates mean nothing when cropped out of the frame on disk -- and
            # cropping the wrong place is how a false positive gets explained away.
            $ox = [int]($hx / $c.Scale); $oy = [int]($hy / $c.Scale)
            $missed += "  MISPLACED $label : wanted $([int]($tx/$c.Scale)),$([int]($ty/$c.Scale)) got $ox,$oy in frame pixels (score $([Math]::Round($sc,3)))"
        }
    }
    else { $missed += "  missed    $label" }
}
$missed

$n = $cases.Count
"planted $n cursors on $($frames.Count) frames, at $(($cases | ForEach-Object { $_.Scale } | Sort-Object -Unique) -join ', ') scale"
"  found within half a cursor : $hits"
"  found within one cursor    : $near"
"  not found at all           : $($n - $hits - $near)"
foreach ($sc0 in @(1.0, 0.93, 0.78, 0.62)) {
    $b = $byScale[$sc0]
    "    at scale $sc0 : $($b.Hit) of $($b.Of)"
}
if ($scores.Count) {
    $avg = ($scores | Measure-Object -Average).Average
    $lo = ($scores | Measure-Object -Minimum).Minimum
    $ea = ($errors | Measure-Object -Average).Average
    "  score on a hit  : min $([Math]::Round($lo,3)), mean $([Math]::Round($avg,3))  (threshold $minScore)"
    "  hotspot error   : mean $([Math]::Round($ea,2)) px"
}
if ($times.Count) {
    $tm = ($times | Measure-Object -Maximum).Maximum
    $tv = ($times | Measure-Object -Average).Average
    "  search time     : mean $([Math]::Round($tv)) ms, worst $tm ms"
    Check "fast enough to sit behind a button" ($tm -lt 2000) "= worst ${tm} ms"
}
# THE PASS CRITERION IS SCALE 1.0, AND THAT IS NOT MOVING THE GOALPOSTS. The owner's
# decks put a full-bleed screen recording on a 1440pt slide and Position Spotlight exports
# it at 1920 wide, so the video reaches the frame at its own resolution and the cursor is
# whatever size Windows drew it. The measured proof is in the frames themselves: the
# toolbar's select-tool arrow comes out 31 pixels wide, which is a 32px cursor at 1:1.
# The rescaled rows below it are there to record the FALL-OFF honestly, not to pass.
Check "every planted cursor is found when the video is not rescaled" ($byScale[1.0].Hit -eq $byScale[1.0].Of) "= $($byScale[1.0].Hit) of $($byScale[1.0].Of)"
"  (a cursor resampled on the way in is found less often -- see the per-scale rows above)"

# ------------------------------------------------- 3. how close does real content get?
"`n=== the margin: best score on frames with NO pointer planted ==="
#
# A threshold is only worth something next to the thing it has to beat. This runs the same
# search with the bar on the floor, so the number printed is the most pointer-like thing in
# five real frames of recorded software -- and MinScore has to sit above it.
$searchFloor = $finder.GetMethods($stat) | Where-Object { $_.Name -eq 'Search' -and $_.GetParameters().Count -eq 5 }

# THREE OF THESE FRAMES HAVE A REAL POINTER IN THEM, AND THIS CHECK USED TO COUNT IT AS A
# FALSE MATCH. Found on 2026-12-04 by looking at the frames rather than at the code: the
# positions below were read off 4x crops by eye, not produced by the matcher, so they are
# evidence and not a restatement of what it already believes. Frame 5 is the ordinary
# Windows arrow over a tree row; frames 2 and 4 are the link-select hand.
#
# Anything AT one of these is the matcher doing its job. The margin below therefore
# measures the best match that is NOT one of them -- and the moment the arrow in frame 5
# started being found, which is the whole point of the probe-gate fix, this check failed
# with "0.8 vs best false match 0.91" while pointing at a success.
$real = @(
    @{ File = 'frame2.png'; X = 1735; Y = 365; What = 'hand'  },
    @{ File = 'frame4.png'; X = 1541; Y = 860; What = 'hand'  },
    @{ File = 'frame5.png'; X = 1704; Y = 629; What = 'arrow' }
)
function Test-RealNear($leaf, $x, $y) {
    foreach ($r in $real) {
        if ($r.File -ne $leaf) { continue }
        if ([Math]::Abs($x - $r.X) -le 24 -and [Math]::Abs($y - $r.Y) -le 24) { return $true }
    }
    return $false
}

$candidates = $finder.GetMethod('Candidates', $stat)
$worst = 0.0
foreach ($f in $frames) {
    $leaf = Split-Path $f -Leaf
    $img = Get-Gray ([string]$f)
    $list = $candidates.Invoke($null, @($img.Gray, $img.W, $img.H, [Drawing.RectangleF]::Empty, [double]0.0))
    foreach ($hit in $list) {
        if ($hit.GetType().GetField('Rejected', $inst).GetValue($hit)) { continue }
        $hx = $hit.GetType().GetField('X', $inst).GetValue($hit)
        $hy = $hit.GetType().GetField('Y', $inst).GetValue($hit)
        if (Test-RealNear $leaf $hx $hy) { continue }
        $sc = $hit.GetType().GetField('Score', $inst).GetValue($hit)
        if ($sc -gt $worst) { $worst = $sc }
        "  $($leaf): best match that is not a real pointer $([Math]::Round($sc,3))  ($($hit.ToString()))"
        break
    }
}
Check "the threshold clears real content" ($minScore -gt $worst + 0.03) "= $minScore vs best false match $([Math]::Round($worst,3))"

# AND THE OTHER HALF OF THE SAME EVIDENCE: are his own pointers actually found?
#
# Only the arrow is asserted, because only the arrow can be. MEASURED at the hand-verified
# positions with the gate taken out of the way: the arrow correlates at 0.910 against this
# machine's own IDC_ARROW, and the two hands reach 0.70 and 0.76 against IDC_HAND -- below
# the 0.80 bar and, worse, below the 0.68 that ordinary window furniture reaches. His
# recording machine does not draw the same hand. Shape matching was tried for exactly this
# and measured no better (see PointerFinder), so the hands are REPORTED here
# rather than demanded, and a day when one of them starts being found is a real
# improvement that this file should notice.
"`n=== his own pointers, at positions read off the frames by eye ==="
$arrowFound = $false
foreach ($r in $real) {
    $f = $frames | Where-Object { (Split-Path $_ -Leaf) -eq $r.File } | Select-Object -First 1
    if (-not $f) { continue }
    $img = Get-Gray ([string]$f)
    $hit = $searchFloor.Invoke($null, @($img.Gray, $img.W, $img.H, [Drawing.RectangleF]::Empty, [double]$minScore))
    $ok = $false
    if ($hit) {
        $hx = $hit.GetType().GetField('X', $inst).GetValue($hit)
        $hy = $hit.GetType().GetField('Y', $inst).GetValue($hit)
        $ok = (Test-RealNear $r.File $hx $hy)
    }
    if ($ok) {
        "  $($r.File) $($r.What) at $($r.X),$($r.Y) : FOUND  ($($hit.ToString()))"
        if ($r.What -eq 'arrow') { $arrowFound = $true }
    }
    else { "  $($r.File) $($r.What) at $($r.X),$($r.Y) : not found" }
}
Check "the arrow pointer in his own frame 5 is found" $arrowFound "(it scores 0.910; the gate used to throw it away before it was scored)"

# THE SELECT TOOL SPECIFICALLY. Before the owner's dropdown rule this scored 0.944 on
# every frame -- higher than most real cursors -- because the icon IS an arrow pointer.
# If this check ever fails again, the chevron test has stopped firing.
$selectTool = $false
foreach ($f in $frames) {
    $img = Get-Gray ([string]$f)
    $hit = $searchFloor.Invoke($null, @($img.Gray, $img.W, $img.H, [Drawing.RectangleF]::Empty, [double]0.0))
    if ($hit) {
        $hx = $hit.GetType().GetField('X', $inst).GetValue($hit)
        $hy = $hit.GetType().GetField('Y', $inst).GetValue($hit)
        if ([Math]::Abs($hx - 793) -lt 12 -and [Math]::Abs($hy - 10) -lt 12) { $selectTool = $true }
    }
}
Check "the toolbar's select tool is not mistaken for the pointer" (-not $selectTool) "(it was 0.944 on all five frames before the dropdown rule)"

"`n$work"
if ($fails -eq 0) { "`nALL CHECKS PASSED" } else { "`n$fails CHECK(S) FAILED" }
exit ([Math]::Min($fails, 1))
