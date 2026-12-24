# Checks GridMath against the deck it was derived from, with no PowerPoint involved.
#
# THE CASE THAT MATTERS IS THE LAST ONE. The example roadmap deck lays nine
# Section Zoom tiles out as 3 x 3 with half-inch gaps, centered on a 20 x 11.25 inch slide,
# and its tile corners are known exactly from the file's own XML. If GridMath is right it
# reproduces those corners to the point; if it is wrong, it is wrong by a visible amount.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\check-grid.ps1

$ErrorActionPreference = 'Stop'
$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "build Release first: dotnet build -c Release" }
$asm = [Reflection.Assembly]::LoadFrom((Resolve-Path $dll))
$t = $asm.GetType("PowerPanes.AddIn.Panes.GridMath", $true)
$flags = [Reflection.BindingFlags]::Static -bor [Reflection.BindingFlags]::NonPublic -bor [Reflection.BindingFlags]::Public
$shape = $t.GetMethod("Shape", $flags)
$place = $t.GetMethod("Place", $flags)

$fails = 0
function Check($label, $got, $want) {
    if ($got -eq $want) { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = $got, expected $want" }
}
function Near($label, $got, $want) {
    if ([math]::Abs($got - $want) -lt 0.01) { "  ok    $label = $([math]::Round($got,2))" }
    else { $script:fails++; "  FAIL  $label = $([math]::Round($got,4)), expected $want" }
}

function Shape-Of([int]$count, [int]$cols, [int]$rows, [double]$cellAspect, [double]$areaAspect) {
    $args = [object[]]@($count, $cols, $rows, $cellAspect, $areaAspect, 0, 0)
    $null = $shape.Invoke($null, $args)
    return @($args[5], $args[6])
}

"=== Shape: automatic, 16:9 tiles on a 16:9 slide ==="
$wide = 16.0 / 9.0
foreach ($n in 1..12) {
    $r = Shape-Of $n 0 0 $wide $wide
    "  $n tiles -> $($r[0]) x $($r[1])"
}
"  (expected 9 -> 3 x 3, and ties to go to the WIDER grid: 5 -> 3 x 2, 6 -> 3 x 2)"
$r = Shape-Of 9 0 0 $wide $wide;  Check "9 columns" $r[0] 3;  Check "9 rows" $r[1] 3
$r = Shape-Of 6 0 0 $wide $wide;  Check "6 columns" $r[0] 3;  Check "6 rows" $r[1] 2
$r = Shape-Of 5 0 0 $wide $wide;  Check "5 columns" $r[0] 3;  Check "5 rows" $r[1] 2
$r = Shape-Of 4 0 0 $wide $wide;  Check "4 columns" $r[0] 2;  Check "4 rows" $r[1] 2

"`n=== Shape: one number given, the other follows ==="
$r = Shape-Of 9 4 0 $wide $wide;  Check "9 in 4 columns -> rows" $r[1] 3
$r = Shape-Of 9 0 2 $wide $wide;  Check "9 in 2 rows -> columns" $r[0] 5
$r = Shape-Of 7 3 0 $wide $wide;  Check "7 in 3 columns -> rows" $r[1] 3

"`n=== Shape: both given, and rows grow rather than lose a shape ==="
$r = Shape-Of 9 2 2 $wide $wide
Check "9 asked for 2 x 2 -> columns" $r[0] 2
Check "9 asked for 2 x 2 -> rows" $r[1] 5

"`n=== Shape: a TALL area wants a tall grid ==="
$r = Shape-Of 6 0 0 $wide (9.0 / 16.0)
Check "6 tiles on a portrait slide -> columns" $r[0] 1
Check "6 tiles on a portrait slide -> rows" $r[1] 6

"`n=== Place: reproduce the example roadmap deck ==="
# Measured from the file: tiles 360 x 202.5 pt, gaps 36 pt, slide 1440 x 810 pt,
# tile corners at x = 144 / 540 / 936 and y = 65.25 / 303.75 / 542.25.
$n = 9
$left = [double[]]::new($n)
$top = [double[]]::new($n)
$r = Shape-Of $n 0 0 (360.0 / 202.5) (1440.0 / 810.0)
Check "auto shape -> columns" $r[0] 3
Check "auto shape -> rows" $r[1] 3
# A typed array inside [object[]]@(...) arrives as a PSObject and Invoke refuses it, so
# the argument list is built by index. Same family as the @(,$rows) trap in preview-play.
$pargs = [object[]]::new(10)
$pargs[0] = [int]$n; $pargs[1] = [int]$r[0]
$pargs[2] = [double]360.0; $pargs[3] = [double]202.5
$pargs[4] = [double]36.0;  $pargs[5] = [double]36.0
$pargs[6] = [double]720.0; $pargs[7] = [double]405.0
# The explicit cast is what unwraps the PSObject the adapter puts around it.
$pargs[8] = [double[]]$left; $pargs[9] = [double[]]$top
$null = $place.Invoke($null, $pargs)
foreach ($i in 0..8) {
    $wantX = @(144.0, 540.0, 936.0)[$i % 3]
    $wantY = @(65.25, 303.75, 542.25)[[math]::Floor($i / 3)]
    Near "tile $($i+1) left" $left[$i] $wantX
    Near "tile $($i+1) top"  $top[$i]  $wantY
}

"`n=== Grew: picked one at a time, or box-selected all at once ==="
# What Arrange asks before deciding whether ShapeRange's order means anything.
$grew = $t.GetMethod("Grew", $flags)
function Grew-Of($seen, $now, [bool]$was) {
    $a = [object[]]::new(3)
    $a[0] = [int[]]$seen; $a[1] = [int[]]$now; $a[2] = $was
    return [bool]$grew.Invoke($null, $a)
}
Check "box select of 4 from nothing"        (Grew-Of @()       @(1,2,3,4) $false) $false
Check "first click of a pick"               (Grew-Of @()       @(1)       $false) $false
Check "second click"                        (Grew-Of @(1)      @(1,2)     $false) $true
Check "third click"                         (Grew-Of @(1,2)    @(1,2,3)   $true)  $true
# The case the 300 ms poll makes real: the first two clicks land inside one tick, so the
# selection is first seen holding two. The third click still gives it away.
Check "two clicks missed, then one seen"    (Grew-Of @()       @(1,2)     $false) $false
Check "  ...and the next click catches it"  (Grew-Of @(1,2)    @(1,2,3)   $false) $true
# Correcting a pick must not throw the order away.
Check "ctrl-click one back off a pick"      (Grew-Of @(1,2,3)  @(1,3)     $true)  $true
Check "...off a box select stays a box"     (Grew-Of @(1,2,3)  @(1,3)     $false) $false
# A different selection is a different question.
Check "box select replacing a pick"         (Grew-Of @(1,2,3)  @(7,8,9)   $true)  $false
Check "swapped one shape for another"       (Grew-Of @(1,2,3)  @(1,2,9)   $true)  $false
Check "adding to a box select is deliberate" (Grew-Of @(1,2,3) @(1,2,3,4) $false) $true
Check "nothing selected"                    (Grew-Of @(1,2,3)  @()        $true)  $false

if ($fails -eq 0) { "`nALL CHECKS PASSED" } else { "`n$fails CHECK(S) FAILED"; exit 1 }
