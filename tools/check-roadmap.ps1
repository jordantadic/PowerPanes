# Drives PowerPath's outline parser with plain strings. No PowerPoint.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\check-roadmap.ps1

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "build Release first: dotnet build -c Release" }
$shadow = Join-Path $env:TEMP ('powerpanes-outline-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$t = $asm.GetType("PowerPanes.AddIn.Roadmap.Outline", $true)
$flags = [Reflection.BindingFlags]::Static -bor [Reflection.BindingFlags]::NonPublic -bor [Reflection.BindingFlags]::Public
$parse = $t.GetMethod("Parse", $flags)
$count = $t.GetMethod("SlideCount", $flags)
$token = $t.GetMethod("Token", $flags)

$fails = 0
function Check($label, $got, $want) {
    if ($got -eq $want) { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}
function Parse([string]$text) { return $parse.Invoke($null, [object[]]@($text)) }

# Section's fields are internal, and PowerShell's adapter only surfaces public members --
# so $s[0].Name is silently EMPTY rather than an error. Read them by reflection instead.
$sectionType = $asm.GetType("PowerPanes.AddIn.Roadmap.Section", $true)
$iflags = [Reflection.BindingFlags]::Instance -bor [Reflection.BindingFlags]::NonPublic -bor [Reflection.BindingFlags]::Public
function Field($obj, [string]$name) { return $sectionType.GetField($name, $iflags).GetValue($obj) }
function Name1($obj) { return [string](Field $obj "Name") }
function Topics($obj) { return Field $obj "Opening" }
function Benefits($obj) { return Field $obj "Closing" }
function Names($sections) { return (($sections | ForEach-Object { Name1 $_ }) -join " | ") }

"=== the shape the help text teaches ==="
$text = @"
Assembly Performance
- Large design review
- Simplified configurations
= Faster opens
= Less rework

Drawing Automation
"@
$s = Parse $text
Check "sections" $s.Count 2
Check "names" (Names $s) "Assembly Performance | Drawing Automation"
Check "opening bullets of the first" (Topics $s[0]).Count 2
Check "closing bullets of the first" (Benefits $s[0]).Count 2
Check "first topic" (Topics $s[0])[0] "Large design review"
Check "first benefit" (Benefits $s[0])[0] "Faster opens"
Check "second section has nothing" ((Topics $s[1]).Count + (Benefits $s[1]).Count) 0

"`n=== indentation means nothing, and the markers people paste are accepted ==="
# Built in a variable first: `Parse "a" + $x + "b"` passes only "a" to the function
# and then concatenates the RESULT, which reads as a parser bug and is not one.
$mixed = "Alpha`n`t* one`n    - two`n  " + [char]0x2022 + " three`n  + good`n  > better"
$s = Parse $mixed
Check "one section" $s.Count 1
Check "three topics whatever the bullet" (Topics $s[0]).Count 3
Check "two benefits" (Benefits $s[0]).Count 2
Check "the tab and spaces are gone" (Topics $s[0])[0] "one"

"`n=== bullets before any section are dropped, not turned into one ==="
$s = Parse "- orphan`n= orphan`nReal Section`n- kept"
Check "sections" $s.Count 1
Check "name" (Name1 $s[0]) "Real Section"
Check "topics" (Topics $s[0]).Count 1

"`n=== blank lines and an empty bullet ==="
$s = Parse "Alpha`n`n`n-`n-   `n- real`n`nBeta"
Check "sections" $s.Count 2
Check "empty bullets dropped" (Topics $s[0]).Count 1

"`n=== nothing in, nothing out ==="
Check "empty string" (Parse "").Count 0
Check "only whitespace" (Parse "   `n`t`n ").Count 0
Check "null" ($parse.Invoke($null, [object[]]@($null))).Count 0

"`n=== the slide count the dialog shows ==="
Check "0 sections" $count.Invoke($null, [object[]]@([int]0)) 0
Check "1 section" $count.Invoke($null, [object[]]@([int]1)) 5
Check "9 sections" $count.Invoke($null, [object[]]@([int]9)) 37

"`n=== tokens match the shape of the owner's own deck ==="
Check "token 1" $token.Invoke($null, [object[]]@([int]1, "opening", [int]1)) "SECTION_01_opening_01"
Check "token 12" $token.Invoke($null, [object[]]@([int]12, "closing", [int]3)) "SECTION_12_closing_03"

"`n=== Progress: slide points -> screen pixels ==="
# The measured case. A windowed show on this machine put the screenClass window at
# (-1854,-1080) 1920x1080 for a 1440x810pt deck, so a 360pt tile is 480px wide.
$progT = $asm.GetType("PowerPanes.AddIn.Roadmap.Progress", $true)
$screen = $progT.GetMethod("Screen_", $flags, $null,
    @([System.Drawing.Rectangle], [double], [double], [double], [double], [double], [double]), $null)
function Box($fx,$fy,$fw,$fh,$sw,$sh,$l,$t,$w,$h) {
    $frame = New-Object System.Drawing.Rectangle $fx,$fy,$fw,$fh
    $a = [object[]]::new(7)
    $a[0] = $frame
    $a[1] = [double]$sw; $a[2] = [double]$sh
    $a[3] = [double]$l;  $a[4] = [double]$t
    $a[5] = [double]$w;  $a[6] = [double]$h
    return $screen.Invoke($null, $a)
}
$r = Box -1854 -1080 1920 1080 1440 810 144 65.25 360 202.5
Check "tile left"   $r.Left   -1662
Check "tile top"    $r.Top    -993
Check "tile width"  $r.Width  480
Check "tile height" $r.Height 270

# A 4:3 deck on a 16:9 screen: black bars each side, and everything inset by one.
$r = Box 0 0 1920 1080 960 720 0 0 960 720
Check "4:3 on 16:9, width"  $r.Width  1440
Check "4:3 on 16:9, height" $r.Height 1080
Check "4:3 on 16:9, inset"  $r.Left   240

# No window found is no rectangle, not a rectangle at the origin.
$r = Box 0 0 0 0 1440 810 144 65 360 202
Check "no show window" $r.IsEmpty $true

"`n=== the default text the dialog opens with ==="
# It is the first thing anybody sees, so it has to parse to exactly what it looks like.
$sample = $t.GetProperty("Sample", $flags).GetValue($null, @())
$s = Parse $sample
Check "sections" $s.Count 4
Check "first name" (Name1 $s[0]) "SECTION 01"
Check "fourth name" (Name1 $s[3]) "SECTION 04"
Check "opening bullets" (Topics $s[0]).Count 2
Check "closing bullets" (Benefits $s[0]).Count 2
Check "the other three are bare" ((Topics $s[1]).Count + (Benefits $s[1]).Count) 0

if ($fails -eq 0) { "`nALL CHECKS PASSED" } else { "`n$fails CHECK(S) FAILED"; exit 1 }
