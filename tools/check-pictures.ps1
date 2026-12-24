#   powershell -STA -NoProfile -ExecutionPolicy Bypass -File tools\check-pictures.ps1
#
# Tests the picture strip by READING PIXELS, which is the whole lesson of this feature.
# Four thumbnails of four different colors; a slot's color is checked before and after a
# move. A test that reads the collection would have passed on the broken control too.

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$dll = Join-Path $PSScriptRoot "..\src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll"
$shadow = Join-Path $env:TEMP ('pp-strip-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)
$inst = [Reflection.BindingFlags]'Instance,NonPublic,Public'
$stat = [Reflection.BindingFlags]'Static,NonPublic,Public'
$themeT = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme', $true)
$theme = $themeT.GetMethod('Current', $stat).Invoke($null, @())
$stripT = $asm.GetType('PowerPanes.AddIn.Roadmap.PictureStrip', $true)
$strip = [Activator]::CreateInstance($stripT, [Reflection.BindingFlags]'Instance,NonPublic,Public,CreateInstance', $null, @($theme), $null)
$strip.Width = 560

$tmp = Join-Path $env:TEMP ('pp-pics-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $tmp | Out-Null
$cols = @([System.Drawing.Color]::Red, [System.Drawing.Color]::Lime, [System.Drawing.Color]::Blue, [System.Drawing.Color]::Yellow)
$names = @('RED','GREEN','BLUE','YELLOW')
$append = $stripT.GetMethod('Append', $inst)
for ($i = 0; $i -lt 4; $i++) {
  $b = New-Object System.Drawing.Bitmap 96,54
  $g = [System.Drawing.Graphics]::FromImage($b); $g.Clear($cols[$i]); $g.Dispose()
  $null = $append.Invoke($strip, @([string]"$tmp\$($names[$i]).png", [System.Drawing.Image]$b))
}

$fails = 0
function Slots {
  $bmp = New-Object System.Drawing.Bitmap $strip.Width, $strip.Height
  $strip.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle 0,0,$strip.Width,$strip.Height))
  $out = @()
  for ($i = 0; $i -lt 4; $i++) {
    # Pad 8 + i*(96+10), sampled at the middle of the thumbnail
    $x = 8 + $i*106 + 48
    $y = 8 + 27
    $p = $bmp.GetPixel($x, $y)
    $name = "?"
    if ($p.R -gt 150 -and $p.G -lt 90 -and $p.B -lt 90) { $name = "RED" }
    elseif ($p.G -gt 150 -and $p.R -lt 120 -and $p.B -lt 120) { $name = "GREEN" }
    elseif ($p.B -gt 150 -and $p.R -lt 90 -and $p.G -lt 120) { $name = "BLUE" }
    elseif ($p.R -gt 150 -and $p.G -gt 150 -and $p.B -lt 120) { $name = "YELLOW" }
    $out += $name
  }
  $bmp.Dispose()
  return ($out -join " ")
}
function Check($label, $got, $want) {
  if ($got -eq $want) { "  ok    $label = $got" }
  else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

$shift = $stripT.GetMethod('Shift', $inst)
$itemsF = $stripT.GetField('_items', $inst)

Check "painted order at start" (Slots) "RED GREEN BLUE YELLOW"

# pick BLUE (index 2) and move it left
($itemsF.GetValue($strip))[2].GetType().GetField('Picked', $inst).SetValue(($itemsF.GetValue($strip))[2], $true)
$null = $shift.Invoke($strip, @([int]-1))
Check "after moving BLUE left" (Slots) "RED BLUE GREEN YELLOW"

$null = $shift.Invoke($strip, @([int]-1))
Check "and left again" (Slots) "BLUE RED GREEN YELLOW"

$null = $shift.Invoke($strip, @([int]-1))
Check "left at the front is a no-op" (Slots) "BLUE RED GREEN YELLOW"

$null = $shift.Invoke($strip, @([int]1))
Check "then right" (Slots) "RED BLUE GREEN YELLOW"

$null = $shift.Invoke($strip, @([int]1))
$null = $shift.Invoke($strip, @([int]1))
Check "right to the end" (Slots) "RED GREEN YELLOW BLUE"

$null = $shift.Invoke($strip, @([int]1))
Check "right at the end is a no-op" (Slots) "RED GREEN YELLOW BLUE"

# drop: move the picked one to the front with the drag path
$drop = $stripT.GetMethod('Drop', $inst)
$null = $drop.Invoke($strip, @([int]0))
Check "dragged to the front" (Slots) "BLUE RED GREEN YELLOW"
$null = $drop.Invoke($strip, @([int]2))
Check "dragged into the middle" (Slots) "RED BLUE GREEN YELLOW"
$null = $drop.Invoke($strip, @([int]4))
Check "dragged to the end" (Slots) "RED GREEN YELLOW BLUE"

"paths order: " + (($strip.Paths | ForEach-Object { [IO.Path]::GetFileNameWithoutExtension($_) }) -join " ")
$strip.Dispose()
Remove-Item -Recurse -Force $tmp
if ($fails -eq 0) { "`nALL CHECKS PASSED" } else { "`n$fails CHECK(S) FAILED"; exit 1 }
