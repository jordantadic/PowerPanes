<#
  preview-play.ps1 -- build the PowerPlay pane, fill it with made-up animations and
  draw it to a PNG, without PowerPoint.

      powershell -STA -ExecutionPolicy Bypass -File .\tools\preview-play.ps1 -Expand

  WHY THIS ONE HAS TO FAKE ITS CONTENT, where preview-pane.ps1 does not. The Format pane
  is worth looking at empty: the rows are there whether or not anything is selected. A LIST
  pane empty is a blank rectangle, and the whole question about this one is how a row reads
  -- the column spacing, the separators between trigger groups, the sibling highlight. So
  the rows are pushed in through AnimationList.SetRows, which is the same call the live
  pane makes.

  The rows below are deliberately awkward on purpose: a long shape name, an effect with no
  direction beside one with, an exit in the middle, and all three trigger kinds so each
  separator style appears at least once.
#>
param(
    [int]$Scale = 100,
    [int]$Width = 0,
    [int]$Height = 420,
    [string]$Out = '',
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent $PSScriptRoot
$dll = Join-Path $repoRoot "src\PowerPanes.AddIn\bin\$Configuration\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "Build first: cannot find $dll" }

$key = 'HKCU:\Software\PowerPanes'
if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
New-ItemProperty -Path $key -Name 'Pane.ButtonScale' -Value $Scale -PropertyType DWord -Force | Out-Null

# A COPY, so the next build is not blocked by a locked file.
$shadow = Join-Path $env:TEMP ('powerpanes-play-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)

$ns       = 'PowerPanes.AddIn.Panes.'
$paneType = $asm.GetType($ns + 'PlayPane')
$listType = $asm.GetType($ns + 'AnimationList')
$rowType  = $asm.GetType($ns + 'AnimationList+Row')
$iconType = $asm.GetType($ns + 'Icon')
$flags    = [Reflection.BindingFlags]'NonPublic,Instance'

if ($Width -le 0) { $Width = [int]($Scale * 3.3) }

$pane = [Activator]::CreateInstance($paneType)
$pane.Size = New-Object Drawing.Size($Width, $Height)

$classType = $asm.GetType($ns + 'Motion+EffectClass')
function New-Row($shape, $shapeId, $icon, $family, $name, $dir, $start, $trigger, $delay, $dur) {
    $r = [Activator]::CreateInstance($rowType)
    $rowType.GetField('Shape', $flags).SetValue($r, $shape)
    $rowType.GetField('ShapeId', $flags).SetValue($r, [int]$shapeId)
    $rowType.GetField('Effect', $flags).SetValue($r, [Enum]::Parse($iconType, $icon))
    $rowType.GetField('Class', $flags).SetValue($r, [Enum]::Parse($classType, $family))
    $rowType.GetField('EffectName', $flags).SetValue($r, $name)
    # A boxed enum goes straight into a Nullable<Icon> field: reflection does the lift
    # for you, so there is no need to construct the Nullable by hand (which needs a
    # backtick-1 type literal, and that is a parser fight not worth having).
    if ($dir) { $rowType.GetField('Direction', $flags).SetValue($r, [Enum]::Parse($iconType, $dir)) }
    $rowType.GetField('Start', $flags).SetValue($r, [Enum]::Parse($iconType, $start))
    $rowType.GetField('Trigger', $flags).SetValue($r, [int]$trigger)
    $rowType.GetField('Delay', $flags).SetValue($r, $delay)
    $rowType.GetField('Duration', $flags).SetValue($r, $dur)
    return $r
}

$listOfRow = [System.Collections.Generic.List[object]].GetGenericTypeDefinition().MakeGenericType($rowType)
$rows = [Activator]::CreateInstance($listOfRow)
$rows.Add((New-Row 'Title placeholder' 11 'EffectFade'   'Entrance' 'Fade'      $null         'StartOnClick' 1 '0'   '0.5'))
$rows.Add((New-Row 'Rounded Rectangle 4' 12 'EffectFly'  'Entrance' 'Fly In'    'FromBottom'  'StartWith'    2 '0'   '1'))
$rows.Add((New-Row 'Rounded Rectangle 4' 12 'EffectWipe' 'Entrance' 'Wipe'      'FromLeft'    'StartAfter'   3 '0.3' '0.75'))
$rows.Add((New-Row 'Arrow going a long way right' 13 'EffectFloat' 'Entrance' 'Float In' 'FromBottom' 'StartOnClick' 1 '0' '1'))
$rows.Add((New-Row 'Rounded Rectangle 4' 12 'EffectFade' 'Exit'     'Fade Out'  $null         'StartAfter'   3 '1'   '0.5'))
$rows.Add((New-Row 'Piano test'        14 'EffectPlay'   'Media'    'Play'      $null         'StartAfter'   3 '0'   '30'))
$rows.Add((New-Row 'Piano test'        14 'EffectPause'  'Media'    'Pause'     $null         'StartOnClick' 1 '0'   '0'))
$rows.Add((New-Row 'Callout 7'         15 'EffectStar'   'Emphasis' 'Pulse'     $null         'StartAfter'   3 '0.2' '0.5'))
$rows.Add((New-Row 'Callout 7'         15 'EffectStar'   'MotionPath' 'Arc'     $null         'StartWith'    2 '0'   '2'))

$list = $paneType.GetField('_list', $flags).GetValue($pane)
# @(,$rows) and not @($rows): PowerShell unrolls a collection passed in an array, so the
# plain form hands Invoke six arguments instead of one list.
$listType.GetMethod('SetRows', $flags).Invoke($list, @(,$rows))

# A PICKED row and a HIGHLIGHTED one in the same picture, because the whole safety of the
# Delete key rests on them being told apart at a glance: a pick means Delete removes this
# animation, a highlight means the focus is on the slide and Delete removes the object.
$listType.GetMethod('PickOnly', $flags).Invoke($list, @(3))

# The shape selected on the slide, so the sibling highlight shows up: three rows share 12.
$listType.GetProperty('HighlightShape', $flags).SetValue($list, 12, $null)

$pane.CreateControl()
$pane.PerformLayout()
[System.Windows.Forms.Application]::DoEvents()

if ($Out -eq '') { $Out = Join-Path $env:TEMP ("powerpanes-play-$Scale.png") }
$bmp = New-Object Drawing.Bitmap($pane.Width, $pane.Height)
$pane.DrawToBitmap($bmp, (New-Object Drawing.Rectangle(0, 0, $pane.Width, $pane.Height)))
$bmp.Save($Out, [Drawing.Imaging.ImageFormat]::Png)
$bmp.Dispose()
$pane.Dispose()
"wrote $Out ($Width x $Height at $Scale%)"
