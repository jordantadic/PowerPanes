<#
  export-icons.ps1 -- save every pane icon as its own transparent PNG, without PowerPoint.

      powershell -STA -ExecutionPolicy Bypass -File .\tools\export-icons.ps1

  For the documentation and the feature list, where an icon has to stand on its own
  outside the pane. icon-sheet.ps1 is the one to use for JUDGING the icons; this one is
  for handing them to something else.

  THE DRAWING IS ENLARGED, NOT THE CELL. Every glyph is built for the cell it is used at
  in the pane -- most at 22 logical pixels, the four Copy & Paste tools at 33, the big
  tiles at 32 -- and a bigger cell only gives the same small drawing with a wide margin.
  So each icon is drawn into its own pane cell with the whole Graphics scaled up, which is
  what Icons.Draw already does for the 125% and 150% button sizes, and comes out sharp
  because the icons are vector drawing code rather than bitmaps.

  The LIGHT theme is used whatever Office is set to, so the ink is the pane's dark gray
  and the files read on a white page.
#>
param(
    [int]$Size = 128,
    [string]$Out = (Join-Path (Split-Path -Parent $PSScriptRoot) 'docs\icons'),
    [string]$Configuration = 'Release'
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent $PSScriptRoot
$dll = Join-Path $repoRoot "src\PowerPanes.AddIn\bin\$Configuration\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "build first: $dll" }
# A shadow copy, so the DLL in bin is not held open by this PowerShell afterwards.
$shadow = Join-Path $env:TEMP ("pp-icons-" + [guid]::NewGuid().ToString('N') + ".dll")
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)

$any = [Reflection.BindingFlags]'NonPublic,Public,Static'
$iconType = $asm.GetType('PowerPanes.AddIn.Panes.Icon')
$draw = $asm.GetType('PowerPanes.AddIn.Panes.Icons').GetMethod('Draw', $any)
$themeType = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme')
$theme = $themeType.GetMethod('Light', $any).Invoke($null, @())
# Text and Scale are INTERNAL fields, which PowerShell reads as $null rather than refusing.
# Light() leaves Scale at its default of 100, which is what is wanted here.
$ink = $themeType.GetField('Text', [Reflection.BindingFlags]'NonPublic,Public,Instance').GetValue($theme)

# The cell each icon is drawn for in the pane. Anything not listed is a 22px strip icon.
$cellFor = @{}
foreach ($n in 'PickUpTool','PaintTool','PasteInPlace','SwapObjects') { $cellFor[$n] = 33 }
foreach ($n in 'Roadmap','ZoomInsert','GridCenter','GridArrange','SplitScenes','MergeScenes',
               'BookmarkAdd','BookmarkRemove','SpotlightAim','SpotlightMake',
               'PaneProperties','PaneLayers','PaneMove','PanePlay') { $cellFor[$n] = 32 }

New-Item -ItemType Directory -Force -Path $Out | Out-Null
$count = 0
foreach ($icon in [Enum]::GetValues($iconType)) {
    $name = $icon.ToString()
    $cell = if ($cellFor.ContainsKey($name)) { $cellFor[$name] } else { 22 }
    $k = $Size / [double]$cell

    $bmp = New-Object System.Drawing.Bitmap $Size, $Size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.SmoothingMode = 'AntiAlias'
    $g.PixelOffsetMode = 'HighQuality'
    $g.TextRenderingHint = 'AntiAliasGridFit'
    $g.ScaleTransform([single]$k, [single]$k)
    $rect = New-Object System.Drawing.Rectangle 0, 0, $cell, $cell
    $draw.Invoke($null, @($g, $icon, $rect, $ink, $theme))
    $g.Dispose()

    $bmp.Save((Join-Path $Out "$name.png"), [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
    $count++
}
"wrote $count icons to $Out"
