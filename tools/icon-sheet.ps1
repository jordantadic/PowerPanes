<#
  icon-sheet.ps1 -- draw every pane icon on one magnified sheet, without PowerPoint.

      powershell -STA -ExecutionPolicy Bypass -File .\tools\icon-sheet.ps1

  The pane draws its own icons, so the only way to judge one is to look at it. Rendering
  the whole set at once catches the failure that matters most here: two icons that are
  DIFFERENT commands and look the same at 22 pixels. Three of them did.
#>
param(
    [int]$Cell = 22,
    [int]$Scale = 5,
    [int]$Columns = 8,
    [string]$Out = "$env:TEMP\powerpanes-icons.png",
    [string]$Configuration = 'Release'
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent $PSScriptRoot
$dll = Join-Path $repoRoot "src\PowerPanes.AddIn\bin\$Configuration\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "build first: $dll" }
$shadow = Join-Path $env:TEMP ("jp-icons-" + [guid]::NewGuid().ToString('N') + ".dll")
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)

$iconType = $asm.GetType('PowerPanes.AddIn.Panes.Icon')
$icons = [Enum]::GetValues($iconType)
$iconsType = $asm.GetType('PowerPanes.AddIn.Panes.Icons')
$draw = $iconsType.GetMethod('Draw', [Reflection.BindingFlags]'NonPublic,Public,Static')
$themeType = $asm.GetType('PowerPanes.AddIn.Panes.PaneTheme')
$theme = $themeType.GetMethod('Current', [Reflection.BindingFlags]'NonPublic,Public,Static').Invoke($null, @())

$rows = [Math]::Ceiling($icons.Count / [double]$Columns)
$labelH = 14
$cellW = $Cell + 46
$cellH = $Cell + $labelH + 6
$bmp = New-Object System.Drawing.Bitmap ($Columns * $cellW), ($rows * $cellH)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::FromArgb(0x1F, 0x1F, 0x1F))
$g.SmoothingMode = 'AntiAlias'
$ink = [System.Drawing.Color]::FromArgb(0xE6, 0xE6, 0xE6)
$font = New-Object System.Drawing.Font 'Segoe UI', 7
$gray = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(0x90, 0x90, 0x90))

for ($i = 0; $i -lt $icons.Count; $i++) {
    $col = $i % $Columns; $row = [Math]::Floor($i / $Columns)
    $x = $col * $cellW + 23; $y = $row * $cellH + 3
    $rect = New-Object System.Drawing.Rectangle $x, $y, $Cell, $Cell
    $draw.Invoke($null, @($g, $icons[$i], $rect, $ink, $theme))
    $g.DrawString($icons[$i].ToString(), $font, $gray, ($col * $cellW + 2), ($y + $Cell + 1))
}
$g.Dispose()

$big = New-Object System.Drawing.Bitmap ($bmp.Width * $Scale), ($bmp.Height * $Scale)
$gb = [System.Drawing.Graphics]::FromImage($big)
$gb.InterpolationMode = 'NearestNeighbor'
$gb.PixelOffsetMode = 'Half'
$gb.DrawImage($bmp, 0, 0, $big.Width, $big.Height)
$gb.Dispose()
$big.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
$big.Dispose(); $bmp.Dispose()
"wrote $Out"
