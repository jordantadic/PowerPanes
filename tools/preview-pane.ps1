<#
  preview-pane.ps1 -- build a pane (Format or Move) and draw it to a PNG, without
  PowerPoint. Pass -Which Move for PowerMove.

      powershell -STA -ExecutionPolicy Bypass -File .\tools\preview-pane.ps1

  Two things this catches in about a second that otherwise cost a full install-and-launch:
  a constructor that throws (which arrives through PowerPoint as a bare
  NullReferenceException from CoCreateInstance, naming nothing), and a section that lays
  itself out wrongly.

  It shows the EMPTY state. The sections read their values from a live selection, so a
  populated pane still has to be looked at in PowerPoint; this only answers "does it build
  and does it stack".

  -Expand opens every section, which is the arrangement worth checking.
#>
param(
    # WHICH PANE. It was FormatPane only, which left PowerMove -- PowerPath, PowerPause and
    # the transition row -- with no way to be looked at short of installing.
    # NOT $Pane. The script already has a $pane holding the control, PowerShell variable
    # names are case-insensitive, and a ValidateSet is enforced on every ASSIGNMENT -- so
    # storing the pane object in it failed validation against 'Format','Move'.
    [ValidateSet('Format','Move')]
    [string]$Which = 'Format',
    [int]$Width = 300,
    [int]$Height = 760,
    [switch]$Expand,
    [string]$Out = "$env:TEMP\powerpanes-format.png",
    [string]$Configuration = 'Release'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$repoRoot = Split-Path -Parent $PSScriptRoot
$dll = Join-Path $repoRoot "src\PowerPanes.AddIn\bin\$Configuration\PowerPanes.AddIn.dll"
if (-not (Test-Path $dll)) { throw "Build first: cannot find $dll" }

# Load a COPY. Loading the built DLL itself locks it, and the next build then fails.
$shadow = Join-Path $env:TEMP ('powerpanes-preview-' + [Guid]::NewGuid().ToString('N') + '.dll')
Copy-Item $dll $shadow
$asm = [Reflection.Assembly]::LoadFrom($shadow)

$flags = [Reflection.BindingFlags]'NonPublic,Instance'
$paneType = $asm.GetType('PowerPanes.AddIn.Panes.' + $Which + 'Pane')
$pane = [Activator]::CreateInstance($paneType)
$pane.Size = New-Object Drawing.Size($Width, $Height)

if ($Expand) {
    $sections = $paneType.GetField('_sections', $flags).GetValue($pane)
    foreach ($s in $sections) {
        $s.GetType().GetProperty('Expanded', $flags).SetValue($s, $true)
    }
}

# A control only lays out and paints once it has a window, so give it a real form.
$form = New-Object Windows.Forms.Form
$form.FormBorderStyle = 'None'
$form.StartPosition = 'Manual'
$form.Location = New-Object Drawing.Point(-4000, -4000)
$form.ClientSize = New-Object Drawing.Size($Width, $Height)
$form.Controls.Add($pane)
$form.Show()
[Windows.Forms.Application]::DoEvents()
$pane.PerformLayout()
[Windows.Forms.Application]::DoEvents()

$bitmap = New-Object Drawing.Bitmap($Width, $Height)
$pane.DrawToBitmap($bitmap, (New-Object Drawing.Rectangle(0, 0, $Width, $Height)))
$bitmap.Save($Out, [Drawing.Imaging.ImageFormat]::Png)
$bitmap.Dispose()
$form.Close()
$form.Dispose()
Write-Host "wrote $Out"
