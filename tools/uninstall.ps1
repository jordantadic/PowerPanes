<#
  uninstall.ps1 -- remove PowerPanes, its files and its settings for the current user.

      powershell -ExecutionPolicy Bypass -File .\tools\uninstall.ps1

  The same as removing it from Windows Settings > Apps > Installed apps.
#>
param([switch]$SkipBuild)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\setup.ps1"

if (-not $SkipBuild) { Build-Setup }

switch (Invoke-Setup '/uninstall /quiet') {
    0 { Write-Host 'Uninstalled. The PowerPanes tab will be gone next time PowerPoint starts.' -ForegroundColor Green; exit 0 }
    2 { Write-Host 'PowerPoint is running. Close it first, or it will keep the add-in loaded.' -ForegroundColor Yellow; exit 1 }
    default { Show-SetupFailure; exit 1 }
}
