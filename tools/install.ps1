<#
  install.ps1 -- build PowerPanes and install it for the current user.

      powershell -ExecutionPolicy Bypass -File .\tools\install.ps1

  This builds PowerPanes Setup and runs it without its window. IT IS THE SAME INSTALLER
  EVERYBODY ELSE GETS, on purpose: the code other people run is exercised on every
  development install rather than once per release, and there is no second copy to drift.
#>
param([switch]$SkipBuild)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\setup.ps1"

if (-not $SkipBuild) { Build-Setup }

switch (Invoke-Setup '/quiet') {
    0 {
        Write-Host ''
        Write-Host 'Installed. Start PowerPoint and look for the PowerPanes tab.' -ForegroundColor Green
        Write-Host "Log file: $(Join-Path $env:LOCALAPPDATA 'PowerPanes\addin.log')"
        exit 0
    }
    2 {
        Write-Host 'PowerPoint is running. Close it first: it holds the add-in file open, so' -ForegroundColor Yellow
        Write-Host 'the new build cannot replace the installed one.' -ForegroundColor Yellow
        exit 1
    }
    default { Show-SetupFailure; exit 1 }
}
