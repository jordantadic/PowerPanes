# setup.ps1 -- shared by install.ps1, uninstall.ps1, publish.ps1 and the checks. Dot-source
# it. It builds and runs PowerPanes Setup, and does nothing on its own.

$script:RepoRoot  = Split-Path -Parent $PSScriptRoot
$script:SetupExe  = Join-Path $RepoRoot 'src\PowerPanes.Setup\bin\Release\PowerPanes.Setup.exe'
$script:SetupLog  = Join-Path $env:LOCALAPPDATA 'PowerPanes\setup.log'

function Build-Setup {
    Write-Host 'Building...'
    & dotnet build (Join-Path $RepoRoot 'src\PowerPanes.Setup\PowerPanes.Setup.csproj') -c Release -v minimal | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'The build failed, so nothing was changed.' }
}

# Returns the exit code: 0 done, 1 failed, 2 PowerPoint is running.
function Invoke-Setup([string]$arguments, [string]$exe = $SetupExe) {
    if (-not (Test-Path $exe)) { throw "Cannot find $exe" }
    return (Start-Process $exe -ArgumentList $arguments -Wait -PassThru).ExitCode
}

function Show-SetupFailure {
    Write-Host "It did not work. The end of $SetupLog says:" -ForegroundColor Red
    if (Test-Path $SetupLog) { Get-Content $SetupLog -Tail 12 }
}
