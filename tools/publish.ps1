<#
  publish.ps1 -- make the two files a release needs. It uploads nothing.

      powershell -ExecutionPolicy Bypass -File .\tools\publish.ps1 -Notes "What is new, in a sentence."

  dist\<version>\PowerPanes-Setup-<version>.exe   what people download
  dist\<version>\latest.json                      what installed copies read to find out

  Raise the version in src\Directory.Build.props first. docs\releasing.md has the steps.

  latest.json CARRIES THE INSTALLER'S FINGERPRINT, and the add-in refuses a download that
  does not match it. So if the installer is ever changed after this has run (signing it is
  a change), run this again with -SkipBuild rather than editing the file.
#>
param(
    [string]$Notes = '',

    # The folder the installer will be downloaded from. latest.json is the only thing that
    # knows it, so it can be a different place for every release.
    [string]$DownloadFrom = 'https://jordantadic.com/powerpanes',

    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\setup.ps1"

# A BUG REPORT HAS TO NAME A BUILD. The add-in logs its version and commit at every start,
# so a build made from uncommitted changes would name a commit it is not.
if (& git -C $RepoRoot status --porcelain) {
    throw 'There are uncommitted changes. Commit them first, so the release can be traced to its code.'
}

if (-not $SkipBuild) { Build-Setup }

$version = [Diagnostics.FileVersionInfo]::GetVersionInfo($SetupExe).FileVersion -replace '^(\d+\.\d+\.\d+).*$', '$1'
$folder  = Join-Path $RepoRoot "dist\$version"
$name    = "PowerPanes-Setup-$version.exe"
$exe     = Join-Path $folder $name
New-Item -ItemType Directory -Force -Path $folder | Out-Null

# With -SkipBuild an installer already in dist is kept, because it may have been signed.
if (-not ($SkipBuild -and (Test-Path $exe))) { Copy-Item $SetupExe $exe -Force }

$json = [ordered]@{
    version = $version
    url     = "$($DownloadFrom.TrimEnd('/'))/$name"
    sha256  = (Get-FileHash $exe -Algorithm SHA256).Hash
    notes   = $Notes
} | ConvertTo-Json
# Not Set-Content -Encoding utf8: Windows PowerShell adds a byte order mark, and JSON
# readers are entitled to refuse one.
[IO.File]::WriteAllText((Join-Path $folder 'latest.json'), $json)

Write-Host ''
Write-Host "PowerPanes $version is ready in $folder" -ForegroundColor Green
Write-Host 'Upload the installer first and latest.json last: the moment latest.json is up,'
Write-Host 'every installed copy starts offering this version.'
