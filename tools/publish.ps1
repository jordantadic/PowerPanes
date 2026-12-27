<#
  publish.ps1 -- make the two files a release needs. It uploads nothing.

      powershell -ExecutionPolicy Bypass -File .\tools\publish.ps1 -Notes "What is new, in a sentence."

  dist\<version>\PowerPanes-Setup.exe   what people download
  dist\<version>\latest.json            what installed copies read to find out

  Raise the version in src\Directory.Build.props first. docs\releasing.md has the steps.

  latest.json CARRIES THE INSTALLER'S FINGERPRINT, and the add-in refuses a download that
  does not match it. So if the installer is ever changed after this has run (signing it is
  a change), run this again with -SkipBuild rather than editing the file.

  IT ALSO CARRIES A SIGNATURE, and the add-in refuses an update without one. This asks for
  the update key's password, so run it in your own terminal. update-key.ps1 explains the key.
#>
param(
    [string]$Notes = '',

    # The folder the installer will be downloaded from. latest.json is the only thing that
    # knows it, so it can be a different place for every release. Left out, it is this
    # version's own release on GitHub.
    [string]$DownloadFrom,

    [switch]$SkipBuild,

    # Makes the files without the key. Fine for trying the installer; no installed copy will
    # accept the result as an update.
    [switch]$Unsigned,

    [string]$Key,
    [Security.SecureString]$Password   # only for the automatic checks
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
# THE SAME NAME EVERY TIME, because the website's Download button links to this file in
# whichever release is the latest. A version in the name would break it at every release.
$name    = 'PowerPanes-Setup.exe'
$github  = 'https://github.com/jordantadic/PowerPanes/releases'
# This version's own address and not GitHub's "latest" one, so a latest.json can never be
# paired with another version's installer.
if (-not $DownloadFrom) { $DownloadFrom = "$github/download/v$version" }
$exe     = Join-Path $folder $name
New-Item -ItemType Directory -Force -Path $folder | Out-Null

# With -SkipBuild an installer already in dist is kept, because it may have been signed.
if (-not ($SkipBuild -and (Test-Path $exe))) { Copy-Item $SetupExe $exe -Force }

$release = [ordered]@{
    version = $version
    url     = "$($DownloadFrom.TrimEnd('/'))/$name"
    sha256  = (Get-FileHash $exe -Algorithm SHA256).Hash
    notes   = $Notes
}
# Not Set-Content -Encoding utf8: Windows PowerShell adds a byte order mark, and JSON
# readers are entitled to refuse one.
$feedFile = Join-Path $folder 'latest.json'
function Save-Feed { [IO.File]::WriteAllText($feedFile, ($release | ConvertTo-Json)) }

if (-not $Unsigned) {
    # The add-in's own code says what to sign and has the last word on the result. Loaded
    # from bytes, because loading it by name would lock the DLL against the next build.
    $dll  = Join-Path $RepoRoot 'src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll'
    $feed = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes($dll)).GetType('PowerPanes.AddIn.UpdateFeed')
    function Invoke-Feed([string]$method, [object[]]$with) {
        try { return , $feed.GetMethod($method, [Reflection.BindingFlags]'NonPublic,Static').Invoke($null, $with) }
        catch { throw $_.Exception.GetBaseException().Message }
    }
    $public = Invoke-Feed 'PublicKey' @()
    if (-not $public) { throw 'src\PowerPanes.AddIn\update-key.xml is missing. Make the key with tools\update-key.ps1 first.' }

    Write-Host ''
    Write-Host "About to sign PowerPanes $version"
    Write-Host "  Notes: $Notes"
    $keyArgs = @{ Sign = (Invoke-Feed 'SignedText' @([Version]$version, [string]$release.sha256, [string]$Notes)) }
    if ($Key) { $keyArgs.Key = $Key }
    if ($Password) { $keyArgs.Password = $Password }
    $release.signature = & "$PSScriptRoot\update-key.ps1" @keyArgs

    Save-Feed
    try { Invoke-Feed 'Parse' @([IO.File]::ReadAllBytes($feedFile), [string]$public) | Out-Null }
    catch {
        Remove-Item $feedFile
        throw "Installed copies would refuse this release, so latest.json was not kept: $_"
    }
}
else { Save-Feed }

Write-Host ''
Write-Host "PowerPanes $version is ready in $folder" -ForegroundColor Green
if ($Unsigned) { Write-Host 'NOT SIGNED: do not upload this one. Installed copies would refuse it.' -ForegroundColor Yellow }
else {
    $page = "$github/new?tag=v$version&target=$(& git -C $RepoRoot rev-parse HEAD)" +
            "&title=PowerPanes%20$version&body=$([Uri]::EscapeDataString($Notes))"
    Write-Host 'Open this page, drag both files onto it, and choose Publish release:'
    Write-Host "  $page"
    Write-Host 'From then on, the website and every installed copy offer this version.'
}
