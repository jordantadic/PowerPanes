# check-release.ps1 -- downloads the published release the way an installed copy does, with
# the add-in's own update code. Run it after publishing. It installs nothing.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\check-release.ps1

param([string]$Dll = (Join-Path (Split-Path -Parent $PSScriptRoot) 'src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll'))

$ErrorActionPreference = 'Stop'
$feed   = [Reflection.Assembly]::LoadFrom($Dll).GetType('PowerPanes.AddIn.UpdateFeed')
$static = [Reflection.BindingFlags]'NonPublic,Static'
$inside = [Reflection.BindingFlags]'NonPublic,Instance'
function Ask([string]$method, [object[]]$with) {
    $plain = [object[]]@($with | ForEach-Object { $_.PSObject.BaseObject })
    try { return $feed.GetMethod($method, $static).Invoke($null, $plain) }
    catch { throw $_.Exception.GetBaseException().Message }
}
function Get-Part($release, $name) { $release.GetType().GetProperty($name, $inside).GetValue($release) }

$latest = 'https://github.com/jordantadic/PowerPanes/releases/latest/download'
$public = $feed.GetMethod('PublicKey', $static).Invoke($null, @())
$folder = Join-Path ([IO.Path]::GetTempPath()) "pp-release-$PID"
$fails  = 0
$found  = @{}
try {
    foreach ($address in "$latest/latest.json", $feed.GetField('Address', $static).GetValue($null)) {
        $address
        try {
            $release = Ask 'Read' @($address, $public)
            $found[$address] = Get-Part $release 'Sha256'
            "  ok    offers $(Get-Part $release 'Version'), signed by the owner"
            "        from $(Get-Part $release 'Url')"
            $path = Ask 'Download' @($release, $folder)
            "  ok    the installer downloads and matches its fingerprint ($((Get-Item $path).Length) bytes)"
        }
        catch { $fails++; "  FAIL  $_" }
    }

    "$latest/PowerPanes-Setup.exe"
    try {
        New-Item -ItemType Directory -Force $folder | Out-Null
        $file = Join-Path $folder 'button.exe'
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest "$latest/PowerPanes-Setup.exe" -OutFile $file -UseBasicParsing
        if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $found["$latest/latest.json"]) { throw 'is not the installer that latest.json describes' }
        '  ok    the Download button gives the same installer'
    }
    catch { $fails++; "  FAIL  $_" }

    if (@($found.Values | Select-Object -Unique).Count -gt 1) { $fails++; '  FAIL  the website and GitHub offer different installers' }
}
finally { Remove-Item $folder -Recurse -Force -ErrorAction SilentlyContinue }

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { 'ALL CHECKS PASSED' }
