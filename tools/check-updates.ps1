#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\check-updates.ps1
#
# Drives the add-in's own update code against a web server on this PC: what it accepts, and
# above all what it refuses. It installs nothing and writes only to the temp folder.

param([string]$Dll = (Join-Path (Split-Path -Parent $PSScriptRoot) 'src\PowerPanes.AddIn\bin\Release\PowerPanes.AddIn.dll'))

$ErrorActionPreference = 'Stop'
$fails = 0
function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

$feed = [Reflection.Assembly]::LoadFrom($Dll).GetType('PowerPanes.AddIn.UpdateFeed')
$static = [Reflection.BindingFlags]'NonPublic,Static'
# Returns the result, or "refused: why" when the add-in throws.
function Ask([string]$method, [object[]]$with) {
    # PowerShell wraps values that have been through its pipeline, and Invoke refuses the
    # wrapper.
    $plain = [object[]]@($with | ForEach-Object { $_.PSObject.BaseObject })
    try { return $feed.GetMethod($method, $static).Invoke($null, $plain) }
    catch { return "refused: $($_.Exception.GetBaseException().Message)" }
}
function Get-Part($release, $name) {
    $release.GetType().GetProperty($name, [Reflection.BindingFlags]'NonPublic,Instance').GetValue($release)
}

$root = Join-Path ([IO.Path]::GetTempPath()) "pp-updates-$PID"
$out  = Join-Path $root 'downloaded'
New-Item -ItemType Directory -Force $root | Out-Null
$fake = [Text.Encoding]::ASCII.GetBytes('pretend this is an installer')
[IO.File]::WriteAllBytes((Join-Path $root 'setup.exe'), $fake)
$hash = (Get-FileHash (Join-Path $root 'setup.exe') -Algorithm SHA256).Hash

# A throwaway key, made and used by the same script as the real one.
$keyTool  = Join-Path $PSScriptRoot 'update-key.ps1'
$password = ConvertTo-SecureString 'only for this test' -AsPlainText -Force
$keyFile  = Join-Path $root 'key\test.pfx'
& $keyTool -Key $keyFile -Password $password 6> $null
$public   = [IO.File]::ReadAllText((Join-Path $root 'key\update-key.xml'))

$port = Get-Random -Minimum 20000 -Maximum 40000
$server = Start-Job -ArgumentList $root, $port {
    param($root, $port)
    $web = New-Object Net.HttpListener
    $web.Prefixes.Add("http://localhost:$port/")
    $web.Start()
    while ($true) {
        $ask = $web.GetContext()
        if ($ask.Request.Url.AbsolutePath -eq '/stop') { $ask.Response.Close(); $web.Stop(); return }
        $file = Join-Path $root $ask.Request.Url.AbsolutePath.Trim('/')
        if ($ask.Request.Url.AbsolutePath -eq '/elsewhere') { $ask.Response.Redirect('http://example.com/latest.json') }
        elseif (Test-Path $file -PathType Leaf) {
            $bytes = [IO.File]::ReadAllBytes($file)
            $ask.Response.OutputStream.Write($bytes, 0, $bytes.Length)
        }
        else { $ask.Response.StatusCode = 404 }
        $ask.Response.Close()
    }
}
try {
    $site = "http://localhost:$port"
    # Signs what it is given, unless told what to put in the signature's place.
    function Write-Feed($version, $url, $sha, $signature) {
        if ($null -eq $signature -and $version -match '^[\d.]+$') {
            $text = Ask 'SignedText' @([Version]$version, $sha, 'New things.')
            $signature = & $keyTool -Sign $text -Key $keyFile -Password $password
        }
        [IO.File]::WriteAllText((Join-Path $root 'latest.json'),
            (@{ version = $version; url = $url; sha256 = $sha; notes = 'New things.'; signature = $signature } | ConvertTo-Json))
    }
    function Read-Feed { Ask 'Read' @("$site/latest.json", $public) }
    function Edit-Feed($from, $to) {
        $file = Join-Path $root 'latest.json'
        [IO.File]::WriteAllText($file, [IO.File]::ReadAllText($file).Replace($from, $to))
    }
    Write-Feed '9.8.7' "$site/setup.exe" $hash
    for ($i = 0; $i -lt 40; $i++) {
        $release = Ask 'Read' @("$site/latest.json", $public)
        if ("$release" -notlike 'refused*') { break }
        Start-Sleep -Milliseconds 250
    }

    "=== a good release ==="
    Check 'version' (Get-Part $release 'Version') '9.8.7'
    Check 'notes' (Get-Part $release 'Notes') 'New things.'
    $path = Ask 'Download' @($release, $out)
    Check 'saved as' (Split-Path -Leaf $path) 'PowerPanes-Setup-9.8.7.exe'
    Check 'same bytes' (Get-FileHash $path -Algorithm SHA256).Hash $hash
    Remove-Item $out -Recurse -Force

    "=== comparing versions ==="
    Check '0.3.0 against an assembly''s 0.3.0.0' (Ask 'ThreeParts' @([Version]'0.3')) (Ask 'ThreeParts' @([Version]'0.3.0.0'))
    Check '0.10.0 is newer than 0.9.0' ((Ask 'ThreeParts' @([Version]'0.10.0')) -gt (Ask 'ThreeParts' @([Version]'0.9.0'))) 'True'

    "=== signatures ==="
    $signed = '*not signed by the maker*'
    Edit-Feed "$site/setup.exe" "$site/moved.exe"
    Check 'the download can move without the key' (Get-Part (Read-Feed) 'Url') "$site/moved.exe"
    Edit-Feed 'New things.' 'Call this number.'
    Check 'changed notes' ("$(Read-Feed)" -like $signed) 'True'
    Write-Feed '9.8.7' "$site/setup.exe" $hash
    Edit-Feed '9.8.7' '9.8.8'
    Check 'a changed version' ("$(Read-Feed)" -like $signed) 'True'
    Write-Feed '9.8.7' "$site/setup.exe" $hash
    Edit-Feed $hash ('A' * 64)
    Check 'a swapped installer' ("$(Read-Feed)" -like $signed) 'True'
    Write-Feed '9.8.7' "$site/setup.exe" $hash ''
    Check 'no signature' ("$(Read-Feed)" -like $signed) 'True'
    Write-Feed '9.8.7' "$site/setup.exe" $hash 'not base64!'
    Check 'nonsense for a signature' ("$(Read-Feed)" -like $signed) 'True'
    Write-Feed '9.8.7' "$site/setup.exe" $hash
    Check 'a build without a key' ("$(Ask 'Read' @("$site/latest.json", ''))" -like '*without the key*') 'True'
    & $keyTool -Key (Join-Path $root 'other\test.pfx') -Password $password 6> $null
    $other = [IO.File]::ReadAllText((Join-Path $root 'other\update-key.xml'))
    Check 'somebody else''s key' ("$(Ask 'Read' @("$site/latest.json", $other))" -like $signed) 'True'

    "=== looking after the key ==="
    function Try-Key([hashtable]$with) { try { "$(& $keyTool @with 6>&1)" } catch { "refused: $_" } }
    Check 'a good backup' ((Try-Key @{ Check = $keyFile; Password = $password }) -like 'This copy works*') 'True'
    $wrong = ConvertTo-SecureString 'some other password' -AsPlainText -Force
    Check 'the wrong password' ((Try-Key @{ Check = $keyFile; Password = $wrong }) -like 'refused*did not open*') 'True'
    $before = (Get-FileHash $keyFile).Hash
    Check 'making it twice' ((Try-Key @{ Key = $keyFile; Password = $password }) -like 'refused*already a key*') 'True'
    Check '  and the first one is untouched' (Get-FileHash $keyFile).Hash $before
    $short = ConvertTo-SecureString 'short' -AsPlainText -Force
    Check 'a short password' ((Try-Key @{ Key = (Join-Path $root 'short.pfx'); Password = $short }) -like 'refused*too short*') 'True'

    "=== what it refuses ==="
    Write-Feed '9.8.7' "$site/setup.exe" ('0' * 64)
    Check 'a wrong fingerprint' ("$(Ask 'Download' @((Ask 'Read' @("$site/latest.json", $public)), $out))" -like 'refused*fingerprint*') 'True'
    Check '  and nothing was saved' (Test-Path $out) 'False'
    Write-Feed '9.8.7' 'http://example.com/setup.exe' $hash
    Check 'an unencrypted download' ("$(Ask 'Read' @("$site/latest.json", $public))" -like 'refused*secure*') 'True'
    Write-Feed '9.8.7' 'file:///c:/setup.exe' $hash
    Check 'a file address' ("$(Ask 'Read' @("$site/latest.json", $public))" -like 'refused*secure*') 'True'
    Write-Feed '..\..\evil' "$site/setup.exe" $hash
    Check 'a version that is not a number' ("$(Ask 'Read' @("$site/latest.json", $public))" -like 'refused*version*') 'True'
    Write-Feed '9.8.7' "$site/setup.exe" '' 'x'
    Check 'no fingerprint' ("$(Ask 'Read' @("$site/latest.json", $public))" -like 'refused*SHA-256*') 'True'
    [IO.File]::WriteAllText((Join-Path $root 'latest.json'), '<html>Page not found</html>')
    Check 'a web page where the file should be' ("$(Ask 'Read' @("$site/latest.json", $public))" -like 'refused*') 'True'
    Check 'a missing file' ("$(Ask 'Read' @("$site/nothing.json", $public))" -like 'refused*404*') 'True'
    Check 'an unencrypted feed' ("$(Ask 'Read' @('http://example.com/latest.json', $public))" -like 'refused*') 'True'
}
finally {
    # ASKED TO STOP, NOT STOPPED: Stop-Job waits for the server to finish waiting for a
    # request, which it never does.
    try { Invoke-WebRequest "http://localhost:$port/stop" -UseBasicParsing -TimeoutSec 5 | Out-Null } catch { }
    Wait-Job $server -Timeout 5 | Out-Null
    if ($server.State -eq 'Completed') { Remove-Job $server }
    Remove-Item $root -Recurse -Force -ErrorAction SilentlyContinue
}

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
