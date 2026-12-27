<#
  update-key.ps1 -- the secret key that updates are signed with. Everything that touches it
  is in this one file.

      powershell -ExecutionPolicy Bypass -File .\update-key.ps1
          makes the key, once
      powershell -ExecutionPolicy Bypass -File .\update-key.ps1 -Check "E:\powerpanes-update-key.pfx"
          proves that a backup opens and works

  publish.ps1 calls it with -Sign.

  RUN IT IN YOUR OWN TERMINAL, and never give the password to Claude or type it anywhere
  else. The key file is locked with that password, so a copy of the file alone is useless.
  The PUBLIC half is what the add-in carries, and anybody may see it.

  LOSING THE KEY OR ITS PASSWORD CANNOT BE UNDONE. Installed copies accept nothing else, so
  everybody would have to install the next version by hand.
#>
param(
    [string]$Check,
    [byte[]]$Sign,
    [string]$Key = (Join-Path $HOME 'PowerPanes update key\powerpanes-update-key.pfx'),
    [Security.SecureString]$Password   # only for the automatic checks, which use a throwaway key
)

$ErrorActionPreference = 'Stop'
$sha256 = [Security.Cryptography.HashAlgorithmName]::SHA256
$pkcs1  = [Security.Cryptography.RSASignaturePadding]::Pkcs1

function Get-Secret([string]$prompt) {
    if ($Password) { return $Password }
    return Read-Host $prompt -AsSecureString
}

function Open-Key([string]$path, [Security.SecureString]$with) {
    if (-not (Test-Path -LiteralPath $path)) { throw "There is no key at $path" }
    # 32 is EphemeralKeySet: the key stays in memory. Without it Windows writes a copy into
    # the user's profile.
    try { $cert = New-Object Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList $path, $with, 32 }
    catch { throw 'The key did not open. The password is wrong, or the file is damaged.' }
    return [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
}

# A short name for a key, so two copies can be compared by eye.
function Get-Name($rsa) {
    $hash = [Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($rsa.ToXmlString($false)))
    return ([BitConverter]::ToString($hash, 0, 6))
}

if ($Sign) {
    $rsa = Open-Key $Key (Get-Secret 'Password for the update key')
    return [Convert]::ToBase64String($rsa.SignData($Sign, $sha256, $pkcs1))
}

if ($Check) {
    $rsa = Open-Key $Check (Get-Secret 'Password for the update key')
    $text = [Text.Encoding]::ASCII.GetBytes('test')
    if (-not $rsa.VerifyData($text, $rsa.SignData($text, $sha256, $pkcs1), $sha256, $pkcs1)) { throw 'The key opened but does not work.' }
    Write-Host "This copy works. Key name: $(Get-Name $rsa)" -ForegroundColor Green
    return
}

# ---------------- making it ----------------

if (Test-Path -LiteralPath $Key) { throw "There is already a key at $Key. Nothing was changed." }

$first = Get-Secret 'Choose a password (16 characters or more)'
if ($first.Length -lt 16) { throw 'That is too short. Use 16 characters or more. Nothing was made.' }

$rsa  = New-Object Security.Cryptography.RSACng 3072
$name = New-Object Security.Cryptography.X509Certificates.X500DistinguishedName 'CN=PowerPanes updates'
$ask  = New-Object Security.Cryptography.X509Certificates.CertificateRequest $name, $rsa, $sha256, $pkcs1
# The certificate is only a container that Windows can lock with a password. Nothing checks
# its dates.
$cert = $ask.CreateSelfSigned([DateTimeOffset]::UtcNow, [DateTimeOffset]::UtcNow.AddYears(50))
$file = $cert.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $first)
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Key) | Out-Null
[IO.File]::WriteAllBytes($Key, $file)

# Opened again from the disk with the password typed again, so a slip shows up now and not at
# the first release.
try { $rsa = Open-Key $Key (Get-Secret 'Type the password again') }
catch {
    Remove-Item -LiteralPath $Key
    throw 'The two passwords are not the same, so nothing was kept. Run this again.'
}
$public = $rsa.ToXmlString($false)
[IO.File]::WriteAllText((Join-Path (Split-Path -Parent $Key) 'update-key.xml'), $public)

Write-Host ''
Write-Host "Done. Key name: $(Get-Name $rsa)" -ForegroundColor Green
Write-Host "SECRET, never share it:  $Key"
Write-Host 'PUBLIC, send this line to Claude:'
Write-Host ''
Write-Host $public
Write-Host ''
try { Set-Clipboard $public; Write-Host 'The public line is on your clipboard, ready to paste.' } catch { }
Write-Host 'Now copy the secret file somewhere that is not this PC, and test the copy with -Check.'
