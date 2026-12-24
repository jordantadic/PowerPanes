#   powershell -NoProfile -ExecutionPolicy Bypass -File tools\check-package.ps1
#
# Checks the built installer without installing it.

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\setup.ps1"

$fails = 0
function Check($label, $got, $want) {
    if ("$got" -eq "$want") { "  ok    $label = $got" }
    else { $script:fails++; "  FAIL  $label = '$got', expected '$want'" }
}

Build-Setup
$exe = [IO.File]::ReadAllBytes($SetupExe)
$text = [Text.Encoding]::GetEncoding(28591).GetString($exe)

"=== what the installer will register ==="
# The installer reads the names and GUIDs from the DLL. What can still go wrong is the pane
# being created under a name that no class carries, so these are the names PaneHost asks for.
$setup   = [Reflection.Assembly]::Load($exe)
$private = [Reflection.BindingFlags]'NonPublic,Instance'
$payload = $setup.GetType('PowerPanes.Setup.Payload').GetConstructors($private)[0].Invoke(@())
$found = @{}
foreach ($c in $payload.GetType().GetField('Classes', $private).GetValue($payload)) {
    $found[$c.GetType().GetField('ProgId', $private).GetValue($c)] = $c.GetType().GetField('IsControl', $private).GetValue($c)
}
Check 'classes' $found.Count 5
Check 'the add-in itself is not a control' $found['PowerPanes.AddIn'] 'False'
foreach ($pane in 'FormatPane', 'SelectionPane', 'MovePane', 'PlayPane') {
    Check "$pane is a control" $found["PowerPanes.$pane"] 'True'
}

"=== the exe ==="
Check 'asks for no administrator' ($text -match 'level="asInvoker"') 'True'
# The folder it was built in, which on a home PC has somebody's name in it.
Check 'does not name the folder it was built in' ($text.Contains($RepoRoot)) 'False'
Check 'does not name the user who built it' ($text -match '[\\/](Users|home)[\\/]') 'False'

""
if ($fails -gt 0) { "$fails CHECK(S) FAILED"; exit 1 } else { "ALL CHECKS PASSED" }
