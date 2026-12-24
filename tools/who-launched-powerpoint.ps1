# Run this while the unwanted PowerPoint is on screen. It names what started it.
# No COM is used, so running it cannot itself keep PowerPoint alive.
$ErrorActionPreference = 'SilentlyContinue'

$procs = Get-CimInstance Win32_Process -Filter "Name = 'POWERPNT.EXE'"
if (-not $procs) { 'No PowerPoint is running.'; exit 0 }

foreach ($p in $procs) {
    ''
    "PowerPoint pid $($p.ProcessId)"
    "  started           : $($p.CreationDate)"
    $age = (Get-Date) - $p.CreationDate
    "  running for       : {0:n0} min {1:n0} s" -f $age.TotalMinutes, $age.Seconds
    if ($age.TotalMinutes -gt 2) {
        "  >> THIS IS THE SAME PROCESS THAT NEVER EXITED. It started well before you closed"
        "     PowerPoint, so nothing relaunched it -- it simply never died, and what looks"
        "     like a new blank session is this process showing its start screen again."
    } else {
        "  >> This process started just now, so something really did LAUNCH it."
        "     Whatever is named below as its parent is the culprit."
    }
    "  its command line  : $($p.CommandLine)"
    $parent = Get-CimInstance Win32_Process -Filter "ProcessId = $($p.ParentProcessId)"
    if ($parent) {
        "  LAUNCHED BY       : $($parent.Name)  (pid $($p.ParentProcessId))"
        "  parent's path     : $($parent.ExecutablePath)"
        "  parent's cmd line : $($parent.CommandLine)"
    } else {
        "  LAUNCHED BY       : pid $($p.ParentProcessId), which has since exited"
        "  (explorer.exe means the shell started it; a named app means that app did)"
    }
}
''
'--- recent Office crash or restart records ---'
$ev = Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = (Get-Date).AddHours(-2) } -MaxEvents 300 |
      Where-Object { $_.Message -match 'POWERPNT|PowerPoint' }
if ($ev) { $ev | Select-Object -First 8 TimeCreated, ProviderName, Id, @{n='Message';e={ $_.Message.Split("`n")[0] }} | Format-List }
else { '  none in the last 2 hours' }
