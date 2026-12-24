<#
  Does this idMso exist in THIS build of PowerPoint?

  Four of six Zoom guesses were wrong and nine of ten video-Start guesses were wrong, so
  nothing in Mso.cs is written from memory -- it is probed first. GetEnabledMso answers
  True or False for a real id and RAISES for an invented one, which is the distinction
  this prints; Mso.Enabled() swallows that difference on purpose, so it cannot be used
  here.

  It ATTACHES to a running PowerPoint and never starts or quits one, because quitting an
  instance somebody else opened would take their unsaved work with it.

      powershell -NoProfile -File tools\probe-mso.ps1 AnimationEffectOptions Foo Bar
#>
param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Ids)

if (-not $Ids) { Write-Host 'Pass one or more idMso values.'; exit 2 }

try { $pp = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }
catch {
    Write-Host 'No running PowerPoint to ask. Open PowerPoint and run this again.'
    exit 3
}

$bars = $pp.CommandBars
foreach ($id in $Ids) {
    try {
        $on = $bars.GetEnabledMso($id)
        $label = ''
        try { $label = $bars.GetLabelMso($id) } catch { }
        '{0,-38} EXISTS  enabled={1,-5} label="{2}"' -f $id, $on, $label
    }
    catch {
        '{0,-38} no such id' -f $id
    }
}
