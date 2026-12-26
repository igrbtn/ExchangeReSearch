# Stand-ins for an erasing: a case whose messages are deleted and whose mailboxes were checked, and a run
# as the window starts it. Dot-source it in BeforeAll after RestoreStandIns.ps1.

# As $script:NewRestoreCase, then the check. Checked: numbers of it that differ. NoCheck: none was made
$script:NewEraseCase = {
    param([array]$Of = @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3')), [array]$More = @(), [string[]]$Skip = @(), [int[]]$Unsure = @(), [array]$NoCopy = @(), [hashtable]$Checked = @{}, [switch]$NoCheck)
    & $script:NewRestoreCase -Of $Of -More $More -Skip $Skip -Unsure $Unsure -NoCopy $NoCopy
    $script:EwsMayErase = @{}; $script:EwsMayEraseNow.Clear(); $script:EwsNeverErase.Clear()
    $script:Case.Wipe = $null; $script:Case.Picked = @{}
    if (-not $NoCheck) { & $script:Checked2 -With $Checked }
    $script:Hook.Clear(); $script:Calls.Clear(); $script:Deleted.Clear()
}
# A complete check of all mailboxes, just now, with its file. With: numbers that differ
$script:Checked2 = {
    param([hashtable]$With = @{})
    $c = $script:Case
    $now = Format-UtcTime ([datetime]::UtcNow)
    $c.Seen = @{ from = $now; to = $now; read = 3; scope = 3; notRead = 0; doubt = 0; left = 0; removed = 3; removedIn = 3 }
    foreach ($k in $With.Keys) { $c.Seen[$k] = $With[$k] }
    $e = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
    $no = Get-NextFileNumber -Path $c.Incident.Path -Kind 'verify'
    $path = Get-IncidentFilePath -Path $c.Incident.Path -Kind 'verify' -Number $no
    $sha = Write-IncidentFile -Path $path -Kind 'verify' -Fact @{ plan = 1; counts = $c.Seen } -Line @()
    $null = Add-IncidentEntry -Incident $c.Incident -Type VERIFY -With @{ of = $e; plan = 1; run = $c.Run; result = 'OK'; counts = $c.Seen; file = (Split-Path $path -Leaf); sha256 = $sha }
}
# Confirmed first, as the window does it
$script:Pick = {
    param([int[]]$No, [switch]$Check, [int[]]$Found = @(), $Facts)
    $c = $script:Case
    $c.Run++
    foreach ($n in $No) { if ($n) { $c.Picked[$n] = 'OK' } }
    foreach ($n in $Found) { if ($n) { $c.Picked[$n] = $script:OnlyFound } }
    $c.Wipe = New-EraseControl -Chosen $c.Picked.Clone() -Outcome $(if ($c.Wipe) { $c.Wipe.Outcome.Clone() } else { @{} })
    $all = @(@($No) + @($Found) | Where-Object { $_ })
    $with = @{ action = 'Erase'; plan = 1; run = $c.Run; check = [bool]$Check; items = @($No | Where-Object { $_ }); found = @($Found); messages = $all.Count; quarantine = 'quar@x.test' }
    if ($Facts) { $with.facts = $Facts }
    $null = Add-IncidentEntry -Incident $c.Incident -Type CONFIRMED -With $with
}
$script:Erase = {
    param([int[]]$No, [int[]]$Found = @(), [switch]$Check, [int]$Messages = -1, [scriptblock]$Before)
    $c = $script:Case
    if (-not $Check -and -not $No -and -not $Found) { $No = @(1..$c.Total | Where-Object { $o = $c.Control.Outcome[$_]; $o.outcome -ceq 'OK' -and $o.code -cne $script:OnlyFound -and "$(if ($c.Wipe) { $c.Wipe.Outcome[$_].outcome })" -cin '', 'FAILED', 'NOT STARTED' }) }
    & $script:Pick -No $No -Found $Found -Check:$Check
    if ($Before) { & $Before $c.Wipe }
    $all = [int[]]@(@($No) + @($Found) | Where-Object { $_ })
    if ($Messages -lt 0) { $Messages = $all.Count }
    Invoke-PlanErase -Connection (& $script:Https) -Control $c.Wipe -Check:$Check -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test'; Copies = $c.Copies; Deleted = $c.Control.Outcome; No = $all; Messages = $Messages }
}
$script:ReopenWipe = {
    param([byte[]]$Journal)
    $story = & $script:Reopen $Journal
    $script:EwsMayErase = @{}; $script:EwsMayEraseNow.Clear()
    $c = $script:Case
    $c.Picked = $story.Erase.Chosen
    $c.Wipe = New-EraseControl -Chosen $c.Picked -Outcome $story.Erase.Outcome
    $story
}
$script:Fell = { (@(foreach ($n in 1..$script:Case.Total) { $o = $script:Case.Wipe.Outcome[$n]; if ($o) { "$($o.outcome)$(if ($o.code) { ":$($o.code)" })" } else { '-' } }) -join ' ') }
$script:WhyWipe = { param([int]$No = 1) $script:Case.Wipe.Outcome[$No].reason }
$script:After = { Get-DeleteState -Count (Get-DeleteCount -Control $script:Case.Control) -Verify $script:Case.Seen }
$script:StateWipe = { param([hashtable]$With = @{}) Get-EraseState -Count (Get-EraseCount -Control $script:Case.Wipe) -After (& $script:After) -Deleted (Get-DeleteCount -Control $script:Case.Control).ok @With }
# How often the server was asked to erase something
$script:Wipes = { @($script:Calls | Where-Object { $_ -like 'DeleteItem*' }).Count }
