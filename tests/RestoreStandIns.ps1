# Stand-ins for a restore: a case whose messages are deleted already, and a run as the window starts
# it. Dot-source it in BeforeAll after DeleteStandIns.ps1.

# As $script:NewDeleteCase, then deletes. Unsure: numbers whose deletion the server does not confirm
$script:NewRestoreCase = {
    param([array]$Of = @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3')), [array]$More = @(), [string[]]$Skip = @(), [int[]]$Unsure = @(), [array]$NoCopy = @())
    & $script:NewDeleteCase -Of $Of -More $More -Skip $Skip -NoCopy $NoCopy
    $script:Case.Back = $null; $script:Case.Chosen = @{}
    & $script:Delete
    foreach ($n in $Unsure) {
        $o = $script:Case.Control.Outcome[$n]
        $o.code = $script:OnlyFound
        $entry = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Check'; plan = 1; run = $script:Case.Run; items = @($n) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = $entry; action = 'Check'; plan = 1; run = $script:Case.Run; items = @($o) }
    }
    $script:Hook.Clear(); $script:Calls.Clear(); $script:Moved.Clear()
}
# Confirmed first, as the window does it. No: numbers that were chosen, all that are still open by default
$script:Confirm = {
    param([int[]]$No, [switch]$Check, [int[]]$Found = @())
    $c = $script:Case
    $c.Run++
    $all = @($No) + @($Found) | Where-Object { $_ }
    foreach ($n in $No) { $c.Chosen[$n] = 'OK' }
    foreach ($n in $Found) { $c.Chosen[$n] = $script:OnlyFound }
    $c.Back = New-RestoreControl -Chosen $c.Chosen.Clone() -Outcome $(if ($c.Back) { $c.Back.Outcome.Clone() } else { @{} })
    $null = Add-IncidentEntry -Incident $c.Incident -Type CONFIRMED -With @{ action = 'Restore'; plan = 1; run = $c.Run; check = [bool]$Check; items = @($No | Where-Object { $_ }); found = @($Found); messages = @($all).Count; quarantine = 'quar@x.test' }
}
$script:Restore = {
    param([int[]]$No, [int[]]$Found = @(), [switch]$Check, [int]$Messages = -1, [scriptblock]$Before)
    $c = $script:Case
    if (-not $Check -and -not $No -and -not $Found) { $No = @(1..$c.Total | Where-Object { $o = $c.Control.Outcome[$_]; $o.outcome -ceq 'OK' -and $o.code -cne $script:OnlyFound -and "$(if ($c.Back) { $c.Back.Outcome[$_].outcome })" -cin '', 'FAILED', 'NOT STARTED' }) }
    & $script:Confirm -No $No -Found $Found -Check:$Check
    if ($Before) { & $Before $c.Back }
    $all = [int[]]@(@($No) + @($Found) | Where-Object { $_ })
    if ($Messages -lt 0) { $Messages = $all.Count }
    Invoke-PlanRestore -Connection (& $script:Https) -Control $c.Back -Check:$Check -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test'; Copies = $c.Copies; Deleted = $c.Control.Outcome; No = $all; Messages = $Messages }
}
$script:ReopenBack = {
    param([byte[]]$Journal)
    $story = & $script:Reopen $Journal
    $script:EwsMayRestore = @{}; $script:EwsMayMove.Clear()
    $c = $script:Case
    $c.Chosen = $story.Restore.Chosen
    $c.Back = New-RestoreControl -Chosen $c.Chosen -Outcome $story.Restore.Outcome
    $story
}
# A check of all mailboxes after the deletion that has found nothing more. With: numbers that differ
$script:Seen3 = {
    param([hashtable]$With = @{})
    $c = $script:Case
    $e = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
    $c.Seen = @{ read = 3; scope = 3; left = 0; removedIn = 3 }
    foreach ($k in $With.Keys) { $c.Seen[$k] = $With[$k] }
    $null = Add-IncidentEntry -Incident $c.Incident -Type VERIFY -With @{ of = $e; plan = 1; run = $c.Run; result = 'OK'; counts = $c.Seen; file = 'verify-001.jsonl'; sha256 = 'x' }
}
$script:Came = { (@(foreach ($n in 1..$script:Case.Total) { $o = $script:Case.Back.Outcome[$n]; if ($o) { "$($o.outcome)$(if ($o.code) { ":$($o.code)" })" } else { '-' } }) -join ' ') }
$script:WhyBack = { param([int]$No = 1) $script:Case.Back.Outcome[$No].reason }
$script:StateBack = { (Get-RestoreState -Count (Get-RestoreCount -Control $script:Case.Back) -Deleted (Get-DeleteCount -Control $script:Case.Control) -Held 0 -Verify $script:Case.Seen) }
$script:Moves = { @($script:Calls | Where-Object { $_ -like 'MoveItem*' }).Count }
# Another incident of this computer that has message 1 in its plan and has deleted it, by default later. Its folder.
# Erased: it has tried to erase it after that, with this outcome
$script:OtherDeletion = {
    param([string]$Outcome = 'OK', [switch]$Before, [string]$Guid, [string]$MessageId, [string]$Erased)
    $file = Read-IncidentFile -Path $script:Case.Path -Kind 'plan' -Sha256 $script:Case.Sha
    $rows = foreach ($r in $file.Rows) {
        if ($r.t -ceq 'mailbox' -and $Guid) { $r.guid = $Guid }
        if ($r.t -ceq 'item' -and $MessageId) { $r.messageId = $MessageId }
        if ($r.t -ceq 'mailbox' -or ($r.t -ceq 'item' -and [int]$r.no -eq 1)) { ConvertTo-Json -InputObject $r -Compress }
    }
    $o = New-Incident -With @{ operator = 'op' }
    $sha = Write-IncidentFile -Path (Join-Path $o.Path 'plan-001.jsonl') -Kind 'plan' -Fact @{ plan = 1; quarantine = 'quar@x.test'; forDeletion = 1 } -Line @($rows)
    $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; file = 'plan-001.jsonl'; sha256 = $sha; quarantine = 'quar@x.test' }
    $entry = Add-IncidentEntry -Incident $o -Type INTENT -With @{ action = 'Delete'; plan = 1; run = 1; items = @(1) }
    $null = Add-IncidentEntry -Incident $o -Type RESULT -With @{ of = $entry; action = 'Delete'; plan = 1; run = 1; items = @(@{ no = 1; outcome = $Outcome; code = ''; reason = '' }) }
    if ($Erased) {
        $null = Add-IncidentEntry -Incident $o -Type CONFIRMED -With @{ action = 'Erase'; plan = 1; run = 2; items = @(1) }
        $entry = Add-IncidentEntry -Incident $o -Type INTENT -With @{ action = 'Check'; plan = 1; run = 2; items = @(1) }
        $null = Add-IncidentEntry -Incident $o -Type RESULT -With @{ of = $entry; action = 'Check'; plan = 1; run = 2; items = @(@{ no = 1; outcome = $Erased; code = 'Changed'; reason = '' }) }
    }
    Close-Incident -Incident $o
    if ($Before) { $p = Join-Path $o.Path 'journal.jsonl'; $t = [System.IO.File]::ReadAllText($p); [System.IO.File]::WriteAllText($p, ($t -replace '"at":"\d{4}', '"at":"2020')) }
    $o.Path
}
