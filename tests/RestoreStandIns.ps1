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
$script:Came = { (@(foreach ($n in 1..$script:Case.Total) { $o = $script:Case.Back.Outcome[$n]; if ($o) { "$($o.outcome)$(if ($o.code) { ":$($o.code)" })" } else { '-' } }) -join ' ') }
$script:WhyBack = { param([int]$No = 1) $script:Case.Back.Outcome[$No].reason }
$script:StateBack = { (Get-RestoreState -Count (Get-RestoreCount -Control $script:Case.Back)) }
$script:Moves = { @($script:Calls | Where-Object { $_ -like 'MoveItem*' }).Count }
