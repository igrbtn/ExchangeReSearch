<#
.SYNOPSIS
    The step Restore of the tab Incident: which messages, the number the operator has to type, the
    progress, Stop, Check unknown and Continue.
.DESCRIPTION
    docs/design.md, sections 3, 7 and 9. Dangerous mail goes back to users, so the order is that of a
    deletion: the operator log and the journal come before the first request, and nothing is moved
    twice by itself. After the first restore this plan deletes nothing any more.
#>

function New-RestoreRecord {
    # What the tab holds of the restore of its plan. Control: New-RestoreControl. Kind: Restoring or Looking (Check unknown)
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Run)
    @{
        Control = $Control; Run = $Run; Phase = 'Ended'; Kind = 'Restoring'
        Target = ''; Reason = ''; Note = ''; Deleted = $null; Held = 0; Seen = $null; Erase = $null
        Drawn = ''; NextDraw = [datetime]::MinValue; Later = $false; Same = ''
    }
}

function Get-RestoreView {
    # Get-RestoreState of the restore on the page
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $b = $r.Restore
    $of = @{ Count = (Get-RestoreCount -Control $b.Control); Deleted = (Get-DeleteCount -Control $r.Delete.Control); Held = (Get-HeldCount -Counts $r.Plan.Fact.counts); Verify = $r.Delete.Verify.Count; Damage = $r.Folder.Damage }
    $of.Erased = Get-EraseNow
    if ($b.Phase -eq 'Running') { $of.Phase = $b.Kind; $of.Stopping = $b.Control.Stop }
    $view = Get-RestoreState @of
    if ($b.Phase -ne 'Running') { Set-PageFault -View $view }
    $view
}

function Get-RestoreStay {
    # How many deleted messages were not chosen so far, and not erased
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $n = $r.Delete.Control.Ok
    if ($r.Restore) { $n -= $r.Restore.Control.Chosen.Count }
    if ($r.Erase) { foreach ($o in (Get-CopyOutcome -Control $r.Erase.Control).Values) { if ($o.outcome -cnotin 'NOT STARTED', 'FAILED' -and -not ($r.Restore -and $r.Restore.Control.Chosen.ContainsKey([int]$o.no))) { $n-- } } }
    $n
}

# --- Which messages ----------------------------------------------------------

function Assert-RestoreStart {
    # Everything the window itself knows. Throws with the reason
    [CmdletBinding()]
    param([switch]$Check)
    $r = $script:App.Incident.Record
    if (-not $r.Plan -or -not $r.Delete) { throw 'No message of a plan was deleted' }
    Assert-CopyStart -Restore
    if ($r.Delete.Phase -eq 'Running') { throw 'Messages are being deleted or mailboxes are being checked' }
    # Only putting messages back opens a closed incident again
    if ($Check) { if ($r.Closed -or (Test-IncidentClosed -Path $r.Folder.Path)) { throw 'The incident is closed' }; return }
    if (Get-NeverLooked -Control $r.Delete.Control) { throw 'What became of some messages is not known. Press Check unknown first' }
    if ($r.Restore -and (Get-RestoreCount -Control $r.Restore.Control).unlooked) { throw 'Whether some messages were restored is not known. Press Check unknown first' }
    # After a restore nobody looks for them any more
    if ($r.Erase) { foreach ($o in (Get-CopyOutcome -Control $r.Erase.Control).Values) { if (-not $o.looked -and ($o.outcome -ceq 'UNKNOWN' -or $o.code -ceq $script:EraseNotRead)) { throw 'Whether some messages were erased is not known. Press Check unknown first' } } }
}

function Open-RestoreChoice {
    # Restore, Continue and Retry failed: first the list of what can be put back, with ticks. A job makes it
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or $r.Choice -or (Test-CopyRunning) -or $script:App.Search.Incident.Phase -ne 'Ended') { return }
    Show-SearchHint -Tab 'Incident'
    try {
        $null = Get-SearchConnection
        Assert-RestoreStart
        $choice = @{ Kind = 'Restore'; Table = $null; Changed = $false; Drawn = $false; Total = 0; Count = 0; Found = 0 }
        $with = @{ Item = $r.Plan.Items; Deleted = (Get-CopyOutcome -Control $r.Delete.Control) }
        if ($r.Restore) { $with.Restored = Get-CopyOutcome -Control $r.Restore.Control; $with.Chosen = $r.Restore.Control.Chosen.Clone() }
        if ($r.Erase) { $with.Erased = Get-CopyOutcome -Control $r.Erase.Control }
        $null = Start-Request -Request (New-RestoreChoiceRequest -With $with) -State @{ Choice = $choice } -OnComplete {
            param($result, $state)
            Complete-RestoreChoice -Choice $state.Choice -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-RestoreChoice -Choice $state.Choice -Failure "$err"
        }
        $r.Choice = $choice
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was restored. $_" }
    Show-Incident
}

function Complete-RestoreChoice {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Choice, $Answer, [string]$Failure)
    $r = $script:App.Incident.Record
    if (-not [object]::ReferenceEquals($r.Choice, $Choice)) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'the job gave no answer' }
    $erase = $Choice.Kind -ceq 'Erase'
    if (-not $Failure -and -not $Answer.Total) { $Failure = "No deleted message is left that could be $(if ($erase) { 'erased' } else { 'put back' })" }
    if ($Failure) {
        Close-RestoreChoice
        Show-SearchHint -Tab 'Incident' -Text "Nothing was $(if ($erase) { 'erased' } else { 'restored' }). $Failure"
        return
    }
    $Choice.Table = $Answer.Table
    $Choice.Total = $Answer.Total
    $Answer.Table.add_ColumnChanged({ $c = $script:App.Incident.Record.Choice; if ($c) { $c.Changed = $true } })
    Measure-RestoreChoice
    Show-Incident
}

function Measure-RestoreChoice {
    # Count: rows with a tick, Found: those of them whose deletion is not confirmed
    [CmdletBinding()]
    param()
    $c = $script:App.Incident.Record.Choice
    if (-not $c -or -not $c.Table) { return }
    $c.Changed = $false
    $c.Count = @($c.Table.Select('Include = true')).Count
    $c.Found = @($c.Table.Select('Include = true AND Found = true')).Count
}

function Set-RestoreChoice {
    # Untick all, or tick all the server has confirmed. The others are ticked one by one
    [CmdletBinding()]
    param()
    $c = $script:App.Incident.Record.Choice
    if (-not $c -or -not $c.Table) { return }
    $on = -not $c.Count
    foreach ($row in $c.Table.Rows) {
        $want = $on -and -not $row['Found']
        if ([bool]$row['Include'] -ne $want) { $row['Include'] = $want }
    }
    Measure-RestoreChoice
    Show-Incident
}

function Close-RestoreChoice {
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Asking) { return }
    $r.Choice = $null
    # The heading and the numbers beside the table are shared
    foreach ($x in $r.Delete, $r.Restore, $r.Erase) { if ($x) { $x.Drawn = ''; $x.NextDraw = [datetime]::MinValue } }
    Show-Incident
}

# --- Before the start --------------------------------------------------------

function Request-PlanRestore {
    # Look at everything first, then ask the operator for the number
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Choice -or -not $r.Choice.Table -or $r.Choice.Kind -ceq 'Erase' -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try {
        Measure-RestoreChoice
        $connection = Get-SearchConnection
        Assert-RestoreStart
        $sure = [int[]]@(foreach ($row in $r.Choice.Table.Select('Include = true AND Found = false')) { [int]$row['No'] })
        $found = [int[]]@(foreach ($row in $r.Choice.Table.Select('Include = true AND Found = true')) { [int]$row['No'] })
        $all = [int[]]@($sure + $found)
        if (-not $all.Count) { throw 'No message has a tick' }
        $asking = @{ Plan = $r.Plan.Sha256; Connection = $connection; Quarantine = (Get-SetQuarantine); No = $sure; Found = $found }
        $before = @{}
        if ($r.Restore) { foreach ($no in $r.Restore.Control.Chosen.Keys) { $before[$no] = 1 } }
        $fresh = 0
        foreach ($no in $all) { if (-not $before[$no]) { $fresh++ } }
        $request = New-RestoreCheckRequest -With @{
            PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; No = $all; Found = $found; Again = [bool]$r.Restore
            Stay = [math]::Max(0, (Get-RestoreStay) - $fresh); Erased = [int](Get-EraseNow).sure; Open = [int]$r.Plan.Fact.counts.messages - $r.Delete.Control.Ok
        }
        $null = Start-Request -Request $request -State @{ Asking = $asking } -OnComplete {
            param($result, $state)
            Complete-RestoreCheck -Asking $state.Asking -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-RestoreCheck -Asking $state.Asking -Failure "$err"
        } -OnStale {
            param($reason, $state)
            Complete-RestoreCheck -Asking $state.Asking -Failure 'the connection has changed meanwhile'
        }
        $r.Asking = $asking
        Show-SearchHint -Tab 'Incident' -Text 'Looking at the plan and the mailboxes. Nothing is moved yet' -Level 'Working'
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was restored. $_" }
    Show-Incident
}

function Complete-RestoreCheck {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking, $Answer, [string]$Failure)
    $r = $script:App.Incident.Record
    # Of an incident that is not on the page any more
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'the job gave no answer' }
    if ($Failure) {
        $r.Asking = $null
        Show-SearchHint -Tab 'Incident' -Text "Nothing was restored. $Failure"
        Show-Incident
        return
    }
    $Asking.Answer = $Answer
    # Not from here: this is a callback, and jobs would not be polled as long as the window is open
    [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action[object]] { param($a) Confirm-PlanRestore -Asking $a }, [object[]]@($Asking))
}

function Get-RestoreQuestion {
    # What the operator is asked, as Get-DeleteQuestion
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer)
    $many = Format-Count $Answer.Messages message
    $rows = @(
        [PSCustomObject]@{ Name = 'Messages'; Text = "$many in $(Format-Count $Answer.Mailboxes mailbox)"; Level = '' }
        foreach ($x in $Answer.Rows) { [PSCustomObject]@{ Name = $x.Name; Text = $x.Text; Level = $(switch ($x.State) { 'Stop' { 'Error' } { $_ -in 'Unknown', 'Note' } { 'Warning' } default { '' } }) } }
    )
    [PSCustomObject]@{
        Title = 'Restore to the mailboxes'; Rows = $rows; No = $(if ($Answer.Ok) { 'Cancel' } else { 'Close' })
        Heading = if ($Answer.Ok) { "Give $many back to the users of $(Format-Count $Answer.Mailboxes mailbox)?" } elseif ($Answer.Messages -eq 0) { 'There is nothing to restore' } else { 'The restore cannot be started' }
        Note = if ($Answer.Ok) { 'Each message is compared with its copy before it is moved, and read again afterwards. One that is not the same, is there twice or was purged is not moved. The incident is never green after this.' } else { 'Nothing was moved. What has to be changed is in red.' }
        Yes = if ($Answer.Ok) { "Restore $many" } else { '' }
        Number = if ($Answer.Ok) { "$($Answer.Messages)" } else { '' }
        NumberText = 'To go on, type the number of messages:'
    }
}

function Confirm-PlanRestore {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking)
    $r = $script:App.Incident.Record
    if ($script:App.Closing -or -not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    try { $yes = Show-Question -Question (Get-RestoreQuestion -Answer $Asking.Answer) } catch { $yes = $false; Write-AsyncLog ERROR "$_" }
    # The window may show something else by now
    $r = $script:App.Incident.Record
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    $r.Asking = $null
    Show-SearchHint -Tab 'Incident'
    if ($yes -is [bool] -and $yes -and $Asking.Answer.Ok) { Start-PlanRestore -Connection $Asking.Connection -Quarantine $Asking.Quarantine -No $Asking.No -Found $Asking.Found -Messages $Asking.Answer.Messages -Mailboxes $Asking.Answer.Mailboxes } else { Show-Incident }
}

# --- The run -----------------------------------------------------------------

function Start-PlanRestore {
    <#
    .SYNOPSIS
        Write that the operator has confirmed, then start the job. Nothing starts when either log
        cannot be written.
    .PARAMETER No
        Messages whose deletion the server has confirmed. Found: those only found in Recoverable Items.
    .PARAMETER Check
        Look only for the messages whose outcome is not known, and for those that were not read again.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [string]$Quarantine, [AllowEmptyCollection()][int[]]$No = @(), [AllowEmptyCollection()][int[]]$Found = @(), [int]$Messages, [int]$Mailboxes, [switch]$Check)
    $r = $script:App.Incident.Record
    $action = if ($Check) { 'Check restored' } else { 'Restore' }
    $said = ''
    $new = $null
    try {
        # The question may have been open for long, and the file is on a disk others can reach
        Assert-RestoreStart -Check:$Check
        if ((Get-SetQuarantine) -ne $Quarantine) { throw 'The quarantine mailbox was changed in Settings meanwhile' }
        $all = [int[]]@($No + $Found)
        if (-not $Check -and $all.Count -ne $Messages) { throw 'The number of messages has changed meanwhile' }
        $stamp = New-RequestStamp
        $run = (Get-LastRun) + 1
        $target = "$($r.Plan.Fact.incident) plan $($r.Plan.Number)"
        $chosen = if ($r.Restore) { $r.Restore.Control.Chosen.Clone() } else { @{} }
        foreach ($n in $No) { $chosen[$n] = 'OK' }
        foreach ($n in $Found) { $chosen[$n] = $script:OnlyFound }
        $control = New-RestoreControl -Chosen $chosen -Outcome $(if ($r.Restore) { Get-CopyOutcome -Control $r.Restore.Control } else { @{} })
        $control.Rows = $r.Plan.Items
        $before = Get-RestoreCount -Control $control
        Write-ShellLog -Action $action -Target $target -Result STARTED -Details "$(if ($Check) { "looking for $(Format-Count ($before.unknown + $before.notRead) message) without a known outcome or not read again" } else { "$(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox) back from Recoverable Items; the number was typed; $($Found.Count) of them only found there, the deletion is not confirmed" }); SHA-256 of the plan $($r.Plan.Sha256)"
        $said = $target
        $new = New-RestoreRecord -Control $control -Run $run
        $new.Phase = 'Running'; $new.Target = $target
        $new.Deleted = Get-DeleteCount -Control $r.Delete.Control
        $new.Held = Get-HeldCount -Counts $r.Plan.Fact.counts
        $new.Seen = $r.Delete.Verify.Count
        $new.Erase = $r.Erase
        if ($Check) { $new.Kind = 'Looking' }
        $by = @{ plan = $r.Plan.Number; run = $run; operator = (Get-OperatorName); computer = [Environment]::MachineName }
        if ($r.Restore) { $null = Add-IncidentEntry -Incident $r.Folder -Type RESUMED -With ($by + @{ check = [bool]$Check; counts = $before }) }
        $null = Add-IncidentEntry -Incident $r.Folder -Type CONFIRMED -With ($by + @{
            action = 'Restore'; check = [bool]$Check; planSha256 = $r.Plan.Sha256; items = @($No); found = @($Found); messages = $(if ($Check) { 0 } else { $Messages }); mailboxes = $Mailboxes; quarantine = $Quarantine
            server = "$($script:AppState.Server)"; ews = $Connection.Uri.Authority
        })
        $r.Restore = $new
        $r.Turn = 'Restore'
        $r.Choice = $null
        if (-not $Check) { $null = Write-WindowsEvent -Kind CONFIRMED -Text "$target run $run. $(Get-OperatorName) has confirmed that $(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox) $(if ($Messages -eq 1) { 'is' } else { 'are' }) put back. SHA-256 of the plan $($r.Plan.Sha256)." }
        # The incident goes on
        $r.Closed = $null
        $request = New-RestoreRequest -Name "$action $target" -Connection $Connection -Control $control -Check:$Check -With @{
            Incident = $r.Folder; Plan = $r.Plan.Number; Number = $run; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $Quarantine
            Copies = (Get-CopyOutcome -Control $r.Copy.Control); Deleted = (Get-CopyOutcome -Control $r.Delete.Control); No = $all; Messages = $Messages
        }
        $null = Start-Request -Request $request -Stamp $stamp -State @{ Restore = $new } -OnComplete {
            param($result, $state)
            Complete-RestoreRun -Restore $state.Restore
        } -OnError {
            param($err, $state)
            Complete-RestoreRun -Restore $state.Restore -Failure "$err"
        }
    } catch {
        $why = "$_"
        # The number of this run may be in the journal already, so it is used up
        if ($new) { $new.Phase = 'Ended'; $new.Reason = $why }
        if ($said) { try { Write-ShellLog -Action $action -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "$(if ($Check) { 'Nothing was checked' } else { 'Nothing was restored' }). $why"
    }
    $r.View = 'Plan'
    Show-Incident
}

function Start-RestoreCheck {
    # Check unknown: it only reads, so there is nothing to confirm. After an erasing too
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Restore -or $r.Choice -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try { $connection = Get-SearchConnection; $quarantine = Get-SetQuarantine } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was checked. $_"; return }
    Start-PlanRestore -Connection $connection -Quarantine $quarantine -Check
}

function Stop-PlanRestore {
    # The batch at hand is finished and read again, no other one is begun
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    $b = $script:App.Incident.Record.Restore
    if (-not $b -or $b.Phase -ne 'Running' -or $b.Control.Stop) { return }
    $b.Control.Reason = $Reason
    $b.Control.Stop = $true
    Show-Incident
}

function Complete-RestoreRun {
    # The job has ended, in whatever way. Its outcomes are in the journal already
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Restore, [string]$Failure)
    $b = $Restore
    $c = $b.Control
    $b.Phase = 'Ended'
    $b.Reason = @($Failure, $(if ($c.Lost) { $c.Lost } elseif ($c.Stop) { $c.Reason }) | Where-Object { $_ }) -join '. '
    $n = Get-RestoreCount -Control $c
    $fault = if ([object]::ReferenceEquals($script:App.Incident.Record.Restore, $b)) { Get-RunFault }
    $wiped = if ($b.Erase) { Get-EraseCount -Control $b.Erase.Control -Restored $c }
    $view = Get-RestoreState -Count $n -Deleted $b.Deleted -Held $b.Held -Verify $b.Seen -Erased $wiped
    $result = if ($Failure) { 'FAILED' } elseif ($view.State -ceq 'Restored' -and -not $fault) { 'OK' } elseif ($c.Stop -or $c.Lost) { 'STOPPED' } else { 'INCOMPLETE' }
    try { Write-ShellLog -Action $(if ($b.Kind -eq 'Looking') { 'Check restored' } else { 'Restore' }) -Target $b.Target -Result $result -Details "restored $($n.ok) of $($n.total), of them to the Inbox $($n.inbox), not read again $($n.notRead); there already $($n.there), failed $($n.failed), purged or gone $($n.gone), unknown $($n.unknown), not started $($n.notStarted)$(if ($b.Reason) { "; $($b.Reason)" })$(if ($fault) { "; not proven: $fault" })" }
    catch { $b.Note = "The outcome of the restore is not in the operator log. $_" }
    if (-not [object]::ReferenceEquals($script:App.Incident.Record.Restore, $b)) { return }
    $b.Drawn = ''
    $b.NextDraw = [datetime]::MinValue
    Set-ShellReadStatus -Text "Incident: $($view.Text)" -Tab 'Incident'
    Show-Incident
}

# --- What the page shows -----------------------------------------------------

function Show-RestoreChoice {
    # The list with the ticks: what is chosen, and the button that asks for the number. Also for an erasing
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $c = $r.Choice
    $ready = $null -ne $c.Table
    $erase = $c.Kind -ceq 'Erase'
    $ui.StateBar.Tag = if ($ready) { 'Warning' } else { 'Working' }
    $ui.LblState.Text = if ($ready) { "Choose the messages to $(if ($erase) { 'erase for good' } else { 'restore' }): $($c.Count) of $($c.Total)" } else { "Reading which messages can be $(if ($erase) { 'erased' } else { 'restored' })" }
    $odd = if ($ready) { @($c.Table.Select('Found = true')).Count } else { 0 }
    $ui.LblDetail.Text = @(
        "Searched for: $($r.Plan.Fact.text)$(if ("$($r.Plan.Fact.condition.unit)") { ", only in $($r.Plan.Fact.condition.unit)" })."
        if ($erase) { 'What is erased cannot be restored. The only copy is then in the quarantine' } else { 'Dangerous mail goes back: its users see these messages again and can open them' }
        if ($odd) { "$(Format-Count $odd message) $(if ($odd -eq 1) { 'was' } else { 'were' }) only found in Recoverable Items, and the server did not confirm that this program deleted $(if ($odd -eq 1) { 'it. It is' } else { 'them. They are' }) not ticked by itself" }
        if ($c.Held) { $c.Held }
        if ($erase -and -not $r.Erase) { 'After an erasing this plan deletes nothing any more' }
        if (-not $erase -and -not $r.Restore) { 'After a restore this plan deletes nothing any more, and the incident is never green' }
    ) -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    $may = $ready -and -not $r.Asking
    $ui.GridChoice.IsEnabled = $may
    $go = $ui[$(if ($erase) { 'BtnEraseChosen' } else { 'BtnRestoreChosen' })]
    $go.Visibility = $ui.BtnTickAll.Visibility = $ui.BtnRestoreCancel.Visibility = 'Visible'
    $go.IsEnabled = $may -and $c.Count -gt 0
    $go.Content = "$(if ($erase) { 'Erase' } else { 'Restore' }) $(Format-Count $c.Count message)$(if ($erase) { ' for good' })..."
    $ui.BtnTickAll.IsEnabled = $may
    $ui.BtnTickAll.Content = if ($c.Count) { 'Untick all' } else { 'Tick all' }
    $ui.BtnRestoreCancel.IsEnabled = -not $r.Asking
    $ui.LblPlan.Text = "Deleted messages of plan $($r.Plan.Number) of $($r.Plan.Fact.incident)"
    $ui.LblPlanInfo.Text = ''
    if (-not $c.Drawn) {
        $c.Drawn = $ready
        Set-GridTable -Grid $ui.GridChoice -Table $c.Table
    }
}

function Show-PlanRestore {
    # The step Restore: the state, the buttons and the tables
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $b = $r.Restore
    $runs = $b.Phase -eq 'Running'
    $view = Get-RestoreView
    $count = Get-RestoreCount -Control $b.Control
    $deleted = Get-DeleteCount -Control $r.Delete.Control
    $stay = Get-RestoreStay
    $erased = Get-EraseNow
    $folder = Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $ui.LblDetail.Text = @(
        "Searched for: $($r.Plan.Fact.text)$(if ("$($r.Plan.Fact.condition.unit)") { ", only in $($r.Plan.Fact.condition.unit)" })."
        if ($runs) { "Now: $($b.Control.Now)" }
        elseif (-not $r.Folder.Damage) { Get-RestoreDetail -Count $count -Deleted $deleted -Held (Get-HeldCount -Counts $r.Plan.Fact.counts) -Verify $r.Delete.Verify.Count -Erased $erased -Off:([bool]$r.Fault.Plan) -Stay $stay -Quarantine "$($r.Plan.Fact.quarantine)" -Folder $folder }
        if (-not $runs) { Get-PageFault }
        if (-not $runs -and $erased -and -not $r.Folder.Damage -and -not $r.Fault.Broken) { Get-HeldText -Held (Get-PageHeld) }
        if ($b.Control.EventLog) { "Windows Event Log: not written: $($b.Control.EventLog)" }
        if ($b.Reason) { "$($b.Reason)" }
        if ($r.Folder.Damage) { "It can only be looked at: $($r.Folder.Damage)" }
        if ($b.Note) { $b.Note }
        if ($r.Warning) { $r.Warning }
    ) -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    $may = -not $runs -and -not $r.Asking -and -not $r.Folder.Damage
    $show = { param($Name, $Yes) $ui[$Name].Visibility = if ($Yes) { 'Visible' } else { 'Collapsed' } }
    & $show 'BtnStopRestore' $runs
    $ui.BtnStopRestore.IsEnabled = $view.CanStop
    & $show 'BtnCheckRestored' ($may -and $view.CanCheck)
    $ui.BtnCheckRestored.Content = 'Check unknown'
    # Whether something was erased can still be found out
    $ui.BtnCheckErased.Content = 'Check unknown erasing'
    & $show 'BtnCheckErased' ($may -and $erased -and $erased.unknown + $erased.notRead -and -not $r.Fault.Plan)
    & $show 'BtnContinueRestore' ($may -and $view.CanContinue)
    $ui.BtnContinueRestore.Content = "$($view.ContinueText)..."
    & $show 'BtnNew' (-not $runs)
    & $show 'BtnBack' (-not $runs)
    $ui.LblPlan.Text = "Restore of plan $($r.Plan.Number) of $($r.Plan.Fact.incident)"
    $changes = $b.Control.Changes
    $now = "$($r.Plan.Sha256) $($b.Phase) $($b.Kind) $changes"
    if ($b.Drawn -ceq $now -or [datetime]::UtcNow -lt $b.NextDraw) { return }
    # As for the deletion: not together with what has just been pressed or has just ended
    if (-not $b.Later -and $count.total -gt $script:CopyAtOnce) {
        $b.Later = $true; $b.NextDraw = [datetime]::UtcNow.AddMilliseconds(400)
        if ($script:App.Incident.RestoredOf -cne $r.Plan.Sha256) {
            foreach ($grid in 'GridRestore', 'GridNumbers') { Set-GridTable -Grid $ui[$grid] }
            $ui.LblPlanInfo.Text = ''
            $script:App.Incident.RestoredOf = ''
        }
        return
    }
    $b.Later = $false
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    # An incident that was just opened brings its table along
    $ready = $b.Control.Ready
    if (-not $ready -or $ready.Changes -ne $changes) {
        $answer = Get-RestoreRow -Control $b.Control -Most $(if ($runs) { $script:CopyMostRunning } else { $script:CopyMostRows })
        $ready = @{ Total = $answer.Total; Count = $answer.Rows.Count; Rows = $answer.Rows }
    }
    $same = if ($runs -and $ready.Rows) { @(foreach ($x in $ready.Rows) { "$($x.No)|$($x.Outcome)|$($x.Folder)|$($x.Reason)" }) -join "`n" } else { '' }
    if (-not $same -or $same -cne $b.Same) {
        $table = $ready.Table
        if ($null -eq $table) { $table = ConvertTo-DataTable @($ready.Rows) }
        Set-GridTable -Grid $ui.GridRestore -Table $table
    }
    $b.Same = $same
    $ui.LblPlanInfo.Text = if ($ready.Total -gt $ready.Count) { "Only $($ready.Count) of $($ready.Total) are shown, the exported list has all" } else { '' }
    Set-GridTable -Grid $ui.GridNumbers -Table (ConvertTo-DataTable @(Get-RestoreNumber -Count $count -Deleted $deleted -Stay $stay -Fact $r.Plan.Fact -Sha256 $r.Plan.Sha256 -Erased $erased))
    $b.Drawn = $now
    $script:App.Incident.RestoredOf = $r.Plan.Sha256
    if ($runs) { $b.NextDraw = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 20 * $watch.ElapsedMilliseconds)) }
}

function Export-PlanRestore {
    # Every message of the plan with its copy, its deletion and its restore
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    try {
        $path = Get-SavePath -DefaultName "$($r.Plan.Fact.incident)-plan-$($r.Plan.Number)-restore"
        if (-not $path) { return }
        $with = @{
            PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Outcome = (Get-CopyOutcome -Control $r.Delete.Control); Copy = (Get-CopyOutcome -Control $r.Copy.Control)
            Restored = (Get-CopyOutcome -Control $r.Restore.Control); Chosen = $r.Restore.Control.Chosen.Clone(); State = (Get-RestoreView).Text
        }
        $null = Start-Request -Request (New-RestoreExportRequest -With $with -Path $path) -State @{ Path = $path } -OnComplete {
            param($result, $state)
            Set-ShellStatus "Exported $([int]@($result)[0]) rows to $($state.Path)"
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
        }
    } catch { Set-ShellStatus "Export error: $_" }
}
