<#
.SYNOPSIS
    The step Erase for good of the tab Incident: which messages, the number the operator has to type,
    the progress, Stop, Check unknown and Continue.
.DESCRIPTION
    docs/design.md, sections 3, 5 and 7. What is erased cannot be restored, and the copy in the quarantine
    is the only one left. The order is that of a deletion: the operator log and the journal come before the
    first request, and nothing is erased twice by itself. The list with the ticks is the one of
    gui/Restore.ps1.
#>

function New-EraseRecord {
    # What the tab holds of the erasing of its plan. Control: New-EraseControl. Kind: Erasing or Looking (Check unknown)
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Run, $Fact)
    @{
        Control = $Control; Run = $Run; Phase = 'Ended'; Kind = 'Erasing'
        # Join-EraseFact: mailboxes on hold and with single item recovery, as the operator was told
        Fact = $Fact
        # Restore: the control of the restore before it
        Target = ''; Reason = ''; Note = ''; Restore = $null
        # Messages, or Mailboxes: those of the last check
        Show = 'Messages'
        Drawn = ''; NextDraw = [datetime]::MinValue; Later = $false; Same = ''
    }
}

function Get-EraseWith {
    # What Get-EraseState and Get-EraseDetail need of the steps before the erasing
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Record)
    $r = $Record
    $deleted = Get-DeleteCount -Control $r.Delete.Control
    @{
        After = Get-DeleteState -Count $deleted -Unlooked (Get-DeleteUnlooked -Control $r.Delete.Control) -Verify $r.Delete.Verify.Count
        Before = [int]$r.Plan.Fact.counts.recoverable
    }
}

function Get-EraseNow {
    # Get-EraseCount of the page: every step takes its numbers of the erasing from here. Nothing without one
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if (-not $r.Erase) { return }
    $of = @{ Control = $r.Erase.Control; Deleted = (Get-CopyOutcome -Control $r.Delete.Control); Restored = $r.Restore.Control }
    Get-EraseCount @of
}

function Get-EraseView {
    # Get-EraseState of the erasing on the page
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $e = $r.Erase
    $of = Get-EraseWith -Record $r
    if ($e.Phase -eq 'Running') { $of.Phase = $e.Kind; $of.Stopping = $e.Control.Stop }
    $view = Get-EraseState @of -Count (Get-EraseNow) -Damage $r.Folder.Damage
    if ($e.Phase -ne 'Running') { Set-PageFault -View $view }
    $view
}

function Get-PageStory {
    # What Get-EraseStop and Get-EraseHeld need, as the page knows it
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $of = { param($Step) if ($Step) { @{ Outcome = (Get-CopyOutcome -Control $Step.Control) } } }
    [PSCustomObject]@{
        Delete = (& $of $r.Delete); Restore = (& $of $r.Restore); Erase = (& $of $r.Erase); ClosedNow = [bool]$r.Closed
        Verify = $(if ($r.Delete.Verify) { @{ counts = $r.Delete.Verify.Count } })
    }
}

function Get-EraseBar {
    # Get-EraseStop with what the page knows: why nothing of this incident is erased now
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    Get-EraseStop -Story (Get-PageStory) -Unread $r.Delete.Verify.Unread -Fault $(if ($r.Fault) { $r.Fault } else { [PSCustomObject]@{ Broken = ''; Lost = '' } })
}

function Get-PageHeld {
    # Get-EraseHeld with what the page knows. Again only when an outcome or the check is another one. Each run
    # counts its changes from the beginning
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    # Its file cannot be used
    if (-not $r.Plan.Items) { return @{} }
    $key = @($r.Plan.Sha256, $r.Delete.Verify.File; foreach ($x in $r.Delete, $r.Restore, $r.Erase) { if ($x) { "$($x.Run) $($x.Control.Changes)" } else { '-' } }) -join '|'
    if (-not $r.Held -or $r.Held.Key -cne $key) { $r.Held = @{ Key = $key; By = (Get-EraseHeld -Story (Get-PageStory) -Item $r.Plan.Items -Unread $r.Delete.Verify.Unread) } }
    $r.Held.By
}

# --- Which messages ----------------------------------------------------------

function Assert-EraseStart {
    # Everything the window itself knows. Throws with the reason
    [CmdletBinding()]
    param([switch]$Check)
    $r = $script:App.Incident.Record
    if (-not $r.Plan -or -not $r.Delete) { throw 'No message of a plan was deleted' }
    Assert-CopyStart -Restore
    if ($r.Closed -or (Test-IncidentClosed -Path $r.Folder.Path)) { throw 'The incident is closed' }
    if ($r.Delete.Phase -eq 'Running') { throw 'Messages are being deleted or mailboxes are being checked' }
    if ($Check) { return }
    $why = Get-EraseBar
    if ($why) { throw "$(ConvertTo-Sentence $why)" }
}

function Open-EraseChoice {
    # Erase for good, Continue and Retry failed: first the list of what can be erased, with ticks. A job makes it
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or $r.Choice -or (Test-CopyRunning) -or $script:App.Search.Incident.Phase -ne 'Ended') { return }
    Show-SearchHint -Tab 'Incident'
    try {
        $null = Get-SearchConnection
        Assert-EraseStart
        $choice = @{ Kind = 'Erase'; Table = $null; Changed = $false; Drawn = $false; Total = 0; Count = 0; Found = 0; Held = "$(Get-HeldText -Held (Get-PageHeld))" }
        $with = @{ Item = $r.Plan.Items; Deleted = (Get-CopyOutcome -Control $r.Delete.Control); Held = (Get-PageHeld) }
        if ($r.Restore) { $with.Restored = Get-CopyOutcome -Control $r.Restore.Control }
        if ($r.Erase) { $with.Erased = Get-CopyOutcome -Control $r.Erase.Control; $with.Chosen = $r.Erase.Control.Chosen.Clone() }
        $null = Start-Request -Request (New-EraseChoiceRequest -With $with) -State @{ Choice = $choice } -OnComplete {
            param($result, $state)
            Complete-RestoreChoice -Choice $state.Choice -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-RestoreChoice -Choice $state.Choice -Failure "$err"
        }
        $r.Choice = $choice
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was erased. $_" }
    Show-Incident
}

# --- Before the start --------------------------------------------------------

function Request-PlanErase {
    # Look at everything first, then ask the operator for the number
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Choice -or -not $r.Choice.Table -or $r.Choice.Kind -cne 'Erase' -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try {
        Measure-RestoreChoice
        $connection = Get-SearchConnection
        Assert-EraseStart
        $sure = [int[]]@(foreach ($row in $r.Choice.Table.Select('Include = true AND Found = false')) { [int]$row['No'] })
        $found = [int[]]@(foreach ($row in $r.Choice.Table.Select('Include = true AND Found = true')) { [int]$row['No'] })
        $all = [int[]]@($sure + $found)
        if (-not $all.Count) { throw 'No message has a tick' }
        $asking = @{ Plan = $r.Plan.Sha256; Connection = $connection; Quarantine = (Get-SetQuarantine); No = $sure; Found = $found }
        $request = New-EraseCheckRequest -With @{
            Connection = $connection; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $asking.Quarantine; No = $all; Found = $found; Again = [bool]$r.Erase
            Stay = $r.Choice.Total - $all.Count; Open = [int]$r.Plan.Fact.counts.messages - $r.Delete.Control.Ok; Hours = [int](Get-AppSettings).SearchValidHours
        }
        $null = Start-Request -Request $request -State @{ Asking = $asking } -OnComplete {
            param($result, $state)
            Complete-EraseCheck -Asking $state.Asking -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-EraseCheck -Asking $state.Asking -Failure "$err"
        } -OnStale {
            param($reason, $state)
            Complete-EraseCheck -Asking $state.Asking -Failure 'the connection has changed meanwhile'
        }
        $r.Asking = $asking
        Show-SearchHint -Tab 'Incident' -Text 'Looking at the plan, the copies and the mailboxes. Nothing is erased yet' -Level 'Working'
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was erased. $_" }
    Show-Incident
}

function Complete-EraseCheck {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking, $Answer, [string]$Failure)
    $r = $script:App.Incident.Record
    # Of an incident that is not on the page any more
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'the job gave no answer' }
    if ($Failure) {
        $r.Asking = $null
        Show-SearchHint -Tab 'Incident' -Text "Nothing was erased. $Failure"
        Show-Incident
        return
    }
    $Asking.Answer = $Answer
    # Not from here: this is a callback, and jobs would not be polled as long as the window is open
    [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action[object]] { param($a) Confirm-PlanErase -Asking $a }, [object[]]@($Asking))
}

function Get-EraseQuestion {
    # What the operator is asked, as Get-DeleteQuestion
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer)
    $many = Format-Count $Answer.Messages message
    $rows = @(
        [PSCustomObject]@{ Name = 'Messages'; Text = "$many in $(Format-Count $Answer.Mailboxes mailbox)"; Level = '' }
        foreach ($x in $Answer.Rows) { [PSCustomObject]@{ Name = $x.Name; Text = $x.Text; Level = $(switch ($x.State) { 'Stop' { 'Error' } { $_ -in 'Unknown', 'Note' } { 'Warning' } default { '' } }) } }
    )
    [PSCustomObject]@{
        Title = 'Erase for good'; Rows = $rows; No = $(if ($Answer.Ok) { 'Cancel' } else { 'Close' })
        Heading = if ($Answer.Ok) { "Erase $many of $(Format-Count $Answer.Mailboxes mailbox) for good? This cannot be undone" } elseif ($Answer.Messages -eq 0) { 'There is nothing to erase' } else { 'The erasing cannot be started' }
        Note = if ($Answer.Ok) { 'Each message and its copy are read and compared right before it is erased, and its mailbox is read again afterwards. One that is not the same, is there twice or has no intact copy is not erased.' } else { 'Nothing was erased. What has to be changed is in red.' }
        Yes = if ($Answer.Ok) { "Erase $many for good" } else { '' }
        Number = if ($Answer.Ok) { "$($Answer.Messages)" } else { '' }
        NumberText = 'To go on, type the number of messages:'
    }
}

function Confirm-PlanErase {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking)
    $r = $script:App.Incident.Record
    if ($script:App.Closing -or -not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    try { $yes = Show-Question -Question (Get-EraseQuestion -Answer $Asking.Answer) } catch { $yes = $false; Write-AsyncLog ERROR "$_" }
    # The window may show something else by now
    $r = $script:App.Incident.Record
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    $r.Asking = $null
    Show-SearchHint -Tab 'Incident'
    if ($yes -is [bool] -and $yes -and $Asking.Answer.Ok) { Start-PlanErase -Connection $Asking.Connection -Quarantine $Asking.Quarantine -No $Asking.No -Found $Asking.Found -Messages $Asking.Answer.Messages -Mailboxes $Asking.Answer.Mailboxes -Fact $Asking.Answer.Fact } else { Show-Incident }
}

# --- The run -----------------------------------------------------------------

function Start-PlanErase {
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
    param([Parameter(Mandatory)][hashtable]$Connection, [string]$Quarantine, [AllowEmptyCollection()][int[]]$No = @(), [AllowEmptyCollection()][int[]]$Found = @(), [int]$Messages, [int]$Mailboxes, $Fact, [switch]$Check)
    $r = $script:App.Incident.Record
    $action = if ($Check) { 'Check erased' } else { 'Erase' }
    $said = ''
    $new = $null
    try {
        # The question may have been open for long, and the file is on a disk others can reach
        Assert-EraseStart -Check:$Check
        if ((Get-SetQuarantine) -ne $Quarantine) { throw 'The quarantine mailbox was changed in Settings meanwhile' }
        $all = [int[]]@($No + $Found)
        if (-not $Check -and $all.Count -ne $Messages) { throw 'The number of messages has changed meanwhile' }
        $stamp = New-RequestStamp
        $run = (Get-LastRun) + 1
        $target = "$($r.Plan.Fact.incident) plan $($r.Plan.Number)"
        $chosen = if ($r.Erase) { $r.Erase.Control.Chosen.Clone() } else { @{} }
        foreach ($n in $No) { $chosen[$n] = 'OK' }
        foreach ($n in $Found) { $chosen[$n] = $script:OnlyFound }
        $control = New-EraseControl -Chosen $chosen -Outcome $(if ($r.Erase) { Get-CopyOutcome -Control $r.Erase.Control } else { @{} })
        $control.Rows = $r.Plan.Items
        $before = Get-EraseCount -Control $control -Restored $r.Restore.Control
        Write-ShellLog -Action $action -Target $target -Result STARTED -Details "$(if ($Check) { "looking for $(Format-Count ($before.unknown + $before.notRead) message) without a known outcome or not read again" } else { "$(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox) out of Recoverable Items for good; the number was typed; $($Found.Count) of them only found there, the deletion is not confirmed" }); SHA-256 of the plan $($r.Plan.Sha256)"
        $said = $target
        $new = New-EraseRecord -Control $control -Run $run -Fact (Join-EraseFact -Former $r.Erase.Fact -Fact $Fact)
        $new.Phase = 'Running'; $new.Target = $target; $new.Restore = $r.Restore.Control
        if ($Check) { $new.Kind = 'Looking' }
        $by = @{ plan = $r.Plan.Number; run = $run; operator = (Get-OperatorName); computer = [Environment]::MachineName }
        # Another step may have come after the erasing that goes on: then it is no going on, but a new beginning
        if ($r.Erase -and $r.Turn -ceq 'Erase') { $null = Add-IncidentEntry -Incident $r.Folder -Type RESUMED -With ($by + @{ check = [bool]$Check; counts = $before }) }
        $null = Add-IncidentEntry -Incident $r.Folder -Type CONFIRMED -With ($by + @{
            action = 'Erase'; check = [bool]$Check; planSha256 = $r.Plan.Sha256; items = @($No); found = @($Found); messages = $(if ($Check) { 0 } else { $Messages }); mailboxes = $Mailboxes; quarantine = $Quarantine
            facts = $Fact; checkedTo = "$($r.Delete.Verify.Count.to)"; server = "$($script:AppState.Server)"; ews = $Connection.Uri.Authority
        })
        $r.Erase = $new
        $r.Turn = 'Erase'
        $r.Choice = $null
        if (-not $Check) { $null = Write-WindowsEvent -Kind CONFIRMED -Text "$target run $run. $(Get-OperatorName) has confirmed that $(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox) $(if ($Messages -eq 1) { 'is' } else { 'are' }) erased for good. SHA-256 of the plan $($r.Plan.Sha256)." }
        $request = New-EraseRequest -Name "$action $target" -Connection $Connection -Control $control -Check:$Check -With @{
            Incident = $r.Folder; Plan = $r.Plan.Number; Number = $run; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $Quarantine
            Copies = (Get-CopyOutcome -Control $r.Copy.Control); Deleted = (Get-CopyOutcome -Control $r.Delete.Control); Restored = $new.Restore; No = $all; Messages = $Messages
        }
        $null = Start-Request -Request $request -Stamp $stamp -State @{ Erase = $new } -OnComplete {
            param($result, $state)
            Complete-EraseRun -Erase $state.Erase
        } -OnError {
            param($err, $state)
            Complete-EraseRun -Erase $state.Erase -Failure "$err"
        }
    } catch {
        $why = "$_"
        # The number of this run may be in the journal already, so it is used up
        if ($new) { $new.Phase = 'Ended'; $new.Reason = $why }
        if ($said) { try { Write-ShellLog -Action $action -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "$(if ($Check) { 'Nothing was checked' } else { 'Nothing was erased' }). $why"
    }
    $r.View = 'Plan'
    Show-Incident
}

function Start-EraseCheck {
    # Check unknown: it only reads, so there is nothing to confirm. After a restore too
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Erase -or $r.Choice -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try { $connection = Get-SearchConnection; $quarantine = Get-SetQuarantine } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was checked. $_"; return }
    Start-PlanErase -Connection $connection -Quarantine $quarantine -Check
}

function Stop-PlanErase {
    # The batch at hand is finished and its mailbox read again, no other one is begun
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    $e = $script:App.Incident.Record.Erase
    if (-not $e -or $e.Phase -ne 'Running' -or $e.Control.Stop) { return }
    $e.Control.Reason = $Reason
    $e.Control.Stop = $true
    Show-Incident
}

function Complete-EraseRun {
    # The job has ended, in whatever way. Its outcomes are in the journal already
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Erase, [string]$Failure)
    $e = $Erase
    $c = $e.Control
    $e.Phase = 'Ended'
    $e.Reason = @($Failure, $(if ($c.Lost) { $c.Lost } else { $c.Reason }) | Where-Object { $_ }) -join '. '
    $here = [object]::ReferenceEquals($script:App.Incident.Record.Erase, $e)
    $n = Get-EraseCount -Control $c -Restored $e.Restore
    $fault = if ($here) { Get-RunFault }
    $whole = $n.sure -eq $n.total -and $n.cannot -eq $n.total -and -not $n.notSaid
    $result = if ($Failure) { 'FAILED' } elseif ($whole -and -not $fault) { 'OK' } elseif (($c.Stop -or $c.Lost) -and $n.ok -ne $n.total) { 'STOPPED' } else { 'INCOMPLETE' }
    try { Write-ShellLog -Action $(if ($e.Kind -eq 'Looking') { 'Check erased' } else { 'Erase' }) -Target $e.Target -Result $result -Details "erased $($n.sure) of $($n.total), gone without an answer of the server $($n.notSaid), not read again $($n.notRead), seen again $($n.seen); users can no longer recover $($n.cannot); a copy stays for an administrator of $($n.kept); purged by others $($n.purged), put back or gone $($n.back + $n.gone), failed $($n.failed), unknown $($n.unknown), not started $($n.notStarted)$(if ($e.Reason) { "; $($e.Reason)" })$(if ($fault) { "; not proven: $fault" })" }
    catch { $e.Note = "The outcome of the erasing is not in the operator log. $_" }
    if (-not $here) { return }
    $e.Drawn = ''
    $e.NextDraw = [datetime]::MinValue
    Set-ShellReadStatus -Text "Incident: $((Get-EraseView).Text)" -Tab 'Incident'
    Show-Incident
}

# --- What the page shows -----------------------------------------------------

function Show-PlanErase {
    # The step Erase for good: the state, the buttons and the tables
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $e = $r.Erase
    $runs = $e.Phase -eq 'Running'
    $view = Get-EraseView
    $count = Get-EraseNow
    $of = Get-EraseWith -Record $r
    $bar = if ($view.CanContinue) { Get-EraseBar }
    $held = if (-not $runs) { Get-HeldText -Held (Get-PageHeld) }
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $ui.LblDetail.Text = @(
        "Searched for: $($r.Plan.Fact.text)$(if ("$($r.Plan.Fact.condition.unit)") { ", only in $($r.Plan.Fact.condition.unit)" })."
        if ($runs) { "Now: $($e.Control.Now)" }
        elseif (-not $r.Folder.Damage) { Get-EraseDetail -Count $count -Fact $e.Fact -Before $of.Before -Off:([bool]$r.Fault.Plan) -Quarantine "$($r.Plan.Fact.quarantine)" -Folder (Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256) }
        if (-not $runs) { Get-PageFault }
        if ($bar -and -not $r.Fault.Broken) { "Nothing more is erased now: $bar" }
        elseif ($held -and -not $r.Folder.Damage -and -not $r.Fault.Broken) { $held }
        # Why the last check did not come to its end, or did not begin
        if (-not $runs -and $r.Delete.Reason) { ConvertTo-Sentence $r.Delete.Reason }
        if ($e.Control.EventLog) { "Windows Event Log: not written: $($e.Control.EventLog)" }
        if ($e.Reason) { "$($e.Reason)" }
        if ($r.Folder.Damage) { "It can only be looked at: $($r.Folder.Damage)" }
        if ($e.Note) { $e.Note }
        if ($r.Warning) { $r.Warning }
    ) -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    $may = -not $runs -and -not $r.Asking -and -not $r.Folder.Damage
    $show = { param($Name, $Yes) $ui[$Name].Visibility = if ($Yes) { 'Visible' } else { 'Collapsed' } }
    & $show 'BtnStopErase' $runs
    $ui.BtnStopErase.IsEnabled = $view.CanStop
    & $show 'BtnCheckErased' ($may -and $view.CanCheck)
    $ui.BtnCheckErased.Content = 'Check unknown'
    # What became of the restore before it can still be found out
    $back = if ($r.Restore) { Get-RestoreCount -Control $r.Restore.Control }
    & $show 'BtnCheckRestored' ($may -and $back -and $back.unknown + $back.notRead -and -not $r.Fault.Plan)
    $ui.BtnCheckRestored.Content = 'Check unknown restore'
    & $show 'BtnContinueErase' ($may -and $view.CanContinue -and -not $bar -and (Get-EraseOpen))
    $ui.BtnContinueErase.Content = "$($view.ContinueText)..."
    # What was erased does not keep the mailboxes from being checked. After a restore they are not
    & $show 'BtnVerify' ($may -and -not $r.Restore -and -not $count.unlooked -and -not $r.Fault.Plan)
    $ui.BtnVerify.Content = 'Check again'
    & $show 'BtnNew' (-not $runs)
    & $show 'BtnBack' (-not $runs)
    & $show 'BtnSwitch' (-not $runs -and $r.Delete.Verify)
    $boxes = -not $runs -and $e.Show -eq 'Mailboxes' -and $r.Delete.Verify
    $ui.BtnSwitch.Content = if ($boxes) { 'Show messages' } else { 'Show mailboxes' }
    & $show 'GridVerify' $boxes
    & $show 'GridErase' (-not $boxes)
    $ui.LblPlan.Text = "$(if ($boxes) { 'Mailboxes checked again after the erasing' } else { 'Erasing' }) of plan $($r.Plan.Number) of $($r.Plan.Fact.incident)"
    $changes = $e.Control.Changes
    $now = "$($r.Plan.Sha256) $boxes $($r.Delete.Verify.File) $($e.Phase) $($e.Kind) $changes"
    if ($e.Drawn -ceq $now -or [datetime]::UtcNow -lt $e.NextDraw) { return }
    # As for the deletion: not together with what has just been pressed or has just ended
    if (-not $e.Later -and $count.total -gt $script:CopyAtOnce) {
        $e.Later = $true; $e.NextDraw = [datetime]::UtcNow.AddMilliseconds(400)
        if ($script:App.Incident.ErasedOf -cne $r.Plan.Sha256) {
            foreach ($grid in 'GridErase', 'GridVerify', 'GridNumbers') { Set-GridTable -Grid $ui[$grid] }
            $ui.LblPlanInfo.Text = ''
            $script:App.Incident.ErasedOf = ''
        }
        return
    }
    $e.Later = $false
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    if ($boxes) {
        $ready = @{ Total = $r.Delete.Verify.Table.Total; Count = $r.Delete.Verify.Table.Shown }
        Set-GridTable -Grid $ui.GridVerify -Table $r.Delete.Verify.Table.Table
        $e.Same = ''
    } else {
        # An incident that was just opened brings its table along
        $ready = $e.Control.Ready
        if (-not $ready -or $ready.Changes -ne $changes) {
            $answer = Get-EraseRow -Control $e.Control -Restored $(if ($r.Restore) { Get-CopyOutcome -Control $r.Restore.Control }) -Most $(if ($runs) { $script:CopyMostRunning } else { $script:CopyMostRows })
            $ready = @{ Total = $answer.Total; Count = $answer.Rows.Count; Rows = $answer.Rows }
        }
        $same = if ($runs -and $ready.Rows) { @(foreach ($x in $ready.Rows) { "$($x.No)|$($x.Outcome)|$($x.Left)|$($x.Reason)" }) -join "`n" } else { '' }
        if (-not $same -or $same -cne $e.Same) {
            $table = $ready.Table
            if ($null -eq $table) { $table = ConvertTo-DataTable @($ready.Rows) }
            Set-GridTable -Grid $ui.GridErase -Table $table
        }
        $e.Same = $same
    }
    $ui.LblPlanInfo.Text = if ($ready.Total -gt $ready.Count) { "Only $($ready.Count) of $($ready.Total) are shown, the exported list has all" } else { '' }
    Set-GridTable -Grid $ui.GridNumbers -Table (ConvertTo-DataTable @(Get-EraseNumber -Count $count -Deleted $r.Delete.Control.Ok -EraseFact $e.Fact -Fact $r.Plan.Fact -Sha256 $r.Plan.Sha256))
    $e.Drawn = $now
    $script:App.Incident.ErasedOf = $r.Plan.Sha256
    if ($runs) { $e.NextDraw = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 20 * $watch.ElapsedMilliseconds)) }
}

function Export-PlanErase {
    # Every message of the plan with its copy, its deletion, its restore and its erasing
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    # The mailboxes of the last check are those of the deletion
    if ($r.Erase.Show -eq 'Mailboxes' -and $r.Delete.Verify) { Export-PlanDeletion; return }
    try {
        $path = Get-SavePath -DefaultName "$($r.Plan.Fact.incident)-plan-$($r.Plan.Number)-erased"
        if (-not $path) { return }
        $with = @{
            PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Outcome = (Get-CopyOutcome -Control $r.Delete.Control); Copy = (Get-CopyOutcome -Control $r.Copy.Control)
            Erased = (Get-CopyOutcome -Control $r.Erase.Control); Chosen = $r.Erase.Control.Chosen.Clone(); State = (Get-EraseView).Text
        }
        if ($r.Restore) { $with.Restored = Get-CopyOutcome -Control $r.Restore.Control; $with.RestoreChosen = $r.Restore.Control.Chosen.Clone() }
        $null = Start-Request -Request (New-EraseExportRequest -With $with -Path $path) -State @{ Path = $path } -OnComplete {
            param($result, $state)
            Set-ShellStatus "Exported $([int]@($result)[0]) rows to $($state.Path)"
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
        }
    } catch { Set-ShellStatus "Export error: $_" }
}
