<#
.SYNOPSIS
    The steps Delete and Verify of the tab Incident: the number the operator has to type, the
    progress, Stop, Check unknown, Continue, and the check of all mailboxes afterwards.
.DESCRIPTION
    docs/design.md, sections 3, 5, 7 and 8. The operator log and the journal come before the first
    request. A deletion that came to its end is followed by the check of the whole scope; one that was
    stopped or has lost its connection waits for the operator.
#>

function New-DeleteRecord {
    # What the tab holds of the deletion of its plan. Control: New-DeleteControl
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Run)
    @{
        Control = $Control; Run = $Run; Phase = 'Ended'
        # Deleting, Looking (Check unknown) or Verifying
        Kind = 'Deleting'
        Target = ''; Reason = ''; Note = ''
        # The last check: Read-VerifyFile. Look: Control, Progress and Answer of the one that runs or has just run.
        # Kept: the last check while its list cannot be used (Update-PageFault)
        Verify = $null; Look = $null; Kept = $null
        # Messages or Mailboxes: which table is shown
        Show = 'Messages'
        # What the tables show already, and when they may be filled again
        Drawn = ''; NextDraw = [datetime]::MinValue; Later = $false; Same = ''
    }
}

function Get-DeleteView {
    # Get-DeleteState of the deletion on the page
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $d = $r.Delete
    $of = @{ Count = (Get-DeleteCount -Control $d.Control); Verify = $d.Verify.Count; Damage = $r.Folder.Damage }
    if ($d.Phase -eq 'Running') {
        $of.Phase = $d.Kind
        $of.Stopping = $d.Control.Stop
        if ($d.Kind -eq 'Verifying') {
            $of.Read = $d.Look.Control.Checked; $of.Asked = if ($d.Look.Control.Scope) { $d.Look.Control.Scope } else { $d.Look.Total }
            # Its Stop is set at the end of every search, Halted only when somebody ended it
            $of.Stopping = [bool]$d.Look.Control.Halted
            $look = Get-VerifyLook -Control $d.Look.Control
            if ($look) { $of.Look = $look }
        }
    } else { $of.Unlooked = Get-DeleteUnlooked -Control $d.Control }
    $view = Get-DeleteState @of
    if ($d.Phase -ne 'Running') { Set-PageFault -View $view; if ($r.Fault.Broken) { $view.CanContinue = $false } }
    $view
}

# --- Before the start --------------------------------------------------------

function Get-DeleteLeft {
    # Numbers of the messages with a proven copy that are still to be deleted
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    foreach ($i in $r.Plan.Items) {
        $no = [int]$i.no
        if ($r.Copy.Control.Outcome[$no].outcome -ceq 'OK' -and (-not $r.Delete -or "$($r.Delete.Control.Outcome[$no].outcome)" -cin '', 'NOT STARTED', 'FAILED')) { $no }
    }
}

function Assert-DeleteStart {
    # Everything the window itself knows. Throws with the reason
    [CmdletBinding()]
    param([switch]$Check, [switch]$Verify)
    $r = $script:App.Incident.Record
    if (-not $r.Plan -or -not $r.Copy) { throw 'No message of a plan has a copy' }
    # Folder, server, file and quarantine of the plan
    Assert-CopyStart
    if ($r.Copy.Phase -eq 'Running') { throw 'Messages are being copied' }
    # The journal takes no deletion after an erasing, and Check unknown is one of its runs
    if ($r.Erase -and -not $Verify) { throw 'Messages of this plan were erased for good, and it deletes nothing any more. Press New search' }
    if ($Check -or $Verify) { return }
    # From the disk and not from the last look of the page
    $why = Get-CopiesFault -Path $r.Folder.Path
    # Gone is not busy
    $busy = $why -match '(copies-\d+\.jsonl) cannot be read: ' -and [System.IO.File]::Exists((Join-Path $r.Folder.Path $matches[1]))
    if ($why) { throw "$(ConvertTo-Sentence $why). $(if ($busy) { 'Close the program that holds the file and try again' } else { 'Press Retry copy if it is there, otherwise Close incident and search again' })" }
    if (-not $r.Delete -and -not (Get-CopyView).CanDelete) { throw 'The copies are not finished' }
    if ($r.Delete -and (Get-DeleteUnlooked -Control $r.Delete.Control)) { throw 'What became of some messages is not known. Press Check unknown first' }
    $old = @(Get-DeletionAge -Fact $r.Plan.Fact -Copied $r.Copy.At -Hours ([int](Get-AppSettings).SearchValidHours) -Begun:(Test-DeleteBegun) | Where-Object { $_.State -eq 'Stop' })
    if ($old) { throw "$($old[0].Name): $($old[0].Text)" }
}

function Test-DeleteBegun {
    # Whether something of the plan was deleted, or may have been. A run that was refused has begun nothing
    [CmdletBinding()]
    param()
    @($script:App.Incident.Record.Delete.Control.Outcome.Values | Where-Object { $_.intent -eq $true -or $_.outcome -ceq 'OK' }).Count -gt 0
}

function Request-PlanDeletion {
    # Delete, Continue and Retry failed: look at everything first, then ask the operator for the number
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or (Test-CopyRunning) -or $script:App.Search.Incident.Phase -ne 'Ended') { return }
    try {
        $connection = Get-SearchConnection
        Assert-DeleteStart
        $no = [int[]]@(Get-DeleteLeft)
        $asking = @{ Plan = $r.Plan.Sha256; Connection = $connection; Quarantine = (Get-SetQuarantine) }
        $request = New-DeleteCheckRequest -With @{
            Connection = $connection; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $asking.Quarantine; No = $no; NoCopy = $r.Copy.Control.Total - $r.Copy.Control.Ok
            Copied = $r.Copy.At; Hours = [int](Get-AppSettings).SearchValidHours; Begun = Test-DeleteBegun
        }
        $null = Start-Request -Request $request -State @{ Asking = $asking } -OnComplete {
            param($result, $state)
            Complete-DeleteCheck -Asking $state.Asking -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-DeleteCheck -Asking $state.Asking -Failure "$err"
        } -OnStale {
            param($reason, $state)
            Complete-DeleteCheck -Asking $state.Asking -Failure 'the connection has changed meanwhile'
        }
        $r.Asking = $asking
        Show-SearchHint -Tab 'Incident' -Text 'Looking at the plan, the copies and the mailboxes. Nothing is deleted yet' -Level 'Working'
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was deleted. $_" }
    Show-Incident
}

function Complete-DeleteCheck {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking, $Answer, [string]$Failure)
    $r = $script:App.Incident.Record
    # Of an incident that is not on the page any more
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'the job gave no answer' }
    if ($Failure) {
        $r.Asking = $null
        Show-SearchHint -Tab 'Incident' -Text "Nothing was deleted. $Failure"
        Show-Incident
        return
    }
    $Asking.Answer = $Answer
    # Not from here: this is a callback, and jobs would not be polled as long as the window is open
    [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action[object]] { param($a) Confirm-PlanDeletion -Asking $a }, [object[]]@($Asking))
}

function Get-DeleteQuestion {
    # What the operator is asked: as Get-CopyQuestion, and Number, which has to be typed
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer)
    $many = Format-Count $Answer.Messages message
    $rows = @(
        [PSCustomObject]@{ Name = 'Messages'; Text = "$many in $(Format-Count $Answer.Mailboxes mailbox)"; Level = '' }
        foreach ($x in $Answer.Rows) { [PSCustomObject]@{ Name = $x.Name; Text = $x.Text; Level = $(switch ($x.State) { 'Stop' { 'Error' } { $_ -in 'Unknown', 'Note' } { 'Warning' } default { '' } }) } }
    )
    [PSCustomObject]@{
        Title = 'Delete from the mailboxes'; Rows = $rows; No = $(if ($Answer.Ok) { 'Cancel' } else { 'Close' })
        Heading = if ($Answer.Ok) { "Delete $many from $(Format-Count $Answer.Mailboxes mailbox)?" } elseif ($Answer.Messages -eq 0) { 'There is nothing to delete' } else { 'The deletion cannot be started' }
        Note = if ($Answer.Ok) { 'A message whose copy is not good at that moment, or that was changed since it was copied, is not deleted. Afterwards all mailboxes of the search are checked again.' } else { 'Nothing was deleted. What has to be changed is in red.' }
        Yes = if ($Answer.Ok) { "Delete $many" } else { '' }
        Number = if ($Answer.Ok) { "$($Answer.Messages)" } else { '' }
        NumberText = 'To go on, type the number of messages:'
    }
}

function Confirm-PlanDeletion {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking)
    $r = $script:App.Incident.Record
    if ($script:App.Closing -or -not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    try { $yes = Show-Question -Question (Get-DeleteQuestion -Answer $Asking.Answer) } catch { $yes = $false; Write-AsyncLog ERROR "$_" }
    # The window may show something else by now
    $r = $script:App.Incident.Record
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    $r.Asking = $null
    Show-SearchHint -Tab 'Incident'
    if ($yes -is [bool] -and $yes -and $Asking.Answer.Ok) { Start-PlanDeletion -Connection $Asking.Connection -Quarantine $Asking.Quarantine -Messages $Asking.Answer.Messages -Mailboxes $Asking.Answer.Mailboxes } else { Show-Incident }
}

# --- The run -----------------------------------------------------------------

function Start-PlanDeletion {
    <#
    .SYNOPSIS
        Write that the operator has confirmed, then start the job. Nothing starts when either log
        cannot be written.
    .PARAMETER Check
        Look only for the messages whose outcome is not known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [string]$Quarantine, [int]$Messages, [int]$Mailboxes, [switch]$Check)
    $r = $script:App.Incident.Record
    $action = if ($Check) { 'Check deleted' } else { 'Delete' }
    $said = ''
    $new = $null
    try {
        # The question may have been open for long, and the file is on a disk others can reach
        Assert-DeleteStart -Check:$Check
        if ((Get-SetQuarantine) -ne $Quarantine) { throw 'The quarantine mailbox was changed in Settings meanwhile' }
        if (-not $Check -and @(Get-DeleteLeft).Count -ne $Messages) { throw 'The number of messages has changed meanwhile' }
        $stamp = New-RequestStamp
        $run = $(if ($r.Delete) { $r.Delete.Run } else { $r.Copy.Run }) + 1
        $target = "$($r.Plan.Fact.incident) plan $($r.Plan.Number)"
        Write-ShellLog -Action $action -Target $target -Result STARTED -Details "$(if ($Check) { "looking for $(Format-Count $r.Delete.Control.Unknown message) without a known outcome" } else { "$(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox) to Recoverable Items; the number was typed; without a proven copy, not deleted $($r.Copy.Control.Total - $r.Copy.Control.Ok); copies in $Quarantine" }); SHA-256 of the plan $($r.Plan.Sha256)"
        $said = $target
        $copies = Get-CopyOutcome -Control $r.Copy.Control
        $control = New-DeleteControl -Messages ([int]$r.Plan.Fact.counts.messages) -Copy $copies -Outcome $(if ($r.Delete) { Get-CopyOutcome -Control $r.Delete.Control } else { @{} })
        $control.Rows = $r.Plan.Items
        $new = New-DeleteRecord -Control $control -Run $run
        $new.Phase = 'Running'; $new.Target = $target
        if ($Check) { $new.Kind = 'Looking' }
        $by = @{ plan = $r.Plan.Number; run = $run; operator = (Get-OperatorName); computer = [Environment]::MachineName }
        if ($r.Delete) { $null = Add-IncidentEntry -Incident $r.Folder -Type RESUMED -With ($by + @{ check = [bool]$Check; counts = (Get-DeleteCount -Control $control) }) }
        $null = Add-IncidentEntry -Incident $r.Folder -Type CONFIRMED -With ($by + @{
            action = 'Delete'; check = [bool]$Check; planSha256 = $r.Plan.Sha256; messages = $(if ($Check) { 0 } else { $Messages }); mailboxes = $Mailboxes; quarantine = $Quarantine
            server = "$($script:AppState.Server)"; ews = $Connection.Uri.Authority
        })
        $r.Delete = $new
        if (-not $Check) { $null = Write-WindowsEvent -Kind CONFIRMED -Text "$target run $run. $(Get-OperatorName) has confirmed the deletion of $(Format-Count $Messages message) in $(Format-Count $Mailboxes mailbox). SHA-256 of the plan $($r.Plan.Sha256)." }
        $request = New-DeleteRequest -Name "$action $target" -Connection $Connection -Control $control -Check:$Check -With @{ Incident = $r.Folder; Plan = $r.Plan.Number; Number = $run; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $Quarantine; Copies = $copies; Messages = $Messages }
        $null = Start-Request -Request $request -Stamp $stamp -State @{ Delete = $new } -OnComplete {
            param($result, $state)
            Complete-DeleteRun -Delete $state.Delete
        } -OnError {
            param($err, $state)
            Complete-DeleteRun -Delete $state.Delete -Failure "$err"
        }
    } catch {
        $why = "$_"
        if ($new) {
            # The number of this run may be in the journal already, so it is used up
            $new.Phase = 'Ended'; $new.Reason = $why
        }
        if ($said) { try { Write-ShellLog -Action $action -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "$(if ($Check) { 'Nothing was checked' } else { 'Nothing was deleted' }). $why"
    }
    $r.View = 'Plan'
    Show-Incident
}

function Start-DeleteCheck {
    # Check unknown: it only reads, so there is nothing to confirm
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Delete -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try { $connection = Get-SearchConnection; $quarantine = Get-SetQuarantine } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was checked. $_"; return }
    Start-PlanDeletion -Connection $connection -Quarantine $quarantine -Check
}

function Stop-PlanDeletion {
    # The batch at hand is finished, no other one is begun. A check ends after the mailboxes at hand
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    $d = $script:App.Incident.Record.Delete
    if (-not $d -or $d.Phase -ne 'Running') { return }
    $c = if ($d.Kind -eq 'Verifying') { $d.Look.Control } else { $d.Control }
    if ($c.Stop) { return }
    if ($d.Kind -eq 'Verifying') { $c.Halted = $Reason } else { $c.Reason = $Reason }
    $c.Stop = $true
    Show-Incident
}

function Complete-DeleteRun {
    # The job has ended, in whatever way. Its outcomes are in the journal already
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Delete, [string]$Failure)
    $d = $Delete
    $c = $d.Control
    $check = $d.Kind -eq 'Looking'
    $d.Phase = 'Ended'
    $d.Reason = @($Failure, $(if ($c.Lost) { $c.Lost } elseif ($c.Stop) { $c.Reason }) | Where-Object { $_ }) -join '. '
    $n = Get-DeleteCount -Control $c
    $fault = if ([object]::ReferenceEquals($script:App.Incident.Record.Delete, $d)) { Get-RunFault }
    $result = if ($Failure) { 'FAILED' } elseif (($c.Stop -or $c.Lost) -and $n.ok -ne $n.total) { 'STOPPED' } elseif ($n.ok -eq $n.total -and -not $n.noCopy -and -not $fault) { 'OK' } else { 'INCOMPLETE' }
    try { Write-ShellLog -Action $(if ($check) { 'Check deleted' } else { 'Delete' }) -Target $d.Target -Result $result -Details "deleted $($n.ok - $n.onlyFound) of $($n.total)$(if ($n.onlyFound) { ", found in Recoverable Items without an answer of the server $($n.onlyFound)" }), failed $($n.failed), unknown $($n.unknown), moved or gone $($n.gone), not started $($n.notStarted), without a proven copy $($n.noCopy)$(if ($d.Reason) { "; $($d.Reason)" })$(if ($fault) { "; not proven: $fault" })" }
    catch { $d.Note = "The outcome of the deletion is not in the operator log. $_" }
    if (-not [object]::ReferenceEquals($script:App.Incident.Record.Delete, $d)) { return }
    $d.Drawn = ''
    $d.NextDraw = [datetime]::MinValue
    Set-ShellReadStatus -Text "Incident: $((Get-DeleteView).Text)" -Tab 'Incident'
    # What was stopped waits for the operator, and so does what nobody knows
    if (-not $Failure -and -not $c.Stop -and -not $c.Lost -and -not $script:App.CloseAt -and -not ($check -and ($n.unknown -or $n.notStarted))) { Start-PlanVerify; return }
    Show-Incident
}

# --- The check of all mailboxes ----------------------------------------------

function Start-PlanVerify {
    <#
    .SYNOPSIS
        Search all mailboxes of the incident again by its conditions. Reads only.
    .PARAMETER Rest
        Retry unchecked: the mailboxes the last check could not read, when this window has it, and those
        it has read more than an hour ago (Reset-OldReading).
    #>
    [CmdletBinding()]
    param([switch]$Rest)
    $r = $script:App.Incident.Record
    $d = $r.Delete
    $s = $script:App.Search.Incident
    if ($r.Making -or -not $d -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    $said = ''
    $entry = 0
    try {
        $connection = Get-SearchConnection
        Assert-DeleteStart -Verify
        $out = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($address in Get-PlanLeftOut) { $null = $out.Add($address) }
        $boxes = @(foreach ($m in $s.Mailbox) { if (-not $out.Contains("$($m.Address)")) { $m } })
        $kept = if ($Rest -and $d.Look -and $d.Look.Total -eq $boxes.Count) { $d.Look }
        $progress = if ($kept) { $kept.Progress } else { New-SearchProgress -Mailbox $boxes }
        if ($kept) { Reset-OldReading -Progress $progress }
        $pending = @(if ($kept) { Reset-UncheckedMailbox -Mailbox $boxes -Progress $progress } else { $boxes })
        # Every mailbox was read, and only a message of the plan was not found: all of it again
        if (-not $pending) { $progress = New-SearchProgress -Mailbox $boxes; $pending = $boxes }
        # Calendar entries are found by the key of their meeting, also when the invitation is gone
        $control = New-SearchControl -Mailbox $pending -Progress $progress -MeetingKey ([string[]]@($s.Control.Known))
        $control.Halted = ''
        # Filled by the job from the list as it is then
        $control.Scope = 0
        $condition = $s.Condition.Clone()
        $condition.MeetingKey = [string[]]@($s.Control.Known)
        $stamp = New-RequestStamp
        $atOnce = [int](Get-AppSettings).MailboxesAtOnce
        $target = "$($r.Plan.Fact.incident) plan $($r.Plan.Number)"
        $run = Get-LastRun
        Write-ShellLog -Action 'Check again' -Target $target -Result STARTED -Details "$(Format-SearchCondition $s.Condition); $(Format-Count $pending.Count mailbox) of $($boxes.Count); left out $($out.Count); $atOnce at once"
        $said = $target
        $entry = Add-IncidentEntry -Incident $r.Folder -Type INTENT -With @{ action = 'Verify'; plan = $r.Plan.Number; run = $run; mailboxes = $boxes.Count; pending = $pending.Count; leftOut = $out.Count }
        $answer = [hashtable]::Synchronized(@{ Count = $null; Table = $null; File = ''; Sha256 = ''; Reason = ''; Unread = $null })
        $look = @{ Control = $control; Progress = $progress; Answer = $answer; Total = $boxes.Count }
        $request = New-VerifyRequest -Name "Check again $target" -With @{
            Connection = $connection; Condition = $condition; Progress = $progress; Control = $control; Answer = $answer; AtOnce = $atOnce; Most = $script:CopyMostRows
            With = @{ Incident = $r.Folder; Plan = $r.Plan.Number; Number = $run; Entry = $entry; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Copies = (Get-CopyOutcome -Control $r.Copy.Control); Deletion = $d.Control; Erased = $(if ($r.Erase) { Get-CopyOutcome -Control $r.Erase.Control }) }
        }
        $d.Target = $target
        $d.Look = $look
        $d.Kind = 'Verifying'
        $d.Phase = 'Running'
        $d.Verify = $d.Kept = $null
        $look.Job = Start-Request -Request $request -Stamp $stamp -State @{ Delete = $d; Look = $look } -OnComplete {
            param($result, $state)
            Complete-PlanVerify -Delete $state.Delete -Look $state.Look
        } -OnError {
            param($err, $state)
            Complete-PlanVerify -Delete $state.Delete -Look $state.Look -Failure "$err"
        }
    } catch {
        $why = "$_"
        $d.Phase = 'Ended'
        if ($entry -and -not $r.Folder.Damage) { try { $null = Add-IncidentEntry -Incident $r.Folder -Type RESULT -With @{ of = $entry; action = 'Verify'; plan = $r.Plan.Number; run = $run; result = 'FAILED'; reason = $why } } catch { $why = "$why $_" } }
        if ($said) { try { Write-ShellLog -Action 'Check again' -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "The mailboxes were not checked again. $why"
    }
    $r.View = 'Plan'
    Show-Incident
}

function Complete-PlanVerify {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Delete, [Parameter(Mandatory)][hashtable]$Look, [string]$Failure)
    $d = $Delete
    if ($d.Phase -ne 'Running' -or -not [object]::ReferenceEquals($d.Look, $Look)) { return }
    $d.Phase = 'Ended'
    $a = $Look.Answer
    # Count comes last: without it the check is not in the journal
    if (-not $Failure -and -not $a.Count) { $Failure = 'the job gave no answer' }
    if ($Failure) { $d.Look = $null; $d.Reason = "The mailboxes were not checked again: $Failure" }
    else { $d.Verify = @{ Count = $a.Count; Table = $a.Table; File = $a.File; Sha256 = $a.Sha256; Unread = $a.Unread }; $d.Reason = $a.Reason; $d.Show = 'Mailboxes' }
    $here = [object]::ReferenceEquals($script:App.Incident.Record.Delete, $d)
    $fault = if ($here) { Get-RunFault }
    $view = Get-DeleteState -Count (Get-DeleteCount -Control $d.Control) -Verify $d.Verify.Count
    $v = $d.Verify.Count
    $result = if ($Failure) { 'FAILED' } elseif ($Look.Control.Halted) { 'STOPPED' } elseif ($view.Level -in 'Ok', '' -and -not $fault) { 'OK' } else { 'INCOMPLETE' }
    try { Write-ShellLog -Action 'Check again' -Target $d.Target -Result $result -Details "$($view.Text)$(if ($v) { "; checked $($v.read) of $($v.scope), not checked $($v.notRead), left out $($v.leftOut), left $($v.left), new $($v.fresh), similar $($v.similar), in Recoverable Items $($v.recoverable), on hold $($v.onHold); $($a.File) SHA-256 $($a.Sha256)" })$(if ($d.Reason) { "; $($d.Reason)" })$(if ($fault) { "; not proven: $fault" })" }
    catch { $d.Note = "The outcome of the check is not in the operator log. $_" }
    if ($v) { $null = Write-WindowsEvent -Kind VERIFIED -Text "$($d.Target). $($view.Text). Checked $($v.read) of $(Format-Count $v.scope mailbox), left $($v.left), left out $($v.leftOut)." -Warning:($view.Level -ne 'Ok' -or $fault) }
    if (-not $here) { return }
    $d.Drawn = ''
    $d.NextDraw = [datetime]::MinValue
    # The check has put its numbers into the table that the page of an erasing uses too
    $e = $script:App.Incident.Record.Erase
    if ($e) { $e.Drawn = ''; $e.NextDraw = [datetime]::MinValue; $e.Show = if ($v.left) { 'Mailboxes' } else { 'Messages' } }
    Set-ShellReadStatus -Text "Incident: $($view.Text)" -Tab 'Incident'
    Show-Incident
}

function Stop-VerifyNow {
    # The window closes: a check only reads, so nothing has to be finished
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reason)
    $d = $script:App.Incident.Record.Delete
    if (-not $d -or $d.Phase -ne 'Running' -or $d.Kind -ne 'Verifying') { return }
    Stop-SearchControl -Control $d.Look.Control
    $null = Stop-AsyncJob -Job $d.Look.Job
    Complete-PlanVerify -Delete $d -Look $d.Look -Failure $Reason
}

# --- What the page shows -----------------------------------------------------

function Show-PlanDeletion {
    # The steps Delete and Verify: the state, the buttons and the tables
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $d = $r.Delete
    $runs = $d.Phase -eq 'Running'
    $view = Get-DeleteView
    $count = Get-DeleteCount -Control $d.Control
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $ui.LblDetail.Text = @(
        "Searched for: $($r.Plan.Fact.text)$(if ("$($r.Plan.Fact.condition.unit)") { ", only in $($r.Plan.Fact.condition.unit)" })."
        if ($runs) { if ($d.Kind -ne 'Verifying') { "Now: $($d.Control.Now)" } }
        elseif (-not $r.Folder.Damage) { Get-DeleteDetail -Count $count -Verify $d.Verify.Count -Quarantine "$($r.Plan.Fact.quarantine)" -Folder (Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256) -Unit "$($r.Plan.Fact.condition.unit)" -Off:([bool]$r.Fault.Plan) }
        if (-not $runs) { Get-PageFault }
        if ($d.Control.EventLog) { "Windows Event Log: not written: $($d.Control.EventLog)" }
        if ($d.Reason) { "$($d.Reason)" }
        if ($r.Folder.Damage) { "It can only be looked at: $($r.Folder.Damage)" }
        if ($d.Note) { $d.Note }
        if ($r.Warning) { $r.Warning }
    ) -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    $may = -not $runs -and -not $r.Asking -and -not $r.Folder.Damage
    $show = { param($Name, $Yes) $ui[$Name].Visibility = if ($Yes) { 'Visible' } else { 'Collapsed' } }
    & $show 'BtnStopDelete' $runs
    $ui.BtnStopDelete.IsEnabled = $view.CanStop
    & $show 'BtnCheckDeleted' ($may -and $view.CanCheck)
    & $show 'BtnContinueDelete' ($may -and $view.CanContinue)
    $ui.BtnContinueDelete.Content = "$($view.ContinueText)..."
    & $show 'BtnVerify' ($may -and $view.CanVerify)
    $ui.BtnVerify.Content = $view.VerifyText
    & $show 'BtnShowSimilar' ($may -and $view.CanShowSimilar)
    & $show 'BtnNew' (-not $runs)
    & $show 'BtnBack' (-not $runs)
    & $show 'BtnSwitch' ([bool]$d.Verify)
    $boxes = $d.Show -eq 'Mailboxes' -and $d.Verify
    $ui.BtnSwitch.Content = if ($boxes) { 'Show messages' } else { 'Show mailboxes' }
    & $show 'GridVerify' $boxes
    & $show 'GridDeletions' (-not $boxes)
    $ui.LblPlan.Text = "$(if ($boxes) { 'Mailboxes checked again after' } else { 'Deletion of' }) plan $($r.Plan.Number) of $($r.Plan.Fact.incident)"
    # Plan, table and state of what is drawn
    $changes = $d.Control.Changes
    $now = "$($r.Plan.Sha256) $boxes $($d.Phase) $($d.Kind) $($d.Verify.File) $changes"
    if ($d.Drawn -ceq $now -or [datetime]::UtcNow -lt $d.NextDraw) { return }
    # As for the copies: not together with what has just been pressed or has just ended
    if (-not $d.Later -and $count.total -gt $script:CopyAtOnce) {
        $d.Later = $true; $d.NextDraw = [datetime]::UtcNow.AddMilliseconds(400)
        if ($script:App.Incident.DeletedOf -cne $r.Plan.Sha256) {
            foreach ($grid in 'GridDeletions', 'GridVerify', 'GridNumbers') { Set-GridTable -Grid $ui[$grid] }
            $ui.LblPlanInfo.Text = ''
            $script:App.Incident.DeletedOf = ''
        }
        return
    }
    $d.Later = $false
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    if ($boxes) {
        $ready = @{ Total = $d.Verify.Table.Total; Count = $d.Verify.Table.Shown }
        Set-GridTable -Grid $ui.GridVerify -Table $d.Verify.Table.Table
        $d.Same = ''
    } else {
        # An incident that was just opened brings its table along
        $ready = $d.Control.Ready
        if (-not $ready -or $ready.Changes -ne $changes) {
            $answer = Get-DeleteRow -Control $d.Control -Most $(if ($runs) { $script:CopyMostRunning } else { $script:CopyMostRows })
            $ready = @{ Total = $answer.Total; Count = $answer.Rows.Count; Rows = $answer.Rows }
        }
        $same = if ($runs -and $ready.Rows) { @(foreach ($x in $ready.Rows) { "$($x.No)|$($x.Outcome)|$($x.Reason)" }) -join "`n" } else { '' }
        if (-not $same -or $same -cne $d.Same) {
            $table = $ready.Table
            if ($null -eq $table) { $table = ConvertTo-DataTable @($ready.Rows) }
            Set-GridTable -Grid $ui.GridDeletions -Table $table
        }
        $d.Same = $same
    }
    $ui.LblPlanInfo.Text = if ($ready.Total -gt $ready.Count) { "Only $($ready.Count) of $($ready.Total) are shown, the exported list has all" } else { '' }
    Set-GridTable -Grid $ui.GridNumbers -Table (ConvertTo-DataTable @(Get-DeleteNumber -Control $d.Control -Fact $r.Plan.Fact -Sha256 $r.Plan.Sha256 -Verify $d.Verify.Count))
    $d.Drawn = $now
    $script:App.Incident.DeletedOf = $r.Plan.Sha256
    if ($runs) { $d.NextDraw = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 20 * $watch.ElapsedMilliseconds)) }
}

function Get-FormerText {
    # Below the search itself: what stands in its tables is from before the deletion, and what came after it.
    # Restore, Erase: those of the record. Closed: the entry CONCLUDED
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Delete, [Parameter(Mandatory)]$Plan, $Restore, $Erase, $Closed)
    $found = [int]$Delete.Control.OnlyFound
    $sure = [int]$Delete.Control.Ok - $found
    "These are the findings from before the deletion. Of them $(Format-Count $sure message) $(if ($sure -eq 1) { 'was' } else { 'were' }) deleted by plan $($Plan.Number)$(if ($found) { ", $found found in Recoverable Items" })$(if ($Delete.Control.Unknown) { ", and of $($Delete.Control.Unknown) it is not known" }): press Show plan"
    if ($Restore) {
        $c = Get-RestoreCount -Control $Restore.Control
        $back = $c.ok + $c.there
        "$(Format-Count $back message) $(if ($back -eq 1) { 'is' } else { 'are' }) in the mailboxes again$(if ($c.unknown) { ", and of $($c.unknown) it is not known" })"
    }
    if ($Erase) {
        $c = Get-EraseCount -Control $Erase.Control -Restored $Restore.Control
        $not = $c.total - $c.sure
        "$(Format-Count $c.sure message) $(if ($c.sure -eq 1) { 'was' } else { 'were' }) erased for good$(if ($not) { ", and of $not chosen to be erased that is not proven" })"
    }
    if ($Closed) { "The incident was closed by $($Closed.operator). Reason: $($Closed.reason)" }
}

function Switch-DeleteTable {
    # The messages of the plan, or the mailboxes of the last check
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if (-not $r.Delete -or -not $r.Delete.Verify) { return }
    $d = if ((Get-PageStep) -ceq 'Erase') { $r.Erase } else { $r.Delete }
    $d.Show = if ($d.Show -eq 'Mailboxes') { 'Messages' } else { 'Mailboxes' }
    $d.NextDraw = [datetime]::MinValue
    Show-Incident
}

function Export-PlanDeletion {
    # What the table shows, whole: every message of the plan, or every mailbox of the last check
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $d = $r.Delete
    try {
        $verify = ($d.Show -eq 'Mailboxes' -or (Get-PageStep) -ceq 'Erase') -and $d.Verify
        $path = Get-SavePath -DefaultName "$($r.Plan.Fact.incident)-plan-$($r.Plan.Number)-$(if ($verify) { 'check' } else { 'deletion' })"
        if (-not $path) { return }
        $state = (Get-DeleteView).Text
        $with = if ($verify) { @{ Path = (Join-Path $r.Folder.Path $d.Verify.File); Sha256 = $d.Verify.Sha256; State = $state } }
        else { @{ PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Outcome = (Get-CopyOutcome -Control $d.Control); Copy = (Get-CopyOutcome -Control $r.Copy.Control); State = $state } }
        $null = Start-Request -Request (New-DeleteExportRequest -With $with -Verify:([bool]$verify) -Path $path) -State @{ Path = $path } -OnComplete {
            param($result, $state)
            Set-ShellStatus "Exported $([int]@($result)[0]) rows to $($state.Path)"
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
        }
    } catch { Set-ShellStatus "Export error: $_" }
}
