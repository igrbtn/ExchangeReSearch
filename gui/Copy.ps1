<#
.SYNOPSIS
    The step Quarantine copy of the tab Incident: the questions before it, its progress, Stop,
    Continue, and closing the window meanwhile.
.DESCRIPTION
    docs/design.md, sections 3, 6, 7 and 8. The operator confirms number, size and target, and
    before that sees what was checked. The plan is compared with its SHA-256 twice: before the
    checks and right before the first copy.
    Nothing here changes or deletes a message of a mailbox: that is gui/Delete.ps1.
#>

# What the message at hand has left when the window is to be closed
$script:CopyCloseSec = 100

# Rows of the table of the copies: 500 of them hold the window for almost half a second
$script:CopyMostRows = 300
# While it runs they are drawn again and again
$script:CopyMostRunning = 100
# With more messages than this the table comes a moment after the button: 54 of them held the window for
# 0.7 s, and even a few for more than half a second right after the start of the program
$script:CopyAtOnce = 0

function New-CopyRecord {
    # What the tab holds of the copies of its plan. Control: New-CopyControl
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Run)
    @{
        Control = $Control; Run = $Run; Phase = 'Ended'; Checking = $false
        # When the first copy of the plan was begun
        At = $null
        # The last run came to its end and wrote its list
        Ended = $false
        Target = ''; Reason = ''; Note = ''
        # What the tables show already, and when they may be filled again
        Drawn = -1; NextDraw = [datetime]::MinValue; Later = $false; Same = ''
    }
}

function Test-CopyRunning {
    # Messages are being copied, deleted, checked, restored or erased, or about to be: nothing else may begin on this page
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    [bool]($r.Asking -or ($r.Copy -and $r.Copy.Phase -eq 'Running') -or ($r.Delete -and $r.Delete.Phase -eq 'Running') -or ($r.Restore -and $r.Restore.Phase -eq 'Running') -or ($r.Erase -and $r.Erase.Phase -eq 'Running'))
}

function Get-PageStep {
    # Which step the page shows of a plan. A check of all mailboxes may follow an erasing
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Choice) { 'Choice' }
    elseif ($r.Delete -and $r.Delete.Phase -eq 'Running') { 'Delete' }
    elseif ($r.Erase -and $r.Turn -ceq 'Erase') { 'Erase' }
    elseif ($r.Restore) { 'Restore' } elseif ($r.Delete) { 'Delete' } elseif ($r.Copy) { 'Copy' } else { 'Plan' }
}

function Get-LastRun {
    # The number of the last run of the plan, whichever step it was
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $n = 0
    foreach ($x in $r.Copy, $r.Delete, $r.Restore, $r.Erase) { if ($x -and $x.Run -gt $n) { $n = $x.Run } }
    $n
}

function Get-CopyView {
    # Get-CopyState of the copies on the page
    [CmdletBinding()]
    param()
    $c = $script:App.Incident.Record.Copy
    $view = Get-CopyState -Count (Get-CopyCount -Control $c.Control) -Running:($c.Phase -eq 'Running') -Stopping:$c.Control.Stop -Checking:$c.Checking -Ended:$c.Ended -InFolder $c.Control.InFolder -InList $c.Control.InList -Damage $script:App.Incident.Record.Folder.Damage
    if ($c.Phase -ne 'Running') { Set-PageFault -View $view; if ($script:App.Incident.Record.Fault.Broken) { $view.CanDelete = $false } }
    $view
}

function Set-PageFault {
    # The page says of an incident with a changed file what the list says of it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View)
    $r = $script:App.Incident.Record
    if ($r.Folder.Damage) { return }
    Set-NotProvenView -View $View -Fault $r.Fault
    # Without its plan every one of these steps is refused
    if ($r.Fault.Plan) { foreach ($p in $View.PSObject.Properties) { if ($p.Name -cin 'CanCheck', 'CanContinue', 'CanDelete', 'CanVerify', 'CanShowSimilar') { $p.Value = $false } } }
}

function Get-PageFault {
    # The line below the state: which file, and what can still be done
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if (-not $r.Fault.Broken -or $r.Folder.Damage) { return }
    "$(ConvertTo-Sentence $r.Fault.Broken). Nothing here is proven any more$(if ($r.Closed) { '' } elseif ($r.Fault.Plan) { '. The incident can be looked at, reported and closed' } else { ', and nothing is deleted or erased for good with it' })"
}

# What Test-IncidentFile says of a file that is held, or away, at this moment
$script:FileBusy = '* cannot be read: *'

function Update-PageFault {
    <#
    .SYNOPSIS
        Look again at the files the page stands for: the plan, the list of the copies and that of the last
        check. Returns whether that has changed. Their SHA-256 is only computed when one looks different, or
        when one could not be read the last time: another program may have held it for a moment.
    .PARAMETER Now
        Do not wait for the next turn of the clock.
    #>
    [CmdletBinding()]
    param([switch]$Now)
    $r = $script:App.Incident.Record
    if (-not $r.Copy -or -not $r.Plan -or -not $r.Folder -or $r.Folder.Damage) { return $false }
    if (-not $Now) {
        if ([datetime]::UtcNow -lt $r.NextLook -or (Test-CopyRunning)) { return $false }
        $r.NextLook = [datetime]::UtcNow.AddSeconds(2)
    }
    $files = @(
        @{ Path = $r.Plan.Path; Sha256 = $r.Plan.Sha256 }
        foreach ($x in $r.Copy.Control, $(if ($r.Delete.Verify) { $r.Delete.Verify } else { $r.Delete.Kept })) { if ($x -and "$($x.File)") { @{ Path = (Join-Path $r.Folder.Path (Split-Path "$($x.File)" -Leaf)); Sha256 = "$($x.Sha256)" } } else { $null } }
    )
    $stamp = @(foreach ($f in $files) { if ($f) { "$($f.Path) $($f.Sha256) $(Get-FileStamp -Path $f.Path)" } else { '-' } }) -join '|'
    if ($stamp -ceq $r.Stamp) { return $false }
    $first = $null -eq $r.Stamp
    $r.Stamp = $stamp
    # The job that has opened it has just compared them
    if ($first -and -not $Now -and $r.Fault -and ($r.Fault.Plan -or $r.Fault.Broken -notlike $script:FileBusy)) { return $false }
    $why = @(foreach ($f in $files) { if ($f) { "$(Test-IncidentFile -Path $f.Path -Sha256 $f.Sha256)" } else { '' } })
    $was = "$($r.Fault.Broken)|$($r.Fault.Lost)"
    $new = [PSCustomObject]@{ Broken = ''; Plan = $false; Lost = '' }
    if ($why[0]) { $new.Broken = "the plan cannot be used: $($why[0])"; $new.Plan = $true } elseif ($why[1]) { $new.Broken = "the list of the copies cannot be used: $($why[1])" }
    if ($why[2]) {
        # Without its list the check proves nothing any more: the mailboxes can be checked again
        $new.Lost = "the list of the last check cannot be used: $($why[2])"
        if ($r.Delete.Verify) { $r.Delete.Kept = $r.Delete.Verify; $r.Delete.Kept.Reason = $r.Delete.Reason; $r.Delete.Verify = $null }
        $r.Delete.Reason = $new.Lost
        $r.Delete.Drawn = ''
    }
    elseif ($r.Delete.Kept) {
        # It can be read again, and is the one of the journal
        $r.Delete.Verify = $r.Delete.Kept; $r.Delete.Reason = "$($r.Delete.Kept.Reason)"; $r.Delete.Kept = $null
        $r.Delete.Drawn = ''
    }
    elseif ($r.Fault.Lost -and -not $r.Delete.Verify) { $new.Lost = $r.Fault.Lost }
    $r.Fault = $new
    if (@($why | Where-Object { $_ -like $script:FileBusy })) { $r.Stamp = 'again' }
    "$($new.Broken)|$($new.Lost)" -cne $was
}

function Get-RunFault {
    # At the end of a run, for the operator log: which file is not the one of the journal any more, or nothing
    [CmdletBinding()]
    param()
    $null = Update-PageFault -Now
    "$($script:App.Incident.Record.Fault.Broken)"
}

# --- Before the start --------------------------------------------------------

function Assert-CopyStart {
    # Everything the window itself knows. Throws with the reason. Restore: only a restore goes on with an
    # incident that is closed, and only that and an erasing with one whose messages were restored
    [CmdletBinding()]
    param([switch]$Restore)
    $r = $script:App.Incident.Record
    if (-not $r.Plan) { throw 'There is no plan' }
    if (-not $Restore -and ($r.Closed -or (Test-IncidentClosed -Path $r.Folder.Path))) { throw 'The incident is closed. Press New search' }
    if (-not $Restore -and $r.Restore) { throw 'Messages of this plan were restored, and it copies, deletes and checks nothing any more. Press New search' }
    if ($r.Folder.Damage) { throw "The incident $($r.Folder.Number) can only be looked at: $($r.Folder.Damage)" }
    if ($script:AppState.Connected -and "$($r.Plan.Fact.server)" -ne $script:AppState.Server) { throw "The plan was made on $($r.Plan.Fact.server), and the window is connected to $($script:AppState.Server)" }
    $why = Test-IncidentPlan -File
    if ($why) { throw "The plan cannot be used: $why" }
    if (-not $r.Copy -and (Test-PlanChoice)) { throw 'The ticks are not those of this plan. Press Make new plan' }
}

function Get-CopyLeft {
    # Numbers of the messages without a proven copy
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    foreach ($i in $r.Plan.Items) { if (-not $r.Copy -or $r.Copy.Control.Outcome[[int]$i.no].outcome -cne 'OK') { [int]$i.no } }
}

function Request-PlanCopy {
    # Copy to quarantine, Continue and Retry copy: look at everything first, then ask the operator
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    # What is deleted belongs to these copies: no other ones after that
    if ($r.Making -or $r.Delete -or (Test-CopyRunning) -or $script:App.Search.Incident.Phase -ne 'Ended') { return }
    try {
        $connection = Get-SearchConnection
        Assert-CopyStart
        $asking = @{ Plan = $r.Plan.Sha256; Connection = $connection; Quarantine = (Get-SetQuarantine) }
        $request = New-CopyCheckRequest -With @{ Connection = $connection; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $asking.Quarantine; Except = (Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256); Left = [int[]]@(Get-CopyLeft) }
        $null = Start-Request -Request $request -State @{ Asking = $asking } -OnComplete {
            param($result, $state)
            Complete-CopyCheck -Asking $state.Asking -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-CopyCheck -Asking $state.Asking -Failure "$err"
        } -OnStale {
            param($reason, $state)
            Complete-CopyCheck -Asking $state.Asking -Failure 'the connection has changed meanwhile'
        }
        $r.Asking = $asking
        Show-SearchHint -Tab 'Incident' -Text 'Looking at the plan and at the quarantine mailbox. Nothing is copied yet' -Level 'Working'
    } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was copied. $_" }
    Show-Incident
}

function Complete-CopyCheck {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking, $Answer, [string]$Failure)
    $r = $script:App.Incident.Record
    # Of an incident that is not on the page any more
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'the job gave no answer' }
    if ($Failure) {
        $r.Asking = $null
        Show-SearchHint -Tab 'Incident' -Text "Nothing was copied. $Failure"
        Show-Incident
        return
    }
    $Asking.Answer = $Answer
    # Not from here: this is a callback, and jobs would not be polled as long as the window is open
    [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action[object]] { param($a) Confirm-PlanCopy -Asking $a }, [object[]]@($Asking))
}

function Get-CopyQuestion {
    # What the operator is asked: Title, Heading, Rows (Name, Text, Level), Note, Yes and No. Without Yes it cannot be begun
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][string]$Folder)
    $many = Format-Count $Answer.Messages message
    $rows = @(
        [PSCustomObject]@{ Name = 'Messages'; Text = "$many from $(Format-Count $Answer.Mailboxes mailbox)"; Level = '' }
        [PSCustomObject]@{ Name = 'Size'; Text = (Format-Size $Answer.Bytes); Level = '' }
        [PSCustomObject]@{ Name = 'To'; Text = $(if ($Quarantine) { "$Quarantine, folder $Folder" } else { 'no quarantine mailbox is set' }); Level = '' }
        foreach ($x in $Answer.Rows) { [PSCustomObject]@{ Name = $x.Name; Text = $x.Text; Level = $(switch ($x.State) { 'Stop' { 'Error' } { $_ -in 'Unknown', 'Note' } { 'Warning' } default { '' } }) } }
    )
    [PSCustomObject]@{
        Title = 'Copy to quarantine'; Rows = $rows; No = $(if ($Answer.Ok) { 'Cancel' } else { 'Close' })
        Heading = if ($Answer.Ok) { "Copy $many to the quarantine mailbox?" } elseif ($Answer.Messages -eq 0) { 'There is nothing to copy' } else { 'The copy cannot be started' }
        Note = if ($Answer.Ok) { 'Each copy is read again and compared with its message. The messages stay in the mailboxes as they are.' } else { 'Nothing was copied. What has to be changed is in red.' }
        Yes = if ($Answer.Ok) { "Copy $many" } else { '' }
    }
}

function Confirm-PlanCopy {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Asking)
    $r = $script:App.Incident.Record
    if ($script:App.Closing -or -not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    try {
        $folder = Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256
        $yes = Show-Question -Question (Get-CopyQuestion -Answer $Asking.Answer -Quarantine $Asking.Quarantine -Folder $folder)
    } catch { $yes = $false; Write-AsyncLog ERROR "$_" }
    # The window may show something else by now
    $r = $script:App.Incident.Record
    if (-not [object]::ReferenceEquals($r.Asking, $Asking)) { return }
    $r.Asking = $null
    Show-SearchHint -Tab 'Incident'
    if ($yes -and $Asking.Answer.Ok) { Start-PlanCopy -Connection $Asking.Connection -Quarantine $Asking.Quarantine -Messages $Asking.Answer.Messages -Bytes $Asking.Answer.Bytes -QuarantineGuid "$($Asking.Answer.Guid)" } else { Show-Incident }
}

# --- The run -----------------------------------------------------------------

function Start-PlanCopy {
    <#
    .SYNOPSIS
        Write that the operator has confirmed, then start the job. Nothing starts when either
        log cannot be written.
    .PARAMETER Check
        Look only for the copies whose outcome is not known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [string]$Quarantine, [int]$Messages, [long]$Bytes, [string]$QuarantineGuid, [switch]$Check)
    $r = $script:App.Incident.Record
    $action = if ($Check) { 'Check copies' } else { 'Quarantine copy' }
    $said = ''
    try {
        # The question may have been open for long, and the file is on a disk others can reach
        Assert-CopyStart
        if ((Get-SetQuarantine) -ne $Quarantine) { throw 'The quarantine mailbox was changed in Settings meanwhile' }
        $stamp = New-RequestStamp
        $run = if ($r.Copy) { $r.Copy.Run + 1 } else { 1 }
        $target = "$($r.Plan.Fact.incident) plan $($r.Plan.Number)"
        $folder = Get-CopyFolderName -Incident $r.Plan.Fact.incident -Plan $r.Plan.Number -Sha256 $r.Plan.Sha256
        Write-ShellLog -Action $action -Target $target -Result STARTED -Details "$(if ($Check -and -not $r.Copy.Control.Unknown) { 'looking at the copies' } elseif ($Check) { "looking for $(Format-Count $r.Copy.Control.Unknown message) without a known outcome" } else { "$(Format-Count $Messages message), $(Format-Size $Bytes)" }) in $Quarantine, folder $folder; SHA-256 of the plan $($r.Plan.Sha256)"
        $said = $target
        $control = if ($r.Copy) { Copy-CopyControl -Control $r.Copy.Control } else { New-CopyControl -Total ([int]$r.Plan.Fact.counts.messages) }
        $control.Rows = $r.Plan.Items
        $new = New-CopyRecord -Control $control -Run $run
        $new.Phase = 'Running'; $new.Checking = [bool]$Check; $new.Target = $target
        $new.At = if ($r.Copy) { $r.Copy.At } else { [datetime]::UtcNow }
        # By its GUID the mailbox is known as a quarantine also when it has another address by then
        $null = Add-IncidentEntry -Incident $r.Folder -Type CONFIRMED -With ($(if ($QuarantineGuid) { @{ quarantineGuid = $QuarantineGuid } } else { @{} }) + @{
            plan = $r.Plan.Number; run = $run; check = [bool]$Check; planSha256 = $r.Plan.Sha256; messages = $(if ($Check) { 0 } else { $Messages }); bytes = $Bytes; quarantine = $Quarantine; folder = $folder
            operator = (Get-OperatorName); computer = [Environment]::MachineName; server = "$($script:AppState.Server)"; ews = $Connection.Uri.Authority
        })
        $former = $r.Copy
        # From here on the time of the plan is over for a beginning only
        $r.Copy = $new
        $request = New-CopyRequest -Name "$action $target" -Connection $Connection -Control $control -Check:$Check -With @{ Incident = $r.Folder; Plan = $r.Plan.Number; Number = $run; PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Quarantine = $Quarantine }
        $null = Start-Request -Request $request -Stamp $stamp -State @{ Copy = $new } -OnComplete {
            param($result, $state)
            Complete-CopyRun -Copy $state.Copy
        } -OnError {
            param($err, $state)
            Complete-CopyRun -Copy $state.Copy -Failure "$err"
        }
    } catch {
        $why = "$_"
        if ($new -and [object]::ReferenceEquals($r.Copy, $new)) { $new.Phase = 'Ended'; $new.Reason = $why; if ($former) { $new.Control.InFolder = $former.Control.InFolder; $new.Control.InList = $former.Control.InList } }
        if ($said) { try { Write-ShellLog -Action $action -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "Nothing was copied. $why"
    }
    $r.View = 'Plan'
    Show-Incident
}

function Start-CopyCheck {
    # Check unknown and Check copies: it only reads, so there is nothing to confirm
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Making -or -not $r.Copy -or $r.Delete -or (Test-CopyRunning)) { return }
    Show-SearchHint -Tab 'Incident'
    try { $connection = Get-SearchConnection; $quarantine = Get-SetQuarantine } catch { Show-SearchHint -Tab 'Incident' -Text "Nothing was checked. $_"; return }
    Start-PlanCopy -Connection $connection -Quarantine $quarantine -Check
}

function Stop-PlanCopy {
    # The message at hand is finished and proven, no other one is begun
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    $c = $script:App.Incident.Record.Copy
    if (-not $c -or $c.Phase -ne 'Running' -or $c.Control.Stop) { return }
    $c.Control.Reason = $Reason
    $c.Control.Stop = $true
    Show-Incident
}

function Complete-CopyRun {
    # The job has ended, in whatever way. Its outcomes are in the journal already
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Copy, [string]$Failure)
    $c = $Copy.Control
    $Copy.Phase = 'Ended'
    $Copy.Ended = -not $Failure -and [bool]$c.File
    $Copy.Reason = @($Failure, $(if ($c.Lost) { $c.Lost } elseif ($c.Stop) { $c.Reason }) | Where-Object { $_ }) -join '. '
    $here = [object]::ReferenceEquals($script:App.Incident.Record.Copy, $Copy)
    $fault = if ($here) { Get-RunFault }
    $changed = 0; foreach ($o in $c.Outcome.Values) { if ($o.changed) { $changed++ } }
    $view = Get-CopyState -Count (Get-CopyCount -Control $c) -Ended:$Copy.Ended -InFolder $c.InFolder -InList $c.InList
    $result = if ($Failure) { 'FAILED' } elseif (($c.Stop -or $c.Lost) -and $c.Ok -ne $c.Total) { 'STOPPED' } elseif ($view.Level -eq 'Working' -and -not $fault) { 'OK' } else { 'INCOMPLETE' }
    try { Write-ShellLog -Action $(if ($Copy.Checking) { 'Check copies' } else { 'Quarantine copy' }) -Target $Copy.Target -Result $result -Details "$($view.Text); in the quarantine folder $(if ($null -eq $c.InFolder) { 'not known' } else { $c.InFolder }), in the list $($c.InList); copies that differ $($c.Bad); with one header more $($c.Marked); changed since the search $changed$(if ($c.File) { "; $($c.File) SHA-256 $($c.Sha256)" })$(if ($Copy.Reason) { "; $($Copy.Reason)" })$(if ($fault) { "; not proven: $fault" })" }
    catch { $Copy.Note = "The outcome of the copy is not in the operator log. $_" }
    if (-not $here) { return }
    $Copy.Drawn = -1
    $Copy.NextDraw = [datetime]::MinValue
    Set-ShellReadStatus -Text "Incident: $($view.Text)" -Tab 'Incident'
    Show-Incident
}

function Update-PlanCopy {
    # Several times a second: the numbers at once, the tables at most every two seconds
    [CmdletBinding()]
    param()
    $c = $script:App.Incident.Record.Copy
    $d = $script:App.Incident.Record.Delete
    $b = $script:App.Incident.Record.Restore
    $e = $script:App.Incident.Record.Erase
    $choice = $script:App.Incident.Record.Choice
    if (Update-PageFault) { Show-Incident }
    if ($choice) { if ($choice.Changed) { Measure-RestoreChoice; Show-Incident } }
    elseif ($e -and ($e.Phase -eq 'Running' -or $e.Later)) { Show-Incident }
    elseif ($b -and ($b.Phase -eq 'Running' -or $b.Later)) { Show-Incident }
    elseif ($d) { if ($d.Phase -eq 'Running' -or $d.Later) { Show-Incident } }
    elseif ($c -and ($c.Phase -eq 'Running' -or $c.Later)) { Show-Incident }
    $at = $script:App.CloseAt
    if ($at -and (-not (Get-HeldRun) -or [datetime]::UtcNow -ge $at)) { $script:App.CloseNow = $true; $script:App.CloseAt = $null; $script:App.Window.Close() }
}

# --- What the page shows -----------------------------------------------------

function Get-CopyNumber {
    # Rows of the table beside the copies: Name, Value and RowLevel
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Fact, [Parameter(Mandatory)][string]$Sha256)
    $c = $Control
    $row = { param($Name, $Value, $Level) [PSCustomObject]@{ RowKey = $Name; Name = $Name; Value = "$Value"; RowLevel = "$Level" } }
    $warn = { param($n) if ($n) { 'Warning' } else { '' } }
    & $row 'Messages of the plan' $c.Total
    & $row 'Copied and checked' $c.Ok
    if ($c.Marked) { & $row 'With one header more' $c.Marked }
    & $row 'No proven copy' $c.Failed (& $warn $c.Failed)
    & $row 'Not known whether copied' $c.Unknown (& $warn $c.Unknown)
    & $row 'Moved or deleted since the search' $c.Gone (& $warn $c.Gone)
    & $row 'Not started' $c.NotStarted
    & $row 'Copies that differ, they stay' $c.Bad (& $warn $c.Bad)
    & $row 'Messages in the quarantine folder' $(if ($null -eq $c.InFolder) { 'not counted yet' } else { $c.InFolder }) $(if ($null -ne $c.InFolder -and $c.InFolder -ne $c.InList) { 'Warning' })
    & $row 'Copies in the list' ($c.Ok + $c.Bad)
    & $row 'Quarantine' $Fact.quarantine
    & $row 'Folder' (Get-CopyFolderName -Incident $Fact.incident -Plan $Fact.plan -Sha256 $Sha256)
    & $row 'File of the list' $(if ($c.File) { $c.File } else { 'written at the end of a run' })
}

function Show-PlanCopy {
    # The step Quarantine copy: the state, the buttons and both tables
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $c = $r.Copy
    $view = Get-CopyView
    $runs = $c.Phase -eq 'Running'
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $ui.LblDetail.Text = @(
        "Searched for: $($r.Plan.Fact.text)$(if ("$($r.Plan.Fact.condition.unit)") { ", only in $($r.Plan.Fact.condition.unit)" })."
        if ($runs) { "Now: $($c.Control.Now)" }
        if ($c.Control.Bad) { "$(Format-Count $c.Control.Bad copy) in the quarantine $(if ($c.Control.Bad -eq 1) { 'differs from its message and stays' } else { 'differ from their messages and stay' }) there: this program deletes nothing in the quarantine" }
        if ($c.Control.Marked) { "$(Format-Count $c.Control.Marked copy) of an invitation or an answer to one: Exchange has added a known header, all the rest is the same" }
        if (-not $runs) { Get-PageFault }
        if ($c.Reason) { "$($c.Reason)" }
        if ($r.Folder.Damage) { "It can only be looked at: $($r.Folder.Damage)" }
        if ($c.Note) { $c.Note }
        if ($r.Warning) { $r.Warning }
    ) -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    $may = -not $runs -and -not $r.Asking -and -not $r.Folder.Damage
    $ui.BtnStopCopy.Visibility = if ($runs) { 'Visible' } else { 'Collapsed' }
    $ui.BtnStopCopy.IsEnabled = $view.CanStop
    $ui.BtnCheckUnknown.Visibility = if ($may -and $view.CanCheck) { 'Visible' } else { 'Collapsed' }
    $ui.BtnCheckUnknown.Content = $view.CheckText
    $ui.BtnContinueCopy.Visibility = if ($may -and $view.CanContinue) { 'Visible' } else { 'Collapsed' }
    $ui.BtnContinueCopy.Content = $view.ContinueText
    $ui.BtnDelete.Visibility = if ($may -and $view.CanDelete) { 'Visible' } else { 'Collapsed' }
    $ui.BtnDelete.Content = $view.DeleteText
    $ui.BtnNew.Visibility = $ui.BtnBack.Visibility = if ($runs) { 'Collapsed' } else { 'Visible' }
    $ui.LblPlan.Text = "Copies of plan $($r.Plan.Number) of $($r.Plan.Fact.incident)"
    if ($c.Drawn -eq $c.Control.Changes -or [datetime]::UtcNow -lt $c.NextDraw) { return }
    # Not together with what has just been pressed or has just ended. A tick that was posted
    # meanwhile would follow at once, before the window has answered anybody
    if (-not $c.Later -and $c.Control.Total -gt $script:CopyAtOnce) {
        $c.Later = $true; $c.NextDraw = [datetime]::UtcNow.AddMilliseconds(400)
        # Until then the rows of another plan must not stand under the name of this one
        if ($script:App.Incident.CopiesOf -and $script:App.Incident.CopiesOf -cne $r.Plan.Sha256) {
            Set-GridTable -Grid $ui.GridCopies
            Set-GridTable -Grid $ui.GridNumbers
            $ui.LblPlanInfo.Text = ''
            $script:App.Incident.CopiesOf = ''
        }
        return
    }
    $c.Later = $false
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $changes = $c.Control.Changes
    # An incident that was just opened brings its table along
    $ready = $c.Control.Ready
    if (-not $ready -or $ready.Changes -ne $changes) {
        $answer = Get-CopyRow -Control $c.Control -Most $(if ($runs) { $script:CopyMostRunning } else { $script:CopyMostRows })
        $ready = @{ Total = $answer.Total; Count = $answer.Rows.Count; Rows = $answer.Rows }
    }
    # Drawing is what holds the window, and while thousands are copied the first rows stay the same
    $same = if ($runs -and $ready.Rows) { @(foreach ($x in $ready.Rows) { "$($x.No)|$($x.Outcome)|$($x.Bytes)|$($x.Sha256)|$($x.CopySha256)|$($x.Reason)" }) -join "`n" } else { '' }
    if (-not $same -or $same -cne $c.Same) {
        $table = $ready.Table
        if ($null -eq $table) { $table = ConvertTo-DataTable @($ready.Rows) }
        Set-GridTable -Grid $ui.GridCopies -Table $table
    }
    $c.Same = $same
    $ui.LblPlanInfo.Text = if ($ready.Total -gt $ready.Count) { "Only $($ready.Count) of $($ready.Total) are shown, the exported list has all" } else { '' }
    Set-GridTable -Grid $ui.GridNumbers -Table (ConvertTo-DataTable @(Get-CopyNumber -Control $c.Control -Fact $r.Plan.Fact -Sha256 $r.Plan.Sha256))
    $c.Drawn = $changes
    $script:App.Incident.CopiesOf = $r.Plan.Sha256
    if ($runs) { $c.NextDraw = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 20 * $watch.ElapsedMilliseconds)) }
}

function Export-PlanCopy {
    # The list of the copies: every message of the plan, whatever came of it
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    try {
        $path = Get-SavePath -DefaultName "$($r.Plan.Fact.incident)-plan-$($r.Plan.Number)-copies"
        if (-not $path) { return }
        $request = New-CopyExportRequest -PlanPath $r.Plan.Path -Sha256 $r.Plan.Sha256 -Outcome (Get-CopyOutcome -Control $r.Copy.Control) -State (Get-CopyView).Text -Path $path
        $null = Start-Request -Request $request -State @{ Path = $path } -OnComplete {
            param($result, $state)
            Set-ShellStatus "Exported $([int]@($result)[0]) rows to $($state.Path)"
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
        }
    } catch { Set-ShellStatus "Export error: $_" }
}

# --- Closing the window ------------------------------------------------------

function Get-HeldRun {
    # Copy, Delete, Restore or Erase: what runs and must not be cut off in the middle
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Copy -and $r.Copy.Phase -eq 'Running') { 'Copy' } elseif ($r.Delete -and $r.Delete.Phase -eq 'Running' -and $r.Delete.Kind -ne 'Verifying') { 'Delete' } elseif ($r.Restore -and $r.Restore.Phase -eq 'Running') { 'Restore' } elseif ($r.Erase -and $r.Erase.Phase -eq 'Running') { 'Erase' }
}

function Test-CopyHold {
    <#
    .SYNOPSIS
        Whether the window has to stay open for now because messages are being copied, deleted, restored or erased.
        Then the operator is asked, and the window closes by itself after the batch at hand. A
        check of the mailboxes only reads: it does not hold the window.
    #>
    [CmdletBinding()]
    param()
    if ($script:App.CloseNow -or -not (Test-CopyRunning)) { return $false }
    # Only a question so far: nothing to finish
    if (-not (Get-HeldRun)) { return $false }
    if (-not $script:App.CloseAt -and -not $script:App.CloseAsked) {
        $script:App.CloseAsked = $true
        # A window cannot ask while it is closing
        [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action] { Request-CopyClose })
    }
    $true
}

function Request-CopyClose {
    [CmdletBinding()]
    param()
    try {
        # It may have ended before the question came up
        $what = Get-HeldRun
        $c = $script:App.Incident.Record[$(if ($what) { $what } else { 'Copy' })]
        $yes = -not $what -or (Show-Question -Question ([PSCustomObject]@{
            Title = $(switch ($what) { 'Delete' { 'Messages are being deleted' } 'Restore' { 'Messages are being restored' } 'Erase' { 'Messages are being erased' } default { 'Messages are being copied' } })
            Heading = "$(switch ($what) { 'Delete' { 'Deleted' } 'Restore' { 'Restored' } 'Erase' { 'Erased' } default { 'Copied and checked' } }) $($c.Control.Ok) of $(if ($what -in 'Restore', 'Erase') { $c.Control.Chosen.Count } else { $c.Control.Total }). Close the window?"; Rows = @()
            Note = if ($what -eq 'Delete') { "The batch at hand is finished first, for up to $script:CopyCloseSec seconds. The rest can be continued after the next start, and the mailboxes are checked again then." } elseif ($what -in 'Restore', 'Erase') { "The batch at hand is finished first, for up to $script:CopyCloseSec seconds. The rest can be continued after the next start." } else { "The copy of the message at hand is finished first, for up to $script:CopyCloseSec seconds. The rest can be continued after the next start. The messages stay in the mailboxes." }
            Yes = 'Finish the current batch and stop'; No = 'Keep running'
        }))
    } finally { $script:App.CloseAsked = $false }
    if (-not $yes) { return }
    Stop-PlanCopy -Reason 'the window was closed'
    Stop-PlanDeletion -Reason 'the window was closed'
    Stop-PlanRestore -Reason 'the window was closed'
    Stop-PlanErase -Reason 'the window was closed'
    $script:App.CloseAt = [datetime]::UtcNow.AddSeconds($script:CopyCloseSec)
}
