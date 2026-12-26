<#
.SYNOPSIS
    The bar at the bottom of the tab Incident: Restore, Erase for good, Save report and Close incident.
.DESCRIPTION
    docs/design.md, sections 3 and 9. The report is made by a job from the folder of the incident,
    not from what the window shows (lib/Report.ps1). Closing writes one entry into the journal and
    asks for a reason; it deletes nothing and moves nothing.
#>

function Get-EndReason {
    # Why the button Restore, Erase for good, Save report or Close incident is off, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Restore', 'Erase', 'Report', 'Close')][string]$Of)
    $r = $script:App.Incident.Record
    $s = $script:App.Search.Incident
    if (-not $r.Folder) { return 'There is no incident yet' }
    if ($s.Phase -eq 'Running' -or $r.Making -or (Test-CopyRunning)) { return 'Something is still running' }
    if ($r.Choice) { return 'Messages are being chosen' }
    if ($Of -eq 'Report') { return }
    if ($r.Folder.Damage) { return 'This incident can only be looked at' }
    if ($Of -eq 'Restore') {
        if (-not $r.Delete -or -not $r.Delete.Control.Ok) { return 'Nothing was deleted by this incident' }
        if ($r.Fault.Plan) { return ConvertTo-Sentence $r.Fault.Broken }
        if (-not (Get-RestoreOpen)) { return "No deleted message is left that could be put back$(if ($r.Erase) { ": the others were erased for good, their copies are in $($r.Plan.Fact.quarantine)" })" }
        return
    }
    if ($Of -eq 'Erase') {
        if (-not $r.Delete -or -not $r.Delete.Control.Ok) { return 'Nothing was deleted by this incident' }
        $why = Get-EraseBar
        if ($why) { return ConvertTo-Sentence $why }
        if (-not (Get-EraseOpen)) { $held = Get-HeldText -Held (Get-PageHeld); return $(if ($held) { $held } else { 'No deleted message is left that could be erased' }) }
        return
    }
    if (-not $r.Copy) { return 'Nothing was copied or deleted: the incident can be taken off the list' }
    if ($r.Closed) { return 'It is closed already' }
    if ((Get-IncidentEnd).State -in @('Done', 'Restored') + $script:EraseDone) { return 'It is finished already' }
}

function Get-RestoreOpen {
    # How many deleted messages can still be put back
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $n = Get-RestoreStay
    if ($r.Restore) {
        foreach ($no in $r.Restore.Control.Chosen.Keys) {
            if ("$($r.Restore.Control.Outcome[$no].outcome)" -cin '', 'NOT STARTED', 'FAILED' -and (-not $r.Erase -or "$($r.Erase.Control.Outcome[$no].outcome)" -cin '', 'NOT STARTED', 'FAILED')) { $n++ }
        }
    }
    $n
}

function Get-EraseOpen {
    # How many deleted messages can be erased now: without those in mailboxes that are left out
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $n = 0
    foreach ($o in (Get-CopyOutcome -Control $r.Delete.Control).Values) {
        if ($o.outcome -cne 'OK') { continue }
        $open = $true
        foreach ($x in $r.Restore, $r.Erase) { if ($x -and "$($x.Control.Outcome[[int]$o.no].outcome)" -cnotin '', 'NOT STARTED', 'FAILED') { $open = $false } }
        if ($open) { $n++ }
    }
    foreach ($h in (Get-PageHeld).Values) { $n -= $h.Messages }
    $n
}

function Get-IncidentEnd {
    # State and Text of what the page shows, whatever step it is at
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if ($r.Erase -and $r.Turn -ceq 'Erase') { Get-EraseView } elseif ($r.Restore) { Get-RestoreView } elseif ($r.Delete) { Get-DeleteView } else { Get-CopyView }
}

function Show-IncidentEnd {
    # The four buttons and the line beside them
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    foreach ($x in @('BtnRestore', 'Restore'), @('BtnErase', 'Erase'), @('BtnReport', 'Report'), @('BtnCloseIncident', 'Close')) {
        $why = Get-EndReason -Of $x[1]
        $ui[$x[0]].IsEnabled = -not $why
        $ui[$x[0]].ToolTip = if ($why) { $why } else { switch ($x[1]) {
            'Restore' { 'Put deleted messages back into the folders they were in. First they are chosen, then the number has to be typed' }
            'Erase' { 'Take deleted messages out of Recoverable Items for good. It cannot be undone. First they are chosen, then the number has to be typed' }
            'Report' { 'One page and one CSV from the journal of the incident. They have no content of a message' }
            'Close' { 'End an incident that cannot become green: a reason has to be typed. Nothing is deleted' }
        } }
    }
    $ui.LblEnd.Text = if ($r.Closed) { 'The incident is closed. A restore opens it again' } elseif ($r.Delete -and $r.Delete.Control.Ok -and -not $r.Restore -and -not $r.Erase) { 'Deleted messages are in Recoverable Items of their mailboxes until the retention time is over, their copies in the quarantine.' } else { '' }
}

# --- Save report -------------------------------------------------------------

function Save-ShownReport {
    [CmdletBinding()]
    param()
    if (Get-EndReason -Of Report) { return }
    $r = $script:App.Incident.Record
    try {
        $path = Get-SavePath -DefaultName "$($r.Folder.Number)-report" -Filter 'Web page (*.html)|*.html'
        if (-not $path) { return }
        Set-ShellStatus "Writing the report of $($r.Folder.Number)"
        $null = Start-Request -Request (New-ReportRequest -Path $r.Folder.Path -File $path) -OnComplete {
            param($result)
            $a = @($result)[0]
            Set-ShellStatus "The report is in $($a.Html), its table in $(Split-Path $a.Csv -Leaf)"
        } -OnError {
            param($err)
            Set-ShellStatus "$err"
            Show-SearchHint -Tab 'Incident' -Text "$err"
        }
    } catch { Set-ShellStatus "The report was not written: $_" }
}

# --- Close incident ----------------------------------------------------------

function Get-OpenNow {
    # What is open in the incident on the page, for its journal
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $of = @{ Copy = (Get-CopyCount -Control $r.Copy.Control); Held = (Get-HeldCount -Counts $r.Plan.Fact.counts); Unusable = "$($r.Fault.Broken -replace ':.*')" }
    if ($r.Delete) { $of.Delete = Get-DeleteCount -Control $r.Delete.Control; $of.Verify = $r.Delete.Verify.Count }
    if ($r.Restore) { $of.Restore = Get-RestoreCount -Control $r.Restore.Control }
    if ($r.Erase) { $of.Erase = Get-EraseNow }
    Get-CloseOpen @of
}

function Get-CloseBar {
    # Why it cannot be closed now, or nothing: Get-CloseReason with what the page knows
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    $never = if ($r.Delete) { Get-NeverLooked -Control $r.Delete.Control } else { Get-NeverLooked -Control $r.Copy.Control }
    $wait = Get-RestoreWait -Restore $r.Restore.Control -Erase $r.Erase.Control
    $never += $wait.Restore + $wait.Erase
    # Nobody can look for them without the plan. The closing names their number
    if ($r.Fault.Plan) { $never = 0 }
    Get-CloseReason -State (Get-IncidentEnd).State -Running:(Test-CopyRunning) -Unlooked $never -Damage $r.Folder.Damage
}

function Request-IncidentClose {
    # Ask for the reason, then close
    [CmdletBinding()]
    param()
    if (Get-EndReason -Of Close) { return }
    Show-SearchHint -Tab 'Incident'
    $r = $script:App.Incident.Record
    $why = Get-CloseBar
    if ($why) { Show-SearchHint -Tab 'Incident' -Text "The incident was not closed: $why"; return }
    $open = Get-CloseText -Open (Get-OpenNow)
    $asking = @{ Close = $true }
    $r.Asking = $asking
    try {
        $yes = Show-Question -Question ([PSCustomObject]@{
            Title = 'Close incident'; Heading = "Close $($r.Folder.Number) as it is?"; Yes = 'Close incident'; No = 'Cancel'
            Rows = @(
                [PSCustomObject]@{ Name = 'State'; Text = (Get-IncidentEnd).Text; Level = '' }
                [PSCustomObject]@{ Name = 'Open'; Text = $open; Level = $(if ($open -ceq 'nothing was open') { '' } else { 'Warning' }) }
                [PSCustomObject]@{ Name = 'Afterwards'; Text = 'It is grey and never green, and it is not in the list of the unfinished ones. This plan copies and deletes nothing any more'; Level = '' }
            )
            Note = 'Closing deletes nothing and moves nothing. Your name, the time, the reason and what is open now are written into the journal and the report.'
            Reason = $true
        })
        $text = "$($script:App.Answered)".Trim()
    } catch { $yes = $false; Write-AsyncLog ERROR "$_" }
    finally { if ([object]::ReferenceEquals($r.Asking, $asking)) { $r.Asking = $null } }
    if ($yes -is [bool] -and $yes -and [object]::ReferenceEquals($script:App.Incident.Record, $r)) { Complete-IncidentClose -Reason $text } else { Show-Incident }
}

function Complete-IncidentClose {
    # Both logs, then the page. Nothing else happens
    [CmdletBinding()]
    param([string]$Reason)
    $r = $script:App.Incident.Record
    $said = ''
    try {
        $why = Test-CloseText -Text $Reason
        if (-not $why) { $why = Get-CloseBar }
        if ($why) { throw $why }
        $view = Get-IncidentEnd
        $open = Get-OpenNow
        Write-ShellLog -Action 'Close incident' -Target $r.Folder.Number -Result STARTED -Details "Reason: $Reason; $($view.Text)"
        $said = $r.Folder.Number
        $with = @{ plan = $r.Plan.Number; reason = $Reason; operator = (Get-OperatorName); computer = [Environment]::MachineName; state = $view.State; text = $view.Text; open = $open }
        $null = Add-IncidentEntry -Incident $r.Folder -Type CONCLUDED -With $with
        $r.Closed = [PSCustomObject]($with + @{ at = (Format-UtcTime ([datetime]::UtcNow)) })
        $state = Get-ClosedState -Entry $r.Closed
        $null = Write-WindowsEvent -Kind CLOSED -Text "$($r.Folder.Number) plan $($r.Plan.Number). $($state.Text). Reason: $Reason"
        Set-ShellReadStatus -Text "Incident: $($state.Text)" -Tab 'Incident'
        Write-ShellLog -Action 'Close incident' -Target $r.Folder.Number -Result OK -Details $state.Text
    } catch {
        $why = "$_"
        if ($said -and -not $r.Closed) { try { Write-ShellLog -Action 'Close incident' -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "$(if ($r.Closed) { 'The incident is closed, but not all logs say so' } else { 'The incident was not closed' }). $why"
    }
    Show-Incident
}

function Show-ClosedIncident {
    # Over what the step itself says: grey, and nothing to press but what only looks
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $view = Get-ClosedState -Entry $r.Closed
    # As the list and the report say it
    $ui.StateBar.Tag = if ($r.Fault.Broken) { 'Warning' } else { $view.Level }
    $ui.LblState.Text = "$($view.Text)$(if ($r.Fault.Broken) { ". Not proven any more, $($r.Fault.Broken -replace ':.*')" })"
    $ui.LblDetail.Text = @(Get-ClosedDetail -Entry $r.Closed; "The copies are in $($r.Plan.Fact.quarantine)"; Get-PageFault) -join "`n"
    foreach ($name in 'BtnContinueCopy', 'BtnCheckUnknown', 'BtnDelete', 'BtnContinueDelete', 'BtnCheckDeleted', 'BtnVerify', 'BtnShowSimilar', 'BtnCheckRestored', 'BtnContinueRestore', 'BtnCheckErased', 'BtnContinueErase') { $ui[$name].Visibility = 'Collapsed' }
}
