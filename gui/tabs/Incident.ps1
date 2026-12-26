<#
.SYNOPSIS
    Incident tab: find a message in all mailboxes, show to whom it was delivered, make a plan
    (gui/Plan.ps1), copy its messages to the quarantine (gui/Copy.ps1), delete them and check all
    mailboxes again (gui/Delete.ps1), put them back (gui/Restore.ps1), save the report and close the
    incident (gui/Report.ps1).
.DESCRIPTION
    Message tracking and the search run at the same time and do not wait for each other. What
    tracking brings only changes the order in which mailboxes are read.
#>

# Rows a table shows at most, and how old the list of mailboxes may be
$script:IncidentMostRows = 1000
$script:MailboxListMinutes = 30
$script:IncidentChoice = [ordered]@{ 'With the message' = 'Found'; 'Could not be checked' = 'NotChecked'; 'Similar messages' = 'Similar'; 'All mailboxes' = 'All' }

function Initialize-IncidentTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Incident.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Incident = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    $ui = $script:App.Ui.Incident
    if (-not $script:App.Search) { $script:App.Search = @{} }
    $script:App.Search.Incident = New-TabSearch -Tab 'Incident'
    $script:App.Incident = @{
        # The mailboxes to search: State (None, Reading, Read, Failed), Answer, Unit, At, Server, Error
        List = @{ State = 'None'; Answer = $null; Unit = ''; At = $null; Server = ''; Error = ''; Job = $null }
        Tracking = New-IncidentTracking
        Filling = $false
        # gui/Plan.ps1: the folder and the plan, the incidents left unfinished, the one that is being opened
        Record = New-IncidentRecord; Unfinished = $null; Opening = $null; Quarantine = $null
        # SHA-256 of the plan whose copies, deletion, restore and erasing the tables show
        CopiesOf = ''; DeletedOf = ''; RestoredOf = ''; ErasedOf = ''
    }
    foreach ($text in $script:IncidentChoice.Keys) { [void]$ui.CmbShow.Items.Add($text) }
    $ui.CmbShow.SelectedItem = 'With the message'
    $ui.CmbShow.Add_SelectionChanged({ if (-not $script:App.Incident.Filling) { Show-IncidentMailbox } })
    $ui.BtnSearch.Add_Click({ Start-Incident })
    $ui.BtnSimilar.Add_Click({ Set-IncidentSimilar })
    $ui.BtnList.Add_Click({ Update-MailboxList })
    $ui.TxtUnit.Add_TextChanged({ Show-IncidentScope })
    $ui.BtnStop.Add_Click({ Stop-Incident })
    $ui.BtnContinue.Add_Click({ Resume-Incident })
    $ui.BtnShowSimilar.Add_Click({ $script:App.Incident.Record.View = 'Search'; $script:App.Ui.Incident.CmbShow.SelectedItem = 'Similar messages'; Show-Incident; Show-IncidentMailbox })
    $ui.BtnNew.Add_Click({ Clear-Incident; Set-ShellReadStatus -Text 'Incident: Not searched yet' -Tab 'Incident' })
    $ui.BtnExport.Add_Click({ Export-IncidentMailbox })
    $ui.BtnPlan.Add_Click({ Start-IncidentPlan })
    $ui.BtnNewPlan.Add_Click({ Start-IncidentPlan -Exclude @(Get-PlanLeftOut) })
    $ui.BtnSearchAgain.Add_Click({ Start-Incident })
    $ui.BtnShowPlan.Add_Click({ Show-PlanView })
    $ui.BtnBack.Add_Click({ $script:App.Incident.Record.View = 'Search'; if ($script:App.Incident.Record.Behind) { Show-IncidentTables } else { Show-Incident } })
    $ui.BtnCopy.Add_Click({ Request-PlanCopy })
    $ui.BtnContinueCopy.Add_Click({ Request-PlanCopy })
    $ui.BtnCheckUnknown.Add_Click({ Start-CopyCheck })
    $ui.BtnStopCopy.Add_Click({ Stop-PlanCopy })
    $ui.BtnDelete.Add_Click({ Request-PlanDeletion })
    $ui.BtnContinueDelete.Add_Click({ Request-PlanDeletion })
    $ui.BtnCheckDeleted.Add_Click({ Start-DeleteCheck })
    $ui.BtnStopDelete.Add_Click({ Stop-PlanDeletion })
    $ui.BtnVerify.Add_Click({ Start-PlanVerify -Rest:($script:App.Ui.Incident.BtnVerify.Content -eq 'Retry unchecked') })
    $ui.BtnSwitch.Add_Click({ Switch-DeleteTable })
    $ui.BtnRestore.Add_Click({ Open-RestoreChoice })
    $ui.BtnContinueRestore.Add_Click({ Open-RestoreChoice })
    $ui.BtnRestoreChosen.Add_Click({ Request-PlanRestore })
    $ui.BtnTickAll.Add_Click({ Set-RestoreChoice })
    $ui.BtnRestoreCancel.Add_Click({ Close-RestoreChoice })
    $ui.BtnCheckRestored.Add_Click({ Start-RestoreCheck })
    $ui.BtnStopRestore.Add_Click({ Stop-PlanRestore })
    $ui.BtnErase.Add_Click({ Open-EraseChoice })
    $ui.BtnContinueErase.Add_Click({ Open-EraseChoice })
    $ui.BtnEraseChosen.Add_Click({ Request-PlanErase })
    $ui.BtnCheckErased.Add_Click({ Start-EraseCheck })
    $ui.BtnDetail.Add_Click({ $script:App.Incident.AllDetail = -not $script:App.Incident.AllDetail; Show-Incident })
    $ui.BtnStopErase.Add_Click({ Stop-PlanErase })
    $ui.BtnReport.Add_Click({ Save-ShownReport })
    $ui.BtnCloseIncident.Add_Click({ Request-IncidentClose })
    $ui.ChkFinished.Add_Click({ Update-UnfinishedList })
    $script:App.HoldClose = { Test-CopyHold }
    $ui.BtnExportPlan.Add_Click({ Export-IncidentPlan })
    $ui.BtnOpen.Add_Click({ Open-ChosenIncident })
    $ui.GridUnfinished.Add_MouseDoubleClick({ Open-ChosenIncident })
    $ui.BtnTakeOff.Add_Click({ Remove-ChosenIncident })
    Add-ProblemMark -Button $ui.MarkUnfinished -Tab 'Incident' -Table 'Not finished'
    $ui.BtnAskAgain.Add_Click({ Restart-IncidentTracking })
    $ui.BtnExportDelivered.Add_Click({ Export-IncidentDelivery })
    Add-ProblemMark -Button $ui.MarkMailboxes -Tab 'Incident' -Table 'Mailboxes'
    Add-ProblemMark -Button $ui.MarkDelivered -Tab 'Incident' -Table 'Delivered to'
    $ui.LblZone.Text = Get-ZoneText
    Show-IncidentScope
    Show-Incident
    Show-IncidentTables
    Add-ShellTab -Title 'Incident' -Root $root -Actions @{
        Connected = { Update-MailboxList }
        Clear     = { Reset-IncidentServer }
        Refresh   = { Update-MailboxList; if ($script:App.Search.Incident.Phase -eq 'Draft') { Update-UnfinishedList } }
        Export    = { if ($script:App.Incident.Record.View -eq 'Plan') { Export-IncidentPlan } else { Export-IncidentMailbox } }
        Find      = { [void]$script:App.Ui.Incident.TxtMessageId.Focus() }
        Shown     = { Show-IncidentScope }
        Tick      = { Update-IncidentProgress }
        Closing   = { Stop-Incident -Reason 'the window was closed'; Close-IncidentRecord -Reason 'the window was closed' }
    }
    Update-UnfinishedList
}

function New-IncidentTracking {
    # Phase, Control and Ask of the list of deliveries; Rows for its table. Target: it was asked for
    # apart from a search and has its own outcome in the operator log
    [CmdletBinding()]
    param()
    @{ Phase = 'Draft'; Job = $null; Control = $null; Ask = $null; Done = 0; Rows = @(); Failed = ''; ServersError = ''; Target = '' }
}

# --- Which mailboxes ---------------------------------------------------------

function Update-MailboxList {
    [CmdletBinding()]
    param()
    $list = $script:App.Incident.List
    if ($script:App.Search.Incident.Phase -eq 'Running') { return }
    if (-not $script:AppState.Connected) { Show-IncidentScope; return }
    $unit = "$($script:App.Ui.Incident.TxtUnit.Text)".Trim()
    if ($list.Job) { $null = Stop-AsyncJob -Job $list.Job }
    $new = @{ State = 'Reading'; Answer = $null; Unit = $unit; At = $null; Server = $script:AppState.Server; Error = ''; Job = $null }
    $script:App.Incident.List = $new
    try {
        $new.Job = Start-Request -Request (New-MailboxListRequest -Unit $unit) -OnComplete {
            param($result)
            Set-MailboxListAnswer -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err)
            Set-MailboxListAnswer -Failure "$err"
        }
    } catch { Set-MailboxListAnswer -Failure "$_" }
    Show-IncidentScope
}

function Set-MailboxListAnswer {
    [CmdletBinding()]
    param($Answer, [string]$Failure)
    $list = $script:App.Incident.List
    $list.Job = $null
    $list.At = Get-Date
    if (-not $Failure -and -not $Answer) { $Failure = 'the server gave no answer' }
    if ($Failure) { $list.State = 'Failed'; $list.Error = $Failure }
    else { $list.State = 'Read'; $list.Answer = $Answer }
    $told = @(
        if ($Failure) { New-Problem -Kind Failed -Text $Failure }
        else { foreach ($w in $Answer.Warnings) { New-Problem -Kind Warning -Text $w } }
    )
    Set-ShellProblem -Tab 'Incident' -Table 'List of mailboxes' -State @{ Problems = $told }
    Show-IncidentScope
}

function Get-IncidentScope {
    <#
    .SYNOPSIS
        The mailboxes a search would cover now: Rows, Text, Level, Ok, Doubt. Not Ok means that
        it cannot start, and Text says why.
    #>
    [CmdletBinding()]
    param()
    $list = $script:App.Incident.List
    $r = [PSCustomObject]@{ Rows = @(); Text = ''; Level = ''; Ok = $false; Doubt = '' }
    $unit = "$($script:App.Ui.Incident.TxtUnit.Text)".Trim()
    if (-not $script:AppState.Connected) { $r.Text = 'Connect to a server: the list of mailboxes comes from it'; return $r }
    switch ($list.State) {
        'None' { $r.Text = 'The list of mailboxes was not read yet'; return $r }
        'Reading' { $r.Text = "Reading the list of mailboxes from $($list.Server)"; $r.Level = 'Working'; return $r }
        'Failed' { $r.Text = "The list of mailboxes was not read, so nothing can be searched: $($list.Error)"; $r.Level = 'Error'; return $r }
    }
    if ($unit -ne $list.Unit) { $r.Text = 'The unit was changed. Press Read list'; $r.Level = 'Warning'; return $r }
    $some = Select-SearchMailbox -List $list.Answer -Quarantine "$((Get-AppSettings).QuarantineMailbox)"
    $r.Rows = $some.Rows
    $r.Text = "$(Format-Count $some.Rows.Count mailbox) $(if ($unit) { "of the unit $unit" } else { 'of the whole organization' }), listed by $($list.Server) at $($list.At.ToString('HH:mm:ss')).$(if ($some.Left) { " The quarantine $($some.Left) is left out." }) System and public folder mailboxes are not in the list."
    if ($some.Rows.Count -eq 0) { $r.Level = 'Warning'; return $r }
    if ($list.Answer.Warnings) { $r.Doubt = "The list of mailboxes may not be complete: $($list.Answer.Warnings[0])"; $r.Text += " $($r.Doubt)"; $r.Level = 'Warning' }
    $r.Ok = $true
    $r
}

function Show-IncidentScope {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $scope = Get-IncidentScope
    $ui.LblScope.Text = $scope.Text
    $ui.LblScope.Tag = $scope.Level
    $ui.BtnList.IsEnabled = $script:AppState.Connected -and $script:App.Search.Incident.Phase -ne 'Running'
}

# --- The search --------------------------------------------------------------

function Start-Incident {
    [CmdletBinding()]
    param()
    if ($script:App.Search.Incident.Phase -eq 'Running' -or $script:App.Incident.Record.Making -or (Test-CopyRunning)) { return }
    try {
        $condition = Get-TabCondition -Tab 'Incident'
        $connection = Get-SearchConnection
        $scope = Get-IncidentScope
        if (-not $scope.Ok) { throw $scope.Text }
        $list = $script:App.Incident.List
        if ($list.At -lt (Get-Date).AddMinutes(-$script:MailboxListMinutes)) {
            $at = $list.At
            Update-MailboxList
            throw "The list of mailboxes was from $($at.ToString('HH:mm:ss')) and is being read again. Look at the number of mailboxes, then press Search"
        }
    } catch { Show-SearchHint -Tab 'Incident' -Text "$_"; return }
    $target = "$(if ($list.Unit) { $list.Unit } else { 'Whole organization' }), $(Format-Count $scope.Rows.Count mailbox)"
    try { $runs = Start-TabSearch -Tab 'Incident' -Condition $condition -Connection $connection -Mailbox $scope.Rows -Target $target -Where "$(Format-Count $scope.Rows.Count mailbox) $(if ($list.Unit) { "of the unit $($list.Unit)" } else { 'of the whole organization' })." -Doubt $scope.Doubt -Unit $list.Unit -Map $list.Answer.Map }
    catch { Show-SearchHint -Tab 'Incident' -Text "Not searched. $_"; return }
    if (-not $runs) { return }
    $script:App.Incident.Filling = $true
    try { $script:App.Ui.Incident.CmbShow.SelectedItem = 'With the message' } finally { $script:App.Incident.Filling = $false }
    Start-IncidentTracking -Condition $condition
    Show-Incident
    Show-IncidentTables
}

function Start-IncidentTracking {
    # Ask every server at the same time as the search. What goes wrong here does not stop it.
    # Again: for the same message, what is known of its deliveries stays
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Condition, [string]$Target, [switch]$Again)
    # Each of its threads has a session, and an account has 18
    Stop-IncidentTracking -Reason 'asked again'
    $former = if ($Again) { $script:App.Incident.Tracking.Control }
    $t = $script:App.Incident.Tracking = New-IncidentTracking
    $t.Target = $Target
    $t.Ask = Get-TrackingAsk -Condition $Condition
    # Without the list only the connected server is known
    $t.ServersError = "$($script:AppState.ServersError)"
    $servers = @($script:AppState.Servers)
    if ($servers.Count -eq 0) { $servers = @($script:AppState.Server) }
    $t.Control = New-TrackingControl -Server $servers -Former $former
    if ($former) { $t.Rows = @(Merge-TrackingRow -Control $t.Control) }
    if ($t.Ask.Why) { $t.Phase = 'Ended'; Set-ShellProblem -Tab 'Incident' -Table 'Delivered to' -State @{ Problems = @() }; return }
    $t.Phase = 'Running'
    try {
        $t.Job = Start-Request -Request (New-TrackingRequest -Control $t.Control -Ask $t.Ask) -OnComplete {
            Complete-IncidentTracking
        } -OnError {
            param($err)
            Complete-IncidentTracking -Failure "$err"
        }
    } catch { Complete-IncidentTracking -Failure "$_" }
}

function Complete-IncidentTracking {
    [CmdletBinding()]
    param([string]$Failure, [switch]$Stopped)
    $t = $script:App.Incident.Tracking
    if ($t.Phase -ne 'Running') { return }
    $t.Phase = 'Ended'
    $t.Job = $null
    $t.Failed = $Failure
    Update-IncidentTracking
    Set-ShellProblem -Tab 'Incident' -Table 'Delivered to' -State @{ Problems = @(
        if ($Failure) { New-Problem -Kind Incomplete -Text $Failure }
        Get-TrackingProblem -Control $t.Control -ServersError $t.ServersError
    ) }
    if ($t.Target) {
        $view = Get-TrackingView -Phase Ended -Control $t.Control -Ask $t.Ask -ServersError $t.ServersError -Failed $Failure
        try { Write-ShellLog -Action 'Message tracking' -Target $t.Target -Result $(if ($Stopped) { 'STOPPED' } elseif ($Failure) { 'FAILED' } elseif ($view.Incomplete) { 'INCOMPLETE' } else { 'OK' }) -Details "$($view.Text); $($t.Rows.Count) deliveries" }
        catch { Show-SearchHint -Tab 'Incident' -Text "The outcome of the message tracking is not in the operator log. $_" }
    }
    Show-IncidentDelivery
}

function Stop-IncidentTracking {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reason)
    $t = $script:App.Incident.Tracking
    if ($t.Phase -ne 'Running') { return }
    Stop-SearchControl -Control $t.Control
    if ($t.Job) { $null = Stop-AsyncJob -Job $t.Job }
    Complete-IncidentTracking -Failure $Reason -Stopped
}

function Restart-IncidentTracking {
    # Only the servers again: all mailboxes may have been read already
    [CmdletBinding()]
    param()
    $s = $script:App.Search.Incident
    if ($s.Phase -eq 'Draft' -or $script:App.Incident.Tracking.Phase -ne 'Ended') { return }
    if (-not $script:AppState.Connected) { Show-SearchHint -Tab 'Incident' -Text 'Connect to a server first'; return }
    try { Write-ShellLog -Action 'Message tracking' -Target $s.Target -Result STARTED -Details "$(Format-SearchCondition $s.Condition); all servers again" }
    catch { Show-SearchHint -Tab 'Incident' -Text "Not asked. $_"; return }
    Start-IncidentTracking -Condition $s.Condition -Target $s.Target -Again
    Show-IncidentDelivery
}

function Update-IncidentTracking {
    # Servers have answered: the mailboxes they name are searched first
    [CmdletBinding()]
    param()
    $t = $script:App.Incident.Tracking
    if (-not $t.Control -or $t.Done -eq $t.Control.Done) { return }
    $t.Done = $t.Control.Done
    $t.Rows = @(Merge-TrackingRow -Control $t.Control)
    Set-IncidentFirst
}

function Set-IncidentFirst {
    [CmdletBinding()]
    param()
    $s = $script:App.Search.Incident
    if ($s.Phase -eq 'Running') { Set-SearchFirst -Control $s.Control -Address @(foreach ($r in $script:App.Incident.Tracking.Rows) { $s.Map[$r.Recipient] }) }
}

function Stop-Incident {
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    # The search first: its outcome goes into the operator log, whatever happens to the rest
    $runs = $script:App.Search.Incident.Phase -eq 'Running'
    Stop-TabSearch -Tab 'Incident' -Reason $Reason
    Stop-IncidentTracking -Reason $Reason
    if ($runs) { Show-IncidentTables }
}

function Resume-Incident {
    # Continue and Retry unchecked. Servers that have not answered for the deliveries are asked again too
    [CmdletBinding()]
    param()
    $s = $script:App.Search.Incident
    if ($script:App.Incident.Record.Making -or (Test-CopyRunning)) { return }
    if ($script:AppState.Connected -and $s.Server -ne $script:AppState.Server) { Show-SearchHint -Tab 'Incident' -Text "This search was made on $($s.Server), and the window is connected to $($script:AppState.Server). Press Search for a new one"; return }
    if (-not (Resume-TabSearch -Tab 'Incident')) { return }
    # Opened from its folder: the servers were not asked in this window
    if ($script:App.Incident.Tracking.Phase -eq 'Draft') { Start-IncidentTracking -Condition $script:App.Search.Incident.Condition }
    $t = $script:App.Incident.Tracking
    # What still runs goes on for the same message
    if ($t.Phase -ne 'Running' -and -not $t.Ask.Why -and ($t.Failed -or $t.ServersError -or @(Get-TrackingServer -Control $t.Control | Where-Object { $_.State -ne 'Read' }).Count)) { Start-IncidentTracking -Condition $script:App.Search.Incident.Condition -Again }
    Set-IncidentFirst
    Show-IncidentTables
}

function Clear-Incident {
    # New search. KeepList: the incidents of this computer were read already, and nothing was added to them since
    [CmdletBinding()]
    param([switch]$KeepList)
    if (Test-CopyRunning) { return }
    Stop-Incident
    Close-IncidentRecord
    Clear-TabSearch -Tab 'Incident'
    $script:App.Incident.Tracking = New-IncidentTracking
    Set-ShellProblem -Tab 'Incident' -Table 'Delivered to' -State @{ Problems = @() }
    Show-Incident
    Show-IncidentTables
    Show-IncidentScope
    if (-not $KeepList) { Update-UnfinishedList }
}

function Reset-IncidentServer {
    # Connect or Disconnect: the list of mailboxes belongs to the earlier server
    [CmdletBinding()]
    param()
    $server = $script:AppState.Server
    $list = $script:App.Incident.List
    if ($list.Job) { $null = Stop-AsyncJob -Job $list.Job }
    $s = $script:App.Search.Incident
    $why = if ($server) { "the window has connected to $server" } else { 'disconnected' }
    Stop-Incident -Reason $why
    Stop-IncidentPlan -Reason $why
    # The message at hand is finished: it needs EWS only
    Stop-PlanCopy -Reason $why
    Stop-PlanDeletion -Reason $why
    Stop-PlanRestore -Reason $why
    Stop-PlanErase -Reason $why
    $script:App.Incident.List = @{ State = 'None'; Answer = $null; Unit = ''; At = $null; Server = ''; Error = ''; Job = $null }
    if ($server -and $s.Server -ne $server -and (Get-OpenPlan)) {
        # The plan stays on the page and says why it cannot be used
        $null = Test-IncidentPlan
        $script:App.Incident.Record.View = 'Plan'
        Show-IncidentTables
    }
    # Reading dozens of incidents takes seconds, and beside the first jobs of a connection it holds up the window
    elseif ($server -and $s.Server -ne $server) { Clear-Incident -KeepList:($s.Phase -ceq 'Draft' -and -not $script:App.Incident.Record.Folder) } else { Set-TabSearchServer -Tab 'Incident'; Show-IncidentTables }
    Show-IncidentScope
}

function Update-IncidentProgress {
    # Several times a second while something runs
    [CmdletBinding()]
    param()
    $s = $script:App.Search.Incident
    $t = $script:App.Incident.Tracking
    if ($t.Phase -eq 'Running' -and $t.Done -ne $t.Control.Done) { Update-IncidentTracking; Show-IncidentDelivery }
    if ($s.Phase -eq 'Running') { Show-Incident }
    if (Test-TabSearchDraw -Search $s) { Show-IncidentTables }
    $r = $script:App.Incident.Record
    if ($s.Phase -eq 'Ended' -and $r.View -eq 'Search' -and [datetime]::UtcNow -ge $r.NextAge) { $r.NextAge = [datetime]::UtcNow.AddMinutes(1); Show-Incident }
    Update-IncidentPlan
}

# --- What the page shows -----------------------------------------------------

function Show-Incident {
    [CmdletBinding()]
    param()
    Show-TabSearch -Tab 'Incident'
    $ui = $script:App.Ui.Incident
    $s = $script:App.Search.Incident
    $ui.BtnShowSimilar.Visibility = if ((Get-TabSearchView -Search $s).CanShowSimilar) { 'Visible' } else { 'Collapsed' }
    $ui.BtnList.IsEnabled = $script:AppState.Connected -and $s.Phase -ne 'Running'
    $r = $script:App.Incident.Record
    foreach ($name in 'BtnNewPlan', 'BtnSearchAgain', 'BtnBack', 'BtnCopy', 'BtnStopCopy', 'BtnContinueCopy', 'BtnCheckUnknown', 'BtnDelete', 'BtnContinueDelete', 'BtnCheckDeleted', 'BtnStopDelete', 'BtnVerify', 'BtnStopRestore', 'BtnCheckRestored', 'BtnContinueRestore', 'BtnRestoreChosen', 'BtnTickAll', 'BtnRestoreCancel', 'BtnStopErase', 'BtnCheckErased', 'BtnContinueErase', 'BtnEraseChosen') { $ui[$name].Visibility = 'Collapsed' }
    if ($r.Making -or (Test-CopyRunning)) { $ui.BtnSearch.IsEnabled = $false; $ui.BtnContinue.Visibility = 'Collapsed' }
    $ends = $s.Phase -eq 'Ended' -and -not $r.Making
    $planned = $r.View -eq 'Plan' -and $r.Plan
    $ui.BtnPlan.Visibility = if ($ends -and -not $r.Plan -and $s.Control.Messages -gt 0) { 'Visible' } else { 'Collapsed' }
    $ui.BtnShowPlan.Visibility = if ($ends -and $r.Plan -and -not $planned) { 'Visible' } else { 'Collapsed' }
    if ($planned) {
        foreach ($name in 'BtnContinue', 'BtnShowSimilar', 'LblForwarded') { $ui[$name].Visibility = 'Collapsed' }
        switch -CaseSensitive (Get-PageStep) {
            'Choice' { Show-RestoreChoice } 'Erase' { Show-PlanErase } 'Restore' { Show-PlanRestore } 'Delete' { Show-PlanDeletion } 'Copy' { Show-PlanCopy } default { Show-IncidentPlan }
        }
        if ($r.Closed -and -not $r.Choice) { Show-ClosedIncident }
    }
    else {
        $ui.LblDetail.Text = @($ui.LblDetail.Text; Get-AgeText -Search $s; if ($r.Delete) { Get-FormerText -Delete $r.Delete -Plan $r.Plan -Restore $r.Restore -Erase $r.Erase -Closed $r.Closed }; if ($s.Phase -ne 'Draft') { $r.Warning }) -ne '' -join "`n"
        $ui.LblDetail.Visibility = if ($ui.LblDetail.Text) { 'Visible' } else { 'Collapsed' }
    }
    Show-IncidentEnd
    Show-IncidentArea
    Show-IncidentDetail
}

# Lines below the state that neither warn nor name something left over. All others are always shown
$script:QuietDetail = @(
    '^Search begun at '
    ' of an invitation or an answer to one: Exchange has added a known header, all the rest is the same\z'
    ' the reading found nothing in any part of Recoverable Items either\z'
    '^This plan deletes nothing any more\. To delete again press New search\z'
    '^Erased messages cannot be restored\. Their copies are in '
    '^(To bring messages back press Restore\. )?The copies are in '
)

function Show-IncidentDetail {
    # A long text below the state takes the room of the list: its quiet lines wait behind Show details.
    # LblDetail has the whole text, LblBrief what is left of it
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $lines = @("$($ui.LblDetail.Text)" -split "`n")
    $shown = @($lines -cnotmatch ($script:QuietDetail -join '|'))
    $more = $lines.Count - $shown.Count
    $can = $more -and $lines.Count -gt 3 -and $ui.LblDetail.Visibility -eq 'Visible'
    $brief = $can -and -not $script:App.Incident.AllDetail
    if ($brief) { $ui.LblBrief.Text = $shown -join "`n"; $ui.LblDetail.Visibility = 'Collapsed' }
    $ui.LblBrief.Visibility = if ($brief) { 'Visible' } else { 'Collapsed' }
    $ui.BtnDetail.Visibility = if ($can) { 'Visible' } else { 'Collapsed' }
    if ($can) { $ui.BtnDetail.Content = if ($brief) { "Show details ($more)" } else { 'Hide details' } }
}

function Show-IncidentTables {
    [CmdletBinding()]
    param()
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    Show-Incident
    $r = $script:App.Incident.Record
    $s = $script:App.Search.Incident
    # Below a plan nobody sees them: one after the other in later turns, or thousands of
    # messages would hold the window
    if ($r.View -eq 'Plan' -and $r.Plan) { $r.Behind = @('Show-IncidentMailbox', 'Show-IncidentDelivery'); $s.Drawn = $s.Control.Changes; return }
    $r.Behind = @()
    Show-IncidentMailbox
    Show-IncidentDelivery
    # Both tables count: the next drawing waits longer when this one was slow
    if ($s.Phase -ne 'Draft') { Set-TabSearchDrawn -Search $s -Changes $s.Drawn -Ms $watch.ElapsedMilliseconds }
}

function Show-IncidentMailbox {
    # The table of the mailboxes, by the choice above it
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $s = $script:App.Search.Incident
    $choice = "$($ui.CmbShow.SelectedItem)"
    if ($s.Phase -eq 'Draft') {
        Set-GridTable -Grid $ui.GridMailboxes
        $ui.LblMailboxes.Text = $choice
        $ui.LblMailboxesInfo.Text = ''
        $ui.LblNoMailboxes.Text = 'Not searched yet'
        return
    }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $changes = $s.Control.Changes
    $show = $script:IncidentChoice[$choice]
    $of = @{ Progress = $s.Progress; Show = $show; Most = $script:IncidentMostRows }
    # Only the mailboxes that have such a row: looking at all of them takes too long while it runs
    $set = if ($show -eq 'NotChecked') { if ($s.Phase -eq 'Running') { 'Failed' } } elseif ($show -ne 'All') { 'Hits' }
    if ($set) { $of.Address = [string[]]@(Get-ControlAddress -Control $s.Control -List $set) }
    # An incident that was just opened brings its table along. A search that goes on has another control
    $ready = $s.Control.Ready
    if ($ready -and $ready.Show -ceq $show -and $ready.Changes -eq $changes -and $s.Phase -eq 'Ended') { $total = $ready.Total; $count = $ready.Count; $table = $ready.Table }
    else { $answer = Get-MailboxRow @of; $total = $answer.Total; $count = $answer.Rows.Count; $table = ConvertTo-DataTable @($answer.Rows) }
    Set-GridTable -Grid $ui.GridMailboxes -Table $table
    $ui.LblMailboxes.Text = "$choice ($total)"
    $ui.LblMailboxesInfo.Text = if ($total -gt $count) { "Only the first $count rows are shown, the exported file has all" } else { '' }
    $ui.LblNoMailboxes.Text = if ($total) { '' } elseif ($s.Phase -eq 'Running') { 'Nothing so far' } else { switch ($show) { 'Found' { 'No message was found in the mailboxes that were checked' } 'NotChecked' { 'All mailboxes were checked' } default { 'None' } } }
    Set-TabSearchDrawn -Search $s -Changes $changes -Ms $watch.ElapsedMilliseconds
}

function Get-IncidentDelivery {
    # Rows of the list of deliveries with what the search says about each: Rows and Missing
    [CmdletBinding()]
    param()
    $t = $script:App.Incident.Tracking
    $s = $script:App.Search.Incident
    # First what the operator has to look at
    Set-DeliveryState -Row @($t.Rows) -Map $s.Map -Progress $s.Progress -ById:([bool]$s.Condition.MessageId) -MissingText (Get-MissingText $s.Condition) -Running:($s.Phase -eq 'Running')
}

function Show-IncidentDelivery {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $t = $script:App.Incident.Tracking
    $answer = Get-IncidentDelivery
    $view = Get-TrackingView -Phase $t.Phase -Control $t.Control -Ask $t.Ask -ServersError $t.ServersError -Missing $answer.Missing -MissingText (Get-MissingText $script:App.Search.Incident.Condition) -Failed $t.Failed
    $most = @($answer.Rows | Select-Object -First $script:IncidentMostRows)
    Set-GridTable -Grid $ui.GridDelivered -Table (ConvertTo-DataTable $most)
    $ui.LblDelivered.Text = "Delivered to$(if ($t.Phase -ne 'Draft') { " ($($answer.Rows.Count))" })"
    $ui.LblDeliveredInfo.Text = "$($view.Text)$(if ($answer.Rows.Count -gt $most.Count) { ". Only the first $($most.Count) rows are shown" })"
    $ui.LblDeliveredInfo.Tag = $view.Level
    # A list that is not known or was cut would come out the same
    $ui.BtnAskAgain.Visibility = if ($t.Phase -eq 'Ended' -and -not $t.Ask.Why -and ($t.Failed -or @(Get-TrackingServer -Control $t.Control | Where-Object { $_.State -ne 'Read' }).Count)) { 'Visible' } else { 'Collapsed' }
    # An empty list proves nothing
    $ui.LblNoDelivered.Text = if ($answer.Rows.Count) { '' } elseif ($t.Phase -eq 'Draft') { 'Not asked yet' } elseif ($t.Phase -eq 'Running') { 'Nothing so far' } elseif ($view.Incomplete) { 'No delivery is known, and the list is not complete. The search does not depend on it.' } else { 'No delivery was found in the tracking logs. They are kept for a limited time, and a MessageId is compared there with upper and lower case. The search does not depend on this list.' }
}

function Set-IncidentSimilar {
    # Sender and subject of the chosen message, or of the first one, in place of its MessageId
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    if ($script:App.Search.Incident.Phase -eq 'Running') { return }
    $row = @($ui.GridMailboxes.SelectedItem, $ui.GridDelivered.SelectedItem | Where-Object { $_ -and "$($_['Subject'])$($_['RowKey'])" })[0]
    $from = if ($row) { if ($row.Row.Table.Columns.Contains('Recipient')) { @{ Sender = "$($row['Sender'])"; Subject = "$($row['Subject'])" } } else { @{ Sender = "$($row['From'])"; Subject = "$($row['Subject'])" } } }
    if (-not $from) {
        foreach ($r in $script:App.Incident.Tracking.Rows) { $from = @{ Sender = $r.Sender; Subject = $r.Subject }; break }
        $s = $script:App.Search.Incident
        if ($s.Phase -ne 'Draft') { foreach ($r in (Get-MailboxRow -Progress $s.Progress -Show Found -Most 1 -Address ([string[]]@($s.Control.Hits.Keys))).Rows) { $from = @{ Sender = $r.From; Subject = $r.Subject } } }
    }
    if (-not $from -or -not "$($from.Sender)$($from.Subject)".Trim()) { Show-SearchHint -Tab 'Incident' -Text 'There is no message yet to take the sender and the subject from. Search first, or enter them'; return }
    $like = Get-SimilarCondition @from
    $ui.TxtMessageId.Text = ''
    $ui.TxtFrom.Text = $like.Sender
    $ui.TxtSubject.Text = $like.Subject
    $ui.DateFrom.SelectedDate = $null
    $ui.DateTo.SelectedDate = $null
    Show-SearchHint -Tab 'Incident' -Text 'Sender and subject of the message are entered. Change them if needed, then press Search' -Level 'Working'
}

function Export-IncidentMailbox {
    [CmdletBinding()]
    param()
    Export-TabSearch -Tab 'Incident' -Show $script:IncidentChoice["$($script:App.Ui.Incident.CmbShow.SelectedItem)"] -DefaultName 'incident-mailboxes'
}

function Export-IncidentDelivery {
    # With the zone in every row, and the servers that are missing: the file goes on without the window
    [CmdletBinding()]
    param()
    $t = $script:App.Incident.Tracking
    $rows = @(foreach ($d in (Get-IncidentDelivery).Rows) { [PSCustomObject]@{ Recipient = $d.Recipient; Delivered = (Format-LocalTime $d.Time -Zone); State = $d.State; Server = $d.Server; Sender = $d.Sender; Subject = $d.Subject; MessageId = $d.MessageId } })
    $lost = @(if ($t.Phase -ne 'Draft' -and -not $t.Ask.Why) { foreach ($p in Get-TrackingProblem -Control $t.Control -ServersError $t.ServersError) { if ($p.Kind -ne 'Warning') { [PSCustomObject]@{ Recipient = ''; Delivered = ''; State = "INCOMPLETE: $($p.Text)"; Server = $p.Server; Sender = ''; Subject = ''; MessageId = '' } } } })
    Export-ShownData -Data ($rows + $lost) -DefaultName 'incident-delivered' -Columns 'Recipient', 'Delivered', 'State', 'Server', 'Sender', 'Subject', 'MessageId'
}
