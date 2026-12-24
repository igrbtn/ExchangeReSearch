<#
.SYNOPSIS
    A search as both tabs have it, Incident and Mailbox: start, follow, stop, go on, and its
    state on the page.
.DESCRIPTION
    The page has the same names for the same things: TxtMessageId, TxtFrom, TxtSubject,
    DateFrom, DateTo, LblHint, StateBar, LblState, LblDetail, BtnStop, BtnContinue, BtnNew.
    A search is an action of the operator: without its entry in the operator log it does not
    start, and its outcome is written there too. It only reads.
#>

function New-TabSearch {
    # The search of a tab before anything was searched for
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    @{
        Tab = $Tab; Phase = 'Draft'; Job = $null; Condition = $null; Connection = $null
        # Rows of all mailboxes that were asked for, and their results by address
        Mailbox = @(); Progress = $null; Control = $null
        # For the operator log and for the page; what was typed on the tab Mailbox
        Target = ''; Where = ''; Identity = ''; Doubt = ''; Unit = ''
        # Mailboxes by each of their addresses, as they were when it began
        Map = @{}
        # Server the window was connected to
        Server = ''
        Interrupted = $false; Reason = ''; Note = ''
        # When each part of it began and ended, by its number, and the age of the oldest one: Get-SearchAge
        Parts = @{}; Age = $null
        # What the tables show already, and when they may be filled again
        Drawn = -1; NextDraw = [datetime]::MinValue
    }
}

function Get-TabCondition {
    # What is typed on the page. Throws with the reason when it cannot be searched for
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    $ui = $script:App.Ui[$Tab]
    $with = @{ MessageId = "$($ui.TxtMessageId.Text)"; Sender = "$($ui.TxtFrom.Text)"; Subject = "$($ui.TxtSubject.Text)" }
    if ($ui.DateFrom.SelectedDate) { $with.ReceivedFrom = ([datetime]$ui.DateFrom.SelectedDate).Date }
    # The last day is a part of it
    if ($ui.DateTo.SelectedDate) { $with.ReceivedBefore = ([datetime]$ui.DateTo.SelectedDate).Date.AddDays(1) }
    New-SearchCondition @with
}

function Get-SearchConnection {
    # Where the search reads. Throws with what is missing
    [CmdletBinding()]
    param()
    if (-not $script:AppState.Connected) { throw 'Connect to a server first' }
    $answer = $script:App.Ews.Answer
    if ($script:App.Ews.Job) { throw 'The EWS address is still being checked. Try again in a moment' }
    if (-not $answer -or -not $answer.Ok) { throw "There is no EWS address that works, and mailboxes are read through it. See Settings, EWS address$(if ($answer.Text) { ": $($answer.Text)" })" }
    New-EwsConnection -Address $answer.Address -Trusted @((Get-AppSettings).TrustedCertificates)
}

function Show-SearchHint {
    # Beside the fields: why nothing was started
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [string]$Text, [string]$Level = 'Error')
    $ui = $script:App.Ui[$Tab]
    $ui.LblHint.Text = $Text
    $ui.LblHint.Tag = $Level
    $ui.LblHint.Visibility = if ($Text) { 'Visible' } else { 'Collapsed' }
}

function Get-TabSearchView {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search)
    Get-SearchState -Phase $Search.Phase -Total @($Search.Mailbox).Count -Count $Search.Control -Interrupted:$Search.Interrupted -Doubt:([bool]$Search.Doubt) -Unproven:([bool]($Search.Control -and $Search.Condition.MessageId -and $Search.Control.Cut))
}

function Get-ForwardHint {
    # Beside the result of a search by MessageId: what such a search cannot find
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [Parameter(Mandatory)][hashtable]$Search)
    if ($Search.Phase -ne 'Ended' -or -not $Search.Condition.MessageId) { return '' }
    "A message forwarded or redirected by a rule has a new MessageId and is not found here. $(if ($Tab -eq 'Incident') { 'Use Find similar.' } else { 'Search for its sender and subject.' })"
}

function Show-TabSearch {
    # The state on the page
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    $s = $script:App.Search[$Tab]
    $ui = $script:App.Ui[$Tab]
    $view = Get-TabSearchView -Search $s
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $detail = if ($s.Phase -eq 'Draft') { '' } else {
        $where = "$($s.Where) Through $($s.Connection.Uri.Authority)$(if ($s.Server -and $s.Server -ne $script:AppState.Server) { ", found while connected to $($s.Server)" })."
        Get-SearchDetail -View $view -Condition $s.Condition -Count $s.Control -Where $where -Reason $s.Reason
    }
    $ui.LblDetail.Text = @($detail, $s.Doubt, $s.Note | Where-Object { $_ }) -join "`n"
    $ui.LblDetail.Visibility = if ($ui.LblDetail.Text) { 'Visible' } else { 'Collapsed' }
    $ui.LblForwarded.Text = Get-ForwardHint -Tab $Tab -Search $s
    $ui.LblForwarded.Visibility = if ($ui.LblForwarded.Text) { 'Visible' } else { 'Collapsed' }
    $ui.BtnStop.Visibility = if ($view.CanStop) { 'Visible' } else { 'Collapsed' }
    $ui.BtnContinue.Visibility = if ($view.CanContinue) { 'Visible' } else { 'Collapsed' }
    $ui.BtnContinue.Content = $view.ContinueText
    $ui.BtnNew.Visibility = if ($s.Phase -eq 'Ended') { 'Visible' } else { 'Collapsed' }
    $ui.BtnSearch.IsEnabled = $s.Phase -ne 'Running'
}

function Start-TabSearch {
    <#
    .SYNOPSIS
        Begin a new search. What the page has shown until now is dropped only when it starts.
    .PARAMETER Mailbox
        Rows with Address and HasArchive.
    .PARAMETER Identity
        One mailbox by a name; its properties are looked up by the job.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][string]$Target, [string]$Where, [string]$Identity, [string]$Doubt, [string]$Unit, [hashtable]$Map = @{})
    $s = New-TabSearch -Tab $Tab
    $s.Condition = $Condition; $s.Connection = $Connection; $s.Mailbox = $Mailbox; $s.Target = $Target; $s.Where = $Where; $s.Identity = $Identity; $s.Doubt = $Doubt; $s.Unit = $Unit; $s.Map = $Map
    $s.Server = $script:AppState.Server
    $s.Progress = New-SearchProgress -Mailbox $Mailbox
    Invoke-TabSearch -Search $s -Pending $Mailbox
}

function Resume-TabSearch {
    # Continue and Retry unchecked: the same conditions, only the mailboxes that are not checked
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    $old = $script:App.Search[$Tab]
    if ($old.Phase -ne 'Ended') { return $false }
    try { $connection = Get-SearchConnection } catch { Show-SearchHint -Tab $Tab -Text "$_"; return $false }
    $s = $old.Clone()
    $s.Connection = $connection
    # Invitations that were found are looked for in the rest from the start
    $s.Condition = $old.Condition.Clone()
    $s.Condition.MeetingKey = @($old.Control.Known)
    $pending = @(foreach ($m in $old.Mailbox) { if ($old.Progress["$($m.Address)"].State -ne 'Checked') { $m } })
    if ($pending.Count -eq 0) { return $false }
    Invoke-TabSearch -Search $s -Pending $pending -Again
}

function Invoke-TabSearch {
    # Log it, then start the job. Returns whether it runs
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search, [Parameter(Mandatory)][array]$Pending, [switch]$Again)
    $s = $Search
    $tab = $s.Tab
    $atOnce = if ($s.Identity) { 1 } else { [int](Get-AppSettings).MailboxesAtOnce }
    $details = "$(Format-SearchCondition $s.Condition); $(if ($Again) { "again, the $($Pending.Count) not checked of $(Format-Count $s.Mailbox.Count mailbox)" } else { Format-Count $s.Mailbox.Count mailbox }); $atOnce at once; EWS $($s.Connection.Uri.Authority)$(if ($s.Doubt) { "; $($s.Doubt)" })"
    try { Write-ShellLog -Action 'Search' -Target $s.Target -Result STARTED -Details $details }
    catch { Show-SearchHint -Tab $tab -Text "Not searched. $_"; return $false }
    try {
        # In the folder of the incident before anything is asked
        if ($tab -eq 'Incident') { Start-IncidentRecord -Search $s -Again:$Again }
        if ($Again) { $Pending = @(Reset-UncheckedMailbox -Mailbox $Pending -Progress $s.Progress) }
        $s.Control = New-SearchControl -Mailbox $Pending -Progress $s.Progress -MeetingKey $s.Condition.MeetingKey
        $s.Control.Asked = $s.Condition
        if ($tab -eq 'Incident') { $s.Control.Part = $script:App.Incident.Record.Search.Number }
        # What was found before stays on the page until there is something new
        if ($Again) { foreach ($rows in 'MessageRows', 'OtherRows') { $s.Control[$rows] = $script:App.Search[$tab].Control[$rows] } }
        $request = if ($s.Identity) { New-OneMailboxRequest -Connection $s.Connection -Identity $s.Identity -Condition $s.Condition -Progress $s.Progress -Control $s.Control }
        else { New-MailboxSearchRequest -Connection $s.Connection -Mailbox $s.Mailbox -Condition $s.Condition -Progress $s.Progress -Control $s.Control -AtOnce $atOnce }
        $s.Job = Start-Request -Request $request -State @{ Tab = $tab } -OnComplete {
            param($result, $state)
            Complete-TabSearch -Tab $state.Tab
        } -OnError {
            param($err, $state)
            Complete-TabSearch -Tab $state.Tab -Failure "$err"
        }
    } catch {
        $why = "$_"
        if ($tab -eq 'Incident') { try { Undo-IncidentRecord -Reason $why } catch { $why = "$why $_" } }
        try { Write-ShellLog -Action 'Search' -Target $s.Target -Result FAILED -Details $why } catch { $why = "$why $_" }
        Show-SearchHint -Tab $tab -Text "Not searched. $why"
        return $false
    }
    $s.Phase = 'Running'
    $s.Interrupted = $false
    $s.Reason = $s.Note = ''
    $s.Drawn = -1
    $s.NextDraw = [datetime]::MinValue
    $script:App.Search[$tab] = $s
    Show-SearchHint -Tab $tab
    Set-ShellProblem -Tab $tab -Table 'Mailboxes' -State @{ Problems = @() }
    Show-TabSearch -Tab $tab
    $true
}

function Stop-TabSearch {
    # The operator stops it, the connection goes away or the window closes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [string]$Reason = 'stopped by the operator')
    $s = $script:App.Search[$Tab]
    if ($s.Phase -ne 'Running') { return }
    Stop-SearchControl -Control $s.Control
    $null = Stop-AsyncJob -Job $s.Job
    $s.Interrupted = $true
    Complete-TabSearch -Tab $Tab -Reason $Reason
}

function Complete-TabSearch {
    # The search has ended, in whatever way: the state, the operator log, the problems
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [string]$Reason, [string]$Failure)
    $s = $script:App.Search[$Tab]
    if ($s.Phase -ne 'Running') { return }
    $s.Phase = 'Ended'
    $s.Job = $null
    Stop-SearchControl -Control $s.Control -Progress $s.Progress
    if ($Failure) { $s.Interrupted = $true; $Reason = $Failure }
    elseif ($s.Control.Lost) { $s.Interrupted = $true; $Reason = $s.Control.Lost }
    $left = @($s.Mailbox).Count - $s.Control.Checked
    if ($left -eq 0 -and -not $Failure) { $Reason = '' }
    $s.Reason = $Reason
    $view = Get-TabSearchView -Search $s
    $result = if ($Failure) { 'FAILED' } elseif ($left -gt 0 -and $s.Interrupted) { 'STOPPED' } elseif ($view.Level -eq 'Warning') { 'INCOMPLETE' } else { 'OK' }
    $c = $s.Control
    $details = "$($view.Text); found $($c.Messages); checked $($c.Checked) of $(@($s.Mailbox).Count), not checked $left; similar $($c.Similar)$(if ($c.Cut) { "; MessageId cut $($c.Cut)" })$(if ($Reason) { "; $Reason" })"
    try { Write-ShellLog -Action 'Search' -Target $s.Target -Result $result -Details $details }
    catch { $s.Note = "The outcome of this search is not in the operator log. $_" }
    if ($Tab -eq 'Incident') {
        try { Complete-IncidentRecord -Search $s -Result $result -Text $view.Text }
        catch { $s.Note = "$($s.Note) What was found is not in the folder of the incident and will be gone with the window. $_".Trim() }
    }
    # Who was asked: the address of EWS stands for all servers behind it
    $told = @(Get-UncheckedProblem -Progress $s.Progress -Server $s.Connection.Uri.Host -Reason $(if ($left -gt 0) { $Reason } else { $Failure }))
    Set-ShellProblem -Tab $Tab -Table 'Mailboxes' -State @{ Problems = $told }
    # One mailbox: its reason belongs beside the result
    if ($s.Identity -and $left -gt 0 -and -not $Reason) { $s.Reason = "$($s.Progress[$s.Identity].Reason)" }
    $s.Drawn = -1
    $s.NextDraw = [datetime]::MinValue
    Show-TabSearch -Tab $Tab
    Set-ShellReadStatus -Text "${Tab}: $($view.Text)" -Tab $Tab
}

function Clear-TabSearch {
    # New search: nothing of the last one stays on the page, what was typed does
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    if ($script:App.Search[$Tab].Phase -eq 'Running') { return }
    $script:App.Search[$Tab] = New-TabSearch -Tab $Tab
    Show-SearchHint -Tab $Tab
    Set-ShellProblem -Tab $Tab -Table 'Mailboxes' -State @{ Problems = @() }
    Show-TabSearch -Tab $Tab
}

function Set-TabSearchServer {
    # Another connection, or none. A running search is over; what was found stays unless it
    # belongs to another server
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab)
    $server = $script:AppState.Server
    Stop-TabSearch -Tab $Tab -Reason $(if ($server) { "the window has connected to $server" } else { 'disconnected' })
    if ($server -and $script:App.Search[$Tab].Server -ne $server) { Clear-TabSearch -Tab $Tab } else { Show-TabSearch -Tab $Tab }
}

function Test-TabSearchDraw {
    <#
    .SYNOPSIS
        Whether the tables of the page are behind the search and may be filled now. While it runs
        they are filled at most every two seconds, and less often when that takes long.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search)
    if ($Search.Phase -eq 'Draft' -or $Search.Drawn -eq $Search.Control.Changes) { return $false }
    [datetime]::UtcNow -ge $Search.NextDraw
}

function Set-TabSearchDrawn {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search, [Parameter(Mandatory)][int]$Changes, [Parameter(Mandatory)][long]$Ms)
    $Search.Drawn = $Changes
    $Search.NextDraw = [datetime]::UtcNow.AddMilliseconds([math]::Max(2000, 20 * $Ms))
}

function Export-TabSearch {
    # Every message of the choice, also those the table has no room for. Written by a job
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [Parameter(Mandatory)][ValidateSet('Found', 'NotChecked', 'Similar', 'All')][string]$Show, [Parameter(Mandatory)][string]$DefaultName)
    $s = $script:App.Search[$Tab]
    if ($s.Phase -eq 'Draft') { Show-Message -Text 'No data to export.' -Title 'Export'; return }
    try {
        $path = Get-SavePath -DefaultName $DefaultName
        if (-not $path) { return }
        $request = New-SearchExportRequest -Progress $s.Progress -Condition $s.Condition -Show $Show -Path $path
        $null = Start-Request -Request $request -State @{ Path = $path } -OnComplete {
            param($result, $state)
            $rows = [int]@($result)[0]
            if ($rows) { Set-ShellStatus "Exported $rows rows to $($state.Path)" } else { Show-Message -Text 'No data to export.' -Title 'Export' }
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
        }
    } catch { Set-ShellStatus "Export error: $_" }
}
