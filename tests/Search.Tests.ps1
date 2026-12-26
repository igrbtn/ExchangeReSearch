# The tabs Incident and Mailbox: from the fields to the operator log, the state and the tables

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    # The folder of the incident of the window before: its lock would keep the drive of the tests
    $script:LetGo = { if ($script:App.Incident.Record.Folder) { Close-Incident -Incident $script:App.Incident.Record.Folder } }
    $script:OpenTab = {
        param([string]$Name)
        & $script:LetGo
        & $script:Reset
        $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        $root = [PSCustomObject]@{}
        $root | Add-Member ScriptMethod FindResource { param($k) $k }
        Mock Import-Xaml { $root }
        Mock Get-XamlElement { & $script:XamlUi $Name }
        Mock Add-CellTip {}
        Mock Set-GridTable $script:FillGrid
        Mock Add-ShellTab $script:AddTab
        Mock Stop-AsyncJob { $script:Stopped += "$($Job.Name)"; if ($Job.Name -like 'Search*') { $script:Closed = @($script:App.Search.Values | Where-Object { $_.Control.Stop }).Count }; $true }
        $script:Stopped = @()
        & "Initialize-${Name}Tab" -XamlRoot 'x'
        $script:Tab = $script:App.Ui[$Name]
    }
    # Connected, with an EWS address that works
    $script:Online = {
        param([string]$Server = 'EX1')
        Set-AppConnected -Server $Server
        $script:AppState.Servers = @('EX1', 'EX2'); $script:AppState.ServersError = ''
        $script:App.Ews = @{ Answer = [PSCustomObject]@{ Ok = $true; Address = 'https://mail.x.test/EWS/Exchange.asmx'; Text = '' }; Job = $null }
    }
    $script:List = { param([int]$N = 3, [string[]]$Warning = @()) $map = @{}; $rows = @(foreach ($i in 1..$N) { $map["m$i@x.test"] = "m$i@x.test"; [PSCustomObject]@{ Address = "m$i@x.test"; HasArchive = $false } }); [PSCustomObject]@{ Rows = $rows; Map = $map; Warnings = $Warning } }
    $script:Ready = { param([int]$N = 3, [string[]]$Warning = @()) & $script:OpenTab 'Incident'; & $script:Online; Update-MailboxList; & $script:Bring 'MailboxList' (& $script:List $N $Warning) }
    # The job has read one mailbox
    $script:Item = { param([string]$Id = 'i1', [bool]$Exact = $true) [PSCustomObject]@{ Mailbox = 'x'; ItemId = $Id; FolderId = 'F1'; FolderPath = 'Inbox'; Type = 'Message'; Exact = $Exact; Cut = $false; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 'Pay'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = '' } }
    $script:Has = {
        param([string]$Address, [array]$Found = @(), [string]$Bad, [array]$NotExact = @(), [string]$Name = 'Incident')
        $s = $script:App.Search[$Name]
        $r = New-MailboxResult -Address $Address; $r.Found = $Found; $r.NotExact = $NotExact
        if ($Bad) { $r.Kind = 'Refused'; $r.Reason = $Bad } else { $r.State = 'Checked'; $r.Kind = ''; $r.Reason = '' }
        Save-MailboxResult -Control $s.Control -Progress $s.Progress -Key $Address -Result $r
    }
    $script:State = { "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)|$(@(foreach ($b in 'BtnStop', 'BtnContinue', 'BtnShowSimilar', 'BtnNew') { if ($script:Tab[$b] -and $script:Tab[$b].Visibility -eq 'Visible') { $script:Tab[$b].Content } }) -join ',')" }
    $script:Go = { $script:Tab.TxtMessageId.Text = '<a@x.test>'; & $script:Click 'BtnSearch' }
    $script:Track = { param([string]$Server, [array]$To, [string]$Fail) $c = $script:App.Incident.Tracking.Control; $c.Servers[$Server] = [PSCustomObject]@{ Server = $Server; State = $(if ($Fail) { 'Failed' } else { 'Read' }); Error = $Fail; Limit = $false; Rows = @(foreach ($t in $To) { if ($t) { New-DeliveryRow -Recipient $t -Time ([datetime]'2026-12-24') -Server $Server -MessageId '<a@x.test>' -Sender 's@x.test' -Subject 'Pay' } }) }; $c.Done++ }
}

AfterAll { & $script:LetGo; Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'Which mailboxes are searched' {
    It 'before the search: how many, of what, from where and when' {
        & $script:OpenTab 'Incident'
        $script:Tab.LblScope.Text | Should -BeLike 'Connect to a server*'
        & $script:Online
        Update-MailboxList
        "$($script:Tab.LblScope.Text)|$($script:Tab.LblScope.Tag)" | Should -Be 'Reading the list of mailboxes from EX1|Working'
        & $script:Bring 'MailboxList' (& $script:List)
        $script:Tab.LblScope.Text -replace '\d\d:\d\d:\d\d', 'T' | Should -Be '3 mailboxes of the whole organization, listed by EX1 at T. System and public folder mailboxes are not in the list.'
    }

    It 'without a whole list there is no search: <Name>' -TestCases @(@{ Name = 'failed' }, @{ Name = 'reading' }, @{ Name = 'empty' }, @{ Name = 'other unit' }, @{ Name = 'old' }) {
        & $script:Ready
        switch ($Name) {
            'failed' { Update-MailboxList; & $script:Fail 'MailboxList' 'connection cut' }
            'reading' { Update-MailboxList }
            'empty' { Update-MailboxList; & $script:Bring 'MailboxList' ([PSCustomObject]@{ Rows = @(); Map = @{}; Warnings = @() }) }
            'other unit' { $script:Tab.TxtUnit.Text = 'x.test/Staff' }
            'old' { $script:App.Incident.List.At = (Get-Date).AddMinutes(-31) }
        }
        & $script:Go
        & $script:JobCount 'Search' | Should -Be 0
        $script:OpLog.Count | Should -Be 0
        "$($script:Tab.LblHint.Visibility)|$($script:Tab.LblHint.Text)" | Should -BeLike 'Visible|?*'
        if ($Name -eq 'failed') { & $script:Told 'Incident' 'List of mailboxes' | Should -BeLike '*connection cut*' }
        if ($Name -eq 'empty') { $script:Tab.LblHint.Text | Should -BeLike '0 mailboxes of the whole organization*' }
        if ($Name -eq 'old') { & $script:JobCount 'MailboxList' | Should -Be 2 }
    }

    It 'a warning of the server about the list: nothing found stays yellow and the log says INCOMPLETE' {
        & $script:Ready 2 'one object is corrupt'
        & $script:Go
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test'
        & $script:Bring 'Search' $null
        & $script:State | Should -Be 'Not found in 2 mailboxes|Warning|New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*may not be complete: one object is corrupt*'
        $script:OpLog[-1] | Should -BeLike 'Search|*|INCOMPLETE|*'
    }

    It 'the unit goes into the request, the quarantine is left out and named' {
        & $script:OpenTab 'Incident'
        & $script:Online
        Save-AppSettings @{ QuarantineMailbox = 'm2@x.test' }
        $script:Tab.TxtUnit.Text = ' x.test/Staff '
        & $script:Click 'BtnList'
        (& $script:LastJob 'MailboxList').Request.Parameters.Unit | Should -Be 'x.test/Staff'
        & $script:Bring 'MailboxList' (& $script:List)
        $script:Tab.LblScope.Text | Should -BeLike '2 mailboxes of the unit x.test/Staff,*The quarantine m2@x.test is left out*'
        & $script:Go
        @((& $script:LastJob 'Search').Request.Parameters.Mailbox).Count | Should -Be 2
    }
}

Describe 'A search over all mailboxes' {
    It 'is logged with conditions and scope before it starts, with the number at once from the settings' {
        & $script:Ready
        Save-AppSettings @{ MailboxesAtOnce = 7 }
        & $script:Go
        $script:OpLog[0] | Should -Be 'Search|Whole organization, 3 mailboxes|STARTED|MessageId a@x.test; 3 mailboxes; 7 at once; EWS mail.x.test'
        $script:Order.IndexOf('log Search Whole organization, 3 mailboxes STARTED') | Should -BeLessThan $script:Order.IndexOf('Search 3 of 3 mailboxes')
        (& $script:LastJob 'Search').Request.Parameters.AtOnce | Should -Be 7
        & $script:State | Should -Be 'Checked 0 of 3 mailboxes, found 0|Working|Stop'
        $script:Tab.BtnSearch.IsEnabled | Should -BeFalse
    }

    It 'without its entry in the log it does not start' {
        & $script:Ready
        $script:LogFails = 'STARTED'
        & $script:Go
        & $script:JobCount 'Search' | Should -Be 0
        & $script:JobCount 'Tracking' | Should -Be 0
        "$(& $script:State) $($script:Tab.LblHint.Text)" | Should -BeLike 'Not searched yet||*operator log cannot be written*'
    }

    It 'a job that does not start is noted as FAILED' {
        & $script:Ready
        $script:StartFails = 'no more jobs'
        & $script:Go
        $script:OpLog[-1] | Should -Be 'Search|Whole organization, 3 mailboxes|FAILED|no more jobs'
        & $script:State | Should -Be 'Not searched yet||'
    }

    It 'is refused with the reason beside the fields: <Name>' -TestCases @(
        @{ Name = 'dates alone'; Do = { $script:Tab.DateFrom.SelectedDate = [datetime]'2026-12-01' } }, @{ Name = 'nothing' ; Do = {} }
        @{ Name = 'pasted text'; Do = { $script:Tab.TxtMessageId.Text = 'In-Reply-To: a@x.test' } }
        @{ Name = 'no EWS'; Do = { $script:Tab.TxtMessageId.Text = 'a@x.test'; $script:App.Ews.Answer = $null } }
        @{ Name = 'EWS that does not work'; Do = { $script:Tab.TxtMessageId.Text = 'a@x.test'; $script:App.Ews.Answer = [PSCustomObject]@{ Ok = $false; Address = 'https://mail.x.test/EWS/Exchange.asmx'; Text = 'refused' } } }
        @{ Name = 'not connected'; Do = { $script:Tab.TxtMessageId.Text = 'a@x.test'; $script:AppState.Connected = $false } }
    ) {
        & $script:Ready
        & $Do
        & $script:Click 'BtnSearch'
        "$($script:Tab.LblHint.Visibility) $($script:Tab.LblHint.Tag) $($script:Tab.LblHint.Text.Length -gt 10) $(& $script:JobCount 'Search') $($script:OpLog.Count)" | Should -Be 'Visible Error True 0 0'
    }

    It 'the last day of the time counts to its end' {
        & $script:Ready
        $script:Tab.TxtSubject.Text = 'pay'
        $script:Tab.DateFrom.SelectedDate = [datetime]'2026-12-01'
        $script:Tab.DateTo.SelectedDate = [datetime]'2026-12-01'
        & $script:Click 'BtnSearch'
        $c = (& $script:LastJob 'Search').Request.Parameters.Condition
        ($c.Before - $c.From).TotalHours | Should -Be 24
    }

    It 'found: blue, the tables, the outcome in the log' {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test' @((& $script:Item 'i1'), (& $script:Item 'i2')); & $script:Has 'm2@x.test'; & $script:Has 'm3@x.test'
        & $script:Bring 'Search' $null
        Update-IncidentProgress
        & $script:State | Should -Be '2 messages in 1 mailbox|Working|New search'
        "$($script:Tab.GridMailboxes.Items.Count) $($script:Tab.GridMailboxes.Items[0]['Mailbox']) $($script:Tab.GridMailboxes.Items[0]['Messages']) $($script:Tab.LblMailboxes.Text)" | Should -Be '1 m1@x.test 2 With the message (1)'
        $script:OpLog[-1] | Should -Be 'Search|Whole organization, 3 mailboxes|OK|2 messages in 1 mailbox; found 2; checked 3 of 3, not checked 0; similar 0'
        $script:Tab.CmbShow.SelectedItem = 'All mailboxes'
        & $script:Handlers['CmbShow.SelectionChanged']
        $script:Tab.GridMailboxes.Items.Count | Should -Be 3
    }

    It 'some could not be read: yellow, Problems with server and reason, Retry unchecked reads only these' {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test' @() 'access denied'; & $script:Has 'm3@x.test'
        & $script:Bring 'Search' $null
        & $script:State | Should -Be 'Not found in 2 mailboxes, 1 could not be checked|Warning|Retry unchecked,New search'
        & $script:Told 'Incident' 'Mailboxes' | Should -Be 'Incomplete mail.x.test: access denied (1 mailbox: m2@x.test)'
        $script:OpLog[-1] | Should -BeLike 'Search|*|INCOMPLETE|*'
        & $script:Click 'BtnContinue'
        $script:OpLog[-1] | Should -BeLike 'Search|*|STARTED|MessageId a@x.test; again, the 1 not checked of 3 mailboxes*'
        (& $script:LastJob 'Search').Request.Name | Should -Be 'Search 1 of 3 mailboxes'
        & $script:State | Should -Be 'Checked 2 of 3 mailboxes, found 0|Working|Stop'
        & $script:Has 'm2@x.test' @(& $script:Item)
        & $script:Bring 'Search' $null
        & $script:State | Should -Be '1 message in 1 mailbox|Working|New search'
        & $script:Told 'Incident' 'Mailboxes' | Should -BeNullOrEmpty
    }

    It 'Stop: the job is stopped, the rest is named, going on is possible' {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test'
        & $script:Click 'BtnStop'
        $script:Stopped | Should -Contain 'Search 3 of 3 mailboxes'
        $script:Closed | Should -Be 1 -Because 'no thread may write while the job is being stopped'
        & $script:State | Should -Be 'Search not finished: 2 mailboxes not checked|Warning|Continue,New search'
        $script:OpLog[-1] | Should -BeLike 'Search|*|STOPPED|*stopped by the operator'
        & $script:Has 'm2@x.test' @(& $script:Item)
        $script:App.Search.Incident.Control.Messages | Should -Be 0 -Because 'it came after the numbers were told'
        & $script:Click 'BtnContinue'
        & $script:State | Should -Be 'Checked 1 of 3 mailboxes, found 0|Working|Stop'
    }

    It 'a connection that is lost ends as stopped, not as nothing found: <How>' -TestCases @(@{ How = 'EWS' }, @{ How = 'error' }, @{ How = 'disconnect' }) {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test'
        switch ($How) {
            'EWS' { $script:App.Search.Incident.Control.Lost = 'the server did not answer'; & $script:Bring 'Search' $null }
            'error' { & $script:Fail 'Search' 'broken' }
            'disconnect' { Set-AppDisconnected; Reset-IncidentServer }
        }
        & $script:State | Should -Be 'Search not finished: 2 mailboxes not checked|Warning|Continue,New search'
        $script:OpLog[-1] | Should -BeLike "Search|*|$(if ($How -eq 'error') { 'FAILED' } else { 'STOPPED' })|*"
        $script:Tab.LblDetail.Text | Should -BeLike '*Why: ?*'
    }

    It 'the outcome that cannot be logged is told on the page' {
        & $script:Ready
        & $script:Go
        $script:LogFails = 'STOPPED'
        & $script:Click 'BtnStop'
        $script:Tab.LblDetail.Text | Should -BeLike '*The outcome of this search is not in the operator log.*'
    }

    It 'the result stays after Disconnect and for the same server, not for another one' {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm1@x.test'
        & $script:Bring 'Tracking' $null
        foreach ($i in 1..3) { & $script:Has "m$i@x.test" }
        & $script:Bring 'Search' $null
        Set-AppDisconnected; Reset-IncidentServer
        & $script:State | Should -Be 'Not found in 3 mailboxes||New search'
        & $script:Online; Reset-IncidentServer
        & $script:State | Should -Be 'Not found in 3 mailboxes||New search'
        $script:Tab.GridDelivered.Items.Count | Should -Be 1
        & $script:Online 'EX9'; Reset-IncidentServer
        & $script:State | Should -Be 'Not searched yet||'
        $script:Tab.GridDelivered.Items.Count | Should -Be 0
    }

    It 'closing the window writes the end of a running search' {
        & $script:Ready
        & $script:Go
        & $script:App.Tabs[0].Closing
        $script:OpLog[-1] | Should -BeLike 'Search|*|STOPPED|*the window was closed'
    }

    It 'an invitation was found and Stop came before the other calendars were read: they are not checked, and Continue reads them for its entry' {
        & $script:Ready
        & $script:Go
        $i = & $script:Item; $i.ItemClass = 'IPM.Schedule.Meeting.Request'; $i.MeetingKey = 'SK=='
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test'; & $script:Has 'm3@x.test' @($i)
        & $script:Click 'BtnStop'
        & $script:State | Should -Be 'Search not finished: 2 mailboxes not checked|Warning|Continue,New search'
        $script:OpLog[-1] | Should -BeLike 'Search|*|STOPPED|*checked 1 of 3, not checked 2*'
        & $script:Click 'BtnContinue'
        $p = (& $script:LastJob 'Search').Request.Parameters
        "$($p.Condition.MeetingKey) $($p.Condition.MessageId) $($p.Control.Known) $($p.Control.Queue.Count)" | Should -Be 'SK== a@x.test SK== 2'
    }

    It 'the same when the job fails or ends as lost: <How>' -TestCases @(@{ How = 'failed' }, @{ How = 'lost' }) {
        & $script:Ready
        & $script:Go
        $i = & $script:Item; $i.ItemClass = 'IPM.Schedule.Meeting.Request'; $i.MeetingKey = 'SK=='
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test'; & $script:Has 'm3@x.test' @($i)
        if ($How -eq 'failed') { & $script:Fail 'Search' 'broken' } else { $script:App.Search.Incident.Control.Lost = 'too many'; & $script:Bring 'Search' $null }
        & $script:State | Should -Be 'Search not finished: 2 mailboxes not checked|Warning|Continue,New search'
    }

    It 'the log says OK only where the page is not yellow: <Name>' -TestCases @(@{ Name = 'cut'; Want = 'INCOMPLETE' }, @{ Name = 'similar only'; Want = 'INCOMPLETE' }, @{ Name = 'found'; Want = 'OK' }, @{ Name = 'nothing'; Want = 'OK' }) {
        & $script:Ready 1
        & $script:Go
        $i = & $script:Item; $i.Cut = $Name -eq 'cut'
        & $script:Has 'm1@x.test' @(if ($Name -in 'cut', 'found') { $i }) '' @(if ($Name -eq 'similar only') { & $script:Item 'n' $false })
        & $script:Bring 'Search' $null
        $script:OpLog[-1] | Should -BeLike "Search|*|$Want|*$(if ($Name -eq 'cut') { 'MessageId cut 1' })*"
        ($script:Tab.StateBar.Tag -eq 'Warning') | Should -Be ($Want -ne 'OK')
    }

    It 'New search clears the result and leaves what was typed' {
        & $script:Ready
        & $script:Go
        & $script:Click 'BtnStop'
        & $script:Click 'BtnNew'
        "$(& $script:State) $($script:Tab.TxtMessageId.Text) $($script:Tab.GridDelivered.Items.Count) $(& $script:Told 'Incident' 'Delivered to')" | Should -Be 'Not searched yet|| <a@x.test> 0 '
    }

    It 'while it runs the tables are filled only when something is new, and not at every tick' {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test' @(& $script:Item)
        $script:Fills = 0
        Mock Show-IncidentTables { $script:Fills++ }
        $s = $script:App.Search.Incident
        Set-TabSearchDrawn -Search $s -Changes 0 -Ms 0
        Update-IncidentProgress
        $script:Fills | Should -Be 0 -Because 'they were filled less than two seconds ago'
        $script:Tab.LblState.Text | Should -Be 'Checked 1 of 3 mailboxes, found 1'
        $s.NextDraw = [datetime]::MinValue
        Update-IncidentProgress
        $script:Fills | Should -Be 1
        Set-TabSearchDrawn -Search $s -Changes $s.Control.Changes -Ms 0
        $s.NextDraw = [datetime]::MinValue
        Update-IncidentProgress
        $script:Fills | Should -Be 1 -Because 'nothing is new'
        Set-TabSearchDrawn -Search $s -Changes 0 -Ms 1000
        ($s.NextDraw - [datetime]::UtcNow).TotalSeconds | Should -BeGreaterThan 15
    }

    It 'similar messages stand apart, and nothing else found is yellow' {
        & $script:Ready 1
        & $script:Go
        & $script:Has 'm1@x.test' @() '' @(& $script:Item 'n' $false)
        & $script:Bring 'Search' $null
        Update-IncidentProgress
        & $script:State | Should -Be 'Not found, but 1 message in 1 mailbox has a MessageId that contains this one|Warning|Show similar,New search'
        $script:Tab.GridMailboxes.Items.Count | Should -Be 0
        & $script:Click 'BtnShowSimilar'
        "$($script:Tab.GridMailboxes.Items.Count) $($script:Tab.GridMailboxes.Items[0]['State'])" | Should -Be '1 another MessageId'
    }
}

Describe 'Delivered to' {
    It 'every server is asked beside the search; what they name is searched first' {
        & $script:Ready
        & $script:Go
        @((& $script:LastJob 'Tracking').Request.Parameters.Control.Servers.Keys) -join ',' | Should -Be 'EX1,EX2'
        & $script:Track 'EX1' 'm3@x.test', 'far@x.test'
        Update-IncidentProgress
        (Get-NextMailbox -Control $script:App.Search.Incident.Control).Address | Should -Be 'm3@x.test'
        $script:Tab.LblDeliveredInfo.Text | Should -Be 'Asked 1 of 2 servers'
        @((& $script:LastJob 'Search').Request.Parameters.Mailbox).Count | Should -Be 3 -Because 'tracking narrows nothing'
    }

    It 'delivered, but not found in the mailbox comes first; a server without an answer is named' {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm1@x.test', 'm2@x.test'
        & $script:Track 'EX2' @() 'EX2 was not found'
        & $script:Bring 'Tracking' $null
        & $script:Has 'm1@x.test' @(& $script:Item); & $script:Has 'm2@x.test'; & $script:Has 'm3@x.test'
        & $script:Bring 'Search' $null
        Update-IncidentProgress
        @($script:Tab.GridDelivered.Items | ForEach-Object { "$($_['Recipient']) $($_['State'])" }) -join ',' | Should -Be 'm2@x.test delivered, but not found in the mailbox,m1@x.test found'
        "$($script:Tab.LblDeliveredInfo.Text)|$($script:Tab.LblDeliveredInfo.Tag)" | Should -Be '1 delivered, but not found in the mailbox. INCOMPLETE: no answer from EX2|Warning'
        & $script:Told 'Incident' 'Delivered to' | Should -Be 'Incomplete EX2: EX2 was not found'
    }

    It 'without the list of servers only the connected one is asked, and that is told' {
        & $script:Ready
        $script:AppState.Servers = @(); $script:AppState.ServersError = 'no right'
        & $script:Go
        @((& $script:LastJob 'Tracking').Request.Parameters.Control.Servers.Keys) -join ',' | Should -Be 'EX1'
        & $script:Track 'EX1' @()
        & $script:Bring 'Tracking' $null
        $script:Tab.LblDeliveredInfo.Text | Should -Be 'INCOMPLETE: the other servers are not known'
    }

    It 'a tracking job that fails leaves the search alone' {
        & $script:Ready
        & $script:Go
        & $script:Fail 'Tracking' 'broken'
        & $script:State | Should -Be 'Checked 0 of 3 mailboxes, found 0|Working|Stop'
        $script:Tab.LblDeliveredInfo.Text | Should -BeLike 'INCOMPLETE: broken*'
    }

    It 'Stop ends the tracking too, as incomplete' {
        & $script:Ready
        & $script:Go
        & $script:Click 'BtnStop'
        $script:Stopped | Should -Contain 'Message tracking on 2 server(s)'
        $script:Tab.LblDeliveredInfo.Text | Should -Be 'INCOMPLETE: stopped by the operator; EX1, EX2 not asked to the end'
        $script:Tab.LblNoDelivered.Text | Should -BeLike 'No delivery is known, and the list is not complete*'
    }

    It 'the deliveries are compared with the mailboxes that were searched, whatever happens to the list: <How>' -TestCases @(@{ How = 'read again' }, @{ How = 'another unit' }, @{ How = 'reconnect' }) {
        & $script:Ready
        & $script:Go
        foreach ($i in 1..3) { & $script:Has "m$i@x.test" }
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @()
        & $script:Bring 'Tracking' $null
        & $script:Bring 'Search' $null
        switch ($How) {
            'read again' { Update-MailboxList }
            'another unit' { $script:Tab.TxtUnit.Text = 'x.test/Other'; Update-MailboxList; & $script:Bring 'MailboxList' ([PSCustomObject]@{ Rows = @(); Map = @{}; Warnings = @() }) }
            'reconnect' { Set-AppDisconnected; Reset-IncidentServer; & $script:Online; Reset-IncidentServer }
        }
        Show-IncidentTables
        "$($script:Tab.GridDelivered.Items[0]['State'])|$($script:Tab.LblDeliveredInfo.Text)" | Should -BeLike 'delivered, but not found in the mailbox|1 delivered, but not found in the mailbox. All 2*'
        $script:Tab.LblDeliveredInfo.Tag | Should -Be 'Warning'
    }

    It 'with a subject beside the MessageId, not found may be only that' {
        & $script:Ready 1
        $script:Tab.TxtSubject.Text = 'pay'
        & $script:Go
        & $script:Has 'm1@x.test'
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @()
        & $script:Bring 'Tracking' $null
        & $script:Bring 'Search' $null
        "$($script:Tab.GridDelivered.Items[0]['State'])|$($script:Tab.LblDeliveredInfo.Text)" | Should -BeLike 'delivered, but not found with all conditions|1 delivered, but not found with all conditions.*'
    }

    It 'all mailboxes were read, a server did not answer: Ask again asks the servers and no mailbox, and is in the log' {
        & $script:Ready 1
        & $script:Go
        & $script:Has 'm1@x.test'
        $script:Tab.BtnAskAgain.Visibility | Should -Be 'Collapsed'
        & $script:Track 'EX1' @(); & $script:Track 'EX2' @() 'no answer'
        & $script:Bring 'Tracking' $null
        & $script:Bring 'Search' $null
        $script:Tab.BtnAskAgain.Visibility | Should -Be 'Visible'
        & $script:Click 'BtnAskAgain'
        "$(& $script:JobCount 'Tracking') $(& $script:JobCount 'Search') $($script:Tab.BtnAskAgain.Visibility)" | Should -Be '2 1 Collapsed'
        $script:OpLog[-1] | Should -Be 'Message tracking|Whole organization, 1 mailbox|STARTED|MessageId a@x.test; all servers again'
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @()
        & $script:Bring 'Tracking' $null
        $script:OpLog[-1] | Should -BeLike 'Message tracking|*|OK|All 2 servers have answered*; 1 deliveries'
        $script:Tab.BtnAskAgain.Visibility | Should -Be 'Collapsed'
    }

    It 'what a server has told stays until it answers again: <How>' -TestCases @(@{ How = 'BtnAskAgain' }, @{ How = 'BtnContinue' }) {
        & $script:Ready 1
        & $script:Go
        if ($How -eq 'BtnAskAgain') { & $script:Has 'm1@x.test' }
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @() 'no answer'
        & $script:Bring 'Tracking' $null
        if ($How -eq 'BtnAskAgain') { & $script:Bring 'Search' $null } else { & $script:Click 'BtnStop' }
        & $script:Click $How
        & $script:JobCount 'Tracking' | Should -Be 2
        $script:Tab.GridDelivered.Items.Count | Should -Be 1
        $c = $script:App.Incident.Tracking.Control
        function Get-MessageTrackingLog { throw 'still no answer' }
        Step-TrackingRead -Control $c -Ask $script:App.Incident.Tracking.Ask
        & $script:Bring 'Tracking' $null
        "$($script:Tab.GridDelivered.Items.Count) $($script:Tab.LblDeliveredInfo.Text)" | Should -BeLike '1 *INCOMPLETE: no answer from EX1, EX2'
        if ($How -eq 'BtnContinue') { & $script:Click 'BtnStop' }
        & $script:Go
        $script:App.Incident.Tracking.Rows.Count | Should -Be 0 -Because 'another search knows nothing of these'
    }

    It 'a server that is not in the list any more is named, its deliveries stay' {
        & $script:Ready 1
        & $script:Go
        & $script:Has 'm1@x.test'
        & $script:Track 'EX1' @() 'no answer'; & $script:Track 'EX2' 'm1@x.test'
        & $script:Bring 'Tracking' $null
        & $script:Bring 'Search' $null
        $script:AppState.Servers = @('EX1')
        & $script:Click 'BtnAskAgain'
        & $script:Track 'EX1' @()
        & $script:Bring 'Tracking' $null
        "$($script:Tab.GridDelivered.Items.Count) $($script:Tab.LblDeliveredInfo.Text)" | Should -BeLike '1 *INCOMPLETE: EX2 not asked to the end'
    }

    It 'a server that had not answered and has left the list is still a gap' {
        & $script:Ready 1
        & $script:Go
        & $script:Has 'm1@x.test'
        & $script:Track 'EX1' @(); & $script:Track 'EX2' @() 'no answer'
        & $script:Bring 'Tracking' $null
        & $script:Bring 'Search' $null
        $script:AppState.Servers = @('EX1')
        & $script:Click 'BtnAskAgain'
        & $script:Track 'EX1' @()
        & $script:Bring 'Tracking' $null
        $script:Tab.LblDeliveredInfo.Text | Should -Be 'INCOMPLETE: EX2 not asked to the end'
    }

    It 'Ask again without an entry in the log, or without a connection, does nothing: <How>' -TestCases @(@{ How = 'log' }, @{ How = 'connection' }) {
        & $script:Ready 1
        & $script:Go
        & $script:Fail 'Tracking' 'broken'
        if ($How -eq 'log') { $script:LogFails = 'STARTED' } else { $script:AppState.Connected = $false }
        & $script:Click 'BtnAskAgain'
        "$(& $script:JobCount 'Tracking') $($script:Tab.LblHint.Visibility)" | Should -Be '1 Visible'
    }

    It 'never two trackings at once: a new search stops the former one, Continue leaves it running' {
        & $script:Ready
        & $script:Go
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test' @() 'refused'; & $script:Has 'm3@x.test'
        & $script:Bring 'Search' $null
        & $script:Click 'BtnContinue'
        "$(& $script:JobCount 'Tracking') $($script:Stopped.Count)" | Should -Be '1 0'
        & $script:Has 'm2@x.test'
        & $script:Bring 'Search' $null
        $old = $script:App.Incident.Tracking.Control
        & $script:Go
        "$(& $script:JobCount 'Tracking') $($script:Stopped -join ',') $($old.Stop)" | Should -Be '2 Message tracking on 2 server(s) True'
    }

    It 'the first Connect does not read the incidents of this computer again, one after a search does' {
        & $script:OpenTab 'Incident'
        $was = & $script:JobCount 'IncidentList'
        & $script:Online; Reset-IncidentServer
        & $script:JobCount 'IncidentList' | Should -Be $was
        Update-MailboxList; & $script:Bring 'MailboxList' (& $script:List)
        & $script:Go
        & $script:Has 'm1@x.test'; & $script:Has 'm2@x.test'; & $script:Has 'm3@x.test'
        & $script:Bring 'Search' $null
        $was = & $script:JobCount 'IncidentList'
        & $script:Online 'EX9'; Reset-IncidentServer
        & $script:JobCount 'IncidentList' | Should -Be ($was + 1)
    }

    It 'what tracking has named goes first in Continue too' {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm3@x.test'; & $script:Track 'EX2' @()
        & $script:Bring 'Tracking' $null
        & $script:Click 'BtnStop'
        & $script:Click 'BtnContinue'
        (Get-NextMailbox -Control $script:App.Search.Incident.Control).Address | Should -Be 'm3@x.test'
    }

    It 'closing: the outcome of the search is in the log although the tracking fails' {
        & $script:Ready
        & $script:Go
        Mock Get-TrackingProblem { throw 'broken' }
        try { & $script:App.Tabs[0].Closing } catch {}
        $script:OpLog[-1] | Should -BeLike 'Search|*|STOPPED|*the window was closed'
    }

    It 'the jobs know their session: a list cut by a lost connection does not pass as whole' {
        Set-AsyncExchangeModule -Path 'mod1'
        $ExchangeReSearchLink = @{ Lost = '' }
        Mock Read-MailboxList { $script:Link = $Link }
        $r = New-MailboxListRequest -Unit 'u'; $with = $r.Parameters
        & $r.ScriptBlock @with
        [object]::ReferenceEquals($script:Link, $ExchangeReSearchLink) | Should -BeTrue
        Mock Read-TrackingServer { $script:Link = $Link }
        $script:Link = $null
        $r = New-TrackingRequest -Control (New-TrackingControl -Server 'EX1') -Ask ([PSCustomObject]@{ With = @{} }); $with = $r.Parameters
        & $r.ScriptBlock @with
        [object]::ReferenceEquals($script:Link, $ExchangeReSearchLink) | Should -BeTrue
        $r.Parameters.Init.Parameters.ExchangeReSearchRemoteModule | Should -Be 'mod1' -Because 'its threads ask Exchange'
        Set-AsyncExchangeModule -Path $null
    }

    It 'a slow list of deliveries puts off the next drawing too' {
        & $script:Ready
        & $script:Go
        Mock Show-IncidentDelivery { Start-Sleep -Milliseconds 300 }
        & $script:Has 'm1@x.test' @(& $script:Item)
        Show-IncidentTables
        ($script:App.Search.Incident.NextDraw - [datetime]::UtcNow).TotalSeconds | Should -BeGreaterThan 4
    }

    It 'a server that did not answer is asked again by Continue, though the tracking had ended by itself' {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @() 'no answer'
        & $script:Bring 'Tracking' $null
        & $script:Click 'BtnStop'
        & $script:Click 'BtnContinue'
        & $script:JobCount 'Tracking' | Should -Be 2
    }

    It 'Continue asks the servers again when the list was not complete, and only then' {
        & $script:Ready
        & $script:Go
        & $script:Click 'BtnStop'
        & $script:Click 'BtnContinue'
        & $script:JobCount 'Tracking' | Should -Be 2
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @()
        & $script:Bring 'Tracking' $null
        & $script:Click 'BtnStop'
        & $script:Click 'BtnContinue'
        & $script:JobCount 'Tracking' | Should -Be 2
        $script:Tab.GridDelivered.Items.Count | Should -Be 1
    }
}

Describe 'Find similar' {
    It 'enters sender and subject of <From> in place of the MessageId, and starts nothing' -TestCases @(@{ From = 'the first message' }, @{ From = 'a delivery' }) {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm1@x.test'
        & $script:Bring 'Tracking' $null
        if ($From -eq 'the first message') { $script:App.Incident.Tracking.Rows = @(); & $script:Has 'm1@x.test' @(& $script:Item) }
        & $script:Click 'BtnStop'
        $jobs = $script:Started.Count
        & $script:Click 'BtnSimilar'
        "$($script:Tab.TxtMessageId.Text)|$($script:Tab.TxtFrom.Text)|$($script:Tab.TxtSubject.Text)|$($script:Started.Count - $jobs)" | Should -Be '|s@x.test|Pay|0'
    }

    It 'without a message it says so' {
        & $script:Ready
        & $script:Click 'BtnSimilar'
        $script:Tab.LblHint.Text | Should -BeLike 'There is no message yet*'
    }

    It 'the chosen row goes before the first one' {
        & $script:Ready
        & $script:Go
        $other = & $script:Item 'i2'; $other.Subject = 'Other'
        & $script:Has 'm1@x.test' @(& $script:Item); & $script:Has 'm2@x.test' @($other)
        & $script:Click 'BtnStop'
        $script:Tab.GridMailboxes.SelectedItem = $script:Tab.GridMailboxes.Items[1]
        & $script:Click 'BtnSimilar'
        $script:Tab.TxtSubject.Text | Should -Be 'Other'
    }
}

Describe 'Files' {
    It 'the mailboxes go by a job with the choice of the table' {
        & $script:Ready
        & $script:Click 'BtnExport'
        $script:Boxes[-1] | Should -BeLike '*No data to export.'
        & $script:Go
        Mock Get-SavePath { 'f.csv' }
        $script:Tab.CmbShow.SelectedItem = 'Could not be checked'
        & $script:Click 'BtnExport'
        $p = (& $script:LastJob 'SearchExport').Request.Parameters
        "$($p.Show) $($p.Path)" | Should -Be 'NotChecked f.csv'
    }

    It 'a file is written through the guard against formulas, with a line for every message' {
        $r = New-MailboxResult -Address 'a@x.test'; $r.State = 'Checked'
        $i = & $script:Item; $i.Subject = '=cmd'; $r.Found = @($i, (& $script:Item 'i2'))
        $path = Join-Path $TestDrive 'out.csv'
        $request = New-SearchExportRequest -Progress @{ 'a@x.test' = $r } -Condition @{ MessageId = 'a@x.test' } -Show Found -Path $path
        $with = $request.Parameters
        & $request.ScriptBlock @with | Should -Be 2
        $rows = @(Import-Csv $path)
        "$($rows.Count) $($rows[0].Subject)" | Should -Be "2 '=cmd"
    }
}

Describe 'The file of the deliveries' {
    It 'has the zone in every row and names the servers that are missing' {
        & $script:Ready
        & $script:Go
        & $script:Track 'EX1' 'm1@x.test'; & $script:Track 'EX2' @() 'no answer'
        & $script:Bring 'Tracking' $null
        Mock Export-ShownData { $script:File = $Data }
        & $script:Click 'BtnExportDelivered'
        "$($script:File.Count) $($script:File[0].Recipient) $($script:File[1].Server) $($script:File[1].State)" | Should -Be '2 m1@x.test EX2 INCOMPLETE: no answer'
        $script:File[0].Delivered | Should -Match ' [+-]\d\d:\d\d$'
    }
}

Describe 'The tab Mailbox' {
    BeforeAll { $script:Open = { & $script:OpenTab 'Mailbox'; & $script:Online; $script:Tab.TxtMailbox.Text = ' who '; $script:Tab.TxtMessageId.Text = 'a@x.test' } }

    It 'needs one mailbox: <Text>' -TestCases @(@{ Text = '' }, @{ Text = 'a*' }, @{ Text = 'a@x.test;b@x.test' }) {
        & $script:Open
        $script:Tab.TxtMailbox.Text = $Text
        & $script:Click 'BtnSearch'
        "$($script:Tab.LblHint.Visibility) $(& $script:JobCount 'OneMailbox') $($script:OpLog.Count)" | Should -Be 'Visible 0 0'
    }

    It 'logs, searches, and shows exact and other messages apart' {
        & $script:Open
        & $script:Click 'BtnSearch'
        $script:OpLog[0] | Should -Be 'Search|who|STARTED|MessageId a@x.test; 1 mailbox; 1 at once; EWS mail.x.test'
        $c = $script:App.Search.Mailbox.Control
        & $script:Has 'who' @(& $script:Item) '' @(& $script:Item 'n' $false) 'Mailbox'
        $c.MessageRows = @(ConvertTo-MessageRow -Item @(& $script:Item) -Condition @{ MessageId = 'a@x.test' })
        $c.OtherRows = @(ConvertTo-MessageRow -Item @(& $script:Item 'n' $false) -Condition @{ MessageId = 'a@x.test' })
        & $script:Bring 'OneMailbox' $null
        Update-MailboxProgress
        & $script:State | Should -Be '1 message in 1 mailbox|Working|New search'
        "$($script:Tab.GridMessages.Items.Count) $($script:Tab.GridSimilar.Items.Count) $($script:Tab.PanelSimilar.Visibility) $($script:Tab.LblSimilar.Text)" | Should -Be '1 1 Visible Not the message: another MessageId that contains this one (1)'
        $script:OpLog[-1] | Should -BeLike 'Search|who|OK|1 message in 1 mailbox; found 1;*'
    }

    It 'a mailbox that could not be read is not empty, and what was found before stays in a retry' {
        & $script:Open
        & $script:Click 'BtnSearch'
        $script:App.Search.Mailbox.Control.MessageRows = @(ConvertTo-MessageRow -Item @(& $script:Item) -Condition @{ MessageId = 'a@x.test' })
        & $script:Has 'who' @(& $script:Item) 'refused' @() 'Mailbox'
        & $script:Bring 'OneMailbox' $null
        & $script:State | Should -Be '1 message in 1 mailbox, 1 could not be checked|Warning|Retry unchecked,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*Why: refused*'
        & $script:Told 'Mailbox' 'Mailboxes' | Should -Be 'Incomplete mail.x.test: refused (1 mailbox: who)'
        & $script:Click 'BtnContinue'
        $script:Tab.GridMessages.Items.Count | Should -Be 1
        (& $script:LastJob 'OneMailbox').Request.Parameters.Identity | Should -Be 'who'
    }

    It 'a message whose MessageId is cut is yellow when a MessageId was searched for: <Id>' -TestCases @(@{ Id = $true }, @{ Id = $false }) {
        & $script:Open
        if (-not $Id) { $script:Tab.TxtMessageId.Text = ''; $script:Tab.TxtSubject.Text = 'pay' }
        & $script:Click 'BtnSearch'
        $i = & $script:Item; $i.Cut = $true
        & $script:Has 'who' @($i) '' @() 'Mailbox'
        & $script:Bring 'OneMailbox' $null
        $script:Tab.StateBar.Tag | Should -Be $(if ($Id) { 'Warning' } else { 'Working' })
    }

    It 'the first message is chosen, and the choice of the operator stays' {
        & $script:Open
        & $script:Click 'BtnSearch'
        $two = @((& $script:Item 'i1'), (& $script:Item 'i2'))
        $script:App.Search.Mailbox.Control.MessageRows = @(ConvertTo-MessageRow -Item $two -Condition @{ MessageId = 'a@x.test' })
        Show-MailboxTab
        $script:Tab.GridMessages.SelectedItem['RowKey'] | Should -Be 'i1'
        $script:Tab.GridMessages.SelectedItem = $script:Tab.GridMessages.Items[1]
        Show-MailboxTab
        $script:Tab.GridMessages.SelectedItem['RowKey'] | Should -Be 'i2'
    }

    It 'the window closes, or the connection changes: <How>' -TestCases @(@{ How = 'closed'; Why = 'the window was closed' }, @{ How = 'disconnected'; Why = 'disconnected' }, @{ How = 'another server'; Why = 'the window has connected to EX9' }) {
        & $script:Open
        & $script:Click 'BtnSearch'
        switch ($How) {
            'closed' { & $script:App.Tabs[0].Closing }
            'disconnected' { Set-AppDisconnected; & $script:App.Tabs[0].Clear }
            'another server' { & $script:Online 'EX9'; & $script:App.Tabs[0].Clear }
        }
        $script:OpLog[-1] | Should -BeLike "Search|who|STOPPED|*$Why"
        $script:Stopped.Count | Should -Be 1
        & $script:State | Should -BeLike $(if ($How -eq 'another server') { 'Not searched yet||' } else { 'Search not finished: 1 mailbox not checked|Warning|*' })
    }

    It 'nothing found names the id; Stop is no empty mailbox' {
        & $script:Open
        & $script:Click 'BtnSearch'
        & $script:Click 'BtnStop'
        "$(& $script:State) $($script:Tab.LblNoMessages.Text)" | Should -Be 'Search not finished: 1 mailbox not checked|Warning|Continue,New search The mailbox was not checked, see above'
        & $script:Click 'BtnContinue'
        & $script:Has 'who' @() '' @() 'Mailbox'
        & $script:Bring 'OneMailbox' $null
        "$(& $script:State) $($script:Tab.LblDetail.Text)" | Should -BeLike 'Not found in 1 mailbox||New search Searched for: MessageId a@x.test. In who*'
    }
}

Describe 'What the pages do not have yet' {
    It 'no green in the pages themselves, all six steps, and the later buttons are off and say so' {
        foreach ($name in 'Incident', 'Mailbox') {
            $text = [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot "xaml/$name.xaml"))
            $text | Should -Not -Match 'Green|Success|BrushTextGood|Active'
            $xml = [xml]$text
            foreach ($b in $xml.SelectNodes("//*[local-name()='Button'][not(@*[local-name()='Name'])]")) { "$($b.IsEnabled) $($b.ToolTip)" | Should -Be 'False Not available in this version' -Because $b.Content }
        }
        $steps = $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Incident.xaml'))
        $steps = @($xml.SelectNodes("//*[local-name()='UniformGrid']/*"))
        @($steps | ForEach-Object { "$(($_.InnerXml -replace '(?s).*?Text="(\d)".*', '$1'))$($_.GetAttribute('IsEnabled'))" }) -join ',' | Should -Be '1,2,3,4,5,6'
    }
}
