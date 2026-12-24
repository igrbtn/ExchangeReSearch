# The step Plan of the tab Incident and the incidents that were left unfinished: what the page
# shows, what is written before what, and that opening one asks no server

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    # A window: with the folder of an earlier one it is the next start of the program
    $script:Window = {
        param([string]$Data, [string]$Tab = 'Incident')
        if (-not $Data) { & $script:LetGo }
        & $script:Reset
        $script:AppDataPath = if ($Data) { $Data } else { Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8)) }
        $root = [PSCustomObject]@{}
        $root | Add-Member ScriptMethod FindResource { param($k) $k }
        Mock Import-Xaml { $root }
        Mock Get-XamlElement { & $script:XamlUi $Tab }
        Mock Add-CellTip {}
        Mock Set-GridTable $script:FillGrid
        Mock Add-ShellTab $script:AddTab
        Mock Stop-AsyncJob { $true }
        Mock Send-EwsBytes { throw 'a server was asked' }
        & "Initialize-${Tab}Tab" -XamlRoot 'x'
        $script:Tab = $script:App.Ui[$Tab]
    }
    $script:Online = {
        param([string]$Server = 'EX1')
        Set-AppConnected -Server $Server
        $script:AppState.Servers = @($Server); $script:AppState.ServersError = ''
        $script:App.Ews = @{ Answer = [PSCustomObject]@{ Ok = $true; Address = 'https://mail.x.test/EWS/Exchange.asmx'; Text = '' }; Job = $null }
        Update-MailboxList
        $map = @{}
        $rows = @(foreach ($a in 'a@x.test', 'b@x.test', 'c@x.test') { $map[$a] = $a; [PSCustomObject]@{ Address = $a; HasArchive = $false; Fact = [PSCustomObject]@{ Guid = "g-$a"; Type = 'UserMailbox'; Hold = $(if ($a -like 'a*') { 'yes' } else { 'no' }); HoldKind = $(if ($a -like 'a*') { 'litigation hold' } else { '' }); Archive = 'no'; Dn = "CN=$a"; Why = ''; Alias = @($a) } } })
        & $script:Bring 'MailboxList' ([PSCustomObject]@{ Rows = $rows; Map = $map; Warnings = @() })
    }
    $script:Item = { param([string]$Id = 'i1', [bool]$Exact = $true) [PSCustomObject]@{ Mailbox = ''; ItemId = $Id; FolderId = 'F1'; FolderPath = '\Inbox'; Type = 'Message'; Exact = $Exact; Cut = $false; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 'Pay'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = ''; SearchKey = 'U0s=' } }
    $script:Has = {
        param([string]$Address, [array]$Found = @(), [string]$Bad, [array]$NotExact = @())
        $s = $script:App.Search.Incident
        foreach ($i in @($Found) + @($NotExact)) { if ($i) { $i.Mailbox = $Address } }
        $r = New-MailboxResult -Address $Address; $r.Found = $Found; $r.NotExact = $NotExact
        if ($Bad) { $r.Kind = 'Refused'; $r.Reason = $Bad } else { $r.State = 'Checked'; $r.Kind = ''; $r.Reason = '' }
        Save-MailboxResult -Control $s.Control -Progress $s.Progress -Key $Address -Result $r
    }
    # Two messages in a, one in b, c refuses
    $script:Searched = {
        param([switch]$Stop)
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Has 'a@x.test' @((& $script:Item 'i1'), (& $script:Item 'I1'))
        & $script:Has 'b@x.test' @(& $script:Item 'i2') -NotExact @(& $script:Item 'i9' $false)
        if ($Stop) { & $script:Click 'BtnStop' } else { & $script:Has 'c@x.test' -Bad 'access is denied'; & $script:Bring 'Search' $null; & $script:App.Tabs[0].Tick }
    }
    # The job of Make plan, here
    $script:RunPlan = {
        Mock Read-PlanMailbox { $h = [System.Collections.Hashtable]::new([StringComparer]::OrdinalIgnoreCase); foreach ($m in $Mailbox) { $h[$m.Address] = $m.Fact }; $h }
        $j = & $script:LastJob 'Plan'
        $with = $j.Request.Parameters.With
        try { $p = New-DeletionPlan @with } catch { & $j.OnError "$_" $j.State; return }
        & $j.OnComplete $p $j.State
    }
    $script:Planned = { & $script:Searched; & $script:Click 'BtnPlan'; & $script:RunPlan }
    $script:State = { $bar = "$($script:Tab.LblState.Text -replace '\d\d:\d\d', 'T')|$($script:Tab.StateBar.Tag)"; "$bar|$(@(foreach ($b in 'BtnStop', 'BtnContinue', 'BtnPlan', 'BtnShowPlan', 'BtnNewPlan', 'BtnSearchAgain', 'BtnBack', 'BtnNew') { if ($script:Tab[$b].Visibility -eq 'Visible') { $script:Tab[$b].Content } }) -join ',')" }
    $script:Areas = { @(foreach ($a in 'AreaSearch', 'AreaPlan', 'AreaUnfinished') { if ($script:Tab[$a].Visibility -eq 'Visible') { $a } }) -join ',' }
    $script:Journal = { $f = $script:App.Incident.Record.Folder; @([System.IO.File]::ReadAllText((Join-Path $f.Path 'journal.jsonl')) -split "`n" | Where-Object { $_ } | ConvertFrom-Json) }
    $script:Kinds = { (@(& $script:Journal | ForEach-Object { "$($_.type)$(if ($_.action) { " $($_.action)" })$(if ($_.result) { " $($_.result)" })" }) -join ', ') }
    # The window closes, or dies, and the program starts again in the same folder
    $script:Restart = {
        param([switch]$Killed)
        $data = $script:AppDataPath
        if ($Killed) { $script:App.Incident.Record.Folder.Lock.Dispose() } else { & $script:App.Tabs[0].Closing }
        & $script:Window $data
        & $script:ReadList
    }
    $script:ReadList = { & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot)) }
    $script:Open = {
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnOpen'
        $j = & $script:LastJob 'IncidentOpen'
        try { $a = Read-Incident -Path $j.Request.Parameters.Path } catch { & $j.OnError "$_" $j.State; return }
        & $j.OnComplete $a $j.State
    }
    $script:LetGo = { foreach ($f in $script:App.Incident.Record.Folder, $script:App.Incident.Opening) { if ($f) { Close-Incident -Incident $f } } }
    $script:PlanFile = { $script:App.Incident.Record.Plan.Path }
}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'A search is in the folder of its incident' {
    AfterEach { & $script:LetGo }

    It 'the entry is there before the first question, the outcome after it' {
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Kinds | Should -Be 'INCIDENT, INTENT Search'
        $e = @(& $script:Journal)[1]
        "$($e.total)|$($e.server)|$($e.ews)|$($e.condition.messageId)" | Should -Be '3|EX1|mail.x.test|a@x.test'
        foreach ($a in 'a', 'b', 'c') { & $script:Has "$a@x.test" }
        & $script:Bring 'Search' $null
        & $script:Kinds | Should -Be 'INCIDENT, INTENT Search, RESULT Search OK'
    }

    It 'without the entry nothing is asked, and the log says FAILED' {
        & $script:Window; & $script:Online
        Mock Add-IncidentEntry { throw 'The journal of the incident cannot be written: disk full' }
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:JobCount 'Search' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Not searched.*disk full*'
        $script:OpLog[-1] | Should -BeLike 'Search|*|FAILED|*disk full*'
    }

    It 'a result that cannot be written is told and does not hide what was found' {
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        foreach ($a in 'a', 'b', 'c') { & $script:Has "$a@x.test" @(& $script:Item "i$a") }
        Mock Write-IncidentFile { throw 'disk full' }
        & $script:Bring 'Search' $null
        $script:Tab.LblState.Text | Should -BeLike '3 messages in 3 mailboxes*'
        $script:Tab.LblDetail.Text | Should -BeLike '*not in the folder of the incident*disk full*'
    }

    It 'a folder others can read is named on the page' {
        Mock Get-FolderWarning { 'The folder can be read by others: D\Users' }
        & $script:Searched
        $script:Tab.LblDetail.Text | Should -BeLike '*can be read by others: D\Users*'
        & $script:Click 'BtnPlan'; & $script:RunPlan
        $script:Tab.LblDetail.Text | Should -BeLike '*can be read by others: D\Users*'
    }
}

Describe 'The forwarded message' {
    AfterEach { & $script:LetGo }

    It 'is told beside the result of a search by MessageId, and only there' {
        & $script:Window; & $script:Online
        $script:Tab.LblForwarded.Visibility | Should -Be 'Collapsed'
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        $script:Tab.LblForwarded.Visibility | Should -Be 'Collapsed'
        & $script:Click 'BtnStop'
        "$($script:Tab.LblForwarded.Visibility)|$($script:Tab.LblForwarded.Text)" | Should -Be 'Visible|A message forwarded or redirected by a rule has a new MessageId and is not found here. Use Find similar.'
        $script:Tab.TxtMessageId.Text = ''; $script:Tab.TxtSubject.Text = 'Pay'
        & $script:Click 'BtnSearch'; & $script:Click 'BtnStop'
        $script:Tab.LblForwarded.Visibility | Should -Be 'Collapsed'
    }

    It 'on the tab Mailbox too, where there is no Find similar' {
        Get-ForwardHint -Tab 'Mailbox' -Search @{ Phase = 'Ended'; Condition = @{ MessageId = 'a' } } | Should -BeLike '*new MessageId*Search for its sender and subject.'
        [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Mailbox.xaml')) | Should -Match 'x:Name="LblForwarded"'
    }
}

Describe 'Make plan' {
    AfterEach { & $script:LetGo }

    It 'is offered for a search that has ended with a message, not while it runs and not for none' {
        & $script:Window; & $script:Online
        & $script:State | Should -Not -BeLike '*Make plan*'
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Has 'a@x.test'
        & $script:State | Should -Not -BeLike '*Make plan*'
        & $script:Click 'BtnStop'
        & $script:State | Should -Not -BeLike '*Make plan*'
        & $script:Searched -Stop
        & $script:State | Should -BeLike '*|Continue,Make plan,New search'
    }

    It 'both entries come before the work, and the plan counts when it is in the journal' {
        & $script:Searched
        & $script:Click 'BtnPlan'
        $script:OpLog[-1] | Should -BeLike 'Plan|INC-* plan 1|STARTED|*nothing is copied or deleted'
        & $script:Kinds | Should -BeLike '*, INTENT Plan'
        $script:Tab.BtnPlan.Visibility | Should -Be 'Collapsed'
        $script:Tab.BtnSearch.IsEnabled | Should -BeFalse
        & $script:RunPlan
        & $script:Kinds | Should -BeLike '*, INTENT Plan, PLAN'
        $script:OpLog[-1] | Should -BeLike 'Plan|INC-* plan 1|OK|3 messages in 2 mailboxes. Valid until *on hold 1;*not read 1;*similar 1;*SHA-256 *'
    }

    It 'what it is made of is named: the outcome of the search, its age, doubt and quarantine' {
        & $script:Searched
        $s = $script:App.Search.Incident
        $s.Doubt = 'The list may not be complete'
        $s.Map['quar@x.test'] = 'q@x.test'
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        & $script:Click 'BtnPlan'
        (& $script:LastJob 'Plan').Request.Parameters.With.Quarantine | Should -Be 'q@x.test'
        & $script:RunPlan
        $all = @(& $script:Journal)
        $n = @($all | Where-Object { $_.type -eq 'RESULT' -and $_.action -eq 'Search' })[0].n
        $e = @($all | Where-Object { $_.type -eq 'PLAN' })[0]
        "$($e.searchResult)|$($e.doubt)|$($e.quarantine)|$(@($all | Where-Object { $_.type -eq 'INTENT' -and $_.action -eq 'Plan' })[0].searchResult)" | Should -Be "$n|The list may not be complete|quar@x.test|$n"
        ConvertTo-UtcTime $e.searched | Should -Be (ConvertTo-UtcTime @($s.Parts.Values)[0].started)
        # The file of the search has the time of its part, and each mailbox names the part
        $f = Read-IncidentFile -Path (Join-Path $script:App.Incident.Record.Folder.Path 'search-001.jsonl') -Kind 'search'
        "$(@($f.Fact.parts).Count) $($f.Fact.parts[0].search) $($f.Fact.parts[0].started) $(@($f.Rows | Where-Object address -EQ 'a@x.test')[0].part)" | Should -Be "1 1 $($e.searched) 1"
        # The quarantine is another one now, or none
        & $script:State | Should -BeLike '3 messages*'
        Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }
        $script:App.Incident.Record.NextLook = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        & $script:State | Should -BeLike 'The plan is out of date: the quarantine mailbox is other@x.test now, and it was quar@x.test*'
    }

    It 'the quarantine mailbox is never in it, whatever name the settings have for it' {
        & $script:Searched
        $script:App.Search.Incident.Map['quar@x.test'] = 'a@x.test'
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        & $script:Click 'BtnPlan'; & $script:RunPlan
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made.*a@x.test is the quarantine mailbox*'
    }

    It 'is refused from a search that is older than the limit, and the page says so before' {
        & $script:Searched
        $script:Tab.LblDetail.Text | Should -BeLike '*Results of a search begun at 20*, less than a minute ago*'
        $script:Tab.LblDetail.Text | Should -Not -BeLike '*search again*'
        foreach ($x in $script:App.Search.Incident.Parts.Values) { $x.started = $x.ended = Format-UtcTime ([datetime]::UtcNow.AddMinutes(-245)); $x.uptime -= 245 * 60 }
        # The page counts on by itself
        $script:App.Incident.Record.NextAge = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        $script:Tab.LblDetail.Text | Should -BeLike '*4 h 5 min ago. A plan needs one begun less than 4 hours ago (Settings): search again*'
        & $script:Click 'BtnPlan'; & $script:RunPlan
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made. This search began at *less than 4 hours ago. Search again. If a search itself takes that long, raise this limit in Settings*'
        Save-AppSettings @{ SearchValidHours = 5 }
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:State | Should -BeLike '3 messages*'
        $script:Tab.LblDetail.Text | Should -BeLike '*Search begun at 20*, 4 h 5 min before the plan*'
    }

    It 'the age counts from before the first mailbox was read' {
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        $was = Get-UptimeSec
        & $script:Click 'BtnSearch'
        $asked = [datetime]::UtcNow; $up = Get-UptimeSec
        Start-Sleep -Milliseconds 1200
        foreach ($a in 'a', 'b', 'c') { & $script:Has "$a@x.test" @(& $script:Item "i$a") }
        & $script:Bring 'Search' $null
        $part = @($script:App.Search.Incident.Parts.Values)[0]
        ConvertTo-UtcTime $part.started | Should -BeLessOrEqual $asked
        $part.uptime | Should -BeGreaterOrEqual $was
        $part.uptime | Should -BeLessOrEqual $up
        ((ConvertTo-UtcTime $part.ended) - (ConvertTo-UtcTime $part.started)).TotalSeconds | Should -BeGreaterThan 1.1
    }

    It 'is refused when the outcome of the search is not in the folder' {
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        foreach ($a in 'a', 'b', 'c') { & $script:Has "$a@x.test" @(& $script:Item "i$a") }
        Mock Write-IncidentFile { throw 'disk full' }
        & $script:Bring 'Search' $null
        & $script:Click 'BtnPlan'
        & $script:JobCount 'Plan' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made. What was found is not written in the folder of the incident*'
    }

    It 'while it is made: no other search, no other ticks' {
        & $script:Planned
        $script:Tab.GridPlan.IsEnabled | Should -BeTrue
        $script:Tab.GridPlan.Items[1]['Include'] = $false
        & $script:Click 'BtnNewPlan'
        $script:Tab.GridPlan.IsEnabled | Should -BeFalse
        Start-Incident
        & $script:JobCount 'Search' | Should -Be 1
        & $script:RunPlan
        $script:Tab.GridPlan.IsEnabled | Should -BeTrue
    }

    It 'a new connection stops the job, and both logs say so: <Name>' -TestCases @(@{ Name = 'the first plan'; Second = $false }, @{ Name = 'a second one'; Second = $true }) {
        if ($Second) {
            & $script:Planned
            $script:Tab.GridPlan.Items[1]['Include'] = $false
            & $script:Click 'BtnNewPlan'
        } else { & $script:Searched; & $script:Click 'BtnPlan' }
        $path = $script:App.Incident.Record.Folder.Path
        Set-AppConnected -Server 'EX2'
        & $script:App.Tabs[0].Clear
        Should -Invoke Stop-AsyncJob -ParameterFilter { $Job -and $Job.Name -like "*plan $(1 + $Second)*" }
        $script:App.Incident.Record.Making | Should -BeNullOrEmpty
        $kinds = ((Read-IncidentJournal -Path $path).Entries | Select-Object -Last 3 | ForEach-Object { "$($_.type) $($_.action) $($_.result)".Trim() }) -join ', '
        $kinds | Should -Be "INTENT Plan, RESULT Plan FAILED, $(if ($Second) { 'EXPIRED' } else { 'CLOSED' })"
        @($script:OpLog | Where-Object { $_ -like 'Plan|*' })[-1] | Should -BeLike 'Plan|*|FAILED|stopped: *'
    }

    It 'does not begin without its entry: <Name>' -TestCases @(@{ Name = 'operator log' }, @{ Name = 'journal' }) {
        & $script:Searched
        if ($Name -eq 'operator log') { $script:LogFails = 'STARTED' } else { Mock Add-IncidentEntry { throw 'disk full' } }
        & $script:Click 'BtnPlan'
        & $script:JobCount 'Plan' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made.*'
        if ($Name -eq 'journal') { $script:OpLog[-1] | Should -BeLike 'Plan|*|FAILED|disk full*' }
    }

    It 'a plan that is not in the journal is none' {
        & $script:Searched
        & $script:Click 'BtnPlan'
        Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'PLAN' }
        & $script:RunPlan
        $script:App.Incident.Record.Plan | Should -BeNullOrEmpty
        & $script:Kinds | Should -BeLike '*, RESULT Plan FAILED'
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made. disk full*'
    }

    It 'a refusal is told whole and written' {
        & $script:Searched
        $script:App.Search.Incident.Progress['b@x.test'].Found[0].ItemId = ''
        & $script:Click 'BtnPlan'; & $script:RunPlan
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made.*without its id*'
        $script:OpLog[-1] | Should -BeLike 'Plan|*|FAILED|*'
        & $script:State | Should -BeLike '*Make plan*'
    }

    It 'is not made on another server than the search' {
        & $script:Searched
        $script:AppState.Server = 'EX2'
        & $script:Click 'BtnPlan'
        & $script:JobCount 'Plan' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*found on EX1*connected to EX2*'
    }

    It 'closing the window stops it, and both logs say so' {
        & $script:Searched
        & $script:Click 'BtnPlan'
        $path = $script:App.Incident.Record.Folder.Path
        & $script:App.Tabs[0].Closing
        $script:OpLog[-1] | Should -BeLike 'Plan|*|FAILED|stopped: the window was closed'
        ((Read-IncidentJournal -Path $path).Entries | Select-Object -Last 2 | ForEach-Object type) -join ',' | Should -Be 'RESULT,CLOSED'
    }

    It 'the time comes from the settings' {
        & $script:Searched
        Save-AppSettings @{ PlanValidMinutes = 42 }
        & $script:Click 'BtnPlan'; & $script:RunPlan
        $f = $script:App.Incident.Record.Plan.Fact
        ((ConvertTo-UtcTime $f.until) - (ConvertTo-UtcTime $f.made)).TotalMinutes | Should -Be 42
    }
}

Describe 'The page of a plan' {
    AfterEach { & $script:LetGo }

    It 'Plan ready: text, colour, buttons, both tables, and the conditions are fixed' {
        & $script:Planned
        & $script:State | Should -Be '3 messages in 2 mailboxes. Valid until T|Warning|Back to the search,New search'
        & $script:Areas | Should -Be 'AreaPlan'
        "$($script:Tab.AreaFields.IsEnabled) $($script:Tab.AreaScope.Visibility)" | Should -Be 'False Collapsed'
        (@($script:Tab.GridPlan.Items | ForEach-Object { "$($_['Include']) $($_['Mailbox']) $($_['Messages']) $($_['Hold'])" }) -join ', ') | Should -Be 'True a@x.test 2 yes: litigation hold, True b@x.test 1 no'
        $n = @{}; foreach ($r in $script:Tab.GridNumbers.Items) { $n[$r['Name']] = $r['Value'] }
        "$($n['Messages'])/$($n['Mailboxes with them'])/$($n['On hold'])/$($n['Could not be checked'])/$($n['Similar, not in the plan'])" | Should -Be '3/2/1, the hold copy stays/1/1'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 mailbox could not be checked*'
        $script:Tab.LblPlan.Text | Should -BeLike 'Plan 1 of INC-*'
    }

    It 'what the search found and the plan leaves out is told: Recoverable Items' {
        & $script:Searched
        $script:App.Search.Incident.Progress['b@x.test'].Found[0].InRecoverable = $true
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:State | Should -BeLike '2 messages in 1 mailbox*'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message in Recoverable Items not in the plan*'
    }

    It 'the tables below a plan are filled in later turns, one in each, or at once on the way back' {
        & $script:Planned
        Mock Show-IncidentMailbox { }
        Mock Show-IncidentDelivery { }
        Show-IncidentTables
        Should -Invoke Show-IncidentMailbox -Times 0 -Exactly
        $script:App.Incident.Record.NextLook = [datetime]::UtcNow.AddHours(1)
        Update-IncidentPlan
        Should -Invoke Show-IncidentMailbox -Times 1 -Exactly
        Should -Invoke Show-IncidentDelivery -Times 0 -Exactly
        Update-IncidentPlan; Update-IncidentPlan
        Should -Invoke Show-IncidentMailbox -Times 1 -Exactly
        Should -Invoke Show-IncidentDelivery -Times 1 -Exactly
        Show-IncidentTables
        & $script:Click 'BtnBack'
        Should -Invoke Show-IncidentMailbox -Times 2 -Exactly
        Should -Invoke Show-IncidentDelivery -Times 2 -Exactly
    }

    It 'what is left out, held back or in doubt is told in words' {
        & $script:Planned
        $f = $script:App.Incident.Record.Plan.Fact
        $c = $f.counts
        $c.leftOut = 1; $c.leftOutMessages = 2; $c.leftOutNotRead = 1; $c.notMail = 3; $c.calendar = 1; $c.calendarHeld = 2; $f.doubt = 'The list may not be complete'
        Show-IncidentPlan
        $t = $script:Tab.LblDetail.Text
        foreach ($say in '1 mailbox left out by you with 2 messages, 1 of them could not be checked', '3 messages not in the plan: a contact, a task or the like, not mail', '1 calendar entry of the invitation among them', '2 calendar entries held back: somebody else than the sender of the invitation has called the meeting*', 'The list may not be complete', '1 mailbox could not be checked: the message may be there too') { @($t -split "`n" | Where-Object { $_ -like $say }).Count | Should -Be 1 -Because $say }
    }

    It 'other ticks change nothing of the plan: a new one with the next number, and the old file stays' {
        & $script:Planned
        $old = & $script:PlanFile
        $sum = (Get-FileHash $old).Hash
        $script:Tab.GridPlan.Items[1]['Include'] = $false
        & $script:App.Tabs[0].Tick
        & $script:State | Should -Be '3 messages in 2 mailboxes. Valid until T|Warning|Make new plan,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*A plan is never changed*'
        $script:Tab.GridPlan.Items[1]['Include'] = $true
        & $script:App.Tabs[0].Tick
        & $script:State | Should -Not -BeLike '*Make new plan*'
        $script:Tab.GridPlan.Items[1]['Include'] = $false
        & $script:Click 'BtnNewPlan'; & $script:RunPlan
        & $script:State | Should -BeLike '2 messages in 1 mailbox*'
        $script:Tab.LblPlan.Text | Should -BeLike 'Plan 2 of INC-*'
        (Get-FileHash $old).Hash | Should -Be $sum
        (@($script:Tab.GridPlan.Items | ForEach-Object { "$($_['Include'])" }) -join ',') | Should -Be 'True,False'
        @(& $script:Journal | Where-Object { $_.action -eq 'Plan' })[-1].leftOut | Should -Be 'b@x.test'
        # A mailbox can come back
        $script:Tab.GridPlan.Items[1]['Include'] = $true
        & $script:App.Tabs[0].Tick
        & $script:State | Should -BeLike '*Make new plan*'
    }

    It 'Plan expired: <Name>' -TestCases @(
        @{ Name = 'its time is over'; Do = { $script:App.Incident.Record.Plan.Fact.until = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-1)); $script:App.Incident.Record.Plan.Fact.made = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-3)) }; Say = 'it was valid until T' }
        @{ Name = 'another server'; Do = { $script:AppState.Server = 'EX2' }; Say = 'the window is connected to EX2, and it was made on EX1' }
        @{ Name = 'another EWS address'; Do = { $script:App.Ews.Answer.Address = 'https://other.x.test/EWS/Exchange.asmx' }; Say = 'mailboxes are read through other.x.test now*' }
        @{ Name = 'the file was edited'; Do = { $f = & $script:PlanFile; [System.IO.File]::WriteAllText($f, [System.IO.File]::ReadAllText($f).Replace('"I1"', '"I9"') + ' ') }; Say = 'plan-001.jsonl was changed or damaged*' }
        @{ Name = 'the file is gone'; Do = { [System.IO.File]::Delete((& $script:PlanFile)) }; Say = 'plan-001.jsonl cannot be read*' }
    ) {
        & $script:Planned
        & $Do
        $script:App.Incident.Record.NextLook = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        & $script:State | Should -BeLike "The plan is out of date: $Say. Search again|Warning|Search again,Back to the search,New search"
        @(& $script:Journal)[-1].type | Should -Be 'EXPIRED'
        $script:App.Ui.Shell.LblStatus.Text | Should -BeLike 'Incident: The plan is out of date: *'
        # And it stays so
        $count = @(& $script:Journal).Count
        $script:AppState.Server = 'EX1'
        $script:App.Incident.Record.NextLook = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        & $script:State | Should -BeLike 'The plan is out of date*'
        @(& $script:Journal).Count | Should -Be $count
    }

    It 'an edit that leaves size and time of the file alone is found before the next use' {
        & $script:Planned
        $f = & $script:PlanFile
        $at = (Get-Item $f).LastWriteTimeUtc
        [System.IO.File]::WriteAllText($f, [System.IO.File]::ReadAllText($f).Replace('"I1"', '"I9"'))
        [System.IO.File]::SetLastWriteTimeUtc($f, $at)
        $script:Tab.GridPlan.Items[1]['Include'] = $false
        & $script:Click 'BtnNewPlan'
        & $script:JobCount 'Plan' | Should -Be 1
        & $script:State | Should -BeLike 'The plan is out of date: plan-001.jsonl was changed*'
    }

    It 'other conditions on the page make it out of date' {
        & $script:Planned
        & $script:Click 'BtnBack'
        "$(& $script:Areas) $($script:Tab.AreaFields.IsEnabled) $($script:Tab.AreaScope.Visibility)" | Should -Be 'AreaSearch True Visible'
        & $script:State | Should -BeLike '*Show plan*'
        & $script:Click 'BtnShowPlan'
        & $script:State | Should -BeLike '3 messages in 2 mailboxes*'
        & $script:Click 'BtnBack'
        $script:Tab.TxtMessageId.Text = '<b@x.test>'
        & $script:Click 'BtnShowPlan'
        & $script:State | Should -BeLike 'The plan is out of date: the conditions of the search were changed. Search again|Warning|*'
    }

    It 'a new connection to another server keeps the page and says why' {
        & $script:Planned
        Set-AppConnected -Server 'EX2'
        & $script:App.Tabs[0].Clear
        & $script:State | Should -BeLike 'The plan is out of date: the window is connected to EX2*'
        & $script:Areas | Should -Be 'AreaPlan'
    }

    It 'New search says at the bottom that nothing is searched' {
        & $script:Planned
        & $script:Click 'BtnNew'
        $script:Ui.LblStatus.Text | Should -BeLike 'Incident: Not searched yet*'
    }

    It 'Search again starts a search in the same incident and lets go of the plan' {
        & $script:Planned
        $number = $script:App.Incident.Record.Folder.Number
        Start-Incident
        & $script:Kinds | Should -BeLike '*, PLAN, EXPIRED, INTENT Search'
        @(& $script:Journal | Where-Object type -EQ 'EXPIRED')[0].reason | Should -Be 'a new search was started'
        @(& $script:Journal)[-1].before | Should -Be 0
        & $script:JobCount 'Search' | Should -Be 2
        & $script:Areas | Should -Be 'AreaSearch'
        $script:App.Incident.Record.Folder.Number | Should -Be $number
        $script:App.Incident.Record.Plan | Should -BeNullOrEmpty
    }

    It 'the list is written from the file of the plan, and not from an edited one' {
        & $script:Planned
        Mock Get-SavePath { 'out.csv' }
        & $script:Click 'BtnExportPlan'
        $j = & $script:LastJob 'PlanExport'
        "$($j.Request.Parameters.PlanPath)|$($j.Request.Parameters.Sha256)" | Should -Be "$(& $script:PlanFile)|$($script:App.Incident.Record.Plan.Sha256)"
        $j.Request.Parameters.Reason | Should -BeNullOrEmpty
        # Out of date while the dialog was open
        Mock Get-SavePath { $script:AppState.Server = 'EX2'; 'out.csv' }
        & $script:Click 'BtnExportPlan'
        (& $script:LastJob 'PlanExport').Request.Parameters.Reason | Should -BeLike 'the window is connected to EX2*'
        [System.IO.File]::AppendAllText((& $script:PlanFile), ' ')
        & $j.OnError 'plan-001.jsonl was changed' $j.State
        & $script:State | Should -BeLike 'The plan is out of date*'
    }

    It 'copy and delete is off and says why' {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Incident.xaml'))
        $b = @($xml.SelectNodes("//*[local-name()='Button'][@Content='Copy to quarantine and delete...']"))
        $b.Count | Should -Be 1
        $b[0].IsEnabled | Should -Be 'False'
        $xml.OuterXml | Should -Match 'Not available in this version: it only reads'
    }
}

Describe 'After a restart' {
    AfterEach { & $script:LetGo }

    It 'a plan that was ready is in the list, and opening it asks no server: closed <Closed>' -TestCases @(@{ Closed = $true }, @{ Closed = $false }) {
        & $script:Planned
        & $script:Restart -Killed:(-not $Closed)
        & $script:Areas | Should -Be 'AreaUnfinished'
        $script:Tab.LblUnfinished.Text | Should -Be 'Not finished (1)'
        $script:Tab.GridUnfinished.Items[0]['State'] -replace '\d\d:\d\d', 'T' | Should -Be '3 messages in 2 mailboxes. Valid until T'
        & $script:Open
        & $script:State | Should -BeLike '3 messages in 2 mailboxes. Valid until T|Warning|*'
        $script:Tab.TxtMessageId.Text | Should -Be '<a@x.test>'
        (@($script:Started | ForEach-Object { $_.Request.Slot }) -join ',') | Should -Be 'IncidentList,IncidentOpen'
        Should -Invoke Send-EwsBytes -Times 0 -Exactly
        $script:AppState.Connected | Should -BeFalse
        # And the conditions on the page are those of the plan
        & $script:Click 'BtnBack'; & $script:Click 'BtnShowPlan'
        & $script:State | Should -BeLike '3 messages in 2 mailboxes*'
    }

    It 'the journal goes on where it ended, and what the search knew is known: number, doubt, keys' {
        & $script:Searched
        $script:App.Search.Incident.Doubt = 'x'
        $script:App.Incident.Record.Search.Outcome | Should -Be 3
        & $script:Restart
        & $script:Open
        # INCIDENT, INTENT, RESULT, CLOSED
        $script:App.Incident.Record.Folder.Next | Should -Be 5
        $script:App.Incident.Record.Search.Outcome | Should -Be 3
        & $script:Online
        & $script:Click 'BtnPlan'; & $script:RunPlan
        (Read-IncidentJournal -Path $script:App.Incident.Record.Folder.Path).Damage | Should -BeNullOrEmpty
    }

    It 'the doubt about the list of mailboxes comes back' {
        & $script:Window; & $script:Online
        $list = $script:App.Incident.List.Answer
        $list.Warnings = @('x')
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        $doubt = $script:App.Search.Incident.Doubt
        $doubt | Should -Not -BeNullOrEmpty
        foreach ($a in 'a', 'b', 'c') { & $script:Has "$a@x.test" @(& $script:Item "i$a") }
        & $script:Bring 'Search' $null
        & $script:Restart; & $script:Open
        $script:App.Search.Incident.Doubt | Should -Be $doubt
    }

    It 'an entry without its end: cut off when it is opened or taken off the list, and it goes on' {
        & $script:Planned
        $path = $script:App.Incident.Record.Folder.Path
        & $script:Restart
        [System.IO.File]::AppendAllText((Join-Path $path 'journal.jsonl'), '{"v":1,"n"')
        & $script:Open
        & $script:State | Should -BeLike 'The plan is out of date: the last entry of its journal was written only in part*'
        (Read-IncidentJournal -Path $path).Damage | Should -BeNullOrEmpty
        & $script:Kinds | Should -BeLike '*CLOSED, CUT*'
        & $script:Restart
        [System.IO.File]::AppendAllText((Join-Path $path 'journal.jsonl'), '{"v":1,"n"')
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnTakeOff'
        ((Read-IncidentJournal -Path $path).Entries | Select-Object -Last 2 | ForEach-Object type) -join ',' | Should -Be 'CUT,ENDED'
    }

    It 'stopped, gone on, killed, a plan of what was there: it can be opened again and goes on' {
        & $script:Searched -Stop
        & $script:Restart; & $script:Open; & $script:Online
        & $script:Click 'BtnContinue'
        & $script:Restart -Killed; & $script:Open; & $script:Online
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:State | Should -BeLike '3 messages in 2 mailboxes. Valid until T|*'
        & $script:Restart
        $script:Tab.GridUnfinished.Items[0]['State'] | Should -BeLike '3 messages in 2 mailboxes. Valid until *'
        & $script:Open
        $script:App.Incident.Record.Folder.Damage | Should -BeNullOrEmpty
        & $script:State | Should -BeLike '3 messages in 2 mailboxes. Valid until T|*'
        & $script:Online
        $n = & $script:JobCount 'Search'
        & $script:Click 'BtnBack'; & $script:Click 'BtnContinue'
        & $script:JobCount 'Search' | Should -Be ($n + 1)
    }

    It 'a copy of a folder is looked at only: opening and taking off write nothing into it' {
        & $script:Planned
        $path = $script:App.Incident.Record.Folder.Path
        & $script:Restart
        $copy = Join-Path (Split-Path $path) 'INC-2099-0001'
        Copy-Item $path $copy -Recurse
        $file = Join-Path $copy 'journal.jsonl'
        [System.IO.File]::AppendAllText($file, '{"v":1,"n"')
        $was = "$((Get-Item $file).Length) $((Get-ChildItem $copy).Count)"
        & $script:ReadList
        $script:Tab.GridUnfinished.Items[0]['Incident'] | Should -Be 'INC-2099-0001'
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnTakeOff'
        $script:Tab.LblHint.Text | Should -BeLike 'INC-2099-0001 was not taken off the list: this is a copy of the folder of INC-*It stays in the list*'
        & $script:Open
        $script:App.Incident.Record.Folder.Damage | Should -BeLike 'this is a copy of the folder of INC-*'
        & $script:LetGo
        "$((Get-Item $file).Length) $((Get-ChildItem $copy).Count)" | Should -Be $was
    }

    It 'damage that the job finds makes the incident one to look at only' {
        & $script:Planned; & $script:Restart
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnOpen'
        $j = & $script:LastJob 'IncidentOpen'
        $a = Read-Incident -Path $j.Request.Parameters.Path
        $a.Story.Damage = 'the plan in entry 5 of the journal is not of the search before it'
        & $j.OnComplete $a $j.State
        { Add-IncidentEntry -Incident $script:App.Incident.Record.Folder -Type CLOSED } | Should -Throw '*is not of the search before it*'
    }

    It 'a search that was started meanwhile is not replaced by the opened one' {
        & $script:Planned; & $script:Restart
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnOpen'
        $j = & $script:LastJob 'IncidentOpen'
        $a = Read-Incident -Path $j.Request.Parameters.Path
        & $script:Online
        $script:Tab.TxtMessageId.Text = '<b@x.test>'
        & $script:Click 'BtnSearch'
        & $j.OnComplete $a $j.State
        "$($script:App.Search.Incident.Phase) $($script:App.Search.Incident.Condition.MessageId)" | Should -Be 'Running b@x.test'
    }

    It 'in a damaged incident there is no plan and nothing goes on' {
        & $script:Searched -Stop
        $path = $script:App.Incident.Record.Folder.Path
        & $script:Restart
        [System.IO.File]::AppendAllText((Join-Path $path 'journal.jsonl'), "x`n")
        & $script:Open
        $size = (Get-Item (Join-Path $path 'journal.jsonl')).Length
        & $script:Online
        & $script:Click 'BtnPlan'
        & $script:JobCount 'Plan' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'No plan was made. The incident INC-* can only be looked at*'
        & $script:Click 'BtnContinue'
        & $script:JobCount 'Search' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*can only be looked at*'
        (Get-Item (Join-Path $path 'journal.jsonl')).Length | Should -Be $size
        $script:App.Incident.Record.Folder.Path | Should -Be $path
    }

    It 'what was out of date stays so' {
        & $script:Planned
        Set-PlanExpired -Reason 'the window was connected to EX2'
        & $script:Restart
        & $script:Open
        & $script:State | Should -BeLike 'The plan is out of date: the window was connected to EX2. Search again|Warning|*'
    }

    It 'a stopped search can go on, on its own server only' {
        & $script:Searched -Stop
        & $script:Restart
        $script:Tab.GridUnfinished.Items[0]['State'] | Should -Be 'Search not finished: 1 mailbox not checked'
        & $script:Open
        & $script:State | Should -BeLike '*|Continue,Make plan,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*Opened from INC-*searched at*'
        & $script:Online 'EX2'
        & $script:Click 'BtnContinue'
        & $script:JobCount 'Search' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*made on EX1*connected to EX2*'
        $script:AppState.Server = 'EX1'
        # The start fails after its entry: the page still has what it had
        $n = @(& $script:Journal | Where-Object { $_.type -eq 'RESULT' })[0].n
        $script:StartFails = 'no runspace'
        & $script:Click 'BtnContinue'
        $script:StartFails = ''
        $script:Tab.LblHint.Text | Should -BeLike 'Not searched. no runspace*'
        $script:App.Incident.Record.Search.Outcome | Should -Be $n
        & $script:Click 'BtnContinue'
        @(& $script:Journal)[-1].before | Should -Be $n
        $script:App.Incident.Record.Search.Outcome | Should -Be 0
        @($script:OpLog | Where-Object { $_ -like 'Search|*|STARTED|*' })[-1] | Should -BeLike '*; again, the 1 not checked of 3 mailboxes;*'
        & $script:JobCount 'Tracking' | Should -Be 1
        & $script:Has 'c@x.test'
        & $script:Bring 'Search' $null
        # Each mailbox keeps the time of the part that has read it
        $s = $script:App.Search.Incident
        "$($s.Progress['a@x.test'].Part)|$($s.Progress['c@x.test'].Part)|$(@($s.Parts.Keys | Sort-Object) -join ',')" | Should -Be '1|2|1,2'
        & $script:App.Tabs[0].Tick
        $script:Tab.LblDetail.Text | Should -BeLike '*The oldest results are of a search begun at 20*'
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:State | Should -BeLike '3 messages in 2 mailboxes*'
        # An invitation or a second run does not make the conditions other ones
        & $script:Click 'BtnBack'; & $script:Click 'BtnShowPlan'
        & $script:State | Should -BeLike '3 messages in 2 mailboxes*'
    }

    It 'an opened incident brings its table along, and one that changed since is not shown from it' {
        & $script:Planned; & $script:Restart; & $script:Open
        & $script:Click 'BtnBack'
        $script:Rows = { @($script:Tab.GridMailboxes.Items | ForEach-Object { "$($_['Mailbox'])" }) -join ',' }
        $from = & $script:Rows
        $from | Should -Be 'a@x.test,b@x.test'
        $script:Tab.LblMailboxes.Text | Should -Be 'With the message (2)'
        Mock Get-MailboxRow { [PSCustomObject]@{ Rows = @(); Total = 0 } }
        Show-IncidentMailbox
        Should -Invoke Get-MailboxRow -Times 0 -Exactly
        & $script:Rows | Should -Be $from
        $script:App.Search.Incident.Control.Changes++
        Show-IncidentMailbox
        Should -Invoke Get-MailboxRow -Times 1 -Exactly
        $script:App.Search.Incident.Control.Changes--
        $script:Tab.CmbShow.SelectedItem = 'Similar messages'
        Show-IncidentMailbox
        Should -Invoke Get-MailboxRow -Times 2 -Exactly
    }

    It 'killed while it searched: opened as not finished, never as nothing found' {
        & $script:Window; & $script:Online
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Restart -Killed
        & $script:Open
        $script:Tab.LblState.Text | Should -BeLike '*3 *not checked*'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
    }

    It 'a second window cannot open or take off what the first has open' {
        & $script:Planned
        $first = $script:App.Incident.Record.Folder
        & $script:Window $script:AppDataPath
        & $script:ReadList
        $script:Tab.GridUnfinished.Items[0]['Why'] | Should -Be 'another window has this incident open'
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnOpen'
        & $script:JobCount 'IncidentOpen' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'INC-* was not opened: another window has this incident open'
        & $script:Click 'BtnTakeOff'
        $script:Tab.LblHint.Text | Should -BeLike 'INC-* was not taken off the list: another window has this incident open'
        Close-Incident -Incident $first
    }

    It 'taking one off the list writes that and removes no file' {
        & $script:Planned
        $path = $script:App.Incident.Record.Folder.Path
        $files = (Get-ChildItem $path | ForEach-Object Name) -join ','
        & $script:Restart
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnTakeOff'
        & $script:ReadList
        "$(@($script:Tab.GridUnfinished.Items).Count) $(& $script:Areas)" | Should -Be '0 AreaSearch'
        (Get-ChildItem $path | ForEach-Object Name) -join ',' | Should -Be $files
        $script:OpLog[-1] | Should -BeLike 'Take off the list|INC-*|OK|*'
    }

    It 'a damaged plan file: the numbers of the journal, out of date, no table' {
        & $script:Planned
        $f = & $script:PlanFile
        & $script:Restart
        [System.IO.File]::WriteAllText($f, 'x')
        & $script:Open
        & $script:State | Should -BeLike 'The plan is out of date: plan-001.jsonl *Search again|Warning|*'
        @($script:Tab.GridPlan.Items).Count | Should -Be 0
    }

    It 'a plan whose file cannot be read as a plan is out of date, also when its sum fits' {
        & $script:Planned; & $script:Restart
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnOpen'
        $j = & $script:LastJob 'IncidentOpen'
        $a = Read-Incident -Path $j.Request.Parameters.Path
        $a.Plan = $null; $a.PlanError = 'plan-001.jsonl has a line of a kind this version does not know: x'
        & $j.OnComplete $a $j.State
        & $script:State | Should -BeLike 'The plan is out of date: plan-001.jsonl has a line of a kind this version does not know: x. Search again|Warning|*'
    }

    It 'a damaged journal can be looked at: nothing is added, and a new search has a folder of its own' {
        & $script:Planned
        $path = $script:App.Incident.Record.Folder.Path
        & $script:Restart
        [System.IO.File]::AppendAllText((Join-Path $path 'journal.jsonl'), "x`n")
        & $script:ReadList
        "$($script:Tab.LblUnfinishedInfo.Tag)|$($script:Tab.LblUnfinishedInfo.Text)" | Should -BeLike 'Warning|INC-*: line * of the journal is damaged*'
        & $script:Told 'Incident' 'Not finished' | Should -BeLike '*of the journal is damaged*'
        & $script:Open
        & $script:State | Should -BeLike 'The plan is out of date: line * of the journal is damaged*'
        $size = (Get-Item (Join-Path $path 'journal.jsonl')).Length
        & $script:Online
        & $script:Click 'BtnSearchAgain'
        (Get-Item (Join-Path $path 'journal.jsonl')).Length | Should -Be $size
        $script:App.Incident.Record.Folder.Path | Should -Not -Be $path
    }

    It 'a folder that cannot be read is told, not shown as no incident' {
        & $script:Window
        & $script:Fail 'IncidentList' 'access is denied'
        & $script:Areas | Should -Be 'AreaUnfinished'
        $script:Tab.LblUnfinishedInfo.Text | Should -BeLike 'The incidents that are not finished are not known: access is denied'
    }
}
