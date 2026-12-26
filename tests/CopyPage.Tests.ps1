# The step Quarantine copy of the tab Incident: what is checked and asked before it, what is
# written before what, Stop, Continue, closing the window meanwhile, and the next start

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }

    # A window waits for its turn: what is put off runs with & $script:Later
    $script:WithWindow = {
        $script:Put = New-Object System.Collections.ArrayList
        $script:Asked = @()
        $script:Yes = $true
        $script:Closes = 0
        $d = [PSCustomObject]@{}
        $d | Add-Member ScriptMethod BeginInvoke { param($Do, $With) $null = $script:Put.Add(@{ Do = $Do; With = $With }) }
        $script:App.Window | Add-Member NoteProperty Dispatcher $d -Force
        $script:App.Window | Add-Member ScriptMethod Close { $script:Closes++ } -Force
        Mock Show-Question { $script:Asked += $Question; if ($script:Yes -is [scriptblock]) { & $script:Yes } else { $script:Yes } }
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
    }
    $script:Later = { $all = @($script:Put); $script:Put.Clear(); foreach ($p in $all) { if ($p.With) { $p.Do.Invoke($p.With[0]) } else { $p.Do.Invoke() } } }
    # A plan of three messages, the quarantine set, and the messages in their mailboxes
    $script:Ready = {
        & $script:Window; & $script:Online
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Has 'a@x.test' @((& $script:Item 'i1'), (& $script:Item 'I1'))
        & $script:Has 'b@x.test' @(& $script:Item 'i2')
        & $script:Has 'c@x.test' -Bad 'access is denied'
        & $script:Bring 'Search' $null
        & $script:App.Tabs[0].Tick
        & $script:Click 'BtnPlan'
        & $script:RunPlan
        & $script:NewCopyBox
        & $script:AddMail 'a@x.test' 'i1'; & $script:AddMail 'a@x.test' 'I1'; & $script:AddMail 'b@x.test' 'i2'
        & $script:WithWindow
    }
    $script:GoodAnswer = [PSCustomObject]@{ Ok = $true; Messages = 3; Mailboxes = 2; Bytes = 3MB; Rows = @([PSCustomObject]@{ Name = 'Quota of the quarantine'; State = 'Unknown'; Text = 'not known whether 3.0 MB fit' }) }
    # From the button to the answer of the operator
    $script:Ask = { param([string]$Button = 'BtnCopy', $Answer = $script:GoodAnswer) & $script:Click $Button; & $script:Bring 'CopyCheck' $Answer; & $script:Later }
    $script:RunJob = { @($script:Started | Where-Object { $_.Request.Name -match '^(Quarantine copy|Check copies) ' })[-1] }
    # The job of the copies, here
    $script:DoRun = {
        $j = & $script:RunJob
        $with = $j.Request.Parameters
        try { Invoke-PlanCopy @with } catch { & $j.OnError "$_" $j.State; return }
        & $j.OnComplete $null $j.State
    }
    $script:Look = {
        $b = @(foreach ($n in 'BtnCopy', 'BtnStopCopy', 'BtnCheckUnknown', 'BtnContinueCopy', 'BtnNewPlan', 'BtnBack', 'BtnNew') { if ($script:Tab[$n].Visibility -eq 'Visible') { "$($script:Tab[$n].Content)$(if ($script:Tab[$n].IsEnabled -eq $false) { ' (off)' })" } }) -join ','
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)|$b"
    }
    $script:Runs = { @($script:Started | Where-Object { $_.Request.Name -match '^(Quarantine copy|Check copies) ' }).Count }
}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'Before the copy' {
    AfterEach { & $script:LetGo }

    It 'looks first, then asks for number, size and target, and says that the messages stay' {
        & $script:Ready
        $script:Tab.BtnCopy.Visibility | Should -Be 'Visible'
        & $script:Click 'BtnCopy'
        $with = (& $script:LastJob 'CopyCheck').Request.Parameters.With
        "$($with.Quarantine)|$($with.Left -join ',')|$($with.Sha256 -ceq $script:App.Incident.Record.Plan.Sha256)|$($with.Except)" | Should -Be "quar@x.test|1,2,3|True|$(Get-CopyFolderName -Incident $script:App.Incident.Record.Plan.Fact.incident -Plan 1 -Sha256 $with.Sha256)"
        $script:Tab.LblHint.Text | Should -BeLike '*Nothing is copied yet'
        $script:Tab.GridPlan.IsEnabled | Should -BeFalse
        & $script:Runs | Should -Be 0
        $script:Yes = $false
        & $script:Bring 'CopyCheck' $script:GoodAnswer
        # Not from the callback of a job
        $script:Asked.Count | Should -Be 0
        & $script:Later
        $q = $script:Asked[0]
        "$($q.Heading)|$($q.Yes)|$($q.No)" | Should -Be 'Copy 3 messages to the quarantine mailbox?|Copy 3 messages|Cancel'
        (@($q.Rows | ForEach-Object { "$($_.Name)=$($_.Text)$(if ($_.Level) { " [$($_.Level)]" })" }) -join '; ') | Should -Be "Messages=3 messages from 2 mailboxes; Size=3.0 MB; To=quar@x.test, folder $($with.Except); Quota of the quarantine=not known whether 3.0 MB fit [Warning]"
        $q.Note | Should -Be 'Each copy is read again and compared with its message. The messages stay in the mailboxes as they are.'
        ($q | ConvertTo-Json -Depth 5) | Should -Not -Match 'delet|remov|clean'
        # No: nothing has begun, and the plan is as it was
        & $script:Runs | Should -Be 0
        & $script:Kinds | Should -Not -Match 'CONFIRMED'
        $script:Tab.GridPlan.IsEnabled | Should -BeTrue
    }

    It 'a check that failed is shown in the same window, and there is nothing to agree to' {
        & $script:Ready
        & $script:Ask 'BtnCopy' ([PSCustomObject]@{ Ok = $false; Messages = 3; Mailboxes = 2; Bytes = 1; Rows = @([PSCustomObject]@{ Name = 'Can be written to'; State = 'Stop'; Text = 'no' }) })
        "$($script:Asked[0].Heading)|$($script:Asked[0].Yes)|$($script:Asked[0].No)|$($script:Asked[0].Rows[-1].Level)" | Should -Be 'The copy cannot be started||Close|Error'
        # Not even when the window says yes
        & $script:Runs | Should -Be 0
    }

    It 'nothing is asked or started: <Name>' -TestCases @(
        @{ Name = 'the file of the plan was changed'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' ') }; Say = '*SHA-256 is another one*' }
        @{ Name = 'the settings name another quarantine'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' } }; Say = '*the quarantine mailbox is other@x.test now*' }
        @{ Name = 'the time of the plan is over'; Do = { $f = $script:App.Incident.Record.Plan.Fact; $f.uptime = $f.uptime - 3600; $f.until = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-1)) }; Say = 'Nothing was copied*' }
        @{ Name = 'no connection'; Do = { $script:AppState.Connected = $false }; Say = 'Nothing was copied. Connect to a server first' }
        @{ Name = 'the ticks are others'; Do = { $script:Tab.GridPlan.Items[1]['Include'] = $false }; Say = '*Press Make new plan' }
    ) {
        & $script:Ready
        & $Do
        & $script:Click 'BtnCopy'
        & $script:JobCount 'CopyCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Say
    }

    It 'the plan is compared again right before the first copy: <Name>' -TestCases @(
        @{ Name = 'its file was changed while the question was open'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' '); $true }; Say = '*SHA-256 is another one*' }
        @{ Name = 'the quarantine was changed'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }; Say = '*other@x.test*' }
    ) {
        & $script:Ready
        $script:Yes = $Do
        & $script:Ask
        & $script:Runs | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Say
        & $script:Kinds | Should -Not -Match 'CONFIRMED'
    }

    It 'both logs come before the first copy: <Name>' -TestCases @(@{ Name = 'in this order' }, @{ Name = 'operator log' }, @{ Name = 'journal' }) {
        & $script:Ready
        if ($Name -eq 'operator log') { $script:LogFails = 'STARTED' } elseif ($Name -eq 'journal') { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'CONFIRMED' } }
        & $script:Ask
        if ($Name -eq 'in this order') {
            (@($script:Order | Select-Object -Last 2) -join ', ') | Should -BeLike 'log Quarantine copy INC-* plan 1 STARTED, Quarantine copy INC-* plan 1'
            # Of the connection of that click
            (& $script:RunJob).Stamp | Should -Not -BeNullOrEmpty
            $e = @(& $script:Journal)[-1]
            "$($e.type) $($e.plan) $($e.run) $($e.messages) $($e.quarantine) $($e.check)" | Should -Be 'CONFIRMED 1 1 3 quar@x.test False'
            $script:OpLog[-1] | Should -BeLike '*|STARTED|3 messages, 3.0 MB in quar@x.test, folder INC-* plan 001 *; SHA-256 of the plan *'
            return
        }
        & $script:Runs | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was copied.*'
        if ($Name -eq 'journal') { $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|FAILED|disk full*' }
        # And the plan can be used as before
        $script:App.Incident.Record.Copy | Should -BeNullOrEmpty
    }

    It 'only on the server of the plan' {
        & $script:Ready
        & $script:Online 'EX2'
        & $script:Click 'BtnCopy'
        & $script:JobCount 'CopyCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was copied. The plan was made on EX1, and the window is connected to EX2'
    }

    It 'an incident that can only be looked at starts nothing' {
        & $script:Ready
        $script:App.Incident.Record.Folder.Damage = 'an entry of a later version'
        Request-PlanCopy
        & $script:JobCount 'CopyCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*can only be looked at: an entry of a later version'
    }

    It 'a quarantine that was changed between the question and the run stops it' {
        & $script:Ready
        Mock Assert-CopyStart {}
        $script:Yes = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }
        & $script:Ask
        & $script:Runs | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*changed in Settings meanwhile'
    }

    It 'an answer for an incident that is not on the page any more asks nothing' {
        & $script:Ready
        & $script:Click 'BtnCopy'
        $script:App.Incident.Record.Asking = $null
        & $script:Bring 'CopyCheck' $script:GoodAnswer
        & $script:Later
        $script:Asked.Count | Should -Be 0
    }
}

Describe 'While it copies and after it' {
    AfterEach { & $script:LetGo }

    It 'Copying, then Copied: blue, with the list and both numbers' {
        & $script:Ready
        & $script:Ask
        & $script:Look | Should -Be 'Copied and checked 0 of 3|Working|Stop'
        $script:Tab.GridPlan.Visibility | Should -Be 'Collapsed'
        $script:Tab.BtnSearch.IsEnabled | Should -BeFalse
        & $script:DoRun
        & $script:Look | Should -Be '3 messages copied and checked. Nothing is deleted: they are still in the mailboxes|Working|Back to the search,New search'
        $script:Tab.GridCopies.Items.Count | Should -Be 3
        $row = $script:Tab.GridCopies.Items[0]
        "$($row['Mailbox']) $($row['Outcome'])" | Should -Be 'a@x.test Copied and checked'
        (@($script:Tab.GridNumbers.Items | Where-Object { $_['Name'] -in 'Copied and checked', 'Messages in the quarantine folder', 'Copies in the list' } | ForEach-Object { $_['Value'] }) -join ' ') | Should -Be '3 3 3'
        $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|OK|3 messages copied and checked*in the quarantine folder 3, in the list 3*copies-001.jsonl SHA-256*'
    }

    It 'what is wrong stands first, and with many messages the tables come with the next tick' {
        & $script:Ready
        & $script:Ask
        & $script:DoRun
        $c = $script:App.Incident.Record.Copy
        Set-CopyOutcome -Control $c.Control -Outcome (New-CopyOutcome -No 3 -Outcome FAILED -Reason 'x')
        @((Get-CopyRow -Control $c.Control).Rows | ForEach-Object No) -join ',' | Should -Be '3,1,2'
        @((Get-CopyRow -Control $c.Control -Most 2).Rows | ForEach-Object No) -join ',' | Should -Be '3,1'
        Set-CopyOutcome -Control $c.Control -Outcome (New-CopyOutcome -No 3 -Outcome OK)
        @((Get-CopyRow -Control $c.Control).Rows | ForEach-Object No) -join ',' | Should -Be '1,2,3'
        $most = $script:CopyMostRows; $once = $script:CopyAtOnce; $running = $script:CopyMostRunning
        try {
            $script:CopyAtOnce = 2
            $script:Tab.GridCopies.Items = @()
            Show-PlanCopy
            $script:Tab.GridCopies.Items.Count | Should -Be 0 -Because 'also when all rows are shown'
            $c.Later = $false; $c.NextDraw = [datetime]::MinValue
            $script:CopyMostRows = 2
            $script:Tab.GridCopies.Items = @()
            Show-PlanCopy
            $script:Tab.GridCopies.Items.Count | Should -Be 0
            # A tick that was waiting already
            & $script:App.Tabs[0].Tick
            $script:Tab.GridCopies.Items.Count | Should -Be 0
            $c.NextDraw | Should -BeLessThan ([datetime]::UtcNow.AddSeconds(1))
            $c.NextDraw = [datetime]::MinValue
            & $script:App.Tabs[0].Tick
            $script:Tab.GridCopies.Items.Count | Should -Be 2
            $script:Tab.LblPlanInfo.Text | Should -Be 'Only 2 of 3 are shown, the exported list has all'
            # Fewer while it runs: they are drawn every two seconds then
            $script:CopyMostRunning = 1
            $c.Phase = 'Running'; $c.Drawn = -1; $c.NextDraw = [datetime]::MinValue
            & $script:App.Tabs[0].Tick
            $c.NextDraw = [datetime]::MinValue
            & $script:App.Tabs[0].Tick
            $script:Tab.GridCopies.Items.Count | Should -Be 1
            # The same rows are not drawn again, others are
            $script:Tab.GridCopies.Items = @()
            $again = { $c.Drawn = -1; $c.Later = $true; $c.NextDraw = [datetime]::MinValue; & $script:App.Tabs[0].Tick; $script:Tab.GridCopies.Items.Count }
            & $again | Should -Be 0
            Set-CopyOutcome -Control $c.Control -Outcome (New-CopyOutcome -No 1 -Outcome FAILED -Reason 'x')
            & $again | Should -Be 1
            # Only the reason is another one
            $script:Tab.GridCopies.Items = @()
            & $again | Should -Be 0
            Set-CopyOutcome -Control $c.Control -Outcome (New-CopyOutcome -No 1 -Outcome FAILED -Reason 'y')
            & $again | Should -Be 1
            $script:Tab.GridCopies.Items[0]['Reason'] | Should -Be 'y'
        } finally { $script:CopyMostRows = $most; $script:CopyAtOnce = $once; $script:CopyMostRunning = $running; $c.Phase = 'Ended' }
    }

    It 'the list of the copies names also the messages that were never read: <Name>' -TestCases @(
        @{ Name = 'gone'; Do = { $script:Mail.RemoveAt(2) }; Is = 'OK,OK,MOVED OR GONE' }
        @{ Name = 'not started after Stop'; Do = { $script:Hook.ExportItems = { & $script:Click 'BtnStopCopy' } }; Is = 'OK,NOT STARTED,NOT STARTED' }
        @{ Name = 'refused before it was read'; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'b@*') { 'ErrorAccessDenied' } } }; Is = 'OK,OK,FAILED' }
    ) {
        & $script:Ready
        & $script:Ask
        & $Do
        & $script:DoRun
        $r = $script:App.Incident.Record
        $c = $r.Copy.Control
        $list = @((Read-IncidentFile -Path (Join-Path $r.Folder.Path $c.File) -Kind 'copies' -Sha256 $c.Sha256).Rows)
        ($list | ForEach-Object outcome) -join ',' | Should -Be $Is
        $of = { param($Rows) @($Rows | ForEach-Object { "$($_.no) $($_.mailbox) $($_.folder) $($_.messageId) $($_.searchKey)" }) -join ', ' }
        & $of $list | Should -BeExactly (& $of @((Read-IncidentFile -Path $r.Plan.Path -Kind 'plan' -Sha256 $r.Plan.Sha256).Rows | Where-Object t -CEQ 'item'))
        foreach ($l in $list) { $l.messageId | Should -Be '<a@x.test>'; $l.searchKey | Should -Not -BeNullOrEmpty }
    }

    It 'while the table is put off, the rows of another plan do not stand under the name of this one' {
        & $script:Ready
        & $script:Ask
        & $script:DoRun
        $r = $script:App.Incident.Record
        $r.Copy.Control.Rows.Count | Should -Be 3
        $once = $script:CopyAtOnce
        try {
            $script:CopyAtOnce = 2
            $script:Tab.LblPlanInfo.Text = 'Only 3 of 9 are shown'
            # Continue of the same plan keeps them
            $r.Copy = New-CopyRecord -Control $r.Copy.Control -Run 2
            Show-Incident
            "$($r.Copy.Later) $($script:Tab.GridCopies.Items.Count) $($script:Tab.LblPlanInfo.Text)" | Should -Be 'True 3 Only 3 of 9 are shown'
            $r.Copy = New-CopyRecord -Control $r.Copy.Control -Run 1
            $r.Plan.Sha256 = 'f' * 64
            Show-Incident
            "$($r.Copy.Later) $($script:Tab.GridCopies.Items.Count) $($script:Tab.GridNumbers.Items.Count) '$($script:Tab.LblPlanInfo.Text)'" | Should -Be "True 0 0 ''"
            $r.Copy.NextDraw = [datetime]::MinValue
            & $script:App.Tabs[0].Tick
            $script:Tab.GridCopies.Items.Count | Should -Be 3
        } finally { $script:CopyAtOnce = $once }
    }

    It 'Copy incomplete: named, red, and Retry copy asks for the rest only' {
        & $script:Ready
        $script:Hook.UploadItems = { if ((@($script:Calls | Where-Object { $_ -like 'UploadItems*' }).Count) -eq 2) { 'mime:other' } }
        & $script:Ask
        & $script:DoRun
        & $script:Look | Should -Be '1 message has no proven copy and will not be deleted|Error|Retry copy,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 copy in the quarantine differs from its message and stays there: this program deletes nothing*'
        $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|INCOMPLETE|*copies that differ 1*'
        & $script:Click 'BtnContinueCopy'
        (& $script:LastJob 'CopyCheck').Request.Parameters.With.Left -join ',' | Should -Be '2'
        & $script:Bring 'CopyCheck' $script:GoodAnswer
        & $script:Later
        & $script:DoRun
        & $script:Look | Should -BeLike '3 messages copied and checked*'
        $script:Quar.Items.Count | Should -Be 4
    }

    It 'Stop: Interrupted, the time of the plan does not count any more, Continue does the rest' {
        & $script:Ready
        & $script:Ask
        $script:Hook.ExportItems = { & $script:Click 'BtnStopCopy' }
        & $script:DoRun
        & $script:Look | Should -Be 'Interrupted: 1 copied, 2 not started, 0 unknown|Warning|Continue,Back to the search,New search'
        $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|STOPPED|*stopped by the operator'
        $script:Hook.Clear()
        $f = $script:App.Incident.Record.Plan.Fact; $f.uptime = $f.uptime - 7200; foreach ($n in 'made', 'until') { $f.$n = Format-UtcTime (ConvertTo-UtcTime $f.$n).AddHours(-2) }
        # What is wrong now may be right later: the copies are there, and the plan is not lost
        Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }
        & $script:Click 'BtnContinueCopy'
        $script:Tab.LblHint.Text | Should -BeLike '*the quarantine mailbox is other@x.test now*'
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        & $script:Ask 'BtnContinueCopy'
        & $script:DoRun
        $script:Tab.LblHint.Text | Should -BeNullOrEmpty
        $script:Quar.Items.Count | Should -Be 3
        & $script:Kinds | Should -Not -Match 'EXPIRED'
        & $script:Look | Should -BeLike '3 messages copied and checked*'
        (@(& $script:Journal | Where-Object type -EQ 'CONFIRMED' | ForEach-Object run) -join ',') | Should -Be '1,2'
    }

    It 'the bar of the state has a colour of its own for <Level>, and none is green' -TestCases @(@{ Level = 'Working' }, @{ Level = 'Warning' }, @{ Level = 'Error' }) {
        $style = @(([xml](Get-Content "$script:GuiRoot/xaml/Theme.xaml" -Raw)).GetElementsByTagName('Style') | Where-Object { $_.Key -ceq 'StateBar' })[0]
        $set = @($style.'Style.Triggers'.Trigger | Where-Object { $_.Property -ceq 'Tag' -and $_.Value -ceq $Level }).Setter
        @($set | ForEach-Object { $_.Value }) -join ' ' | Should -Be "{DynamicResource BrushBack$Level} {DynamicResource BrushText$Level}"
    }

    It 'the columns of the copies fit into the narrowest window without a scroll bar' {
        $grid = @(([xml](Get-Content "$script:GuiRoot/xaml/Incident.xaml" -Raw)).GetElementsByTagName('DataGrid') | Where-Object { $_.Name -ceq 'GridCopies' })[0]
        $col = @($grid.'DataGrid.Columns'.DataGridTextColumn)
        $fixed = ($col | Where-Object { $_.Width -notlike '*`*' } | ForEach-Object { [double]$_.Width } | Measure-Object -Sum).Sum
        $stars = ($col | Where-Object { $_.Width -like '*`*' } | ForEach-Object { [double]$_.Width.TrimEnd('*') } | Measure-Object -Sum).Sum
        # 1920 pixels at 150% leave 852 for the table. WPF gives back nothing for a column held at its least width
        foreach ($c in $col | Where-Object { $_.Width -like '*`*' }) { [double]$c.Width.TrimEnd('*') * (852 - $fixed) / $stars | Should -BeGreaterOrEqual ([double]$c.MinWidth) -Because $c.Header }
    }

    It 'a folder that was not counted has a button to count it again' {
        & $script:Ready
        $script:Hook.FindFolder = { if ($script:Quar.Items.Count -eq 3) { 'silent' } }
        & $script:Ask
        & $script:DoRun
        $script:Hook.Clear()
        & $script:Look | Should -BeLike '3 messages copied and checked, but the quarantine folder could not be counted*|Warning|Check copies,Back*'
        & $script:Click 'BtnCheckUnknown'
        $script:OpLog[-1] | Should -BeLike 'Check copies|*|STARTED|looking at the copies in *'
        & $script:Look | Should -BeLike 'Looking at the copies in the quarantine|Working|Stop*'
        & $script:DoRun
        & $script:Look | Should -BeLike '3 messages copied and checked. Nothing is deleted*|Working|Back*'
        @($script:Calls | Where-Object { $_ -like 'UploadItems*' }).Count | Should -Be 3
    }

    It 'Check unknown only looks, and nobody is asked for it' {
        & $script:Ready
        $script:Hook.UploadItems = { 'silent' }
        & $script:Ask
        & $script:DoRun
        $script:Hook.Clear()
        & $script:Look | Should -BeLike 'Interrupted: 0 copied, *Warning|Check unknown,Continue,*'
        $n = @($script:Calls | Where-Object { $_ -like 'UploadItems*' }).Count
        & $script:Click 'BtnCheckUnknown'
        $script:Asked.Count | Should -Be 1
        $script:OpLog[-1] | Should -BeLike 'Check copies|*|STARTED|looking for * without a known outcome*'
        & $script:DoRun
        @($script:Calls | Where-Object { $_ -like 'UploadItems*' }).Count | Should -Be $n
        @(& $script:Journal | Where-Object type -EQ 'CONFIRMED')[-1].check | Should -BeTrue
    }

    It 'a run that fails says why and can go on' {
        & $script:Ready
        & $script:Ask
        $j = & $script:RunJob
        & $j.OnError 'the job broke' $j.State
        & $script:Look | Should -Be 'Interrupted: 0 copied, 3 not started, 0 unknown|Warning|Continue,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*the job broke*'
        $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|FAILED|*the job broke'
    }

    It 'nothing else begins on the page meanwhile, whoever asks' {
        & $script:Ready
        & $script:Ask
        $r = $script:App.Incident.Record
        $before = "$($script:Started.Count) $(& $script:Kinds)"
        $search = $script:App.Search.Incident
        Start-Incident; Resume-Incident; Clear-Incident; Start-IncidentPlan; Request-PlanCopy; Start-CopyCheck
        [object]::ReferenceEquals($script:App.Incident.Record, $r) | Should -BeTrue
        [object]::ReferenceEquals($script:App.Search.Incident, $search) | Should -BeTrue
        $r.Copy.Control.Stop | Should -BeFalse
        "$($script:Started.Count) $(& $script:Kinds)" | Should -Be $before
        $script:Tab.LblHint.Text | Should -BeNullOrEmpty
        # And not while the question is open either
        $r.Copy = $null; $r.Asking = @{}
        Start-Incident; Resume-Incident; Clear-Incident; Start-IncidentPlan; Request-PlanCopy
        "$($script:Started.Count) $(& $script:Kinds)" | Should -Be $before
        [object]::ReferenceEquals($script:App.Incident.Record, $r) | Should -BeTrue
        $r.Asking = $null
    }

    It 'an incident a later version went on with: not known, and nothing to press' {
        & $script:Ready
        & $script:Ask
        & $script:DoRun
        $script:App.Incident.Record.Folder.Damage = 'entry 9 has an action this version does not know'
        Show-Incident
        & $script:Look | Should -Be 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged|Warning|Back to the search,New search'
    }

    It 'Stop during the last message: the log says OK' {
        & $script:Ready
        & $script:Ask
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 2) { & $script:Click 'BtnStopCopy' } }
        & $script:DoRun
        & $script:Look | Should -BeLike '3 messages copied and checked*|Working|*'
        $script:OpLog[-1] | Should -BeLike 'Quarantine copy|*|OK|*'
    }

    It 'a new connection lets the message at hand end' {
        & $script:Ready
        & $script:Ask
        Set-AppConnected -Server 'EX2'
        & $script:App.Tabs[0].Clear
        $c = $script:App.Incident.Record.Copy
        "$($c.Phase) $($c.Control.Stop)" | Should -Be 'Running True'
        Should -Invoke Stop-AsyncJob -Times 0 -ParameterFilter { $Job -and $Job.Name -like 'Quarantine copy*' }
    }

    It 'a new search is a new incident, and the search of this one is over' {
        & $script:Ready
        & $script:Ask
        & $script:DoRun
        $old = $script:App.Incident.Record.Folder.Path
        { Start-IncidentRecord -Search $script:App.Search.Incident -Again } | Should -Throw '*were copied already, and its search is over*'
        & $script:Click 'BtnSearch'
        $script:App.Incident.Record.Folder.Path | Should -Not -Be $old
        $script:App.Incident.Record.Copy | Should -BeNullOrEmpty
    }

    It 'the list goes through the shared export with every message of the plan' {
        & $script:Ready
        & $script:Ask
        & $script:DoRun
        $path = Join-Path $TestDrive 'copies.csv'
        Mock Get-SavePath { $path }
        & $script:Click 'BtnExportPlan'
        $j = & $script:LastJob 'CopyExport'
        $with = $j.Request.Parameters
        & $j.Request.ScriptBlock @with | Should -Be 3
        $rows = @(Import-Csv $path)
        foreach ($n in 'Mailbox', 'Folder', 'MessageId', 'SearchKey', 'Outcome', 'Reason', 'CopyItemId') { $rows[0].PSObject.Properties.Name | Should -Contain $n }
        "$($rows.Count) $($rows[2].Mailbox) $($rows[2].MessageId)" | Should -Be '3 b@x.test <a@x.test>'
    }
}

Describe 'Closing the window and the next start' {
    AfterEach { & $script:LetGo }
    BeforeAll { $script:TryClose = { $e = [PSCustomObject]@{ Cancel = $false }; & $script:Handlers['Window.Closing'] $null $e; $e.Cancel } }

    It 'asks while it copies; Keep running changes nothing' {
        & $script:Ready
        & $script:Ask
        $script:Yes = $false
        Mock Close-Shell {}
        & $script:TryClose | Should -BeTrue
        & $script:TryClose | Should -BeTrue
        & $script:Later
        $q = @($script:Asked | Where-Object Title -EQ 'Messages are being copied')
        "$($q.Count)|$($q[0].Yes)|$($q[0].No)" | Should -Be '1|Finish the current batch and stop|Keep running'
        $script:App.Incident.Record.Copy.Control.Stop | Should -BeFalse
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be 0
        Should -Invoke Close-Shell -Times 0
    }

    It 'Finish and stop: the window closes by itself when the message at hand is done' {
        & $script:Ready
        & $script:Ask
        Mock Close-Shell {}
        $null = & $script:TryClose
        & $script:Later
        $script:App.Incident.Record.Copy.Control.Stop | Should -BeTrue
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be 0
        & $script:DoRun
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be 1
        & $script:TryClose | Should -BeFalse
        Should -Invoke Close-Shell -Times 1
    }

    It 'it does not wait for ever' {
        & $script:Ready
        & $script:Ask
        $null = & $script:TryClose
        & $script:Later
        $script:App.CloseAt = [datetime]::UtcNow.AddSeconds(-1)
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be 1
    }

    It 'without a copy it just closes' {
        & $script:Ready
        Mock Close-Shell {}
        & $script:TryClose | Should -BeFalse
        Should -Invoke Close-Shell -Times 1
    }

    It 'the list of the copies was changed: yellow and named, and a run that writes a new one ends that' {
        & $script:Ready
        $script:Hook.ExportItems = { & $script:Click 'BtnStopCopy' }
        & $script:Ask
        & $script:DoRun
        $script:Hook.Clear()
        $path = $script:App.Incident.Record.Folder.Path
        $script:App.Incident.Record.Folder.Lock.Dispose(); $script:App.Incident.Record.Folder = $null
        [System.IO.File]::AppendAllText((Join-Path $path 'copies-001.jsonl'), ' ')
        $quar = $script:Quar; $mail = $script:Mail
        & $script:Window $script:AppDataPath
        & $script:ReadList
        & $script:Open
        & $script:Look | Should -BeLike 'Not proven, the list of the copies cannot be used. Interrupted: 1 copied*|Warning|Continue,*'
        $script:Tab.LblDetail.Text | Should -BeLike '*the list of the copies cannot be used: *Nothing here is proven any more*'
        & $script:Online
        & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; & $script:WithWindow
        & $script:Ask 'BtnContinueCopy'
        & $script:DoRun
        & $script:Look | Should -BeLike '3 messages copied and checked. Nothing is deleted*|Working|*'
    }

    It 'after a kill it opens as Interrupted, asks no server, and Continue makes no second copy' {
        $script:RealRow = ${function:Get-CopyRow}
        & $script:Ready
        & $script:Ask
        $script:Hook.ExportItems = { & $script:Click 'BtnStopCopy' }
        & $script:DoRun
        # As if it had died there: without the end of the run
        $journal = Join-Path $script:App.Incident.Record.Folder.Path 'journal.jsonl'
        $script:App.Incident.Record.Folder.Lock.Dispose(); $script:App.Incident.Record.Folder = $null
        $lines = @([System.IO.File]::ReadAllText($journal) -split "`n" | Where-Object { $_ -and $_ -notmatch '"type":"COPIES"' })
        [System.IO.File]::WriteAllText($journal, "$($lines -join "`n")`n")
        $quar = $script:Quar; $mail = $script:Mail
        & $script:Window $script:AppDataPath
        & $script:ReadList
        $row = $script:Tab.GridUnfinished.Items[0]
        "$($row['State'])" | Should -BeLike 'Interrupted: 1 copied, 2 not started, 0 unknown*'
        & $script:Open
        & $script:Look | Should -BeLike 'Interrupted: 1 copied, 2 not started, 0 unknown|Warning|Continue,*'
        $script:Tab.LblDetail.Text | Should -BeLike '*the program ended while it copied*'
        # Its table was made by the job that has read the folder
        Mock Get-CopyRow { throw 'not in the window' }
        $script:App.Incident.Record.Copy.Drawn = -1
        $script:App.Incident.Record.Copy.Later = $true; $script:App.Incident.Record.Copy.NextDraw = [datetime]::MinValue
        Show-PlanCopy
        (@($script:Tab.GridCopies.Items | ForEach-Object { "$($_['No']) $($_['Outcome'])" }) -join ', ') | Should -Be '1 copied and checked, 2 not started, 3 not started'
        # What has changed since is not in that table
        $script:App.Incident.Record.Copy.Control.Changes++
        $script:App.Incident.Record.Copy.Later = $true
        { Show-PlanCopy } | Should -Throw 'not in the window'
        $script:App.Incident.Record.Copy.Control.Changes--
        Mock Get-CopyRow { & $script:RealRow @PesterBoundParameters }
        # Without a connection nothing goes on
        & $script:Click 'BtnContinueCopy'
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was copied. Connect to a server first'
        & $script:Online
        & $script:NewCopyBox; $script:Quar = $quar; $script:Mail = $mail
        & $script:WithWindow
        & $script:Ask 'BtnContinueCopy'
        & $script:DoRun
        & $script:Look | Should -BeLike '3 messages copied and checked*'
        $script:Quar.Items.Count | Should -Be 3
    }
}
