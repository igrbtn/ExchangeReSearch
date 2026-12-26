# The steps Delete and Verify of the tab Incident: the number that has to be typed, what is written
# before what, Stop, Check unknown, Continue, the check afterwards, closing the window, the next start

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns', 'DeletePageStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }

}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'The question with a number' {
    BeforeEach {
        $script:App = @{ Ui = @{ Question = @{ TxtNumber = [PSCustomObject]@{ Text = '' } } }; Asked = @{ Number = '11' } }
    }
    It "typed '<Text>': <Is>" -TestCases @(
        @{ Text = ''; Is = $false }, @{ Text = ' '; Is = $false }, @{ Text = '1'; Is = $false }, @{ Text = '12'; Is = $false }, @{ Text = '111'; Is = $false }
        @{ Text = '011'; Is = $false }, @{ Text = '11.0'; Is = $false }, @{ Text = 'yes'; Is = $false }, @{ Text = '11'; Is = $true }, @{ Text = ' 11 '; Is = $true }
    ) {
        $script:App.Ui.Question.TxtNumber.Text = $Text
        Test-AskedNumber | Should -Be $Is
    }
    It 'a question without a number asks for none' { $script:App.Asked.Number = ''; Test-AskedNumber | Should -BeTrue }

    It 'Enter means No, and Yes is off until the number stands there' {
        $xaml = [xml](Get-Content "$script:GuiRoot/xaml/Question.xaml" -Raw)
        $b = @{}; foreach ($n in $xaml.GetElementsByTagName('Button')) { $b[$n.Name] = $n }
        "$($b.BtnNo.IsDefault) $($b.BtnYes.IsDefault)".Trim() | Should -Be 'True'
        $code = Get-Content "$script:GuiRoot/Dialogs.ps1" -Raw
        $code | Should -Match '\$ui\.BtnYes\.IsEnabled = \$false'
        $code | Should -Match 'BtnYes\.Add_Click\(\{ if \(Test-AskedNumber\) \{'
    }
}

Describe 'Before the deletion' {
    AfterEach { & $script:LetGo }

    It 'looks first, then asks for the number, and says what stays' {
        & $script:Ready -NoCopy
        & $script:Look | Should -BeLike '1 message has no proven copy*|Error|Retry copy,Delete the other 2...,*'
        & $script:Click 'BtnDelete'
        $with = (& $script:LastJob 'DeleteCheck').Request.Parameters.With
        "$($with.No -join ',')|$($with.NoCopy)|$($with.Hours)|$($with.Begun)|$($with.Quarantine)" | Should -Be '1,2|1|4|False|quar@x.test'
        $script:Yes = $false
        & $script:Bring 'DeleteCheck' (& $script:Answer 2 1)
        # Not from the callback of a job
        $script:Asked.Count | Should -Be 0
        & $script:Later
        $q = $script:Asked[0]
        "$($q.Heading)|$($q.Yes)|$($q.No)|$($q.Number)" | Should -Be 'Delete 2 messages from 1 mailbox?|Delete 2 messages|Cancel|2'
        (@($q.Rows | ForEach-Object Name) -join ',') | Should -Be 'Messages,Can be undone'
        & $script:Runs | Should -Be 0
        & $script:Kinds | Should -Not -Match 'CONFIRMED Delete'
        & $script:Sent | Should -Be 0
    }

    It 'a check that failed leaves nothing to agree to' {
        & $script:Ready
        & $script:Ask -Answer (& $script:Answer 3 2 $false)
        "$($script:Asked[0].Heading)|$($script:Asked[0].Yes)|$($script:Asked[0].Number)" | Should -Be 'The deletion cannot be started||'
        # Not even when the window says yes
        & $script:Runs | Should -Be 0
    }

    It 'nothing is asked or started: <Name>' -TestCases @(
        @{ Name = 'the file of the plan was changed'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' ') }; Say = '*SHA-256 is another one*' }
        @{ Name = 'another quarantine'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' } }; Say = '*other@x.test now*' }
        @{ Name = 'no connection'; Do = { $script:AppState.Connected = $false }; Say = '*Connect to a server first*' }
        @{ Name = 'another server'; Do = { & $script:Online 'EX2' }; Say = '*made on EX1*' }
        @{ Name = 'a search of eight days ago'; Do = { $f = $script:App.Incident.Record.Plan.Fact; $f.uptime = $f.uptime - 691200; foreach ($n in 'searched', 'made') { $f.$n = Format-UtcTime (ConvertTo-UtcTime $f.$n).AddDays(-8) } }; Say = '*older than 7 days: press New search*' }
        @{ Name = 'an incident that can only be looked at'; Do = { $script:App.Incident.Record.Folder.Damage = 'a later version' }; Say = '*can only be looked at*' }
    ) {
        & $script:Ready
        & $Do
        & $script:Click 'BtnDelete'
        & $script:JobCount 'DeleteCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike "Nothing was deleted.$Say"
    }

    It 'the time of the plan does not count any more after the copies were begun' {
        & $script:Ready
        $f = $script:App.Incident.Record.Plan.Fact; $f.uptime = $f.uptime - 18000; foreach ($n in 'made', 'until', 'searched') { $f.$n = Format-UtcTime (ConvertTo-UtcTime $f.$n).AddHours(-5) }
        & $script:Ask
        & $script:Runs | Should -Be 1
    }

    It 'what changes while the question is open stops it: <Name>' -TestCases @(
        @{ Name = 'the file of the plan'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' '); $true }; Say = '*SHA-256 is another one*' }
        @{ Name = 'the quarantine'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }; Say = '*other@x.test*' }
        @{ Name = 'the number of messages'; Do = { $script:App.Incident.Record.Copy.Control.Outcome[1].outcome = 'FAILED'; $true }; Say = '*The number of messages has changed meanwhile' }
    ) {
        & $script:Ready
        $script:Yes = $Do
        & $script:Ask
        & $script:Runs | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Say
        & $script:Kinds | Should -Not -Match 'CONFIRMED Delete'
    }

    It 'both logs come before the first request: <Name>' -TestCases @(@{ Name = 'in this order' }, @{ Name = 'operator log' }, @{ Name = 'journal' }) {
        & $script:Ready
        if ($Name -eq 'operator log') { $script:LogFails = 'STARTED' } elseif ($Name -eq 'journal') { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'CONFIRMED' } }
        & $script:Ask
        if ($Name -eq 'in this order') {
            (@($script:Order | Select-Object -Last 2) -join ', ') | Should -BeLike 'log Delete INC-* plan 1 STARTED, Delete INC-* plan 1'
            $e = @(& $script:Journal)[-1]
            "$($e.type) $($e.action) $($e.plan) $($e.run) $($e.messages) $($e.check)" | Should -Be 'CONFIRMED Delete 1 2 3 False'
            $script:OpLog[-1] | Should -BeLike 'Delete|*|STARTED|3 messages in 2 mailboxes to Recoverable Items; the number was typed; without a proven copy, not deleted 0; copies in quar@x.test; SHA-256*'
            $script:Events[-1] | Should -BeLike 'CONFIRMED INC-*has confirmed the deletion of 3 messages in 2 mailboxes*'
            return
        }
        & $script:Runs | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was deleted.*'
        if ($Name -eq 'journal') { $script:OpLog[-1] | Should -BeLike 'Delete|*|FAILED|disk full*' }
        $script:App.Incident.Record.Delete | Should -BeNullOrEmpty
    }

    It 'pressed twice: one question, one run' {
        & $script:Ready
        & $script:Click 'BtnDelete'; Request-PlanDeletion
        & $script:JobCount 'DeleteCheck' | Should -Be 1
        & $script:Bring 'DeleteCheck' (& $script:Answer)
        & $script:Later
        Request-PlanDeletion; Start-DeleteCheck; Start-PlanVerify; Request-PlanCopy; Start-Incident; Clear-Incident; Start-IncidentPlan
        "$(& $script:JobCount 'DeleteCheck') $(& $script:Runs) $(& $script:Runs 'Check again|Check deleted')" | Should -Be '1 1 0'
    }

    It 'an answer for an incident that is not on the page any more asks nothing' {
        & $script:Ready
        & $script:Click 'BtnDelete'
        $script:App.Incident.Record.Asking = $null
        & $script:Bring 'DeleteCheck' (& $script:Answer)
        & $script:Later
        $script:Asked.Count | Should -Be 0
    }

    It 'the client would refuse the plan: the dialogue does not come' {
        & $script:Ready
        $script:Boxes['a@x.test'] = @{ EmailAddresses = @('SMTP:a@x.test', 'smtp:quar@x.test') }
        & $script:Click 'BtnDelete'
        & $script:Do 'Look at the plan' 'Test-Deletion'
        & $script:Later
        "$($script:Asked.Count) $($null -eq $script:App.Incident.Record.Delete)" | Should -Be '0 True'
    }

    It 'a second window cannot open the incident' {
        & $script:Ready
        { Lock-Incident -Path $script:App.Incident.Record.Folder.Path } | Should -Throw
    }
}

Describe 'While it deletes and after it' {
    AfterEach { & $script:LetGo }

    It 'Deleting, Verifying, Done: green, the hold and where the messages are' {
        & $script:Ready
        & $script:Ask
        & $script:Look | Should -Be 'Deleted 0 of 3|Working|Stop'
        $script:Tab.GridCopies.Visibility | Should -Be 'Collapsed'
        & $script:DoDelete
        # The check follows by itself
        & $script:Look | Should -Be 'Checking again: 0 of 3 mailboxes|Working|Stop'
        $script:OpLog[-2] | Should -BeLike 'Delete|*|OK|deleted 3 of 3, failed 0*'
        & $script:DoVerify
        & $script:Look | Should -Be 'Removed: 3 messages from 2 mailboxes, 0 left|Ok|Check again,Show messages,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*the hold copy stays: 1 mailbox*Users can still recover 3 of 3 deleted messages*To bring messages back press Restore*quar@x.test*'
        # Not together with what has just ended
        $script:Tab.GridVerify.Items.Count | Should -Be 0
        & $script:Draw
        $script:Tab.GridVerify.Items.Count | Should -Be 3
        $script:OpLog[-1] | Should -BeLike 'Check again|*|OK|*checked 3 of 3*verify-001.jsonl SHA-256*'
        $script:Events[-1] | Should -BeLike 'VERIFIED *0 left*'
        $script:Events[-1] | Should -Not -Match '!$'
        & $script:Click 'BtnSwitch'
        & $script:Draw
        "$($script:Tab.GridDeletions.Visibility) $($script:Tab.GridVerify.Visibility) $($script:Tab.GridDeletions.Items.Count)" | Should -Be 'Visible Collapsed 3'
        & $script:Sent | Should -Be 2
        # No more copies of this plan
        $n = $script:Started.Count; Request-PlanCopy; Start-CopyCheck; $script:Started.Count | Should -Be $n
    }

    It 'a message without a copy stays, and it is named: not finished, nothing to retry here' {
        & $script:Ready -NoCopy
        & $script:Ask -Answer (& $script:Answer 2 1)
        & $script:DoDelete
        & $script:DoVerify
        & $script:Look | Should -Be 'Not finished: 1 message is left in 1 mailbox|Error|Check again,Show messages,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message has no proven copy and was not deleted*'
        $script:Mail[2].Folder | Should -Be 'F1'
    }

    It 'new mail after the plan is named, and only a new plan takes it' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        & $script:AddMail 'c@x.test' 'new' @{ Key = 'TkVX' }
        & $script:DoVerify
        & $script:Look | Should -Be 'Not finished: 1 message is left in 1 mailbox|Error|Check again,Show messages,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message is new: it is not in the plan. Search again for a new plan*'
        & $script:Draw
        $script:Tab.GridVerify.Items[0]['Mailbox'] | Should -Be 'c@x.test'
        $script:Events[-1] | Should -Match '!$'
    }

    It 'Not proven, and Retry unchecked asks the mailboxes that were not read only' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        & $script:Look | Should -Be '0 left in 2 mailboxes, 1 could not be checked|Warning|Retry unchecked,Show messages,Back to the search,New search'
        $script:Hook.Clear(); $script:Calls.Clear()
        & $script:Click 'BtnVerify'
        & $script:DoVerify
        # The other two are asked for the MessageIds only
        $intent = @([System.IO.File]::ReadAllLines((Join-Path $script:App.Incident.Record.Folder.Path 'journal.jsonl')) | ForEach-Object { $_ | ConvertFrom-Json } | Where-Object { $_.type -ceq 'INTENT' -and $_.action -ceq 'Verify' })
        "$($intent.pending)" | Should -Be '3 1'
        @($script:Calls | Where-Object { $_ -match '^(GetItem|FindFolder|FindItem) c$' }).Count | Should -BeGreaterThan @($script:Calls | Where-Object { $_ -match '^(GetItem|FindFolder|FindItem) a$' }).Count
        & $script:Look | Should -BeLike 'Removed: 3 messages from 2 mailboxes, 0 left|Ok|*'
    }

    It 'a lost answer: Interrupted, Check unknown first, then Continue with its own number' {
        & $script:Ready
        & $script:Ask
        $script:Hook.DeleteItem = { 'lost' }
        & $script:DoDelete
        & $script:Runs 'Check again' | Should -Be 0
        & $script:Look | Should -Be 'Interrupted: 0 deleted, 1 not started, 2 unknown|Warning|Check unknown,Check again,Back to the search,New search'
        $script:OpLog[-1] | Should -BeLike 'Delete|*|STOPPED|*unknown 2*the answer to the deletion was lost*'
        # Whoever asks
        Request-PlanDeletion
        $script:Tab.LblHint.Text | Should -BeLike '*Press Check unknown first'
        $script:Hook.Clear()
        & $script:Click 'BtnCheckDeleted'
        $script:Asked.Count | Should -Be 1
        $script:OpLog[-1] | Should -BeLike 'Check deleted|*|STARTED|looking for 2 messages without a known outcome*'
        & $script:DoDelete
        & $script:Look | Should -Be 'Interrupted: 0 deleted, 2 found in Recoverable Items, 1 not started, 0 unknown|Warning|Continue...,Check again,Back to the search,New search'
        & $script:Ask 'BtnContinueDelete' (& $script:Answer 1 1)
        (& $script:LastJob 'DeleteCheck').Request.Parameters.With | ForEach-Object { "$($_.No -join ',') $($_.Begun)" } | Should -Be '3 True'
        $script:Asked[-1].Number | Should -Be '1'
        & $script:DoDelete
        & $script:DoVerify
        & $script:Look | Should -BeLike 'Removed: 1 message from 1 mailbox, 2 messages found in Recoverable Items, 0 left|Ok|*'
        & $script:Sent | Should -Be 2
        (@(& $script:Journal | Where-Object type -In 'RESUMED', 'CONFIRMED' | ForEach-Object { "$($_.type) $($_.run)" }) -join ',') | Should -Be 'CONFIRMED 1,CONFIRMED 2,RESUMED 3,CONFIRMED 3,RESUMED 4,CONFIRMED 4'
    }

    It 'Stop: the batch at hand ends, and nothing is checked by itself' {
        & $script:Ready
        & $script:Ask
        $script:Hook.DeleteItem = { & $script:Click 'BtnStopDelete'; '' }
        & $script:DoDelete
        & $script:Look | Should -Be 'Interrupted: 2 deleted, 1 not started, 0 unknown|Warning|Continue...,Check again,Back to the search,New search'
        $script:OpLog[-1] | Should -BeLike 'Delete|*|STOPPED|*stopped by the operator'
        & $script:Runs 'Check again' | Should -Be 0
    }

    It 'Stop during the check' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'a*' -and -not $script:App.Incident.Record.Delete.Look.Control.Stop) { & $script:Click 'BtnStopDelete' }; '' }
        & $script:DoVerify
        $script:Tab.LblState.Text | Should -BeLike '0 left in * could not be checked'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:OpLog[-1] | Should -BeLike 'Check again|*|STOPPED|*'
    }

    It 'the seven days: a run that deleted nothing has not begun the deletion: <Name>' -TestCases @(@{ Name = 'all refused'; Who = '*'; Starts = $false }, @{ Name = 'one was deleted'; Who = 'b*'; Starts = $true }) {
        & $script:Ready; & $script:Ask
        $script:Who = $Who
        $script:Hook.DeleteItem = { param($Who) if ($Who -like $script:Who) { 'ErrorAccessDenied' } }
        & $script:DoDelete; & $script:DoVerify
        $f = $script:App.Incident.Record.Plan.Fact; $f.uptime = $f.uptime - 691200; foreach ($n in 'searched', 'made') { $f.$n = Format-UtcTime (ConvertTo-UtcTime $f.$n).AddDays(-8) }
        $script:Started.Clear()
        & $script:Click 'BtnContinueDelete'
        [bool](& $script:Job 'Look at the plan') | Should -Be $Starts
        if (-not $Starts) { $script:Tab.LblHint.Text | Should -BeLike '*older than 7 days: press New search*' }
    }

    It 'a check says Stopping only when somebody has stopped it, not at the end of its search' {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        $c = $script:App.Incident.Record.Delete.Look.Control
        $c.Stop = $true
        (Get-DeleteView).Text | Should -BeLike 'Checking again: *'
        $c.Stop = $false
        & $script:Click 'BtnStopDelete'
        (Get-DeleteView).Text | Should -BeLike 'Stopping. Checking again: *'
    }

    It 'Not finished with failed ones: Retry failed asks again' {
        & $script:Ready
        & $script:Ask
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoDelete
        & $script:DoVerify
        & $script:Look | Should -Be 'Not finished: 1 message is left in 1 mailbox|Error|Retry failed...,Check again,Show messages,Back to the search,New search'
    }

    It 'a planned message that the conditions do not find any more is never green: <Name>' -TestCases @(
        @{ Name = 'its subject was changed, then it was refused'; Do = { $script:Mail[2].Subject = 'note'; $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } } }; Say = 'Not finished: 1 message is left in 1 mailbox|Error|Retry failed*' }
        @{ Name = 'edited after it was copied'; Do = { $script:Mail[2].Subject = 'note'; $script:Mail[2].Mime = 'edited'; $script:Mail[2].Change = 'edited' }; Say = 'Not finished: 1 message is left in 1 mailbox|Error|Retry failed*' }
        @{ Name = 'edited and moved'; Do = { $script:Mail[2].Subject = 'note'; $script:Mail[2].Folder = 'F2'; $script:Mail[2].Id = 'i2moved' }; Say = 'Not finished: 1 message is left in 1 mailbox|Error|*' }
        @{ Name = 'its copy is gone'; Do = { $script:Mail[2].Subject = 'note'; $script:Quar.Items.RemoveAt(2) }; Say = 'Not finished: 1 message is left in 1 mailbox|Error|Retry failed*' }
        @{ Name = 'moved into an archive that is new'; Do = { $script:Boxes['b@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111112' }; $script:Mail[2].Folder = 'A1'; $script:Mail[2].Id = 'i2arch' }; Say = 'Not finished: 1 message is left in 1 mailbox|Error|*' }
    ) {
        & $script:Ready
        $script:App.Search.Incident.Condition = New-SearchCondition -Subject 'Pay'
        & $script:Ask
        & $Do
        & $script:DoDelete
        $script:Hook.Clear()
        & $script:DoVerify
        & $script:Look | Should -BeLike $Say
        $script:OpLog[-1] | Should -BeLike 'Check again|*|INCOMPLETE|*'
        (& $script:Journal)[-1].result | Should -Be 'INCOMPLETE'
        $script:Events[-1] | Should -BeLike 'VERIFIED * !'
    }

    It 'what is yellow is not OK in the operator log: <Name>' -TestCases @(
        @{ Name = 'a similar one'; Do = { & $script:AddMail 'c@x.test' 'near' @{ Mid = '<xa@x.test>' } } }
        @{ Name = 'a mailbox was not read'; Do = { $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } } } }
    ) {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        & $Do
        & $script:DoVerify
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:OpLog[-1] | Should -BeLike 'Check again|*|INCOMPLETE|*'
    }

    It 'a message without a copy stays: the deletion is not OK in the operator log' {
        & $script:Ready -NoCopy
        & $script:Ask -Answer (& $script:Answer 2 1)
        & $script:DoDelete
        @($script:OpLog | Where-Object { $_ -like 'Delete|*' })[-1] | Should -BeLike 'Delete|*|INCOMPLETE|*'
    }

    It 'the check gets the keys of the meetings, and what the last check has found goes when it starts' {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        & $script:DoVerify
        $script:App.Search.Incident.Control.Known = @('TUs=')
        & $script:Click 'BtnVerify'
        $script:App.Incident.Record.Delete.Verify | Should -BeNullOrEmpty
        @((& $script:Job 'Check again').Request.Parameters.With.Condition.MeetingKey) -join ',' | Should -Be 'TUs='
    }

    It 'Retry unchecked keeps what was read, a full check, another scope and a Continue do not' {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        $script:Hook.Clear()
        $pending = { (& $script:Job 'Check again').Request.Parameters.With.Control.Queue.Count }
        & $script:Click 'BtnVerify'
        & $pending | Should -Be 1
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        # What was read more than an hour ago is read again too
        $script:App.Incident.Record.Delete.Look.Progress['a@x.test'].At = [datetime]::UtcNow.AddMinutes(-61)
        & $script:Click 'BtnVerify'
        & $pending | Should -Be 2
        & $script:DoVerify
        $script:App.Incident.Record.Delete.Look.Total = 9
        & $script:Click 'BtnVerify'
        & $pending | Should -Be 3
        & $script:DoVerify
        # A deletion or a look for unknown ones begins a new record
        $d = $script:App.Incident.Record.Delete
        & $script:Click 'BtnCheckDeleted'
        & $script:DoDelete
        [object]::ReferenceEquals($d, $script:App.Incident.Record.Delete) | Should -BeFalse
        & $script:Click 'BtnVerify'
        & $pending | Should -Be 3
    }

    It 'every mailbox was read, and one message could not be looked for: Retry unchecked reads all again' {
        & $script:Ready; & $script:Ask
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoDelete
        $script:Mail[2].Mid = '<other@x.test>'
        $script:Hook.GetItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        $script:Tab.LblState.Text | Should -Be '0 left in 2 mailboxes, 1 could not be checked'
        & $script:Click 'BtnVerify'
        (& $script:Job 'Check again').Request.Parameters.With.Control.Queue.Count | Should -Be 3
    }

    It 'why a check was stopped stands on the page' {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        $script:Hook.FindItem = { & $script:Click 'BtnStopDelete'; '' }
        & $script:DoVerify
        $script:Tab.LblDetail.Text | Should -BeLike '*stopped by the operator*'
    }

    It 'purged from Recoverable Items: nobody promises them any more' {
        & $script:Ready; & $script:Ask; & $script:DoDelete
        $script:Mail.Clear()
        & $script:DoVerify
        $script:Tab.LblDetail.Text | Should -BeLike '*3 of 3 deleted messages are not in Recoverable Items any more: deleted by this program, purged since*'
        $script:Tab.LblDetail.Text | Should -Not -BeLike '*can still recover*'
    }

    It 'back to the search: its findings are from before the deletion' {
        & $script:Ready; & $script:Ask; & $script:DoDelete; & $script:DoVerify
        & $script:Click 'BtnBack'
        $script:Tab.LblDetail.Text | Should -BeLike '*These are the findings from before the deletion. Of them 3 messages were deleted by plan 1: press Show plan*'
    }

    It 'back at the search, what is not known is not kept silent' {
        & $script:Ready; & $script:Ask
        $script:Hook.DeleteItem = { 'lost' }
        & $script:DoDelete
        $script:Hook.Clear()
        & $script:Click 'BtnBack'
        $script:Tab.LblDetail.Text | Should -BeLike '*Of them 0 messages were deleted by plan 1, and of 2 it is not known: press Show plan*'
    }

    It 'the jobs of deletion and check have the Exchange session, and the list learns whether its connection broke' {
        & $script:Ready; & $script:Ask
        (& $script:Job 'Delete').Request.NoExchange | Should -Not -BeTrue
        & $script:DoDelete
        $r = (& $script:Job 'Check again').Request
        $r.NoExchange | Should -Not -BeTrue
        Mock Invoke-PlanVerify { $script:GotLink = $Link.Mark }
        $ExchangeReSearchLink = @{ Mark = 'link' }
        $with = $r.Parameters
        & $r.ScriptBlock @with
        $script:GotLink | Should -Be 'link'
    }

    It 'a job that breaks says why and can go on' {
        & $script:Ready
        & $script:Ask
        $j = & $script:Job 'Delete'
        & $j.OnError 'the job broke' $j.State
        & $script:Look | Should -Be 'Interrupted: 0 deleted, 3 not started, 0 unknown|Warning|Continue...,Check again,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*the job broke*'
        & $script:Runs 'Check again' | Should -Be 0
    }

    It 'a new connection lets the batch at hand end' {
        & $script:Ready
        & $script:Ask
        Set-AppConnected -Server 'EX2'
        & $script:App.Tabs[0].Clear
        $d = $script:App.Incident.Record.Delete
        "$($d.Phase) $($d.Control.Stop)" | Should -Be 'Running True'
        Should -Invoke Stop-AsyncJob -Times 0 -ParameterFilter { $Job -and $Job.Name -like 'Delete*' }
    }

    It 'similar ones: yellow, and they can be shown' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        & $script:AddMail 'c@x.test' 'near' @{ Mid = '<xa@x.test>' }
        & $script:DoVerify
        & $script:Look | Should -BeLike '0 left. 1 message with a similar MessageId was not touched|Warning|Check again,Show similar*'
    }

    It 'the export has every message, or every mailbox of the check' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        & $script:DoVerify
        $script:Csv = Join-Path $TestDrive 'out.csv'
        Mock Get-SavePath { $script:Csv }
        foreach ($name in 'Mailboxes', 'Messages') {
            & $script:Click 'BtnExportPlan'
            $j = & $script:LastJob 'DeleteExport'
            $with = $j.Request.Parameters
            & $j.Request.ScriptBlock @with | Should -Be 3
            $rows = @(Import-Csv $script:Csv)
            if ($name -eq 'Mailboxes') { "$($rows[0].Mailbox) $($rows[0].Deleted) $($rows[0].Left)" | Should -Be 'a@x.test 2 0' } else { "$($rows[2].Mailbox) $($rows[2].MessageId)" | Should -Be 'b@x.test <a@x.test>' }
            & $script:Click 'BtnSwitch'
        }
    }

    It 'the columns of <Grid> fit into the narrowest window without a scroll bar' -TestCases @(@{ Grid = 'GridDeletions' }, @{ Grid = 'GridVerify' }) {
        $g = @(([xml](Get-Content "$script:GuiRoot/xaml/Incident.xaml" -Raw)).GetElementsByTagName('DataGrid') | Where-Object { $_.Name -ceq $Grid })[0]
        $col = @($g.'DataGrid.Columns'.DataGridTextColumn)
        $fixed = ($col | Where-Object { $_.Width -notlike '*`*' } | ForEach-Object { [double]$_.Width } | Measure-Object -Sum).Sum
        $stars = ($col | Where-Object { $_.Width -like '*`*' } | ForEach-Object { [double]$_.Width.TrimEnd('*') } | Measure-Object -Sum).Sum
        foreach ($c in $col | Where-Object { $_.Width -like '*`*' }) { [double]$c.Width.TrimEnd('*') * (852 - $fixed) / $stars | Should -BeGreaterOrEqual ([double]$c.MinWidth) -Because $c.Header }
    }

    It 'green is for Done only' {
        $style = @(([xml](Get-Content "$script:GuiRoot/xaml/Theme.xaml" -Raw)).GetElementsByTagName('Style') | Where-Object { $_.Key -ceq 'StateBar' })[0]
        @($style.'Style.Triggers'.Trigger | Where-Object { $_.Property -ceq 'Tag' } | ForEach-Object { $_.Value }) | Should -Contain 'Ok'
        [regex]::Matches((Get-Content "$script:RepoRoot/lib/Deletion.ps1" -Raw), "Level = 'Ok'").Count | Should -BeLessOrEqual 1
    }
}

Describe 'Closing the window and the next start' {
    AfterEach { & $script:LetGo }
    BeforeAll { $script:TryClose = { $e = [PSCustomObject]@{ Cancel = $false }; & $script:Handlers['Window.Closing'] $null $e; $e.Cancel } }

    It 'asks while it deletes: <Name>' -TestCases @(@{ Name = 'Keep running'; Yes = $false }, @{ Name = 'Finish and stop'; Yes = $true }) {
        & $script:Ready
        & $script:Ask
        $script:Yes = $Yes
        Mock Close-Shell {}
        & $script:TryClose | Should -BeTrue
        & $script:Later
        $q = @($script:Asked | Where-Object Title -EQ 'Messages are being deleted')
        "$($q.Count)|$($q[0].Yes)|$($q[0].No)" | Should -Be '1|Finish the current batch and stop|Keep running'
        $script:App.Incident.Record.Delete.Control.Stop | Should -Be $Yes
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be 0
        & $script:DoDelete
        & $script:App.Tabs[0].Tick
        $script:Closes | Should -Be ([int]$Yes)
        # Nothing new begins in a window that is closing
        & $script:Runs 'Check again' | Should -Be ([int](-not $Yes))
    }

    It 'a check of the mailboxes does not hold the window, and is written as not finished' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        Mock Close-Shell {}
        & $script:TryClose | Should -BeFalse
        $d = $script:App.Incident.Record.Delete
        & $script:App.Tabs[0].Closing
        $d.Phase | Should -Be 'Ended'
        $script:OpLog[-1] | Should -BeLike 'Check again|*|FAILED|*'
    }

    It 'after a kill it opens as Interrupted, asks no server, and Continue deletes nothing twice' {
        & $script:Ready
        & $script:Ask
        $script:Hook.DeleteItem = { & $script:Click 'BtnStopDelete'; 'lost' }
        & $script:DoDelete
        # As if it had died before the answer
        $journal = Join-Path $script:App.Incident.Record.Folder.Path 'journal.jsonl'
        $script:App.Incident.Record.Folder.Lock.Dispose(); $script:App.Incident.Record.Folder = $null
        $lines = @([System.IO.File]::ReadAllText($journal) -split "`n" | Where-Object { $_ -and $_ -notmatch '"type":"STOPPED"' -and $_ -notmatch '"type":"RESULT".*"action":"Delete"' })
        [System.IO.File]::WriteAllText($journal, "$($lines -join "`n")`n")
        $quar = $script:Quar; $mail = $script:Mail
        & $script:Window $script:AppDataPath
        & $script:ReadList
        "$($script:Tab.GridUnfinished.Items[0]['State'])" | Should -BeLike 'Interrupted: 0 deleted, 1 not started, 2 unknown*'
        & $script:Open
        & $script:Look | Should -BeLike 'Interrupted: 0 deleted, 1 not started, 2 unknown|Warning|Check unknown,Check again*'
        $script:Tab.LblDetail.Text | Should -BeLike '*the program ended while it deleted*'
        # Without a connection nothing goes on
        & $script:Click 'BtnCheckDeleted'
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was checked. Connect to a server first*'
        & $script:Online
        & $script:NewCopyBox; $script:Quar = $quar; $script:Mail = $mail
        & $script:WithWindow
        & $script:Click 'BtnCheckDeleted'
        & $script:DoDelete
        & $script:Ask 'BtnContinueDelete' (& $script:Answer 1 1)
        & $script:DoDelete
        $script:Deleted -join ',' | Should -Be 'b i2'
        & $script:DoVerify
        & $script:Look | Should -BeLike 'Removed: 1 message from 1 mailbox, 2 messages found in Recoverable Items, 0 left|Ok|*'
        $script:OpLog -join "`n" | Should -BeLike '*deleted 0 of 3, found in Recoverable Items without an answer of the server 2,*'
        Get-FormerText -Delete $script:App.Incident.Record.Delete -Plan @{ Number = 1 } | Should -BeLike '*Of them 1 message was deleted by plan 1, 2 found in Recoverable Items: press Show plan'
    }

    It 'a damaged list of the check takes the check away, not the incident' {
        & $script:Ready; & $script:Ask; & $script:DoDelete; & $script:DoVerify
        $file = Join-Path $script:App.Incident.Record.Folder.Path 'verify-001.jsonl'
        & $script:App.Tabs[0].Closing
        [System.IO.File]::AppendAllText($file, 'x')
        & $script:Window $script:AppDataPath
        & $script:ReadList
        "$($script:Tab.GridUnfinished.Items[0]['State'])" | Should -BeLike 'Interrupted: 3 deleted*not checked again*'
        & $script:Open
        & $script:Look | Should -BeLike 'Interrupted: 3 deleted*|Warning|Check again*'
        $script:Tab.LblDetail.Text | Should -BeLike '*the list of the last check cannot be used: *SHA-256*'
    }

    It 'the list of the copies was changed: nothing is deleted, by the button and by a question that was open, <When>' -TestCases @(@{ When = 'before the first deletion' }, @{ When = 'after a deletion that was stopped' }) {
        & $script:Ready
        if ($When -like 'after*') {
            $script:Hook.DeleteItem = { & $script:Click 'BtnStopDelete' }
            & $script:Ask; & $script:DoDelete; $script:Hook.Clear()
        }
        $r = $script:App.Incident.Record
        $sent = & $script:Sent
        $button = if ($r.Delete) { 'BtnContinueDelete' } else { 'BtnDelete' }
        $left = @(Get-DeleteLeft).Count
        $left | Should -BeGreaterThan 0
        $script:Tab[$button].Visibility | Should -Be 'Visible'
        # The question is open while the file changes
        $script:Yes = { [System.IO.File]::AppendAllText((Join-Path $script:App.Incident.Record.Folder.Path 'copies-001.jsonl'), ' '); $true }
        & $script:Ask $button (& $script:Answer $left 1)
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was deleted. The list of the copies cannot be used: *SHA-256*'
        & $script:Sent | Should -Be $sent
        $r.NextLook = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        $script:Tab[$button].Visibility | Should -Be 'Collapsed'
        $script:Tab.LblDetail.Text | Should -BeLike '*nothing is deleted or erased for good with it*'
        # And it is no line that has to be opened first
        $seen = if ($script:Tab.LblBrief.Visibility -eq 'Visible') { $script:Tab.LblBrief.Text } else { $script:Tab.LblDetail.Text }
        $seen | Should -BeLike '*the list of the copies cannot be used*'
        if ($r.Delete) { $script:Tab.LblBrief.Visibility | Should -Be 'Visible' }
        # A button that was drawn a moment ago
        $asked = & $script:JobCount 'DeleteCheck'
        & $script:Click $button
        & $script:JobCount 'DeleteCheck' | Should -Be $asked
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was deleted. The list of the copies cannot be used*'
    }

    It 'no deletion while <Name>' -TestCases @(
        @{ Name = 'the journal has no list of the copies any more'; Hint = 'Nothing was deleted. The journal has no list of the copies. Press Retry copy if it is there, otherwise Close incident and search again*' }
        @{ Name = 'another program holds the list'; Hint = 'Nothing was deleted. The list of the copies cannot be used: copies-001.jsonl cannot be read: *Close the program that holds the file and try again*' }
    ) {
        & $script:Ready
        $path = $script:App.Incident.Record.Folder.Path
        if ($Name -like '*journal*') {
            $j = Join-Path $path 'journal.jsonl'
            $lines = @([System.IO.File]::ReadAllText($j) -split "`n" | Where-Object { $_ -and $_ -notmatch '"type":"COPIES"' })
            [System.IO.File]::WriteAllText($j, "$($lines -join "`n")`n")
        }
        else { Mock Test-IncidentFile { 'copies-001.jsonl cannot be read: it is in use' } -ParameterFilter { $Path -like '*copies-001.jsonl' } }
        & $script:Click 'BtnDelete'
        & $script:JobCount 'DeleteCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Hint
        & $script:Sent | Should -Be 0
    }

    It 'Take off the list is refused while a deletion is not finished: <Name>' -TestCases @(
        @{ Name = 'copied only'; May = $true; Do = { } }
        @{ Name = 'stopped'; May = $false; Do = { $script:Hook.DeleteItem = { & $script:Click 'BtnStopDelete' }; & $script:Ask; & $script:DoDelete; $script:Hook.Clear() } }
        @{ Name = 'deleted and not checked'; May = $false; Do = { & $script:Ask; & $script:DoDelete } }
        @{ Name = 'an error of the server'; May = $false; Do = { $script:Hook.DeleteItem = { 'ErrorInternalServerError' }; & $script:Ask; & $script:DoDelete; $script:Hook.Clear() } }
        @{ Name = 'closed'; May = $true; Do = { & $script:Ask; & $script:DoDelete; $null = Add-IncidentEntry -Incident $script:App.Incident.Record.Folder -Type CONCLUDED -With @{ plan = 1; reason = 'x' } } }
        @{ Name = 'finished'; May = $true; Do = { & $script:Ask; & $script:DoDelete; & $script:DoVerify } }
    ) {
        & $script:Ready
        & $Do
        $path = $script:App.Incident.Record.Folder.Path
        $script:App.Incident.Record.Folder.Lock.Dispose(); $script:App.Incident.Record.Folder = $null
        & $script:Window $script:AppDataPath
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
        & $script:Click 'BtnTakeOff'
        $ended = [bool](Get-IncidentStory -Path $path).Ended
        "$ended $($script:Tab.LblHint.Text)" | Should -BeLike $(if ($May) { 'True *' } else { 'False INC-* was not taken off the list: a deletion was begun and is not finished (*). Open it and press Close incident*' })
    }

    It 'a finished incident is not among the unfinished ones, one with something left is' {
        & $script:Ready
        & $script:Ask
        & $script:DoDelete
        & $script:DoVerify
        & $script:Restart
        @($script:Tab.GridUnfinished.Items).Count | Should -Be 0
    }
}

Describe 'With 5000 messages' {
    AfterEach { & $script:LetGo }

    It 'the start and the answer hold the window for less than half a second' {
        & $script:Ready
        $r = $script:App.Incident.Record
        $many = 5000
        $r.Plan.Items = @(foreach ($n in 1..$many) { [PSCustomObject]@{ no = $n; mailbox = "m$($n % 200)@x.test"; folder = '\Inbox'; itemId = "x$n" } })
        $r.Plan.Fact.counts.messages = $many
        $out = @{}; foreach ($n in 1..$many) { $out[$n] = New-CopyOutcome -No $n -Outcome OK }
        $r.Copy.Control = New-CopyControl -Total $many -Outcome $out
        Mock Assert-CopyStart {}
        $script:Yes = $true
        & $script:Ask -Answer (& $script:Answer $many 200)
        & $script:Runs | Should -Be 1
        $r = $script:App.Incident.Record
        $r.Delete.Phase = 'Ended'; $r.Delete = $null
        $best = 1e9
        foreach ($k in 1..3) {
            $w = [System.Diagnostics.Stopwatch]::StartNew()
            Start-PlanDeletion -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Quarantine 'quar@x.test' -Messages $many -Mailboxes 200
            $best = [math]::Min($best, $w.ElapsedMilliseconds)
            $script:App.Incident.Record.Delete = $null
        }
        $best | Should -BeLessThan 500
    }
}
