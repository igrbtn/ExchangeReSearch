# The step Restore of the tab Incident, Save report and Close incident: what is chosen, the number that has
# to be typed, what is written before what, Stop, Check unknown, Retry failed, the next start

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns', 'DeletePageStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }

    # Three messages in a and b, deleted. Hook: how the server answers the deletion. Checked: the mailboxes too
    $script:Gone3 = {
        param([scriptblock]$Hook, [switch]$Checked)
        & $script:Ready -Apart
        & $script:Ask
        if ($Hook) { $script:Hook.DeleteItem = $Hook }
        & $script:DoDelete
        $script:Hook.Clear()
        if ($Checked) { & $script:DoVerify } elseif ((& $script:Job 'Check again')) { Stop-VerifyNow -Reason 'x' }
        $script:Asked = @(); $script:Calls.Clear(); $script:Moved.Clear(); $script:Order = @()
    }
    # The list with the ticks: its job, here
    $script:Choose = {
        param([string]$Button = 'BtnRestore', [int[]]$Not = @())
        & $script:Click $Button
        $j = & $script:LastJob 'RestoreChoice'
        $with = $j.Request.Parameters.With
        $rows = @(Get-RestoreChoice @with)
        & $j.OnComplete ([PSCustomObject]@{ Total = $rows.Count; Table = (ConvertTo-DataTable $rows) }) $j.State
        foreach ($row in $script:App.Incident.Record.Choice.Table.Rows) { if ([int]$row['No'] -in $Not) { $row['Include'] = $false } }
        & $script:App.Tabs[0].Tick
    }
    # From the ticks to the answer of the operator. The check before it is the real one
    $script:Agree = {
        & $script:Click 'BtnRestoreChosen'
        & $script:Do 'Look at the plan' 'Test-Restore'
        & $script:Later
    }
    $script:Do = {
        param([string]$Name, [string]$Function)
        $j = & $script:Job $Name
        $with = $j.Request.Parameters
        if ($Function -in 'Invoke-PlanVerify', 'Test-Restore') { $with = $with.With.Clone() }
        if ($Function -eq 'Invoke-PlanVerify') { $with.AtOnce = 1 }
        try { $a = & $Function @with } catch { & $j.OnError "$_" $j.State; return }
        & $j.OnComplete $(if ($Function -eq 'Test-Restore') { $a }) $j.State
    }
    $script:DoRestore = { & $script:Do 'Restore|Check restored' 'Invoke-PlanRestore' }
    $script:Buttons = 'BtnDelete', 'BtnCheckDeleted', 'BtnContinueDelete', 'BtnVerify', 'BtnStopRestore', 'BtnCheckRestored', 'BtnContinueRestore', 'BtnRestoreChosen', 'BtnTickAll', 'BtnRestoreCancel', 'BtnSwitch', 'BtnBack', 'BtnNew'
    $script:Moves = { @($script:Calls | Where-Object { $_ -like 'MoveItem*' }).Count }
    $script:Ends = { "$($script:Tab.BtnRestore.IsEnabled) $($script:Tab.BtnReport.IsEnabled) $($script:Tab.BtnCloseIncident.IsEnabled)" }
    # The question for a reason: typed and pressed
    $script:Close = { param([string]$Reason = 'the mailbox is gone for good') $script:Why = $Reason; $script:Yes = { $script:App.Answered = $script:Why; $true }; & $script:Click 'BtnCloseIncident' }
}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'Which messages are restored' {
    AfterEach { & $script:LetGo }

    It 'all have a tick at first, nothing is sent, and the page says what it means' {
        & $script:Gone3
        & $script:Ends | Should -Be 'True True True'
        & $script:Choose
        & $script:Look | Should -Be 'Choose the messages to restore: 3 of 3|Warning|Restore 3 messages...,Untick all,Cancel,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*users see these messages again and can open them*this plan deletes nothing any more*never green*'
        "$($script:Tab.GridChoice.Visibility) $($script:Tab.GridDeletions.Visibility) $($script:Tab.GridChoice.Items.Count)" | Should -Be 'Visible Collapsed 3'
        & $script:Ends | Should -Be 'False False False'
        & $script:Moves | Should -Be 0
        & $script:Kinds | Should -Not -Match 'Restore'
        # Nothing else goes on meanwhile
        $n = $script:Started.Count; Open-RestoreChoice; $script:Started.Count | Should -Be $n
        & $script:Click 'BtnRestoreCancel'
        "$($script:Tab.GridChoice.Visibility) $($script:Tab.GridDeletions.Visibility) $(& $script:Ends)" | Should -Be 'Collapsed Visible True True True'
    }

    It 'one without an answer of the server is named, has no tick, and Tick all leaves it' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'lost' } }
        & $script:Click 'BtnCheckDeleted'
        & $script:DoDelete
        if ($script:App.Incident.Record.Delete.Phase -eq 'Running') { Stop-VerifyNow -Reason 'x' }
        & $script:Choose
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to restore: 2 of 3'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message was only found in Recoverable Items, and the server did not confirm that this program deleted it. It is not ticked by itself*'
        & $script:Click 'BtnTickAll'
        "$($script:Tab.LblState.Text)|$($script:Tab.BtnTickAll.Content)|$($script:Tab.BtnRestoreChosen.IsEnabled)" | Should -Be 'Choose the messages to restore: 0 of 3|Tick all|False'
        & $script:Click 'BtnTickAll'
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to restore: 2 of 3'
        $script:App.Incident.Record.Choice.Table.Rows[2]['Include'] = $true
        & $script:App.Tabs[0].Tick
        & $script:Agree
        ($script:Asked[0].Rows | Where-Object Name -EQ 'Not proven').Text | Should -BeLike '*did not confirm*1 message*'
        $e = @(& $script:Journal | Where-Object { $_.type -ceq 'CONFIRMED' -and $_.action -ceq 'Restore' })[0]
        "$($e.items -join ',')|$($e.found -join ',')|$($e.messages)" | Should -Be '1,2|3|3'
    }

    It 'without a list nothing can be chosen: <Is>' -TestCases @(
        @{ Of = @{ Answer = $null }; Is = 'Nothing was restored. the job gave no answer' }
        @{ Of = @{ Answer = [PSCustomObject]@{ Total = 0; Table = $null } }; Is = 'Nothing was restored. No deleted message is left that could be put back' }
        @{ Of = @{ Answer = $null; Failure = 'no file' }; Is = 'Nothing was restored. no file' }
    ) {
        & $script:Gone3
        & $script:Click 'BtnRestore'
        Complete-RestoreChoice -Choice $script:App.Incident.Record.Choice @Of
        $script:Tab.LblHint.Text | Should -Be $Is
        $script:App.Incident.Record.Choice | Should -BeNullOrEmpty
        & $script:Ends | Should -Be 'True True True'
    }

    It 'a list that comes after Cancel is not shown' {
        & $script:Gone3
        & $script:Click 'BtnRestore'
        $j = & $script:LastJob 'RestoreChoice'
        & $script:Click 'BtnRestoreCancel'
        $with = $j.Request.Parameters.With
        $rows = @(Get-RestoreChoice @with)
        $late = $j.State.Values | Where-Object { $_ -is [hashtable] } | Select-Object -First 1
        & $j.OnComplete ([PSCustomObject]@{ Total = $rows.Count; Table = (ConvertTo-DataTable $rows) }) $j.State
        $late.Table | Should -BeNullOrEmpty
        $script:App.Incident.Record.Choice | Should -BeNullOrEmpty
        "$($script:Tab.GridChoice.Visibility)" | Should -Be 'Collapsed'
    }

    It 'nothing is restored while <Name>' -TestCases @(
        @{ Name = 'messages are deleted'; Do = { $script:App.Incident.Record.Delete.Phase = 'Running' }; Say = '*being deleted*' }
        @{ Name = 'no plan was carried out'; Do = { $script:Was = $script:App.Incident.Record.Delete; $script:App.Incident.Record.Delete = $null }; Say = 'No message of a plan was deleted' }
    ) {
        & $script:Gone3
        $was = $script:App.Incident.Record.Delete
        & $Do
        try { { Assert-RestoreStart } | Should -Throw $Say } finally { $script:App.Incident.Record.Delete = $was; $was.Phase = 'Ended' }
    }

    It 'a deletion with an unknown outcome is looked at first' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'lost' } }
        & $script:Click 'BtnRestore'
        & $script:JobCount 'RestoreChoice' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was restored.*Press Check unknown first'
    }
}

Describe 'Before the restore' {
    AfterEach { & $script:LetGo }

    It 'the number has to be typed, the danger is named, and No starts nothing' {
        & $script:Gone3; & $script:Choose -Not 3
        $script:Yes = $false
        & $script:Agree
        $q = $script:Asked[0]
        "$($q.Heading)|$($q.Yes)|$($q.No)|$($q.Number)" | Should -Be 'Give 2 messages back to the users of 1 mailbox?|Restore 2 messages|Cancel|2'
        ($q.Rows | Where-Object Name -EQ 'Dangerous mail').Level | Should -Be 'Warning'
        ($q.Rows | Where-Object Name -EQ 'Stay deleted').Text | Should -Be '1 message not chosen'
        & $script:Runs 'Restore' | Should -Be 0
        & $script:Kinds | Should -Not -Match 'Restore'
        # The ticks are there still
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to restore: 2 of 3'
    }

    It 'both logs come before the first request: <Name>' -TestCases @(@{ Name = 'in this order' }, @{ Name = 'operator log' }, @{ Name = 'journal' }) {
        & $script:Gone3; & $script:Choose
        if ($Name -eq 'operator log') { $script:LogFails = 'STARTED' } elseif ($Name -eq 'journal') { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'CONFIRMED' } }
        & $script:Agree
        if ($Name -eq 'in this order') {
            (@($script:Order | Select-Object -Last 2) -join ', ') | Should -BeLike 'log Restore INC-* plan 1 STARTED, Restore INC-* plan 1'
            $e = @(& $script:Journal)[-1]
            "$($e.type) $($e.action) $($e.plan) $($e.run) $($e.messages) $($e.check) $($e.items -join ',')" | Should -Be 'CONFIRMED Restore 1 3 3 False 1,2,3'
            $script:OpLog[-1] | Should -BeLike 'Restore|*|STARTED|3 messages in 2 mailboxes back from Recoverable Items; the number was typed; 0 of them only found there*SHA-256*'
            & $script:Moves | Should -Be 0
            return
        }
        & $script:Runs 'Restore' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was restored.*'
        $script:App.Incident.Record.Restore | Should -BeNullOrEmpty
        & $script:Moves | Should -Be 0
    }

    It 'what changes while the question is open stops it: <Name>' -TestCases @(
        @{ Name = 'the file of the plan'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' '); $true }; Say = '*SHA-256 is another one*' }
        @{ Name = 'the quarantine'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }; Say = '*other@x.test*' }
        @{ Name = 'the incident can only be looked at'; Do = { $script:App.Incident.Record.Folder.Damage = 'a later version'; $true }; Say = '*can only be looked at*' }
        @{ Name = 'the server'; Do = { $script:AppState.Server = 'EX2'; $true }; Say = '*made on EX1*' }
    ) {
        & $script:Gone3; & $script:Choose
        $script:Yes = $Do
        & $script:Agree
        & $script:Runs 'Restore' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Say
        & $script:Kinds | Should -Not -Match 'CONFIRMED Restore'
    }

    It 'the quarantine of the question counts, also when the plan would do' {
        & $script:Gone3; & $script:Choose
        Mock Assert-RestoreStart { }
        $script:Yes = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }
        & $script:Agree
        & $script:Runs 'Restore' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike '*quarantine mailbox was changed in Settings meanwhile*'
    }

    It 'the answer to a question that is not on the page any more starts nothing' {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnRestoreChosen'
        & $script:Do 'Look at the plan' 'Test-Restore'
        $script:App.Incident.Record.Asking = @{ Other = $true }
        & $script:Later
        & $script:Runs 'Restore' | Should -Be 0
        & $script:Kinds | Should -Not -Match 'CONFIRMED Restore'
    }

    It 'the Windows Event Log has the confirmation before the first request, and none for Check unknown' {
        & $script:Gone3; & $script:Choose
        $script:Events = @()
        & $script:Agree
        @($script:Events).Count | Should -Be 1
        $script:Events[0] | Should -BeLike 'CONFIRMED INC-* plan 1 run 3. * has confirmed that 3 messages in 2 mailboxes are put back. SHA-256 of the plan *'
        & $script:Moves | Should -Be 0
        $script:Hook.MoveItem = { 'lost' }
        & $script:DoRestore
        $script:Events = @()
        & $script:Click 'BtnCheckRestored'
        @($script:Events | Where-Object { $_ -like 'CONFIRMED*' }).Count | Should -Be 0
    }

    It 'the check of the mailboxes refuses all: there is nothing to agree to' {
        & $script:Gone3; & $script:Choose
        $script:Gone = 'a@x.test', 'b@x.test'
        & $script:Agree
        "$($script:Asked[0].Heading)|$($script:Asked[0].Yes)" | Should -Be 'The restore cannot be started|'
        & $script:Runs 'Restore' | Should -Be 0
    }

    It 'pressed twice: one question, one run' {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnRestoreChosen'; Request-PlanRestore; Close-RestoreChoice
        & $script:JobCount 'RestoreCheck' | Should -Be 1
        & $script:Do 'Look at the plan' 'Test-Restore'
        & $script:Later
        $n = $script:Started.Count
        Request-PlanRestore; Open-RestoreChoice; Start-RestoreCheck; Start-PlanVerify; Request-PlanDeletion; Start-DeleteCheck; Request-PlanCopy; Start-Incident; Clear-Incident; Request-IncidentClose; Save-ShownReport
        $script:Started.Count | Should -Be $n
    }
}

Describe 'While it restores and after it' {
    AfterEach { & $script:LetGo }

    It 'messages that were never deleted: yellow, named, and the incident can be closed' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Choose
        & $script:Agree
        & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 2 of 2. 1 message was not deleted by this program. The mailboxes were not checked after the deletion'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        & $script:Ends | Should -Be 'False True True'
        $script:OpLog[-1] | Should -BeLike 'Restore|*|INCOMPLETE|restored 2 of 2*'
    }

    It 'the last check found one left: yellow after the restore, and the incident can be closed' {
        & $script:Gone3
        & $script:AddMail 'c@x.test' 'x9'
        & $script:Click 'BtnVerify'
        & $script:DoVerify
        $script:Tab.StateBar.Tag | Should -Be 'Error'
        & $script:Choose -Not 3; & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 2 of 2. The last check found 1 message left'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:Tab.LblDetail.Text | Should -BeLike '*found 1 message left in the mailboxes*'
        & $script:Ends | Should -Be 'True True True'
        $script:OpLog[-1] | Should -BeLike 'Restore|*|INCOMPLETE|restored 2 of 2*'
    }

    It 'the page asks something else when the answer comes: nothing is started' {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnRestoreChosen'
        & $script:Do 'Look at the plan' 'Test-Restore'
        $script:Seen = 0
        Mock Show-Question { $script:Seen++; $script:App.Incident.Record.Asking = @{ Other = $true }; $true }
        & $script:Later
        $script:Seen | Should -Be 1
        $script:App.Incident.Record.Restore | Should -BeNullOrEmpty
        $script:App.Incident.Record.Asking.Other | Should -BeTrue
        $script:App.Incident.Record.Asking = $null
    }

    It 'Restoring, Restored: grey, with the folder, and this plan deletes and checks nothing any more' {
        & $script:Gone3 -Checked
        $script:Tab.StateBar.Tag | Should -Be 'Ok'
        & $script:Choose
        & $script:Agree
        & $script:Look | Should -Be 'Restored 0 of 3|Working|Stop'
        & $script:DoRestore
        & $script:Look | Should -Be 'Restored: 3 of 3||Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*3 messages are in the mailboxes again: users see them and can open them*This plan deletes nothing any more*The copies are in quar@x.test, folder INC-*'
        & $script:Draw
        (@($script:Tab.GridRestore.Items | ForEach-Object { "$($_['Outcome']) $($_['Folder'])" }) -join ',') | Should -Be 'restored \Inbox,restored \Inbox,restored \Inbox'
        "$($script:Tab.GridRestore.Visibility) $($script:Tab.GridDeletions.Visibility) $($script:Tab.GridVerify.Visibility)" | Should -Be 'Visible Collapsed Collapsed'
        $script:OpLog[-1] | Should -BeLike 'Restore|*|OK|restored 3 of 3*'
        & $script:Moves | Should -Be 2
        @($script:Mail | Where-Object { $_.Folder -eq 'F1' }).Count | Should -Be 3
        # Neither by a button nor by the code behind it
        $n = $script:Started.Count
        Start-PlanVerify; Request-PlanDeletion; Start-DeleteCheck
        $script:Started.Count | Should -Be $n
        $script:Tab.LblHint.Text | Should -BeLike '*Messages of this plan were restored*'
        & $script:Ends | Should -Be 'False True False'
    }

    It 'only some were chosen: the others stay deleted, and can be restored later' {
        & $script:Gone3 -Checked; & $script:Choose -Not 2, 3
        & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 1 of 1'
        $script:Tab.LblDetail.Text | Should -BeLike '*2 deleted messages were not chosen to be restored and stay deleted*'
        & $script:Ends | Should -Be 'True True False'
        & $script:Choose
        # They were left out on purpose
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to restore: 0 of 2'
        & $script:Click 'BtnTickAll'
        & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 3 of 3'
        & $script:Kinds | Should -Match 'RESUMED, CONFIRMED Restore'
    }

    It 'Partly restored: yellow, the reason in the list, and Retry failed asks for that one only' {
        & $script:Gone3; & $script:Choose
        & $script:Agree
        $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoRestore
        $script:Hook.Clear()
        & $script:Look | Should -Be 'Partly restored: 2 of 3, 1 was not brought back|Warning|Retry failed...,Back to the search,New search'
        $script:OpLog[-1] | Should -BeLike 'Restore|*|INCOMPLETE|restored 2 of 3*failed 1*'
        & $script:Ends | Should -Be 'True True True'
        & $script:Choose 'BtnContinueRestore'
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to restore: 1 of 1'
        & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 3 of 3'
        & $script:Moves | Should -Be 3
    }

    It 'a lost answer: unknown, Check unknown looks without a question, and nothing is moved twice' {
        & $script:Gone3; & $script:Choose
        & $script:Agree
        $script:Hook.MoveItem = { param($Who) if ($Who -like 'a*') { 'lost' } }
        & $script:DoRestore
        $script:Hook.Clear()
        & $script:Look | Should -BeLike 'Restore interrupted: 0 restored, 1 not started, 2 unknown*|Warning|Check unknown,Back to the search,New search'
        Open-RestoreChoice
        $script:Tab.LblHint.Text | Should -BeLike '*Whether some messages were restored is not known. Press Check unknown first*'
        $moves = & $script:Moves
        $script:Asked = @()
        & $script:Click 'BtnCheckRestored'
        & $script:Look | Should -BeLike 'Looking for 2 messages in the mailboxes|Working|Stop'
        & $script:DoRestore
        $script:Asked.Count | Should -Be 0
        & $script:Moves | Should -Be $moves
        & $script:Look | Should -BeLike 'Restore interrupted: 2 restored, 1 not started, 0 unknown*|Warning|Continue...,*'
        & $script:Choose 'BtnContinueRestore'
        & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 3 of 3'
        @($script:Mail | Where-Object { $_.Folder -eq 'F1' }).Count | Should -Be 3
    }

    It 'Stop, and a window that closes, let the batch at hand end: <Name>' -TestCases @(@{ Name = 'Stop' }, @{ Name = 'the window' }) {
        & $script:Gone3; & $script:Choose
        & $script:Agree
        if ($Name -eq 'Stop') { $script:Hook.MoveItem = { & $script:Click 'BtnStopRestore'; '' } }
        else {
            Test-CopyHold | Should -BeTrue
            & $script:Later
            $script:Asked[-1].Title | Should -Be 'Messages are being restored'
            $script:App.CloseAt | Should -Not -BeNullOrEmpty
            $script:App.Incident.Record.Restore.Control.Stop = $false
            $script:Hook.MoveItem = { $script:App.Incident.Record.Restore.Control.Stop = $true; '' }
        }
        & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restore interrupted: 2 restored, 1 not started, 0 unknown'
        & $script:Moves | Should -Be 1
        if ($Name -eq 'Stop') { $script:OpLog[-1] | Should -BeLike 'Restore|*|STOPPED|*stopped by the operator*' } else { & $script:App.Tabs[0].Tick; $script:Closes | Should -Be 1 }
    }

    It 'the outcome of a run for an incident that is not on the page is written, and the page stays' {
        & $script:Gone3; & $script:Choose
        & $script:Agree
        $script:App.Incident.Record.Restore.Phase = 'Ended'
        $j = & $script:Job 'Restore'
        $path = $script:App.Incident.Record.Folder
        $script:App.Incident.Record = New-IncidentRecord
        Complete-RestoreRun -Restore $j.State.Restore -Failure 'x'
        $script:OpLog[-1] | Should -BeLike 'Restore|*|FAILED|*'
        $script:App.Incident.Record.Restore | Should -BeNullOrEmpty
        Close-Incident -Incident $path
    }

    It 'the exported list has every message of the plan with its restore' {
        & $script:Gone3; & $script:Choose -Not 3
        & $script:Agree; & $script:DoRestore
        $script:Csv = Join-Path $TestDrive 'restore.csv'
        Mock Get-SavePath { $script:Csv }
        & $script:Click 'BtnExportPlan'
        $with = (& $script:LastJob 'RestoreExport').Request.Parameters.With
        (@(ConvertTo-RestoreExport @with | ForEach-Object { "$($_.Deleted) $($_.Restored) $($_.RestoredTo)".Trim() }) -join ',') | Should -Be 'OK OK \Inbox,OK OK \Inbox,OK NOT CHOSEN'
    }
}

Describe 'The next start' {
    AfterEach { & $script:LetGo }

    It 'killed during a restore: unknown, the same incident, and nothing is moved twice' {
        & $script:Gone3; & $script:Choose
        & $script:Agree
        $script:Copy = $null
        $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { $script:Copy = [System.IO.File]::ReadAllBytes((Join-Path $script:App.Incident.Record.Folder.Path 'journal.jsonl')) }; '' }
        & $script:DoRestore
        $script:Hook.Clear()
        $path = $script:App.Incident.Record.Folder.Path
        $mail = $script:Mail; $quar = $script:Quar
        $script:App.Incident.Record.Folder.Lock.Dispose()
        [System.IO.File]::WriteAllBytes((Join-Path $path 'journal.jsonl'), $script:Copy)
        & $script:Window $script:AppDataPath
        & $script:ReadList
        "$($script:Tab.GridUnfinished.Items[0]['State'])" | Should -BeLike 'Restore interrupted: 2 restored, 0 not started, 1 unknown*'
        & $script:Open
        & $script:Look | Should -BeLike 'Restore interrupted: 2 restored, 0 not started, 1 unknown|Warning|Check unknown,*'
        & $script:Online
        & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; & $script:WithWindow
        $script:Calls.Clear()
        & $script:Click 'BtnCheckRestored'
        & $script:DoRestore
        $script:Tab.LblState.Text | Should -Be 'Restored: 3 of 3'
        & $script:Moves | Should -Be 0
    }

    It 'a green incident is found among the finished ones, and its messages can still be restored' {
        & $script:Gone3 -Checked
        $mail = $script:Mail; $quar = $script:Quar
        & $script:Restart
        @($script:Tab.GridUnfinished.Items).Count | Should -Be 0
        "$(& $script:Areas) $($script:Tab.ChkFinished.Visibility)" | Should -Be 'AreaUnfinished Visible'
        $script:Tab.ChkFinished.IsChecked = $true
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        & $script:Open
        $script:Tab.StateBar.Tag | Should -Be 'Ok'
        & $script:Online
        & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; & $script:WithWindow
        & $script:Choose; & $script:Agree; & $script:DoRestore
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Restored: 3 of 3|'
        # And it stays grey
        & $script:Restart
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        & $script:Open
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Restored: 3 of 3|'
    }

    It 'the <File> was changed while the program was closed, <Name>: the page says what the list says, and it can be closed' -TestCases @(
        @{ File = 'plan'; Restore = $false; Name = 'after a green check'; Was = 'Removed: 3 messages from 2 mailboxes, 0 left' }
        @{ File = 'plan'; Restore = $true; Name = 'after a restore'; Was = 'Restored: 3 of 3' }
        @{ File = 'list of the copies'; Restore = $false; Name = 'after a green check'; Was = 'Removed: 3 messages from 2 mailboxes, 0 left' }
        @{ File = 'list of the copies'; Restore = $true; Name = 'after a restore'; Was = 'Restored: 3 of 3' }
    ) {
        & $script:Gone3 -Checked
        if ($Restore) { & $script:Choose; & $script:Agree; & $script:DoRestore }
        $path = $script:App.Incident.Record.Folder.Path
        & $script:LetGo
        [System.IO.File]::AppendAllText(@([System.IO.Directory]::GetFiles($path, $(if ($File -eq 'plan') { 'plan-*' } else { 'copies-*' })))[0], ' ')
        & $script:Restart
        $said = "$($script:Tab.GridUnfinished.Items[0]['State'])"
        $said | Should -Be "Not proven, the $File cannot be used. $Was"
        & $script:Open
        $script:Tab.LblState.Text | Should -Be $said
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:Tab.LblDetail.Text | Should -BeLike "*the $File cannot be used: *Nothing here is proven any more*"
        & $script:Online
        $can = $script:Tab.BtnVerify.Visibility, $script:Tab.BtnContinueDelete.Visibility, $script:Tab.BtnCheckRestored.Visibility -contains 'Visible'
        if ($File -eq 'plan') { $can | Should -BeFalse; & $script:Ends | Should -Be 'False True True' }
        else { $script:Tab.BtnCloseIncident.IsEnabled | Should -BeTrue }
        & $script:Close 'the file was changed'
        $script:Tab.LblState.Text | Should -BeLike "Closed by *Not proven any more*the $File cannot be used*"
        $script:Tab.StateBar.Tag | Should -Be 'Warning' -Because 'closing does not make it proven'
    }

    It 'a closed incident with a changed <File> is yellow on the page, in the list and in the report, and stays closed' -TestCases @(@{ File = 'plan-001.jsonl'; Named = 'the plan' }, @{ File = 'copies-001.jsonl'; Named = 'the list of the copies' }) {
        & $script:Gone3
        & $script:Close
        "$($script:Tab.StateBar.Tag)" | Should -Be ''
        $path = $script:App.Incident.Record.Folder.Path
        & $script:LetGo
        [System.IO.File]::AppendAllText((Join-Path $path $File), ' ')
        & $script:Restart
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        $row = $script:Tab.GridUnfinished.Items[0]
        "$($row['State'])" | Should -BeLike "Closed by *. Not proven any more, $Named cannot be used"
        & $script:Open
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be "$($row['State'])|Warning"
        $script:Tab.LblDetail.Text | Should -BeLike "*$Named cannot be used: *SHA-256*"
        $rep = Get-IncidentReport -Path $path
        "$($rep.Text)|$($rep.Level)" | Should -BeLike '*Not proven any more*|Warning'
        $script:Tab.BtnCloseIncident.IsEnabled | Should -BeFalse
    }

    It 'a file that changes while the incident is open: yellow within seconds, and no advice for a button that is off' {
        & $script:Gone3 -Checked
        & $script:Choose; & $script:Agree; & $script:DoRestore
        & $script:App.Tabs[0].Tick
        $script:Tab.StateBar.Tag | Should -Be ''
        [System.IO.File]::AppendAllText((& $script:PlanFile), ' ')
        # Not at every turn of the clock
        $script:App.Incident.Record.NextLook = [datetime]::UtcNow.AddSeconds(60)
        & $script:App.Tabs[0].Tick
        $script:Tab.StateBar.Tag | Should -Be ''
        $script:App.Incident.Record.NextLook = [datetime]::MinValue
        & $script:App.Tabs[0].Tick
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Not proven, the plan cannot be used. Restored: 3 of 3|Warning'
        $script:Tab.LblDetail.Text | Should -Not -Match '[Pp]ress (Restore|Check|Erase|Delete)'
        # Every button that is off says why, and begins as a sentence does
        foreach ($b in 'BtnRestore', 'BtnErase', 'BtnCloseIncident') { if (-not $script:Tab[$b].IsEnabled) { "$($script:Tab[$b].ToolTip)" | Should -MatchExactly '^[A-Z]' } }
    }

    It 'a file that changed during a <Run>: the operator log does not say OK' -TestCases @(@{ Run = 'restore' }, @{ Run = 'check' }) {
        & $script:Gone3
        $spoil = { [System.IO.File]::AppendAllText(@([System.IO.Directory]::GetFiles($script:App.Incident.Record.Folder.Path, 'copies-*'))[0], ' ') }
        if ($Run -eq 'restore') { & $script:Choose; & $script:Agree; & $spoil; & $script:DoRestore }
        else { & $script:Click 'BtnVerify'; & $spoil; & $script:DoVerify }
        $script:OpLog[-1] | Should -BeLike "*|INCOMPLETE|*not proven: *the list of the copies cannot be used*"
    }

    It 'without its plan nobody can look for a message whose fate is not known: that does not keep it from being closed' {
        & $script:Gone3
        & $script:Choose; & $script:Agree
        $script:Hook.MoveItem = { 'lost' }
        & $script:DoRestore
        $script:Hook.Clear()
        "$($script:Tab.BtnCloseIncident.IsEnabled) $(Get-CloseBar)" | Should -BeLike 'True what became of * is not known. Press Check unknown first*'
        $path = $script:App.Incident.Record.Folder.Path
        & $script:LetGo
        [System.IO.File]::AppendAllText((Join-Path $path 'plan-001.jsonl'), ' ')
        & $script:Restart; & $script:Open
        $script:Tab.BtnCheckRestored.Visibility | Should -Be 'Collapsed'
        Get-CloseBar | Should -BeNullOrEmpty
        & $script:Close 'the plan is gone'
        $script:Tab.LblState.Text | Should -BeLike 'Closed by *whether * restored is not known*'
    }

    It 'messages that the plan has held back keep the page yellow after a restore, and the closing names them' {
        & $script:Gone3 -Checked
        $script:App.Incident.Record.Plan.Fact.counts.heldBack = 2
        & $script:Choose -Not 3; & $script:Agree; & $script:DoRestore
        $script:Tab.LblState.Text | Should -BeLike 'Restored: 2 of 2. 2 messages *'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        & $script:Close 'the owner keeps them'
        $script:Tab.LblState.Text | Should -BeLike 'Closed by *2 messages held back by the plan*'
    }
}

Describe 'Save report' {
    AfterEach { & $script:LetGo }

    It 'a job makes it from the folder, not from the window' {
        & $script:Gone3 -Checked
        $script:Page = Join-Path $TestDrive 'page.html'
        Mock Get-SavePath { $script:Page }
        & $script:Click 'BtnReport'
        $j = & $script:LastJob 'Report'
        ($j.Request.Parameters.Keys | Sort-Object) -join ',' | Should -Be 'File,Path'
        $j.Request.Parameters.Path | Should -Be $script:App.Incident.Record.Folder.Path
        $j.Request.NoExchange | Should -BeTrue
        # The window says something else: the report does not take it
        $script:App.Incident.Record.Delete.Control.Outcome.Clear()
        $with = $j.Request.Parameters
        & $j.OnComplete (Save-IncidentReport @with) $j.State
        [System.IO.File]::ReadAllText($script:Page) | Should -Match 'Removed: 3 messages from 2 mailboxes, 0 left'
        $script:Ui.LblStatus.Text | Should -BeLike 'The report is in *page.html, its table in page.csv'
    }

    It 'why it was not written stands on the page' {
        & $script:Gone3
        Mock Get-SavePath { Join-Path $TestDrive 'x.html' }
        & $script:Click 'BtnReport'
        $j = & $script:LastJob 'Report'
        & $j.OnError 'The report was not written: disk full' $j.State
        $script:Tab.LblHint.Text | Should -Be 'The report was not written: disk full'
    }
}

Describe 'Close incident' {
    AfterEach { & $script:LetGo }

    It 'with an unknown outcome it asks for Check unknown first, and after that it can be closed and names them' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'lost' } }
        & $script:Close
        $script:Asked.Count | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'The incident was not closed: what became of 1 message is not known. Press Check unknown first*'
        & $script:Kinds | Should -Not -Match 'CONCLUDED'
        # The mailbox never answers again
        $script:Hook.FindItem = { param($Who) if ($Who -like 'b*') { 'ErrorNonExistentMailbox' } }
        $script:Hook.GetItem = { param($Who) if ($Who -like 'b*') { 'ErrorNonExistentMailbox' } }
        & $script:Click 'BtnCheckDeleted'
        & $script:DoDelete
        if ($script:App.Incident.Record.Delete.Phase -eq 'Running') { Stop-VerifyNow -Reason 'x' }
        $script:Tab.LblState.Text | Should -BeLike '*1 unknown*'
        & $script:Close
        $script:Tab.LblState.Text | Should -BeLike 'Closed by *what became of 1 message is not known*'
        $script:Tab.StateBar.Tag | Should -Be ''
        $e = @(& $script:Journal)[-1]
        "$($e.type) $($e.plan) $($e.reason) $($e.open.unknown) $($e.open.deleted)" | Should -Be 'CONCLUDED 1 the mailbox is gone for good 1 2'
    }

    It 'grey, says who, when, why and what was open, and nothing more is copied, deleted or checked' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        $calls = $script:Calls.Count
        & $script:Close
        $q = $script:Asked[-1]
        "$($q.Title)|$($q.Reason)|$(($q.Rows | Where-Object Name -EQ 'Open').Text)" | Should -BeLike 'Close incident|True|*1 message not deleted*'
        & $script:Look | Should -BeLike 'Closed by *1 message not deleted*||*Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike 'Closed at * by * on *. Reason: the mailbox is gone for good*Before that: *Closing has deleted nothing and moved nothing*'
        $script:Calls.Count | Should -Be $calls
        $script:Events[-1] | Should -BeLike 'CLOSED INC-*Reason: the mailbox is gone for good*'
        "$($script:OpLog[-2])`n$($script:OpLog[-1])" | Should -BeLike "Close incident|INC-*|STARTED|Reason: the mailbox*Close incident|INC-*|OK|*"
        $n = $script:Started.Count
        Start-PlanVerify; Request-PlanDeletion; Start-DeleteCheck; Request-PlanCopy; Request-IncidentClose
        $script:Started.Count | Should -Be $n
        & $script:Ends | Should -Be 'True True False'
        # The journal has no damage by it, and the list does not show it
        & $script:Restart
        @($script:Tab.GridUnfinished.Items).Count | Should -Be 0
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        & $script:Open
        & $script:Look | Should -BeLike 'Closed by *||*'
    }

    It 'a restore opens it again' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Close
        $script:Yes = $true
        & $script:Choose
        & $script:Look | Should -BeLike 'Choose the messages to restore: 2 of 2|Warning|*'
        & $script:Agree; & $script:DoRestore
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Restored: 2 of 2. 1 message was not deleted by this program. The mailboxes were not checked after the deletion|Warning'
        $story = Get-IncidentStory -Path $script:App.Incident.Record.Folder.Path
        "$($story.Damage)|$($story.ClosedNow)" | Should -Be '|False'
    }

    It 'not while something runs, not a green one, not without a plan that was begun' {
        & $script:Gone3
        & $script:Choose; & $script:Agree
        "$($script:Tab.BtnCloseIncident.IsEnabled) $($script:Tab.BtnCloseIncident.ToolTip)" | Should -Be 'False Something is still running'
        $script:Asked = @()
        Request-IncidentClose; Complete-IncidentClose -Reason 'the mailbox is gone'
        "$($script:Asked.Count) $(& $script:Kinds)" | Should -Not -Match 'CONCLUDED'
        & $script:DoRestore
        & $script:LetGo
        & $script:Gone3 -Checked
        "$($script:Tab.BtnCloseIncident.IsEnabled) $($script:Tab.BtnCloseIncident.ToolTip)" | Should -Be 'False It is finished already'
        Complete-IncidentClose -Reason 'the mailbox is gone'
        & $script:Kinds | Should -Not -Match 'CONCLUDED'
        $script:Tab.StateBar.Tag | Should -Be 'Ok'
    }

    It 'a restored message whose fate nobody has looked for keeps it from being closed' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { 'lost' } }
        & $script:DoRestore
        & $script:Close
        $script:Tab.LblHint.Text | Should -BeLike 'The incident was not closed: what became of 1 message is not known. Press Check unknown first*'
        & $script:Kinds | Should -Not -Match 'CONCLUDED'
    }

    It 'the incident on the page changed while the question was open: neither of them is closed' {
        & $script:Gone3
        $script:Yes = { $script:App.Answered = 'gone for good'; $script:App.Incident.Record = $script:App.Incident.Record.Clone(); $script:App.Incident.Record.Asking = $null; $script:Free = -not (Get-CloseBar); $true }
        & $script:Click 'BtnCloseIncident'
        # Nothing else would have kept it from being closed
        $script:Free | Should -BeTrue
        & $script:Kinds | Should -Not -Match 'CONCLUDED'
        $script:App.Incident.Record.Closed | Should -BeNullOrEmpty
    }

    It 'back at the search the page says that messages are back, and that it is closed; a closed one has no Check again' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        $script:Tab.BtnVerify.Visibility | Should -Be 'Visible'
        & $script:Choose -Not 2; & $script:Agree; & $script:DoRestore
        & $script:Click 'BtnBack'
        $script:Tab.LblDetail.Text | Should -BeLike '*were deleted by plan 1*1 message is in the mailboxes again*'
        $script:Tab.LblDetail.Text | Should -Not -BeLike '*was closed*'
        & $script:Click 'BtnShowPlan'
        & $script:Close
        $script:Tab.BtnVerify.Visibility | Should -Be 'Collapsed'
        & $script:Click 'BtnBack'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message is in the mailboxes again*The incident was closed by *Reason: the mailbox is gone for good*'
    }

    It 'closed after a check that has left something: Check again is gone' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoVerify
        & $script:Close
        $script:Tab.LblState.Text | Should -BeLike 'Closed by *'
        "$($script:Tab.BtnVerify.Visibility) $($script:Tab.BtnContinueDelete.Visibility)" | Should -Be 'Collapsed Collapsed'
    }

    It 'without a reason, and without its logs, it is not closed: <Name>' -TestCases @(
        @{ Name = 'nothing typed'; Reason = '  '; Do = {}; Say = '*Type the reason*' }
        @{ Name = 'a line break'; Reason = "gone`nfor good"; Do = {}; Say = '*control character*' }
        @{ Name = 'operator log'; Reason = 'gone for good'; Do = { $script:LogFails = 'STARTED' }; Say = '*operator log cannot be written*' }
        @{ Name = 'journal'; Reason = 'gone for good'; Do = { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'CONCLUDED' } }; Say = '*disk full*' }
    ) {
        & $script:Gone3
        & $Do
        & $script:Close $Reason
        $script:Tab.LblHint.Text | Should -BeLike "The incident was not closed.$Say"
        & $script:Kinds | Should -Not -Match 'CONCLUDED'
        $script:App.Incident.Record.Closed | Should -BeNullOrEmpty
    }

    It 'the question needs a text, and Enter neither closes the incident nor loses what was typed' {
        $code = Get-Content "$script:GuiRoot/Dialogs.ps1" -Raw
        $code | Should -Match '\$ui\.BtnNo\.IsDefault = \$false'
        $code | Should -Match '\$q\.BtnYes\.IsEnabled = -not \$why'
    }
}

Describe 'The quarantine is known by its GUID' {
    AfterEach { & $script:LetGo }

    It 'the first copy writes it, and the mailbox is refused later under any address' {
        & $script:Window; & $script:Online
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        & $script:Has 'a@x.test' @(& $script:Item 'i1'); & $script:Has 'b@x.test'; & $script:Has 'c@x.test'
        & $script:Bring 'Search' $null
        & $script:App.Tabs[0].Tick
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:NewCopyBox; & $script:AddMail 'a@x.test' 'i1'
        & $script:WithWindow
        & $script:Click 'BtnCopy'
        & $script:Bring 'CopyCheck' ([PSCustomObject]@{ Ok = $true; Messages = 1; Mailboxes = 1; Bytes = 1; Rows = @(); Guid = 'g-quar@x.test' })
        & $script:Later
        @(& $script:Journal | Where-Object { $_.type -ceq 'CONFIRMED' })[0].quarantineGuid | Should -Be 'g-quar@x.test'
        $former = Get-FormerQuarantine -Root (Get-IncidentRoot)
        $former | Should -Contain 'guid:g-quar@x.test'
    }
}
