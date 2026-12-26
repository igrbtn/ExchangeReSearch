# The step Erase for good of the tab Incident: when it is offered, the number that has to be typed, what is
# written before what, Stop, Check unknown, Retry failed, the next start, and what the other steps say after it

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns', 'DeletePageStandIns', 'ErasePageStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }

}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'When an erasing is offered' {
    AfterEach { & $script:LetGo }

    It 'after a complete check: all have a tick, nothing is sent, and the page says what it means' {
        & $script:Gone3
        & $script:Ends | Should -Be 'True True True False'
        & $script:Choose
        & $script:Look | Should -Be 'Choose the messages to erase for good: 3 of 3|Warning|Erase 3 messages for good...,Untick all,Cancel,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*What is erased cannot be restored. The only copy is then in the quarantine*this plan deletes nothing any more*'
        & $script:Ends | Should -Be 'False False False False'
        & $script:Kinds | Should -Not -Match 'Erase'
        & $script:Click 'BtnRestoreCancel'
        & $script:Ends | Should -Be 'True True True False'
        & $script:Wipes | Should -Be 0
    }

    It 'the button is off and says why: <Name>' -TestCases @(
        @{ Name = 'not checked after the deletion'; NoCheck = $true; Do = {}; Say = 'The mailboxes were not checked after the deletion. Press Check again first*' }
        @{ Name = 'the check is too old'; Do = { $script:App.Incident.Record.Delete.Verify.Count.to = Format-UtcTime ([datetime]::UtcNow.AddHours(-5)) }; Say = 'The last check is 5 h* old, more than the 4 hours of the settings*' }
        @{ Name = 'a mailbox was not read'; Do = { $script:App.Incident.Record.Delete.Verify.Count.notRead = 1 }; Say = 'The last check is not complete: 1 mailbox could not be checked*' }
        @{ Name = 'the plan was changed'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' '); $script:App.Incident.Record.Looked = [datetime]::MinValue; Update-PageFault -Now }; Say = 'The plan cannot be used*' }
    ) {
        & $script:Gone3 -NoCheck:([bool]$NoCheck)
        try { & $Do } catch { if ("$_" -notlike '*Update-PageFault*' -and "$_" -notlike '*parameter*') { throw } }
        if ($Name -eq 'the plan was changed') { $script:App.Incident.Record.Fault = Get-StoryFault -Story (Get-IncidentStory -Path $script:App.Incident.Record.Folder.Path) }
        Show-Incident
        $script:Tab.BtnErase.IsEnabled | Should -BeFalse
        "$($script:Tab.BtnErase.ToolTip)" | Should -BeLike $Say
        # Neither by the code behind it
        $n = $script:Started.Count
        Open-EraseChoice
        $script:Started.Count | Should -Be $n
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was erased. *'
    }

    It 'a deletion with an unknown outcome is looked at first' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'lost' } } -NoCheck
        $script:Tab.BtnErase.IsEnabled | Should -BeFalse
        "$($script:Tab.BtnErase.ToolTip)" | Should -BeLike '*of the deletion is not known. Press Check unknown first*'
    }

    It 'one without an answer of the server is named, has no tick, and is confirmed apart' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'lost' } } -NoCheck
        & $script:Click 'BtnCheckDeleted'
        & $script:DoDelete
        if ($script:App.Incident.Record.Delete.Phase -ne 'Running') { & $script:Click 'BtnVerify' }
        & $script:DoVerify
        & $script:Choose
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to erase for good: 2 of 3'
        $script:Tab.LblDetail.Text | Should -BeLike '*only found in Recoverable Items*not ticked by itself*'
        $script:App.Incident.Record.Choice.Table.Rows[2]['Include'] = $true
        & $script:App.Tabs[0].Tick
        & $script:Agree
        ($script:Asked[0].Rows | Where-Object Name -EQ 'Not proven').Text | Should -BeLike '*did not confirm*1 message*'
        $e = @(& $script:Journal | Where-Object { $_.type -ceq 'CONFIRMED' -and $_.action -ceq 'Erase' })[0]
        "$($e.items -join ',')|$($e.found -join ',')|$($e.messages)" | Should -Be '1,2|3|3'
    }
}

Describe 'Before the erasing' {
    AfterEach { & $script:LetGo }

    It 'the number has to be typed, what is lost is named, and No starts nothing' {
        & $script:Gone3; & $script:Choose -Not 3
        $script:Yes = $false
        & $script:Agree
        $q = $script:Asked[0]
        "$($q.Heading)|$($q.Yes)|$($q.No)|$($q.Number)" | Should -Be 'Erase 2 messages of 1 mailbox for good? This cannot be undone|Erase 2 messages for good|Cancel|2'
        ($q.Rows | Where-Object Name -EQ 'Cannot be undone').Level | Should -Be 'Warning'
        ($q.Rows | Where-Object Name -EQ 'The only copy').Text | Should -BeLike '*quar@x.test, folder INC-*'
        ($q.Rows | Where-Object Name -EQ 'A copy stays').Text | Should -BeLike 'in 1 mailbox: 1 on hold*'
        ($q.Rows | Where-Object Name -EQ 'Stay recoverable').Text | Should -Be '1 deleted message not chosen'
        & $script:Runs 'Erase' | Should -Be 0
        & $script:Kinds | Should -Not -Match 'Erase'
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to erase for good: 2 of 3'
    }

    It 'both logs come before the first request: <Name>' -TestCases @(@{ Name = 'in this order' }, @{ Name = 'operator log' }, @{ Name = 'journal' }) {
        & $script:Gone3; & $script:Choose
        if ($Name -eq 'operator log') { $script:LogFails = 'STARTED' } elseif ($Name -eq 'journal') { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -eq 'CONFIRMED' } }
        & $script:Agree
        if ($Name -eq 'in this order') {
            (@($script:Order | Select-Object -Last 2) -join ', ') | Should -BeLike 'log Erase INC-* plan 1 STARTED, Erase INC-* plan 1'
            $e = @(& $script:Journal)[-1]
            "$($e.type) $($e.action) $($e.plan) $($e.messages) $($e.check) $($e.items -join ',') $($e.facts.hold)" | Should -Be 'CONFIRMED Erase 1 3 False 1,2,3 a@x.test'
            $script:OpLog[-1] | Should -BeLike 'Erase|*|STARTED|3 messages in 2 mailboxes out of Recoverable Items for good; the number was typed*SHA-256*'
            $script:Events[-1] | Should -BeLike 'CONFIRMED INC-* has confirmed that 3 messages in 2 mailboxes are erased for good*'
            & $script:Wipes | Should -Be 0
            return
        }
        & $script:Runs 'Erase' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was erased.*'
        $script:App.Incident.Record.Erase | Should -BeNullOrEmpty
        & $script:Wipes | Should -Be 0
    }

    It 'what changes while the question is open stops it: <Name>' -TestCases @(
        @{ Name = 'the file of the plan'; Do = { [System.IO.File]::AppendAllText((& $script:PlanFile), ' '); $true }; Say = '*SHA-256 is another one*' }
        @{ Name = 'the quarantine'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' }; $true }; Say = '*other@x.test*' }
        @{ Name = 'the incident can only be looked at'; Do = { $script:App.Incident.Record.Folder.Damage = 'a later version'; $true }; Say = '*can only be looked at*' }
        @{ Name = 'the server'; Do = { $script:AppState.Server = 'EX2'; $true }; Say = '*made on EX1*' }
        @{ Name = 'the check grew too old'; Do = { $script:App.Incident.Record.Delete.Verify.Count.to = Format-UtcTime ([datetime]::UtcNow.AddHours(-5)); $true }; Say = '*The last check is*old*' }
    ) {
        & $script:Gone3; & $script:Choose
        $script:Yes = $Do
        & $script:Agree
        & $script:Runs 'Erase' | Should -Be 0
        $script:Tab.LblHint.Text | Should -BeLike $Say
        & $script:Kinds | Should -Not -Match 'CONFIRMED Erase'
    }

    It 'an answer to a question that is not on the page any more, or that is no yes, starts nothing' {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnEraseChosen'
        & $script:Do 'Look at the plan,' 'Test-Erase'
        $script:App.Incident.Record.Asking = @{ Other = $true }
        & $script:Later
        & $script:Runs 'Erase' | Should -Be 0
        $script:App.Incident.Record.Asking = $null
        $script:Yes = { 'True' }
        & $script:Agree
        & $script:Runs 'Erase' | Should -Be 0
    }

    It 'the question belongs to nothing any more when it is answered: yes starts nothing' {
        & $script:Gone3; & $script:Choose
        $script:Yes = { $script:App.Incident.Record.Asking = @{ Other = $true }; $true }
        & $script:Agree
        $script:Asked.Count | Should -Be 1
        & $script:Runs 'Erase' | Should -Be 0
        & $script:Kinds | Should -Not -Match 'CONFIRMED Erase'
    }

    It 'pressed twice: one question, one run, and nothing else begins meanwhile' {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnEraseChosen'; Request-PlanErase; Request-PlanRestore; Close-RestoreChoice
        & $script:JobCount 'EraseCheck' | Should -Be 1
        & $script:Do 'Look at the plan,' 'Test-Erase'
        & $script:Later
        $n = $script:Started.Count
        Request-PlanErase; Open-EraseChoice; Start-EraseCheck; Open-RestoreChoice; Start-RestoreCheck; Start-PlanVerify; Request-PlanDeletion; Start-DeleteCheck; Request-PlanCopy; Start-Incident; Clear-Incident; Request-IncidentClose; Save-ShownReport
        $script:Started.Count | Should -Be $n
    }

    It 'the list for a restore is not the list for an erasing' {
        & $script:Gone3; & $script:Choose 'BtnRestore'
        Request-PlanErase
        & $script:JobCount 'EraseCheck' | Should -Be 0
        $script:Tab.BtnEraseChosen.Visibility | Should -Be 'Collapsed'
    }
}

Describe 'While it erases and after it' {
    AfterEach { & $script:LetGo }

    It 'Erasing, Erased with copies on hold: grey, with what users and an administrator can recover' {
        & $script:Gone3
        $script:Tab.StateBar.Tag | Should -Be 'Ok'
        & $script:Choose; & $script:Agree
        & $script:Look | Should -Be 'Erased 0 of 3|Working|Stop'
        & $script:DoErase
        & $script:Look | Should -Be 'Erased for good: 3 of 3. Copies of 2 stay for an administrator||Check again,Show mailboxes,Back to the search,New search'
        $script:Tab.LblDetail.Text | Should -BeLike '*Users can no longer recover 3 of 3 messages*Of 2 messages a copy lies*1 mailbox was on hold*cannot be restored. Their copies are in quar@x.test, folder INC-*'
        (@($script:Tab.GridErase.Items | Sort-Object { [int]$_['No'] } | ForEach-Object { "$($_['Outcome']): $($_['Left'])" }) -join ',') | Should -Be 'erased: administrator only,erased: administrator only,erased: nothing found'
        "$($script:Tab.GridErase.Visibility) $($script:Tab.GridDeletions.Visibility) $($script:Tab.GridRestore.Visibility)" | Should -Be 'Visible Collapsed Collapsed'
        $script:OpLog[-1] | Should -BeLike 'Erase|*|OK|erased 3 of 3*users can no longer recover 3; a copy stays for an administrator of 2*'
        & $script:Wipes | Should -Be 2
        # Restore is over for them
        & $script:Ends | Should -Be 'False False True False'
        "$($script:Tab.BtnRestore.ToolTip)" | Should -BeLike '*rased*quar@x.test*'
        $script:Quar.Items.Count | Should -Be 3
        # This plan deletes nothing any more
        $n = $script:Started.Count
        Request-PlanDeletion; Start-DeleteCheck
        $script:Started.Count | Should -Be $n
    }

    It 'nothing on hold: green, only then' {
        & $script:Gone3
        $script:Boxes['a@x.test'] = @{ LitigationHoldEnabled = $false }
        & $script:Choose; & $script:Agree; & $script:DoErase
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Erased for good: 3 of 3|Ok'
        # A check after it: the erased ones are neither lost nor purged by somebody
        & $script:Click 'BtnVerify'
        & $script:DoVerify
        $c = $script:App.Incident.Record.Delete.Verify.Count
        "$($c.erased) $($c.purged) $($c.away) $($c.left) $($c.notSought)" | Should -Be '3 0 0 0 0'
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be 'Erased for good: 3 of 3|Ok'
    }

    It 'the check after an erasing finds a message in a folder: red' {
        & $script:Wiped
        & $script:AddMail 'c@x.test' 'x9'
        & $script:Click 'BtnVerify'
        & $script:DoVerify
        $script:Tab.StateBar.Tag | Should -Be 'Error'
        $script:Tab.LblState.Text | Should -BeLike 'Erased for good: 3 of 3*The deletion before it: *'
    }

    It 'partly erased, and then the check finds one in a folder: red, and the numbers beside it are those of the erasing' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoErase
        $script:Hook.Clear()
        & $script:AddMail 'c@x.test' 'x9'
        & $script:Click 'BtnVerify'
        & $script:DoVerify
        "$($script:Tab.StateBar.Tag)|$($script:Tab.LblState.Text)" | Should -BeLike 'Error|Partly erased: 2 of 3, 1 not erased. The deletion before it: Not finished: 1 message is left*'
        # The table comes in a later turn of the timer
        $script:App.Incident.Record.Erase.NextDraw = [datetime]::MinValue
        Show-Incident
        $names = @($script:Tab.GridNumbers.Items | ForEach-Object { $_['Name'] })
        $names | Should -Contain 'Chosen to be erased'
        $names | Should -Not -Contain 'Mailboxes checked again'
    }

    It 'Partly erased: yellow, the reason in the list, and Retry failed asks for that one only' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoErase
        $script:Hook.Clear()
        & $script:Look | Should -Be 'Partly erased: 2 of 3, 1 not erased|Warning|Check again,Retry failed...,Show mailboxes,Back to the search,New search'
        $script:OpLog[-1] | Should -BeLike 'Erase|*|INCOMPLETE|erased 2 of 3*failed 1*'
        & $script:Choose 'BtnContinueErase'
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to erase for good: 1 of 1'
        & $script:Agree; & $script:DoErase
        $script:Tab.LblState.Text | Should -BeLike 'Erased for good: 3 of 3*'
        & $script:Kinds | Should -Match 'RESUMED, CONFIRMED Erase'
        & $script:Wipes | Should -Be 3
    }

    It 'a lost answer: unknown, Check unknown looks without a question, and nothing is sent twice' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { 'lost' }
        & $script:DoErase
        $script:Hook.Clear()
        & $script:Look | Should -BeLike 'Not known whether 2 messages are erased: 0 of 3 erased, 2 unknown, 1 not started|Warning|Check unknown,*'
        & $script:Ends | Should -Be 'True False True True'
        Open-RestoreChoice
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was restored. *Press Check unknown first*'
        Get-CloseBar | Should -BeLike '*Press Check unknown first*'
        $script:Asked = @()
        & $script:Click 'BtnCheckErased'
        & $script:DoErase
        $script:Asked.Count | Should -Be 0
        & $script:Wipes | Should -Be 1
        $script:Tab.LblState.Text | Should -BeLike 'Erasing interrupted: 0 of 3 erased, 1 not started, 2 gone without an answer of the server'
        & $script:Choose 'BtnContinueErase'; & $script:Agree; & $script:DoErase
        $script:Tab.LblState.Text | Should -BeLike 'Erased for good: 1 of 3, 2 gone without an answer of the server*'
        $script:Tab.StateBar.Tag | Should -Not -Be 'Ok'
        & $script:Wipes | Should -Be 2
    }

    It 'Stop, and a window that closes, let the batch at hand end: <Name>' -TestCases @(@{ Name = 'Stop' }, @{ Name = 'the window' }) {
        & $script:Gone3; & $script:Choose; & $script:Agree
        if ($Name -eq 'Stop') { $script:Hook.DeleteItem = { & $script:Click 'BtnStopErase'; '' } }
        else {
            Test-CopyHold | Should -BeTrue
            & $script:Later
            $script:Asked[-1].Title | Should -Be 'Messages are being erased'
            $script:App.Incident.Record.Erase.Control.Stop = $false
            $script:Hook.DeleteItem = { $script:App.Incident.Record.Erase.Control.Stop = $true; '' }
        }
        & $script:DoErase
        $script:Tab.LblState.Text | Should -Be 'Erasing interrupted: 2 of 3 erased, 1 not started'
        & $script:Wipes | Should -Be 1
        if ($Name -eq 'Stop') { $script:OpLog[-1] | Should -BeLike 'Erase|*|STOPPED|*stopped by the operator*' } else { & $script:App.Tabs[0].Tick; $script:Closes | Should -Be 1 }
    }

    It 'some were restored: only the others can be erased, and the other way round' {
        & $script:Gone3; & $script:Choose 'BtnRestore' -Not 2, 3
        & $script:AgreeBack; & $script:DoRestore
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
        & $script:Choose
        $script:App.Incident.Record.Choice.Table.Rows.Count | Should -Be 2
        & $script:Agree; & $script:DoErase
        $script:Tab.LblState.Text | Should -BeLike 'Erased for good: 2 of 2*1 message is in the mailboxes again*'
        $script:Tab.StateBar.Tag | Should -Not -Be 'Ok'
        & $script:LetGo
        & $script:Gone3; & $script:Choose -Not 2, 3; & $script:Agree; & $script:DoErase
        & $script:Choose 'BtnRestore'
        $script:App.Incident.Record.Choice.Table.Rows.Count | Should -Be 2
        & $script:AgreeBack
        ($script:Asked[-1].Rows | Where-Object Name -EQ 'Erased for good').Text | Should -BeLike '1 message was erased and cannot be restored. Its copy is in quar@x.test*'
        & $script:DoRestore
        $script:Tab.LblState.Text | Should -BeLike 'Restored: 2 of 2*'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message was erased for good*'
    }

    It 'a file that changed during the run is named in the operator log, and the page is yellow' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { [System.IO.File]::AppendAllText(@([System.IO.Directory]::GetFiles($script:App.Incident.Record.Folder.Path, 'copies-*'))[0], ' '); '' }
        & $script:DoErase
        $script:OpLog[-1] | Should -BeLike 'Erase|*|*not proven: *the list of the copies cannot be used*'
        $script:OpLog[-1] | Should -Not -BeLike 'Erase|*|OK|*'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:Tab.LblState.Text | Should -BeLike 'Not proven*'
    }

    It 'the exported list has every message of the plan with its erasing' {
        & $script:Gone3; & $script:Choose -Not 3; & $script:Agree; & $script:DoErase
        $script:Csv = Join-Path $TestDrive 'erase.csv'
        Mock Get-SavePath { $script:Csv }
        & $script:Click 'BtnExportPlan'
        $with = (& $script:LastJob 'EraseExport').Request.Parameters.With
        (@(ConvertTo-EraseExport @with | ForEach-Object { "$($_.Deleted) $($_.Erased) $($_.LeftAfterErasing)".Trim() }) -join ',') | Should -Be 'OK OK administrator only,OK OK administrator only,OK NOT CHOSEN'
    }
}

Describe 'The next start after an erasing' {
    AfterEach { & $script:LetGo }

    It 'killed during it: unknown, the same incident, and nothing is sent twice' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Copy = $null
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { $script:Copy = [System.IO.File]::ReadAllBytes((Join-Path $script:App.Incident.Record.Folder.Path 'journal.jsonl')) }; '' }
        & $script:DoErase
        $script:Hook.Clear()
        $path = $script:App.Incident.Record.Folder.Path
        $mail = $script:Mail; $quar = $script:Quar; $places = $script:Places
        $script:App.Incident.Record.Folder.Lock.Dispose()
        [System.IO.File]::WriteAllBytes((Join-Path $path 'journal.jsonl'), $script:Copy)
        & $script:Window $script:AppDataPath
        & $script:ReadList
        "$($script:Tab.GridUnfinished.Items[0]['State'])" | Should -BeLike 'Not known whether 1 message is erased: 2 of 3 erased, 1 unknown*'
        & $script:Open
        & $script:Look | Should -BeLike 'Not known whether 1 message is erased*|Warning|Check unknown,*'
        & $script:Online
        & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; $script:Places = $places; & $script:WithWindow
        $script:Calls.Clear()
        & $script:Click 'BtnCheckErased'
        & $script:DoErase
        $script:Tab.LblState.Text | Should -BeLike 'Erased for good: 2 of 3, 1 gone without an answer of the server*'
        & $script:Wipes | Should -Be 0
    }

    It 'the page and the list say the same after the next start' {
        & $script:Wiped
        $was = "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)"
        $detail = $script:Tab.LblDetail.Text
        & $script:Restart
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        "$($script:Tab.GridUnfinished.Items[0]['State'])" | Should -Be ($was -split '\|')[0]
        & $script:Open
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be $was
        $script:Tab.LblDetail.Text | Should -Be $detail
    }

    It 'a changed plan: yellow, closed with a reason, and never green or proven again' {
        & $script:Wiped
        $path = $script:App.Incident.Record.Folder.Path
        & $script:LetGo
        [System.IO.File]::AppendAllText((Join-Path $path 'plan-001.jsonl'), ' ')
        & $script:Restart; & $script:Open
        $script:Tab.LblState.Text | Should -BeLike 'Not proven, the plan cannot be used. Erased for good: 3 of 3*'
        $script:Tab.StateBar.Tag | Should -Be 'Warning'
        $script:Tab.BtnErase.IsEnabled | Should -BeFalse
        $script:Tab.LblDetail.Text | Should -Not -BeLike '*Press Check*'
    }

    It 'a closed incident erases nothing any more' {
        & $script:Gone3
        $script:App.Incident.Record.Closed = @{ x = 1 }
        { Assert-EraseStart } | Should -Throw '*closed*'
        $script:App.Incident.Record.Closed = $null
    }
}

Describe 'The page of an erasing, line by line' {
    BeforeAll {
        $script:Now = { $script:App.Incident.Record.Erase.NextDraw = [datetime]::MinValue; Show-Incident }
        $script:Say2 = { "$($script:Tab.LblDetail.Text)" -split "`n" }
    }
    AfterEach { & $script:LetGo }

    It 'the start has its own look at what is not possible: <Name>' -TestCases @(
        @{ Name = 'no plan'; Do = { $script:App.Incident.Record.Plan = $null }; Say = 'No message of a plan was deleted' }
        @{ Name = 'nothing was deleted'; Do = { $script:App.Incident.Record.Delete = $null }; Say = 'No message of a plan was deleted' }
        @{ Name = 'closed, also for a look'; Do = { $script:App.Incident.Record.Closed = @{ at = 'x' } }; Say = 'The incident is closed' }
        @{ Name = 'mailboxes are being checked'; Do = { $script:App.Incident.Record.Delete.Phase = 'Running' }; Say = 'Messages are being deleted or mailboxes are being checked' }
    ) {
        & $script:Gone3
        $keep = $script:App.Incident.Record.Clone()
        Mock Assert-CopyStart {}
        & $Do
        try { { Assert-EraseStart -Check } | Should -Throw $Say } finally { foreach ($k in 'Plan', 'Delete', 'Closed') { $script:App.Incident.Record[$k] = $keep[$k] }; $script:App.Incident.Record.Delete.Phase = 'Ended' }
    }

    It 'without a tick nothing is asked' {
        & $script:Gone3; & $script:Choose -Not 1, 2, 3
        Request-PlanErase
        & $script:JobCount 'EraseCheck' | Should -Be 0
        $script:Tab.LblHint.Text | Should -Be 'Nothing was erased. No message has a tick'
    }

    It 'the look before the question: <Name>' -TestCases @(
        @{ Name = 'it failed'; Do = { param($J) & $J.OnError 'no server' $J.State }; Say = 'Nothing was erased. no server'; Asks = 0 }
        @{ Name = 'it gave no answer'; Do = { param($J) & $J.OnComplete $null $J.State }; Say = 'Nothing was erased. the job gave no answer'; Asks = 0 }
        @{ Name = 'it belongs to another question'; Do = { param($J) $script:App.Incident.Record.Asking = @{ Other = 1 }; & $J.OnError 'late' $J.State }; Say = 'Looking at the plan*'; Asks = 0 }
        @{ Name = 'the window closes'; Do = { param($J) & $J.OnComplete (& $script:Answer) $J.State; $script:App.Closing = $true }; Say = '*'; Asks = 0 }
        @{ Name = 'it says that nothing can start'; Do = { param($J) & $J.OnComplete (& $script:Answer -Ok $false) $J.State }; Say = '*'; Asks = 1 }
    ) {
        & $script:Gone3; & $script:Choose
        & $script:Click 'BtnEraseChosen'
        & $Do (& $script:Job 'Look at the plan,')
        & $script:Later
        $script:App.Closing = $false
        $script:Asked.Count | Should -Be $Asks
        $script:Tab.LblHint.Text | Should -BeLike $Say
        & $script:Runs 'Erase' | Should -Be 0
        if ($Asks) { "$($script:Asked[0].Yes)|$($script:Asked[0].Number)|$($script:Asked[0].No)|$($script:Asked[0].Heading)" | Should -Be '||Close|The erasing cannot be started' }
    }

    It 'the page shows another incident when the answer comes: nothing starts' {
        & $script:Gone3; & $script:Choose
        $script:Yes = { $script:App.Incident.Record.Asking = @{ Other = 1 }; $true }
        & $script:Agree
        & $script:Runs 'Erase' | Should -Be 0
        $script:App.Incident.Record.Asking = $null
    }

    It 'the start checks again what was confirmed: <Name>' -TestCases @(
        @{ Name = 'another quarantine'; With = @{ Quarantine = 'other@x.test'; Messages = 1 }; Say = 'Nothing was erased. The quarantine mailbox was changed in Settings meanwhile' }
        @{ Name = 'another number'; With = @{ Quarantine = 'quar@x.test'; Messages = 2 }; Say = 'Nothing was erased. The number of messages has changed meanwhile' }
    ) {
        & $script:Gone3
        Start-PlanErase -Connection (Get-SearchConnection) -No 1 -Mailboxes 1 @With
        $script:Tab.LblHint.Text | Should -Be $Say
        & $script:Runs 'Erase' | Should -Be 0
        @($script:OpLog | Where-Object { $_ -like 'Erase|*' }).Count | Should -Be 0 -Because 'nothing had begun'
    }

    It 'Check unknown has its own name in the log, in the state and when it cannot start' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { 'lost' }
        & $script:DoErase
        $script:Hook.Clear()
        & $script:Click 'BtnCheckErased'
        $script:Tab.LblState.Text | Should -Be 'Looking for 2 messages in the mailboxes'
        $script:OpLog[-1] | Should -BeLike 'Check erased|*|STARTED|looking for 2 messages*'
        $e = @(& $script:Journal | Where-Object { $_.type -ceq 'CONFIRMED' -and $_.action -ceq 'Erase' })
        "$($e[-1].check) $($e[-1].messages)" | Should -Be 'True 0'
        & $script:DoErase
        $script:OpLog[-1] | Should -BeLike 'Check erased|*'
        @($script:Events | Where-Object { $_ -like 'CONFIRMED*erased for good*' }).Count | Should -Be 1 -Because 'only the erasing is confirmed'
        $script:App.Incident.Record.Erase.Control.Outcome[3] = New-EraseOutcome -No 3 -Outcome UNKNOWN
        $script:LogFails = @('STARTED')
        try { Start-EraseCheck } finally { $script:LogFails = $null }
        $script:Tab.LblHint.Text | Should -BeLike 'Nothing was checked. *'
    }

    It 'the journal fails when it starts: FAILED in the operator log, and the run is over' {
        & $script:Gone3; & $script:Choose
        Mock Add-IncidentEntry { throw 'the journal is locked' } -ParameterFilter { $Type -ceq 'CONFIRMED' }
        & $script:Agree
        $script:OpLog[-1] | Should -BeLike 'Erase|*|FAILED|*the journal is locked*'
        & $script:Runs 'Erase' | Should -Be 0
        $script:App.Incident.Record.Erase | Should -BeNullOrEmpty
    }

    It 'Stop twice: the first reason stays, and after the end there is nothing to stop' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        Stop-PlanErase -Reason 'first'; Stop-PlanErase -Reason 'second'
        $script:App.Incident.Record.Erase.Control.Reason | Should -Be 'first'
        & $script:DoErase
        $script:App.Incident.Record.Erase.Control.Stop = $false
        Stop-PlanErase -Reason 'late'
        $script:App.Incident.Record.Erase.Control.Stop | Should -BeFalse
        & $script:Say2 | Should -Contain 'first'
    }

    It 'the end of a run: <Name>' -TestCases @(
        @{ Name = 'the job broke off'; Do = { param($J) & $J.OnError 'the job died' $J.State }; Log = 'Erase|*|FAILED|*the job died*'; Say = 'the job died' }
        @{ Name = 'the connection was lost'; Do = { param($J) $script:App.Incident.Record.Erase.Control.Lost = 'the server did not answer'; & $J.OnComplete $null $J.State }; Log = 'Erase|*|STOPPED|*the server did not answer*'; Say = 'the server did not answer' }
    ) {
        & $script:Gone3; & $script:Choose; & $script:Agree
        & $Do (& $script:Job 'Erase')
        $script:OpLog[-1] | Should -BeLike $Log
        & $script:Say2 | Should -Contain $Say
    }

    It 'a run that ends after another incident was opened: only the log hears of it' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $j = & $script:Job 'Erase'
        $mine = $script:App.Incident.Record.Erase
        $script:App.Incident.Record.Erase = $null
        Mock Set-ShellReadStatus {}
        & $j.OnComplete $null $j.State
        Should -Invoke Set-ShellReadStatus -Times 0 -Exactly
        $script:OpLog[-1] | Should -BeLike 'Erase|*'
        $script:App.Incident.Record.Erase = $mine
    }

    It 'below the state: each of these only when there is something to say' {
        & $script:Wiped
        $r = $script:App.Incident.Record
        $all = & $script:Say2
        $all[0] | Should -Match '\ASearched for: .*[^,]\.\z'
        $all[0] | Should -Not -BeLike '*only in*'
        $all | Should -Contain 'This plan deletes nothing any more. To delete again press New search'
        @($all | Where-Object { $_ -like 'Now:*' -or $_ -like 'Windows Event Log*' -or $_ -like 'It can only*' -or $_ -like 'Nothing more is erased now*' }).Count | Should -Be 0
        @($all | Where-Object { -not $_ }).Count | Should -Be 0
        $r.Plan.Fact.condition | Add-Member NoteProperty unit 'x.test/Sales' -Force
        $r.Erase.Control.EventLog = 'no source'; $r.Erase.Reason = 'why it ended'; $r.Erase.Note = 'a note'; $r.Warning = 'a warning'
        & $script:Now
        $all = & $script:Say2
        $all[0] | Should -BeLike '*, only in x.test/Sales.'
        foreach ($x in 'Windows Event Log: not written: no source', 'why it ended', 'a note', 'a warning') { $all | Should -Contain $x }
        $r.Folder.Damage = 'a later version'
        & $script:Now
        $all = & $script:Say2
        $all | Should -Contain 'It can only be looked at: a later version'
        $all | Should -Not -Contain 'This plan deletes nothing any more. To delete again press New search'
        $r.Folder.Damage = ''
    }

    It 'a long text below the state leaves the list its room: only the quiet lines wait behind the button' {
        & $script:Gone3
        & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } }
        & $script:DoErase
        $script:App.Incident.Record.Warning = 'a warning of the folder'; $script:App.Incident.Record.Erase.Control.EventLog = 'no source'; $script:App.Incident.Record.Erase.Note = 'a note nobody knows'
        Show-Incident
        $all = "$($script:Tab.LblDetail.Text)" -split "`n"; $brief = "$($script:Tab.LblBrief.Text)" -split '\.  '
        "$($script:Tab.LblBrief.Text)" | Should -Not -BeLike "*`n*"
        "$($script:Tab.LblDetail.Visibility) $($script:Tab.LblBrief.Visibility) $($script:Tab.BtnDetail.Visibility)" | Should -Be 'Collapsed Visible Visible'
        $gone = @($all | Where-Object { $_.TrimEnd('.') -notin $brief })
        $script:Tab.BtnDetail.Content | Should -Be "Show details ($($gone.Count))"
        foreach ($line in $gone) { $line | Should -Match '^(Of \d+ messages? the reading found nothing|This plan deletes nothing any more|Erased messages cannot be restored)' }
        $gone.Count | Should -BeGreaterThan 1
        foreach ($like in 'Searched for: *', 'Users can no longer recover*', 'Not read for this or not known*', '*not erased*', 'a warning of the folder', '*no source', 'a note nobody knows') { @($brief -like $like).Count | Should -BeGreaterThan 0 -Because $like }
        & $script:Click 'BtnDetail'
        "$($script:Tab.LblDetail.Visibility) $($script:Tab.LblBrief.Visibility) $($script:Tab.BtnDetail.Content)" | Should -Be 'Visible Collapsed Hide details'
        # And it stays so until it is pressed again
        Show-Incident
        $script:Tab.LblDetail.Visibility | Should -Be 'Visible'
        & $script:Click 'BtnDetail'
        "$($script:Tab.LblDetail.Visibility) $($script:Tab.LblBrief.Visibility)" | Should -Be 'Collapsed Visible'
    }

    It 'the mailboxes that are left out are named also with a changed list of the copies' {
        & $script:Gone3
        & $script:Choose; & $script:Agree; & $script:DoErase
        Mock Get-PageHeld { [ordered]@{ 'b@x.test' = [PSCustomObject]@{ Messages = 1; Text = 'it was not read' } } }
        $script:App.Incident.Record.Fault = [PSCustomObject]@{ Broken = 'the list of the copies cannot be used: x'; Plan = $false; Lost = '' }
        Show-Incident
        $script:Tab.LblDetail.Text | Should -BeLike '*b@x.test: it was not read*'
    }

    It 'a short text is shown whole, and five lines or more follow each other' {
        & $script:Gone3
        foreach ($text in "Searched for: x.`nThe copies are in q, folder f", "a`nb`nc`nd", '') {
            $script:Tab.LblDetail.Text = $text; $script:Tab.LblDetail.Visibility = 'Visible'
            Show-IncidentDetail
            "$($script:Tab.LblDetail.Visibility) $($script:Tab.LblBrief.Visibility) $($script:Tab.BtnDetail.Visibility)" | Should -Be 'Visible Collapsed Collapsed'
        }
        $script:Tab.LblDetail.Text = "a.`nb`nc`nd`ne"; $script:Tab.LblDetail.Visibility = 'Visible'
        Show-IncidentDetail
        "$($script:Tab.LblDetail.Visibility) $($script:Tab.LblBrief.Text) $($script:Tab.BtnDetail.Content)" | Should -Be 'Collapsed a.  b.  c.  d.  e Show details'
    }

    It 'while it runs: what is at hand, and none of the lines of the end' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:App.Incident.Record.Erase.Control.Now = 'a@x.test'
        & $script:Now
        $all = & $script:Say2
        $all | Should -Contain 'Now: a@x.test'
        $all | Should -Not -Contain 'This plan deletes nothing any more. To delete again press New search'
        $was = $script:CopyMostRunning; $script:CopyMostRunning = 1
        try {
            $script:App.Incident.Record.Erase.Control.Changes++
            & $script:Now; & $script:Now
            $script:Tab.GridErase.Items.Count | Should -Be 1
            $script:Tab.LblPlanInfo.Text | Should -Be 'Only 1 of 3 are shown, the exported list has all'
            $script:App.Incident.Record.Erase.NextDraw | Should -BeGreaterThan ([datetime]::UtcNow)
        } finally { $script:CopyMostRunning = $was }
        & $script:DoErase
        & $script:Now
        $script:Tab.GridErase.Items.Count | Should -Be 3
        $script:Tab.LblPlanInfo.Text | Should -Be ''
    }

    It 'why nothing more is erased now stands there after a part of it' {
        & $script:Gone3; & $script:Choose; & $script:Agree
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:DoErase
        $script:App.Incident.Record.Delete.Verify.Count.to = Format-UtcTime ([datetime]::UtcNow.AddHours(-5))
        & $script:Now
        @(& $script:Say2 | Where-Object { $_ -like 'Nothing more is erased now: the last check is*old*' }).Count | Should -Be 1
        $script:Tab.BtnContinueErase.Visibility | Should -Be 'Collapsed'
    }

    It 'many messages: the page is drawn first, the tables a moment later, and not twice' {
        $was = $script:CopyAtOnce; $script:CopyAtOnce = 0
        try {
            & $script:Wiped
            $e = $script:App.Incident.Record.Erase
            $script:App.Incident.ErasedOf = ''
            $e.Drawn = ''; $e.Later = $false; & $script:Now
            "$($script:Tab.GridErase.Items.Count) $($e.Later)" | Should -Be '0 True'
            Show-Incident
            $script:Tab.GridErase.Items.Count | Should -Be 0 -Because 'the moment is not over'
            & $script:Now
            "$($script:Tab.GridErase.Items.Count) $($e.Later)" | Should -Be '3 False'
            Mock Get-EraseNumber {}
            & $script:Now
            Should -Invoke Get-EraseNumber -Times 0 -Exactly
        } finally { $script:CopyAtOnce = $was }
    }

    It 'the list is not written without a name for the file, and has the restored ones' {
        & $script:Gone3; & $script:Choose 'BtnRestore' -Not 2, 3
        & $script:AgreeBack; & $script:DoRestore
        & $script:Choose; & $script:Agree; & $script:DoErase
        $n = $script:Started.Count
        Mock Get-SavePath { '' }
        Export-PlanErase
        $script:Started.Count | Should -Be $n
        Mock Get-SavePath { Join-Path $TestDrive 'list.csv' }
        Export-PlanErase
        $with = $script:Started[-1].Request.Parameters.With
        "$($with.Restored[1].outcome)" | Should -Be 'OK'
        $with.RestoreChosen.ContainsKey(1) | Should -BeTrue
    }
}
