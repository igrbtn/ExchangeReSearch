# An erasing and the steps around it on the page of an incident: a check, a restore and the closing after it,
# mailboxes that are left out, files that cannot be read for a moment. The list, the report and the next start
# have to say what the page says

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns', 'DeletePageStandIns', 'ErasePageStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    $script:Path = { $script:App.Incident.Record.Folder.Path }
    # State, list and report say the same
    $script:Same = {
        $text = $script:Tab.LblState.Text
        $level = "$($script:Tab.StateBar.Tag)"
        $story = Get-IncidentStory -Path (& $script:Path)
        $story.Damage | Should -BeNullOrEmpty
        $v = Get-StoryView -Story $story -Check
        "$($v.Text)|$($v.Level)" | Should -Be "$text|$level"
        $script:Report = Get-IncidentReport -Path (& $script:Path)
        $script:Report.Text | Should -Be $text
        "$text|$level"
    }
    $script:Number = { param([string]$Name, [string]$Part = 'Erasing') ($script:Report.Numbers | Where-Object { $_.Part -eq $Part -and $_.Name -eq $Name }).Value }
    $script:Lines = { "$($script:Tab.LblDetail.Text)" -split "`n" }
    # Ticks for these only
    $script:Only = { param([int[]]$No) foreach ($row in $script:App.Incident.Record.Choice.Table.Rows) { $row['Include'] = [int]$row['No'] -in $No }; & $script:App.Tabs[0].Tick }
    $script:Wipe = { param([int[]]$No, [scriptblock]$Hook) & $script:Choose; & $script:Only $No; & $script:Agree; if ($Hook) { $script:Hook.DeleteItem = $Hook }; & $script:DoErase; $script:Hook.Clear() }
    $script:PutBack = { param([int[]]$No, [scriptblock]$Hook) & $script:Choose 'BtnRestore'; & $script:Only $No; & $script:AgreeBack; if ($Hook) { $script:Hook.MoveItem = $Hook }; & $script:DoRestore; $script:Hook.Clear() }
    $script:NotB = { param($Who) if ($Who -like 'b*') { 'ErrorMailboxStoreUnavailable' } }
    $script:Now = { $script:App.Incident.Record.Erase.NextDraw = [datetime]::MinValue; Show-Incident }
}

AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'A check of all mailboxes after an erasing' {
    AfterEach { & $script:LetGo }

    It 'finds a message gone that this incident could not delete: the journal stays readable, also after a new start' {
        & $script:Gone3 -Hook { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Wipe 1, 2
        $m = @($script:Mail | Where-Object { $_.Mailbox -like 'b*' })[0]
        $m.Id = 'own'; $m.Folder = 'R1'
        & $script:Click 'BtnVerify'; & $script:DoVerify
        $was = & $script:Same
        $story = Get-IncidentStory -Path (& $script:Path)
        "$($story.Delete.Outcome[3].outcome) $($story.Delete.Outcome[3].code)|$($story.Erase.Outcome.Count)" | Should -Be 'MOVED OR GONE InRecoverable|2'
        & $script:Restart
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        & $script:Open
        "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)" | Should -Be $was
    }

    It 'finds something left: red, and the mailboxes stand there with a button back to the messages' {
        & $script:Wiped
        "$($script:Tab.GridErase.Visibility) $($script:Tab.GridVerify.Visibility) $($script:Tab.BtnSwitch.Content)" | Should -Be 'Visible Collapsed Show mailboxes'
        & $script:AddMail 'b@x.test' 'new'
        & $script:Click 'BtnVerify'; & $script:DoVerify; & $script:Now
        & $script:Same | Should -BeLike 'Erased for good: 3 of 3*Not finished: 1 message is left in 1 mailbox*|Error'
        "$($script:Tab.GridErase.Visibility) $($script:Tab.GridVerify.Visibility) $($script:Tab.BtnSwitch.Visibility) $($script:Tab.BtnSwitch.Content)" | Should -Be 'Collapsed Visible Visible Show messages'
        $script:Tab.LblPlan.Text | Should -BeLike 'Mailboxes checked again after the erasing of plan 1 of INC-*'
        @($script:Tab.GridVerify.Items | Where-Object { $_['Mailbox'] -eq 'b@x.test' -and $_['Outcome'] -eq 'not finished' }).Count | Should -Be 1
        Mock Export-PlanDeletion {}
        Export-PlanErase
        Should -Invoke Export-PlanDeletion -Times 1 -Exactly
        & $script:Click 'BtnSwitch'
        "$($script:Tab.GridErase.Visibility) $($script:Tab.GridVerify.Visibility) $($script:Tab.GridErase.Items.Count)" | Should -Be 'Visible Collapsed 3'
        $script:App.Incident.Record.Delete.Show | Should -Be 'Mailboxes' -Because 'each page has its own'
        Mock Get-SavePath { '' }
        Export-PlanErase
        Should -Invoke Get-SavePath -Times 1 -Exactly
    }

    It 'fails: the reason stands below the state' {
        & $script:Wiped
        & $script:Click 'BtnVerify'
        $j = & $script:Job 'Check again'
        & $j.OnError 'the server hung up' $j.State
        $script:Tab.LblState.Text | Should -BeLike '*The mailboxes were not checked again yet*'
        & $script:Lines | Should -Contain 'The mailboxes were not checked again: the server hung up'
        $script:Tab.BtnSwitch.Visibility | Should -Be 'Collapsed'
    }

    It 'its file is changed right at the end: the operator log does not say OK' {
        & $script:Wiped
        & $script:Click 'BtnVerify'
        Mock Get-RunFault { 'the plan cannot be used: x' }
        & $script:DoVerify
        $script:OpLog[-1] | Should -BeLike 'Check again|*|INCOMPLETE|*not proven: the plan cannot be used: x'
    }
}

Describe 'The restore and the erasing of one incident know each other' {
    AfterEach { & $script:LetGo }

    It 'Check unknown finds the message that a lost answer has erased: its mailbox is not left out any more' {
        & $script:Gone3
        & $script:Wipe 1 { param($Who) if ($Who -like 'a*') { 'lost' } }
        @(& $script:Lines | Where-Object { $_ -like '*left out and not erased now. a@x.test: *' }).Count | Should -Be 1
        (Get-PageHeld).Count | Should -Be 1
        & $script:Click 'BtnCheckErased'; & $script:DoErase; & $script:Now
        (Get-PageHeld).Count | Should -Be 0
        @(& $script:Lines | Where-Object { $_ -like '*left out*' }).Count | Should -Be 0
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
        $null = & $script:Same
    }

    It 'a restore left unknown can still be found out after an erasing' {
        & $script:Gone3
        & $script:PutBack 3 { 'lost' }
        $script:Tab.BtnCheckRestored.Content | Should -Be 'Check unknown'
        $script:Hook.FindFolder = $script:NotB
        & $script:Click 'BtnCheckRestored'; & $script:DoRestore; $script:Hook.Clear()
        $script:Tab.BtnCheckRestored.Visibility | Should -Be 'Visible'
        & $script:Wipe 1
        "$($script:Tab.BtnCheckRestored.Visibility) $($script:Tab.BtnCheckRestored.Content)|$($script:Tab.BtnCheckErased.Visibility)" | Should -Be 'Visible Check unknown restore|Collapsed'
        $null = & $script:Same
        & $script:Click 'BtnCheckRestored'; & $script:DoRestore
        $script:App.Incident.Record.Restore.Control.Outcome[3].outcome | Should -Be 'OK'
        $script:Tab.BtnCheckRestored.Visibility | Should -Be 'Collapsed'
        $null = & $script:Same
    }

    It 'the restore and the erasing are both not known: the page of the restore has a button for each' {
        & $script:Gone3
        & $script:Wipe 1 { 'lost' }
        $script:Hook.FindFolder = { param($Who) if ($Who -like 'a*') { 'ErrorMailboxStoreUnavailable' } }
        & $script:Click 'BtnCheckErased'; & $script:DoErase; $script:Hook.Clear()
        & $script:PutBack 3 { 'lost' }
        "$($script:Tab.BtnCheckRestored.Visibility) $($script:Tab.BtnCheckRestored.Content)|$($script:Tab.BtnCheckErased.Visibility) $($script:Tab.BtnCheckErased.Content)" | Should -Be 'Visible Check unknown|Visible Check unknown erasing'
        & $script:Click 'BtnCheckErased'; & $script:DoErase; & $script:Now
        $script:App.Incident.Record.Erase.Control.Outcome[1].code | Should -Be $script:EraseNotSaid
        "$($script:Tab.BtnCheckRestored.Visibility) $($script:Tab.BtnCheckRestored.Content)|$($script:Tab.BtnCheckErased.Visibility) $($script:Tab.BtnCheckErased.Content)" | Should -Be 'Visible Check unknown restore|Collapsed Check unknown'
    }

    It 'a message that was not erased and then restored is no message of the erasing, in both logs and below the search too' {
        & $script:Gone3
        & $script:Wipe 3 { 'ErrorAccessDenied' }
        & $script:PutBack 3
        & $script:Wipe 1, 2
        $null = & $script:Same
        & $script:Number 'Erased for good' | Should -Be 2
        & $script:Number 'Chosen to be erased' | Should -Be 2
        $script:OpLog[-1] | Should -BeLike '*erased 2 of 2,*failed 0,*'
        @($script:Events | Where-Object { $_ -like 'ERASED*' })[-1] | Should -BeLike '*Erased for good 2 of 2,*failed 0,*'
        $r = $script:App.Incident.Record
        @(Get-FormerText -Delete $r.Delete -Plan $r.Plan -Restore $r.Restore -Erase $r.Erase)[-1] | Should -Be '2 messages were erased for good'
    }

    It 'the numbers of an erasing cannot be asked for without saying what the restore did' {
        (Get-Command Get-EraseCount).Parameters['Restored'].Attributes.Where({ $_ -is [System.Management.Automation.ParameterAttribute] }).Mandatory | Should -BeTrue
    }

    It 'the exported list says OK only of a message that was read again and not seen' {
        & $script:Gone3
        & $script:Wipe 1, 2, 3 { param($Who) if ($Who -like 'b*') { & $script:AddMail 'b@x.test' 'i2-again' }; if ($Who -like 'a*') { foreach ($o in 'FindItem', 'FindFolder', 'GetItem') { $script:Hook[$o] = { param($Of) if ($Of -like 'a*') { 'ErrorMailboxStoreUnavailable' } } } } }
        $null = & $script:Same
        "$(& $script:Number 'Erased for good') $(& $script:Number 'Confirmed, seen again') $(& $script:Number 'Confirmed, not read again yet')" | Should -Be '0 1 2'
        Mock Get-SavePath { Join-Path $TestDrive 'words.csv' }
        & $script:Click 'BtnExportPlan'
        $with = (& $script:LastJob 'EraseExport').Request.Parameters.With
        (@(ConvertTo-EraseExport @with | ForEach-Object { "$($_.Mailbox) $($_.Erased)" }) -join ',') | Should -Be 'a@x.test NOT READ AGAIN,a@x.test NOT READ AGAIN,b@x.test SEEN AGAIN'
    }

    It 'closed on the disk, and the page does not know it: <Name> writes no line and asks the server nothing' -TestCases @(
        @{ Name = 'an erasing'; Do = { param($C) Start-PlanErase -Connection $C -Quarantine 'quar@x.test' -No 3 -Messages 1 -Mailboxes 1 } }
        @{ Name = 'a look for erased ones'; Do = { param($C) Start-PlanErase -Connection $C -Quarantine 'quar@x.test' -Check } }
        @{ Name = 'a deletion'; Do = { param($C) $script:App.Incident.Record.Erase = $null; Start-PlanDeletion -Connection $C -Quarantine 'quar@x.test' -Messages 3 -Mailboxes 2 } }
        @{ Name = 'a copy'; Do = { param($C) $script:App.Incident.Record.Erase = $null; Start-PlanCopy -Connection $C -Quarantine 'quar@x.test' -Messages 3 -Bytes 1 } }
        @{ Name = 'a check of all mailboxes'; Do = { Start-PlanVerify } }
        @{ Name = 'a look for restored ones'; Do = { param($C) $r = $script:App.Incident.Record; $r.Restore = New-RestoreRecord -Control (New-RestoreControl -Chosen @{ 3 = 'OK' }) -Run 9; Start-PlanRestore -Connection $C -Quarantine 'quar@x.test' -Check } }
    ) {
        & $script:Gone3
        & $script:Wipe 1, 2 { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } }
        $null = Add-IncidentEntry -Incident $script:App.Incident.Record.Folder -Type CONCLUDED -With @{ plan = 1; reason = 'done'; operator = 'op' }
        $script:App.Incident.Record.Closed | Should -BeNullOrEmpty
        $was = & $script:Kinds; $log = $script:OpLog.Count; $jobs = $script:Started.Count
        $script:Calls.Clear()
        & $Do (Get-SearchConnection)
        "$($script:Tab.LblHint.Text)$($script:Tab.LblSearchHint.Text)" | Should -BeLike '*incident is closed*'
        & $script:Kinds | Should -Be $was
        "$($script:OpLog.Count) $($script:Started.Count) $($script:Calls.Count)" | Should -Be "$log $jobs 0"
        $story = Get-IncidentStory -Path (& $script:Path)
        "$($story.ClosedNow)|$($story.Damage)" | Should -Be 'True|'
    }

    It 'the report says which mailbox was left out, and why' {
        & $script:Gone3 -NoCheck
        foreach ($o in 'FindItem', 'FindFolder', 'GetItem') { $script:Hook[$o] = $script:NotB }
        & $script:Click 'BtnVerify'; & $script:DoVerify; $script:Hook.Clear()
        & $script:Wipe 1
        $null = & $script:Same
        $line = @(& $script:Lines | Where-Object { $_ -like '*left out and not erased now. b@x.test: *' })
        $line.Count | Should -Be 1
        @($script:Report.Notes) | Should -Contain $line[0]
        # The page of a restore after it says so too
        & $script:PutBack 2
        $script:App.Incident.Record.Turn | Should -Be 'Restore'
        & $script:Lines | Should -Contain $line[0]
    }
}

Describe 'A restore after an erasing' {
    AfterEach { & $script:LetGo }

    It 'does not turn into finished what the erasing has left: <Name>' -TestCases @(
        @{ Name = 'put back by somebody'; Mess = { (@($script:Mail | Where-Object { $_.Id -like 'i2*' })[0]).Folder = 'F1' }; Hook = $null; Say = '1 message erased for good, 1 put back by somebody'; Line = '1 message was put back into a folder by somebody*' }
        @{ Name = 'gone'; Mess = { @($script:Mail | Where-Object { $_.Id -clike 'i2*' }) | ForEach-Object { $script:Mail.Remove($_) } }; Hook = $null; Say = '1 message erased for good, 1 not found anywhere'; Line = '1 message is not in the mailbox any more*' }
        @{ Name = 'refused'; Mess = {}; Hook = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }; Say = '1 message erased for good, 1 not erased'; Line = '1 message was not erased, the reason is in the list' }
    ) {
        & $script:Gone3
        $null = & $Mess
        & $script:Wipe 2, 3 $Hook
        $script:Tab.LblState.Text | Should -BeLike 'Partly erased: 1 of 2*'
        & $script:PutBack 1
        & $script:Same | Should -Be "Restored: 1 of 1. $Say|Warning"
        $script:OpLog[-1] | Should -BeLike 'Restore|*|INCOMPLETE|*'
        @(& $script:Lines | Where-Object { $_ -like $Line }).Count | Should -Be 1
        & $script:Lines | Should -Contain '1 message was erased for good and cannot be restored: its copy is in the quarantine'
        (Get-StoryView -Story (Get-IncidentStory -Path (& $script:Path)) -Check).Open | Should -BeTrue
    }

    It 'puts back the one that could not be erased, then another is erased: each message is counted where it is' {
        & $script:Gone3
        & $script:Wipe 3 { 'ErrorAccessDenied' }
        & $script:PutBack 3
        & $script:Same | Should -Be 'Restored: 1 of 1|'
        & $script:Wipe 1
        & $script:Same | Should -Be 'Erased for good: 1 of 1. Copies of 1 stay for an administrator. 1 other deleted message was not erased. 1 message is in the mailboxes again|'
        & $script:Lines | Should -Contain '1 deleted message was not chosen and not erased: users may still recover it'
        & $script:Lines | Should -Contain '1 message was put back by this incident: users see it'
        & $script:Now
        $script:Tab.GridErase.Items | Where-Object { $_['No'] -eq 3 } | ForEach-Object { "$($_['Outcome'])|$($_['Left'])|$($_['Reason'])" } | Should -Be 'restored|users reach it|the restore of this incident has put it back'
        "$(& $script:Number 'Erased for good') $(& $script:Number 'Deleted and not chosen') $(& $script:Number 'Put back by the restore')" | Should -Be '1 1 1'
    }

    It 'had failed, and all are erased after that: nothing of it is open any more' {
        & $script:Gone3
        & $script:PutBack 3 { 'ErrorAccessDenied' }
        & $script:Wipe 1, 2, 3
        & $script:Same | Should -Be 'Erased for good: 3 of 3. Copies of 2 stay for an administrator|'
    }

    It 'whether something was erased can still be found out: Check unknown is there and works' {
        & $script:Gone3
        & $script:Wipe 3 { 'lost' }
        $script:Hook.FindFolder = $script:NotB
        & $script:Click 'BtnCheckErased'; & $script:DoErase
        $script:Hook.Clear()
        & $script:PutBack 1
        $script:Tab.LblState.Text | Should -BeLike 'Restored: 1 of 1. It is not known whether 1 other message was erased*'
        "$($script:Tab.BtnCheckErased.Visibility) $($script:Tab.BtnCheckRestored.Visibility)" | Should -Be 'Visible Collapsed'
        # The others can be erased meanwhile: the unknown one holds up its own mailbox only
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
        & $script:Click 'BtnCheckErased'; & $script:DoErase
        & $script:Same | Should -BeLike 'Erased for good: 0 of 1, 1 gone without an answer of the server*'
        & $script:Wipes | Should -Be 1
    }

    It 'is refused while nobody has read again what was erased' {
        & $script:Gone3
        & $script:Wipe 3 { $script:Hook.FindFolder = $script:NotB; $null }
        $r = $script:App.Incident.Record
        $r.Erase.Control.Outcome[3].code | Should -Be $script:EraseNotRead
        $r.Erase.Control.Outcome[3].looked = $false
        { Assert-RestoreStart } | Should -Throw '*were erased is not known. Press Check unknown first'
        $r.Erase.Control.Outcome[3].looked = $true
        { Assert-RestoreStart } | Should -Not -Throw
    }
}

Describe 'What is not proven to be erased is never called erased' {
    AfterEach { & $script:LetGo }

    It 'gone without an answer of the server: page, list, report, closing and search say 2, and name the third' {
        & $script:Gone3
        & $script:Wipe 1, 2, 3 { param($Who) if ($Who -like 'b*') { 'lost' } }
        & $script:Click 'BtnCheckErased'; & $script:DoErase
        & $script:Same | Should -BeLike 'Erased for good: 2 of 3, 1 gone without an answer of the server*'
        "$(& $script:Number 'Erased for good') $(& $script:Number 'Gone without an answer of the server')" | Should -Be '2 1'
        @($script:Report.Notes | Where-Object { $_ -like '2 messages were erased for good and cannot be restored*' }).Count | Should -Be 1
        @($script:Report.Notes | Where-Object { $_ -like 'Of 3 messages chosen to be erased 1 is not proven*, 1 gone without an answer of the server' }).Count | Should -Be 1
        Get-CloseText -Open (Get-OpenNow) | Should -BeLike '*2 messages erased for good, 1 message gone without an answer of the server to the erasing*'
        $r = $script:App.Incident.Record
        @(Get-FormerText -Delete $r.Delete -Plan $r.Plan -Erase $r.Erase)[-1] | Should -Be '2 messages were erased for good, and of 1 chosen to be erased that is not proven'
        $script:OpLog[-1] | Should -BeLike 'Check erased|*|erased 2 of 3, gone without an answer of the server 1*'
    }

    It 'seen in the mailbox again: not among the erased ones' {
        & $script:Gone3
        & $script:Wipe 1, 2, 3 { param($Who) if ($Who -like 'b*') { & $script:AddMail 'b@x.test' 'i2-again'; $null } }
        & $script:Same | Should -BeLike 'Partly erased: 2 of 3, 1 seen in the mailbox again*|Warning'
        & $script:Number 'Erased for good' | Should -Be 2
        Get-CloseText -Open (Get-OpenNow) | Should -BeLike '*2 messages erased for good, 1 erased message seen again*'
    }

    It 'the closing names a message that users can recover from before the incident' {
        $o = Get-CloseOpen -Delete @{ ok = 1 } -Verify @{ left = 0 } -Erase @{ total = 1; ok = 1; sure = 1; twin = 1 }
        Get-CloseText -Open $o | Should -Be '1 message erased for good, of 1 message users can recover one from before the incident'
    }

    It 'a closed incident whose plan was changed: yellow in the report, and not proven any more' {
        & $script:Wiped
        & $script:AddMail 'b@x.test' 'new'
        & $script:Click 'BtnVerify'; & $script:DoVerify
        Complete-IncidentClose -Reason 'nothing more to do'
        [System.IO.File]::AppendAllText((& $script:PlanFile), ' ')
        $null = Update-PageFault -Now
        Show-Incident
        & $script:Same | Should -BeLike 'Closed by*Not proven any more*|Warning'
    }

    It 'the mailboxes on hold are not forgotten when another one is erased later' {
        & $script:Gone3
        & $script:Wipe 1, 2
        & $script:Lines | Should -Contain 'When it was confirmed, 1 mailbox was on hold'
        & $script:Wipe 3
        & $script:Lines | Should -Contain 'When it was confirmed, 1 mailbox was on hold'
        $null = & $script:Same
        & $script:Number 'Mailboxes on hold, when it was confirmed' | Should -Be 1
    }
}

Describe 'One mailbox does not hold up the others' {
    AfterEach { & $script:LetGo }

    It 'the last check could not read it: its messages are left out and named, the rest is erased, the page stays yellow' {
        & $script:Gone3 -NoCheck
        $script:Hook.FindItem = $script:NotB; $script:Hook.FindFolder = $script:NotB; $script:Hook.GetItem = $script:NotB
        & $script:Click 'BtnVerify'; & $script:DoVerify
        $script:Hook.Clear()
        $script:App.Incident.Record.Delete.Verify.Count.notRead | Should -Be 1
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
        & $script:Choose
        $script:Tab.LblState.Text | Should -Be 'Choose the messages to erase for good: 2 of 2'
        $script:Tab.LblDetail.Text | Should -BeLike '*1 message of 1 mailbox is left out and not erased now. b@x.test: the last check could not read it: *'
        & $script:Agree
        ($script:Asked[0].Rows | Where-Object Name -EQ 'Left out').Text | Should -BeLike '*b@x.test: the last check could not read it*'
        & $script:DoErase
        & $script:Same | Should -BeLike 'Erased for good: 2 of 2*1 other deleted message was not erased. The deletion before it: *|Warning'
        @(& $script:Lines | Where-Object { $_ -like '1 message of 1 mailbox is left out*b@x.test: *' }).Count | Should -Be 1
        $script:Tab.BtnErase.IsEnabled | Should -BeFalse
        "$($script:Tab.BtnErase.ToolTip)" | Should -BeLike '1 message of 1 mailbox is left out and not erased now. b@x.test: *'
        # The next start knows the mailbox from the file of the check
        $mail = $script:Mail; $quar = $script:Quar; $places = $script:Places
        & $script:Restart; & $script:Open
        "$($script:Tab.BtnErase.ToolTip)" | Should -BeLike '1 message of 1 mailbox is left out and not erased now. b@x.test: *'
        # Read now: it can be erased
        & $script:Online; & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; $script:Places = $places; & $script:WithWindow
        & $script:Click 'BtnVerify'; & $script:DoVerify
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
    }

    It 'an unknown erasing in it: nothing before Check unknown, then the others go on and it can be checked again' {
        & $script:Gone3
        & $script:Wipe 3 { 'lost' }
        "$($script:Tab.BtnErase.ToolTip)" | Should -BeLike '*Press Check unknown first'
        "$($script:Tab.BtnVerify.Visibility)" | Should -Be 'Collapsed'
        $script:Hook.FindFolder = $script:NotB
        & $script:Click 'BtnCheckErased'; & $script:DoErase
        $script:Hook.Clear()
        $script:Tab.BtnErase.IsEnabled | Should -BeTrue
        "$($script:Tab.BtnCheckErased.Visibility) $($script:Tab.BtnVerify.Visibility)" | Should -Be 'Visible Visible'
        & $script:Wipe 1, 2
        & $script:Same | Should -BeLike 'Not known whether 1 message is erased: 2 of 3 erased, 1 unknown*|Warning'
        & $script:Wipes | Should -Be 2
    }

    It 'nothing but messages of such mailboxes can be continued: the button is not there' {
        & $script:Gone3
        & $script:Wipe 3 { 'ErrorAccessDenied' }
        "$($script:Tab.BtnContinueErase.Visibility)" | Should -Be 'Visible'
        & $script:Wipe 1, 2
        $script:App.Incident.Record.Delete.Verify.Unread = @{ 'b@x.test' = 'x' }
        $script:App.Incident.Record.Delete.Verify.Count.notRead = 1
        $script:App.Incident.Record.Held = $null
        Show-Incident
        "$($script:Tab.BtnContinueErase.Visibility)" | Should -Be 'Collapsed'
    }
}

Describe 'An incident is not closed while Restore would wait for Check unknown' {
    # The server reported an error and the message is still at its place: looked at once by the run itself,
    # but not by Check unknown, which does not work in a closed incident any more
    AfterEach { & $script:LetGo }
    BeforeEach {
        $script:TryClose = { Complete-IncidentClose -Reason 'finished with this one'; [bool]$script:App.Incident.Record.Closed }
    }

    It 'a move that ended with <Code>' -TestCases @(@{ Code = 'ErrorItemSave' }, @{ Code = 'ErrorTimeoutExpired' }) {
        & $script:Gone3
        & $script:PutBack 3 ([scriptblock]::Create("'$Code'"))
        $script:App.Incident.Record.Restore.Control.Outcome[3].outcome | Should -Be 'UNKNOWN'
        & $script:TryClose | Should -BeFalse
        $script:Tab.LblHint.Text | Should -BeLike 'The incident was not closed*what became of 1 message is not known. Press Check unknown first*'
        "$($script:Tab.BtnCheckRestored.Visibility)" | Should -Be 'Visible'
        & $script:Click 'BtnCheckRestored'; & $script:DoRestore
        & $script:TryClose | Should -BeTrue
        # The others can still be put back
        & $script:PutBack 2
        $script:App.Incident.Record.Restore.Control.Outcome[2].outcome | Should -Be 'OK'
        (Get-IncidentStory -Path (& $script:Path)).ClosedNow | Should -BeFalse
    }

    It 'an erasing <Name>' -TestCases @(
        @{ Name = 'that ended with an error'; Hook = { 'ErrorItemSave' }; Late = '' }
        @{ Name = 'that nobody has read again'; Hook = { $script:Hook.FindFolder = $script:NotB; $null }; Late = $true }
    ) {
        & $script:Gone3
        & $script:Choose; & $script:Only 3; & $script:Agree
        $script:Hook.DeleteItem = $Hook
        & $script:DoErase; $script:Hook.Clear()
        # As after a program that was killed before it could read
        if ($Late) { $script:App.Incident.Record.Erase.Control.Outcome[3].looked = $false }
        (Get-RestoreWait -Erase $script:App.Incident.Record.Erase.Control).Erase | Should -Be 1
        & $script:TryClose | Should -BeFalse
        "$($script:Tab.BtnCheckErased.Visibility)" | Should -Be 'Visible'
        $script:Tab.LblHint.Text | Should -BeLike 'The incident was not closed*Press Check unknown first*'
        & $script:Click 'BtnCheckErased'; & $script:DoErase
        # Erased and read: that incident is finished and has nothing to close
        if ($Late) { & $script:TryClose | Should -BeFalse; $script:Tab.LblHint.Text | Should -BeLike 'The incident was not closed*it is finished already*' }
        else { & $script:TryClose | Should -BeTrue }
        & $script:PutBack 2
        $script:App.Incident.Record.Restore.Control.Outcome[2].outcome | Should -Be 'OK'
    }
}

Describe 'A file that cannot be read for a moment' {
    AfterEach { & $script:LetGo }
    BeforeEach {
        & $script:Wiped
        $null = Update-PageFault -Now
        $script:Real = ${function:Test-IncidentFile}
        $script:Busy = ''
        Mock Test-IncidentFile { if ($script:Busy -and $Path -like $script:Busy) { "$(Split-Path $Path -Leaf) cannot be read: it is used by another process" } else { & $script:Real @PesterBoundParameters } }
        $script:Turn = { $script:App.Incident.Record.NextLook = [datetime]::MinValue; & $script:App.Tabs[0].Tick }
    }

    It '<Name>: it is tried again, and the page is as before when it can be read' -TestCases @(
        @{ Name = 'the plan'; File = '*plan-001.jsonl'; Say = 'Not proven, the plan cannot be used*' }
        @{ Name = 'the list of the copies'; File = '*copies-*.jsonl'; Say = 'Not proven, the list of the copies cannot be used*' }
        @{ Name = 'the list of the last check'; File = '*verify-*.jsonl'; Say = '*The mailboxes were not checked again yet*' }
    ) {
        $was = & $script:Look
        $count = $script:App.Incident.Record.Delete.Verify.Count
        $script:Busy = $File
        $script:App.Incident.Record.Stamp = 'x'
        & $script:Turn
        $script:Tab.LblState.Text | Should -BeLike $Say
        $script:Busy = ''
        & $script:Turn
        & $script:Look | Should -Be $was
        [object]::ReferenceEquals($script:App.Incident.Record.Delete.Verify.Count, $count) | Should -BeTrue
        "$($script:App.Incident.Record.Fault.Broken)$($script:App.Incident.Record.Fault.Lost)$($script:App.Incident.Record.Delete.Reason)" | Should -Be ''
        # Read well: not computed again and again
        Mock Test-IncidentFile { throw 'again' }
        & $script:Turn
    }

    It 'the reason of an unreadable check stands there, and nothing is erased meanwhile' {
        $script:Busy = '*verify-*.jsonl'; $script:App.Incident.Record.Stamp = 'x'
        & $script:Turn
        @(& $script:Lines | Where-Object { $_ -like 'The list of the last check cannot be used: verify-*cannot be read*' }).Count | Should -Be 1
        Get-EraseBar | Should -BeLike 'the list of the last check cannot be used*'
        # A new check is the one that counts
        $script:Busy = ''
        & $script:Click 'BtnVerify'
        $script:App.Incident.Record.Delete.Kept | Should -BeNullOrEmpty
        & $script:DoVerify
    }

    It 'the list of the copies was held when the incident was opened: it is tried again' {
        $script:App.Incident.Record.Fault = [PSCustomObject]@{ Broken = 'the list of the copies cannot be used: copies-001.jsonl cannot be read: x'; Plan = $false; Lost = '' }
        $script:App.Incident.Record.Stamp = $null
        & $script:Turn
        $script:App.Incident.Record.Fault.Broken | Should -Be ''
    }
}
