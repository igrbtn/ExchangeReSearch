# The restore: what the client refuses whoever calls it, that only messages of this incident come
# back, into their own mailbox and once, and what becomes of a lost answer

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns', 'RestoreStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    # A request to move, and what differs from the right one
    $script:Ask = {
        param([string]$Mailbox = 'a@x.test', [string[]]$Id = @('i1-r'), [string]$To = 'F1', [string]$Name = 'MoveItem', [scriptblock]$Change)
        $r = New-EwsRequest -Name $Name -Mailbox $Mailbox
        $null = Add-EwsNode (Add-EwsNode $r.Operation 'm:ToFolderId') 't:FolderId' @{ Id = $To }
        $ids = Add-EwsNode $r.Operation 'm:ItemIds'
        foreach ($i in $Id) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $i } }
        $null = Add-EwsNode $r.Operation 'm:ReturnNewItemIds' -Text 'true'
        if ($Change) { & $Change $r }
        Invoke-EwsRequest -Connection (& $script:Https) -Request $r -Mailbox $Mailbox
    }
    $script:Allow = { param([int[]]$No = @(1, 2, 3)) Register-EwsRestore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No $No }
    $script:Row = { param([int]$No = 1, [string]$Id = "i$No-r", [string]$Change = "CK-i$No-r", [string]$Folder = 'F1') [PSCustomObject]@{ no = $No; itemId = $Id; changeKey = $Change; folderId = $Folder } }
    $script:Look = { param([array]$Row = @(& $script:Row), [string]$Mailbox = 'a@x.test') Register-EwsMove -Connection (& $script:Https) -Mailbox $Mailbox -Item $Row }
    $script:Of = { param([string]$Id) @($script:Mail | Where-Object { $_.Id -clike "$Id*" })[0] }
}

Describe 'What the client itself refuses to move' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a message that was confirmed and seen in Recoverable Items goes back, once' {
        & $script:Confirm -No 1, 2, 3
        & $script:Allow | Should -Be 3
        (& $script:Look).Count | Should -Be 0
        $null = & $script:Ask
        & $script:Lies | Should -Be 'a:i1-r-m@F1 b:i2-r@R1 c:i3-r@R1'
        { & $script:Ask } | Should -Throw '*was not checked, or was sent already*'
        # Its number is used up too: a second look does not allow it again
        (& $script:Look)[1].Text | Should -BeLike '*or it was sent already*'
        & $script:Moves | Should -Be 1
    }

    It 'refused, and nothing is sent: <Name>' -TestCases @(
        @{ Name = 'an id that was not looked at'; With = @{ Id = 'i2-r' }; Say = '*was not checked*' }
        @{ Name = 'an id that differs in the case of a letter'; With = @{ Id = 'I1-r' }; Say = '*was not checked*' }
        @{ Name = 'one that was looked at and one that was not'; With = @{ Id = 'i1-r', 'i9' }; Say = '*was not checked*' }
        @{ Name = 'the same message twice'; With = @{ Id = 'i1-r', 'i1-r' }; Say = '*twice*' }
        @{ Name = 'no message'; With = @{ Id = @() }; Say = '*names 0 messages*' }
        @{ Name = 'another mailbox'; With = @{ Mailbox = 'b@x.test' }; Say = '*another mailbox than b@x.test*' }
        @{ Name = 'the quarantine'; With = @{ Mailbox = 'quar@x.test' }; Say = '*quarantine*' }
        @{ Name = 'another folder of the same mailbox'; With = @{ To = 'F2' }; Say = '*another folder*' }
        @{ Name = 'a folder of Recoverable Items'; With = @{ To = 'R1' }; Say = '*another folder*' }
        @{ Name = 'a folder by its name'; With = @{ Change = { param($r) $n = @(Get-EwsNode $r.Operation 'm:ToFolderId')[0]; $n.RemoveAll(); $null = Add-EwsNode $n 't:DistinguishedFolderId' @{ Id = 'inbox' } } }; Say = '*one folder by its id*' }
        @{ Name = 'a folder of a named mailbox'; With = @{ Change = { param($r) $n = @(Get-EwsNode $r.Operation 'm:ToFolderId/*')[0]; $n.SetAttribute('ChangeKey', 'x') } }; Say = '*one folder by its id*' }
        @{ Name = 'two folders'; With = @{ Change = { param($r) $null = Add-EwsNode (@(Get-EwsNode $r.Operation 'm:ToFolderId')[0]) 't:FolderId' @{ Id = 'F1' } } }; Say = '*one folder by its id*' }
        @{ Name = 'a message with a ChangeKey'; With = @{ Change = { param($r) @(Get-EwsNode $r.Operation 'm:ItemIds/*')[0].SetAttribute('ChangeKey', 'x') } }; Say = '*not one message by its ItemId*' }
        @{ Name = 'a part of a series'; With = @{ Change = { param($r) $null = Add-EwsNode (@(Get-EwsNode $r.Operation 'm:ItemIds')[0]) 't:OccurrenceItemId' @{ RecurringMasterId = 'x' } } }; Say = '*OccurrenceItemId*' }
        @{ Name = 'something more than a move'; With = @{ Change = { param($r) $null = Add-EwsNode $r.Operation 'm:Folders' } }; Say = '*not one move*' }
        @{ Name = 'an attribute of its own'; With = @{ Change = { param($r) $r.Operation.SetAttribute('SendMeetingInvitations', 'SendToAll') } }; Say = '*more than this program does*' }
        @{ Name = 'a mailbox named by its SID'; With = @{ Change = { param($r) $s = @(Get-EwsNode $r.Document '//t:ConnectingSID')[0]; $s.RemoveAll(); $null = Add-EwsNode $s 't:SID' -Text 'S-1-5-21-1' } }; Say = '*one mailbox*' }
        @{ Name = 'the header names another mailbox than the caller'; With = @{ Change = { param($r) @(Get-EwsNode $r.Document '//t:SmtpAddress')[0].InnerText = 'b@x.test' } }; Say = '*one mailbox*' }
        @{ Name = 'CopyItem'; With = @{ Name = 'CopyItem' }; Say = '*does not do that*' }
        @{ Name = 'UpdateItem'; With = @{ Name = 'UpdateItem' }; Say = '*does not do that*' }
    ) {
        & $script:Confirm -No 1, 2, 3
        $null = & $script:Allow
        (& $script:Look).Count | Should -Be 0
        $script:Calls.Clear()
        { & $script:Ask @With } | Should -Throw $Say
        $script:Calls.Count | Should -Be 0
    }

    It 'nothing goes when the quarantine of the settings has changed since' {
        & $script:Confirm -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        Save-AppSettings -Settings @{ QuarantineMailbox = 'other@x.test' }
        { & $script:Ask } | Should -Throw '*another quarantine*'
        # The mailbox of the message has become the quarantine
        Save-AppSettings -Settings @{ QuarantineMailbox = 'a@x.test' }
        { & $script:Ask } | Should -Throw '*nothing is ever moved in the quarantine*'
        & $script:Moves | Should -Be 0
    }

    It 'the settings cannot be read any more: nothing goes' {
        & $script:Confirm -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        # Reading them throws nothing and leaves the reason here
        Mock Get-AppSettings { $script:SettingsUnread = 'the file is damaged'; [PSCustomObject]@{ QuarantineMailbox = 'quar@x.test' } }
        try { { & $script:Ask } | Should -Throw '*the settings cannot be read*' } finally { $script:SettingsUnread = '' }
        & $script:Moves | Should -Be 0
    }

    It 'more than 100 messages in one request' {
        & $script:Confirm -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        $ids = @(1..101 | ForEach-Object { "n$_" })
        foreach ($i in $ids) { $script:EwsMayMove[$i] = @{ No = 1; Mailbox = 'a@x.test'; FolderId = 'F1' } }
        { & $script:Ask -Id $ids } | Should -Throw '*names 101 messages*'
        & $script:Moves | Should -Be 0
    }

    It 'a new look takes back what the one before has allowed, and a refused plan too' {
        & $script:Confirm -No 1, 2
        $null = & $script:Allow 1, 2; $null = & $script:Look
        $null = & $script:Look @(& $script:Row 2) 'b@x.test'
        { & $script:Ask } | Should -Throw '*was not checked*'
        $null = & $script:Look
        { & $script:Allow 3 } | Should -Throw
        { & $script:Ask } | Should -Throw '*was not checked*'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
        & $script:Moves | Should -Be 0
    }

    It 'the journal goes on with another plan: nothing of this one is allowed' {
        & $script:Confirm -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Plan.sha256 = '1' * 64
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*goes on with another plan*'
    }

    It 'a deletion that this incident never began is not its own' {
        & $script:Confirm -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Delete.Outcome[1].intent = $false
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*message 1 was not deleted by this incident*'
    }

    It 'no proven copy to compare it with: <Name>' -TestCases @(
        @{ Name = 'the copy was not proven'; Do = { param($c) $c.outcome = 'FAILED' } }
        @{ Name = 'the copy has no SearchKey'; Do = { param($c) $c.searchKey = '' } }
        @{ Name = 'the copy is of another message'; Do = { param($c) $c.searchKey = 'other' } }
    ) {
        & $script:Confirm -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        & $Do $story.Copy.Outcome[1]
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*message 1 has no proven copy*'
    }

    It 'a message that its mailbox had twice is not allowed, whoever asks' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('c@x.test', 'i3'))
        & $script:Confirm -No 1, 2, 3
        $bar = @{}
        Register-EwsRestore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 -Barred $bar | Should -Be 1
        ($bar.Keys | Sort-Object) -join ' ' | Should -Be '1 2'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
        { & $script:Ask } | Should -Throw '*was not checked*'
    }

    It 'without a confirmed restore in the journal nothing is allowed' {
        { & $script:Allow 1 } | Should -Throw '*no confirmed restore*'
    }

    It 'an incident that was closed after the restore was confirmed: nothing is allowed' {
        & $script:Confirm -No 1, 2, 3
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'x' }
        { & $script:Allow } | Should -Throw '*the incident is closed*'
        $script:EwsMayRestore.Count | Should -Be 0
        # A restore confirmed after that opens it again
        & $script:Confirm -No 1
        & $script:Allow 1 | Should -Be 1
    }

    It 'closed between two batches: the next one is not allowed' {
        & $script:Confirm -No 1, 2, 3
        & $script:Allow | Should -Be 3
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'x' }
        { & $script:Look } | Should -Throw '*the incident is closed*'
        { & $script:Ask } | Should -Throw '*was not checked*'
        & $script:Moves | Should -Be 0
    }

    It 'a message that the operator has not chosen is not allowed' {
        & $script:Confirm -No 1
        { & $script:Allow 1, 2 } | Should -Throw '*nobody has confirmed that message 2*'
    }

    It 'the confirmation of an earlier run does not count for the next one' {
        & $script:Confirm -No 1, 2
        & $script:Confirm -No 3
        { & $script:Allow 1 } | Should -Throw '*nobody has confirmed that message 1*'
        & $script:Allow 3 | Should -Be 1
    }

    It 'a message that this incident has not deleted is not allowed: <Outcome>' -TestCases @(@{ Outcome = 'FAILED' }, @{ Outcome = 'MOVED OR GONE' }, @{ Outcome = 'NOT STARTED' }, @{ Outcome = 'UNKNOWN' }) {
        $entry = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Delete'; plan = 1; run = 2; items = @(1) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = $entry; action = 'Delete'; plan = 1; run = 2; items = @(@{ no = 1; outcome = $Outcome; code = ''; reason = '' }) }
        & $script:Confirm -No 1
        # The journal itself is wrong then, and says so
        { & $script:Allow 1 } | Should -Throw '*not deleted by this incident*'
        # Also when only the client looks
        Mock Get-IncidentStory { [PSCustomObject]@{ Damage = ''; Plan = @{ sha256 = $script:Case.Sha }; Copy = @{ Outcome = $script:Case.Copies }; Delete = @{ Outcome = @{ 1 = (New-DeleteOutcome -No 1 -Outcome $Outcome -Former ([PSCustomObject]@{ intent = $true })) } }; Restore = @{ Now = @{ 1 = 'OK' }; Outcome = @{} } } }
        { & $script:Allow 1 } | Should -Throw '*message 1 was not deleted by this incident*'
    }

    It 'one that was only found in Recoverable Items needs a confirmation that names it as such' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Unsure 2
        & $script:Confirm -No 1, 2
        { & $script:Allow 1, 2 } | Should -Throw '*message 2*'
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Unsure 2
        & $script:Confirm -No 1 -Found 2
        & $script:Allow 1, 2 | Should -Be 2
        # The word of the caller is not enough: the journal has it in the other list
        Mock Get-IncidentStory { [PSCustomObject]@{ Damage = ''; Plan = @{ sha256 = $script:Case.Sha }; Copy = @{ Outcome = $script:Case.Copies }; Delete = @{ Outcome = $script:Case.Control.Outcome }; Restore = @{ Now = @{ 2 = 'OK' }; Outcome = @{} } } }
        { & $script:Allow 2 } | Should -Throw '*did not confirm its deletion*'
    }

    It 'one that was put back, or may have been, is not allowed again: <Outcome>' -TestCases @(@{ Outcome = 'OK' }, @{ Outcome = 'UNKNOWN' }) {
        & $script:Confirm -No 1
        $entry = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Restore'; plan = 1; run = $script:Case.Run; items = @(1) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = $entry; action = 'Restore'; plan = 1; run = $script:Case.Run; items = @(@{ no = 1; outcome = $Outcome; code = ''; reason = '' }) }
        { & $script:Allow 1 } | Should -Throw '*was put back already*'
    }

    It 'a plan that was changed, a damaged journal, and a mailbox that was a quarantine allow nothing' {
        & $script:Confirm -No 1
        { Register-EwsRestore -PlanPath $script:Case.Path -Sha256 ('0' * 64) -No 1 } | Should -Throw '*SHA-256*'
        $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'a@x.test' }; Close-Incident -Incident $o
        { & $script:Allow 1 } | Should -Throw '*quarantine of an incident before*'
        Remove-Item -LiteralPath $o.Path -Recurse
        & $script:Allow 1 | Should -Be 1
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl'), "nonsense`n")
        { & $script:Allow 1 } | Should -Throw '*damaged*'
    }

    It 'a mailbox whose address has gone to another one is refused, the others are not' {
        & $script:Confirm -No 1, 2, 3
        $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'another'; Guid = 'another' }
        $refused = @{}
        Register-EwsRestore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 -Refused $refused | Should -Be 2
        $refused['a@x.test'] | Should -BeLike '*another mailbox*'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
    }

    It 'the look of the client: <Name>' -TestCases @(
        @{ Name = 'it lies in a folder, not in Recoverable Items'; Do = { (& $script:Of 'i1').Folder = 'F2' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'it lies where only versions are'; Do = { (& $script:Of 'i1').Folder = 'RV' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'it lies in the archive and was not there'; Do = { (& $script:Of 'i1').Folder = 'AR' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'another SearchKey'; Do = { (& $script:Of 'i1').Key = 'T1RIRVI=' }; Code = 'NotAllowed'; Say = '*another message*' }
        @{ Name = 'another MessageId'; Do = { (& $script:Of 'i1').Mid = '<b@x.test>' }; Code = 'NotAllowed'; Say = '*another message*' }
        @{ Name = 'changed since its content was read'; Do = { (& $script:Of 'i1').Change = 'CK-new' }; Code = 'Touched'; Say = '*was changed*' }
        @{ Name = 'gone'; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Code = 'Touched'; Say = '*went from Recoverable Items*' }
        @{ Name = 'its folder has gone since'; Do = { $script:Places.Remove('F1'); $script:Places['F9'] = @{ Root = 'msgfolderroot'; Name = 'New' } }; Code = 'Touched'; Say = '*came or went*' }
    ) {
        & $script:Confirm -No 1
        $null = & $script:Allow 1
        if ($Name -like 'its folder*') { Mock Read-EwsInbox { 'F9' } }
        & $Do
        $w = & $script:Look
        $w[1].Code | Should -Be $Code
        $w[1].Text | Should -BeLike $Say
        { & $script:Ask } | Should -Throw '*was not checked*'
        & $script:Moves | Should -Be 0
    }

    It 'folders that could not all be read are an error, not a folder that is gone' {
        Mock Read-EwsList { , @([PSCustomObject]@{ Error = 'it broke off'; Kind = 'Partial'; Nodes = @() }) }
        { Read-EwsTree -Connection @{ Url = 'x' } -Mailbox 'a@x.test' -Root 'msgfolderroot' } | Should -Throw '*cannot be read: it broke off*'
    }

    It 'the Inbox is allowed only when the folder of the plan is gone' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(, @('a@x.test', 'i1', @{ Folder = 'F2' }))
        & $script:Confirm -No 1
        $null = & $script:Allow 1
        (& $script:Look @(& $script:Row -Folder 'F1'))[1].Code | Should -Be 'Touched'
        (& $script:Look @(& $script:Row -Folder 'F2')).Count | Should -Be 0
        $script:Places.F2.Root = 'recoverableitemsroot'
        (& $script:Look @(& $script:Row -Folder 'F2'))[1].Code | Should -Be 'Touched'
        (& $script:Look @(& $script:Row -Folder 'F1')).Count | Should -Be 0
    }
}

Describe 'A restore' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'puts every message into its folder, writes what it does first, and reads again' {
        & $script:Restore
        & $script:Lies | Should -Be 'a:i1-r-m@F1 b:i2-r-m@F1 c:i3-r-m@F1'
        & $script:Came | Should -Be 'OK OK OK'
        (& $script:StateBack).Text | Should -Be 'Restored: 3 of 3'
        (& $script:StateBack).Level | Should -Be ''
        (& $script:Said) | Should -BeLike '*CONFIRMED Restore 1/2/3, INTENT Restore 1, RESULT Restore 1=OK, INTENT Check 1, RESULT Check 1=OK, INTENT Restore 2,*'
        $e = @(& $script:Entries | Where-Object { $_.type -eq 'INTENT' -and $_.action -eq 'Restore' })[0]
        $e.mailbox | Should -Be 'a@x.test'
        $e.folder | Should -Be '\Inbox'
        # The quarantine is not touched
        $script:Quar.Items.Count | Should -Be 3
        @($script:Calls | Where-Object { $_ -like '* quar' }).Count | Should -Be 0
    }

    It 'only what was chosen comes back' {
        & $script:Seen3
        & $script:Restore -No 2
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r-m@F1 c:i3-r@R1'
        (& $script:StateBack).Text | Should -Be 'Restored: 1 of 1'
        # The others can follow
        & $script:Restore -No 1, 3
        (& $script:StateBack).Text | Should -Be 'Restored: 3 of 3'
    }

    It 'another number than the one that was typed starts nothing' {
        { & $script:Restore -No 1, 2 -Messages 3 } | Should -Throw '*were confirmed*'
        & $script:Moves | Should -Be 0
    }

    It 'the journal cannot be written: nothing is moved' {
        Mock Add-IncidentEntry { throw 'The journal of the incident cannot be written: x' } -ParameterFilter { $Type -eq 'INTENT' -and $With.action -eq 'Restore' }
        { & $script:Restore } | Should -Throw '*cannot be written*'
        & $script:Moves | Should -Be 0
    }

    It 'the outcome cannot be written: it is not known, and nothing more is moved' {
        Mock Add-IncidentEntry { throw 'The journal of the incident cannot be written: x' } -ParameterFilter { $Type -eq 'RESULT' -and $With.action -eq 'Restore' }
        { & $script:Restore } | Should -Throw '*cannot be written*'
        & $script:Moves | Should -Be 1
        & $script:Came | Should -Be 'UNKNOWN:NotWritten - -'
    }

    It 'the incident is closed while it runs: what was moved is written, nothing more is moved, and no entry comes after it' {
        $script:Shut = { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'x' } }
        Mock Register-EwsMove { & $script:Shut; throw (New-EwsFailure -Kind NotAllowed -Text 'Nothing more of this plan may be restored: the incident is closed') }
        { & $script:Restore } | Should -Throw '*the incident is closed*'
        & $script:Moves | Should -Be 0
        @([System.IO.File]::ReadAllLines((Join-Path $script:Case.Incident.Path 'journal.jsonl')))[-1] | Should -Match '"type":"CONCLUDED"'
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeNullOrEmpty
    }

    It 'Check unknown of a restore in a closed incident, whatever wrote it, is damage and does not open it' {
        & $script:Confirm -No 1
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'x' }
        Mock Test-IncidentClosed { $false }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ action = 'Restore'; plan = 1; run = $script:Case.Run + 1; check = $true }
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Damage | Should -BeLike '*goes on with an incident that was closed'
        $story.ClosedNow | Should -BeTrue
    }

    It 'somebody has put it back already: it is not moved, and it is there once' {
        $m = & $script:Of 'i1'; $m.Id = 'own'; $m.Folder = 'F2'
        & $script:Restore
        & $script:Came | Should -Be 'MOVED OR GONE:AlreadyThere OK OK'
        & $script:WhyBack | Should -BeLike '*already there, in \2026*'
        & $script:Moves | Should -Be 2
        (& $script:StateBack).Text | Should -Be 'Restored: 2 of 3, 1 was there already'
        (& $script:StateBack).Level | Should -Be ''
    }

    It 'a second one with both ids lies in a folder: nothing is moved' {
        & $script:AddMail 'a@x.test' 'x9' @{ Folder = 'F2' }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'MOVED OR GONE:AlreadyThere - -'
        & $script:Moves | Should -Be 0
    }

    It 'purged: <Name>' -TestCases @(@{ Name = 'gone from the mailbox'; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Code = 'Nowhere' }, @{ Name = 'where only an administrator reaches it'; Do = { $script:Places.RP = @{ Root = 'recoverableitemsroot'; Name = 'Purges' }; (& $script:Of 'i1').Folder = 'RP' }; Code = 'Purged' }) {
        & $Do
        & $script:Restore
        & $script:Came | Should -Be "MOVED OR GONE:$Code OK OK"
        & $script:WhyBack | Should -BeLike '*Its copy is in the quarantine'
        (& $script:StateBack).State | Should -Be 'Partly restored'
        (& $script:StateBack).Level | Should -Be 'Warning'
        (& $script:StateBack).Text | Should -Be 'Partly restored: 2 of 3, 1 was not brought back'
    }

    It 'its mailbox had the message twice, and <Name>: neither is moved, the other mailbox goes on' -TestCases @(
        @{ Name = 'one was purged, both are chosen'; No = 1, 2, 3; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Came = 'FAILED:Several FAILED:Several OK'; Lies = 'a:i2-r@R1 c:i3-r-m@F1' }
        @{ Name = 'one was purged, and only that one is chosen'; No = 2, 3; Do = { $script:Mail.Remove((& $script:Of 'i2')) }; Came = '- FAILED:Several OK'; Lies = 'a:i1-r@R1 c:i3-r-m@F1' }
        @{ Name = 'its owner has put one back'; No = 1, 2, 3; Do = { $m = & $script:Of 'i1'; $m.Id = 'own'; $m.Folder = 'F1' }; Came = 'FAILED:Several FAILED:Several OK'; Lies = 'a:own@F1 a:i2-r@R1 c:i3-r-m@F1' }
        @{ Name = 'both are still there'; No = 1, 2, 3; Do = { }; Came = 'FAILED:Several FAILED:Several OK'; Lies = 'a:i1-r@R1 a:i2-r@R1 c:i3-r-m@F1' }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Folder = 'F2' }), @('c@x.test', 'i3'))
        & $Do
        & $script:Restore -No $No
        & $script:Came | Should -Be $Came
        & $script:Lies | Should -Be $Lies
        & $script:WhyBack 2 | Should -BeLike '*more than one message with this MessageId*Its copy is in the quarantine'
        (& $script:StateBack).State | Should -Be 'Partly restored'
        (& $script:StateBack).Level | Should -Be 'Warning'
    }

    It 'the question says once why both of them stay' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Folder = 'F2' }), @('c@x.test', 'i3'))
        $rows = @((Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3).Rows | Where-Object Name -eq 'Not moved')
        $rows.Count | Should -Be 1
        $rows[0].Text | Should -BeLike '2 messages, for each the same reason: its mailbox had more than one message*'
    }

    It 'a second one that the plan has held back counts too' {
        Close-Incident -Incident $script:Case.Incident
        $key = & { & $script:NewRestoreCase; "$($script:Case.Copies[1].searchKey)" }
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -More @(, @('a@x.test', 'x9', @{ Folder = 'F2' })) -Skip (ConvertTo-Json -Compress @{ t = 'skipped'; mailbox = 'A@x.test'; itemId = 'x9'; skip = 'held back'; searchKey = $key; messageId = '<cut' })
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:Several OK OK'
    }

    It 'one that lay in Recoverable Items before the plan is known by its id and does not count' {
        Close-Incident -Incident $script:Case.Incident
        $key = & { & $script:NewRestoreCase; "$($script:Case.Copies[1].searchKey)" }
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Skip (ConvertTo-Json -Compress @{ t = 'skipped'; mailbox = 'a@x.test'; itemId = 'x9'; skip = 'in Recoverable Items'; searchKey = $key; messageId = '<1@x>' })
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
    }

    It 'what an incident has deleted stays so when it was restored, and when that was not proven' {
        $e = { param($type, $action, $plan, $items) [PSCustomObject]@{ type = $type; action = $action; plan = $plan; items = $items; Time = [datetime]'2026-01-02' } }
        $all = @(Get-DeletionTime -Journal @{ Entries = @(
                    (& $e 'INTENT' 'Delete' 1 @(1, 2)), (& $e 'RESULT' 'Delete' 1 @(@{ no = 1; outcome = 'OK' }, @{ no = 2; outcome = 'FAILED' }))
                    (& $e 'INTENT' 'Delete' 2 @(1)), (& $e 'RESULT' 'Check' 2 @(, @{ no = 1; outcome = 'OK' }))
                    (& $e 'CONFIRMED' 'Restore' 2 @(1)), (& $e 'RESULT' 'Check' 2 @(, @{ no = 1; outcome = 'FAILED' }))) })
        (@($all | Sort-Object Plan, No | ForEach-Object { "$($_.Plan)/$($_.No) $($_.Outcome)" }) -join ', ') | Should -Be '1/1 OK, 1/2 FAILED, 2/1 OK'
    }

    It 'an incident without any of these messages says nothing, whatever is wrong with it: <Name>' -TestCases @(@{ Name = 'a damaged journal' }, @{ Name = 'another plan of an incident that has one' }) {
        if ($Name -eq 'a damaged journal') {
            $o = New-Incident -With @{ operator = 'op' }; Close-Incident -Incident $o
            [System.IO.File]::AppendAllText((Join-Path $o.Path 'journal.jsonl'), "no entry`n")
        } else {
            $p = & $script:OtherDeletion -Outcome 'FAILED'
            $o = New-IncidentHandle -Path $p -Lock (Lock-Incident -Path $p) -Next (Read-IncidentJournal -Path $p).Next
            $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 2; file = 'plan-002.jsonl'; sha256 = 'x'; quarantine = 'quar@x.test' }
            $n = Add-IncidentEntry -Incident $o -Type INTENT -With @{ action = 'Delete'; plan = 2; run = 1; items = @(1) }
            $null = Add-IncidentEntry -Incident $o -Type RESULT -With @{ of = $n; action = 'Delete'; plan = 2; run = 1; items = @(@{ no = 1; outcome = 'OK'; code = ''; reason = '' }) }
            Close-Incident -Incident $o
        }
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
    }

    It 'another incident has deleted it later<Name>: it is restored there, the others here' -TestCases @(
        @{ Name = ''; Outcome = 'OK' }
        @{ Name = ', or may have'; Outcome = 'UNKNOWN' }
        @{ Name = ', but the server refused'; Outcome = 'FAILED' }
    ) {
        $o = & $script:OtherDeletion -Outcome $Outcome
        & $script:Restore
        if ($Outcome -eq 'FAILED') { & $script:Came | Should -Be 'OK OK OK'; return }
        & $script:Came | Should -Be 'FAILED:DeletedLater OK OK'
        & $script:WhyBack | Should -BeLike "$(Split-Path $o -Leaf) has deleted this message after*Restore it there, if that was not done already"
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r-m@F1 c:i3-r-m@F1'
    }

    It 'another incident has deleted it later and could not erase it (<Erased>): it is still that one''s' -TestCases @(@{ Erased = 'FAILED' }, @{ Erased = 'NOT STARTED' }, @{ Erased = 'MOVED OR GONE' }) {
        $null = & $script:OtherDeletion -Erased $Erased
        & $script:Restore
        "$(& $script:Came)|$(& $script:Lies)" | Should -Be 'FAILED:DeletedLater OK OK|a:i1-r@R1 b:i2-r-m@F1 c:i3-r-m@F1'
    }

    It 'another incident <Name>: that says nothing about this message' -TestCases @(
        @{ Name = 'had deleted it before'; With = @{ Before = $true } }
        @{ Name = 'has deleted it in another mailbox'; With = @{ Guid = 'g-other' } }
        @{ Name = 'has deleted another message with this SearchKey'; With = @{ MessageId = '<other@x>' } }
    ) {
        $null = & $script:OtherDeletion @With
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK - -'
    }

    It 'an incident with the same message, <Name>: only this message stays' -TestCases @(
        @{ Name = 'and a damaged journal'; Do = { param($o) [System.IO.File]::AppendAllText((Join-Path $o 'journal.jsonl'), "nonsense`n") } }
        # As the plan stands now it names another message: only its hash shows that it was changed
        @{ Name = 'and a plan that was changed'; Do = { param($o) $p = Join-Path $o 'plan-001.jsonl'; [System.IO.File]::WriteAllText($p, [System.IO.File]::ReadAllText($p).Replace('"messageId":"', '"messageId":"x')) } }
        # Whole in itself, and still not the plan of the journal
        @{ Name = 'and another plan in the place of its own'; Do = {
                param($o)
                $p = Join-Path $o 'plan-001.jsonl'
                $lines = @((Read-IncidentFile -Path $p -Kind 'plan').Text | ForEach-Object { $_.Replace('"messageId":"', '"messageId":"x') })
                [System.IO.File]::Delete($p)
                $null = Write-IncidentFile -Path $p -Kind 'plan' -Fact @{ plan = 1; quarantine = 'quar@x.test'; forDeletion = 1 } -Line $lines
            } }
        @{ Name = 'and a plan with a damaged line'; Do = { param($o) [System.IO.File]::AppendAllText((Join-Path $o 'plan-001.jsonl'), "nonsense`n") } }
    ) {
        $o = & $script:OtherDeletion
        & $Do $o
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        $a.Ok | Should -BeTrue
        @($a.Rows | Where-Object Name -eq 'Not moved')[0].Text | Should -BeLike "1 message: $(Split-Path $o -Leaf) has this message in a plan and is damaged*"
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:MaybeLater OK OK'
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r-m@F1 c:i3-r-m@F1'
    }

    It 'the plan of another incident is gone<Name>: everything comes back, and the question names the incident' -TestCases @(
        @{ Name = ''; With = @{}; Damaged = $false; Named = $true }
        @{ Name = ', its journal is damaged'; With = @{}; Damaged = $true; Named = $true }
        @{ Name = ', and it has deleted nothing'; With = @{ Outcome = 'FAILED' }; Damaged = $false; Named = $false }
        @{ Name = ', and it had deleted before'; With = @{ Before = $true }; Damaged = $false; Named = $false }
    ) {
        $o = & $script:OtherDeletion @With
        [System.IO.File]::Delete((Join-Path $o 'plan-001.jsonl'))
        if ($Damaged) { [System.IO.File]::AppendAllText((Join-Path $o 'journal.jsonl'), "nonsense`n") }
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        $a.Ok | Should -BeTrue
        $row = @($a.Rows | Where-Object Name -eq 'Other incidents')
        $row.Count | Should -Be ([int]$Named)
        if ($Named) { "$($row[0].State) $($row[0].Text)" | Should -Be "Note $(Split-Path $o -Leaf): a plan is missing, was changed or cannot be read. This incident may have deleted some of the messages later" }
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
    }

    It 'the plan of a later incident is <Name>: the question names the incident' -TestCases @(
        @{ Name = 'empty'; To = { '' } }
        @{ Name = 'cut after its first line'; To = { param($t) "$(($t -split "`n")[0])`n" } }
        @{ Name = 'full of zero bytes'; To = { param($t) [string]::new([char]0, $t.Length) } }
        @{ Name = 'without a whole SearchKey'; To = { param($t) $t.Replace('"searchKey":"', '"searchKey":"x') } }
        @{ Name = 'open in another program'; To = $null }
    ) {
        $p = Join-Path (& $script:OtherDeletion) 'plan-001.jsonl'
        $held = $null
        if ($To) { [System.IO.File]::WriteAllText($p, (& $To ([System.IO.File]::ReadAllText($p)))) } else { $held = [System.IO.File]::Open($p, 'Open', 'ReadWrite', 'None') }
        try { $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 } finally { if ($held) { $held.Dispose() } }
        $a.Ok | Should -BeTrue
        "$(@($a.Rows | Where-Object Name -eq 'Other incidents').Text)" | Should -Be "$(Split-Path (Split-Path $p) -Leaf): a plan is missing, was changed or cannot be read. This incident may have deleted some of the messages later"
    }

    It 'a whole later incident is not called damaged: <Name>' -TestCases @(
        @{ Name = 'it has deleted other messages'; With = @{ MessageId = '<other@x>' }; Stays = 0 }
        @{ Name = 'it has deleted one of these'; With = @{}; Stays = 1 }
    ) {
        $o = & $script:OtherDeletion @With
        if (-not $Stays) {
            # Not even the SearchKey in common
            $p = Join-Path $o 'plan-001.jsonl'; $j = Join-Path $o 'journal.jsonl'
            $f = Read-IncidentFile -Path $p -Kind 'plan'
            [System.IO.File]::Delete($p)
            $sha = Write-IncidentFile -Path $p -Kind 'plan' -Fact @{ plan = 1; quarantine = 'quar@x.test'; forDeletion = 1 } -Line @($f.Text | ForEach-Object { $_.Replace('"searchKey":"', '"searchKey":"b3RoZXI') })
            $t = [System.IO.File]::ReadAllText($j)
            [System.IO.File]::WriteAllText($j, ($t -replace '"sha256":"[0-9a-f]{64}"', "`"sha256`":`"$sha`""))
            (Read-IncidentJournal -Path $o).Damage | Should -BeNullOrEmpty
        }
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        @($a.Rows | Where-Object Name -eq 'Other incidents').Count | Should -Be 0
        @($a.Rows | Where-Object Name -eq 'Not moved').Count | Should -Be $Stays
    }

    It 'a later plan that has lost one of two messages: the one it still names stays, and the question names the incident' {
        $p = Join-Path (& $script:OtherDeletion) 'plan-001.jsonl'
        [System.IO.File]::AppendAllText($p, ' ')
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        @($a.Rows | Where-Object Name -in 'Other incidents', 'Not moved').Count | Should -Be 2
    }

    It 'neither a journal nor a plan: <Name>' -TestCases @(
        @{ Name = 'an incident that has begun is named'; Began = $true }
        @{ Name = 'a folder that never began is not'; Began = $false }
    ) {
        $o = & $script:OtherDeletion
        [System.IO.File]::Delete((Join-Path $o 'plan-001.jsonl'))
        [System.IO.File]::WriteAllText((Join-Path $o 'journal.jsonl'), '')
        if ($Began) { [System.IO.File]::WriteAllText((Join-Path $o 'scope-001.jsonl'), 'x') }
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        @($a.Rows | Where-Object Name -eq 'Other incidents').Count | Should -Be ([int]$Began)
    }

    It 'the entry of the plan is damaged and its file is gone, but the deletion can be read: the incident is named' {
        $o = & $script:OtherDeletion
        [System.IO.File]::Delete((Join-Path $o 'plan-001.jsonl'))
        $p = Join-Path $o 'journal.jsonl'
        [System.IO.File]::WriteAllText($p, ((@([System.IO.File]::ReadAllText($p) -split "`n") | ForEach-Object { if ($_ -match '"type":"PLAN"') { 'xx' } else { $_ } }) -join "`n"))
        [System.IO.File]::ReadAllText($p) | Should -Not -Match 'plan-001'
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        ($a.Rows | Where-Object Name -EQ 'Other incidents').Text | Should -BeLike "$(Split-Path $o -Leaf): a plan is missing*"
    }

    It 'a journal with nothing but a first entry that was cut off has begun nothing, after a whole incident too' {
        $first = & $script:OtherDeletion -Before
        $o = New-Incident -With @{ operator = 'op' }; Close-Incident -Incident $o
        (Split-Path $o.Path -Leaf) | Should -BeGreaterThan (Split-Path $first -Leaf)
        [System.IO.File]::WriteAllText((Join-Path $o.Path 'journal.jsonl'), '{"n":1,"at":"2026-01-01T00:0')
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        @($a.Rows | Where-Object Name -EQ 'Other incidents').Count | Should -Be 0
        # With a file of a later step beside it, it is no beginning
        [System.IO.File]::WriteAllText((Join-Path $o.Path 'scope-001.jsonl'), 'x')
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        ($a.Rows | Where-Object Name -EQ 'Other incidents').Text | Should -BeLike "$(Split-Path $o.Path -Leaf): *"
    }

    It 'a later incident whose folder was <Name> still counts' -TestCases @(
        @{ Name = 'renamed, and its number is used again'; Emptied = $false }
        @{ Name = 'copied, and emptied after that'; Emptied = $true }
    ) {
        $o = & $script:OtherDeletion
        [System.IO.Directory]::Move($o, "$o VIP")
        $new = New-Incident -With @{ operator = 'op' }; Close-Incident -Incident $new
        $new.Number | Should -Not -Be (Split-Path $o -Leaf) -Because 'a renamed folder keeps its number'
        # As an older version did it
        $null = [System.IO.Directory]::CreateDirectory($o)
        if (-not $Emptied) { [System.IO.File]::Copy((Join-Path $new.Path 'journal.jsonl'), (Join-Path $o 'journal.jsonl')) }
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:DeletedLater OK OK'
    }

    It 'a copy of the folder of <Name>' -TestCases @(
        @{ Name = 'this incident says nothing'; Other = $false; Came = 'OK OK OK' }
        @{ Name = 'another one, which was moved away, counts'; Other = $true; With = @{}; Came = 'FAILED:DeletedLater OK OK' }
        @{ Name = 'another one, which has nothing in common with this one, says nothing'; Other = $true; Stays = $true; With = @{ MessageId = '<other@x>' }; Came = 'OK OK OK' }
    ) {
        $from = if ($Other) { & $script:OtherDeletion @With } else { $script:Case.Incident.Path }
        $to = "$from - Copy"
        $null = [System.IO.Directory]::CreateDirectory($to)
        foreach ($f in [System.IO.Directory]::GetFiles($from)) { if ($f -notlike '*.lock') { [System.IO.File]::Copy($f, (Join-Path $to (Split-Path $f -Leaf))) } }
        if ($Other -and -not $Stays) { [System.IO.Directory]::Delete($from, $true) }
        & $script:Restore
        & $script:Came | Should -Be $Came
    }

    It 'what cannot be read is compared by SearchKey, and the mailbox by its address or its GUID' {
        $mine = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
        $mine['K1'] = @([PSCustomObject]@{ No = 1; Mailbox = "o'neil@x.test"; Guid = 'g1' }, [PSCustomObject]@{ No = 2; Mailbox = 'b@x.test'; Guid = 'g2' })
        $of = { param([string]$Line) @(Get-PlannedPlace -Text "{`"t`":`"mailbox`",`"address`":`"new@x.test`",`"guid`":`"g2`"}`n$Line" -Mine $mine) -join ' ' }
        & $of '{"t":"item","no":7,"mailbox":"O\u0027Neil@x.test","searchKey":"K1"}' | Should -Be '1'
        & $of '{"t":"item","no":7,"mailbox":"new@x.test","searchKey":"K1"}' | Should -Be '2'
        $two = '{"t":"mailbox","address":"n\u0027w@x.test","guid":"g2"}' + "`n" + '{"t":"item","no":7,"mailbox":"n\u0027w@x.test","searchKey":"K1"}'
        & $of $two | Should -Be '2'
        & $of '{"t":"item","no":7,"mailbox":"c@x.test","searchKey":"K1"}' | Should -Be ''
        & $of '{"t":"item","no":7,"mailbox":"b@x.test","searchKey":"k1"}' | Should -Be ''
        & $of '{"t":"skipped","mailbox":"b@x.test","searchKey":"K1"}' | Should -Be ''
        & $of '"searchKey":"K1"' | Should -Be '1 2'
    }

    It 'several in Recoverable Items have both ids: none is moved' {
        & $script:AddMail 'a@x.test' 'x9' @{ Folder = 'R1' }
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:Several OK OK'
        & $script:Moves | Should -Be 2
    }

    It 'what lay there before the plan was made is another message' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -More @(, @('a@x.test', 'x9', @{ Folder = 'R1' })) -Skip (ConvertTo-Json -Compress @{ t = 'skipped'; mailbox = 'a@x.test'; itemId = 'x9'; skip = 'recoverable' })
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r-m@F1 b:i2-r-m@F1 c:i3-r-m@F1 a:x9@R1'
    }

    It 'another content than the proven copy is not moved' {
        (& $script:Of 'i1').Mime += 'x'
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:Changed OK OK'
        & $script:WhyBack | Should -BeLike '*not what was deleted*'
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r-m@F1 c:i3-r-m@F1'
    }

    It 'the header that Exchange adds to an invitation is no other content (D18)' {
        Close-Incident -Incident $script:Case.Incident
        $mime = "Message-ID: <a@x.test>`r`nX-MS-Exchange-Organization: 1`r`n`r`ntext"
        & $script:NewRestoreCase -Of @(, @('a@x.test', 'i1', @{ Class = 'IPM.Schedule.Meeting.Request'; Mime = $mime }))
        (& $script:Of 'i1').Mime = $mime.Replace("`r`n`r`n", "`r`n$($script:InvitationHeader)`r`n`r`n")
        & $script:Restore
        & $script:Came | Should -Be 'OK'
    }

    It 'the folder is <Name>: the message goes to <To>' -TestCases @(
        @{ Name = 'gone'; Do = { $script:Places.Remove('F2') }; To = 'F1'; Say = '\Inbox'; Inbox = $true }
        @{ Name = 'in Recoverable Items'; Do = { $script:Places.F2.Root = 'recoverableitemsroot' }; To = 'F1'; Say = '\Inbox'; Inbox = $true }
        @{ Name = 'renamed'; Do = { $script:Places.F2.Name = 'Old mail' }; To = 'F2'; Say = '\Old mail'; Inbox = $false }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(, @('a@x.test', 'i1', @{ Folder = 'F2' }))
        & $Do
        & $script:Restore
        & $script:Lies | Should -Be "a:i1-r-m@$To"
        $o = $script:Case.Back.Outcome[1]
        $o.folder | Should -Be $Say
        $o.inbox | Should -Be $Inbox
        (Get-RestoreCount -Control $script:Case.Back).inbox | Should -Be ([int]$Inbox)
    }

    It 'a message of the archive goes back into the archive' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(, @('b@x.test', 'i1', @{ Folder = 'A1' }))
        & $script:Lies | Should -Be 'b:i1-r@AR'
        & $script:Restore
        & $script:Lies | Should -Be 'b:i1-r-m@A1'
        $script:Case.Back.Outcome[1].folder | Should -Be 'Archive \Old'
    }

    It 'one that was changed between its reading and the move is not moved' {
        # The second GetItem without content is the look of the client
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -eq 'a@x.test' -and -not @(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { (& $script:Of 'i1').Change = 'CK-new' } }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'NOT STARTED:Touched - -'
        & $script:Moves | Should -Be 0
    }

    It 'one that was compared too long ago is not moved' {
        $was = $script:DeleteStaleSec
        try { $script:DeleteStaleSec = -1; & $script:Restore -No 1 } finally { $script:DeleteStaleSec = $was }
        & $script:Came | Should -Be 'NOT STARTED:TooSlow - -'
        & $script:Moves | Should -Be 0
        (Get-RestoreCount -Control $script:Case.Back).notStarted | Should -Be 1
    }

    It 'Stop while the client takes its last look: nothing is moved' {
        $script:Hook.GetItem = { param($Who, $Ask) if (-not @(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Back.Stop = $true; $script:Case.Back.Reason = 'stopped by the operator' } }
        & $script:Restore
        & $script:Came | Should -Be '- - -'
        & $script:Moves | Should -Be 0
    }

    It 'the last look of the client gets <Name>: nothing is moved, <Then>' -TestCases @(
        @{ Name = 'no answer'; What = 'silent'; Came = 'NOT STARTED:TimedOut'; Then = 'and it can go on later' }
        @{ Name = 'a refusal'; What = 'fault:ErrorAccessDenied'; Came = 'FAILED:ErrorAccessDenied'; Then = 'and it is said why' }
    ) {
        $script:Case.Say = $What; $script:Case.Seen = $false
        # The first time the folders are read for the target, the content follows, then the client looks
        $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Seen = $true } }
        $script:Hook.FindFolder = { if ($script:Case.Seen) { $script:Case.Say } }
        & $script:Restore -No 1
        & $script:Came | Should -Be "$Came - -"
        & $script:WhyBack | Should -BeLike '*could not be looked at again, so it was not moved*'
        & $script:Moves | Should -Be 0
    }

    It 'it is not known whether the mailbox has an archive now: nothing is moved' {
        $script:Boxes['a@x.test'] = @{ ArchiveGuid = $null }
        & $script:Restore -No 1
        & $script:Came | Should -BeLike 'FAILED:* - -'
        & $script:WhyBack | Should -BeLike '*whether the mailbox has an archive*'
        & $script:Moves | Should -Be 0
    }

    It 'a message of the mailbox that lies in Recoverable Items of the archive is left there' {
        (& $script:Of 'i2').Folder = 'AR'
        & $script:Restore -No 2
        & $script:Came | Should -Be '- FAILED:OtherPlace -'
        & $script:Moves | Should -Be 0
    }

    It 'the folder in the archive is gone: the Inbox of the mailbox, and that is what is said' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(, @('b@x.test', 'i1', @{ Folder = 'A1' }))
        $script:Places.Remove('A1')
        & $script:Restore
        & $script:Lies | Should -Be 'b:i1-r-m@F1'
        $script:Case.Back.Outcome[1].folder | Should -Be '\Inbox'
        $script:Case.Back.Outcome[1].inbox | Should -BeTrue
    }

    It 'somebody has put it back into the archive: the archive is named' {
        $m = & $script:Of 'i2'; $m.Id = 'own'; $m.Folder = 'A1'
        & $script:Restore -No 2
        & $script:WhyBack 2 | Should -BeLike '*already there, in Archive \Old*'
    }

    It 'messages for two folders are two requests, each into its own' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1', @{ Folder = 'F2'; Key = 'S0E='; Mid = '<1@x>' }), @('a@x.test', 'i2', @{ Key = 'S0I='; Mid = '<2@x>' }), @('a@x.test', 'i3', @{ Folder = 'F2'; Key = 'S0M='; Mid = '<3@x>' }))
        & $script:Restore
        & $script:Lies | Should -Be 'a:i1-r-m@F2 a:i2-r-m@F1 a:i3-r-m@F2'
        & $script:Moves | Should -Be 2
    }

    It 'a message of the plan that was not deleted is not the one that was put back' {
        Close-Incident -Incident $script:Case.Incident
        # Same ids in another folder of the mailbox: the client bars that, the look must not count it either
        Mock Get-RestoreBar { @{} }
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Folder = 'F2' }))
        $m = & $script:Of 'i2'; $m.Id = 'i2'; $m.Folder = 'F2'
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK -'
    }

    It 'a copy in a folder of an incident is not a message that was put back' {
        $script:Places.Q9 = @{ Root = 'msgfolderroot'; Name = 'INC-2026-0009 plan 001' }
        & $script:AddMail 'a@x.test' 'x9' @{ Folder = 'Q9' }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK - -'
    }

    It 'the caller says that a message was deleted, and the outcome says no: nothing is begun' {
        & $script:Confirm -No 1
        $c = $script:Case
        $deleted = $c.Control.Outcome.Clone(); $deleted[1] = New-DeleteOutcome -No 1 -Outcome FAILED
        $with = @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test'; Copies = $c.Copies; Deleted = $deleted; No = @(1); Messages = 1 }
        { Invoke-PlanRestore -Connection (& $script:Https) -Control $c.Back -With $with } | Should -Throw 'Message 1 was not deleted by this incident'
        $with.Deleted = $c.Control.Outcome; $with.Quarantine = 'other@x.test'
        { Invoke-PlanRestore -Connection (& $script:Https) -Control $c.Back -With $with } | Should -Throw '*names the quarantine quar@x.test, not other@x.test'
        & $script:Moves | Should -Be 0
    }

    It 'after the run the client allows nothing any more, also when it broke off' {
        Mock Restore-MailboxItem { throw 'broken' }
        { & $script:Restore } | Should -Throw 'broken'
        $script:EwsMayRestore.Count | Should -Be 0
        $script:EwsMayMove.Count | Should -Be 0
    }

    It 'three mailboxes in a row without an answer end the run' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        $script:Hook.FindItem = { 'silent' }
        & $script:Restore
        & $script:Came | Should -Be 'NOT STARTED:TimedOut NOT STARTED:TimedOut NOT STARTED:TimedOut -'
        $script:Case.Back.Lost | Should -BeLike '*three mailboxes in a row*'
    }

    It 'three mailboxes in a row without an answer <When> end the run' -TestCases @(
        @{ When = 'while the target is looked for'; Came = 'NOT STARTED:TimedOut'; Moves = 0
            Do = { $script:Hook.GetFolder = { $script:Case.Seen = $true }; $script:Hook.FindItem = { $script:Case.Seen = $true }; $script:Hook.FindFolder = { if ($script:Case.Seen) { $script:Case.Seen = $false; 'silent' } } } }
        @{ When = 'to the reading of the content'; Came = 'NOT STARTED:TimedOut'; Moves = 0
            Do = { $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Hook.GetFolder = { 'silent' }; 'silent' } } } }
        @{ When = 'at the last look of the client'; Came = 'NOT STARTED:TimedOut'; Moves = 0
            Do = { $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Seen = $true } }; $script:Hook.FindFolder = { if ($script:Case.Seen) { $script:Case.Seen = $false; 'silent' } } } }
        @{ When = 'after the move'; Came = 'OK:NotRead'; Moves = 3
            Do = { $script:Hook.MoveItem = { $script:Case.Seen = $true }; $script:Hook.FindFolder = { if ($script:Case.Seen) { $script:Case.Seen = $false; 'silent' } } } }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        $script:Case.Seen = $false
        & $Do
        & $script:Restore
        & $script:Came | Should -Be "$Came $Came $Came -"
        $script:Case.Back.Lost | Should -BeLike '*three mailboxes in a row*'
        & $script:Moves | Should -Be $Moves
        if ($Moves) { & $script:WhyBack | Should -BeLike 'moved, but the mailbox could not be looked into*' }
    }

    It 'all mailboxes of a run, fewer than three, are silent: that is no answer of the server' {
        $script:Hook.FindItem = { 'silent' }
        & $script:Restore -No 1, 2
        $script:Case.Back.Lost | Should -Be 'the server did not answer'
        (& $script:Said) | Should -BeLike '*, STOPPED'
    }

    It 'a mailbox that Exchange does not give is not asked for anything, and says why' {
        $script:Gone = @('a@x.test')
        & $script:Restore
        & $script:Came | Should -Be 'NOT STARTED:Addresses OK OK'
        & $script:WhyBack | Should -BeLike 'nothing was moved in this mailbox: *'
        @($script:Calls | Where-Object { $_ -like '* a' }).Count | Should -Be 0
    }

    It 'only the content of one message gets no answer: the others of its mailbox go on' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Key = 'U0t=' }))
        $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Hook.Remove('GetItem'); 'silent' } }
        & $script:Restore
        & $script:Came | Should -Be 'NOT STARTED:TimedOut OK'
        $script:Case.Back.Lost | Should -BeNullOrEmpty
    }

    It 'two folders of a mailbox, <Name>: the second one is not begun' -TestCases @(
        @{ Name = 'Stop at the content of the first'; Came = '- -'; Do = { $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Read++; $script:Case.Back.Stop = $true; $script:Case.Back.Reason = 'stopped by the operator' } } } }
        @{ Name = 'no answer at the last look for the first'; Came = 'NOT STARTED:TimedOut -'; Do = {
                $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Read++ } }
                $script:Hook.FindFolder = { if ($script:Case.Read -eq 1) { 'silent' } } } }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Folder = 'F2'; Key = 'U0t=' }), @('a@x.test', 'i3', @{ Folder = 'F2'; Key = 'U0u=' }))
        $script:Case.Read = 0
        & $Do
        & $script:Restore
        (& $script:Came) | Should -BeLike "$Came*"
        $script:Case.Read | Should -Be 1
        & $script:Moves | Should -Be 0
    }

    It 'a message whose reading takes long is moved right after it' {
        $script:Clock = 1000.0
        Mock Get-UptimeSec { $script:Clock }
        $script:Hook.GetItem = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Clock += 125 } }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK - -'
    }

    It 'messages that were never deleted keep the incident open and yellow: <Outcome>' -TestCases @(
        @{ Outcome = 'FAILED'; Say = 'Restored: 1 of 1. 2 messages were not deleted by this program. The mailboxes were not checked after the deletion' }
        @{ Outcome = 'MOVED OR GONE'; Say = 'Restored: 1 of 1. 2 messages were not deleted by this program. The mailboxes were not checked after the deletion' }
        @{ Outcome = 'UNKNOWN'; Say = 'Restored: 1 of 1. It is not known whether 2 messages of the plan were deleted. The mailboxes were not checked after the deletion' }
    ) {
        $entry = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Delete'; plan = 1; run = $script:Case.Run; items = @(2, 3) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = $entry; action = 'Delete'; plan = 1; run = $script:Case.Run; items = @(2, 3 | ForEach-Object { @{ no = $_; outcome = $Outcome; code = 'x'; reason = 'y' } }) }
        & $script:Restore -No 1
        $view = Get-StoryView -Story (& $script:Reopen)
        $view.State | Should -Be 'Restored, still open'
        $view.Text | Should -BeExactly $Say
        $view.Level | Should -Be 'Warning'
        $view.Open | Should -BeTrue
        Get-CloseReason -State $view.State | Should -BeNullOrEmpty
    }

    It 'the rest was erased, and users still have the same one from before the incident: <Twin>' -TestCases @(@{ Twin = 0; Say = 'Restored|' }, @{ Twin = 1; Say = 'Restored, still open|Warning' }) {
        & $script:Restore -No 1
        $erased = [ordered]@{ total = 2; sure = 2; twin = $Twin }
        $view = Get-RestoreState -Count (Get-RestoreCount -Control $script:Case.Back) -Deleted (Get-DeleteCount -Control $script:Case.Control) -Held 0 -Verify ([PSCustomObject]@{ left = 0 }) -Erased $erased
        "$($view.State)|$($view.Level)" | Should -Be $Say
    }

    It 'what keeps an incident open after a restore: <Name>' -TestCases @(
        @{ Name = 'no copy'; NoCopy = @('i3'); Say = 'Restored: 1 of 1. 1 message was not deleted by this program' }
        @{ Name = 'held back'; Plan = @{ heldBack = 1 }; Say = 'Restored: 1 of 1. 1 message was not deleted by this program' }
        @{ Name = 'calendar entry held back'; Plan = @{ calendarHeld = 2 }; Say = 'Restored: 1 of 1. 2 messages were not deleted by this program' }
        @{ Name = 'left'; Seen = @{ left = 1; leftIn = 1 }; Say = 'Restored: 1 of 1. The last check found 1 message left' }
        @{ Name = 'a mailbox not checked'; Seen = @{ notRead = 1 }; Say = 'Restored: 1 of 1. 1 mailbox could not be checked' }
        @{ Name = 'a list with a doubt'; Seen = @{ doubt = $true }; Say = 'Restored: 1 of 1. The list of the mailboxes may not be complete' }
        @{ Name = 'no check'; Unseen = $true; Say = 'Restored: 1 of 1. The mailboxes were not checked after the deletion' }
        @{ Name = 'nothing'; Grey = $true; Say = 'Restored: 1 of 1' }
        @{ Name = 'nothing, a similar one is named'; Grey = $true; Seen = @{ similar = 1 }; Say = 'Restored: 1 of 1. 1 message with a similar MessageId was not touched' }
        @{ Name = 'nothing, one not looked for is named'; Grey = $true; Seen = @{ notSought = 1 }; Say = 'Restored: 1 of 1. 1 deleted message could not be looked for in other mailboxes' }
        @{ Name = 'nothing, when all of the plan is back'; Grey = $true; All = $true; Seen = @{ left = 1; notRead = 1; doubt = $true }; Say = 'Restored: 3 of 3' }
        @{ Name = 'nothing, when all of the plan is back and nobody has checked'; Grey = $true; All = $true; Unseen = $true; Say = 'Restored: 3 of 3' }
    ) {
        param($Name, $NoCopy = @(), $Plan = @{}, $Seen = @{}, [switch]$Unseen, [switch]$All, [switch]$Grey, $Say)
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -NoCopy $NoCopy
        if (-not $Unseen) { & $script:Seen3 $Seen }
        if ($All) { & $script:Restore } else { & $script:Restore -No 1 }
        $story = & $script:Reopen
        foreach ($k in $Plan.Keys) { $story.Plan.counts | Add-Member -NotePropertyName $k -NotePropertyValue $Plan[$k] }
        $view = Get-StoryView -Story $story
        $view.Text | Should -BeExactly $Say
        "$($view.State)|$($view.Level)|$($view.Open)" | Should -Be $(if ($Grey) { 'Restored||False' } else { 'Restored, still open|Warning|True' })
        [bool](Get-CloseReason -State $view.State) | Should -Be ([bool]$Grey)
    }

    It 'after Stop no other mailbox is begun, and the one at hand is read again' {
        $script:Hook.MoveItem = { $script:Case.Back.Stop = $true; $script:Case.Back.Reason = 'stopped by the operator' }
        & $script:Restore
        & $script:Came | Should -Be 'OK - -'
        (& $script:StateBack).Text | Should -Be 'Restore interrupted: 1 restored, 2 not started, 0 unknown'
        (& $script:Said) | Should -BeLike '*, STOPPED'
        $script:Hook.Clear()
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
        & $script:Moves | Should -Be 3
    }

    It 'one mailbox without a right: the others come back' {
        $script:Hook.FindFolder = { param($Who) if ($Who -eq 'b@x.test') { 'fault:ErrorImpersonateUserDenied' } }
        & $script:Restore
        & $script:Came | Should -BeLike 'OK FAILED:* OK'
        (& $script:StateBack).Text | Should -Be 'Partly restored: 2 of 3, 1 was not brought back'
    }

    It 'a run that was refused by the client ends the whole restore' {
        Mock Assert-EwsMove { throw (New-EwsFailure -Kind NotAllowed -Text 'no') }
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:NotAllowed - -'
        $script:Case.Back.Lost | Should -Be 'no'
    }
}

Describe 'An answer that is lost or says no' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'lost after it was carried out: UNKNOWN, nothing more, then found and never moved twice' {
        $script:Hook.MoveItem = { 'lost' }
        & $script:Restore
        & $script:Came | Should -Be 'UNKNOWN:NoAnswer - -'
        & $script:Moves | Should -Be 1
        (& $script:StateBack).CanContinue | Should -BeFalse
        $script:Hook.Clear()
        & $script:Restore -Check
        & $script:Came | Should -Be 'OK:FoundThere - -'
        & $script:WhyBack | Should -BeLike '*did not confirm*'
        & $script:Restore
        & $script:Came | Should -Be 'OK:FoundThere OK OK'
        & $script:Moves | Should -Be 3
        & $script:Lies | Should -Be 'a:i1-r-m@F1 b:i2-r-m@F1 c:i3-r-m@F1'
        (& $script:StateBack).Text | Should -Be 'Restored: 3 of 3'
    }

    It 'lost and not carried out: NOT STARTED only at the second look, five minutes later' {
        $script:Hook.MoveItem = { 'silent' }
        & $script:Restore
        $script:Hook.Clear()
        & $script:Restore -Check
        & $script:Came | Should -Be 'UNKNOWN:StillThere - -'
        & $script:Restore -Check
        & $script:Came | Should -Be 'UNKNOWN:StillThere - -'
        $script:Case.Back.Outcome[1].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
        & $script:Restore -Check
        & $script:Came | Should -Be 'NOT STARTED:StillThere - -'
        & $script:Restore
        & $script:Came | Should -Be 'OK OK OK'
    }

    It 'a lost move that was carried out late is seen before the next one' {
        $script:Hook.MoveItem = { 'silent' }
        & $script:Restore -No 1
        $script:Hook.Clear()
        & $script:Restore -Check
        $script:Case.Back.Outcome[1].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
        & $script:Restore -Check
        $m = & $script:Of 'i1'; $m.Id = 'late'; $m.Folder = 'F1'
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK:FoundThere - -'
        & $script:Moves | Should -Be 1
    }

    It 'the folder of the plan cannot be looked at, <Name>' -TestCases @(
        @{ Name = 'no answer: it can go on later'; Kind = 'TimedOut'; Code = ''; Came = 'NOT STARTED:TimedOut - -' }
        @{ Name = 'refused'; Kind = 'Refused'; Code = 'ErrorAccessDenied'; Came = 'FAILED:ErrorAccessDenied - -' }
    ) {
        $script:Fail = New-EwsFailure -Kind $Kind -Code $Code -Text 'x'
        Mock Get-RestoreTarget { throw $script:Fail }
        & $script:Restore -No 1
        & $script:Came | Should -Be $Came
        & $script:Moves | Should -Be 0
    }

    It 'the Windows Event Log has the outcome of each mailbox in words' {
        $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        $script:Event = @()
        Mock Write-WindowsEvent { $script:Event += @($Line) }
        & $script:Restore
        $script:Event | Should -Contain 'a@x.test: OK 1'
        $script:Event | Should -Contain 'b@x.test: FAILED 1'
        # Check restored only looks: it moves nothing and writes no event
        $script:Event = @()
        & $script:Restore -Check
        $script:Event.Count | Should -Be 0
    }

    It 'the question says that what was not deleted needs a new search' {
        $row = { param($Open) @((Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2 -Open $Open).Rows | Where-Object Name -eq 'Not deleted') }
        (& $row 1).Text | Should -BeLike '1 message of the plan was not deleted. After a restore this plan deletes nothing any more*'
        @(& $row 0).Count | Should -Be 0
    }

    It 'fewer answers than messages: all of them are UNKNOWN' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1', @{ Key = 'S0E='; Mid = '<1@x>' }), @('a@x.test', 'i2', @{ Key = 'S0I='; Mid = '<2@x>' }))
        $script:Hook.MoveItem = { 'few' }
        & $script:Restore
        & $script:Came | Should -Be 'UNKNOWN:Partial UNKNOWN:Partial'
    }

    It 'an error among the answers: each message is looked for, not told by its place in the answer' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1', @{ Key = 'S0E='; Mid = '<1@x>' }), @('a@x.test', 'i2', @{ Key = 'S0I='; Mid = '<2@x>' }))
        $script:Hook.MoveItem = { 'odd:ErrorAccessDenied' }
        & $script:Restore
        & $script:Came | Should -Be 'FAILED:ErrorAccessDenied OK:FoundThere'
        & $script:Lies | Should -Be 'a:i1-r@R1 a:i2-r-m@F1'
    }

    It 'two different errors in one answer, one is no refusal: no message is called refused' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -Of @(@('a@x.test', 'i1', @{ Key = 'S0E='; Mid = '<1@x>' }), @('a@x.test', 'i2', @{ Key = 'S0I='; Mid = '<2@x>' }))
        Mock Send-Restore { [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'no' }; [PSCustomObject]@{ Code = 'ErrorInternalServerError'; Text = 'broken' } }
        & $script:Restore
        & $script:Came | Should -Be 'UNKNOWN:ErrorInternalServerError UNKNOWN:ErrorInternalServerError'
    }

    It 'an answer without a code says nothing: UNKNOWN' {
        $script:Hook.MoveItem = { 'odd:' }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'UNKNOWN:ErrorInternalServerError - -'
    }

    It 'an error, and then the mailbox cannot be read: UNKNOWN, and nothing more is moved' {
        $script:Hook.MoveItem = { 'odd:ErrorAccessDenied' }
        $script:Hook.FindFolder = { if ($script:Moved.Count) { 'fault:ErrorMailboxStoreUnavailable' } }
        & $script:Restore
        & $script:Came | Should -Be 'UNKNOWN:NotFound - -'
        & $script:Moves | Should -Be 1
    }

    It 'an error after which the server may go on: UNKNOWN' {
        $script:Hook.MoveItem = { 'ErrorInternalServerError' }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'UNKNOWN:ErrorInternalServerError - -'
    }

    It 'a busy server is asked once, and nothing is moved' {
        $script:Hook.MoveItem = { 'fault:ErrorServerBusy' }
        & $script:Restore -No 1
        & $script:Moves | Should -Be 1
        & $script:Lies | Should -BeLike 'a:i1-r@R1*'
        & $script:Came | Should -BeLike 'FAILED:ErrorServerBusy*'
    }

    It 'the program dies <Name>: nothing is moved twice' -TestCases @(
        @{ Name = 'after the intent and before the request'; Carried = $false }
        @{ Name = 'after the request was carried out'; Carried = $true }
    ) {
        $script:Hook.MoveItem = if ($Carried) { { 'dead' } } else { { $script:Dead = [System.IO.File]::ReadAllBytes((Join-Path $script:Case.Incident.Path 'journal.jsonl')); 'silent' } }
        & $script:Restore
        $script:Hook.Clear()
        $story = & $script:ReopenBack $script:Dead
        $story.Damage | Should -Be ''
        (Get-StoryView -Story $story).Text | Should -Be 'Restore interrupted: 0 restored, 2 not started, 1 unknown'
        { & $script:Allow 1 } | Should -Throw
        & $script:Restore -Check
        & $script:Came | Should -Be $(if ($Carried) { 'OK:FoundThere - -' } else { 'UNKNOWN:StillThere - -' })
        & $script:Restore
        & $script:Lies | Should -Be $(if ($Carried) { 'a:i1-r-m@F1 b:i2-r-m@F1 c:i3-r-m@F1' } else { 'a:i1-r@R1 b:i2-r-m@F1 c:i3-r-m@F1' })
    }

    It 'the program dies while it reads again: the next start says so, and Check unknown reads' {
        Mock Find-DeletedItem { throw 'dead' } -ParameterFilter { $script:Moved.Count -gt 0 }
        { & $script:Restore } | Should -Throw 'dead'
        Mock Find-DeletedItem { $script:Dead } -ParameterFilter { $false }
        $story = & $script:ReopenBack
        (Get-StoryView -Story $story).Text | Should -Be 'Restore interrupted: 1 restored, 2 not started, 0 unknown, 1 not read again'
        $story.Restore.Outcome[1].code | Should -Be 'NotRead'
    }
}

Describe 'What is read after the move' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It '<Name>' -TestCases @(
        @{ Name = 'moved on by its owner'; Do = { (& $script:Of 'i1').Folder = 'F2' }; Came = 'OK:MovedOn'; State = 'Partly restored' }
        @{ Name = 'there twice'; Do = { & $script:AddMail 'a@x.test' 'x9' @{ Folder = 'F2' } }; Came = 'OK:Twice'; State = 'Partly restored' }
        @{ Name = 'deleted again'; Do = { (& $script:Of 'i1').Folder = 'R1' }; Came = 'MOVED OR GONE:DeletedAgain'; State = 'Partly restored' }
        @{ Name = 'gone'; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Came = 'MOVED OR GONE:GoneAgain'; State = 'Partly restored' }
    ) {
        $script:After = $Do
        # Between the move and the reading
        $script:Hook.FindFolder = { if ($script:Moved.Count -and $script:After) { $do = $script:After; $script:After = $null; $null = & $do } }
        & $script:Restore -No 1
        & $script:Came | Should -Be "$Came - -"
        (& $script:StateBack).State | Should -Be $State
        (& $script:StateBack).Level | Should -Be 'Warning'
    }

    It 'the mailbox does not answer any more: moved, not read again, and not called restored' {
        & $script:Seen3
        $script:Hook.FindFolder = { if ($script:Moved.Count) { 'silent' } }
        & $script:Restore -No 1
        & $script:Came | Should -Be 'OK:NotRead - -'
        (& $script:StateBack).State | Should -Be 'Restore interrupted'
        (& $script:StateBack).CanCheck | Should -BeTrue
        $script:Hook.Clear()
        & $script:Restore -Check
        (& $script:StateBack).Text | Should -Be 'Restored: 1 of 1'
    }
}

Describe 'What the journal tells of a restore' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the next start shows the same, and a finished one is not in the list' {
        & $script:Seen3
        & $script:Restore -No 1, 2
        $story = & $script:ReopenBack
        $story.Damage | Should -Be ''
        $view = Get-StoryView -Story $story
        $view.State | Should -Be 'Restored'
        $view.Level | Should -Be ''
        $view.Open | Should -BeFalse
        & $script:Restore -No 3
        (Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)).Text | Should -Be 'Restored: 3 of 3'
    }

    It 'after a restore no deletion and no check of the same plan is believed: <Type> <Action>' -TestCases @(@{ Type = 'CONFIRMED'; Action = 'Delete' }, @{ Type = 'INTENT'; Action = 'Verify' }, @{ Type = 'INTENT'; Action = 'Delete' }, @{ Type = 'VERIFY'; Action = '' }) {
        & $script:Restore
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Type -With @{ action = $Action; plan = 1; run = $script:Case.Run + [int]($Type -eq 'CONFIRMED'); items = @(1); counts = @{ left = 0 } }
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Damage | Should -BeLike '*goes on with a deletion after its messages were restored*'
        (Get-StoryView -Story $story).Level | Should -Not -Be 'Ok'
    }

    It 'a restore that this version would not have written is damage: <Name>' -TestCases @(
        @{ Name = 'of a message that was not deleted'; First = @(1); Entry = @{ Type = 'CONFIRMED'; With = @{ action = 'Restore'; run = 4; items = @(2); found = @(); messages = 1 } }; Say = '*restores the message 2, and that was not deleted by this incident*' }
        @{ Name = 'of one only found there, as if it was deleted'; First = @(1); Entry = @{ Type = 'CONFIRMED'; With = @{ action = 'Restore'; run = 4; items = @(3); found = @(); messages = 1 } }; Say = '*restores the message 3, and that was not deleted by this incident*' }
        @{ Name = 'an outcome of a message nobody has chosen'; First = @(1); Entry = @{ Type = 'RESULT'; With = @{ of = 1; action = 'Restore'; run = 3; items = @(@{ no = 3; outcome = 'OK'; code = ''; reason = '' }) } }; Say = '*an outcome this version does not know: 3 OK*' }
        @{ Name = 'an outcome with another name'; First = @(1); Entry = @{ Type = 'RESULT'; With = @{ of = 1; action = 'Restore'; run = 3; items = @(@{ no = 1; outcome = 'PERHAPS'; code = ''; reason = '' }) } }; Say = '*an outcome this version does not know: 1 PERHAPS*' }
        @{ Name = 'an outcome before any restore was confirmed'; First = @(); Entry = @{ Type = 'RESULT'; With = @{ of = 1; action = 'Restore'; run = 2; items = @(@{ no = 1; outcome = 'OK'; code = ''; reason = '' }) } }; Say = '*belongs to a restore that nobody has confirmed*' }
        @{ Name = 'of another plan'; First = @(); Entry = @{ Type = 'CONFIRMED'; With = @{ action = 'Restore'; run = 3; plan = 2; items = @(1); found = @(); messages = 1 } }; Say = '*restores messages of a plan that has deleted none*' }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewRestoreCase -NoCopy @('i2') -Unsure 3
        if ($First) { & $script:Confirm -No $First }
        $with = @{ plan = 1 }; foreach ($k in $Entry.With.Keys) { $with[$k] = $Entry.With[$k] }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Entry.Type -With $with
        (& $script:Reopen).Damage | Should -BeLike $Say
    }

    It 'an entry that does not belong to the confirmed run is damage: <Name>' -TestCases @(
        @{ Name = 'a message nobody has chosen'; Entry = @{ Type = 'INTENT'; With = @{ action = 'Restore'; run = 2; items = @(3) } }; Say = '*which nobody has chosen*' }
        @{ Name = 'another run'; Entry = @{ Type = 'INTENT'; With = @{ action = 'Restore'; run = 7; items = @(1) } }; Say = '*nobody has confirmed*' }
        @{ Name = 'a run out of turn'; Entry = @{ Type = 'CONFIRMED'; With = @{ action = 'Restore'; run = 9; items = @(1); found = @(); messages = 1 } }; Say = '*not the next one*' }
    ) {
        & $script:Confirm -No 1
        $with = $Entry.With.Clone(); $with.plan = 1
        if ($with.run -eq 2) { $with.run = $script:Case.Run }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Entry.Type -With $with
        (& $script:Reopen).Damage | Should -BeLike $Say
    }

    It 'a green incident is not green any more once a restore was confirmed' {
        $e = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $script:Case.Run }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type VERIFY -With @{ of = $e; plan = 1; run = $script:Case.Run; result = 'OK'; counts = @{ read = 3; scope = 3; left = 0; removedIn = 3 }; file = 'verify-001.jsonl'; sha256 = 'x' }
        (Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)).Level | Should -Be 'Ok'
        & $script:Restore -No 1
        (Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)).Level | Should -Be ''
    }
}

Describe 'What the operator can choose and is asked' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewRestoreCase -Unsure 2 }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'all confirmed ones are ticked, one that was only found is not and is named' {
        $rows = @(Get-RestoreChoice -Item (Read-DeletionPlan -Path $script:Case.Path -Sha256 $script:Case.Sha).Items -Deleted $script:Case.Control.Outcome)
        ($rows | ForEach-Object { "$($_.No) $($_.Include)" }) -join ', ' | Should -Be '1 True, 2 False, 3 True'
        $rows[1].Deleted | Should -Be 'not confirmed: only found in Recoverable Items'
        $rows[1].RowLevel | Should -Be 'Warning'
    }

    It 'the question names the danger, the unproven ones and what stays' {
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2 -Found 2 -Stay 1
        $a.Ok | Should -BeTrue
        $a.Messages | Should -Be 2
        $a.Mailboxes | Should -Be 2
        ($a.Rows | Where-Object { $_.Name -eq 'Dangerous mail' }).State | Should -Be 'Note'
        ($a.Rows | Where-Object { $_.Name -eq 'Not proven' }).Text | Should -BeLike '*did not confirm*1 message*'
        ($a.Rows | Where-Object { $_.Name -eq 'Stay deleted' }).Text | Should -Be '1 message not chosen'
    }

    It 'the question names what is not moved, and a former quarantine that is not recognized' {
        $o = & $script:OtherDeletion
        $q = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $q -Type PLAN -With @{ plan = 1; quarantine = 'gone@x.test' }; Close-Incident -Incident $q
        $script:Gone = @('gone@x.test')
        $a = Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2
        @($a.Rows | Where-Object Name -eq 'Not moved')[0].Text | Should -BeLike "1 message: $(Split-Path $o -Leaf) has deleted*"
        @($a.Rows | Where-Object Name -eq 'Other computers').Count | Should -Be 1
        @($a.Rows | Where-Object Name -eq 'Former quarantine')[0].Text | Should -BeLike 'gone@x.test: no mailbox has this address any more*'
        $a.Ok | Should -BeTrue
        # Nothing of it can be moved: there is nothing to confirm
        (Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1).Ok | Should -BeFalse
    }

    It 'it does not start when no mailbox may be written to' {
        $script:Gone = 'a@x.test', 'b@x.test', 'c@x.test'
        (Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1).Ok | Should -BeFalse
    }
}
