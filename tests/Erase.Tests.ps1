# Erasing for good: what the client refuses whoever calls it, that only messages of this incident go, from
# Recoverable Items of their own mailbox and once, and what is said of what stays

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns', 'RestoreStandIns', 'EraseStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    # A request to erase, and what differs from the right one
    $script:Ask = {
        param([string]$Mailbox = 'a@x.test', [string[]]$Id = @('i1-r'), [string]$Name = 'DeleteItem', [hashtable]$With = @{ DeleteType = 'HardDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' }, [scriptblock]$Change)
        $r = New-EwsRequest -Name $Name -With $With -Mailbox $Mailbox
        $ids = Add-EwsNode $r.Operation 'm:ItemIds'
        foreach ($i in $Id) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $i } }
        if ($Change) { & $Change $r }
        Invoke-EwsRequest -Connection (& $script:Https) -Request $r -Mailbox $Mailbox
    }
    $script:Allow = { param([int[]]$No = @(1, 2, 3)) Register-EwsErase -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No $No }
    $script:Row = { param([int]$No = 1, [string]$Id = "i$No-r", [string]$Change = "CK-i$No-r") [PSCustomObject]@{ no = $No; itemId = $Id; changeKey = $Change } }
    $script:Look = { param([array]$Row = @(& $script:Row), [string]$Mailbox = 'a@x.test') Register-EwsEraseNow -Connection (& $script:Https) -Mailbox $Mailbox -Item $Row }
    $script:Of = { param([string]$Id) @($script:Mail | Where-Object { $_.Id -clike "$Id*" })[0] }
    $script:Again = { param([hashtable]$With = @{}) Close-Incident -Incident $script:Case.Incident; & $script:NewEraseCase @With }
    # An outcome in the journal that did not come from a run here
    $script:Write = {
        param([string]$Action, [string]$Outcome, [int]$No = 1, [string]$Code = '')
        $entry = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = $Action; plan = 1; run = $script:Case.Run; items = @($No) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = $entry; action = $Action; plan = 1; run = $script:Case.Run; items = @(@{ no = $No; outcome = $Outcome; code = $Code; reason = '' }) }
    }
}

Describe 'What the client itself refuses to erase' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a message that was confirmed and seen in Recoverable Items is erased, once' {
        & $script:Pick -No 1, 2, 3
        & $script:Allow | Should -Be 3
        (& $script:Look).Count | Should -Be 0
        $null = & $script:Ask
        & $script:Lies | Should -Be 'a:i1-r-e@RP b:i2-r@R1 c:i3-r@R1'
        { & $script:Ask } | Should -Throw '*was not checked, or was sent already*'
        # Its number is used up too: a second look does not allow it again
        (& $script:Look)[1].Text | Should -BeLike '*or it was sent already*'
        & $script:Wipes | Should -Be 1
    }

    It 'refused, and nothing is sent: <Name>' -TestCases @(
        @{ Name = 'an id that was not looked at'; With = @{ Id = 'i2-r' }; Say = '*was not checked*' }
        @{ Name = 'an id that differs in the case of a letter'; With = @{ Id = 'I1-r' }; Say = '*was not checked*' }
        @{ Name = 'the id the message had in its folder'; With = @{ Id = 'i1' }; Say = '*was not checked*' }
        @{ Name = 'one that was looked at and one that was not'; With = @{ Id = 'i1-r', 'i9' }; Say = '*was not checked*' }
        @{ Name = 'the same message twice'; With = @{ Id = 'i1-r', 'i1-r' }; Say = '*twice*' }
        @{ Name = 'no message'; With = @{ Id = @() }; Say = '*names 0 messages*' }
        @{ Name = 'another mailbox'; With = @{ Mailbox = 'b@x.test' }; Say = '*another mailbox than b@x.test*' }
        @{ Name = 'the quarantine'; With = @{ Mailbox = 'quar@x.test' }; Say = '*nothing is ever erased from the quarantine*' }
        @{ Name = 'mail to the participants of a meeting'; With = @{ With = @{ DeleteType = 'HardDelete'; SendMeetingCancellations = 'SendToAllAndSaveCopy'; SuppressReadReceipts = 'true' } }; Say = '*is not what this program does*' }
        @{ Name = 'receipts for the sender'; With = @{ With = @{ DeleteType = 'HardDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'false' } }; Say = '*is not what this program does*' }
        @{ Name = 'nothing said about meetings'; With = @{ With = @{ DeleteType = 'HardDelete'; SuppressReadReceipts = 'true' } }; Say = '*it has to say*' }
        @{ Name = 'an attribute of its own'; With = @{ With = @{ DeleteType = 'HardDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true'; AffectedTaskOccurrences = 'AllOccurrences' } }; Say = '*is not what this program does*' }
        @{ Name = 'HardDelete in other letters'; With = @{ With = @{ DeleteType = 'harddelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' } }; Say = '*Nothing was deleted*' }
        @{ Name = 'the same as a SoftDelete'; With = @{ With = @{ DeleteType = 'SoftDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' } }; Say = '*Nothing was deleted*' }
        @{ Name = 'the same into Deleted Items'; With = @{ With = @{ DeleteType = 'MoveToDeletedItems'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' } }; Say = '*Nothing was deleted*' }
        @{ Name = 'a message with a ChangeKey'; With = @{ Change = { param($r) @(Get-EwsNode $r.Operation 'm:ItemIds/*')[0].SetAttribute('ChangeKey', 'x') } }; Say = '*not one message by its ItemId*' }
        @{ Name = 'a part of a series'; With = @{ Change = { param($r) $null = Add-EwsNode (@(Get-EwsNode $r.Operation 'm:ItemIds')[0]) 't:OccurrenceItemId' @{ RecurringMasterId = 'x' } } }; Say = '*OccurrenceItemId*' }
        @{ Name = 'a folder beside the messages'; With = @{ Change = { param($r) $null = Add-EwsNode (Add-EwsNode $r.Operation 'm:FolderIds') 't:DistinguishedFolderId' @{ Id = 'recoverableitemsdeletions' } } }; Say = '*FolderIds is not one message*' }
        @{ Name = 'a second list of messages'; With = @{ Change = { param($r) $null = Add-EwsNode $r.Operation 'm:ItemIds' } }; Say = '*one request has 1 to*' }
        @{ Name = 'a mailbox named by its SID'; With = @{ Change = { param($r) $s = @(Get-EwsNode $r.Document '//t:ConnectingSID')[0]; $s.RemoveAll(); $null = Add-EwsNode $s 't:SID' -Text 'S-1-5-21-1' } }; Say = '*one mailbox*' }
        @{ Name = 'the header names another mailbox than the caller'; With = @{ Change = { param($r) @(Get-EwsNode $r.Document '//t:SmtpAddress')[0].InnerText = 'b@x.test' } }; Say = '*one mailbox*' }
        @{ Name = 'EmptyFolder'; With = @{ Name = 'EmptyFolder' }; Say = '*does not do that*' }
        @{ Name = 'DeleteFolder'; With = @{ Name = 'DeleteFolder' }; Say = '*does not do that*' }
    ) {
        & $script:Pick -No 1, 2, 3
        $null = & $script:Allow
        (& $script:Look).Count | Should -Be 0
        $script:Calls.Clear()
        { & $script:Ask @With } | Should -Throw $Say
        $script:Calls.Count | Should -Be 0
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r@R1 c:i3-r@R1'
    }

    It 'what may be deleted or put back may not be erased by that' {
        $script:EwsMayDelete['i1-r'] = @{ Mailbox = 'a@x.test'; No = 1 }
        $script:EwsMayMove['i1-r'] = @{ Mailbox = 'a@x.test'; No = 1; FolderId = 'F1' }
        $script:EwsDeleteBeside = 'quar@x.test'
        try { { & $script:Ask } | Should -Throw '*was not checked*' } finally { $script:EwsMayDelete.Clear(); $script:EwsMayMove.Clear() }
        & $script:Wipes | Should -Be 0
    }

    It 'nothing goes when the quarantine of the settings has changed since' {
        & $script:Pick -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        Save-AppSettings -Settings @{ QuarantineMailbox = 'other@x.test' }
        { & $script:Ask } | Should -Throw '*another quarantine*'
        Save-AppSettings -Settings @{ QuarantineMailbox = 'a@x.test' }
        { & $script:Ask } | Should -Throw '*nothing is ever erased from the quarantine*'
        & $script:Wipes | Should -Be 0
    }

    It 'the settings cannot be read any more: nothing goes' {
        & $script:Pick -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        Mock Get-AppSettings { $script:SettingsUnread = 'the file is damaged'; [PSCustomObject]@{ QuarantineMailbox = 'quar@x.test'; SearchValidHours = 4 } }
        try { { & $script:Ask } | Should -Throw '*the settings cannot be read*' } finally { $script:SettingsUnread = '' }
        & $script:Wipes | Should -Be 0
    }

    It 'more than 100 messages in one request' {
        & $script:Pick -No 1
        $null = & $script:Allow 1; $null = & $script:Look
        $ids = @(1..101 | ForEach-Object { "n$_" })
        foreach ($i in $ids) { $script:EwsMayEraseNow[$i] = @{ No = 1; Mailbox = 'a@x.test' } }
        { & $script:Ask -Id $ids } | Should -Throw '*names 101 messages*'
        & $script:Wipes | Should -Be 0
    }

    It 'a new look takes back what the one before has allowed, and a refused plan too' {
        & $script:Pick -No 1, 2
        $null = & $script:Allow 1, 2; $null = & $script:Look
        $null = & $script:Look @(& $script:Row 2) 'b@x.test'
        { & $script:Ask } | Should -Throw '*was not checked*'
        $null = & $script:Look
        { & $script:Allow 3 } | Should -Throw
        { & $script:Ask } | Should -Throw '*was not checked*'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
        & $script:Wipes | Should -Be 0
    }

    It 'without a confirmed erasing in the journal nothing is allowed, and one of a restore is none' {
        { & $script:Allow 1 } | Should -Throw '*no confirmed erasing*'
        & $script:Confirm -No 1
        { & $script:Allow 1 } | Should -Throw '*no confirmed erasing*'
    }

    It 'a restore that was confirmed after the erasing is the last word' {
        & $script:Pick -No 1
        & $script:Allow 1 | Should -Be 1
        & $script:Confirm -No 2
        { & $script:Allow 1 } | Should -Throw '*no confirmed erasing*'
    }

    It 'a message that the operator has not chosen, or only in an earlier run' {
        & $script:Pick -No 1
        { & $script:Allow 1, 2 } | Should -Throw '*nobody has confirmed that message 2*'
        & $script:Pick -No 3
        { & $script:Allow 1 } | Should -Throw '*nobody has confirmed that message 1*'
        & $script:Allow 3 | Should -Be 1
    }

    It 'a message that this incident has not deleted: <Outcome>' -TestCases @(@{ Outcome = 'FAILED' }, @{ Outcome = 'MOVED OR GONE' }, @{ Outcome = 'NOT STARTED' }, @{ Outcome = 'UNKNOWN' }) {
        & $script:Pick -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Delete.Outcome[1].outcome = $Outcome
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw $(if ($Outcome -ceq 'UNKNOWN') { '*1 message of the deletion is not known*' } else { '*message 1 was not deleted by this incident*' })
    }

    It 'a deletion that this incident never began is not its own' {
        & $script:Pick -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Delete.Outcome[1].intent = $false
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*message 1 was not deleted by this incident*'
    }

    It 'one that was only found in Recoverable Items needs a confirmation that names it as such' {
        & $script:Again @{ Unsure = 2 }
        & $script:Pick -No 1, 2
        { & $script:Allow 1, 2 } | Should -Throw '*message 2*'
        & $script:Again @{ Unsure = 2 }
        & $script:Pick -No 1 -Found 2
        & $script:Allow 1, 2 | Should -Be 2
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Erase.Now[2] = 'OK'
        Mock Get-IncidentStory { $story }
        { & $script:Allow 2 } | Should -Throw '*did not confirm its deletion*'
    }

    It 'no proven copy: <Name>' -TestCases @(
        @{ Name = 'the copy was not proven'; Do = { param($c) $c.outcome = 'FAILED' } }
        @{ Name = 'the copy has no SearchKey'; Do = { param($c) $c.searchKey = '' } }
        @{ Name = 'the copy is of another message'; Do = { param($c) $c.searchKey = 'other' } }
    ) {
        & $script:Pick -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        & $Do $story.Copy.Outcome[1]
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*message 1 has no proven copy*'
    }

    It 'one that was put back or erased, or may have been: <Action> <Outcome>' -TestCases @(
        @{ Action = 'Restore'; Outcome = 'OK' }, @{ Action = 'Restore'; Outcome = 'MOVED OR GONE' }, @{ Action = 'Erase'; Outcome = 'OK' }, @{ Action = 'Erase'; Outcome = 'MOVED OR GONE' }
    ) {
        & $script:Pick -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $o = New-EraseOutcome -No 1 -Outcome $Outcome
        if ($Action -eq 'Erase') { $story.Erase.Outcome[1] = $o } else { $story.Restore = @{ Outcome = @{ 1 = $o } } }
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw $(if ($Action -eq 'Erase') { '*was erased already*' } else { '*was put back*' })
    }

    It 'the incident is not ready for it: <Name>' -TestCases @(
        @{ Name = 'nobody has checked after the deletion'; With = @{ NoCheck = $true }; Say = '*not checked after the deletion*' }
        @{ Name = 'a mailbox was not read'; With = @{ Checked = @{ notRead = 1 } }; Say = '*1 mailbox could not be checked*' }
        @{ Name = 'the list of mailboxes was in doubt'; With = @{ Checked = @{ doubt = 1 } }; Say = '*may not be complete*' }
        @{ Name = 'the check is five hours old'; With = @{ Checked = @{ to = '2020-01-01T00:00:00.000Z' } }; Say = '*the last check is * old, more than the 4 hours*' }
        @{ Name = 'the check comes from the future'; With = @{ Checked = @{ to = '2090-01-01T00:00:00.000Z' } }; Say = '*clock*' }
    ) {
        & $script:Again $With
        & $script:Pick -No 1
        { & $script:Allow 1 } | Should -Throw $Say
        & $script:Wipes | Should -Be 0
    }

    It 'the <File> was changed since' -TestCases @(@{ File = 'copies-001.jsonl' }, @{ File = 'verify-001.jsonl' }) {
        & $script:Pick -No 1
        & $script:Allow 1 | Should -Be 1
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path $File), ' ')
        { & $script:Allow 1 } | Should -Throw '*cannot be used*'
    }

    It 'a closed incident' {
        & $script:Pick -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.ClosedNow = $true
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*the incident is closed*'
    }

    It 'an incident closed on the disk: refused before a line is written or a request is sent, still closed and readable' {
        & $script:Pick -No 1
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'done'; operator = 'op' }
        $file = Join-Path $script:Case.Incident.Path 'journal.jsonl'
        $was = [System.IO.File]::ReadAllText($file)
        $script:Calls.Clear()
        { & $script:Erase -No 1 } | Should -Throw '*the incident is closed*'
        { & $script:Allow 1 } | Should -Throw '*the incident is closed*'
        $script:Calls.Count | Should -Be 0
        [System.IO.File]::ReadAllText($file) | Should -BeExactly $was
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        "$($story.ClosedNow)|$($story.Damage)" | Should -Be 'True|'
    }

    It 'whatever wrote it, an entry <Type> of an erasing in a closed incident is damage and does not open it' -TestCases @(@{ Type = 'CONFIRMED' }, @{ Type = 'INTENT' }, @{ Type = 'RESULT' }) {
        & $script:Pick -No 1
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'done'; operator = 'op' }
        Mock Test-IncidentClosed { $false }
        $items = if ($Type -eq 'RESULT') { , @(@{ no = 1; outcome = 'OK' }) } else { , @(1) }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Type -With @{ action = 'Erase'; plan = 1; run = $(if ($Type -eq 'CONFIRMED') { $script:Case.Run + 1 } else { $script:Case.Run }); items = $items }
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Damage | Should -BeLike '*goes on with an incident that was closed'
        $story.ClosedNow | Should -BeTrue
        { & $script:Allow 1 } | Should -Throw
        & $script:Wipes | Should -Be 0
    }

    It 'a plan that was changed, another plan, a damaged journal, a former quarantine' {
        & $script:Pick -No 1
        { Register-EwsErase -PlanPath $script:Case.Path -Sha256 ('0' * 64) -No 1 } | Should -Throw '*SHA-256*'
        $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'a@x.test' }; Close-Incident -Incident $o
        { & $script:Allow 1 } | Should -Throw '*quarantine of an incident before*'
        Remove-Item -LiteralPath $o.Path -Recurse
        & $script:Allow 1 | Should -Be 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Plan.sha256 = '1' * 64
        Mock Get-IncidentStory { $story }
        { & $script:Allow 1 } | Should -Throw '*goes on with another plan*'
        Mock Get-IncidentStory { $story.Damage = 'the journal is damaged'; $story }
        { & $script:Allow 1 } | Should -Throw '*the journal is damaged*'
    }

    It 'a mailbox whose address has gone to another one is refused, the others are not' {
        & $script:Pick -No 1, 2, 3
        $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'another'; Guid = 'another' }
        $refused = @{}
        Register-EwsErase -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 -Refused $refused | Should -Be 2
        $refused['a@x.test'] | Should -BeLike '*another mailbox*'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
    }

    It 'a message that its mailbox had twice, and one that a later incident has deleted' {
        & $script:Again @{ Of = @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('c@x.test', 'i3')) }
        & $script:Pick -No 1, 2, 3
        $bar = @{}
        Register-EwsErase -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 -Barred $bar | Should -Be 1
        ($bar.Keys | Sort-Object) -join ' ' | Should -Be '1 2'
        (& $script:Look)[1].Code | Should -Be 'NotAllowed'
        & $script:Again
        $null = & $script:OtherDeletion
        & $script:Pick -No 1
        $bar = @{}
        Register-EwsErase -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1 -Barred $bar | Should -Be 0
        $bar[1].Text | Should -BeLike '*belongs to that one: erase it there*'
    }

    It 'the look of the client: <Name>' -TestCases @(
        @{ Name = 'it lies in a folder'; Do = { (& $script:Of 'i1').Folder = 'F1' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'it lies where only versions are'; Do = { (& $script:Of 'i1').Folder = 'RV' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'it lies in the archive and was not there'; Do = { (& $script:Of 'i1').Folder = 'AR' }; Code = 'NotAllowed'; Say = '*does not lie in Recoverable Items*' }
        @{ Name = 'another SearchKey'; Do = { (& $script:Of 'i1').Key = 'T1RIRVI=' }; Code = 'NotAllowed'; Say = '*another message*' }
        @{ Name = 'another MessageId'; Do = { (& $script:Of 'i1').Mid = '<b@x.test>' }; Code = 'NotAllowed'; Say = '*another message*' }
        @{ Name = 'changed since its content was read'; Do = { (& $script:Of 'i1').Change = 'CK-new' }; Code = 'Touched'; Say = '*was changed*' }
        @{ Name = 'gone'; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Code = 'Touched'; Say = '*went from Recoverable Items*' }
    ) {
        & $script:Pick -No 1
        $null = & $script:Allow 1
        & $Do
        $w = & $script:Look
        $w[1].Code | Should -Be $Code
        $w[1].Text | Should -BeLike $Say
        { & $script:Ask } | Should -Throw '*was not checked*'
        & $script:Wipes | Should -Be 0
    }

    It 'one that lay there before the plan and is not in it, whatever the caller says' {
        & $script:Again @{ Of = @(, @('a@x.test', 'i1')); More = @(, @('a@x.test', 'old', @{ Folder = 'R1' })); Skip = @('{"t":"skipped","mailbox":"a@x.test","itemId":"old","messageId":"<a@x.test>","searchKey":"U0s=","skip":"in Recoverable Items"}') }
        & $script:Pick -No 1
        $script:EwsMayErase = @{}
        try { $null = & $script:Allow 1 } catch { $null = $_ }
        # Also when the number itself is allowed
        $script:EwsMayErase = @{ 1 = @{ Mailbox = 'a@x.test'; Archive = $false; SearchKey = 'U0s='; MessageId = '<a@x.test>' } }
        $null = $script:EwsNeverErase.Add('old')
        (& $script:Look @(& $script:Row 1 'old' 'CK-old'))[1].Text | Should -BeLike '*was there before the plan*'
        & $script:Wipes | Should -Be 0
    }
}

Describe 'An erasing' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent { $script:Event = $PesterBoundParameters }; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'erases every message once, writes what it does first, and reads again' {
        $from = @(& $script:Entries).Count
        & $script:Erase
        & $script:Fell | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r-e@RP'
        & $script:Wipes | Should -Be 3
        $said = @(& $script:Entries | Select-Object -Skip $from | ForEach-Object { "$($_.type) $($_.action)" }) -join ','
        $said | Should -Be "CONFIRMED Erase,$(@(1..3 | ForEach-Object { 'INTENT Erase,RESULT Erase,INTENT Check,RESULT Check' }) -join ',')"
        $o = $script:Case.Wipe.Outcome
        (@(1..3 | ForEach-Object { "$($o[$_].read) $($o[$_].kept) $($o[$_].twin)" }) -join ',') | Should -Be 'True 1 0,True 0 0,True 0 0'
        "$($script:Event.Kind) $($script:Event.Text)" | Should -BeLike 'ERASED INC-* plan 1 run *. Erased for good 3 of 3, *Something stays for an administrator of 1.*'
        # And the next start knows the same
        $story = & $script:ReopenWipe
        "$($story.Damage)|$($story.Turn)|$(& $script:Fell)" | Should -Be '|Erase|OK OK OK'
        (@(1..3 | ForEach-Object { $story.Erase.Outcome[$_].kept }) -join ' ') | Should -Be '1 0 0'
        # Nothing of the quarantine was touched
        $script:Quar.Items.Count | Should -Be 3
    }

    It 'only what was chosen goes, and another number than the typed one starts nothing' {
        { & $script:Erase -No 1, 2 -Messages 3 } | Should -Throw '*2 messages are to be erased, and 3 were confirmed*'
        & $script:Wipes | Should -Be 0
        & $script:Erase -No 2
        & $script:Lies | Should -Be 'a:i1-r@R1 c:i3-r@R1'
    }

    It 'the journal cannot be written: nothing is erased' {
        Mock Add-IncidentEntry { throw 'The journal cannot be written' } -ParameterFilter { $With.action -ceq 'Erase' -and $Type -ceq 'INTENT' }
        { & $script:Erase } | Should -Throw '*cannot be written*'
        & $script:Wipes | Should -Be 0
    }

    It 'the outcome cannot be written: it is not known, and nothing more is erased' {
        Mock Add-IncidentEntry { throw 'The journal cannot be written' } -ParameterFilter { $With.action -ceq 'Erase' -and $Type -ceq 'RESULT' }
        { & $script:Erase } | Should -Throw '*cannot be written*'
        & $script:Fell | Should -Be 'UNKNOWN:NotWritten - -'
        & $script:Wipes | Should -Be 1
    }

    It 'the message is not erased: <Name>' -TestCases @(
        @{ Name = 'its owner has put it back'; Do = { (& $script:Of 'i1').Folder = 'F2' }; Is = 'MOVED OR GONE:PutBack'; Say = '*Nothing is erased from a folder*' }
        @{ Name = 'its owner has purged it, and it is on hold'; Do = { $script:Places.RP = @{ Root = 'recoverableitemsroot'; Name = 'Purges' }; (& $script:Of 'i1').Folder = 'RP' }; Is = 'MOVED OR GONE:Purged'; Say = '*purged by its owner or by Exchange already*' }
        @{ Name = 'it is nowhere'; Do = { $script:Mail.Remove((& $script:Of 'i1')) }; Is = 'MOVED OR GONE:Nowhere'; Say = '*not in Recoverable Items any more*' }
        @{ Name = 'two lie there'; Do = { & $script:AddMail 'a@x.test' 'x' @{ Folder = 'R1' } }; Is = 'FAILED:Several'; Say = '*none was erased*' }
        @{ Name = 'another content'; Do = { (& $script:Of 'i1').Mime = "Message-ID: <a@x.test>`r`n`r`nother" }; Is = 'FAILED:Changed'; Say = '*not what was deleted and copied*' }
        @{ Name = 'it went to the archive'; Do = { (& $script:Of 'i1').Folder = 'AR' }; Is = 'FAILED:OtherPlace'; Say = '*somebody has moved it*' }
        @{ Name = 'the copy is gone'; Do = { $script:Quar.Items.RemoveAt(0) }; Is = 'FAILED:*'; Say = '*not erased*' }
        @{ Name = 'the copy was changed'; Do = { $script:Quar.Items[0].Mime = 'other' }; Is = 'FAILED:*'; Say = '*not erased*' }
        @{ Name = 'the copy cannot be read'; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'quar*') { 'ErrorAccessDenied' } } }; Is = 'FAILED:*'; Say = '*not erased*' }
        @{ Name = 'the mailbox cannot be read'; Do = { $script:Hook.FindFolder = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } } }; Is = 'FAILED:*'; Say = '*could not be read, so it was not erased*' }
    ) {
        if ($Name -eq 'it went to the archive') { $script:Boxes['a@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111111' } }
        & $Do
        & $script:Erase -No 1
        (& $script:Fell) -replace ' .*\z' | Should -BeLike "$($Is -replace ' .*')*"
        & $script:Fell | Should -BeLike "$Is - -"
        & $script:WhyWipe | Should -BeLike $Say
        & $script:WhyWipe | Should -Not -BeLike '*not deleted*'
        & $script:Wipes | Should -Be 0
    }

    It 'the folder with the copies is gone: nothing at all is erased' {
        $script:Quar.Folders.Clear()
        { & $script:Erase } | Should -Throw '*no message has a copy, so none is erased*'
        & $script:Wipes | Should -Be 0
    }

    It 'a later incident has deleted it and could not erase it (<Erased>): it is not erased from here' -TestCases @(@{ Erased = 'FAILED' }, @{ Erased = 'NOT STARTED' }, @{ Erased = 'MOVED OR GONE' }) {
        $null = & $script:OtherDeletion -Erased $Erased
        & $script:Erase -No 1
        "$(& $script:Fell)|$(& $script:Wipes)" | Should -Be 'FAILED:DeletedLater - -|0'
    }

    It 'what a check of all mailboxes finds out after an erasing is still about the deletion' {
        $e = { param($N, $Type, $Action, $Items) [PSCustomObject]@{ n = $N; type = $Type; action = $Action; plan = 1; items = $Items; Time = [datetime]'2026-01-01' } }
        $out = { param($Outcome) , [PSCustomObject]@{ no = 1; outcome = $Outcome } }
        $start = @((& $e 1 'INTENT' 'Delete' @(1)), (& $e 2 'RESULT' 'Delete' (& $out 'UNKNOWN')), (& $e 3 'CONFIRMED' 'Erase' @(2)))
        $of = { param($More) (Get-DeletionTime -Journal @{ Entries = @($start) + @($More) }).Outcome }
        & $of @(& $e 4 'RESULT' 'Check' (& $out 'FAILED')) | Should -Be 'UNKNOWN'
        & $of @((& $e 4 'INTENT' 'Verify' @()), (& $e 5 'RESULT' 'Check' (& $out 'OK'))) | Should -Be 'OK'
        & $of @((& $e 4 'INTENT' 'Verify' @()), (& $e 5 'VERIFY' '' @()), (& $e 6 'RESULT' 'Check' (& $out 'OK'))) | Should -Be 'UNKNOWN'
        & $of @((& $e 4 'INTENT' 'Verify' @()), (& $e 5 'RESULT' 'Verify' @()), (& $e 6 'RESULT' 'Check' (& $out 'OK'))) | Should -Be 'UNKNOWN'
        & $of @((& $e 4 'INTENT' 'Verify' @()), (& $e 5 'CONFIRMED' 'Erase' @()), (& $e 6 'RESULT' 'Check' (& $out 'OK'))) | Should -Be 'UNKNOWN'
    }

    It 'neighbours stay: <Name>' -TestCases @(
        @{ Name = 'the same MessageId with another SearchKey'; With = @{ Folder = 'R1'; Key = 'T1RIRVI='; Mime = 'other' } }
        @{ Name = 'the same subject'; With = @{ Folder = 'R1'; Key = 'T1RIRVI='; Mid = '<z@x.test>' } }
    ) {
        & $script:AddMail 'b@x.test' 'near' $With
        & $script:Erase
        & $script:Fell | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r-e@RP b:near@R1'
    }

    It 'one that the owner deleted before the incident stays, and is named: users can recover it' {
        & $script:Again @{ Of = @(, @('b@x.test', 'i1')); More = @(, @('b@x.test', 'old', @{ Folder = 'R1' })); Skip = @('{"t":"skipped","mailbox":"b@x.test","itemId":"old","messageId":"<a@x.test>","searchKey":"U0s=","skip":"in Recoverable Items"}') }
        & $script:Erase
        & $script:Lies | Should -BeLike '*b:old@R1*'
        $s = & $script:StateWipe
        if ((& $script:Fell) -eq 'OK') {
            $s.State | Should -Be 'Partly erased'
            $s.Text | Should -BeLike '*of 1 the same message lay there before the incident and users can recover it*'
            (Get-EraseCount -Control $script:Case.Wipe -Restored $null).cannot | Should -Be 0
        } else { & $script:Fell | Should -BeLike 'FAILED:Several' }
    }

    It 'ours was purged and the one from before the plan is there: that one is never asked for' {
        & $script:Again @{ Of = @(, @('b@x.test', 'i1')); More = @(, @('b@x.test', 'old', @{ Folder = 'R1' })); Skip = @('{"t":"skipped","mailbox":"b@x.test","itemId":"old","messageId":"<a@x.test>","searchKey":"U0s=","skip":"in Recoverable Items"}') }
        @($script:Mail | Where-Object { $_.Id -clike 'i1*' }) | ForEach-Object { $script:Mail.Remove($_) }
        & $script:Erase
        "$(& $script:Fell)|$(& $script:Lies)|$(& $script:Wipes)" | Should -Be 'MOVED OR GONE:Nowhere|b:old@R1|0'
    }

    It 'the client knows the ones from before the plan by the file, and refuses them' {
        & $script:Again @{ Of = @(, @('b@x.test', 'i1')); More = @(, @('b@x.test', 'old', @{ Folder = 'R1' })); Skip = @('{"t":"skipped","mailbox":"b@x.test","itemId":"old","messageId":"<a@x.test>","searchKey":"U0s=","skip":"in Recoverable Items"}') }
        & $script:Pick -No 1
        $null = & $script:Allow 1
        $w = & $script:Look @(& $script:Row 1 'old' 'CK-old') 'b@x.test'
        "$($w[1].Code) $($w[1].Text)" | Should -BeLike 'NotAllowed it was there before the plan was made*'
    }

    It 'a message of the archive is erased from Recoverable Items of the archive' {
        & $script:Again @{ Of = @(, @('b@x.test', 'i1', @{ Folder = 'A1' })) }
        & $script:Lies | Should -Be 'b:i1-r@AR'
        & $script:Erase
        "$(& $script:Fell)|$(& $script:Lies)" | Should -Be 'OK|'
    }

    It 'a message that changes between its reading and the request stays' {
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and -not @(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { (& $script:Of 'i1').Change = 'CK-new' } }
        & $script:Erase -No 1
        & $script:Fell | Should -Be 'NOT STARTED:Touched - -'
        & $script:Wipes | Should -Be 0
    }

    It 'one that was compared too long ago stays' {
        $was = $script:DeleteStaleSec; $script:DeleteStaleSec = -1
        try { & $script:Erase -No 1 } finally { $script:DeleteStaleSec = $was }
        & $script:Fell | Should -Be 'NOT STARTED:TooSlow - -'
        & $script:Wipes | Should -Be 0
    }

    It 'Stop before the first request, and while the client takes its last look: nothing goes' {
        & $script:Erase -Before { param($c) $c.Stop = $true }
        & $script:Wipes | Should -Be 0
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and -not @(Get-EwsNode $Ask '//t:IncludeMimeContent').Count) { $script:Case.Wipe.Stop = $true } }
        & $script:Erase
        & $script:Wipes | Should -Be 0
        (& $script:StateWipe).State | Should -Be 'Erasing interrupted'
    }

    It 'after Stop no other mailbox is begun, and the one at hand is read again' {
        $script:Hook.DeleteItem = { $script:Case.Wipe.Stop = $true; $null }
        & $script:Erase
        & $script:Fell | Should -Be 'OK - -'
        $script:Case.Wipe.Outcome[1].read | Should -BeTrue
        $s = & $script:StateWipe
        "$($s.State)|$($s.CanContinue)|$($s.ContinueText)" | Should -Be 'Erasing interrupted|True|Continue'
        $script:Hook.Clear()
        & $script:Erase
        & $script:Fell | Should -Be 'OK OK OK'
        & $script:Wipes | Should -Be 3
    }

    It 'one mailbox without a right: the others are erased' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Erase
        & $script:Fell | Should -Be 'OK FAILED:ErrorAccessDenied OK'
        $s = & $script:StateWipe
        "$($s.State)|$($s.Text)|$($s.Level)|$($s.ContinueText)" | Should -Be 'Partly erased|Partly erased: 2 of 3, 1 not erased|Warning|Retry failed'
    }

    It 'after the run the client allows nothing any more, also when it broke off' {
        & $script:Erase
        "$($script:EwsMayErase.Count) $($script:EwsMayEraseNow.Count)" | Should -Be '0 0'
        & $script:Again
        Mock Clear-DeletedItem { throw 'broke off' }
        { & $script:Erase } | Should -Throw 'broke off'
        "$($script:EwsMayErase.Count) $($script:EwsMayEraseNow.Count)" | Should -Be '0 0'
    }
}

Describe 'An erasing whose answer is lost or says no' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'lost after it was carried out: UNKNOWN, nothing more, then found gone and never sent twice' {
        $script:Hook.DeleteItem = { 'lost' }
        & $script:Erase
        & $script:Fell | Should -Be 'UNKNOWN:NoAnswer - -'
        & $script:Wipes | Should -Be 1
        $s = & $script:StateWipe
        "$($s.State)|$($s.CanCheck)|$($s.CanContinue)|$($s.CanChoose)" | Should -Be 'Erasing not known|True|False|False'
        Get-EraseStop -Story (Get-IncidentStory -Path $script:Case.Incident.Path) | Should -BeLike '*erased is not known. Press Check unknown first'
        $script:Hook.Clear()
        & $script:Erase -Check
        & $script:Fell | Should -Be 'OK:NotConfirmed - -'
        & $script:Wipes | Should -Be 1
        (Get-EraseCount -Control $script:Case.Wipe -Restored $null).kept | Should -Be 1
        # It is not said that this program has erased it
        $n = Get-EraseCount -Control $script:Case.Wipe -Restored $null
        "$($n.ok) $($n.notSaid) $($n.cannot)" | Should -Be '1 1 1'
    }

    It 'lost and not carried out: NOT STARTED only at the second look, five minutes later' {
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Erase -No 2
        $script:Hook.Clear()
        & $script:Erase -Check
        & $script:Fell | Should -Be '- UNKNOWN:StillThere -'
        # A second look right away says no more than the first: the server may still be working on it
        & $script:Erase -Check
        & $script:Fell | Should -Be '- UNKNOWN:StillThere -'
        { & $script:Erase -No 2 } | Should -Throw
        & $script:Wipes | Should -Be 1
        $script:Case.Wipe.Outcome[2].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
        & $script:Erase -Check
        & $script:Fell | Should -Be '- NOT STARTED:StillThere -'
        & $script:Wipes | Should -Be 1
        & $script:Erase -No 2
        & $script:Fell | Should -Be '- OK -'
    }

    It 'fewer answers than messages: all of the batch are UNKNOWN' {
        & $script:Again @{ Of = @(@('b@x.test', 'i1'), @('b@x.test', 'i2', @{ Key = 'U0sy' })) }
        $script:Hook.DeleteItem = { 'few' }
        & $script:Erase
        & $script:Fell | Should -Be 'UNKNOWN:Partial UNKNOWN:Partial'
    }

    It 'an error among the answers: each message is looked for, not told by its place in the answer' {
        & $script:Again @{ Of = @(@('b@x.test', 'i1'), @('b@x.test', 'i2', @{ Key = 'U0sy' })) }
        $script:Hook.DeleteItem = { 'odd:ErrorAccessDenied' }
        & $script:Erase
        & $script:Fell | Should -Be 'FAILED:ErrorAccessDenied OK:NotConfirmed'
    }

    It 'one that the server may still be working on, among refusals: nobody knows whose answer it is, so none is called refused' {
        & $script:Again @{ Of = @(@('b@x.test', 'i1'), @('b@x.test', 'i2', @{ Key = 'U0sy' })) }
        Mock Send-Erasing { [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'refused' }; [PSCustomObject]@{ Code = 'ErrorTimeoutExpired'; Text = 'slow' } }
        & $script:Erase
        & $script:Fell | Should -Be 'UNKNOWN:ErrorTimeoutExpired UNKNOWN:ErrorTimeoutExpired'
        # It is carried out late: then the program did it, not the owner
        @($script:Mail | Where-Object { $_.Id -clike 'i1*' }) | ForEach-Object { $script:Mail.Remove($_) }
        & $script:Erase -Check
        & $script:Fell | Should -Be 'OK:NotConfirmed UNKNOWN:StillThere'
    }

    It 'an error, and then the mailbox cannot be read: UNKNOWN, and nothing more is erased' {
        $script:Hook.DeleteItem = { $script:Hook.FindFolder = { 'ErrorInternalServerError' }; 'ErrorAccessDenied' }
        & $script:Erase
        & $script:Fell | Should -Be 'UNKNOWN:NotFound - -'
        & $script:Wipes | Should -Be 1
    }

    It 'an error after which the server may go on: UNKNOWN' {
        $script:Hook.DeleteItem = { 'ErrorInternalServerError' }
        & $script:Erase -No 1
        & $script:Fell | Should -Be 'UNKNOWN:ErrorInternalServerError - -'
    }

    It 'a busy server is asked once, and nothing is erased' {
        $script:Hook.DeleteItem = { 'fault:ErrorServerBusy' }
        & $script:Erase -No 1
        & $script:Wipes | Should -Be 1
        & $script:Fell | Should -Be 'FAILED:ErrorServerBusy - -'
    }

    It 'three mailboxes in a row without an answer end the run' {
        & $script:Again @{ Of = @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4')) }
        $script:Hook.FindFolder = { param($Who) if ($Who -notlike 'quar*') { 'silent' } }
        & $script:Erase
        $script:Case.Wipe.Lost | Should -BeLike '*three mailboxes in a row*'
        & $script:Fell | Should -BeLike 'NOT STARTED:* NOT STARTED:* NOT STARTED:* -'
        & $script:Wipes | Should -Be 0
    }

    It 'the program dies <Name>: nothing is erased twice' -TestCases @(
        @{ Name = 'right after the intent'; Hook = @{ DeleteItem = { $script:Dead = [System.IO.File]::ReadAllBytes((Join-Path $script:Case.Incident.Path 'journal.jsonl')); 'silent' } }; Then = 'UNKNOWN:StillThere' }
        @{ Name = 'after the server has done it'; Hook = @{ DeleteItem = { 'dead' } }; Then = 'OK:NotConfirmed' }
    ) {
        $script:Hook = $Hook
        try { & $script:Erase -No 1 } catch { $null = $_ }
        $script:Hook = @{}
        $story = & $script:ReopenWipe $script:Dead
        "$($story.Damage)|$(& $script:Fell)" | Should -Be '|UNKNOWN:NoOutcome - -'
        $story.Erase.Reason | Should -Be 'the program ended while it erased'
        & $script:Erase -Check
        & $script:Fell | Should -Be "$Then - -"
        & $script:Wipes | Should -Be 1
    }

    It 'the program dies while it reads again: erased, not read again, and Check unknown reads' {
        $script:Hook.FindFolder = { param($Who) if ($Who -like 'c*' -and (& $script:Wipes)) { 'dead' } }
        try { & $script:Erase -No 3 } catch { $null = $_ }
        $script:Hook.Clear()
        $null = & $script:ReopenWipe $script:Dead
        & $script:Fell | Should -Be '- - OK:NotRead'
        (& $script:StateWipe).State | Should -Be 'Erasing not known'
        & $script:Erase -Check
        & $script:Fell | Should -Be '- - OK'
        & $script:Wipes | Should -Be 1
    }

    It 'it is seen in the mailbox after the server has confirmed it: never called erased' {
        $script:Hook.DeleteItem = { & $script:AddMail 'c@x.test' 'back' @{ Folder = 'F2'; Mime = "Message-ID: <a@x.test>`r`n`r`ntext of c@x.test" }; $null }
        & $script:Erase -No 3
        & $script:Fell | Should -Be '- - OK:SeenAgain'
        $n = Get-EraseCount -Control $script:Case.Wipe -Restored $null
        "$($n.cannot) $($n.seen)" | Should -Be '0 1'
        (& $script:StateWipe).State | Should -Be 'Partly erased'
    }
}

Describe 'What is said of an erasing' {
    BeforeAll {
        $script:C = { param([hashtable]$With = @{}) $n = [ordered]@{ total = 3; ok = 3; notSaid = 0; notRead = 0; seen = 0; purged = 0; back = 0; gone = 0; failed = 0; unknown = 0; unlooked = 0; notStarted = 0; kept = 0; twin = 0; cannot = 3 }; foreach ($k in $With.Keys) { $n[$k] = $With[$k] }; $n.sure = $n.ok - $n.notSaid - $n.notRead - $n.seen; $n.empty = [math]::Max(0, $n.cannot - $n.kept); $n }
        $script:Green = [PSCustomObject]@{ Level = 'Ok'; Text = 'Removed: 3 messages from 3 mailboxes, 0 left' }
        $script:Say = { param([hashtable]$Of = @{}, [hashtable]$With = @{}) $w = @{ After = $script:Green }; foreach ($k in $With.Keys) { $w[$k] = $With[$k] }; Get-EraseState -Count (& $script:C $Of) @w }
    }

    It '<State>: <Text>' -TestCases @(
        @{ State = 'Erased'; Level = 'Ok'; Of = @{}; Text = 'Erased for good: 3 of 3' }
        @{ State = 'Erased, copies stay'; Level = ''; Of = @{ kept = 2 }; Text = 'Erased for good: 3 of 3. Copies of 2 stay for an administrator' }
        @{ State = 'Partly erased'; Level = 'Warning'; Of = @{ ok = 2; failed = 1; cannot = 2 }; Text = 'Partly erased: 2 of 3, 1 not erased' }
        @{ State = 'Partly erased'; Level = 'Warning'; Of = @{ ok = 2; back = 1; cannot = 2 }; Text = 'Partly erased: 2 of 3, 1 put back by somebody' }
        @{ State = 'Partly erased'; Level = 'Warning'; Of = @{ seen = 1; cannot = 2 }; Text = 'Partly erased: 2 of 3, 1 seen in the mailbox again' }
        @{ State = 'Partly erased'; Level = 'Warning'; Of = @{ twin = 1; cannot = 2 }; Text = 'Partly erased: 3 of 3, of 1 the same message lay there before the incident and users can recover it' }
        @{ State = 'Erasing not known'; Level = 'Warning'; Of = @{ ok = 2; unknown = 1; cannot = 2 }; Text = 'Not known whether 1 message is erased: 2 of 3 erased, 1 unknown' }
        @{ State = 'Erasing not known'; Level = 'Warning'; Of = @{ notRead = 2; cannot = 1 }; Text = 'Not known whether 2 messages are erased: 1 of 3 erased, 2 confirmed and not read again' }
        @{ State = 'Erasing interrupted'; Level = 'Warning'; Of = @{ ok = 1; notStarted = 2; cannot = 1 }; Text = 'Erasing interrupted: 1 of 3 erased, 2 not started' }
        @{ State = 'Erased'; Level = ''; Of = @{ notSaid = 1 }; Text = 'Erased for good: 2 of 3, 1 gone without an answer of the server' }
        @{ State = 'Erased'; Level = ''; Of = @{ total = 2; ok = 2; cannot = 2; stay = 1 }; Text = 'Erased for good: 2 of 2. 1 other deleted message was not erased' }
        @{ State = 'Erased'; Level = ''; Of = @{}; With = @{ Before = 1 }; Text = 'Erased for good: 3 of 3. 1 message from before the incident lies in Recoverable Items' }
        @{ State = 'Erased, still open'; Level = 'Warning'; Of = @{}; With = @{ After = [PSCustomObject]@{ Level = 'Warning'; Text = 'Partly deleted' } }; Text = 'Erased for good: 3 of 3. The deletion before it: Partly deleted' }
        @{ State = 'Erased, still open'; Level = 'Error'; Of = @{}; With = @{ After = [PSCustomObject]@{ Level = 'Error'; Text = 'Still in mailboxes' } }; Text = 'Erased for good: 3 of 3. The deletion before it: Still in mailboxes' }
        @{ State = 'Partly erased'; Level = 'Error'; Of = @{ ok = 2; failed = 1; cannot = 2 }; With = @{ After = [PSCustomObject]@{ Level = 'Error'; Text = 'Not finished: 1 message is left' } }; Text = 'Partly erased: 2 of 3, 1 not erased. The deletion before it: Not finished: 1 message is left' }
        @{ State = 'Erasing not known'; Level = 'Error'; Of = @{ ok = 2; unknown = 1; cannot = 2 }; With = @{ After = [PSCustomObject]@{ Level = 'Error'; Text = 'Not finished' } }; Text = 'Not known whether 1 message is erased: 2 of 3 erased, 1 unknown. The deletion before it: Not finished' }
        @{ State = 'Erasing interrupted'; Level = 'Warning'; Of = @{ ok = 1; notStarted = 2; cannot = 1 }; With = @{ After = [PSCustomObject]@{ Level = 'Warning'; Text = 'Partly deleted' } }; Text = 'Erasing interrupted: 1 of 3 erased, 2 not started. The deletion before it: Partly deleted' }
        @{ State = 'Not known'; Level = 'Warning'; Of = @{}; With = @{ Damage = 'x' }; Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged' }
        @{ State = 'Erasing'; Level = 'Working'; Of = @{ ok = 1 }; With = @{ Phase = 'Erasing' }; Text = 'Erased 1 of 3' }
        @{ State = 'Erasing'; Level = 'Working'; Of = @{ ok = 1 }; With = @{ Phase = 'Erasing'; Stopping = $true }; Text = 'Stopping after the batch at hand. Erased 1 of 3' }
        @{ State = 'Erasing'; Level = 'Working'; Of = @{ ok = 2; unknown = 1 }; With = @{ Phase = 'Looking' }; Text = 'Looking for 1 message in the mailboxes' }
    ) {
        if (-not $With) { $With = @{} }
        $s = & $script:Say $Of $With
        "$($s.State)|$($s.Level)|$($s.Text)" | Should -Be "$State|$Level|$Text"
    }

    It 'green only when the deletion before is green, and nothing was put back' {
        (& $script:Say @{} @{ After = [PSCustomObject]@{ Level = ''; Text = 'x' } }).Level | Should -Be ''
        (& $script:Say @{ total = 2; ok = 2; cannot = 2; restored = 1 }).Level | Should -Be ''
        (& $script:Say @{ total = 2; ok = 2; cannot = 2; lost = 1 }).Level | Should -Be ''
        (& $script:Say @{ total = 2; ok = 2; cannot = 2; restoreOpen = 1 }).State | Should -Be 'Erased, still open'
        (& $script:Say @{ purged = 1; ok = 2 }).Level | Should -Be ''
    }

    It 'who can bring back what: only what the reading has seen' {
        $of = @{ Quarantine = 'quar@x.test'; Folder = 'INC-1 plan 001 AB' }
        $t = (Get-EraseDetail @of -Count (& $script:C @{ kept = 1 }) -Fact @{ hold = @('a@x.test'); single = @(); notKnown = @('b@x.test', 'c@x.test') }) -join "`n"
        $t | Should -BeLike '*Users can no longer recover 3 of 3 messages from Recoverable Items of the mailbox they were deleted from, by the reading after the erasing*'
        $t | Should -BeLike '*Of 1 message a copy lies in the part of Recoverable Items that users do not see: an administrator can bring it back*'
        $t | Should -BeLike '*Of 2 messages the reading found nothing*'
        $t | Should -BeLike '*1 mailbox was on hold*Whether 2 mailboxes are on hold or have single item recovery is not known*'
        $t | Should -BeLike '*not known to this program: the message in other mailboxes, a hold of the whole organization, backups*'
        $t | Should -BeLike '*cannot be restored. Their copies are in quar@x.test, folder INC-1 plan 001 AB*never cleans*'
        $t = (Get-EraseDetail @of -Count (& $script:C @{ notRead = 3; cannot = 0 })) -join "`n"
        $t | Should -Not -BeLike '*Users can no longer recover*'
        $t | Should -Not -BeLike '*found nothing*'
        # A step that is off is not advised
        $t | Should -BeLike '*press Check unknown*'
        (Get-EraseDetail @of -Off -Count (& $script:C @{ notRead = 1; unknown = 1; ok = 2; cannot = 1 })) -join "`n" | Should -Not -BeLike '*press Check*'
    }

    It 'what stays, by what Exchange says of the mailboxes' {
        $f = { param($Hold, $Single) [PSCustomObject]@{ Hold = $Hold; Single = $Single } }
        $r = @(Get-HoldText -Fact @((& $f 'yes' 'no'), (& $f 'yes' 'yes'), (& $f 'no' 'yes'), (& $f 'no' 'no'), (& $f 'no' 'not known'), (& $f 'not known' 'no')))
        ($r.Name -join '|') | Should -Be 'A copy stays|Not known|Without a hold'
        $r[0].Text | Should -BeLike 'in 3 mailboxes: 2 on hold, 2 with single item recovery*'
        $r[1].Text | Should -BeLike '2 mailboxes: Exchange did not say*A copy may stay*'
        $r[2].Text | Should -BeLike '1 mailbox without a hold of its own*hold of the whole organization is not shown*'
        @(Get-HoldText -Fact @(& $f 'not known' 'not known')).Name | Should -Be 'Not known'
    }

    It 'closing names what is open after an erasing' {
        $o = Get-CloseOpen -Delete (@{ ok = 3 }) -Verify @{ left = 0 } -Erase (& $script:C @{ total = 9; ok = 6; notSaid = 1; unknown = 1; notRead = 1; seen = 1; failed = 1; notStarted = 1; purged = 1; kept = 1; twin = 1 })
        (Get-CloseText -Open $o) | Should -BeLike '*3 messages erased for good, 1 message gone without an answer of the server to the erasing, whether 1 message was erased is not known, 1 erased message not read again, 1 erased message seen again, 1 message purged, put back or gone before the erasing, 1 message not erased, 1 message not started to be erased, copies of 1 message stay for an administrator, of 1 message users can recover one*'
        foreach ($s in $script:EraseDone) { Get-CloseReason -State $s | Should -BeLike '*finished already*' }
        Get-CloseReason -State 'Partly erased' | Should -BeNullOrEmpty
    }

    It 'the table: those to look at first, and what is left of each' {
        $o = { param($No, $Outcome, $Code, $Place) New-EraseOutcome -No $No -Outcome $Outcome -Code $Code -Place $Place }
        $p = { param($Kept = 0, $Twin = 0) [PSCustomObject]@{ Error = ''; Kept = $Kept; Twin = $Twin } }
        $c = New-EraseControl -Chosen @{ 1 = 'OK'; 2 = 'OK'; 3 = 'OK'; 4 = 'OK'; 5 = 'OK' } -Outcome @{ 1 = (& $o 1 'OK' '' (& $p)); 2 = (& $o 2 'OK' '' (& $p 1)); 3 = (& $o 3 'OK' '' (& $p 0 1)); 4 = (& $o 4 'FAILED' 'Several' (& $p)) }
        $c.Rows = @(1..6 | ForEach-Object { [PSCustomObject]@{ no = $_; mailbox = 'a@x.test'; folder = '\Inbox'; archive = $false } })
        $r = Get-EraseRow -Control $c
        $r.Total | Should -Be 5
        (@($r.Rows | Sort-Object No | ForEach-Object { "$($_.No) $($_.Outcome): $($_.Left)" }) -join '|') | Should -Be '1 erased: nothing found|2 erased: administrator only|3 erased: users reach one from before|4 not erased: users reach it|5 not started: not read'
        (@($r.Rows)[-1]).No | Should -BeIn 1, 5
    }
}

Describe 'What the journal tells of an erasing' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'damage: <Name>' -TestCases @(
        @{ Name = 'an erasing nobody confirmed'; Do = { & $script:Write 'Erase' 'OK' } }
        @{ Name = 'a message nobody has chosen'; Do = { & $script:Pick -No 2; & $script:Write 'Erase' 'OK' 1 } }
        @{ Name = 'an outcome of another version'; Do = { & $script:Pick -No 1; & $script:Write 'Erase' 'BURNT' } }
        @{ Name = 'a run that is not the next one'; Do = { $script:Case.Run += 3; & $script:Pick -No 1 } }
        @{ Name = 'a deletion after it'; Do = { & $script:Pick -No 1; & $script:Write 'Delete' 'OK' 2 } }
        @{ Name = 'one that was put back'; Do = { & $script:Confirm -No 1; & $script:Write 'Restore' 'OK' 1; & $script:Pick -No 1 } }
        @{ Name = 'a restore of what was erased'; Do = { & $script:Pick -No 1; & $script:Write 'Erase' 'OK' 1; & $script:Confirm -No 1 } }
    ) {
        & $Do
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -Not -BeNullOrEmpty
    }

    It 'the list of the next start has the state of the page' {
        & $script:Erase
        $v = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path) -Check
        "$($v.State)|$($v.Text)|$($v.Level)" | Should -Be 'Erased, copies stay|Erased for good: 3 of 3. Copies of 1 stay for an administrator|'
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path 'copies-001.jsonl'), ' ')
        $v = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path) -Check
        "$($v.State)|$($v.Level)|$($v.Open)" | Should -Be 'Not proven|Warning|True'
    }

    It 'part of them put back, the rest erased, in either order' {
        & $script:Restore -No 1
        & $script:Erase -No 2, 3
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        "$($story.Damage)|$($story.Turn)|$($story.Restore.Outcome[1].outcome) $($story.Erase.Outcome[2].outcome)" | Should -Be '|Erase|OK OK'
        (& $script:StateWipe ).Text | Should -BeLike '*1 message is in the mailboxes again*'
        & $script:Again
        & $script:Erase -No 2
        & $script:Restore -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        "$($story.Damage)|$($story.Turn)" | Should -Be '|Restore'
        & $script:Lies | Should -Be 'a:i1-r-m@F1 c:i3-r@R1'
    }

    It 'Restore does not offer what was erased, and names the copy' {
        & $script:Erase -No 1
        $items = @((Read-IncidentFile -Path $script:Case.Path -Kind 'plan' -Sha256 $script:Case.Sha).Rows | Where-Object { $_.t -ceq 'item' })
        @(Get-RestoreChoice -Item $items -Deleted $script:Case.Control.Outcome -Erased $script:Case.Wipe.Outcome).No -join ' ' | Should -Be '2 3'
        @(Get-EraseChoice -Item $items -Deleted $script:Case.Control.Outcome -Erased $script:Case.Wipe.Outcome).No -join ' ' | Should -Be '2 3'
        $row = (Test-Restore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 2 -Erased 1).Rows | Where-Object Name -EQ 'Erased for good'
        $row.Text | Should -BeLike '1 message was erased and cannot be restored. Its copy is in quar@x.test, folder INC-*'
        & $script:Confirm -No 2
        $null = Get-IncidentStory -Path $script:Case.Incident.Path
    }

    It 'the report has the numbers and each outcome' {
        & $script:Erase
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        ($r.Messages | ForEach-Object { "$($_.Erased)/$($_.LeftAfterErasing)" }) -join '|' | Should -Be 'erased for good/administrator only|erased for good/nothing found|erased for good/nothing found'
    }

    It 'Check again does not call an erased message lost' {
        & $script:Erase
        $c = $script:Case.Wipe.Outcome.Clone()
        $c[2] = New-EraseOutcome -No 2 -Outcome OK -Code $script:EraseNotSaid
        @((Get-ErasedNumber -Outcome $c).Keys | Sort-Object) -join ' ' | Should -Be '1 3' -Because 'what the server did not confirm may be gone for another reason'
    }
}

Describe 'What the operator is asked before an erasing' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewEraseCase; $script:Test1 = { param([hashtable]$With = @{}) $w = @{ No = 1, 2, 3 }; foreach ($k in $With.Keys) { $w[$k] = $With[$k] }; Test-Erase -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -Hours 4 @w } }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'says what goes, what stays and where the only copy is' {
        $script:Boxes['b@x.test'] = @{ SingleItemRecoveryEnabled = $true }
        $a = & $script:Test1
        "$($a.Ok) $($a.Messages) $($a.Mailboxes)" | Should -Be 'True 3 3'
        $by = @{}; foreach ($x in $a.Rows) { $by[$x.Name] = $x.Text }
        $by['Cannot be undone'] | Should -BeLike 'Restore is not possible*'
        $by['The only copy'] | Should -BeLike 'is then in quar@x.test, folder INC-*'
        $by['A copy stays'] | Should -BeLike 'in 2 mailboxes: 1 on hold, 1 with single item recovery*'
        $by['Without a hold'] | Should -BeLike '1 mailbox*'
        $by['Last check'] | Should -BeLike 'all 3 mailboxes read*'
        "$($a.Fact.hold)|$($a.Fact.single)|$($a.Fact.notKnown)" | Should -Be 'a@x.test|b@x.test|'
        & $script:Wipes | Should -Be 0
    }

    It 'names what was only found, what is not erased and what stays recoverable' {
        $null = & $script:OtherDeletion
        $a = & $script:Test1 @{ Found = @(2); Stay = 1; Open = 2 }
        $by = @{}; foreach ($x in $a.Rows) { $by[$x.Name] = $x.Text }
        $by['Not proven'] | Should -BeLike '*1 message of them: only found in Recoverable Items*'
        $by['Not erased'] | Should -BeLike '1 message: INC-*erase it there*'
        $by['Stay recoverable'] | Should -Be '1 deleted message not chosen'
        $by['Not deleted'] | Should -BeLike '2 messages of the plan were not deleted*'
        $a.Ok | Should -BeTrue
    }

    It 'does not start: <Name>' -TestCases @(
        @{ Name = 'the plan was changed'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; Row = 'Plan' }
        @{ Name = 'the last check is gone'; Do = { [System.IO.File]::Delete((Join-Path $script:Case.Incident.Path 'verify-001.jsonl')) }; Row = 'Last check' }
        @{ Name = 'the folder of the copies is gone'; Do = { $script:Quar.Folders.Clear() }; Row = 'Copies' }
        @{ Name = 'Exchange does not answer'; Do = { $script:AskFails = 'no session' }; Row = 'Mailboxes' }
    ) {
        & $Do
        $a = & $script:Test1
        $a.Ok | Should -BeFalse
        ($a.Rows | Where-Object State -EQ 'Stop').Name | Should -Contain $Row
    }
}
