# The deletion: what the client refuses whoever calls it, what is looked at right before, what is
# written before what, what becomes of a lost answer, and that nothing is deleted a second time,
# outside the plan, or without a good copy at that moment

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    # A request to delete, and what differs from the right one
    $script:Ask = {
        param([string]$Mailbox = 'a@x.test', [string[]]$Id = @('i1'), [hashtable]$With = @{}, [scriptblock]$Change)
        $all = @{ DeleteType = 'SoftDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' }
        foreach ($k in $With.Keys) { if ($null -eq $With[$k]) { $all.Remove($k) } else { $all[$k] = $With[$k] } }
        $r = New-EwsRequest -Name 'DeleteItem' -With $all -Mailbox $Mailbox
        $ids = Add-EwsNode $r.Operation 'm:ItemIds'
        foreach ($i in $Id) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $i } }
        if ($Change) { & $Change $r }
        Invoke-EwsRequest -Connection (& $script:Https) -Request $r -Mailbox $Mailbox
    }
    $script:Allow = { param([int[]]$No = @(1, 2, 3)) Register-EwsDeletion -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No $No }
    # A plan file with one message, beside the first one
    $script:OtherPlan = {
        param([hashtable]$Item = @{})
        $i = @{ t = 'item'; no = 1; mailbox = 'a@x.test'; itemId = 'i1'; folder = '\Inbox' }
        foreach ($k in $Item.Keys) { $i[$k] = $Item[$k] }
        $script:Case.Path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 2
        $script:Case.Sha = Write-IncidentFile -Path $script:Case.Path -Kind 'plan' -Fact ([ordered]@{ incident = 'x'; plan = 2; quarantine = 'quar@x.test' }) -Line @((ConvertTo-Json -Compress @{ t = 'mailbox'; address = "$($i.mailbox)" }), (ConvertTo-Json -Compress $i))
    }
}

Describe 'What the client itself refuses' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a message of the checked plan in its mailbox goes, once' {
        & $script:Allow | Should -Be 3
        $null = & $script:Ask
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2@F1 c:i3@F1'
        # The same one again, by whatever caller: only a new run lets it through
        { & $script:Ask } | Should -Throw '*not in the checked plan, or was sent already*'
        & $script:Requests | Should -Be 1
    }

    It 'refused, and nothing is sent: <Name>' -TestCases @(
        @{ Name = 'HardDelete'; With = @{ With = @{ DeleteType = 'HardDelete' } }; Say = '*HardDelete*' }
        @{ Name = 'MoveToDeletedItems'; With = @{ With = @{ DeleteType = 'MoveToDeletedItems' } }; Say = '*MoveToDeletedItems*' }
        @{ Name = 'softdelete in small letters'; With = @{ With = @{ DeleteType = 'softdelete' } }; Say = '*softdelete*' }
        @{ Name = 'no DeleteType'; With = @{ With = @{ DeleteType = $null } }; Say = '*it has to say*' }
        @{ Name = 'cancellations to all'; With = @{ With = @{ SendMeetingCancellations = 'SendToAllAndSaveCopy' } }; Say = '*SendToAllAndSaveCopy*' }
        @{ Name = 'nothing said of cancellations'; With = @{ With = @{ SendMeetingCancellations = $null } }; Say = '*it has to say*' }
        @{ Name = 'nothing said of receipts'; With = @{ With = @{ SuppressReadReceipts = $null } }; Say = '*it has to say*' }
        @{ Name = 'another attribute'; With = @{ With = @{ AffectedTaskOccurrences = 'AllOccurrences' } }; Say = '*AffectedTaskOccurrences*' }
        @{ Name = 'an id that is not in the plan'; With = @{ Id = 'i9' }; Say = '*not in the checked plan*' }
        @{ Name = 'an id that differs in the case of a letter'; With = @{ Id = 'I1' }; Say = '*not in the checked plan*' }
        @{ Name = 'one of the plan and one that is not'; With = @{ Id = 'i1', 'i9' }; Say = '*not in the checked plan*' }
        @{ Name = 'the mailbox of another message'; With = @{ Mailbox = 'b@x.test' }; Say = '*another mailbox than b@x.test*' }
        @{ Name = 'the same message twice'; With = @{ Id = 'i1', 'i1' }; Say = '*names a message twice*' }
        @{ Name = 'no message'; With = @{ Change = { param($r) @(Get-EwsNode $r.Operation 'm:ItemIds')[0].RemoveAll() } }; Say = '*names 0 messages*' }
        @{ Name = 'the quarantine mailbox'; With = @{ Mailbox = 'quar@x.test' }; Say = '*nothing is ever deleted from the quarantine*' }
        @{ Name = 'a whole series'; With = @{ Change = { param($r) $null = Add-EwsNode @(Get-EwsNode $r.Operation 'm:ItemIds')[0] 't:RecurringMasterItemId' @{ OccurrenceId = 'i1' } } }; Say = '*RecurringMasterItemId*' }
        @{ Name = 'a mailbox in the header other than the one named'; With = @{ Change = { param($r) @(Get-EwsNode $r.Document '//t:ConnectingSID/t:SmtpAddress')[0].InnerText = 'b@x.test' } }; Say = '*does not name one mailbox*' }
        @{ Name = 'another way to name the mailbox'; With = @{ Change = { param($r) $null = Add-EwsNode @(Get-EwsNode $r.Document '//t:ConnectingSID')[0] 't:PrimarySmtpAddress' -Text 'b@x.test' } }; Say = '*does not name one mailbox*' }
    ) {
        $null = & $script:Allow
        { & $script:Ask @With } | Should -Throw $Say
        & $script:Requests | Should -Be 0
        # What was refused may still go in the right form
        $script:EwsMayDelete.Count | Should -Be 3
    }

    It 'more than 100 messages in one request' {
        foreach ($n in 1..101) { $script:EwsMayDelete["x$n"] = 'a@x.test' }
        { & $script:Ask -Id @(1..101 | ForEach-Object { "x$_" }) } | Should -Throw '*names 101 messages*'
        $null = & $script:Ask -Id @(1..100 | ForEach-Object { "x$_" })
        & $script:Requests | Should -Be 1
    }

    It 'without a plan nothing at all' { { & $script:Ask } | Should -Throw '*not in the checked plan*'; & $script:Requests | Should -Be 0 }

    It 'the quarantine by the settings of that moment: <Name>' -TestCases @(
        @{ Name = 'it is this mailbox now'; Set = 'a@x.test'; Say = '*nothing is ever deleted from the quarantine*' }
        @{ Name = 'none is set'; Set = ''; Say = '*one has to be set*' }
    ) {
        $null = & $script:Allow
        Save-AppSettings @{ QuarantineMailbox = $Set }
        { & $script:Ask } | Should -Throw $Say
        & $script:Requests | Should -Be 0
    }

    It 'settings that cannot be read allow nothing' {
        $null = & $script:Allow
        Mock Get-AppSettings { $script:SettingsUnread = 'in use'; @{ QuarantineMailbox = 'quar@x.test' } }
        try { { & $script:Ask } | Should -Throw '*settings cannot be read*'; { & $script:Allow } | Should -Throw '*settings cannot be read*' } finally { $script:SettingsUnread = '' }
        & $script:Requests | Should -Be 0
    }

    It 'only the messages this run is about' {
        & $script:Allow @(2) | Should -Be 1
        { & $script:Ask } | Should -Throw '*not in the checked plan*'
        & $script:Allow @(1) | Should -Be 1
        { & $script:Ask -Mailbox 'b@x.test' -Id 'i2' } | Should -Throw '*not in the checked plan*'
    }

    It 'a plan the client does not take: <Name>' -TestCases @(
        @{ Name = 'the file was changed'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; Say = '*SHA-256*' }
        @{ Name = 'another hash'; Do = { $script:Case.Sha = 'F' * 64 }; Say = '*SHA-256*' }
        @{ Name = 'another quarantine is set'; Do = { Save-AppSettings @{ QuarantineMailbox = 'other@x.test' } }; Say = '*other@x.test*' }
        @{ Name = 'a message in the quarantine'; Do = { & $script:OtherPlan @{ mailbox = 'quar@x.test' } }; Say = '*the quarantine is one of its mailboxes*' }
        @{ Name = 'a message without an id'; Do = { & $script:OtherPlan @{ itemId = '' } }; Say = '*has no id*' }
        @{ Name = 'a mailbox that was a quarantine in this incident'; Do = { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ plan = 1; run = 9; quarantine = 'A@x.test' } }; Say = '*that was the quarantine of an incident before*' }
        @{ Name = 'a mailbox that was a quarantine in another incident'; Do = { $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'a@x.test' }; Close-Incident -Incident $o }; Say = '*that was the quarantine of an incident before*' }
        @{ Name = 'another incident whose journal cannot be read'; Do = { $d = Join-Path (Get-IncidentRoot) 'INC-2026-0998'; $null = [System.IO.Directory]::CreateDirectory($d); [System.IO.File]::WriteAllText((Join-Path $d 'plan-001.jsonl'), 'x') }; Say = '*INC-2026-0998*' }
        @{ Name = 'a folder of copies in a usual mailbox'; Do = { & $script:OtherPlan @{ folder = '\Old\INC-2026-0004 plan 001 0123456789AB\00001 x' } }; Say = '*folder of quarantine copies*' }
    ) {
        $null = & $script:Allow
        & $Do
        { & $script:Allow } | Should -Throw $Say
        # What was allowed before is not any more either
        $script:EwsMayDelete.Count | Should -Be 0
    }

    It 'a text cannot make a mailbox a former quarantine, and an incident that never began does not count' {
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CLOSED -With @{ reason = '"quarantine":"b@x.test"' }
        $null = [System.IO.Directory]::CreateDirectory((Join-Path (Get-IncidentRoot) 'INC-2026-0999'))
        @((Get-FormerQuarantine -Root (Get-IncidentRoot)).GetEnumerator()) -join ',' | Should -Be 'quar@x.test'
    }

    It 'a busy server, a lost answer: it is sent once: <What>' -TestCases @(@{ What = 'fault:ErrorServerBusy' }, @{ What = 'lost' }, @{ What = 'silent' }) {
        $null = & $script:Allow
        $script:What = $What
        $script:Hook.DeleteItem = { $script:What }
        { & $script:Ask } | Should -Throw
        & $script:Requests | Should -Be 1
    }
}

Describe 'Before a message is deleted' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes } }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the messages of the plan go to Recoverable Items, and their neighbours stay' {
        & $script:NewDeleteCase -More @(@('a@x.test', 'n1', @{ Mid = '<b@x.test>'; Key = 'Tg==' }), @('a@x.test', 'n2', @{ Key = 'T2==' }), @('b@x.test', 'n3', @{ Mid = '<xa@x.test>'; Key = 'T3==' }), @('d@x.test', 'n4'))
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r@R1 c:i3-r@R1 a:n1@F1 a:n2@F1 b:n3@F1 d:n4@F1'
        $script:Deleted -join ',' | Should -Be 'a i1,b i2,c i3'
        & $script:Said | Should -Be 'CONFIRMED Delete, INTENT Delete 1, RESULT Delete 1=OK, INTENT Delete 2, RESULT Delete 2=OK, INTENT Delete 3, RESULT Delete 3=OK'
        # Every copy was read again right before, and its message after that
        ($script:Calls | Where-Object { $_ -match '^(GetItem|DeleteItem)' } | Select-Object -First 3) -join ',' | Should -Be 'GetItem quar,GetItem a,DeleteItem a'
        $script:EwsMayDelete.Count | Should -Be 0
    }

    It 'two messages of one mailbox go in one request, also when their ids differ in case only' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'I1'), @('b@x.test', 'i2'))
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        & $script:Requests | Should -Be 2
    }

    It 'the copy is not good at that moment: <Name>' -TestCases @(
        @{ Name = 'gone'; Do = { param($q) $script:Quar.Items.Remove($q) }; Fate = 'FAILED:CopyGone'; Say = 'its copy is not in the quarantine any more*' }
        @{ Name = 'another content'; Do = { param($q) $q.Mime = 'x' }; Fate = 'FAILED:CopyChanged'; Say = '*not good any more, so it was not deleted*' }
        @{ Name = 'another message in its place'; Do = { param($q) $q.Mid = '<b@x.test>' }; Fate = 'FAILED:CopyChanged'; Say = '*MessageId*' }
        @{ Name = 'another search key'; Do = { param($q) $q.Key = 'WA==' }; Fate = 'FAILED:CopyChanged'; Say = '*not good any more*' }
        @{ Name = 'moved to the folder of another message'; Do = { param($q) $q.Folder = ($script:Quar.Items | Where-Object Id -ceq $script:Case.Copies[2].copyId).Folder }; Fate = 'FAILED:CopyChanged'; Say = '*does not lie in the folder of its message*' }
        @{ Name = 'its folder is gone'; Do = { param($q) $script:Quar.Folders.Remove($q.Folder) }; Fate = 'FAILED:CopyGone'; Say = 'the folder of its copy is not in the quarantine*' }
        @{ Name = 'the list names the message itself'; Do = { $script:Case.Copies[1].copyId = 'i1' }; Fate = 'FAILED:OtherCopy'; Say = '*not one of this message*' }
        @{ Name = 'the list has another search key than the plan'; Do = { $script:Case.Copies[1].searchKey = 'WA==' }; Fate = 'FAILED:OtherCopy'; Say = '*not one of this message*' }
    ) {
        & $script:NewDeleteCase
        & $Do ($script:Quar.Items | Where-Object Id -ceq $script:Case.Copies[1].copyId)
        & $script:Delete
        & $script:Fate | Should -Be "$Fate OK OK"
        & $script:Why | Should -BeLike $Say
        & $script:Lies | Should -Be 'a:i1@F1 b:i2-r@R1 c:i3-r@R1'
        & $script:Said | Should -BeLike 'CONFIRMED Delete, INTENT Check 1, RESULT Check 1=FAILED, INTENT Delete 2,*'
    }

    It 'the message is not the one that was copied: <Name>' -TestCases @(
        @{ Name = 'moved to another folder'; Do = { $script:Mail[0].Folder = 'F2' }; Fate = 'MOVED OR GONE:Moved'; Say = 'it lies in another folder than in the plan' }
        @{ Name = 'moved, with another id'; Do = { $script:Mail[0].Folder = 'F2'; $script:Mail[0].Id = 'i7' }; Fate = 'MOVED OR GONE:ErrorItemNotFound'; Say = '*moved or deleted*' }
        @{ Name = 'gone'; Do = { $script:Mail.RemoveAt(0) }; Fate = 'MOVED OR GONE:ErrorItemNotFound'; Say = '*moved or deleted*' }
        @{ Name = 'its folder was deleted with it'; Do = { $script:Places.F1.Root = 'recoverableitemsroot' }; Fate = 'MOVED OR GONE:InRecoverable'; Say = '*in Recoverable Items now' }
        @{ Name = 'another content'; Do = { $script:Mail[0].Mime = 'changed'; $script:Mail[0].Change = 'new' }; Fate = 'FAILED:Changed'; Say = 'it was changed after it was copied*' }
        @{ Name = 'another MessageId'; Do = { $script:Mail[0].Mid = '<b@x.test>' }; Fate = 'FAILED:OtherMessage'; Say = '*another message than the one that was copied*' }
        @{ Name = 'another search key'; Do = { $script:Mail[0].Key = 'WA==' }; Fate = 'FAILED:OtherMessage'; Say = '*another message than the one that was copied*' }
        @{ Name = 'another class'; Do = { $script:Mail[0].Class = 'IPM.Note.X' }; Fate = 'FAILED:OtherMessage'; Say = '*another message than the one that was copied*' }
    ) {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('b@x.test', 'i2', @{ Folder = 'F2' }))
        & $Do
        & $script:Delete
        & $script:Fate | Should -Be "$Fate OK"
        & $script:Why | Should -BeLike $Say
        $script:Deleted -join ',' | Should -Be 'b i2'
    }

    It 'marked as read since: its content is compared, and it goes' {
        & $script:NewDeleteCase
        $script:Mail[0].Change = 'read'
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        # The content of the first one only
        @($script:Calls | Where-Object { $_ -ceq 'GetItem a' }).Count | Should -Be 2
        @($script:Calls | Where-Object { $_ -ceq 'GetItem b' }).Count | Should -Be 1
    }

    It 'a copy of an earlier version, without the ChangeKey: the content is compared' {
        & $script:NewDeleteCase
        $script:Case.Copies[1].changeKey | Should -Be 'CK-i1'
        $script:Case.Copies[1].changeKey = ''
        $script:Mail[0].Mime = 'changed'
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:Changed OK OK'
    }

    It 'a message without a proven copy is never touched' {
        & $script:NewDeleteCase -NoCopy 'i2'
        & $script:Delete
        & $script:Fate | Should -Be 'OK - OK'
        "$($script:Case.Control.Total) $($script:Case.Control.Ok) $($script:Case.Control.Without.Keys)" | Should -Be '2 2 2'
        $script:Deleted -join ',' | Should -Be 'a i1,c i3'
    }

    It 'nothing at all is deleted: <Name>' -TestCases @(
        @{ Name = 'another number was confirmed'; Do = {}; With = @{ Messages = 2 }; Say = '3 messages are to be deleted, and 2 were confirmed' }
        @{ Name = 'the file of the plan was changed'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; With = @{}; Say = '*SHA-256*' }
        @{ Name = 'another quarantine'; Do = {}; With = @{ With = @{ Quarantine = 'other@x.test' } }; Say = '*names the quarantine quar@x.test, not other@x.test' }
        @{ Name = 'the folder of the plan is gone'; Do = { $script:Quar.Folders.Clear() }; With = @{}; Say = '*no message has a copy, so none is deleted' }
        @{ Name = 'the journal cannot be written'; Do = { Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -ceq 'INTENT' } }; With = @{}; Say = 'disk full' }
    ) {
        & $script:NewDeleteCase
        . $Do
        { & $script:Delete @With } | Should -Throw $Say
        & $script:Requests | Should -Be 0
        $script:EwsMayDelete.Count | Should -Be 0
    }

    It 'a batch has at most 100 messages, and fewer when they are large' {
        & $script:NewDeleteCase -Of @(1..101 | ForEach-Object { , @('a@x.test', "i$_") })
        & $script:Delete
        @(& $script:Entries | Where-Object { $_.type -ceq 'INTENT' -and $_.action -ceq 'Delete' } | ForEach-Object { @($_.items).Count }) -join ',' | Should -Be '100,1'
        Close-Incident -Incident $script:Case.Incident
        $script:Large = [math]::Floor($script:CopyUsualSize * 0.6)
        & $script:NewDeleteCase -Of @(1..3 | ForEach-Object { , @('a@x.test', "i$_", @{ Size = $script:Large }) })
        & $script:Delete
        & $script:Requests | Should -Be 3
    }

    It 'a batch is sent when the first proof in it gets old' {
        & $script:NewDeleteCase -Of @(1..3 | ForEach-Object { , @('a@x.test', "i$_") })
        $script:DeleteFlushSec = 0
        try { & $script:Delete } finally { $script:DeleteFlushSec = 30 }
        & $script:Requests | Should -Be 3
        & $script:Fate | Should -Be 'OK OK OK'
    }

    It 'a proof that is too old does not count' {
        & $script:NewDeleteCase
        $script:DeleteStaleSec = -1
        try { & $script:Delete } finally { $script:DeleteStaleSec = 120 }
        & $script:Requests | Should -Be 0
        & $script:Fate | Should -Be 'NOT STARTED:TooSlow NOT STARTED:TooSlow NOT STARTED:TooSlow'
    }

    It 'a message in the archive is looked at there' {
        & $script:NewDeleteCase -Of @(, @('b@x.test', 'i1', @{ Folder = 'A1' }))
        & $script:Delete
        & $script:Fate | Should -Be 'OK'
        & $script:Lies | Should -Be 'b:i1-r@AR'
    }
}

Describe 'When the server does not simply say yes' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a lost answer: the batch is unknown and no other one is begun: <Name>' -TestCases @(
        @{ Name = 'it was carried out'; What = 'lost'; First = 'OK - -'; Second = 'OK - -'; Lies = 'a:i1-r@R1 b:i2@F1 c:i3@F1' }
        @{ Name = 'it was not'; What = 'silent'; First = 'UNKNOWN:StillThere - -'; Second = 'NOT STARTED:StillThere - -'; Lies = 'a:i1@F1 b:i2@F1 c:i3@F1' }
    ) {
        $script:What = $What
        $script:Hook.DeleteItem = { $script:What }
        & $script:Delete
        & $script:Fate | Should -BeLike 'UNKNOWN:* - -'
        $script:Case.Control.Lost | Should -BeLike 'the answer to the deletion was lost*'
        & $script:Requests | Should -Be 1
        & $script:Said | Should -BeLike '*RESULT Delete 1=UNKNOWN, STOPPED'
        Get-DeleteUnlooked -Control $script:Case.Control | Should -Be 1
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be $First
        # Not before five minutes are over
        & $script:Delete -Check
        & $script:Fate | Should -Be $First
        Get-DeleteUnlooked -Control $script:Case.Control | Should -Be 0
        if ($What -eq 'silent') { $script:Case.Control.Outcome[1].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301)) }
        & $script:Delete -Check
        & $script:Fate | Should -Be $Second
        & $script:Lies | Should -Be $Lies
        # Looking deletes nothing
        & $script:Requests | Should -Be 1
        # Continue takes what is left, and nothing twice
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r@R1 c:i3-r@R1'
    }

    It 'fewer answers than asked: which one is missing is not known, so all of them are' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('b@x.test', 'i3'))
        $script:Hook.DeleteItem = { 'few' }
        & $script:Delete
        & $script:Fate | Should -Be 'UNKNOWN:Partial UNKNOWN:Partial -'
        $script:Case.Control.Lost | Should -BeLike 'the server answered for 1 of 2 messages*'
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK OK -'
    }

    It 'an error among the answers: each message is looked for, whatever the order of the answers' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Key = 'QQ==' }), @('a@x.test', 'i2', @{ Key = 'Qg==' }), @('b@x.test', 'i3'))
        # The first is refused, and the answers come the other way round
        Mock Send-Deletion { $script:Mail[1].Id = 'i2-r'; $script:Mail[1].Folder = 'R1'; [PSCustomObject]@{ Code = 'NoError'; Text = '' }; [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'no right' } } -ParameterFilter { $Mailbox -like 'a*' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK OK'
        & $script:Why 1 | Should -Be 'the server did not delete it: no right'
    }

    It 'a refusal in one mailbox: the others go on: <Name>' -TestCases @(@{ Name = 'each message'; What = 'ErrorAccessDenied' }, @{ Name = 'the request'; What = 'fault:ErrorImpersonateUserDenied' }) {
        $script:What = $What
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { $script:What } }
        & $script:Delete
        & $script:Fate | Should -Be "FAILED:$($What -replace '^fault:') OK OK"
        $script:Case.Control.Lost | Should -BeNullOrEmpty
    }

    It 'the server may still be working on it: unknown, and the next look counts from now' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'ErrorTimeoutExpired' } }
        & $script:Delete
        & $script:Fate | Should -Be 'UNKNOWN:ErrorTimeoutExpired OK OK'
        $script:Case.Control.Outcome[1].at | Should -Not -BeNullOrEmpty
    }

    It 'a busy server that takes no request: nothing is sent again, each message is looked for' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'fault:ErrorServerBusy' } }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:ErrorServerBusy OK OK'
        & $script:Requests | Should -Be 3
        & $script:Lies | Should -Be 'a:i1@F1 b:i2-r@R1 c:i3-r@R1'
    }

    It 'three mailboxes in a row without an answer stop it, two do not' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @('a', 'b', 'c', 'd', 'e' | ForEach-Object { , @("$_@x.test", "i$_") })
        $script:Silent = 'a@x.test', 'b@x.test', 'c@x.test'
        $script:Hook.FindFolder = { param($Who) if ($Who -in $script:Silent) { 'silent' } }
        & $script:Delete
        & $script:Fate | Should -Be 'NOT STARTED:TimedOut NOT STARTED:TimedOut NOT STARTED:TimedOut - -'
        $script:Case.Control.Lost | Should -BeLike '*three mailboxes in a row*'
        $script:Silent = 'a@x.test', 'b@x.test'
        & $script:Delete
        & $script:Fate | Should -Be 'NOT STARTED:TimedOut NOT STARTED:TimedOut OK OK OK'
        $script:Case.Control.Lost | Should -BeNullOrEmpty
    }

    It 'a quarantine that does not answer stops it at once' {
        # The folders of the copies are read, then it is silent
        $script:Hook.GetItem = { param($Who) if ($Who -like 'quar*') { $script:Hook.FindFolder = { param($Who) if ($Who -like 'quar*') { 'silent' } }; $script:Hook.GetFolder = $script:Hook.FindFolder; 'silent' } }
        & $script:Delete
        & $script:Fate | Should -Be 'NOT STARTED:TimedOut - -'
        $script:Case.Control.Lost | Should -BeLike 'the quarantine did not answer*'
        & $script:Requests | Should -Be 0
    }

    It 'Stop: the batch at hand is finished, no other one begins' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { $script:Case.Control.Reason = 'stopped by the operator'; $script:Case.Control.Stop = $true }; '' }
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK -'
        & $script:Said | Should -BeLike '*RESULT Delete 2=OK, STOPPED'
        $e = @(& $script:Entries)[-1]
        "$($e.reason) $($e.counts.ok) $($e.counts.notStarted)" | Should -Be 'stopped by the operator 2 1'
    }

    It 'Stop between the proof and the request: nothing is sent' {
        $script:Hook.GetItem = { param($Who) if ($Who -like 'a*') { $script:Case.Control.Stop = $true }; '' }
        & $script:Delete
        & $script:Requests | Should -Be 0
        & $script:Said | Should -Be 'CONFIRMED Delete, STOPPED'
    }

    It 'the outcome cannot be written: it is unknown, here and after a restart, and it stops' {
        Mock Add-IncidentEntry { throw 'disk full' } -ParameterFilter { $Type -ceq 'RESULT' }
        { & $script:Delete } | Should -Throw 'disk full'
        & $script:Fate | Should -Be 'UNKNOWN:NotWritten - -'
        & $script:Requests | Should -Be 1
        $null = & $script:Reopen
        & $script:Fate | Should -Be 'UNKNOWN:NoOutcome - -'
    }
}

Describe 'Where a message is now' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes } }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It '<Name>' -TestCases @(
        @{ Name = 'in Recoverable Items and in no folder: deleted'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1' }; Fate = 'OK' }
        @{ Name = 'moved by its owner'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'F2' }; Fate = 'MOVED OR GONE:Moved' }
        @{ Name = 'in Recoverable Items and in a folder too'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1'; & $script:AddMail 'a@x.test' 'y' @{ Folder = 'F2' } }; Fate = 'MOVED OR GONE:Moved' }
        @{ Name = 'nowhere'; Do = { $script:Mail.RemoveAt(0) }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'only a version of it is there'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'RV' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'another message with the same MessageId is there'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1'; $script:Mail[0].Key = 'WA==' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'one that lay there before the plan does not count'; Skip = '{"t":"skipped","skip":"in Recoverable Items","mailbox":"a@x.test","itemId":"old","searchKey":"U0s=","messageId":"<a@x.test>"}'; Do = { $script:Mail[0].Id = 'old'; $script:Mail[0].Folder = 'R1' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'the mailbox cannot be read'; Do = { $script:Mail.RemoveAt(0); $script:Hook.FindItem = { 'ErrorAccessDenied' } }; Fate = 'UNKNOWN:NoAnswer' }
    ) {
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1')) -Skip $(if ($Skip) { $Skip } else { @() })
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Delete
        $script:Case.Control.Outcome[1].code = 'NoAnswer'
        $script:Hook.Clear()
        & $Do
        & $script:Delete -Check
        & $script:Fate | Should -Be $Fate
    }

    It 'the same message twice: each one in Recoverable Items stands for one' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Delete
        $script:Hook.Clear()
        $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1'; $script:Mail.RemoveAt(1)
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK MOVED OR GONE:Nowhere'
    }

    It 'the other one of the same messages is still at its place: it is not taken for a moved one' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Hook.DeleteItem = { 'odd:ErrorAccessDenied' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK'
    }

    It 'a calendar entry is found by its meeting' {
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }))
        $script:Hook.DeleteItem = { 'lost' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK'
    }

    It 'without a MessageId nothing is claimed' {
        & $script:NewDeleteCase
        $item = [PSCustomObject]@{ no = 1; itemId = 'gone'; messageId = ''; searchKey = 'U0s='; type = 'Meeting'; meetingKey = '' }
        $p = Find-PlannedItem -Run @{ Connection = (& $script:Https) } -Mailbox 'a@x.test' -Item @($item)
        "$($p[1].Place) $($p[1].Text)" | Should -BeLike 'Unread *without a MessageId it cannot be looked for'
    }

    It 'deleted by somebody else, without an intent of this incident: not counted as deleted' {
        $p = [PSCustomObject]@{ Place = 'Recoverable'; Text = ''; Kind = '' }
        (Get-PlaceOutcome -No 1 -Place $p).outcome | Should -Be 'MOVED OR GONE'
        (Get-PlaceOutcome -No 1 -Place $p -Former ([PSCustomObject]@{ intent = $true })).outcome | Should -Be 'OK'
    }
}

Describe 'The program was killed' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It '<Name>: unknown, found by a look, and Continue deletes the rest only' -TestCases @(
        @{ Name = 'after the server has carried it out'; Carried = $true }
        @{ Name = 'before it was sent'; Carried = $false }
    ) {
        # The journal as it was between the intent and the answer
        $script:Hook.DeleteItem = { 'dead' }
        & $script:Delete
        $script:Hook.Clear()
        if (-not $Carried) { $script:Mail[0].Id = 'i1'; $script:Mail[0].Folder = 'F1'; $script:Mail[0].Change = 'CK-i1'; $script:Deleted.Clear() }
        $story = & $script:Reopen $script:Dead
        & $script:Fate | Should -Be 'UNKNOWN:NoOutcome - -'
        $v = Get-StoryView -Story $story
        "$($v.State)|$($v.Text)|$($v.Level)|$($v.Open)|$($v.Why)|$($story.Damage)" | Should -Be 'Interrupted|Interrupted: 0 deleted, 2 not started, 1 unknown|Warning|True|the program ended while it deleted|'
        & $script:Delete -Check
        if (-not $Carried) {
            & $script:Fate | Should -Be 'UNKNOWN:StillThere - -'
            $script:Case.Control.Outcome[1].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
            & $script:Delete -Check
        }
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r@R1 c:i3-r@R1'
        $script:Deleted -join ',' | Should -Be 'a i1,b i2,c i3'
    }

    It 'the outcomes of a run that ended are the same after a restart' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Delete
        $before = & $script:Fate
        $story = & $script:Reopen
        & $script:Fate | Should -Be $before
        (Get-StoryView -Story $story).Text | Should -Be 'Interrupted: 2 deleted, 0 not started, 0 unknown, 1 failed. The mailboxes were not checked again yet'
    }

    It 'can be looked at only when an entry does not fit: <Name>' -TestCases @(
        @{ Name = 'a deletion nobody has confirmed'; Type = 'INTENT'; With = @{ action = 'Delete'; plan = 1; run = 1; items = @(1) }; Say = '*nobody has confirmed*' }
        @{ Name = 'a run that is not the next'; Type = 'CONFIRMED'; With = @{ action = 'Delete'; plan = 1; run = 5 }; Say = '*run 5*' }
        @{ Name = 'another plan'; Type = 'CONFIRMED'; With = @{ action = 'Delete'; plan = 2; run = 2 }; Say = '*without copies*' }
        @{ Name = 'a message without a copy'; First = $true; Type = 'INTENT'; With = @{ action = 'Delete'; plan = 1; run = 2; items = @(9) }; Say = '*has no proven copy*' }
        @{ Name = 'an unknown outcome'; First = $true; Type = 'RESULT'; With = @{ action = 'Delete'; of = 1; plan = 1; run = 2; items = @(@{ no = 1; outcome = 'DONE' }) }; Say = '*DONE*' }
        @{ Name = 'copies after a deletion'; First = $true; Type = 'CONFIRMED'; With = @{ plan = 1; run = 3; quarantine = 'quar@x.test' }; Say = '*after a deletion of their plan was begun*' }
    ) {
        if ($First) { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ action = 'Delete'; plan = 1; run = 2 } }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Type -With $With
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Damage | Should -BeLike $Say
        (Get-StoryView -Story $story).Level | Should -Be 'Warning'
    }
}

Describe 'What is said before' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Read-PlanMailbox { $h = @{}; foreach ($m in $Mailbox) { $h[$m.Address] = $m.Fact }; $h }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'messages, mailboxes, what stays, hold, how it is undone, and the log of Windows' {
        $a = Test-Deletion -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -No 1, 2 -NoCopy 1 -Copied ([datetime]::UtcNow)
        "$($a.Ok) $($a.Messages) $($a.Mailboxes)" | Should -Be 'True 2 2'
        $by = @{}; foreach ($r in $a.Rows) { $by[$r.Name] = "$($r.State): $($r.Text)" }
        $by['Without a proven copy'] | Should -Be 'Note: 1 message is not deleted and stays in the mailboxes. After this only a new search can take it up'
        $by['On hold'] | Should -Be 'Note: 1 mailbox: the message goes from the mailbox, the hold copy stays'
        $by['Can be undone'] | Should -BeLike 'Ok: The messages go to Recoverable Items and can be brought back in 2 mailboxes as long as Exchange keeps*'
        $by['Copies'] | Should -BeLike 'Ok: in quar@x.test, folder INC-*'
        $by['Age of the search'] | Should -BeLike 'Ok: begun at * 3 min ago'
        $by['Age of the copies'] | Should -BeLike 'Ok: *'
        if ([Environment]::OSVersion.Platform -ne 'Win32NT') { $by['Windows Event Log'] | Should -BeLike 'Note: not written: *' }
        & $script:Requests | Should -Be 0
    }

    It 'cannot be started: <Name>' -TestCases @(
        @{ Name = 'the plan was changed'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; Row = 'Plan' }
        @{ Name = 'the copies are gone'; Do = { $script:Quar.Folders.Clear() }; Row = 'Copies' }
        @{ Name = 'the quarantine does not answer'; Do = { $script:Hook.FindFolder = { 'silent' } }; Row = 'Copies' }
        @{ Name = 'an address belongs to another mailbox now'; Do = { Mock Read-PlanMailbox { throw 'a@x.test is another mailbox now' } }; Row = 'Mailboxes' }
    ) {
        . $Do
        $a = Test-Deletion -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -No 1, 2, 3 -Copied ([datetime]::UtcNow)
        $a.Ok | Should -BeFalse
        @($a.Rows | Where-Object State -eq 'Stop' | ForEach-Object Name) -join ',' | Should -Be $Row
    }

    It 'the age of the search: <Name>' -TestCases @(
        @{ Name = 'young'; Hours = 3; Begun = $false; State = 'Ok'; Say = '*' }
        @{ Name = 'above the limit of the settings'; Hours = 5; Begun = $false; State = 'Note'; Say = '*more than the 4 hours of the settings. It can be deleted*press New search' }
        @{ Name = 'almost seven days'; Hours = 167; Begun = $false; State = 'Note'; Say = '*' }
        @{ Name = 'more than seven days'; Hours = 169; Begun = $false; State = 'Stop'; Say = '*does not begin on a search older than 7 days: press New search' }
        @{ Name = 'more than seven days, but begun already'; Hours = 169; Begun = $true; State = 'Unknown'; Say = '*New mail is not in this plan*' }
        @{ Name = 'the clock was set back'; Hours = -2; Begun = $false; State = 'Stop'; Say = 'not known: the clock*' }
    ) {
        $now = [datetime]::UtcNow
        $fact = [PSCustomObject]@{ searched = (Format-UtcTime $now.AddHours(-$Hours)); made = (Format-UtcTime $now.AddHours(-$Hours).AddMinutes(1)); uptime = 1e9 }
        $r = @(Get-DeletionAge -Fact $fact -Copied $now -Hours 4 -Begun:$Begun -Now $now -Uptime 5)[0]
        $r.State | Should -Be $State
        $r.Text | Should -BeLike $Say
    }

    It 'a clock that was set back after the plan hides no time while the computer runs' {
        $now = [datetime]::UtcNow
        $fact = [PSCustomObject]@{ searched = (Format-UtcTime $now.AddMinutes(-2)); made = (Format-UtcTime $now.AddMinutes(-1)); uptime = 100 }
        @(Get-DeletionAge -Fact $fact -Copied $now -Hours 4 -Now $now -Uptime (100 + 8 * 86400))[0].State | Should -Be 'Stop'
    }

    It 'until when: by the mailbox that keeps it for the shortest time' {
        $t = Get-KeepText -Now ([datetime]'2026-12-25T12:00:00Z') -Fact @([PSCustomObject]@{ Keep = 30 }, [PSCustomObject]@{ Keep = 14 }, [PSCustomObject]@{ Keep = $null })
        $t | Should -BeLike '*2 mailboxes until about 2027-01-08 or later*1 mailbox as long as Exchange keeps*'
    }
}

Describe 'States of a deletion' {
    BeforeAll {
        $script:State = {
            param([hashtable]$Count, [hashtable]$Check, [hashtable]$More = @{})
            $c = @{ total = 11; ok = 0; failed = 0; unknown = 0; gone = 0; notStarted = 0; noCopy = 0 }
            foreach ($k in $Count.Keys) { $c[$k] = $Count[$k] }
            if ($Check) { $More.Verify = @{ scope = 9; read = 9; notRead = 0; leftOut = 0; left = 0; leftIn = 0; similar = 0; copies = 0; removedIn = 9; doubt = $false }; foreach ($k in $Check.Keys) { $More.Verify[$k] = $Check[$k] } }
            $s = Get-DeleteState -Count $c @More
            "$($s.State)|$($s.Text)|$($s.Level)|$(@(if ($s.CanStop) { 'Stop' }; if ($s.CanCheck) { 'Check unknown' }; if ($s.CanContinue) { $s.ContinueText }; if ($s.CanVerify) { $s.VerifyText }; if ($s.CanShowSimilar) { 'Show similar' }) -join ',')"
        }
    }

    It 'Deleting' { & $script:State @{ ok = 5; notStarted = 6 } -More @{ Phase = 'Deleting' } | Should -Be 'Deleting|Deleted 5 of 11|Working|Stop' }
    It 'Deleting, Stop was pressed' { & $script:State @{ ok = 5; notStarted = 6 } -More @{ Phase = 'Deleting'; Stopping = $true } | Should -Be 'Deleting|Stopping after the batch at hand. Deleted 5 of 11|Working|' }
    It 'Check unknown runs' { & $script:State @{ ok = 9; unknown = 2 } -More @{ Phase = 'Looking' } | Should -Be 'Deleting|Looking for 2 messages without a known outcome in the mailboxes|Working|Stop' }
    It 'Interrupted: Continue comes after Check unknown' { & $script:State @{ ok = 4; notStarted = 5; unknown = 2 } -More @{ Unlooked = 2 } | Should -Be 'Interrupted|Interrupted: 4 deleted, 5 not started, 2 unknown|Warning|Check unknown,Check again' }
    It 'Interrupted, looked at' { & $script:State @{ ok = 4; notStarted = 5; unknown = 2 } | Should -Be 'Interrupted|Interrupted: 4 deleted, 5 not started, 2 unknown|Warning|Check unknown,Continue,Check again' }
    It 'Interrupted, all is deleted and nothing was checked: not green' { & $script:State @{ ok = 11 } | Should -Be 'Interrupted|Interrupted: 11 deleted, 0 not started, 0 unknown. The mailboxes were not checked again yet|Warning|Check again' }
    It 'Verifying' { & $script:State @{ ok = 11 } -More @{ Phase = 'Verifying'; Read = 3; Asked = 9 } | Should -Be 'Verifying|Checking again: 3 of 9 mailboxes|Working|Stop' }
    It 'Not finished' { & $script:State @{ ok = 10; failed = 1 } @{ left = 1; leftIn = 1 } | Should -Be 'Not finished|Not finished: 1 message is left in 1 mailbox|Error|Retry failed,Check again' }
    It 'Not finished, new mail came: there is nothing to retry' { & $script:State @{ ok = 11 } @{ left = 2; leftIn = 1; fresh = 2; notRead = 1 } | Should -Be 'Not finished|Not finished: 2 messages are left in 1 mailbox, 1 could not be checked|Error|Check again' }
    It 'Not proven, a mailbox was not read' { & $script:State @{ ok = 11 } @{ read = 8; notRead = 1 } | Should -Be 'Not proven|0 left in 8 mailboxes, 1 could not be checked|Warning|Retry unchecked' }
    It 'Not proven, an outcome is not known' { & $script:State @{ ok = 10; unknown = 1 } @{} | Should -Be 'Not proven|0 left in 9 mailboxes, what became of 1 message is not known|Warning|Check unknown,Check again' }
    It 'Not proven, the list of the mailboxes may not be complete' { & $script:State @{ ok = 11 } @{ doubt = $true } | Should -Be 'Not proven|0 left in 9 mailboxes. The list of the mailboxes may not be complete|Warning|Check again' }
    It 'Done, similar left' { & $script:State @{ ok = 11 } @{ similar = 1; leftOut = 1 } | Should -Be 'Done, similar left|0 left. 1 message with a similar MessageId was not touched|Warning|Check again,Show similar' }
    It 'Done, copies left' { & $script:State @{ ok = 11 } @{ copies = 2 } | Should -Be 'Done, copies left|0 left. 2 messages in folders of quarantine copies were not touched||Check again' }
    It 'Done, partial scope' { & $script:State @{ ok = 11 } @{ leftOut = 1 } | Should -Be 'Done, partial scope|0 left in the checked mailboxes. 1 mailbox was left out by the operator||Check again' }
    It 'Done: the only green one' { & $script:State @{ ok = 11 } @{} | Should -Be 'Done|Removed: 11 messages from 9 mailboxes, 0 left|Ok|Check again' }
    It 'Not known: a damaged journal' { & $script:State @{ ok = 11 } @{} @{ Damage = 'x' } | Should -BeLike 'Not known|Not known what happened*|Warning|' }
    It 'Copy incomplete offers the other ones, Copied all of them' {
        $c = @{ total = 11; ok = 9; failed = 2; unknown = 0; gone = 0; notStarted = 0; bad = 0 }
        $s = Get-CopyState -Count $c -Ended -InFolder 9 -InList 9; "$($s.CanDelete) $($s.DeleteText)" | Should -Be 'True Delete the other 9...'
        $c.ok = 11; $c.failed = 0
        $s = Get-CopyState -Count $c -Ended -InFolder 11 -InList 11; "$($s.CanDelete) $($s.DeleteText)" | Should -Be 'True Delete 11 messages...'
        $c.ok = 0; $c.gone = 11
        (Get-CopyState -Count $c -Ended -InFolder 0 -InList 0).CanDelete | Should -BeFalse
        $c.ok = 9; $c.gone = 0; $c.unknown = 2
        (Get-CopyState -Count $c -Ended).CanDelete | Should -BeFalse
    }

    It 'the details say what is on hold, that it can be recovered, and where the messages are' {
        $v = @{ fresh = 1; moved = 0; heldBack = 0; leftOut = 2; similar = 0; copies = 0; onHold = 3; holdNotKnown = 1 }
        $t = @(Get-DeleteDetail -Count @{ ok = 11; gone = 1; noCopy = 2 } -Verify $v -Quarantine 'quar@x.test' -Folder 'INC-1') -join "`n"
        $t | Should -Match '2 messages have no proven copy and were not deleted'
        $t | Should -Match '1 message is new: it is not in the plan. Search again for a new plan'
        $t | Should -Match '2 mailboxes left out by the operator, not checked'
        $t | Should -Match 'Removed from the mailbox, the hold copy stays: 3 mailboxes'
        $t | Should -Match 'Whether a hold copy stays is not known: 1 mailbox'
        $t | Should -Match 'Users can still recover the message from Recoverable Items'
        $t | Should -Match 'Restore is not in this version. The messages are in Recoverable Items of their mailboxes, the copies in quar@x.test, folder INC-1'
        @(Get-DeleteDetail -Count @{ ok = 0; gone = 1; noCopy = 0 } -Verify $v -Quarantine 'q' -Folder 'f') -join "`n" | Should -Not -Match 'Removed|recover'
    }
}
