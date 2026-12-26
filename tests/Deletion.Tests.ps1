# The deletion: what the client refuses whoever calls it, what is looked at right before, what is
# written before what, what becomes of a lost answer, and that nothing is deleted a second time,
# outside the plan, or without a good copy at that moment

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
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
    # Another incident whose quarantine this mailbox was
    $script:Was = { param($Address) $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = $Address }; Close-Incident -Incident $o }
    # A plan file with one message, beside the first one
    $script:OtherPlan = {
        param([hashtable]$Item = @{}, [switch]$Twice)
        $i = @{ t = 'item'; no = 1; mailbox = 'a@x.test'; itemId = 'i1'; folder = '\Inbox' }
        foreach ($k in $Item.Keys) { $i[$k] = $Item[$k] }
        $script:Case.Path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 2
        $script:Case.Sha = Write-IncidentFile -Path $script:Case.Path -Kind 'plan' -Fact ([ordered]@{ incident = 'x'; plan = 2; quarantine = 'quar@x.test'; forDeletion = 1 }) -Line @((ConvertTo-Json -Compress @{ t = 'mailbox'; address = "$($i.mailbox)"; guid = "g-$($i.mailbox)" }), (ConvertTo-Json -Compress $i) + @(if ($Twice) { $i.no = 2; ConvertTo-Json -Compress $i }))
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
        @{ Name = 'an id with a ChangeKey'; With = @{ Change = { param($r) @(Get-EwsNode $r.Operation './/t:ItemId')[0].SetAttribute('ChangeKey', 'c') } }; Say = '*not one message by its ItemId*' }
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

    It 'an incident that was closed after the deletion was confirmed: nothing is allowed, and what was allowed before is not either' {
        & $script:Allow | Should -Be 3
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = 'x' }
        { & $script:Allow } | Should -Throw '*the incident is closed*'
        $script:EwsMayDelete.Count | Should -Be 0
        { & $script:Ask } | Should -Throw '*not in the checked plan*'
        & $script:Requests | Should -Be 0
    }

    It 'the list of the copies is not the one of the journal: nothing is allowed, <Name>' -TestCases @(
        @{ Name = 'changed'; Do = { param($f) [System.IO.File]::AppendAllText($f, ' ') } }
        @{ Name = 'gone'; Do = { param($f) [System.IO.File]::Delete($f) } }
        @{ Name = 'a whole one of another run'; Do = { param($f) [System.IO.File]::Delete($f); $null = Write-IncidentFile -Path $f -Kind 'copies' -Fact @{ plan = 1 } -Line @('{"t":"copy"}') } }
        @{ Name = 'the journal has none'; Say = '*the journal has no list of the copies*'; Do = { param($f) $j = Join-Path (Split-Path $f) 'journal.jsonl'; $l = @([System.IO.File]::ReadAllText($j) -split "`n" | Where-Object { $_ -and $_ -notmatch '"type":"COPIES"' }); [System.IO.File]::WriteAllText($j, "$($l -join "`n")`n") } }
    ) {
        & $script:Allow | Should -Be 3
        & $Do (Join-Path $script:Case.Incident.Path 'copies-001.jsonl')
        { & $script:Allow } | Should -Throw $(if ($Say) { $Say } else { '*the list of the copies cannot be used: copies-001.jsonl*' })
        $script:EwsMayDelete.Count | Should -Be 0
        { & $script:Ask } | Should -Throw '*not in the checked plan*'
        & $script:Requests | Should -Be 0
    }

    It 'more than 100 messages in one request' {
        $null = & $script:Allow
        foreach ($n in 1..101) { $script:EwsMayDelete["x$n"] = 'a@x.test' }
        { & $script:Ask -Id @(1..101 | ForEach-Object { "x$_" }) } | Should -Throw '*names 101 messages*'
        $null = & $script:Ask -Id @(1..100 | ForEach-Object { "x$_" })
        & $script:Requests | Should -Be 1
    }

    It 'without a plan nothing at all' { { & $script:Ask } | Should -Throw '*not in the checked plan*'; & $script:Requests | Should -Be 0 }

    It 'the quarantine by the settings of that moment: <Name>' -TestCases @(
        @{ Name = 'it is this mailbox now'; Set = 'a@x.test'; Say = '*nothing is ever deleted from the quarantine*' }
        @{ Name = 'none is set'; Set = ''; Say = '*one has to be set*' }
        @{ Name = 'it is another one than when the plan was checked'; Set = 'other@x.test'; Say = '*checked with another quarantine than other@x.test*' }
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
        @{ Name = 'the same message twice'; Do = { & $script:OtherPlan -Twice }; Say = '*is in it twice*' }
        @{ Name = 'a message without an id'; Do = { & $script:OtherPlan @{ itemId = '' } }; Say = '*has no id*' }
        @{ Name = 'a mailbox that was a quarantine in this incident'; Do = { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ plan = 1; run = 9; quarantine = 'A@x.test' } }; Say = '*that was the quarantine of an incident before*' }
        @{ Name = 'a mailbox that was a quarantine under an address it does not have any more'; Do = { $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type CONFIRMED -With @{ plan = 1; quarantine = 'old@x.test'; quarantineGuid = 'g-a@x.test' }; Close-Incident -Incident $o }; Say = '*is the mailbox of a former quarantine with the GUID*' }
        @{ Name = 'a mailbox that was a quarantine in another incident'; Do = { $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'a@x.test' }; Close-Incident -Incident $o }; Say = '*that was the quarantine of an incident before*' }
        @{ Name = 'another incident whose journal cannot be read'; Do = { $d = Join-Path (Get-IncidentRoot) 'INC-2026-0998'; $null = [System.IO.Directory]::CreateDirectory($d); [System.IO.File]::WriteAllText((Join-Path $d 'plan-001.jsonl'), 'x') }; Say = '*INC-2026-0998*' }
        @{ Name = 'a folder of copies in a usual mailbox'; Do = { & $script:OtherPlan @{ folder = '\Old\INC-2026-0004 plan 001 0123456789AB\00001 x' } }; Say = '*folder of quarantine copies*' }
        @{ Name = 'a plan of a version that could not delete'; Do = { $script:Case.Sha = Write-IncidentFile -Path ($script:Case.Path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 3) -Kind 'plan' -Fact ([ordered]@{ incident = 'x'; plan = 3; quarantine = 'quar@x.test'; program = '2.0.0-alpha5' }) -Line $script:Case.Lines }; Say = '*made by a version that could not delete*Search again for a new plan*' }
        @{ Name = 'a former quarantine under another address of its mailbox'; Do = { $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'a-old@x.test' }; Close-Incident -Incident $o; $script:Boxes['a@x.test'] = @{ EmailAddresses = @('SMTP:a@x.test', 'smtp:A-old@x.test') } }; Say = '*a@x.test is the mailbox of a-old@x.test*' }
        @{ Name = 'the quarantine under another address of its mailbox'; Do = { $script:Boxes['quar@x.test'] = @{ EmailAddresses = @('SMTP:q2@x.test', 'smtp:quar@x.test', 'smtp:a@x.test') } }; Say = '*a@x.test is the mailbox of quar@x.test*' }
        @{ Name = 'the mailbox of the quarantine by its GUID'; Do = { $script:Boxes['quar@x.test'] = @{ ExchangeGuid = 'g-a@x.test' } }; Say = '*a@x.test is the mailbox of quar@x.test*' }
        @{ Name = 'the addresses of the quarantine cannot be read'; Do = { $script:AskFails = 'the server is busy' }; Say = '*quarantine mailbox quar@x.test could not be read: the server is busy*' }
        @{ Name = 'the addresses of a former quarantine cannot be read'; Do = { & $script:Was 'old@x.test'; Mock Get-Mailbox { throw 'busy' } -ParameterFilter { "$Filter" -like '*smtp:old@x.test*' } }; Say = '*quarantine mailbox old@x.test could not be read: busy*' }
        @{ Name = 'Exchange answers for a former quarantine without GUID and addresses'; Do = { & $script:Was 'old@x.test'; Mock Get-Mailbox { [PSCustomObject]@{ PrimarySmtpAddress = 'a@x.test' } } -ParameterFilter { "$Filter" -like '*smtp:old@x.test*' } }; Say = '*quarantine mailbox old@x.test could not be read: Exchange did not give the GUID and the addresses*' }
        @{ Name = 'the list of many mailboxes breaks off'; Do = { & $script:Was 'old@x.test'; $script:PlanSingleReads = 1; $script:AskFails = 'the list broke off' }; Say = '*could not be read: the list broke off*' }
        @{ Name = 'a mailbox in the list has no addresses, and the former quarantine is not found'; Do = { & $script:Was 'old@x.test'; $script:PlanSingleReads = 1; $script:Boxes['a@x.test'] = @{ EmailAddresses = $null } }; Say = '*old@x.test could not be read: no mailbox has this address, and Exchange did not give the addresses of 1 mailbox*' }
        @{ Name = 'a mailbox in the list has no GUID'; Do = { & $script:Was 'old@x.test'; $script:PlanSingleReads = 1; $script:Boxes['quar@x.test'] = @{ ExchangeGuid = '' } }; Say = '*quar@x.test could not be read: Exchange did not give the GUID*' }
        @{ Name = 'the quarantine is no mailbox'; Do = { $script:Gone = @('quar@x.test') }; Say = '*no mailbox with the address of the quarantine*' }
    ) {
        $null = & $script:Allow
        try { & $Do; { & $script:Allow } | Should -Throw $Say } finally { $script:PlanSingleReads = 50 }
        # What was allowed before is not any more either
        $script:EwsMayDelete.Count | Should -Be 0
    }

    It 'the search did not get the GUID of a mailbox: refused with that reason' {
        $line = @($script:Case.Lines -replace '"g-a@x.test"', '"not known"')
        $path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 4
        $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact ([ordered]@{ incident = 'x'; plan = 4; quarantine = 'quar@x.test'; forDeletion = 1 }) -Line $line
        $not = @{}
        Register-EwsDeletion -PlanPath $path -Sha256 $sha -No 1, 2, 3 -Refused $not | Should -Be 2
        $not['a@x.test'] | Should -BeLike 'the search did not get the GUID of this mailbox*'
    }

    It 'a mailbox whose addresses are not known is refused, the others are not: <Name>' -TestCases @(
        @{ Name = 'it cannot be read'; Do = { $script:Boxes['a@x.test'] = @{ EmailAddresses = @('SMTP:a@x.test'); ExchangeGuid = 'g-a@x.test' }; $script:Boxes['a2@x.test'] = @{ EmailAddresses = @('smtp:a@x.test') } }; Say = '*could not be read: Exchange answered with 2 mailboxes' }
        @{ Name = 'Exchange does not give its GUID now'; Do = { $script:Boxes['a@x.test'] = @{ ExchangeGuid = '' } }; Say = 'its addresses could not be read: Exchange did not give the GUID*' }
        @{ Name = 'it is gone'; Do = { $script:Gone = @('a@x.test') }; Say = 'no mailbox has this address any more' }
        @{ Name = 'the address belongs to another mailbox now'; Do = { $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'g-new' } }; Say = '*belongs to another mailbox than the one that was searched*' }
    ) {
        & $Do
        $not = @{}
        Register-EwsDeletion -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3 -Refused $not | Should -Be 2
        "$($not.Keys)" | Should -Be 'a@x.test'
        $not['a@x.test'] | Should -BeLike $Say
        { & $script:Ask } | Should -Throw '*not in the checked plan*'
        # In a run it is a reason of its messages, and stops nobody
        & $script:Delete
        & $script:Fate | Should -Be 'NOT STARTED:Addresses OK OK'
        & $script:Why | Should -BeLike "nothing was deleted from this mailbox: $Say"
        $script:Case.Control.Lost | Should -BeNullOrEmpty
    }

    It 'a former quarantine that no mailbox has any more stops nobody, and with many mailboxes the whole list is read once' {
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ action = 'Delete'; plan = 1; run = 9; quarantine = 'dead@x.test' }
        $may = Get-EwsDeletion -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1, 2, 3
        "$($may.Mailbox.Count) $($may.Lost)" | Should -Be '3 dead@x.test'
        $script:PlanSingleReads = 1
        try { & $script:Allow | Should -Be 3; $script:Boxes['a@x.test'] = @{ EmailAddresses = @('SMTP:a@x.test', 'smtp:dead@x.test') }; { & $script:Allow } | Should -Throw '*a@x.test is the mailbox of dead@x.test*' } finally { $script:PlanSingleReads = 50 }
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
        ($script:Calls | Where-Object { $_ -match '^(GetItem|DeleteItem)' } | Select-Object -First 3) -join ',' | Should -Be 'GetItem quar,GetItem a,GetItem a'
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
        @{ Name = 'another content of the same length'; Do = { $script:Mail[0].Mime = $script:Mail[0].Mime -replace 'text', 'TEXT'; $script:Mail[0].Change = 'new' }; Fate = 'FAILED:Changed'; Say = 'it was changed after it was copied*' }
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

    It 'changed while the content of another one was read: <Name>' -TestCases @(
        @{ Name = 'its content'; Do = { $script:Mail[0].Mime = 'edited'; $script:Mail[0].Change = 'edited' }; Fate = 'NOT STARTED:Touched'; Again = 'FAILED:Changed' }
        @{ Name = 'only marked as read'; Do = { $script:Mail[0].Change = 'read' }; Fate = 'NOT STARTED:Touched'; Again = 'OK' }
        @{ Name = 'moved'; Do = { $script:Mail[0].Folder = 'F2' }; Fate = 'NOT STARTED:Touched'; Again = 'MOVED OR GONE:Moved' }
        @{ Name = 'deleted'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1' }; Fate = 'MOVED OR GONE:ErrorItemNotFound'; Again = 'MOVED OR GONE:ErrorItemNotFound' }
    ) {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Mail[1].Change = 'read'
        $script:Then = $Do
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and @(Get-EwsNode $Ask './/t:IncludeMimeContent').Count) { & $script:Then }; '' }
        & $script:Delete
        & $script:Fate | Should -Be "$Fate OK"
        $script:Deleted -join ',' | Should -Be 'a i2'
        $script:Hook.Clear()
        & $script:Delete
        & $script:Fate | Should -Be "$Again OK"
    }

    It 'the content comes from another folder: moved while it was read' {
        & $script:NewDeleteCase
        $script:Mail[0].Change = 'read'
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and @(Get-EwsNode $Ask './/t:IncludeMimeContent').Count) { $script:Mail[0].Folder = 'F2' }; '' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:Changed OK OK'
    }

    It 'one message whose content cannot be read does not keep the others: <What>' -TestCases @(
        @{ What = 'ErrorContentConversionFailed'; Fate = 'FAILED:ErrorContentConversionFailed' }
        @{ What = 'silent'; Fate = 'NOT STARTED:TimedOut' }
    ) {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('a@x.test', 'i3'))
        $script:Mail[1].Change = 'read'; $script:What = $What
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and @(Get-EwsNode $Ask './/t:IncludeMimeContent').Count) { $script:What } }
        & $script:Delete
        & $script:Fate | Should -Be "OK $Fate OK"
        & $script:Why 2 | Should -BeLike 'it was changed after it was copied, and its content could not be read again*'
    }

    It 'the content does not come, and neither does the mailbox: the batch waits, the next mailbox goes on' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('b@x.test', 'i3'))
        $script:Mail[1].Change = 'read'
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and @(Get-EwsNode $Ask './/t:IncludeMimeContent').Count) { 'silent' } }
        $script:Hook.GetFolder = { param($Who) if ($Who -like 'a*') { 'silent' } }
        & $script:Delete
        & $script:Fate | Should -Be 'NOT STARTED:TimedOut NOT STARTED:TimedOut OK'
    }

    It 'one that did not come the last time is last and in a batch of its own' {
        & $script:NewDeleteCase -Of @(1..4 | ForEach-Object { , @('a@x.test', "i$_") })
        $script:Case.Control = @{ Outcome = @{ 2 = (New-DeleteOutcome -No 2 -Code 'TimedOut'); 3 = (New-DeleteOutcome -No 3 -Code 'TimedOut') } }
        & $script:Delete
        (& $script:Entries | Where-Object { $_.type -ceq 'INTENT' -and $_.action -ceq 'Delete' } | ForEach-Object { @($_.items) -join '/' }) -join ',' | Should -Be '1/4,2,3'
    }

    It 'an answer that does not fit is no proof: <Name>' -TestCases @(
        @{ Name = 'the id of another message'; Change = { param($Body) $Body -creplace 'ItemId Id="i1"', 'ItemId Id="I1"' }; Fate = 'FAILED:OtherMessage' }
        @{ Name = 'fewer messages than asked'; Change = { param($Body) $Body -creplace '(?s)<m:GetItemResponseMessage(?!.*<m:GetItemResponseMessage).*?</m:GetItemResponseMessage>', '' }; Fate = 'FAILED:Partial' }
        @{ Name = 'no search key'; Change = { param($Body) $Body -creplace '<t:Value>U0s=</t:Value>', '<t:Value></t:Value>' }; Fate = 'FAILED:OtherMessage' }
    ) {
        & $script:NewDeleteCase
        $script:Turn = $Change
        Mock Send-EwsBytes {
            $r = & $script:AnswerCopy $Bytes
            $ask = [System.Text.Encoding]::UTF8.GetString($Bytes)
            if ($ask -match 'GetItem' -and $ask -match '>a@x.test<') { $r.Body = [System.Text.Encoding]::UTF8.GetBytes((& $script:Turn ([System.Text.Encoding]::UTF8.GetString($r.Body)))) }
            $r
        }
        & $script:Delete
        & $script:Fate | Should -Be "$Fate OK OK"
        $script:Deleted -join ',' | Should -Be 'b i2,c i3'
    }

    It 'the source gives no search key, and the list has none either: nothing proves that it is this message' {
        & $script:NewDeleteCase
        $script:Mail[0].Key = ''
        $c = $script:Case.Copies[1].PSObject.Copy(); $c.searchKey = ''
        $item = ConvertFrom-Json (@($script:Case.Lines | Where-Object { $_ -like '*"item"*' })[0])
        $w = Test-DeleteSource -Run @{ Connection = (& $script:Https); Copies = @{ 1 = $c }; Control = @{ Outcome = @{} } } -Mailbox 'a@x.test' -Item @($item) -Bin @{ $false = (New-Object 'System.Collections.Generic.HashSet[string]') } -Proven @{}
        $w[1].code | Should -Be 'OtherMessage'
    }

    It 'marked as read since: its content is compared, and it goes' {
        & $script:NewDeleteCase
        $script:Mail[0].Change = 'read'
        & $script:Delete
        & $script:Fate | Should -Be 'OK OK OK'
        # The content of the first one only
        @($script:Calls | Where-Object { $_ -ceq 'GetItem a' }).Count | Should -Be 3
        @($script:Calls | Where-Object { $_ -ceq 'GetItem b' }).Count | Should -Be 2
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

    It 'a copy that is not proven is not good, whoever asks: <Name>' -TestCases @(
        @{ Name = 'it failed'; Of = @{ outcome = 'FAILED' } }
        @{ Name = 'no id'; Of = @{ copyId = '' } }
        @{ Name = 'no hash'; Of = @{ sha256 = '' } }
    ) {
        $c = $script:Case.Copies[1].PSObject.Copy()
        foreach ($k in $Of.Keys) { $c.$k = $Of[$k] }
        $item = ConvertFrom-Json (@($script:Case.Lines | Where-Object { $_ -like '*"item"*' })[0])
        $o = Test-DeleteCopy -Run @{ Copies = @{ 1 = $c }; Control = @{ Outcome = @{} } } -Item $item
        "$($o.outcome):$($o.code)" | Should -Be 'FAILED:NoCopy'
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

    It 'its folder in the archive was deleted with it: Recoverable Items of the archive are asked, not of the mailbox' {
        & $script:NewDeleteCase -Of @(, @('b@x.test', 'i1', @{ Folder = 'A1' }))
        $script:Places.A1.Root = 'archiverecoverableitemsroot'
        & $script:Delete
        & $script:Fate | Should -Be 'MOVED OR GONE:InRecoverable'
    }
}

Describe 'When the server does not simply say yes' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a lost answer: the batch is unknown and no other one is begun: <Name>' -TestCases @(
        @{ Name = 'it was carried out'; What = 'lost'; First = 'OK:OnlyFound - -'; Second = 'OK:OnlyFound - -'; End = 'OK:OnlyFound OK OK'; Lies = 'a:i1-r@R1 b:i2@F1 c:i3@F1' }
        @{ Name = 'it was not'; What = 'silent'; First = 'UNKNOWN:StillThere - -'; Second = 'NOT STARTED:StillThere - -'; End = 'OK OK OK'; Lies = 'a:i1@F1 b:i2@F1 c:i3@F1' }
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
        & $script:Fate | Should -Be $End
        & $script:Lies | Should -Be 'a:i1-r@R1 b:i2-r@R1 c:i3-r@R1'
        # Who has put it there is known after a restart too
        $n = Get-DeleteCount -Control $script:Case.Control
        $null = & $script:Reopen
        & $script:Fate | Should -Be $End
        $m = Get-DeleteCount -Control $script:Case.Control
        "$($n.ok) $($n.onlyFound) $($m.ok) $($m.onlyFound)" | Should -Be $(if ($What -eq 'lost') { '3 1 3 1' } else { '3 0 3 0' })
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
        & $script:Fate | Should -Be 'OK:OnlyFound OK:OnlyFound -'
    }

    It 'an error among the answers: each message is looked for, whatever the order of the answers' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Key = 'QQ==' }), @('a@x.test', 'i2', @{ Key = 'Qg==' }), @('b@x.test', 'i3'))
        # The first is refused, and the answers come the other way round
        Mock Send-Deletion { $script:Mail[1].Id = 'i2-r'; $script:Mail[1].Folder = 'R1'; [PSCustomObject]@{ Code = 'NoError'; Text = '' }; [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'no right' } } -ParameterFilter { $Mailbox -like 'a*' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK:OnlyFound OK'
        & $script:Why 1 | Should -Be 'the server did not delete it: no right'
    }

    It 'a refusal in one mailbox: the others go on: <Name>' -TestCases @(@{ Name = 'each message'; What = 'ErrorAccessDenied' }, @{ Name = 'the request'; What = 'fault:ErrorImpersonateUserDenied' }) {
        $script:What = $What
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { $script:What } }
        & $script:Delete
        & $script:Fate | Should -Be "FAILED:$($What -replace '^fault:') OK OK"
        $script:Case.Control.Lost | Should -BeNullOrEmpty
    }

    It 'the server may still be working on it: unknown, and the next look counts from now: <What>' -TestCases @(@{ What = 'ErrorTimeoutExpired' }, @{ What = 'ErrorInternalServerError' }, @{ What = 'ErrorMailboxStoreUnavailable' }, @{ What = 'ErrorConnectionFailed' }, @{ What = 'ErrorOfTheNextVersion' }) {
        $script:What = $What
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { $script:What } }
        & $script:Delete
        & $script:Fate | Should -Be "UNKNOWN:$What OK OK"
        $script:Case.Control.Outcome[1].at | Should -Not -BeNullOrEmpty
    }

    It 'the mailbox went away in the middle: what was carried out is found, nothing is called refused: <What>' -TestCases @(@{ What = 'ErrorMailboxFailover' }, @{ What = 'ErrorMailboxMoveInProgress' }, @{ What = 'ErrorMailboxStoreUnavailable' }, @{ What = 'ErrorServerBusy' }) {
        $script:What = $What
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { $script:Mail[0].Id = 'i1-r'; $script:Mail[0].Folder = 'R1'; "fault:$script:What" } }
        & $script:Delete
        & $script:Fate | Should -Be 'OK:OnlyFound OK OK'
        & $script:Requests | Should -Be 3
    }

    It 'the whole request came to <What>: that is a lost answer' -TestCases @(@{ What = 'ErrorTimeoutExpired' }, @{ What = 'ErrorInternalServerError' }) {
        $script:What = $What
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { "fault:$script:What" } }
        & $script:Delete
        & $script:Fate | Should -BeLike 'UNKNOWN:* - -'
        $script:Case.Control.Lost | Should -BeLike 'the answer to the deletion was lost*'
    }

    It 'after an error the mailbox cannot be read: unknown, and the run stops' {
        $script:Hook.DeleteItem = { $script:Hook.GetItem = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } }; 'ErrorAccessDenied' }
        & $script:Delete
        & $script:Fate | Should -Be 'UNKNOWN:NotFound - -'
        $script:Case.Control.Lost | Should -BeLike '*a@x.test could not be read'
    }

    It 'the client refuses: the run stops' {
        $script:Hook.GetItem = { param($Who) if ($Who -like 'a*') { $script:EwsMayDelete.Clear() }; '' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:NotAllowed - -'
        $script:Case.Control.Lost | Should -BeLike 'Nothing was deleted, the request was not sent*'
    }

    It 'an answer that calls itself an error and has the code of a success is no success' {
        Mock Send-EwsBytes { $r = & $script:AnswerCopy $Bytes; if ([System.Text.Encoding]::UTF8.GetString($Bytes) -match 'DeleteItem') { $r.Body = [System.Text.Encoding]::UTF8.GetBytes(([System.Text.Encoding]::UTF8.GetString($r.Body) -creplace 'ResponseClass="Success"', 'ResponseClass="Error"')) }; $r }
        Mock Find-PlannedItem { @{ [int]$Item[0].no = [PSCustomObject]@{ Place = 'There'; Text = ''; Kind = ''; Ids = @() } } }
        & $script:Delete
        & $script:Fate | Should -BeLike 'UNKNOWN:ErrorInternalServerError *'
    }

    It 'a lost request is carried out late: Continue finds it and does not call it gone' {
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check
        $script:Case.Control.Outcome[1].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
        & $script:Delete -Check
        & $script:Fate | Should -Be 'NOT STARTED:StillThere - -'
        $script:Mail[0].Id = 'i1-r'; $script:Mail[0].Folder = 'R1'
        & $script:Delete
        & $script:Fate | Should -Be 'OK:OnlyFound OK OK'
        & $script:Requests | Should -Be 3
    }

    It 'a lost request is carried out while the message is looked at again: unknown, not called moved by its owner' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check
        foreach ($n in 1, 2) { $script:Case.Control.Outcome[$n].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301)) }
        & $script:Delete -Check
        # The content of the second one is read, and meanwhile the first one goes
        $script:Mail[1].Change = 'read'
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and @(Get-EwsNode $Ask './/t:IncludeMimeContent').Count) { $script:Mail[0].Id = 'i1-r'; $script:Mail[0].Folder = 'R1' }; '' }
        & $script:Delete
        & $script:Fate | Should -Be 'UNKNOWN:NotFound OK'
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK:OnlyFound OK'
    }

    It 'refused, then deleted by its owner: not counted as deleted by this program, <When>' -TestCases @(@{ When = 'in the same window' }, @{ When = 'after a restart' }) {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } }
        & $script:Delete
        $script:Hook.Clear()
        $script:Mail[0].Id = 'i1-owner'; $script:Mail[0].Folder = 'R1'
        if ($When -ceq 'after a restart') { $null = & $script:Reopen }
        "$($script:Case.Control.Outcome[1].intent)" | Should -Be 'False'
        & $script:Delete
        & $script:Fate | Should -BeLike 'MOVED OR GONE:* OK OK'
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
        @{ Name = 'in Recoverable Items and in no folder: deleted'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1' }; Fate = 'OK:OnlyFound' }
        @{ Name = 'moved by its owner'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'F2' }; Fate = 'MOVED OR GONE:Moved' }
        @{ Name = 'in Recoverable Items and in a folder too'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1'; & $script:AddMail 'a@x.test' 'y' @{ Folder = 'F2' } }; Fate = 'MOVED OR GONE:Moved' }
        @{ Name = 'nowhere'; Do = { $script:Mail.RemoveAt(0) }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'only a version of it is there'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'RV' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'another message with the same MessageId is there'; Do = { $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'R1'; $script:Mail[0].Key = 'WA==' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'one that lay there before the plan does not count'; Skip = '{"t":"skipped","skip":"in Recoverable Items","mailbox":"a@x.test","itemId":"old","searchKey":"U0s=","messageId":"<a@x.test>"}'; Do = { $script:Mail[0].Id = 'old'; $script:Mail[0].Folder = 'R1' }; Fate = 'MOVED OR GONE:Nowhere' }
        @{ Name = 'moved into an archive that is new since the search'; Do = { $script:Boxes['a@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111112' }; $script:Mail[0].Id = 'x'; $script:Mail[0].Folder = 'A1' }; Fate = 'MOVED OR GONE:Moved' }
        @{ Name = 'Exchange does not say whether there is an archive'; Do = { $script:Boxes['a@x.test'] = @{ ArchiveGuid = $null }; $script:Mail.RemoveAt(0) }; Fate = 'UNKNOWN:NoAnswer' }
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
        & $script:Fate | Should -Be 'OK:OnlyFound MOVED OR GONE:Nowhere'
    }

    It 'the other one of the same messages is still at its place: it is not taken for a moved one' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Hook.DeleteItem = { 'odd:ErrorAccessDenied' }
        & $script:Delete
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK:OnlyFound'
    }

    It 'two different errors in one answer, one is no refusal: no message is called refused' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2', @{ Key = 'U0sy' }))
        Mock Send-Deletion { [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'no' }; [PSCustomObject]@{ Code = 'ErrorTimeoutExpired'; Text = 'slow' } }
        & $script:Delete
        & $script:Fate | Should -Be 'UNKNOWN:ErrorTimeoutExpired UNKNOWN:ErrorTimeoutExpired'
    }

    It 'a calendar entry is found by its meeting' {
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }))
        $script:Hook.DeleteItem = { 'lost' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK:OnlyFound'
    }

    It 'without a MessageId and a SearchKey nothing is claimed' {
        & $script:NewDeleteCase
        $item = [PSCustomObject]@{ no = 1; itemId = 'gone'; messageId = ''; searchKey = ''; type = 'Meeting'; meetingKey = 'TUs=' }
        $p = Find-PlannedItem -Run @{ Connection = (& $script:Https); Mailboxes = @{} } -Mailbox 'a@x.test' -Item @($item)
        "$($p[1].Place) $($p[1].Text)" | Should -BeLike 'Unread *without a MessageId and a SearchKey it cannot be looked for'
    }

    It 'without a MessageId it is looked for by its SearchKey: <Name>' -TestCases @(
        @{ Name = 'deleted'; Mail = @{ Folder = 'R1' }; Place = 'Recoverable' }
        @{ Name = 'moved'; Mail = @{ Folder = 'F2' }; Place = 'Elsewhere' }
        @{ Name = 'only one with another key is there'; Mail = @{ Key = 'T1RIRVI=' }; Place = 'Nowhere' }
    ) {
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Mid = '' }))
        $file = Read-IncidentFile -Path $script:Case.Path -Kind 'plan' -Sha256 $script:Case.Sha
        $script:Mail.Clear()
        $Mail.Mid = ''
        & $script:AddMail 'a@x.test' 'x' $Mail
        $p = Find-PlannedItem -Run @{ Connection = (& $script:Https); Mailboxes = (Get-PlanBox -File $file); Control = @{ Outcome = @{} } } -Mailbox 'a@x.test' -Item @($file.Rows | Where-Object t -CEQ 'item')
        $p[1].Place | Should -Be $Place
    }

    It 'of the same messages in Recoverable Items the deleted ones are taken first' {
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('a@x.test', 'i3'))
        $file = Read-IncidentFile -Path $script:Case.Path -Kind 'plan' -Sha256 $script:Case.Sha
        $script:Mail.Clear()
        & $script:AddMail 'a@x.test' 'r1' @{ Folder = 'R1' }
        $run = @{ Connection = (& $script:Https); Mailboxes = (Get-PlanBox -File $file); Control = @{ Outcome = @{ 1 = (New-DeleteOutcome -No 1 -Outcome FAILED); 2 = (New-DeleteOutcome -No 2 -Outcome UNKNOWN -Former ([PSCustomObject]@{ intent = $true })); 3 = (New-DeleteOutcome -No 3 -Outcome OK) } } }
        $p = Find-PlannedItem -Run $run -Mailbox 'a@x.test' -Item @($file.Rows | Where-Object t -CEQ 'item')
        "$($p[1].Place) $($p[2].Place) $($p[3].Place)" | Should -Be 'Nowhere Nowhere Recoverable'
        & $script:AddMail 'a@x.test' 'r2' @{ Folder = 'R1' }
        $p = Find-PlannedItem -Run $run -Mailbox 'a@x.test' -Item @($file.Rows | Where-Object t -CEQ 'item')
        "$($p[1].Place) $($p[2].Place) $($p[3].Place)" | Should -Be 'Nowhere Recoverable Recoverable'
    }

    It 'the same message that the plan has held back is not taken for the moved one' {
        $skip = ConvertTo-Json -Compress @{ t = 'skipped'; skip = 'held back'; mailbox = 'a@x.test'; itemId = 'twin' }
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1')) -More @(, @('a@x.test', 'twin')) -Skip $skip
        $script:Hook.DeleteItem = { 'lost' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check
        & $script:Fate | Should -Be 'OK:OnlyFound'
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
        & $script:Fate | Should -Be $(if ($Carried) { 'OK:OnlyFound OK OK' } else { 'OK OK OK' })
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
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewDeleteCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'messages, mailboxes, what stays, hold, how it is undone, and the log of Windows' {
        $a = Test-Deletion -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -No 1, 2 -NoCopy 1 -Copied ([datetime]::UtcNow)
        "$($a.Ok) $($a.Messages) $($a.Mailboxes)" | Should -Be 'True 2 2'
        $by = @{}; foreach ($r in $a.Rows) { $by[$r.Name] = "$($r.State): $($r.Text)" }
        $by['Without a proven copy'] | Should -Be 'Note: 1 message is not deleted and stays in the mailboxes. After this only a new search can take it up'
        $by['On hold'] | Should -Be 'Note: 1 mailbox: the message goes from the mailbox, the hold copy stays'
        $by['Can be undone'] | Should -BeLike 'Ok: The messages go to Recoverable Items and can be brought back in 2 mailboxes for the time set on the database, which the role of an operator does not show*'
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
        @{ Name = 'a mailbox of the plan was a quarantine under another address'; Do = { $o = New-Incident -With @{ operator = 'op' }; $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; quarantine = 'b-old@x.test' }; Close-Incident -Incident $o; $script:Boxes['b@x.test'] = @{ EmailAddresses = @('SMTP:b@x.test', 'smtp:b-old@x.test') } }; Row = 'Mailboxes' }
        @{ Name = 'the addresses of no mailbox can be read'; Do = { $script:AskFails = 'busy' }; Row = 'Mailboxes' }
        @{ Name = 'every address belongs to another mailbox now'; Do = { foreach ($x in 'a', 'b', 'c') { $script:Boxes["$x@x.test"] = @{ ExchangeGuid = "new-$x" } } }; Row = 'Mailboxes' }
    ) {
        . $Do
        $a = Test-Deletion -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -No 1, 2, 3 -Copied ([datetime]::UtcNow)
        $a.Ok | Should -BeFalse
        @($a.Rows | Where-Object State -eq 'Stop' | ForEach-Object Name) -join ',' | Should -Be $Row
    }

    It 'one mailbox belongs to somebody else now: that is said, and the others can go' {
        $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'new' }
        $a = Test-Deletion -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -No 1, 2, 3 -Copied ([datetime]::UtcNow)
        $a.Ok | Should -BeTrue
        @($a.Rows | Where-Object Name -eq 'Mailboxes')[0].Text | Should -BeLike 'nothing is deleted from 1 mailbox. a@x.test: its address belongs to another mailbox*'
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
        $t = Get-KeepText -Now ([datetime]'2026-12-25T12:00:00Z') -Fact @([PSCustomObject]@{ Keep = 30 }, [PSCustomObject]@{ Keep = 14 }, [PSCustomObject]@{ Keep = 'database' }, [PSCustomObject]@{ Keep = $null })
        $t | Should -BeLike '*2 mailboxes until about 2027-01-08 or later*1 mailbox for the time set on the database*1 mailbox for a time that was not read*'
        $f = { param($Base) (ConvertTo-MailboxFact -Mailbox ([PSCustomObject]@{ UseDatabaseRetentionDefaults = $Base; RetainDeletedItemsFor = '30.00:00:00' })).Keep }
        "$(& $f $false) $(& $f $true) $(& $f $null)" | Should -Be '30 database '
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
    It 'one that could not be looked for is named beside the others' {
        $far = '. 1 deleted message could not be looked for in other mailboxes'
        & $script:State @{ ok = 11 } @{ similar = 1; notSought = 1 } | Should -BeLike "Done, similar left|0 left. 1 message with a similar MessageId was not touched$far|*"
        & $script:State @{ ok = 11 } @{ copies = 1; notSought = 1 } | Should -BeLike "Done, copies left|0 left. 1 message in folders of quarantine copies was not touched$far|*"
        & $script:State @{ ok = 11 } @{ leftOut = 1; notSought = 1 } | Should -BeLike "Done, partial scope|0 left in the checked mailboxes. 1 mailbox was left out by the operator$far|*"
    }

    It 'Done, partial scope' { & $script:State @{ ok = 11 } @{ leftOut = 1 } | Should -Be 'Done, partial scope|0 left in the checked mailboxes. 1 mailbox was left out by the operator||Check again' }
    It 'removed is only what the server has confirmed: <Name>' -TestCases @(
        @{ Name = 'one was only found'; Count = @{ ok = 11; onlyFound = 1 }; Is = 'Removed: 10 messages from 9 mailboxes, 1 message found in Recoverable Items, 0 left' }
        @{ Name = 'all of them'; Count = @{ ok = 11; onlyFound = 11 }; Is = '11 messages found in Recoverable Items, 0 left' }
    ) {
        & $script:State $Count @{} | Should -Be "Done|$Is|Ok|Check again"
        & $script:State @{ ok = 5; onlyFound = 2; notStarted = 6 } | Should -BeLike '*|Interrupted: 3 deleted, 2 found in Recoverable Items, 6 not started, 0 unknown|*'
        @(Get-DeleteDetail -Count @{ ok = 5; onlyFound = 2 } -Quarantine 'q' -Folder 'f')[0] | Should -Be '2 messages lie in Recoverable Items, but the server did not confirm that this program put them there'
    }
    It 'the tables name what the server did not confirm, and the numbers follow each outcome' {
        $c = New-DeleteControl -Messages 3 -Copy @{ 1 = (New-CopyOutcome -No 1 -Outcome OK); 2 = (New-CopyOutcome -No 2 -Outcome OK); 3 = (New-CopyOutcome -No 3 -Outcome OK) } -Outcome @{ 1 = (New-DeleteOutcome -No 1 -Outcome OK -Code OnlyFound); 2 = (New-DeleteOutcome -No 2 -Outcome OK) }
        $c.Rows = @(1..3 | ForEach-Object { [PSCustomObject]@{ no = $_; mailbox = 'a'; folder = 'x' } })
        (@((Get-DeleteRow -Control $c).Rows | ForEach-Object { "$($_.No)=$($_.Outcome)" }) -join ',') | Should -Be '1=in Recoverable Items,2=deleted,3=not started'
        $number = { (@(Get-DeleteNumber -Control $c -Fact ([PSCustomObject]@{ quarantine = 'q'; incident = 'INC-2026-0001'; plan = 1 }) -Sha256 ('A' * 64) | Where-Object { $_.Name -in 'Deleted', 'In Recoverable Items, not confirmed' } | ForEach-Object { $_.Value }) -join ' ') }
        & $number | Should -Be '1 1'
        Set-CopyOutcome -Control $c -Outcome (New-DeleteOutcome -No 3 -Outcome OK -Code OnlyFound)
        & $number | Should -Be '1 2'
        Set-CopyOutcome -Control $c -Outcome (New-DeleteOutcome -No 1 -Outcome OK)
        & $number | Should -Be '2 1'
        (Copy-CopyControl -Control $c).OnlyFound | Should -Be 1
    }
    It 'the details say when the other mailboxes were not searched by the MessageId' {
        $t = @(Get-DeleteDetail -Count @{ ok = 300 } -Verify @{ scope = 1; read = 1; notAsked = 300 } -Quarantine 'q' -Folder 'f') -join "`n"
        $t | Should -Match 'The other mailboxes were not searched for 300 messages by the MessageId: that is done for at most 200 different ones'
        @(Get-DeleteDetail -Count @{ ok = 3 } -Verify @{ scope = 1; read = 1; notAsked = 0 } -Quarantine 'q' -Folder 'f') -join "`n" | Should -Not -Match 'MessageId'
    }
    It 'Done: the only green one' { & $script:State @{ ok = 11 } @{} | Should -Be 'Done|Removed: 11 messages from 9 mailboxes, 0 left|Ok|Check again' }
    It 'Done offers no Continue, also when some were not started or failed: they are not there any more' {
        & $script:State @{ ok = 9; failed = 1; notStarted = 1 } @{} | Should -Not -Match 'Continue|Retry failed'
    }
    It 'the table of the numbers marks what is not known, not started and failed' {
        $c = New-DeleteControl -Messages 4 -Copy @{ 1 = (New-CopyOutcome -No 1 -Outcome OK); 2 = (New-CopyOutcome -No 2 -Outcome OK); 3 = (New-CopyOutcome -No 3 -Outcome OK) } -Outcome @{ 1 = (New-DeleteOutcome -No 1 -Outcome UNKNOWN); 2 = (New-DeleteOutcome -No 2 -Outcome FAILED) }
        $r = Get-DeleteNumber -Control $c -Fact ([PSCustomObject]@{ quarantine = 'q'; incident = 'INC-2026-0001'; plan = 1 }) -Sha256 ('A' * 64) -Verify @{ added = 2 }
        (@($r | Where-Object { $_.RowLevel }) | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ',' | Should -Be 'Without a proven copy, they stay=1,Not deleted=1,Not known whether deleted=1,Not started=1'
        @($r | Where-Object Name -eq 'Mailboxes new since the search')[0].Value | Should -Be '2'
    }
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
        $v = @{ scope = 9; read = 7; notRead = 0; added = 2; addedRead = 1; noCopyGone = 1; inPurges = 1; inBin = 8; from = '2026-12-25T10:02:00.000Z'; to = '2026-12-25T10:31:00.000Z'; fresh = 1; moved = 0; heldBack = 0; leftOut = 2; similar = 0; copies = 0; onHold = 3; holdNotKnown = 1 }
        $t = @(Get-DeleteDetail -Count @{ ok = 11; gone = 1; noCopy = 2 } -Verify $v -Quarantine 'quar@x.test' -Folder 'INC-1') -join "`n"
        $t | Should -Match '2 messages have no proven copy and were not deleted\. 1 of them is not in the mailbox any more: moved or deleted by somebody else'
        $t | Should -Match '1 message is new: it is not in the plan. Search again for a new plan'
        $t | Should -Match '2 mailboxes left out by the operator, not checked'
        $t | Should -Match 'Removed from the mailbox, the hold copy stays: 3 mailboxes'
        $t | Should -Match 'Whether a hold copy stays is not known: 1 mailbox'
        $t | Should -Match 'Users can still recover 8 of 11 deleted messages: the check has found them in Recoverable Items'
        $t | Should -Match '1 of 11 deleted messages lies in the part of Recoverable Items that users do not see: only an administrator can recover it'
        $t | Should -Match '2 of 11 deleted messages were not found in Recoverable Items'
        $t | Should -Match 'Checked from \d{4}-\d\d-\d\d \d\d:02 to \d\d:31: 7 of 9 mailboxes of the organization, with their archives'
        $t | Should -Match '2 mailboxes have come since the search, 1 of them was checked too'
        $t | Should -Match 'To bring messages back press Restore. The copies are in quar@x.test, folder INC-1'
        $v.to = '2026-12-27T10:31:00.000Z'
        @(Get-DeleteDetail -Count @{ ok = 0 } -Verify $v -Quarantine 'q' -Folder 'f')[0] | Should -Match 'from 2026-12-2\d \d\d:02 to 2026-12-2\d \d\d:31: 7'
        $v.inBin = $v.inPurges = 0
        @(Get-DeleteDetail -Count @{ ok = 0; gone = 1; noCopy = 0 } -Verify $v -Quarantine 'q' -Folder 'f') -join "`n" | Should -Not -Match 'Removed|recover '
        # Nothing was looked for yet, so nothing is promised
        $t = @(Get-DeleteDetail -Count @{ ok = 1; gone = 0; noCopy = 0 } -Quarantine 'q' -Folder 'f') -join "`n"
        $t | Should -Match 'Whether the deleted messages are still in Recoverable Items was not checked yet'
        $t | Should -Not -Match 'can still recover'
    }

    It 'one that was only found is not called deleted: in the progress, the details and the file' {
        $c = @{ total = 5; ok = 3; onlyFound = 1; failed = 0; unknown = 0; notStarted = 2; gone = 0; noCopy = 0 }
        (Get-DeleteState -Count $c -Phase Deleting).Text | Should -Be 'Deleted 2 of 5, 1 found in Recoverable Items'
        $t = @(Get-DeleteDetail -Count $c -Verify @{ scope = 1; read = 1; inBin = 2; inPurges = 1; onHold = 1 } -Quarantine 'q' -Folder 'f') -join "`n"
        $t | Should -Match 'Users can still recover 2 of 3 messages \(2 deleted, 1 not confirmed\)'
        $t | Should -Match '1 of 3 messages \(2 deleted, 1 not confirmed\) lies in the part'
        $t | Should -Match 'Not in the folders of the mailbox, the hold copy stays: 1 mailbox'
        $t | Should -Not -Match '3 deleted'
        @(Get-DeleteDetail -Count $c -Quarantine 'q' -Folder 'f') -join "`n" | Should -Match 'Whether these messages are still in Recoverable Items'
        Mock ConvertTo-CopyExport { foreach ($n in 1..3) { [PSCustomObject]@{ No = $n; Outcome = 'OK' } } }
        $rows = @(ConvertTo-DeleteExport -PlanPath 'p' -Sha256 's' -Copy @{} -Outcome @{ 1 = (New-DeleteOutcome -No 1 -Outcome OK); 2 = (New-DeleteOutcome -No 2 -Outcome OK -Code $script:OnlyFound -Reason 'found') })
        ($rows | ForEach-Object Deleted) -join ',' | Should -Be 'OK,NOT CONFIRMED,NOT STARTED'
    }

    It 'what to do about messages held back by the plan is said' {
        $t = @(Get-DeleteDetail -Count @{ ok = 1 } -Verify @{ scope = 1; read = 1; heldBack = 2 } -Quarantine 'q' -Folder 'f') -join "`n"
        $t | Should -Match '2 messages were held back by the plan and are still there. No plan of this program deletes them'
        $t | Should -Match 'let its owner or an administrator remove it, then press Check again'
        $t | Should -Match 'press Close incident'
    }

    It 'the details name every kind of message that is still open' {
        $t = @(Get-DeleteDetail -Count @{ ok = 3; failed = 2; unknown = 1; notStarted = 4; gone = 1; noCopy = 0 } -Verify @{ scope = 1; read = 1 } -Unit 'x.test/Staff' -Quarantine 'q' -Folder 'f') -join "`n"
        $t | Should -Match '2 messages were not deleted, the reason is in the list'
        $t | Should -Match '4 messages were not started'
        $t | Should -Match 'What became of 1 message is not known: press Check unknown'
        $t | Should -Match '1 message was moved or deleted by somebody else'
        $t | Should -Match '1 mailbox in x.test/Staff'
    }
}
