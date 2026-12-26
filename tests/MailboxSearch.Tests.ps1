# Finding messages in a mailbox, and that a mailbox which was not read to its end is never clean

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Settings', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    . (Join-Path $PSScriptRoot 'EwsStandIns.ps1')
    $script:Connection = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx' -BusyRetries 1
    $script:Look = {
        param([hashtable]$Condition = @{ MessageId = '<a@x.test>' }, [bool]$HasArchive)
        Search-EwsMailbox -Connection $script:Connection -Address 'a@x.test' -HasArchive $HasArchive -Condition (New-SearchCondition @Condition)
    }
    $script:Short = { param($R) "$($R.State)|$($R.Kind)|$(@($R.Found | ForEach-Object { $_.ItemId }) -join ',')" }
}

Describe 'Conditions of a search' {
    It 'of a MessageId the text inside of its brackets is looked for: <Given>' -TestCases @(@{ Given = 'a@x.test' }, @{ Given = '  <a@x.test> ' }, @{ Given = '<<a@x.test>>' }, @{ Given = '<a@x.test' }) {
        $x = (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition (New-SearchCondition -MessageId $Given)).Document
        @(Get-EwsNode $x '//t:Contains[@ContainmentMode="Substring" and @ContainmentComparison="IgnoreCase"]/t:Constant' | ForEach-Object { $_.Value }) -join '|' | Should -BeExactly 'a@x.test'
    }

    It 'what was pasted around a MessageId is refused with a text that says it: <Given>' -TestCases @(
        @{ Given = 'Message-ID: a@x.test'; Say = "Leave out 'Message-ID:'*" }, @{ Given = 'Message-ID: <a@x.test>'; Say = "Leave out 'Message-ID:'*" }, @{ Given = 'messageid:a@x.test'; Say = "Leave out 'messageid:'*" }
        @{ Given = 'mailto:a@x.test'; Say = "Leave out 'mailto:'*" }
        @{ Given = 'a@x.test,'; Say = "Leave out the ',' at the end*" }, @{ Given = '<a@x.test>;'; Say = "Leave out the ';' at the end*" }
        @{ Given = '"a@x.test"'; Say = '*quotes*' }, @{ Given = '"<a@x.test>"'; Say = '*quotes*' }, @{ Given = "'a@x.test'"; Say = '*quotes*' }, @{ Given = '"a@x.test'; Say = '*quotes*' }
        @{ Given = 'In-Reply-To: <a@x.test>'; Say = "Leave out 'In-Reply-To:'*" }, @{ Given = 'X-Message-ID: a@x.test'; Say = "Leave out 'X-Message-ID:'*" }, @{ Given = 'Message ID: a@x.test'; Say = "Leave out 'Message ID:'*" }, @{ Given = 'References: a@x.test'; Say = "Leave out 'References:'*" }
        @{ Given = '(a@x.test)'; Say = '*' }, @{ Given = '[a@x.test]'; Say = '*' }, @{ Given = '{a@x.test}'; Say = '*' }, @{ Given = 'a@x.test (copy)'; Say = '*(copy)*' }, @{ Given = '<a@x.test> (copy)'; Say = '*' }
        @{ Given = 'a@x.test|b@x.test'; Say = '*more than one MessageId*' }, @{ Given = '&lt;a@x.test&gt;'; Say = '*' }, @{ Given = '`a@x.test`'; Say = '*' }
        @{ Given = 'a@x.test b@x.test'; Say = '*more than one MessageId*' }, @{ Given = '<a@x.test> <b@x.test>'; Say = '*more than one MessageId*' }, @{ Given = 'a@x.test, b@x.test'; Say = '*more than one MessageId*' }
    ) { { New-SearchCondition -MessageId $Given } | Should -Throw $Say }

    It 'what only looks strange is taken: <Given>' -TestCases @(@{ Given = '<sp ace@x.test>'; Want = 'sp ace@x.test' }, @{ Given = '"q r"@x.test'; Want = '"q r"@x.test' }, @{ Given = '<urn:a@x.test>'; Want = 'urn:a@x.test' }, @{ Given = 'a@b@x.test'; Want = 'a@b@x.test' }) {
        (New-SearchCondition -MessageId $Given).MessageId | Should -BeExactly $Want
    }

    It 'a character that cannot be seen is refused with its number: <Code>' -TestCases @(@{ Code = '200B' }, @{ Code = 'FEFF' }, @{ Code = '0430' }, @{ Code = '0009' }) {
        { New-SearchCondition -MessageId "<a$([char][Convert]::ToInt32($Code, 16))@x.test>" } | Should -Throw "*U+$Code*"
    }

    It 'the end of the time is rounded up to a whole second: the mail of its last second counts' {
        $c = New-SearchCondition -Subject 's' -ReceivedBefore ([datetime]::new(2026, 12, 1, 5, 0, 0, 300, [DateTimeKind]::Utc))
        @(Get-EwsNode (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition $c).Document '//t:IsLessThan//t:Constant')[0].Value | Should -Be '2026-12-01T05:00:01Z'
        (New-SearchCondition -Subject 's' -ReceivedBefore ([datetime]::new(2026, 12, 1, 5, 0, 0, [DateTimeKind]::Utc))).Before.Second | Should -Be 0
    }

    It 'refuses <Name>' -TestCases @(
        @{ Name = 'nothing at all'; With = @{} }, @{ Name = 'a time alone'; With = @{ ReceivedFrom = [datetime]'2026-12-01' } }, @{ Name = 'an attachment alone'; With = @{ HasAttachment = $true } }
        @{ Name = 'two MessageIds in one'; With = @{ MessageId = '<a@x> <b@x>' } }, @{ Name = 'a line break'; With = @{ Subject = "a`nb" } }, @{ Name = 'an end before the start'; With = @{ Subject = 'a'; ReceivedFrom = [datetime]'2026-12-02'; ReceivedBefore = [datetime]'2026-12-01' } }
        @{ Name = 'the name of the header with it'; With = @{ MessageId = 'Message-ID: <a@x>' } }, @{ Name = 'no MessageId in its brackets'; With = @{ MessageId = '<>'; Subject = 's' } }, @{ Name = 'a name with an address'; With = @{ Sender = 'Boss <boss@evil.test>' } }
        @{ Name = 'a key that is none'; With = @{ MeetingKey = '?' } }
    ) { { New-SearchCondition @With } | Should -Throw }

    It 'all conditions are joined with And, each with its field' {
        $c = New-SearchCondition -MessageId '<a@x.test>' -Sender 'boss' -Subject 'pay' -ReceivedFrom ([datetime]::new(2026, 12, 1, 0, 0, 0, [DateTimeKind]::Utc)) -ReceivedBefore ([datetime]::new(2026, 12, 2, 0, 0, 0, [DateTimeKind]::Utc)) -HasAttachment $true
        $x = (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition $c).Document
        @(Get-EwsNode $x '//m:Restriction/t:And/*' | ForEach-Object { $_.LocalName }) -join ',' | Should -Be 'Contains,Contains,Or,IsGreaterThanOrEqualTo,IsLessThan,IsEqualTo'
        @(Get-EwsNode $x '//m:Restriction/t:And/*/t:FieldURI' | ForEach-Object { $_.FieldURI }) -join ',' | Should -Be 'message:InternetMessageId,item:Subject,item:DateTimeReceived,item:DateTimeReceived,item:HasAttachments'
        @(Get-EwsNode $x '//t:Constant' | ForEach-Object { $_.Value } | Select-Object -Unique) -join ',' | Should -Be 'a@x.test,pay,boss,2026-12-01T00:00:00Z,2026-12-02T00:00:00Z,true'
        @(Get-EwsNode $x '//t:Or/t:Contains').Count | Should -Be 5
    }

    It 'one condition stands alone: And with one part is an error of Exchange' {
        $x = (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition (New-SearchCondition -Subject 's')).Document
        @(Get-EwsNode $x '//m:Restriction/*')[0].LocalName | Should -Be 'Contains'
    }

    It 'a local time goes out as UTC' {
        (New-SearchCondition -Subject 's' -ReceivedFrom ([datetime]::new(2026, 12, 1, 5, 0, 0, [DateTimeKind]::Local))).From | Should -Be ([datetime]::new(2026, 12, 1, 5, 0, 0, [DateTimeKind]::Local).ToUniversalTime())
    }
}

Describe 'A mailbox that was read' {
    BeforeEach { & $script:NewBox -Archive; Mock Send-EwsBytes { & $script:AnswerBox $Bytes } }

    It 'finds the copies in the root, in folders, in Recoverable Items and in the archive, page by page' {
        $script:EwsPageSize = 2
        $n = 0
        $script:Box.Items = @(foreach ($f in 'msgfolderroot', 'F1', 'F1', 'F1', 'F1', 'F1', 'F2', 'f2', 'recoverableitemsroot', 'R1', 'archivemsgfolderroot', 'A1') { $n++; & $script:NewItem "I$n" $f }) + (& $script:NewItem 'X' 'F1' '<other@x.test>')
        try { $r = & $script:Look -HasArchive $true } finally { $script:EwsPageSize = 1000 }
        "$($r.State) $(@($r.Found).Count)" | Should -Be 'Checked 12'
        @($r.Found | ForEach-Object { $_.FolderPath } | Select-Object -Unique) -join ' ' | Should -BeExactly '\ \Inbox \Inbox\2026 \Calendar \Deletions \Old'
        "$(@($r.Found | Where-Object InArchive).Count) $(@($r.Found | Where-Object InRecoverable).Count)" | Should -Be '2 2'
        $script:Box.Asked | Should -Contain 'FindItem F1 3'
        $script:Box.Mailbox | Select-Object -Unique | Should -Be 'a@x.test'
    }

    It 'the server gives less than a page: what is behind it is read too' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..3) { & $script:NewItem "I$i" 'F1' })
        & $script:Short (& $script:Look) | Should -Be 'Checked||I1,I2,I3'
    }

    It 'without the message it is clean; without an archive none is asked for' {
        & $script:Short (& $script:Look) | Should -Be 'Checked||'
        @($script:Box.Asked | Where-Object { $_ -like '*archive*' }).Count | Should -Be 0
        $null = & $script:Look -HasArchive $true
        @($script:Box.Asked | Where-Object { $_ -like 'FindFolder archive*' } | Select-Object -Unique).Count | Should -Be 2
    }

    It 'more folders than fit into one request' {
        $script:EwsParents = 2
        $script:Box.Items = @(& $script:NewItem 'I1' 'f2')
        try { & $script:Short (& $script:Look) | Should -Be 'Checked||I1' } finally { $script:EwsParents = 100 }
        # Two for the lists of folders, two for the mailbox with its three folders, one for Recoverable Items; and all of it twice
        $script:Box.Mailbox.Count | Should -Be 10
    }

    It 'the entry an invitation has left in the calendar comes along, an other mail about it does not' {
        $script:Box.Items = @(
            & $script:NewItem 'I1' 'F1' '<a@x.test>' 'S0VZ' 'IPM.Schedule.Meeting.Request'
            & $script:NewItem 'C1' 'f2' '' 'S0VZ' 'IPM.Appointment'
            & $script:NewItem 'C2' 'f2' '' 'T1RI' 'IPM.Appointment'
            & $script:NewItem 'M2' 'F1' '<b@x.test>' 'S0VZ' 'IPM.Schedule.Meeting.Request')
        $r = & $script:Look
        @($r.Found | ForEach-Object { "$($_.ItemId) $($_.Type) $($_.FolderPath)" }) -join ',' | Should -Be 'I1 Message \Inbox,C1 Meeting \Calendar'
        # The invitation is gone already, its key is known from another mailbox
        $script:Box.Items = @($script:Box.Items[1, 2])
        & $script:Short (& $script:Look @{ MessageId = '<a@x.test>'; MeetingKey = 'S0VZ' }) | Should -Be 'Checked||C1'
    }

    It 'however the sender has written the MessageId, it is found: <Header>' -TestCases @(
        @{ Header = '<a@x.test>' }, @{ Header = 'a@x.test' }, @{ Header = '<<a@x.test>>' }, @{ Header = '<a@x.test' }, @{ Header = '< A@X.test >' }, @{ Header = 'A@X.test' }, @{ Header = '(c)<A@X.test>' }, @{ Header = 'x < a@x.test > y' }
    ) {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' $Header)
        foreach ($given in 'a@x.test', '<a@x.test>', '<<a@x.test>>') {
            $r = & $script:Look @{ MessageId = $given }
            & $script:Short $r | Should -Be 'Checked||I1'
            "$($r.Found[0].Exact) $($r.NotExact.Count)" | Should -Be 'True 0'
        }
    }

    It 'another MessageId that contains it is marked and kept apart, and the mailbox is not clean: <Header>' -TestCases @(
        @{ Header = '<urn:a@x.test>' }, @{ Header = '<list,a@x.test>' }, @{ Header = '<a@x.test:25>' }, @{ Header = '<"q"a@x.test>' }, @{ Header = '<other@y> (re a@x.test)' }
        @{ Header = '<ba@x.test>' }, @{ Header = '<a@x.test.y>' }, @{ Header = '<b.a@x.test>' }, @{ Header = '<a@x.testa>' }, @{ Header = '<sp a@x.test>' }
    ) {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' $Header)
        $r = & $script:Look
        & $script:Short $r | Should -Be 'Checked|NotExact|'
        "$($r.NotExact[0].ItemId) $($r.NotExact[0].Exact) $($r.NotExact.Count)" | Should -Be 'I1 False 1'
        $r.Reason | Should -BeLike '1 message(s) with another MessageId*never deleted'
        $s = Get-SearchSummary -Progress @{ a = $r }
        "$($s.Checked) $($s.Messages) $($s.NotExact) $($s.Clean)" | Should -Be '1 0 1 False'
    }

    It 'a header that FindItem has cut: exact only when all of it that can be seen is the start of the id' {
        $long = "$('l' * 300)@x.test"
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' "<$long>")
        $script:Box.Tamper = { param($t) $t.Replace("&lt;$long&gt;", "&lt;$('l' * 254)") }
        & $script:Short (& $script:Look @{ MessageId = $long }) | Should -Be 'Checked||I1'
        # The same length, another beginning
        $script:Box.Tamper = { param($t) $t.Replace("&lt;$long&gt;", "&lt;k$('l' * 253)") }
        & $script:Short (& $script:Look @{ MessageId = $long }) | Should -Be 'Checked|NotExact|'
        # A short id somewhere in what was cut off
        $foreign = "$('L' * 300)-data@x.test"
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' "<$foreign>")
        $script:Box.Tamper = { param($t) $t.Replace("&lt;$foreign&gt;", "&lt;$('L' * 254)") }
        & $script:Short (& $script:Look) | Should -Be 'Checked|NotExact|'
        # A short header that is only the start of the id was not cut
        Test-MessageId -Text '<a@x' -Id 'a@x.test' | Should -BeFalse
    }

    It 'characters that mean something in a pattern are only characters' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '(c)<a+b(1)$[x@x.test>')
        & $script:Short (& $script:Look @{ MessageId = 'a+b(1)$[x@x.test' }) | Should -Be 'Checked||I1'
    }

    It 'an invitation with another MessageId brings no calendar entry along' {
        $script:Box.Items = @(
            & $script:NewItem 'I1' 'F1' '<urn:a@x.test>' 'S0VZ' 'IPM.Schedule.Meeting.Request'
            & $script:NewItem 'C1' 'f2' '' 'S0VZ' 'IPM.Appointment')
        $r = & $script:Look
        "$(& $script:Short $r) $($r.NotExact.Count)" | Should -Be 'Checked|NotExact| 1'
    }

    It 'the calendar entry of an exact invitation is found, not listed a second time as not exact' {
        $script:Box.Items = @(
            & $script:NewItem 'I1' 'F1' '<a@x.test>' 'S0VZ' 'IPM.Schedule.Meeting.Request'
            & $script:NewItem 'C1' 'f2' '<urn:a@x.test>' 'S0VZ' 'IPM.Appointment')
        $r = & $script:Look
        "$(& $script:Short $r) $($r.NotExact.Count)" | Should -Be 'Checked||I1,C1 0'
    }

    It 'one that is not exact and moves while it is read makes another pass too, and is kept when a pass breaks off' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '<urn:a@x.test>')
        $script:N = 0
        $script:Box.Fail['FindFolder msgfolderroot'] = { param($o) $script:N++; if ($script:N -eq 2) { $script:Box.Items = @(& $script:NewItem 'I1b' 'F1' '<urn:a@x.test>') }; $null }
        $r = & $script:Look
        "$($r.State) $($r.NotExact.ItemId) $script:N" | Should -Be 'Checked I1b 3'
        $script:N = 0
        $script:Box.Fail['FindFolder msgfolderroot'] = { param($o) $script:N++; if ($script:N -gt 1) { 'ErrorInternalServerError' } }
        $r = & $script:Look
        "$($r.State) $($r.Kind) $($r.NotExact.ItemId)" | Should -Be 'NotChecked Partial I1b'
    }

    It 'texts of a mail stay texts' {
        $evil = "=cmd|' /C calc'!A0 `$(throw 'run') <b>&amp;"
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '<a@x.test>' '' 'IPM.Note' $evil)
        $f = (& $script:Look).Found[0]
        $f.Subject | Should -BeExactly $evil
        $f.Subject | Should -BeOfType [string]
        "$($f.SenderName) $($f.SenderAddress) $($f.SearchKey) $($f.Received.ToString('s')) $($f.Received.Kind)" | Should -Be '=N s@x.test U0s= 2026-12-24T01:02:03 Utc'
    }

    It 'who has called a meeting comes with the invitation and with the calendar entry' {
        $script:Box.Items = @((& $script:NewItem 'I1' 'F1' '<a@x.test>' 'S0VZ' 'IPM.Schedule.Meeting.Request'), (& $script:NewItem 'C1' 'f2' '' 'S0VZ' 'IPM.Appointment'))
        $script:Box.Items[0].Organizer = 'boss@x.test'; $script:Box.Items[1].Organizer = 'other@x.test'
        $r = & $script:Look @{ MessageId = '<a@x.test>'; MeetingKey = 'S0VZ' }
        (@($r.Found | Sort-Object ItemId | ForEach-Object { "$($_.ItemId) $($_.Organizer) $($_.MeetingKey) $($_.SearchKey)" }) -join ', ') | Should -Be 'C1 other@x.test S0VZ U0s=, I1 boss@x.test S0VZ U0s='
        (& $script:Look).Found[0].Organizer | Should -Be 'boss@x.test'
    }

    It 'a control character in a subject, as Exchange sends it, does not stop the reading' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '<a@x.test>' '' 'IPM.Note' 'aZZb')
        $script:Box.Tamper = { param($t) $t.Replace('aZZb', 'a&#x1;b') }
        (& $script:Look).Found[0].Subject | Should -BeExactly "a$([char]1)b"
    }
}

Describe 'A mailbox that was not read to its end is never clean' {
    BeforeEach { & $script:NewBox -Archive; Mock Send-EwsBytes { & $script:AnswerBox $Bytes }; Mock Wait-EwsPause {} }

    It '<Name>: <Want>' -TestCases @(
        @{ Name = 'one folder refused'; Fail = @{ 'FindItem F2' = 'ErrorAccessDenied' }; Want = 'NotChecked|Refused|' }
        @{ Name = 'one folder failed'; Fail = @{ 'FindItem F2' = 'ErrorInternalServerError' }; Want = 'NotChecked|Partial|' }
        @{ Name = 'the list of folders failed'; Fail = @{ 'FindFolder msgfolderroot' = 'ErrorInternalServerError' }; Want = 'NotChecked|Partial|' }
        @{ Name = 'Recoverable Items not read'; Fail = @{ 'FindFolder recoverableitemsroot' = 'ErrorFolderNotFound' }; Want = 'NotChecked|Partial|' }
        @{ Name = 'busy inside an answer'; Fail = @{ 'FindItem F1' = 'ErrorServerBusy' }; Want = 'NotChecked|Busy|' }
        @{ Name = 'a time-out of the server'; Fail = @{ 'FindItem F1' = 'ErrorTimeoutExpired' }; Want = 'NotChecked|TimedOut|' }
        @{ Name = 'the archive is there and does not answer'; Fail = @{ 'FindFolder archivemsgfolderroot' = 'ErrorArchiveMailboxNotEnabled' }; Archive = $true; Want = 'NotChecked|Archive|' }
        @{ Name = 'Recoverable Items of the archive'; Fail = @{ 'FindItem archiverecoverableitemsroot' = 'ErrorInternalServerError' }; Archive = $true; Want = 'NotChecked|Archive|' }
    ) {
        $script:Box.Fail = $Fail
        $r = & $script:Look -HasArchive ([bool]$Archive)
        $r.WithArchive | Should -Be ([bool]$Archive)
        & $script:Short $r | Should -Be $Want
        $r.Reason | Should -Not -BeNullOrEmpty
        (Get-SearchSummary -Progress @{ a = $r }).Clean | Should -BeFalse
    }

    It 'a folder fails after its first page: what was found is kept, the mailbox is not read' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..5) { & $script:NewItem "I$i" 'F1' })
        $script:Box.Fail = @{ 'FindItem F1' = { param($o) if ($o -ge 1) { 'ErrorInternalServerError' } } }
        $r = & $script:Look
        & $script:Short $r | Should -Be 'NotChecked|Partial|I1,I2'
        $r.Reason | Should -Be 'mailbox: \Inbox: ErrorInternalServerError: text'
    }

    It 'a mail goes away between two pages: the one that has moved up in its place is not lost' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..4) { & $script:NewItem "I$i" 'F1' })
        $script:Box.Fail['FindItem F1'] = { param($Offset) if ($Offset -eq 1) { $script:Box.Items = @($script:Box.Items | Where-Object { $_.Id -ne 'I1' }) } }
        & $script:Short (& $script:Look) | Should -Be 'Checked||I2,I3,I4'
    }

    It 'mail comes in between two pages: read again; when it never stops: not read' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..3) { & $script:NewItem "I$i" 'F1' })
        $script:More = 1
        $script:Box.Fail = @{ 'FindItem F1' = { param($o) if ($o -ge 1 -and $script:More-- -gt 0) { $script:Box.Items = @(& $script:NewItem "N$($script:More + 100)" 'F1') + $script:Box.Items }; $null } }
        $r = & $script:Look
        "$($r.State) $(@($r.Found).Count)" | Should -Be 'Checked 4'
        $script:More = 1000
        & $script:Short (& $script:Look) | Should -BeLike 'NotChecked|Partial|*'
    }

    # What happens in the mailbox while it is read. Each of these was "Checked" once, without the message
    It 'one mail goes and another comes between two pages, the number stays: nothing is lost' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..4) { & $script:NewItem "I$i" 'F1' })
        $script:Once = 1
        $script:Box.Fail['FindItem F1'] = { param($o) if ($o -ge 1 -and $script:Once-- -gt 0) { $script:Box.Items = @($script:Box.Items | Select-Object -Skip 1) + (& $script:NewItem 'N' 'F1') }; $null }
        $list = Read-EwsList -Connection $script:Connection -Ask @{ Name = 'FindItem'; Mailbox = 'a@x.test'; Condition = (New-SearchCondition -MessageId '<a@x.test>') } -Parent 'F1'
        "$($list.Error)|$(@($list.Nodes.Keys) -join ',')" | Should -Be '|I2,I3,I4,N'
    }

    It 'the order changes between two pages, the number stays, also of those that were seen twice' {
        $script:Box.Limit = 3
        $script:Box.Items = @(foreach ($i in 1..4) { & $script:NewItem "I$i" 'F1' })
        $script:Once = 1
        $script:Box.Fail['FindItem F1'] = { param($o) if ($o -ge 1 -and $script:Once-- -gt 0) { $script:Box.Items = @(foreach ($i in 'N', 'I3', 'I2', 'I4') { & $script:NewItem $i 'F1' }) }; $null }
        $list = Read-EwsList -Connection $script:Connection -Ask @{ Name = 'FindItem'; Mailbox = 'a@x.test'; Condition = (New-SearchCondition -MessageId '<a@x.test>') } -Parent 'F1'
        "$($list.Error)|$(@($list.Nodes.Keys) -join ',')" | Should -Be '|N,I3,I2,I4'
    }

    It 'the same with folders' {
        $script:Box.Limit = 2
        $script:Once = 1
        $script:Box.Fail['FindFolder msgfolderroot'] = { param($o) if ($o -ge 1 -and $script:Once-- -gt 0) { $script:Box.Folders.Remove('F1'); $script:Box.Folders['N1'] = @{ Root = 'msgfolderroot'; Name = 'New'; Above = 'ROOT' } }; $null }
        $list = Read-EwsList -Connection $script:Connection -Ask @{ Name = 'FindFolder'; Mailbox = 'a@x.test' } -Parent 'msgfolderroot'
        "$($list.Error)|$(@($list.Nodes.Keys) -join ',')" | Should -BeExactly '|F2,f2,N1'
    }

    It 'the mail moves into a folder that was read already: <Name>' -TestCases @(
        @{ Name = 'from another request'; From = 'f2'; At = 'FindItem F2'; To = 'F1'; Parents = 2 }
        @{ Name = 'back out of Recoverable Items'; From = 'R1'; At = 'FindFolder recoverableitemsroot'; To = 'F1'; Parents = 100 }
    ) {
        $script:EwsParents = $Parents
        $script:Box.Items = @(& $script:NewItem 'I1' $From)
        $script:Once = 1; $script:To = $To
        $script:Box.Fail[$At] = { param($o) if ($script:Once-- -gt 0) { $script:Box.Items = @(& $script:NewItem 'I1b' $script:To) }; $null }
        try { & $script:Short (& $script:Look) | Should -Be 'Checked||I1b' } finally { $script:EwsParents = 100 }
    }

    It 'the mail moves while the second pass runs: the first has seen it, so there is a third' {
        $script:EwsParents = 2
        $script:Box.Items = @(& $script:NewItem 'I1' 'f2')
        # F2 and f2 are one key here: the third call is the first of the second pass
        $script:N = 0
        $script:Box.Fail['FindItem F2'] = { param($o) $script:N++; if ($script:N -eq 3) { $script:Box.Items = @(& $script:NewItem 'I1b' 'F1') }; $null }
        try { & $script:Short (& $script:Look) | Should -Be 'Checked||I1b' } finally { $script:EwsParents = 100 }
    }

    It 'the mail moves into a folder that is new since the list of folders' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1')
        $script:Once = 1
        $script:Box.Fail['FindItem msgfolderroot'] = { param($o) if ($script:Once-- -gt 0) { $script:Box.Folders['N1'] = @{ Root = 'msgfolderroot'; Name = 'New'; Above = 'ROOT' }; $script:Box.Items = @(& $script:NewItem 'I1b' 'N1') }; $null }
        $r = & $script:Look
        & $script:Short $r | Should -Be 'Checked||I1b'
        $r.Found[0].FolderPath | Should -Be '\New'
    }

    It 'a new folder alone makes one more pass, although the messages are the same' {
        $script:Once = 1
        $script:Box.Fail['FindItem recoverableitemsroot'] = { param($o) if ($script:Once-- -gt 0) { $script:Box.Folders['N1'] = @{ Root = 'msgfolderroot'; Name = 'New'; Above = 'ROOT' } }; $null }
        & $script:Short (& $script:Look) | Should -Be 'Checked||'
        @($script:Box.Asked | Where-Object { $_ -eq 'FindFolder msgfolderroot 0' }).Count | Should -Be 3
    }

    It 'a mailbox that never stops changing is given up after five passes; what was found is kept' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1')
        $script:N = 0
        $script:Box.Fail['FindFolder msgfolderroot'] = { param($o) $script:N++; $script:Box.Folders["N$script:N"] = @{ Root = 'msgfolderroot'; Name = "N$script:N"; Above = 'ROOT' }; $null }
        $r = & $script:Look
        & $script:Short $r | Should -Be 'NotChecked|Partial|I1'
        "$script:N $($r.Reason)" | Should -Be '5 the mailbox kept changing while it was read, 5 times'
    }

    It 'the second pass breaks off: not checked, and what the first has found stays' {
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1')
        $script:N = 0
        $script:Box.Fail['FindFolder msgfolderroot'] = { param($o) $script:N++; if ($script:N -gt 1) { 'ErrorInternalServerError' } }
        & $script:Short (& $script:Look) | Should -Be 'NotChecked|Partial|I1'
    }

    It '<Name>' -TestCases @(
        @{ Name = 'an answer for fewer folders than were asked'; Tamper = { param($t) $t -replace '(<m:FindItemResponse><m:ResponseMessages>)<m:FindItemResponseMessage.*?</m:FindItemResponseMessage>', '$1' } }
        @{ Name = 'an answer without its list'; Tamper = { param($t) $t -replace '(FindItemResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode>)<m:RootFolder.*?</m:RootFolder>', '$1' } }
        @{ Name = 'not the last page, and no next one'; Tamper = { param($t) $t -replace 'IncludesLastItemInRange="true"', 'IncludesLastItemInRange="false"' } }
        @{ Name = 'fewer items than the server has counted'; Tamper = { param($t) $t -replace 'TotalItemsInView="0"', 'TotalItemsInView="1"' } }
        @{ Name = 'a warning instead of a success'; Tamper = { param($t) $t -replace 'ResponseClass="Success"', 'ResponseClass="Warning"' } }
    ) {
        $script:Box.Tamper = $Tamper
        & $script:Short (& $script:Look) | Should -Be 'NotChecked|Partial|'
    }

    It 'an error of the program itself is no clean mailbox either' {
        Mock Get-EwsFolderPath { throw 'a mistake' }
        & $script:Short (& $script:Look) | Should -Be 'NotChecked|Failed|'
    }
}

Describe 'How exact a header is' {
    It '<Header>: <Want>' -TestCases @(
        @{ Header = '<a@x.test>'; Want = $true }, @{ Header = 'a@x.test'; Want = $true }, @{ Header = '<A@X.test>'; Want = $true }
        @{ Header = '<a@x.test> <b@x.test>'; Want = $false }, @{ Header = '<b@x.test> <a@x.test>'; Want = $false }, @{ Header = '<a@x.test><a@x.test>'; Want = $false }
    ) { Test-MessageId -Text $Header -Id 'a@x.test' | Should -Be $Want }

    It 'a header of 255 characters or more is cut, one less is whole' {
        "$(Test-MessageIdCut -Text ('x' * 254)) $(Test-MessageIdCut -Text ('x' * 255)) $(Test-MessageIdCut -Text ('x' * 300))" | Should -Be 'False True True'
    }

    It 'a message with a cut header carries the flag, with its size; a whole one does not' {
        & $script:NewBox
        Mock Send-EwsBytes { & $script:AnswerBox $Bytes }
        $id = 'l' * 300 + '@x.test'
        $script:Box.Items = @(& $script:NewItem 'cut' 'F1' ('<' + $id.Substring(0, 254)))
        $script:Box.Items += & $script:NewItem 'whole' 'F1' '<a@x.test>'
        $r = & $script:Look @{ Subject = 'S' }
        @($r.Found | Sort-Object ItemId | ForEach-Object { "$($_.ItemId) $($_.Cut) $($_.Size)" }) -join ',' | Should -Be 'cut True 2049,whole False 2049'
    }
}

Describe 'Many mailboxes' {
    BeforeAll {
        $script:List = @(foreach ($i in 1..6) { [PSCustomObject]@{ Address = "m$i@x.test"; HasArchive = $false } })
        $script:Run = { $p = New-SearchProgress -Mailbox $script:List; Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $p; $p }
    }

    It 'each is in the result from the start, as not read' {
        $s = Get-SearchSummary -Progress (New-SearchProgress -Mailbox $script:List)
        "$($s.Mailboxes) $($s.Checked) $($s.NotChecked) $($s.Clean)" | Should -Be '6 0 6 False'
    }

    It 'a mailbox that is in the list twice is refused: the number of results would be too small' {
        { New-SearchProgress -Mailbox @($script:List + [PSCustomObject]@{ Address = 'M3@x.test'; HasArchive = $true }) } | Should -Throw '*m3@x.test is in the list twice'
    }

    It 'the counts can be asked for while the job writes' {
        $p = New-SearchProgress -Mailbox @(foreach ($i in 1..2000) { [PSCustomObject]@{ Address = "m$i@x.test"; HasArchive = $false } })
        $ps = [powershell]::Create()
        $end = New-Object System.Threading.ManualResetEvent $false
        $rounds = [hashtable]::Synchronized(@{ N = 0 })
        $null = $ps.AddScript('param($t, $e, $c) $v = $t["m1@x.test"]; while (-not $e.WaitOne(0)) { $c.N++; foreach ($i in 1..200) { $t["m$i@x.test"] = $v } }').AddArgument($p).AddArgument($end).AddArgument($rounds)
        $h = $ps.BeginInvoke()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        # Long enough for both to meet, also on a busy computer
        try { while (($rounds.N -lt 300 -or $sw.Elapsed.TotalSeconds -lt 3) -and $sw.Elapsed.TotalSeconds -lt 60) { if ((Get-SearchSummary -Progress $p).Mailboxes -ne 2000) { throw 'a mailbox is missing' } } }
        finally { $null = $end.Set(); $null = $ps.EndInvoke($h); $ps.Dispose() }
    }

    It 'three in a row without an answer: the rest is not asked and not clean' {
        Mock Search-EwsMailbox { New-MailboxResult -Address $Address -Kind NoAnswer -Reason 'x' }
        $p = & $script:Run
        Should -Invoke Search-EwsMailbox -Times 3 -Exactly
        "$((Get-SearchSummary -Progress $p).NotChecked) $($p['m6@x.test'].Reason)" | Should -Be '6 not read: the server did not answer for three mailboxes in a row'
    }

    It 'a refused mailbox does not stop the others' {
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address -Kind Refused -Reason 'x'; if ($Address -notlike 'm[1-4]@*') { $r.State = 'Checked' }; $r }
        $s = Get-SearchSummary -Progress (& $script:Run)
        "$($s.Checked) $($s.NotChecked) $($s.Clean)" | Should -Be '2 4 False'
    }

    It 'clean needs all of them read and nothing found, and at least one' {
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; $r }
        $p = & $script:Run
        (Get-SearchSummary -Progress $p).Clean | Should -BeTrue
        $p['m2@x.test'].Found = @('x')
        "$((Get-SearchSummary -Progress $p).Clean) $((Get-SearchSummary -Progress $p).Messages) $((Get-SearchSummary -Progress @{}).Clean)" | Should -Be 'False 1 False'
    }

    It 'whether there is an archive comes from the properties; without them it has to be read' {
        function script:Get-Mailbox { param($Identity) [PSCustomObject]@{ PrimarySmtpAddress = 'a@x.test'; ArchiveGuid = $script:Guid } }
        $script:Guid = [guid]::Empty; (Get-MailboxFact -Identity 'a').HasArchive | Should -BeFalse
        $script:Guid = [guid]::NewGuid(); (Get-MailboxFact -Identity 'a').HasArchive | Should -BeTrue
        $script:Guid = $null; (Get-MailboxFact -Identity 'a').HasArchive | Should -BeTrue
    }

    It 'the counts stand for the results at every moment, also after a second round' {
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; if ($Address -eq 'm2@x.test') { $r.Found = @([PSCustomObject]@{ ItemId = 'i'; ItemClass = 'IPM.Note'; Exact = $true; InRecoverable = $true; Cut = $true }) }; if ($Address -eq 'm3@x.test') { $r.State = 'NotChecked'; $r.Kind = 'Refused' }; $r }
        $p = New-SearchProgress -Mailbox $script:List
        $c = New-SearchControl -Mailbox $script:List -Progress $p
        Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        "$($c.Checked) $($c.Messages) $($c.With) $($c.Recoverable) $($c.Cut) $($c.Hits.Keys -join ',') $($c.Failed.Keys -join ',')" | Should -Be '5 1 1 1 1 m2@x.test m3@x.test'
    }

    It 'the ones that tracking has named are read first, none twice and none left out' {
        $script:Read = @()
        Mock Search-EwsMailbox { $script:Read += $Address; $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; $r }
        $p = New-SearchProgress -Mailbox $script:List
        $c = New-SearchControl -Mailbox $script:List -Progress $p
        Set-SearchFirst -Control $c -Address 'm5@x.test', 'stranger@x.test', $null, 'M4@x.test', 'm5@x.test'
        Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        $script:Read -join ',' | Should -Be 'm5@x.test,m4@x.test,m1@x.test,m2@x.test,m3@x.test,m6@x.test'
    }

    It 'after Stop a result that comes late changes nothing' {
        $p = New-SearchProgress -Mailbox $script:List
        $c = New-SearchControl -Mailbox $script:List -Progress $p
        Stop-SearchControl -Control $c
        $r = New-MailboxResult -Address 'm1@x.test'; $r.State = 'Checked'
        Save-MailboxResult -Control $c -Progress $p -Key 'm1@x.test' -Result $r
        "$($c.Checked) $($p['m1@x.test'].State) $(Get-NextMailbox -Control $c)" | Should -Be '0 NotChecked '
    }

    It 'going on reads only what is not checked, and keeps what was found' {
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; $r.State = if ($Address -eq 'm2@x.test') { 'NotChecked' } else { 'Checked' }; if ($r.State -ne 'Checked') { $r.Kind = 'Refused'; $r.Found = @([PSCustomObject]@{ ItemId = 'old'; ItemClass = 'IPM.Note'; Exact = $true }) }; $r }
        $p = & $script:Run
        $script:Read = @()
        Mock Search-EwsMailbox { $script:Read += $Address; New-MailboxResult -Address $Address -Kind Refused -Reason 'still' }
        $rest = @(Reset-UncheckedMailbox -Mailbox $script:List -Progress $p)
        $c = New-SearchControl -Mailbox $rest -Progress $p
        "$($c.Checked) $($c.Messages)" | Should -Be '5 1'
        Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        "$($script:Read -join ',') $($c.Checked) $($c.Messages) $($p['m2@x.test'].Found[0].ItemId) $($p['m2@x.test'].Reason)" | Should -Be 'm2@x.test 5 1 old still'
    }

    It 'an invitation that was found: the calendars of the others are read for its entry, and none is checked before that' {
        $script:Read = @()
        Mock Search-EwsMailbox {
            $script:Read += "$Address$(if ($Condition.MeetingKey) { '+key' })"
            $r = New-MailboxResult -Address $Address; $r.State = 'Checked'
            if ($Condition.MeetingKey) { if ($Address -eq 'm6@x.test') { $r.State = 'NotChecked'; $r.Kind = 'Refused'; $r.Reason = 'x' } }
            elseif ($Address -eq 'm1@x.test') { $r.Found = @([PSCustomObject]@{ ItemId = 'inv'; ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = 'SK=='; Exact = $true }) }
            $r
        }
        $p = & $script:Run
        $script:Read.Count | Should -Be 11
        @($script:Read | Where-Object { $_ -like '*+key' }).Count | Should -Be 5
        "$($p['m6@x.test'].State) $((Get-SearchSummary -Progress $p).Checked)" | Should -Be 'NotChecked 5'
    }

    Context 'an invitation is found, and the search ends before the calendars were read for its entry' {
        BeforeAll {
            $script:Invite = { param([string]$Key) [PSCustomObject]@{ ItemId = "inv$Key"; ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = $Key; Exact = $true } }
            $script:Fresh = { $script:P = New-SearchProgress -Mailbox $script:List; $script:C = New-SearchControl -Mailbox $script:List -Progress $script:P }
            $script:Whole = { Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $script:P -Control $script:C }
            $script:Told = { "$($script:C.Checked) $((Get-SearchSummary -Progress $script:P).Checked) $($script:P['m1@x.test'].Kind)" }
        }
        BeforeEach {
            & $script:Fresh
            Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; $r.Kind = $r.Reason = ''; if ($Address -eq 'm6@x.test' -and -not $Condition.MeetingKey) { $r.Found = @(& $script:Invite 'SK==') }; $r }
        }

        It 'Stop after the last mailbox: only the one with the invitation is checked, and asking twice changes nothing' {
            $c = $script:C
            $c.Condition = New-SearchCondition -Subject 's'
            Step-MailboxSearch -Connection $script:Connection -Control $c -Progress $script:P
            $c.Checked | Should -Be 6
            Stop-SearchControl -Control $c -Progress $script:P
            & $script:Told | Should -Be '1 1 Waiting'
            Stop-SearchControl -Control $c -Progress $script:P
            & $script:Told | Should -Be '1 1 Waiting'
            $c.Known -join ',' | Should -Be 'SK=='
        }

        It 'the job is stopped while it puts the mailboxes back: the window does it to the end' {
            $c = $script:C
            $c.Condition = New-SearchCondition -Subject 's'
            Step-MailboxSearch -Connection $script:Connection -Control $c -Progress $script:P
            $script:Break = $true
            Mock Reset-CalendarCheck { $script:Break = $false; $script:P['m1@x.test'].State = 'NotChecked'; $script:P['m1@x.test'].Kind = 'Waiting'; throw 'pipeline stopped' } -ParameterFilter { $script:Break }
            { Stop-SearchControl -Control $c -Progress $script:P } | Should -Throw 'pipeline stopped'
            Stop-SearchControl -Control $c -Progress $script:P
            & $script:Told | Should -Be '1 1 Waiting'
        }

        It 'stopped between the two rounds: the numbers that were told stay' {
            Mock New-SearchCondition { Stop-SearchControl -Control $script:C -Progress $script:P; $script:AtStop = & $script:Told; @{ MeetingKey = $MeetingKey } } -ParameterFilter { $MeetingKey }
            & $script:Whole
            "$script:AtStop, $(& $script:Told), $($script:C.Again) $($script:C.Queue.Count)" | Should -Be '1 1 Waiting, 1 1 Waiting, False 0'
        }

        It 'lost: <How>' -TestCases @(@{ How = 'too many messages' }, @{ How = 'a thread fails' }) {
            if ($How -eq 'too many messages') {
                $most = $script:SearchMostMessages
                $script:SearchMostMessages = 0
                try { & $script:Whole } finally { $script:SearchMostMessages = $most }
                $script:C.Lost | Should -BeLike 'more than 0 messages were found*'
                $script:C.Queue.Count | Should -Be 0
            } else {
                Mock Invoke-Worker { foreach ($k in @($script:P.Keys)) { $r = Search-EwsMailbox -Connection $script:Connection -Address $k -HasArchive $false -Condition $script:C.Condition; Save-MailboxResult -Control $script:C -Progress $script:P -Key $k -Result $r }; throw 'broken' }
                { Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $script:P -Control $script:C -AtOnce 2 -Init @{} } | Should -Throw 'broken'
            }
            & $script:Told | Should -Be '1 1 Waiting'
        }

        It 'all of many invitations are looked for, none twice' {
            $script:Asked = @()
            Mock Search-EwsMailbox { if ($Address -eq 'm1@x.test') { $script:Asked += @($Condition.MeetingKey) }; $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; $r.Kind = ''; if ($Address -eq 'm6@x.test' -and -not $Condition.MeetingKey) { $r.Found = @(foreach ($i in 101..250) { & $script:Invite "K$i" }) }; $r }
            & $script:Whole
            "$($script:Asked.Count) $(@($script:Asked | Select-Object -Unique).Count) $(& $script:Told)" | Should -Be '150 150 6 6 '
        }

        It 'a row that was whole says that its mailbox is not read to the end any more' {
            $r = New-MailboxResult -Address 'm1@x.test'; $r.State = 'Checked'; $r.Kind = ''; $r.Found = @([PSCustomObject]@{ ItemId = 'x'; ItemClass = 'IPM.Note' }); $r.Rows = @([PSCustomObject]@{ State = 'exact'; RowLevel = '' }, [PSCustomObject]@{ State = ''; RowLevel = '' })
            $script:P['m1@x.test'] = $r
            $script:P['m6@x.test'].Found = @(& $script:Invite 'SK==')
            Stop-SearchControl -Control $script:C -Progress $script:P
            @($r.Rows | ForEach-Object { "$($_.State)|$($_.RowLevel)" }) -join ',' | Should -Be 'exact; not all of the mailbox was read|Warning,not all of the mailbox was read|Warning'
        }
    }

    It 'three mailboxes that never answer do not keep Continue from the others, also when tracking names them' {
        $many = @(foreach ($i in 1..12) { [PSCustomObject]@{ Address = "b$i@x.test"; HasArchive = $false } })
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; if ($Address -in 'b3@x.test', 'b4@x.test', 'b5@x.test') { $r.Kind = 'TimedOut' } else { $r.State = 'Checked'; $r.Kind = '' }; $r }
        $p = New-SearchProgress -Mailbox $many
        $rest = $many
        $told = foreach ($try in 1, 2) {
            if ($try -eq 2) { $rest = @(Reset-UncheckedMailbox -Mailbox $many -Progress $p) }
            $c = New-SearchControl -Mailbox $rest -Progress $p
            Set-SearchFirst -Control $c -Address 'b3@x.test', 'b4@x.test', 'b5@x.test', 'b12@x.test'
            Search-EwsMailboxList -Connection $script:Connection -Mailbox $many -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
            "$($c.Checked)$($c.Lost -replace ' the server.*')"
        }
        $told -join ',' | Should -Be '0the server did not answer for three mailboxes in a row,9the server did not answer for three mailboxes in a row'
    }

    It 'Continue comes to every mailbox: <Name>' -TestCases @(
        @{ Name = 'six silent ones side by side'; Dead = 3..8; Back = @(); Tries = 3; Want = '44' }
        @{ Name = 'three that stay silent do not hide three that answer later'; Dead = 3..5; Back = 6..8; Tries = 4; Want = '47' }
    ) {
        $many = @(foreach ($i in 1..50) { [PSCustomObject]@{ Address = "b$i@x.test"; HasArchive = $false } })
        $script:Silent = @($Dead + $Back | ForEach-Object { "b$_@x.test" })
        Mock Search-EwsMailbox { $r = New-MailboxResult -Address $Address; if ($Address -in $script:Silent) { $r.Kind = 'TimedOut' } else { $r.State = 'Checked'; $r.Kind = '' }; $r }
        $p = New-SearchProgress -Mailbox $many
        foreach ($try in 1..$Tries) {
            if ($try -eq $Tries) { $script:Silent = @($Dead | ForEach-Object { "b$_@x.test" }) }
            $rest = if ($try -eq 1) { $many } else { @(Reset-UncheckedMailbox -Mailbox $many -Progress $p) }
            $c = New-SearchControl -Mailbox $rest -Progress $p
            Search-EwsMailboxList -Connection $script:Connection -Mailbox $many -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        }
        "$($c.Checked)" | Should -Be $Want
    }

    It 'what stays from an earlier part keeps the age of that part: <Name>' -TestCases @(
        @{ Name = 'read whole now'; Old = 1; State = 'Checked'; Again = $false; Part = 2 }
        @{ Name = 'refused now, with a message from before'; Old = 1; State = 'NotChecked'; Again = $false; Part = 1 }
        @{ Name = 'refused now, nothing from before'; Old = 0; State = 'NotChecked'; Again = $false; Part = 2 }
        @{ Name = 'only the calendar was read again'; Old = 1; State = 'Checked'; Again = $true; Part = 1 }
    ) {
        $p = New-SearchProgress -Mailbox @([PSCustomObject]@{ Address = 'm1@x.test' })
        $p['m1@x.test'].Part = 1; $p['m1@x.test'].At = [datetime]'2026-01-01T05:00:00'
        if ($Old) { $p['m1@x.test'].Found = @([PSCustomObject]@{ ItemId = 'i1' }) }
        $c = New-SearchControl -Mailbox @() -Progress $p
        $c.Part = 2; $c.Again = $Again
        $r = New-MailboxResult -Address 'm1@x.test'; $r.State = $State; $r.Kind = $(if ($State -eq 'Checked') { '' } else { 'Refused' }); $r.At = [datetime]'2026-01-01T09:00:00'
        Save-MailboxResult -Control $c -Progress $p -Key 'm1@x.test' -Result $r
        $p['m1@x.test'].Part | Should -Be $Part
        # And the time of that reading: green names it
        $p['m1@x.test'].At.Hour | Should -Be $(if ($Again) { 5 } else { 9 })
    }

    It 'a job that ends after Continue has begun changes nothing any more' {
        $p = New-SearchProgress -Mailbox $script:List
        $old = New-SearchControl -Mailbox $script:List -Progress $p
        Stop-SearchControl -Control $old
        Stop-SearchControl -Control $old -Progress $p
        $new = New-SearchControl -Mailbox (Reset-UncheckedMailbox -Mailbox $script:List -Progress $p) -Progress $p
        $r = New-MailboxResult -Address 'm1@x.test'; $r.State = 'Checked'
        $r.Found = @([PSCustomObject]@{ ItemId = 'inv'; ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = 'SK=='; Exact = $true })
        Save-MailboxResult -Control $new -Progress $p -Key 'm1@x.test' -Result $r
        $r = New-MailboxResult -Address 'm2@x.test'; $r.State = 'Checked'
        Save-MailboxResult -Control $new -Progress $p -Key 'm2@x.test' -Result $r
        Stop-SearchControl -Control $old -Progress $p
        "$($new.Checked) $((Get-SearchSummary -Progress $p).Checked)" | Should -Be '2 2'
    }

    It 'after the calendars were read the rows still tell how well a message fits what was asked for' {
        Mock Search-EwsMailbox {
            $r = New-MailboxResult -Address $Address; $r.State = 'Checked'; $r.Kind = $r.Reason = ''
            if (-not $Condition.MeetingKey) {
                $n = $Address.Substring(1, 1)
                $item = @{ Mailbox = $Address; ItemId = "i$n"; FolderId = 'F1'; FolderPath = 'Inbox'; Type = 'Message'; Exact = $true; Cut = $n -eq '2'; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 's'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = '' }
                if ($n -eq '6') { $item.ItemClass = 'IPM.Schedule.Meeting.Request'; $item.MeetingKey = 'SK==' }
                $r.Found = @([PSCustomObject]$item)
            }
            $r
        }
        $p = New-SearchProgress -Mailbox $script:List
        $c = New-SearchControl -Mailbox $script:List -Progress $p
        Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -MessageId 'a@x.test') -Progress $p -Control $c
        $c.Again | Should -BeTrue
        "$($p['m1@x.test'].Rows[0].State)|$($p['m2@x.test'].Rows[0].State)" | Should -BeLike 'exact|not proven*'
    }

    It 'many invitations in many mailboxes: Stop does not hold the window' {
        $many = @(foreach ($i in 1..1000) { [PSCustomObject]@{ Address = "b$i@x.test"; HasArchive = $false } })
        $p = New-SearchProgress -Mailbox $many
        foreach ($i in 1..1000) { $r = $p["b$i@x.test"]; $r.State = 'Checked'; $r.Kind = ''; $r.Found = @([PSCustomObject]@{ ItemId = "i$i"; ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = "K$i"; Exact = $true }) }
        $c = New-SearchControl -Mailbox $many -Progress $p
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        Stop-SearchControl -Control $c -Progress $p
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 1
        "$($c.Checked) $($c.Known.Count)" | Should -Be '0 1000'
    }

    It 'one thread at a time' {
        $c = New-SearchControl -Mailbox $script:List -Progress (New-SearchProgress -Mailbox $script:List)
        $other = { $ps = [powershell]::Create(); try { $ps.AddScript('param($c) $in = [System.Threading.Monitor]::TryEnter($c.SyncRoot); if ($in) { [System.Threading.Monitor]::Exit($c.SyncRoot) }; $in').AddArgument($c).Invoke()[0] } finally { $ps.Dispose() } }
        "$(Invoke-SearchLocked $c { & $other }) $(& $other)" | Should -Be 'False True'
        { Invoke-SearchLocked $c { throw 'x' } } | Should -Throw 'x'
        & $other | Should -BeTrue -Because 'an error opens it too'
    }

    It 'one mailbox that the server does not answer for is a lost connection' {
        $box = @([PSCustomObject]@{ Address = 'a'; HasArchive = $true })
        $p = New-SearchProgress -Mailbox $box
        $c = New-SearchControl -Mailbox $box -Progress $p
        Mock Get-MailboxFact { [PSCustomObject]@{ Address = 'a@x.test'; HasArchive = $false } }
        Mock Search-EwsMailbox { New-MailboxResult -Address $Address -Kind TimedOut -Reason 'late' }
        Search-OneMailbox -Connection $script:Connection -Identity 'a' -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        $c.Lost | Should -Be 'the server did not answer'
    }

    It 'characters that a comparison by culture leaves out make another MessageId: U+<Code>' -TestCases @(@{ Code = '00AD' }, @{ Code = '200D' }, @{ Code = '0000' }, @{ Code = '212A' }) {
        $c = [char][Convert]::ToInt32($Code, 16)
        $id = 'ka@x.test'
        if ($Code -eq '212A') { $bad = "${c}a@x.test" } else { $bad = "ka$c@x.test" }
        "$(Test-MessageId -Text "<$bad>" -Id $id) $(Test-MessageId -Text $bad -Id $id) $(Test-MessageId -Text "x <$bad>" -Id $id) $(Test-MessageId -Text "x < KA@x.test >" -Id $id)" | Should -Be 'False False False True'
    }

    It 'too few mailboxes for three in a row: all silent is a lost connection too' {
        Mock Search-EwsMailbox { New-MailboxResult -Address $Address -Kind NoAnswer -Reason 'x' }
        $few = @($script:List | Select-Object -First 2)
        $p = New-SearchProgress -Mailbox $few
        $c = New-SearchControl -Mailbox $few -Progress $p
        Search-EwsMailboxList -Connection $script:Connection -Mailbox $few -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        $c.Lost | Should -Be 'the server did not answer'
    }

    It 'one mailbox: unknown to Exchange, and a connection that is gone' {
        $p = New-SearchProgress -Mailbox @([PSCustomObject]@{ Address = 'who'; HasArchive = $true })
        $c = New-SearchControl -Mailbox @([PSCustomObject]@{ Address = 'who'; HasArchive = $true }) -Progress $p
        Mock Get-MailboxFact { throw 'who was not found' }
        Search-OneMailbox -Connection $script:Connection -Identity 'who' -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        "$($p['who'].State) $($p['who'].Kind) $($p['who'].Reason) '$($c.Lost)'" | Should -Be "NotChecked NoMailbox who was not found ''"
        Mock Get-MailboxFact { throw 'no connection to the server x' }
        Search-OneMailbox -Connection $script:Connection -Identity 'who' -Condition (New-SearchCondition -Subject 's') -Progress $p -Control $c
        $c.Lost | Should -Be 'the connection to the Exchange server was lost'
    }

    It 'one mailbox: exact messages and the others in two lists, none longer than the table takes' {
        $box = @([PSCustomObject]@{ Address = 'a'; HasArchive = $true })
        $p = New-SearchProgress -Mailbox $box
        $c = New-SearchControl -Mailbox $box -Progress $p
        Mock Get-MailboxFact { [PSCustomObject]@{ Address = 'a@x.test'; HasArchive = $false } }
        & $script:NewBox
        Mock Send-EwsBytes { & $script:AnswerBox $Bytes }
        $script:Box.Items = @(foreach ($i in 1..3) { & $script:NewItem "e$i" 'F1' }) + @(& $script:NewItem 'n1' 'R1' '<aa@x.test>')
        Search-OneMailbox -Connection $script:Connection -Identity 'a' -Condition (New-SearchCondition -MessageId 'a@x.test') -Progress $p -Control $c -Most 2
        "$($c.MessageRows.Count) $($c.Messages) $($c.OtherRows[0].Match) $($c.OtherRows[0].Place) $($p['a'].State)" | Should -Be '2 3 another MessageId Recoverable Items Checked'
    }
}
