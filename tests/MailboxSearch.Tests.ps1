# Finding messages in a mailbox, and that a mailbox which was not read to its end is never clean

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Settings', 'Ews', 'MailboxSearch') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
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
    It 'a MessageId gets its brackets and loses its spaces: without them Exchange finds nothing and says nothing' {
        foreach ($t in 'a@x.test', '<a@x.test>', "  <a@x.test> ") { (New-SearchCondition -MessageId $t).MessageId | Should -BeExactly '<a@x.test>' }
    }

    It 'refuses <Name>' -TestCases @(
        @{ Name = 'nothing at all'; With = @{} }, @{ Name = 'a time alone'; With = @{ ReceivedFrom = [datetime]'2026-12-01' } }, @{ Name = 'an attachment alone'; With = @{ HasAttachment = $true } }
        @{ Name = 'two MessageIds in one'; With = @{ MessageId = '<a@x> <b@x>' } }, @{ Name = 'a line break'; With = @{ Subject = "a`nb" } }, @{ Name = 'an end before the start'; With = @{ Subject = 'a'; ReceivedFrom = [datetime]'2026-12-02'; ReceivedBefore = [datetime]'2026-12-01' } }
        @{ Name = 'a key that is none'; With = @{ MeetingKey = '?' } }
    ) { { New-SearchCondition @With } | Should -Throw }

    It 'all conditions are joined with And, each with its field' {
        $c = New-SearchCondition -MessageId 'a@x.test' -Sender 'boss' -Subject 'pay' -ReceivedFrom ([datetime]::new(2026, 12, 1, 0, 0, 0, [DateTimeKind]::Utc)) -ReceivedBefore ([datetime]::new(2026, 12, 2, 0, 0, 0, [DateTimeKind]::Utc)) -HasAttachment $true
        $x = (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition $c).Document
        @(Get-EwsNode $x '//m:Restriction/t:And/*' | ForEach-Object { $_.LocalName }) -join ',' | Should -Be 'IsEqualTo,Contains,Or,IsGreaterThanOrEqualTo,IsLessThan,IsEqualTo'
        @(Get-EwsNode $x '//m:Restriction/t:And/*/t:FieldURI' | ForEach-Object { $_.FieldURI }) -join ',' | Should -Be 'message:InternetMessageId,item:Subject,item:DateTimeReceived,item:DateTimeReceived,item:HasAttachments'
        @(Get-EwsNode $x '//t:Constant' | ForEach-Object { $_.Value } | Select-Object -Unique) -join ',' | Should -Be '<a@x.test>,pay,boss,2026-12-01T00:00:00Z,2026-12-02T00:00:00Z,true'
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
        $script:Box.Asked | Should -Contain 'FindItem F1 4'
        $script:Box.Mailbox | Select-Object -Unique | Should -Be 'a@x.test'
    }

    It 'the server gives less than a page: what is behind it is read too' {
        $script:Box.Limit = 1
        $script:Box.Items = @(foreach ($i in 1..3) { & $script:NewItem "I$i" 'F1' })
        & $script:Short (& $script:Look) | Should -Be 'Checked||I1,I2,I3'
    }

    It 'without the message it is clean; without an archive none is asked for' {
        & $script:Short (& $script:Look) | Should -Be 'Checked||'
        @($script:Box.Asked | Where-Object { $_ -like '*archive*' }).Count | Should -Be 0
        $null = & $script:Look -HasArchive $true
        @($script:Box.Asked | Where-Object { $_ -like 'FindFolder archive*' }).Count | Should -Be 2
    }

    It 'more folders than fit into one request' {
        $script:EwsParents = 2
        $script:Box.Items = @(& $script:NewItem 'I1' 'f2')
        try { & $script:Short (& $script:Look) | Should -Be 'Checked||I1' } finally { $script:EwsParents = 100 }
        # Two for the lists of folders, two for the mailbox with its three folders, one for Recoverable Items
        $script:Box.Mailbox.Count | Should -Be 5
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

    It 'texts of a mail stay texts' {
        $evil = "=cmd|' /C calc'!A0 `$(throw 'run') <b>&amp;"
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '<a@x.test>' '' 'IPM.Note' $evil)
        $f = (& $script:Look).Found[0]
        $f.Subject | Should -BeExactly $evil
        $f.Subject | Should -BeOfType [string]
        "$($f.SenderName) $($f.SenderAddress) $($f.SearchKey) $($f.Received.ToString('s')) $($f.Received.Kind)" | Should -Be '=N s@x.test U0s= 2026-12-24T01:02:03 Utc'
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
        & $script:Short $r | Should -Be $Want
        $r.Reason | Should -Not -BeNullOrEmpty
        (Get-SearchSummary -Progress @{ a = $r }).Clean | Should -BeFalse
    }

    It 'a folder fails after its first page: what was found is kept, the mailbox is not read' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..5) { & $script:NewItem "I$i" 'F1' })
        $script:Box.Fail = @{ 'FindItem F1' = { param($o) if ($o -ge 2) { 'ErrorInternalServerError' } } }
        $r = & $script:Look
        & $script:Short $r | Should -Be 'NotChecked|Partial|I1,I2'
        $r.Reason | Should -Be 'mailbox: \Inbox: ErrorInternalServerError: text'
    }

    It 'a mail goes away between two pages: the one that has moved up in its place is not lost' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..4) { & $script:NewItem "I$i" 'F1' })
        $script:Box.Fail['FindItem F1'] = { param($Offset) if ($Offset -eq 2) { $script:Box.Items = @($script:Box.Items | Where-Object { $_.Id -ne 'I1' }) } }
        & $script:Short (& $script:Look) | Should -Be 'Checked||I2,I3,I4'
    }

    It 'mail comes in between two pages: read again; when it never stops: not read' {
        $script:Box.Limit = 2
        $script:Box.Items = @(foreach ($i in 1..3) { & $script:NewItem "I$i" 'F1' })
        $script:More = 1
        $script:Box.Fail = @{ 'FindItem F1' = { param($o) if ($o -ge 2 -and $script:More-- -gt 0) { $script:Box.Items = @(& $script:NewItem "N$($script:More + 100)" 'F1') + $script:Box.Items }; $null } }
        $r = & $script:Look
        "$($r.State) $(@($r.Found).Count)" | Should -Be 'Checked 4'
        $script:More = 1000
        & $script:Short (& $script:Look) | Should -BeLike 'NotChecked|Partial|*'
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

Describe 'Many mailboxes' {
    BeforeAll {
        $script:List = @(foreach ($i in 1..6) { [PSCustomObject]@{ Address = "m$i@x.test"; HasArchive = $false } })
        $script:Run = { $p = New-SearchProgress -Mailbox $script:List; Search-EwsMailboxList -Connection $script:Connection -Mailbox $script:List -Condition (New-SearchCondition -Subject 's') -Progress $p; $p }
    }

    It 'each is in the result from the start, as not read' {
        $s = Get-SearchSummary -Progress (New-SearchProgress -Mailbox $script:List)
        "$($s.Mailboxes) $($s.Checked) $($s.NotChecked) $($s.Clean)" | Should -Be '6 0 6 False'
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
}
