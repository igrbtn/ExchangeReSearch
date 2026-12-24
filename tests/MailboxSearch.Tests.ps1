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
    It 'of a MessageId the text inside of its brackets is looked for: <Given>' -TestCases @(@{ Given = 'a@x.test' }, @{ Given = '  <a@x.test> ' }, @{ Given = '<<a@x.test>>' }, @{ Given = '<a@x.test' }) {
        $x = (New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test' -Parent 'F1' -Condition (New-SearchCondition -MessageId $Given)).Document
        @(Get-EwsNode $x '//t:Contains[@ContainmentMode="Substring" and @ContainmentComparison="IgnoreCase"]/t:Constant' | ForEach-Object { $_.Value }) -join '|' | Should -BeExactly 'a@x.test'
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

    It 'however the sender has written the MessageId, it is found, and a longer one is not' {
        $all = '<a@x.test>', 'a@x.test', '<<a@x.test>>', '<a@x.test', '< A@X.test >', '(c)<a@x.test>', '<ba@x.test>', '<a@x.test.y>', '<b.a@x.test>', '<a@x.testa>', '<a@xxtest>'
        $n = 0
        $script:Box.Items = @(foreach ($m in $all) { $n++; & $script:NewItem "I$n" 'F1' $m })
        foreach ($given in 'a@x.test', '<a@x.test>', '<<a@x.test>>') { & $script:Short (& $script:Look @{ MessageId = $given }) | Should -Be 'Checked||I1,I2,I3,I4,I5,I6' }
        # FindItem gives only 255 characters of a long one
        $long = "$('l' * 300)@x.test"
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' "<$long>")
        $script:Box.Tamper = { param($t) $t.Replace("&lt;$long&gt;", "&lt;$('l' * 254)") }
        & $script:Short (& $script:Look @{ MessageId = $long }) | Should -Be 'Checked||I1'
        $script:Box.Tamper = $null
        # Characters that mean something in a pattern
        $script:Box.Items = @(& $script:NewItem 'I1' 'F1' '<a+b(1)$[x@x.test>')
        & $script:Short (& $script:Look @{ MessageId = 'a+b(1)$[x@x.test' }) | Should -Be 'Checked||I1'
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
}
