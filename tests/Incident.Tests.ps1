# What a search says (docs/design.md, section 3), message tracking, the list of mailboxes, and
# several threads in one job

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:Item = {
        param([hashtable]$With = @{})
        $i = @{ Mailbox = 'a@x.test'; ItemId = 'I1'; FolderId = 'F1'; FolderPath = 'Inbox'; Type = 'Message'; Exact = $true; Cut = $false; InArchive = $false; InRecoverable = $false; Received = [datetime]::new(2026, 12, 24, 1, 2, 3, [DateTimeKind]::Utc); SenderName = 'Boss'; SenderAddress = 's@x.test'; Subject = 'S'; Size = 2049; HasAttachment = $true; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = '' }
        foreach ($k in $With.Keys) { $i[$k] = $With[$k] }
        [PSCustomObject]$i
    }
    $script:ById = @{ MessageId = 'a@x.test' }
    $script:Rows = { param([int]$N) @(foreach ($i in 1..$N) { [PSCustomObject]@{ Address = "m$i@x.test"; HasArchive = $false } }) }
    $script:Result = { param([string]$Address, [string]$State = 'Checked', [array]$Found = @(), [array]$NotExact = @(), [string]$Reason) $r = New-MailboxResult -Address $Address; $r.State = $State; $r.Kind = if ($State -eq 'Checked') { '' } else { 'Refused' }; $r.Reason = $Reason; $r.Found = $Found; $r.NotExact = $NotExact; Set-ResultRow -Result $r -Condition $script:ById; $r }
}

Describe 'The state of a search' {
    It '<Name>: <Want>' -TestCases @(
        @{ Name = 'before'; Phase = 'Draft'; Want = 'Draft|Not searched yet||False|False|Continue|False' }
        @{ Name = 'running'; Phase = 'Running'; Got = @{ Checked = 812; Messages = 9; With = 8 }; Want = 'Searching|Checked 812 of 5000 mailboxes, found 9|Working|True|False|Continue|False' }
        @{ Name = 'stopped'; Phase = 'Ended'; Broken = $true; Got = @{ Checked = 1000 }; Want = 'Search stopped|Search not finished: 4000 mailboxes not checked|Warning|False|True|Continue|False' }
        @{ Name = 'stopped with messages'; Phase = 'Ended'; Broken = $true; Got = @{ Checked = 4999; Messages = 2; With = 1 }; Want = 'Search stopped|Search not finished: 1 mailbox not checked|Warning|False|True|Continue|False' }
        @{ Name = 'stopped when all were read'; Phase = 'Ended'; Broken = $true; Got = @{ Checked = 5000 }; Want = 'Nothing found|Not found in 5000 mailboxes||False|False|Retry unchecked|False' }
        @{ Name = 'nothing'; Phase = 'Ended'; Got = @{ Checked = 5000 }; Want = 'Nothing found|Not found in 5000 mailboxes||False|False|Retry unchecked|False' }
        @{ Name = 'nothing in a list with doubt'; Phase = 'Ended'; Doubt = $true; Got = @{ Checked = 5000 }; Want = 'Nothing found|Not found in 5000 mailboxes|Warning|False|False|Retry unchecked|False' }
        @{ Name = 'nothing, some not read'; Phase = 'Ended'; Got = @{ Checked = 4997 }; Want = 'Nothing found, incomplete|Not found in 4997 mailboxes, 3 could not be checked|Warning|False|True|Retry unchecked|False' }
        @{ Name = 'similar only'; Phase = 'Ended'; Got = @{ Checked = 5000; Similar = 1; SimilarWith = 1 }; Want = 'Nothing found, similar only|Not found, but 1 message in 1 mailbox has a MessageId that contains this one|Warning|False|False|Retry unchecked|True' }
        @{ Name = 'found'; Phase = 'Ended'; Got = @{ Checked = 5000; Messages = 11; With = 9 }; Want = 'Found|11 messages in 9 mailboxes|Working|False|False|Retry unchecked|False' }
        @{ Name = 'found, some not read'; Phase = 'Ended'; Got = @{ Checked = 4997; Messages = 1; With = 1 }; Want = 'Found, incomplete|1 message in 1 mailbox, 3 could not be checked|Warning|False|True|Retry unchecked|False' }
    ) {
        $count = @{ Checked = 0; Messages = 0; With = 0; Similar = 0; SimilarWith = 0 }
        if ($Got) { foreach ($k in @($Got.Keys)) { $count[$k] = $Got[$k] } }
        $v = Get-SearchState -Phase $Phase -Total 5000 -Count $count -Interrupted:([bool]$Broken) -Doubt:([bool]$Doubt)
        "$($v.State)|$($v.Text)|$($v.Level)|$($v.CanStop)|$($v.CanContinue)|$($v.ContinueText)|$($v.CanShowSimilar)" | Should -Be $Want
    }

    It 'the lines below name the id that was searched for, and all that the state leaves out' {
        $c = @{ Checked = 1; Messages = 2; With = 1; Similar = 3; SimilarWith = 1; Recoverable = 1; Cut = 1; Again = $false }
        $text = Get-SearchDetail -View ([PSCustomObject]@{ State = 'Search stopped' }) -Condition (New-SearchCondition -MessageId ' <a@x.test>') -Count $c -Where '5 mailboxes.' -Reason 'why so'
        $text | Should -Be "Searched for: MessageId a@x.test. 5 mailboxes.`nWhy: why so`nFound so far: 2 messages in 1 mailbox; in Recoverable Items: 1 message; 1 message not proven: the server shows only the beginning of the MessageId; 3 messages with a similar MessageId, listed apart"
    }

    It 'a cut MessageId is only named when no MessageId was searched for: there is nothing to prove' {
        $c = @{ Checked = 1; Messages = 1; With = 1; Similar = 0; Cut = 1 }
        Get-SearchDetail -View ([PSCustomObject]@{ State = 'Found' }) -Condition (New-SearchCondition -Subject 's') -Count $c -Where 'w' | Should -BeLike "*`n1 message with a MessageId of which the server shows only the beginning"
        (ConvertTo-MessageRow -Item @(& $script:Item @{ Cut = $true }) -Condition @{}).Match | Should -Be 'MessageId cut'
        (ConvertTo-MessageRow -Item @(& $script:Item) -Condition @{}).Match | Should -Be ''
    }

    It 'the zone is in a file in every row, on the page once' {
        $i = & $script:Item
        $zone = $i.Received.ToLocalTime().ToString('zzz')
        $p = @{ 'a@x.test' = (& $script:Result 'a@x.test' 'Checked' @($i)) }
        $plain = $i.Received.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss')
        "$((ConvertTo-MessageRow -Item @($i) -Condition @{}).Received)|$((New-DeliveryRow -Recipient 'a' -Time $i.Received).Delivered)" | Should -Be "$plain|$plain"
        @(ConvertTo-SearchExport -Progress $p -Condition $script:ById -Show Found)[0].Received | Should -BeLike "* $zone"
        Get-ZoneText | Should -Be "Times: $([System.TimeZoneInfo]::Local.DisplayName)"
    }

    It 'conditions in words, the times with their zone' {
        $from = [datetime]::new(2026, 12, 1, 0, 0, 0, [DateTimeKind]::Local)
        Format-SearchCondition (New-SearchCondition -Sender 'boss' -Subject 'pay' -ReceivedFrom $from) | Should -Be "sender contains 'boss'; subject contains 'pay'; received from $($from.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
    }
}

Describe 'Rows of the tables' {
    It 'a message: place, size, attachment and how well it fits: <Name>' -TestCases @(
        @{ Name = 'exact'; With = @{}; Want = 'Mailbox|exact|' }, @{ Name = 'archive'; With = @{ InArchive = $true }; Want = 'Archive|exact|' }, @{ Name = 'recoverable'; With = @{ InRecoverable = $true }; Want = 'Recoverable Items|exact|' }
        @{ Name = 'both'; With = @{ InArchive = $true; InRecoverable = $true }; Want = 'Archive, Recoverable Items|exact|' }, @{ Name = 'cut'; With = @{ Cut = $true }; Want = 'Mailbox|not proven: MessageId cut|Warning' }
        @{ Name = 'another'; With = @{ Exact = $false }; Want = 'Mailbox|another MessageId|Warning' }, @{ Name = 'meeting'; With = @{ Type = 'Meeting' }; Want = 'Mailbox|calendar entry of the invitation|' }
    ) {
        $r = ConvertTo-MessageRow -Item @(& $script:Item $With) -Condition $script:ById
        "$($r.Place)|$($r.Match)|$($r.RowLevel)" | Should -Be $Want
        "$($r.SizeKB) $($r.Attachments) $($r.From)" | Should -Be '3 yes Boss <s@x.test>'
    }

    It 'messages of a mailbox by folder, folders that differ in case only stay two, with the last time' {
        $late = [datetime]::new(2026, 12, 25, 0, 0, 0, [DateTimeKind]::Utc)
        $r = & $script:Result 'a@x.test' 'Checked' @((& $script:Item), (& $script:Item @{ ItemId = 'I2'; Received = $late }), (& $script:Item @{ ItemId = 'I3'; FolderId = 'f1'; FolderPath = 'Other' }))
        @($r.Rows | ForEach-Object { "$($_.Folder) $($_.Messages) $($_.State)" }) -join ',' | Should -Be 'Inbox 2 exact,Other 1 exact'
        $r.Rows[0].Received | Should -Be (Format-LocalTime $late)
    }

    It 'a mailbox read in part says so in its rows' {
        $r = & $script:Result 'a@x.test' 'NotChecked' @(& $script:Item) @() 'gone'
        "$($r.Rows[0].State)|$($r.Rows[0].RowLevel)" | Should -Be 'exact; not all of the mailbox was read|Warning'
    }

    It 'each choice of the table and of the file; <Show>: <Want>' -TestCases @(
        @{ Show = 'Found'; Want = 'a exact'; File = 'a exact yes,c  no' }, @{ Show = 'NotChecked'; Want = 'c not checked: gone'; File = 'c  no' }
        @{ Show = 'Similar'; Want = 'b another MessageId'; File = 'b another MessageId yes,c  no' }
        @{ Show = 'All'; Want = 'a exact,b another MessageId,c not checked: gone,d checked, not found'; File = 'a exact yes,b another MessageId yes,c  no,d  yes' }
    ) {
        $p = [hashtable]::Synchronized(@{ a = (& $script:Result 'a' 'Checked' @(& $script:Item)); b = (& $script:Result 'b' 'Checked' @() @(& $script:Item @{ Exact = $false })); c = (& $script:Result 'c' 'NotChecked' @() @() 'gone'); d = (& $script:Result 'd') })
        $r = Get-MailboxRow -Progress $p -Show $Show
        @($r.Rows | ForEach-Object { "$($_.Mailbox) $($_.State)" }) -join ',' | Should -Be $Want
        $r.Total | Should -Be $r.Rows.Count
        @(ConvertTo-SearchExport -Progress $p -Condition $script:ById -Show $Show | ForEach-Object { "$($_.Mailbox) $($_.Match) $($_.Checked)" }) -join ',' | Should -Be $File
        $few = Get-MailboxRow -Progress $p -Show All -Most 1
        "$($few.Rows.Count) $($few.Total)" | Should -Be '1 4'
        (Get-MailboxRow -Progress $p -Show All -Address 'd').Total | Should -Be 1
        (Get-MailboxRow -Progress $p -Show All -Address @()).Total | Should -Be 0
    }

    It 'problems of mailboxes by reason, with the server; the address in the text does not split them' {
        $p = @{}
        foreach ($i in 1..7) { $p["m$i"] = & $script:Result "m$i" 'NotChecked' @() @() "m$i refused" }
        $p['ok'] = & $script:Result 'ok'
        $r = @(Get-UncheckedProblem -Progress $p -Server 'ews' -Reason 'stopped')
        $r.Count | Should -Be 2
        "$($r[0].Server) $($r[0].Reason)$($r[0].Text)|$($r[1].Server) $($r[1].Reason)$($r[1].Text) $($r[1].Detail)" | Should -Be 'ews stopped|ews the mailbox refused 7 mailboxes: m1, m2, m3, m4, m5 and 2 more'
    }

    It 'find similar takes the address and the longest part of a subject without control characters' {
        $r = Get-SimilarCondition -Sender ' <s@x.test> ' -Subject "ab`tlonger part"
        "$($r.Sender)|$($r.Subject)" | Should -Be 's@x.test|longer part'
        { New-SearchCondition -Sender $r.Sender -Subject $r.Subject } | Should -Not -Throw
    }
}

Describe 'Message tracking' {
    BeforeAll {
        $script:Event = { param([string]$To, [string]$Sender = 's@x.test', [int]$Minute = 0) [PSCustomObject]@{ Recipients = @($To -split ','); Timestamp = [datetime]::new(2026, 12, 24, 5, $Minute, 0); MessageId = '<a@x.test>'; Sender = $Sender; MessageSubject = 'S' } }
        $script:Ask = Get-TrackingAsk -Condition (New-SearchCondition -MessageId 'a@x.test')
        function Get-MessageTrackingLog { [CmdletBinding()] param($MessageId, $Sender, $MessageSubject, $Start, $End, $Server, $EventId, $ResultSize) }
    }

    It 'asks by <Name>' -TestCases @(
        @{ Name = 'MessageId'; C = @{ MessageId = 'a@x.test'; Sender = 'boss' }; Want = 'MessageId=<a@x.test>||' }
        @{ Name = 'address and subject'; C = @{ Sender = 's@x.test'; Subject = 'pay' }; Want = 'MessageSubject=pay,Sender=s@x.test||' }
        @{ Name = 'a part of the address with a subject'; C = @{ Sender = 'boss'; Subject = 'pay' }; Want = 'MessageSubject=pay|boss|' }
        @{ Name = 'a part of the address alone: not possible'; C = @{ Sender = 'boss' }; Want = '||Tracking needs*' }
        @{ Name = 'a name that cannot be in an address: not possible'; C = @{ Sender = 'Big Boss'; Subject = 'pay' }; Want = '||Tracking knows only*' }
    ) {
        $a = Get-TrackingAsk -Condition (New-SearchCondition @C)
        "$(@($a.With.Keys | Sort-Object | ForEach-Object { "$_=$($a.With[$_])" }) -join ',')|$($a.SenderPart)|$($a.Why)" | Should -BeLike $Want
    }

    It 'the time goes out as the time of this computer' {
        $from = [datetime]::new(2026, 12, 1, 0, 0, 0, [DateTimeKind]::Local)
        $a = Get-TrackingAsk -Condition (New-SearchCondition -Subject 's' -ReceivedFrom $from -ReceivedBefore $from.AddDays(1))
        "$($a.With.Start -eq $from) $($a.With.Start.Kind) $($a.With.End -eq $from.AddDays(1))" | Should -Be 'True Local True'
    }

    It 'a list cut by the limit is noticed, exactly the limit is not cut' {
        $script:N = 4
        Mock Get-MessageTrackingLog { foreach ($i in 1..([math]::Min($script:N, $ResultSize))) { & $script:Event "m$i@x.test" } }
        $r = Read-TrackingLog -Server 'EX1' -Ask $script:Ask -Limit 3
        "$($r.Rows.Count) $($r.Limit)" | Should -Be '3 True'
        $script:N = 3
        (Read-TrackingLog -Server 'EX1' -Ask $script:Ask -Limit 3).Limit | Should -BeFalse
        Should -Invoke Get-MessageTrackingLog -ParameterFilter { $EventId -eq 'DELIVER' -and $Server -eq 'EX1' } -Times 2 -Exactly
    }

    It 'a part of the sender is compared here, and each recipient has a row' {
        Mock Get-MessageTrackingLog { & $script:Event 'a@x.test,b@x.test' 'BOSS@evil.test'; & $script:Event 'c@x.test' 'other@x.test' }
        $r = Read-TrackingLog -Server 'EX1' -Ask (Get-TrackingAsk -Condition (New-SearchCondition -Sender 'boss' -Subject 's'))
        $r.Rows.Recipient -join ',' | Should -Be 'a@x.test,b@x.test'
    }

    It 'a server that does not answer is named, the others are asked all the same' {
        Mock Get-MessageTrackingLog { if ($Server -eq 'EX2') { throw 'EX2 was not found' }; if ($Server -eq 'EX3') { Write-Warning 'log is old' }; & $script:Event 'a@x.test' }
        $c = New-TrackingControl -Server 'EX1', 'EX2', 'EX3'
        Step-TrackingRead -Control $c -Ask $script:Ask
        "$($c.Done) $(@($c.Servers.Values | ForEach-Object { $_.State }) -join ',')" | Should -Be '3 Read,Failed,Read'
        $v = Get-TrackingView -Phase Ended -Control $c -Ask $script:Ask
        "$($v.Text)|$($v.Level)" | Should -Be 'INCOMPLETE: no answer from EX2|Warning'
        @(Get-TrackingProblem -Control $c | ForEach-Object { "$($_.Kind) $($_.Server) $($_.Reason)$($_.Text)" }) -join ',' | Should -Be 'Incomplete EX2 EX2 was not found,Warning EX3 log is old'
        @(Merge-TrackingRow -Control $c).Count | Should -Be 1
    }

    It 'after Stop no server is asked and nothing is written' {
        Mock Get-MessageTrackingLog { $script:C.Stop = $true; & $script:Event 'a@x.test' }
        $script:C = New-TrackingControl -Server 'EX1', 'EX2'
        Step-TrackingRead -Control $script:C -Ask $script:Ask
        "$($script:C.Done) $($script:C.Servers['EX1'].State)" | Should -Be '0 Waiting'
        Should -Invoke Get-MessageTrackingLog -Times 1 -Exactly
    }

    It 'the head: a limit, unknown servers, what is missing' {
        $c = New-TrackingControl -Server 'EX1'
        $c.Servers['EX1'].State = 'Read'
        (Get-TrackingView -Phase Ended -Control $c -Ask $script:Ask).Text | Should -Be 'All 1 servers have answered, asked for this MessageId'
        $v = Get-TrackingView -Phase Ended -Control $c -Ask $script:Ask -Missing 2
        "$($v.Text)|$($v.Level)" | Should -Be '2 delivered, but not found in the mailbox. All 1 servers have answered, asked for this MessageId|Warning'
        $c.Servers['EX1'].Limit = $true
        (Get-TrackingView -Phase Ended -Control $c -Ask $script:Ask -ServersError 'x').Text | Should -Be 'INCOMPLETE: only a part from EX1; the other servers are not known'
    }

    It 'a delivery against the search: <Name>' -TestCases @(
        @{ Name = 'found'; To = 'alias@x.test'; Want = 'found|False' }, @{ Name = 'gone'; To = 'b@x.test'; Want = 'delivered, but not found in the mailbox|True' }
        @{ Name = 'could not be read'; To = 'c@x.test'; Want = 'the mailbox could not be checked|False' }, @{ Name = 'no mailbox of the list'; To = 'far@x.test'; Want = 'not among the searched mailboxes|False' }
        @{ Name = 'waiting'; To = 'w@x.test'; Want = 'not searched yet|False' }
    ) {
        $map = @{ 'alias@x.test' = 'a@x.test'; 'b@x.test' = 'b@x.test'; 'c@x.test' = 'c@x.test'; 'w@x.test' = 'w@x.test' }
        $p = @{ 'a@x.test' = (& $script:Result 'a@x.test' 'Checked' @(& $script:Item)); 'b@x.test' = (& $script:Result 'b@x.test'); 'c@x.test' = (& $script:Result 'c@x.test' 'NotChecked'); 'w@x.test' = (New-MailboxResult -Address 'w@x.test') }
        $row = New-DeliveryRow -Recipient $To -Time ([datetime]'2026-12-24') -MessageId '<a@x.test>'
        $r = Set-DeliveryState -Row $row -Map $map -Progress $p -Running
        "$($r.Rows[0].State)|$($r.Missing -eq 1)" | Should -Be $Want
        # After a stop its turn does not come any more, but nothing was tried either
        if ($Name -eq 'waiting') { (Set-DeliveryState -Row $row -Map $map -Progress $p).Rows[0].State | Should -Be 'the mailbox was not searched' }
        if ($Name -eq 'found') { $row.MessageId = '<other@x.test>'; (Set-DeliveryState -Row $row -Map $map -Progress $p).Missing | Should -Be 1 }
    }

    It 'a delivery whose message is there, but <Name>' -TestCases @(
        @{ Name = 'only in Recoverable Items'; Items = @(@{ InRecoverable = $true }); Want = 'found only in Recoverable Items|Warning|0' }
        @{ Name = 'with a cut MessageId'; Items = @(@{ Cut = $true }, @{ InRecoverable = $true }); Want = 'found, not proven: MessageId cut|Warning|0' }
        @{ Name = 'also in a folder'; Items = @(@{ InRecoverable = $true }, @{}); Want = 'found||0' }
    ) {
        $p = @{ 'a@x.test' = (& $script:Result 'a@x.test' 'Checked' @(foreach ($i in $Items) { & $script:Item $i })) }
        foreach ($byId in $true, $false) {
            $r = Set-DeliveryState -Row (New-DeliveryRow -Recipient 'a@x.test' -Time ([datetime]'2026-12-24') -MessageId '<a@x.test>') -Map @{ 'a@x.test' = 'a@x.test' } -Progress $p -ById:$byId
            "$($r.Rows[0].State)|$($r.Rows[0].RowLevel)|$($r.Missing)" | Should -Be $Want
        }
    }

    It 'not found means only the message when nothing but its MessageId was asked for' {
        $day = [datetime]'2026-12-01'
        @(@{ MessageId = 'a@x.test' }, @{ MessageId = 'a@x.test'; Subject = 's' }, @{ MessageId = 'a@x.test'; Sender = 's' }, @{ MessageId = 'a@x.test'; ReceivedFrom = $day }, @{ MessageId = 'a@x.test'; ReceivedBefore = $day } | ForEach-Object { $with = $_; (Get-MissingText (New-SearchCondition @with)) -replace '.*not found ' }) -join ',' | Should -Be 'in the mailbox,with all conditions,with all conditions,with all conditions,with all conditions'
    }

    It 'the servers can be read while a thread writes' {
        $c = New-TrackingControl -Server @(1..40 | ForEach-Object { "EX$_" })
        $ps = [powershell]::Create()
        $end = New-Object System.Threading.ManualResetEvent $false
        $null = $ps.AddScript('param($c, $e) $r = [PSCustomObject]@{ Server = "x"; State = "Read"; Error = ""; Limit = $false; Rows = @() }; $i = 0; while (-not $e.WaitOne(0)) { foreach ($n in 1..200) { $i++; [System.Threading.Monitor]::Enter($c.SyncRoot); try { $c.Servers["EX$(1 + $i % 40)"] = $r } finally { [System.Threading.Monitor]::Exit($c.SyncRoot) } } }').AddArgument($c).AddArgument($end)
        $h = $ps.BeginInvoke()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try { while ($sw.Elapsed.TotalSeconds -lt 3) { $null = Merge-TrackingRow -Control $c; $null = @(Get-TrackingProblem -Control $c); $null = Get-TrackingView -Phase Ended -Control $c -Ask $script:Ask } }
        finally { $null = $end.Set(); $null = $ps.EndInvoke($h); $ps.Dispose() }
    }

    It 'thousands of deliveries: no call for each of them, the missing one first' {
        # With a call for each row 5000 of them held the window for three seconds
        Mock Test-MessageId { throw 'called' }
        $map = @{}; $p = @{}
        $rows = @(foreach ($i in 1..500) {
            $a = "u$i@x.test"; $map[$a] = $a; $p[$a] = & $script:Result $a 'Checked' @(if ($i -ne 400) { $f = & $script:Item; $f.MessageId = '<a@x.test>'; $f })
            New-DeliveryRow -Recipient $a -Time ([datetime]'2026-12-24') -MessageId '<a@x.test>'
        })
        $r = Set-DeliveryState -Row $rows -Map $map -Progress $p
        "$($r.Rows.Count) $($r.Missing) $($r.Rows[0].Recipient)" | Should -Be '500 1 u400@x.test'
    }
}

Describe 'The list of mailboxes' {
    BeforeAll {
        $script:Box = { param([string]$A, $Archive = [guid]::Empty, [string[]]$More = @()) [PSCustomObject]@{ PrimarySmtpAddress = $A; Guid = 'G'; ArchiveGuid = $Archive; EmailAddresses = @("SMTP:$A") + $More } }
        function Get-Mailbox { [CmdletBinding()] param($Identity, $ResultSize, [switch]$IgnoreDefaultScope, $OrganizationalUnit) }
    }

    It 'takes all of them, of all domains, with archive and other addresses; a warning is kept' {
        Mock Get-Mailbox { & $script:Box 'a@x.test' ([guid]::NewGuid()) 'smtp:alias@x.test', 'x500:/o=x'; Write-Warning 'one object is corrupt'; & $script:Box 'b@x.test' }
        $l = Read-MailboxList
        "$(@($l.Rows | ForEach-Object { "$($_.Address) $($_.HasArchive)" }) -join ',')|$($l.Map['ALIAS@x.test'])|$($l.Warnings -join ',')" | Should -Be 'a@x.test True,b@x.test False|a@x.test|one object is corrupt'
        Should -Invoke Get-Mailbox -ParameterFilter { $ResultSize -eq 'Unlimited' -and $IgnoreDefaultScope -and -not $OrganizationalUnit } -Times 1 -Exactly
        $null = Read-MailboxList -Unit 'x.test/Staff'
        Should -Invoke Get-Mailbox -ParameterFilter { $OrganizationalUnit -eq 'x.test/Staff' } -Times 1 -Exactly
    }

    It 'a mailbox without an address stays in the list' {
        Mock Get-Mailbox { [PSCustomObject]@{ PrimarySmtpAddress = ''; Guid = 'G7'; ArchiveGuid = $null; EmailAddresses = $null } }
        (Read-MailboxList).Rows[0].Address | Should -Be 'G7'
    }

    It 'a connection that broke while the list came in is no list' {
        Mock Get-Mailbox { & $script:Box 'a@x.test' }
        Mock Get-ServerLink { [PSCustomObject]@{ Answered = $false; Reason = 'cut' } }
        { Read-MailboxList -Link @{} } | Should -Throw 'the list was not read to its end: cut'
        Mock Get-ServerLink { [PSCustomObject]@{ Answered = $true; Reason = '' } }
        (Read-MailboxList -Link @{}).Rows.Count | Should -Be 1
    }

    It 'the quarantine is left out by any of its addresses, and named' {
        $l = [PSCustomObject]@{ Rows = @(& $script:Rows 3); Map = @{ 'q@x.test' = 'm2@x.test' } }
        $r = Select-SearchMailbox -List $l -Quarantine 'q@x.test'
        "$(@($r.Rows | ForEach-Object { $_.Address }) -join ',') $($r.Left)" | Should -Be 'm1@x.test,m3@x.test m2@x.test'
        (Select-SearchMailbox -List $l -Quarantine 'none@x.test').Rows.Count | Should -Be 3
        (Select-SearchMailbox -List $l).Rows.Count | Should -Be 3
    }
}

Describe 'Several threads in one job' {
    BeforeAll {
        $script:Dir = Join-Path $TestDrive 'worklib'
        $null = New-Item -ItemType Directory $script:Dir
        $script:Init = { param([string]$Text) @{ Script = [scriptblock]::Create("param(`$ExchangeReSearchRemoteModule, `$ExchangeReSearchLink) $Text"); Parameters = @{ ExchangeReSearchRemoteModule = '' } } }
    }

    It 'run at the same time, each in a runspace of its own' {
        $t = [hashtable]::Synchronized(@{ In = 0; Most = 0; Ids = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList)) })
        $init = & $script:Init 'function Do-Part { param($T) [System.Threading.Monitor]::Enter($T.SyncRoot); $T.In++; if ($T.In -gt $T.Most) { $T.Most = $T.In }; [System.Threading.Monitor]::Exit($T.SyncRoot); $null = $T.Ids.Add([runspace]::DefaultRunspace.InstanceId); $n = 0; while ($T.Most -lt 3 -and $n++ -lt 200) { Start-Sleep -Milliseconds 50 } }'
        Invoke-Worker -Count 3 -Command 'Do-Part' -Parameters @{ T = $t } -Init $init
        "$($t.Most) $(@($t.Ids | Select-Object -Unique).Count)" | Should -Be '3 3'
    }

    It 'a thread that fails is told after the others have ended' {
        $t = [hashtable]::Synchronized(@{ N = 0; Done = 0 })
        $init = & $script:Init 'function Do-Part { param($T) [System.Threading.Monitor]::Enter($T.SyncRoot); $me = ++$T.N; [System.Threading.Monitor]::Exit($T.SyncRoot); if ($me -eq 1) { throw "first" }; Start-Sleep -Milliseconds 300; $T.Done++ }'
        { Invoke-Worker -Count 2 -Command 'Do-Part' -Parameters @{ T = $t } -Init $init } | Should -Throw 'first'
        $t.Done | Should -Be 1
    }

    It 'stopping the job stops its threads' {
        $t = [hashtable]::Synchronized(@{ N = 0 })
        $init = & $script:Init 'function Do-Part { param($T) while ($true) { $T.N++; Start-Sleep -Milliseconds 20 } }'
        $ps = [powershell]::Create()
        try {
            $null = $ps.AddScript('param($File, $T, $Init) . $File; Invoke-Worker -Count 2 -Command Do-Part -Parameters @{ T = $T } -Init $Init').AddArgument((Join-Path $script:RepoRoot 'lib/Workers.ps1')).AddArgument($t).AddArgument($init)
            $null = $ps.BeginInvoke()
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            while ($t.N -lt 5 -and $sw.Elapsed.TotalSeconds -lt 20) { Start-Sleep -Milliseconds 50 }
            $t.N | Should -BeGreaterThan 4
            $ps.Stop()
            $n = $t.N
            Start-Sleep -Milliseconds 300
            $t.N | Should -Be $n
        } finally { $ps.Dispose() }
    }
}
