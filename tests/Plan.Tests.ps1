# The plan of a deletion: what comes into it, what refuses it, and until when it may be used

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    . (Join-Path $PSScriptRoot 'EwsStandIns.ps1')
    $script:Item = {
        param([string]$Id = 'i1', [hashtable]$With = @{})
        $i = [PSCustomObject]@{ Mailbox = 'a@x.test'; Type = 'Message'; InArchive = $false; InRecoverable = $false; FolderPath = '\Inbox'; FolderId = 'F1'; ItemId = $Id; ItemClass = 'IPM.Note'; Exact = $true; MessageId = '<a@x.test>'; Cut = $false; SearchKey = 'U0s='; MeetingKey = ''; Organizer = ''; Subject = 'Pay "now"'; SenderName = 'S'; SenderAddress = 's@x.test'; Received = [datetime]::SpecifyKind([datetime]'2026-12-24T01:02:03', 'Utc'); HasAttachment = $false; Size = 2049 }
        foreach ($k in $With.Keys) { $i.$k = $With[$k] }
        $i
    }
    # A search that has ended: address -> Found, NotExact, Bad
    $script:Search = {
        param([System.Collections.Specialized.OrderedDictionary]$Box)
        $script:Mailbox = @(foreach ($a in $Box.Keys) { [PSCustomObject]@{ Address = $a; HasArchive = $false; Fact = $(if ($Box[$a].Fact) { $Box[$a].Fact } else { & $script:Fact }) } })
        $script:Progress = New-SearchProgress -Mailbox $script:Mailbox
        foreach ($a in $Box.Keys) {
            $r = $script:Progress[$a]
            $r.Found = @(foreach ($i in $Box[$a].Found) { $i.Mailbox = $a; $i }); $r.NotExact = @(foreach ($i in $Box[$a].NotExact) { $i.Mailbox = $a; $i })
            if ($Box[$a].Bad) { $r.Kind = 'Refused'; $r.Reason = $Box[$a].Bad } else { $r.State = 'Checked'; $r.Kind = $r.Reason = '' }
        }
        $script:Control = New-SearchControl -Mailbox @() -Progress $script:Progress
    }
    $script:Fact = { param([string]$Hold = 'no', [string]$Guid = 'g1') [PSCustomObject]@{ Guid = $Guid; Type = 'UserMailbox'; Hold = $Hold; HoldKind = $(if ($Hold -eq 'yes') { 'litigation hold' } else { '' }); Archive = 'no'; Dn = "CN=$Guid"; Why = $(if ($Hold -eq 'not known') { 'no answer' } else { '' }); Alias = @() } }
    $script:Facts = [ordered]@{ incident = 'INC-2026-0001'; plan = 1; made = '2026-12-24T09:00:00.000Z'; until = '2026-12-24T09:15:00.000Z'; uptime = 1000.5; computer = 'PC1'; operator = 'D\op'; server = 'EX1'; ews = 'mail.x.test'; quarantine = 'q@x.test'; condition = (ConvertTo-ConditionFact -Condition (New-SearchCondition -MessageId 'a@x.test')); text = 'MessageId a@x.test' }
    $script:Content = { param([hashtable]$With = @{}) $a = @{ Condition = (New-SearchCondition -MessageId 'a@x.test'); With = $script:Facts }; foreach ($k in $With.Keys) { $a[$k] = $With[$k] }; New-PlanContent -Mailbox $script:Mailbox -Progress $script:Progress -Fact @{} @a }
    # Parts of a search: number -> hours ago
    $script:Part = { param([hashtable]$Hours) $p = @{}; foreach ($n in $Hours.Keys) { $t = Format-UtcTime ([datetime]::UtcNow.AddHours(-$Hours[$n])); $p["$n"] = [PSCustomObject]@{ search = $n; started = $t; ended = $t; uptime = (Get-UptimeSec) - 3600 * $Hours[$n]; computer = [Environment]::MachineName } }; $p }
    $script:Counts = { param($Content) ($Content.Fact.counts.GetEnumerator() | Where-Object Value | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ' ' }
    $script:Rows = { param($Content) $Content.Line | ConvertFrom-Json }
}

Describe 'What comes into a plan' {
    It 'every message with its ids, every mailbox with its properties, and numbers that add up' {
        & $script:Search ([ordered]@{
            'a@x.test' = @{ Found = @((& $script:Item 'i1' @{ ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = 'K1'; Organizer = 'S@x.test' }), (& $script:Item 'I1' @{ InArchive = $true; FolderPath = '\Old' })); Fact = (& $script:Fact 'yes' 'gA') }
            'b@x.test' = @{ Found = @(& $script:Item 'i2' @{ Type = 'Meeting'; ItemClass = 'IPM.Appointment'; MessageId = ''; MeetingKey = 'K1'; Organizer = 's@x.test' }); Bad = 'archive: refused' }
            'c@x.test' = @{ NotExact = @(& $script:Item 'i3' @{ Exact = $false }) }
            'd@x.test' = @{ Bad = 'no answer' }
            'e@x.test' = @{ Found = @((& $script:Item 'i4' @{ InRecoverable = $true }), (& $script:Item 'i5' @{ Type = 'Other' }), (& $script:Item 'i6' @{ Cut = $true })) }
            'f@x.test' = @{ Found = @(& $script:Item 'i7'); Fact = (& $script:Fact 'not known') }
        })
        $p = & $script:Content
        & $script:Counts $p | Should -Be 'messages=4 mailboxes=3 onHold=1 holdNotKnown=1 scope=6 read=4 notRead=2 similar=1 heldBack=1 recoverable=1 notMail=1 calendar=1'
        $rows = @(& $script:Rows $p)
        (@($rows | Where-Object t -EQ 'item' | ForEach-Object { "$($_.no):$($_.itemId)" }) -join ' ') | Should -BeExactly '1:i1 2:I1 3:i2 4:i7'
        $one = @($rows | Where-Object t -EQ 'item')[1]
        "$($one.mailbox)|$($one.folderId)|$($one.folder)|$($one.archive)|$($one.messageId)|$($one.searchKey)|$($one.subject)|$($one.sender)|$(Format-UtcTime (ConvertTo-UtcTime $one.received))" | Should -Be 'a@x.test|F1|\Old|True|<a@x.test>|U0s=|Pay "now"|s@x.test|2026-12-24T01:02:03.000Z'
        (@($rows | Where-Object t -EQ 'mailbox' | ForEach-Object { "$($_.address -replace '@.*')/$($_.guid)/$($_.type)/$($_.hold)/$($_.archive)/$($_.state)/$($_.reason)/$($_.messages)" }) -join ' ') | Should -Be 'a/gA/UserMailbox/yes/no/read//2 b/g1/UserMailbox/no/no/not read/archive: refused/1 c/g1/UserMailbox/no/no/read//0 d/g1/UserMailbox/no/no/not read/no answer/0 e/g1/UserMailbox/no/no/read//0 f/g1/UserMailbox/not known/no/read//1'
        (@($rows | Where-Object t -EQ 'skipped' | ForEach-Object { "$($_.itemId) $($_.skip)" }) -join ', ') | Should -Be 'i4 in Recoverable Items, i5 not mail, i6 held back'
        @($rows | Where-Object skip -EQ 'held back')[0].why | Should -Be 'only the beginning of its MessageId is known: the whole header was not read'
    }

    It 'a mailbox without a tick is named, and so are its messages' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') }; 'b@x.test' = @{ Found = @((& $script:Item 'i2'), (& $script:Item 'i3')); Bad = 'part' } })
        $p = & $script:Content @{ Exclude = @('B@X.test') }
        & $script:Counts $p | Should -Be 'messages=1 mailboxes=1 scope=2 read=1 leftOut=1 leftOutMessages=2 leftOutNotRead=1'
        @(& $script:Rows $p | Where-Object address -EQ 'b@x.test')[0].state | Should -Be 'left out'
        @(& $script:Rows $p | Where-Object itemId -In 'i2', 'i3').Count | Should -Be 0
    }

    It 'is refused as a whole: <Name>' -TestCases @(
        @{ Name = 'not exact'; Item = @{ Exact = $false }; Say = '*another MessageId*no plan was made' }
        @{ Name = 'exact not known'; Item = @{ Exact = $null }; Say = '*another MessageId*no plan was made' }
        @{ Name = 'without ItemId'; Item = @{ ItemId = '' }; Say = '*without its id*no plan was made' }
        @{ Name = 'without FolderId'; Item = @{ FolderId = '' }; Say = '*without its id*no plan was made' }
        @{ Name = 'the same message twice'; Item = @{ ItemId = 'i1' }; Say = '*twice*' }
    ) {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') }; 'b@x.test' = @{ Found = @(& $script:Item 'i2' $Item) } })
        { & $script:Content } | Should -Throw $Say
        # Also when the operator has left that mailbox out
        { & $script:Content @{ Exclude = @('b@x.test') } } | Should -Throw $Say
    }

    It 'is refused when nothing is left, with what was left aside: <Name>' -TestCases @(
        @{ Name = 'recoverable'; Item = @{ InRecoverable = $true }; Out = @(); Say = '*no message for a plan: 1 in Recoverable Items*' }
        @{ Name = 'cut'; Item = @{ Cut = $true }; Out = @(); Say = '*no message for a plan: 1 held back*' }
        @{ Name = 'left out'; Item = @{}; Out = @('a@x.test'); Say = '*no message for a plan: all mailboxes with a message are left out' }
    ) {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1' $Item) } })
        { & $script:Content @{ Exclude = $Out } } | Should -Throw $Say
    }

    It 'a message that is not the one searched for refuses the plan, whoever has called it exact' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') } })
        { & $script:Content @{ Condition = (New-SearchCondition -MessageId 'zzz@x.test') } } | Should -Throw '*is not the one that was searched for: its MessageId is <a@x.test>*'
        # The whole header counts, not that the id is somewhere in it
        foreach ($other in '<a@x.test> <b@x.test>', '<b.a@x.test>', '<a@x.test.b>') {
            & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1' @{ MessageId = $other }) } })
            { & $script:Content } | Should -Throw "*its MessageId is $other. No plan was made*" -Because $other
        }
        # Without a MessageId in the conditions there is nothing to compare
        { & $script:Content @{ Condition = (New-SearchCondition -Subject 'Pay') } } | Should -Not -Throw
    }

    It 'a calendar entry comes in only when the sender of the invitation has called the meeting: <Name>' -TestCases @(
        @{ Name = 'the same'; Invite = @{}; Entry = @{}; In = 1; Say = '' }
        @{ Name = 'the key of a meeting of somebody else'; Invite = @{ Organizer = 'evil@y.test' }; Entry = @{}; In = 0; Say = 'the meeting was called by boss@x.test, and the invitation is from evil@y.test' }
        @{ Name = 'organizer not known'; Invite = @{}; Entry = @{ Organizer = '' }; In = 0; Say = 'who has called this meeting is not known' }
        @{ Name = 'sender not known'; Invite = @{ Organizer = '' }; Entry = @{}; In = 0; Say = 'no invitation that was found for certain belongs to it' }
        @{ Name = 'another key'; Invite = @{ MeetingKey = 'k1' }; Entry = @{}; In = 0; Say = 'no invitation that was found for certain belongs to it' }
        @{ Name = 'only the answer of a guest'; Invite = @{ ItemClass = 'IPM.Schedule.Meeting.Resp.Pos' }; Entry = @{}; In = 0; Say = 'no invitation that was found for certain belongs to it' }
        @{ Name = 'an invitation that is not proven'; Invite = @{ Cut = $true }; Entry = @{}; In = 0; Say = 'no invitation that was found for certain belongs to it' }
        @{ Name = 'a cancellation'; Invite = @{ ItemClass = 'IPM.Schedule.Meeting.Canceled' }; Entry = @{}; In = 1; Say = '' }
    ) {
        $request = @{ ItemClass = 'IPM.Schedule.Meeting.Request'; MeetingKey = 'K1'; Organizer = 'boss@x.test' }; foreach ($k in $Invite.Keys) { $request[$k] = $Invite[$k] }
        $own = @{ Type = 'Meeting'; ItemClass = 'IPM.Appointment'; MessageId = ''; MeetingKey = 'K1'; Organizer = 'BOSS@x.test'; Subject = 'Board' }; foreach ($k in $Entry.Keys) { $own[$k] = $Entry[$k] }
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @((& $script:Item 'i1' $request), (& $script:Item 'i5')) }; 'b@x.test' = @{ Found = @(& $script:Item 'i2' $own) } })
        $p = & $script:Content
        "$($p.Fact.counts.calendar) $($p.Fact.counts.calendarHeld)" | Should -Be "$In $(1 - $In)"
        $rows = @(& $script:Rows $p)
        @($rows | Where-Object { $_.t -eq 'item' -and $_.itemId -ceq 'i2' }).Count | Should -Be $In
        $held = @($rows | Where-Object { $_.t -eq 'skipped' -and $_.itemId -ceq 'i2' })
        "$($held.skip)|$($held.why)|$($held.subject)" | Should -Be $(if ($In) { '||' } else { "calendar entry held back|$Say|Board" })
        "$(@($rows | Where-Object address -EQ 'b@x.test')[0].calendar)" | Should -Be "$In"
    }

    It 'is refused when only entries of other meetings are left, and says so' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1' @{ Type = 'Meeting'; MessageId = ''; MeetingKey = 'K'; Organizer = 'x@x.test' }) } })
        { & $script:Content } | Should -Throw '*1 calendar entry of a meeting that somebody else has called'
    }

    It 'never takes messages of the quarantine, nor a list that does not add up' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') } })
        { & $script:Content @{ Quarantine = 'A@x.test' } } | Should -Throw '*is the quarantine mailbox*'
        $script:Mailbox += [PSCustomObject]@{ Address = 'q@x.test'; Fact = $null }; $script:Progress['q@x.test'] = New-MailboxResult -Address 'q@x.test'
        { & $script:Content @{ Quarantine = 'q@x.test' } } | Should -Throw '*is the quarantine mailbox now*' -Because 'without a message, and also left out'
        { & $script:Content @{ Quarantine = 'q@x.test'; Exclude = @('q@x.test') } } | Should -Throw '*is the quarantine mailbox now*'
        { & $script:Content } | Should -Not -Throw
        $script:Progress['z@x.test'] = New-MailboxResult -Address 'z@x.test'
        { & $script:Content } | Should -Throw '*does not add up*'
    }
}

Describe 'Properties of the mailboxes' {
    BeforeAll {
        $script:Raw = { param([hashtable]$With = @{}, [string[]]$Without = @()) $m = [ordered]@{ PrimarySmtpAddress = 'a@x.test'; ExchangeGuid = 'g1'; RecipientTypeDetails = 'UserMailbox'; LitigationHoldEnabled = $false; InPlaceHolds = @(); ComplianceTagHoldApplied = $false; DelayHoldApplied = $false; ArchiveGuid = [guid]::Empty; DistinguishedName = 'CN=a'; EmailAddresses = @('SMTP:a@x.test', 'smtp:b@x.test', 'x500:/o=1') }; foreach ($k in $With.Keys) { $m[$k] = $With[$k] }; foreach ($k in $Without) { $m.Remove($k) }; [PSCustomObject]$m }
    }

    It 'a hold of any kind counts, and what did not come is not known, never no: <Name>' -TestCases @(
        @{ Name = 'nothing'; With = @{}; Without = @(); Hold = 'no'; Kind = ''; Archive = 'no' }
        @{ Name = 'litigation'; With = @{ LitigationHoldEnabled = $true }; Without = @(); Hold = 'yes'; Kind = 'litigation hold'; Archive = 'no' }
        @{ Name = 'in place'; With = @{ InPlaceHolds = @('cld1') }; Without = @(); Hold = 'yes'; Kind = 'in-place hold'; Archive = 'no' }
        @{ Name = 'taken out of a hold'; With = @{ InPlaceHolds = @('-mbx1') }; Without = @(); Hold = 'no'; Kind = ''; Archive = 'no' }
        @{ Name = 'label'; With = @{ ComplianceTagHoldApplied = $true }; Without = @(); Hold = 'yes'; Kind = 'retention label'; Archive = 'no' }
        @{ Name = 'delay'; With = @{ DelayHoldApplied = $true }; Without = @('InPlaceHolds'); Hold = 'yes'; Kind = 'delay hold'; Archive = 'no' }
        @{ Name = 'no value'; With = @{ LitigationHoldEnabled = $null }; Without = @(); Hold = 'not known'; Kind = ''; Archive = 'no' }
        @{ Name = 'no property'; With = @{}; Without = @('InPlaceHolds'); Hold = 'not known'; Kind = ''; Archive = 'no' }
        @{ Name = 'archive'; With = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111111' }; Without = @(); Hold = 'no'; Kind = ''; Archive = 'yes' }
        @{ Name = 'no word of an archive'; With = @{}; Without = @('ArchiveGuid', 'RecipientTypeDetails', 'ExchangeGuid'); Hold = 'no'; Kind = ''; Archive = 'not known' }
    ) {
        $f = ConvertTo-MailboxFact -Mailbox (& $script:Raw $With $Without)
        "$($f.Hold)|$($f.HoldKind)|$($f.Archive)|$($f.Alias -join ',')" | Should -Be "$Hold|$Kind|$Archive|a@x.test,b@x.test"
        [bool]$f.Why | Should -Be ($Hold -eq 'not known')
        if ($Without -contains 'ExchangeGuid') { "$($f.Guid) $($f.Type)" | Should -Be 'not known not known' }
    }

    Context 'read again for the plan' {
        BeforeEach {
            $script:Asked = @()
            function global:Get-Mailbox { param($Identity, [switch]$IgnoreDefaultScope, $ResultSize) $script:Asked += "$Identity$ResultSize $IgnoreDefaultScope"; & $script:Give $Identity }
            $script:Two = @(foreach ($a in 'a', 'b') { [PSCustomObject]@{ Address = "$a@x.test"; Fact = (& $script:Fact 'no' "g$a") } })
        }
        AfterEach { Remove-Item function:Get-Mailbox -ErrorAction SilentlyContinue }

        It 'one by one by the distinguished name; a refusal is not known, with its reason' {
            $script:Give = { param($Id) if ($Id -eq 'CN=gb') { throw 'access is denied' }; & $script:Raw @{ ExchangeGuid = 'ga'; LitigationHoldEnabled = $true } }
            $f = Read-PlanMailbox -Mailbox $script:Two
            $script:Asked -join '|' | Should -Be 'CN=ga True|CN=gb True'
            "$($f['a@x.test'].Hold)|$($f['b@x.test'].Hold)|$($f['b@x.test'].Archive)|$($f['b@x.test'].Guid)|$($f['b@x.test'].Why)" | Should -Be 'yes|not known|not known|gb|access is denied'
        }

        It 'more of them with one list; one that is not in it is not known' {
            $script:PlanSingleReads = 1
            try {
                $script:Give = { & $script:Raw @{ ExchangeGuid = 'ga' } }
                $f = Read-PlanMailbox -Mailbox $script:Two
                $script:Asked -join '|' | Should -Be 'Unlimited True'
                "$($f['a@x.test'].Hold)|$($f['b@x.test'].Hold)|$($f['b@x.test'].Why)" | Should -BeLike 'no|not known|*not in the list*'
            } finally { $script:PlanSingleReads = 50 }
        }

        It 'another mailbox with this address refuses the plan' {
            $script:Give = { & $script:Raw @{ ExchangeGuid = 'other' } }
            { Read-PlanMailbox -Mailbox $script:Two } | Should -Throw '*a@x.test is another mailbox now*'
        }

        It 'a mailbox that has lost the address refuses the plan: <Name>' -TestCases @(@{ Name = 'one by one'; Most = 50 }, @{ Name = 'with one list'; Most = 1 }) {
            $script:PlanSingleReads = $Most
            try {
                $script:Give = { param($Id) $b = $Id -ne 'CN=ga'; & $script:Raw @{ ExchangeGuid = 'ga'; EmailAddresses = @('SMTP:new@x.test', 'x500:a@x.test') } }
                { Read-PlanMailbox -Mailbox $script:Two } | Should -Throw '*searched as a@x.test does not have this address any more*'
            } finally { $script:PlanSingleReads = 50 }
        }

        It 'addresses that did not come are not known, and so is the rest' {
            $script:Give = { param($Id) & $script:Raw @{ ExchangeGuid = $Id.Substring(3) } @('EmailAddresses') }
            $f = Read-PlanMailbox -Mailbox $script:Two
            "$($f['a@x.test'].Hold)|$($f['a@x.test'].Why)" | Should -Be 'not known|Exchange did not give the addresses of the mailbox'
        }

        It 'after the connection was cut no other mailbox is asked for' {
            $script:Give = { throw 'the session is gone' }
            Mock Test-ConnectionCut { $true }
            $f = Read-PlanMailbox -Mailbox $script:Two
            $script:Asked.Count | Should -Be 1
            "$($f['a@x.test'].Why)|$($f['b@x.test'].Why)|$($f['b@x.test'].Hold)" | Should -Be 'the session is gone|the session is gone|not known'
        }

        It 'without the cmdlet nothing is known' {
            Remove-Item function:Get-Mailbox
            Mock Get-Command {} -ParameterFilter { $Name -eq 'Get-Mailbox' }
            $f = Read-PlanMailbox -Mailbox $script:Two
            "$($f['a@x.test'].Hold)|$($f['a@x.test'].Why)" | Should -Be 'not known|this account has no right to Get-Mailbox'
        }
    }
}

Describe 'A MessageId that was cut' {
    BeforeEach {
        $script:Long = 'l' * 300 + '@x.test'
        $script:Seen = "<$($script:Long)>".Substring(0, 255)
        & $script:NewBox
        Mock Send-EwsBytes { & $script:AnswerBox $Bytes }
        $script:Conn = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'
        $script:Cond = New-SearchCondition -MessageId $script:Long
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @((& $script:Item 'w' @{ Cut = $true; MessageId = $script:Seen }), (& $script:Item 'o' @{ Cut = $true; MessageId = $script:Seen }), (& $script:Item 'g' @{ Cut = $true; MessageId = $script:Seen })) } })
        $script:Box.Items = @(foreach ($p in @('w', "<$($script:Long)>"), @('o', "<$('l' * 300)-other@x.test>"), @('g', 'gone')) { $i = & $script:NewItem $p[0] 'F1'; $i.Head = $p[1]; $i })
    }

    It 'the one that fits is proven, the other one is similar, one that cannot be read is held back with the reason' {
        $why = Confirm-CutMessage -Connection $script:Conn -Progress $script:Progress -Control $script:Control -Condition $script:Cond -Address 'a@x.test'
        $r = $script:Progress['a@x.test']
        (@($r.Found | ForEach-Object { "$($_.ItemId) $($_.Cut) $($_.MessageId.Length)" }) -join ',') | Should -Be 'w False 309,g True 255'
        (@($r.NotExact | ForEach-Object { "$($_.ItemId) $($_.Exact)" }) -join ',') | Should -Be 'o False'
        "$($script:Control.Messages) $($script:Control.Cut) $($script:Control.Similar)" | Should -Be '2 1 1'
        $p = & $script:Content @{ HeldWhy = $why; Condition = $script:Cond }
        & $script:Counts $p | Should -Be 'messages=1 mailboxes=1 scope=1 read=1 similar=1 heldBack=1'
        @(& $script:Rows $p | Where-Object skip -EQ 'held back')[0].why | Should -BeLike '*: ErrorItemNotFound*'
        $script:Box.Mailbox | Should -Be 'a@x.test'
        $script:Box.Asked -join ',' | Should -Be 'GetItem 3'
    }

    It 'a whole header that is only the beginning of the id is not the message' {
        Test-FullMessageId -Text "<$($script:Long.Substring(0, 260))>" -Id $script:Long | Should -BeFalse
        Test-MessageId -Text $script:Seen -Id $script:Long | Should -BeTrue
    }

    It 'without an answer everything stays held back' {
        Mock Send-EwsBytes { throw (New-EwsFailure -Kind Cut -Text 'broke') }
        $why = Confirm-CutMessage -Connection $script:Conn -Progress $script:Progress -Control $script:Control -Condition $script:Cond -Address 'a@x.test'
        "$($why['w'])|$(@($script:Progress['a@x.test'].Found | Where-Object Cut).Count)" | Should -Be 'broke|3'
        { & $script:Content @{ HeldWhy = $why; Condition = $script:Cond } } | Should -Throw '*3 held back*'
    }

    It 'the same header under the id of another message proves nothing' {
        $script:Box.Tamper = { param($t) $t.Replace('Id="w"', 'Id="W"') }
        $h = Read-EwsMessageId -Connection $script:Conn -Mailbox 'a@x.test' -ItemId 'w', 'o'
        "$($h['w'].Error)|$($h['o'].Error)" | Should -Be 'the server answered with another message|'
        $why = Confirm-CutMessage -Connection $script:Conn -Progress $script:Progress -Control $script:Control -Condition $script:Cond -Address 'a@x.test'
        $why['w'] | Should -Be 'the server answered with another message'
        @($script:Progress['a@x.test'].Found | Where-Object { $_.ItemId -ceq 'w' })[0].Cut | Should -BeTrue
    }

    It 'fewer answers than questions prove nothing for any of them' {
        $script:Box.Tamper = { param($t) $t -replace '<m:GetItemResponseMessage ResponseClass="Error">.*?</m:GetItemResponseMessage>' }
        $h = Read-EwsMessageId -Connection $script:Conn -Mailbox 'a@x.test' -ItemId 'w', 'o', 'g'
        foreach ($id in 'w', 'o', 'g') { "$($h[$id].Text)|$($h[$id].Error)" | Should -Be '|The server answered for 2 of 3 messages' }
    }

    It 'an answer for another message, or a header that begins otherwise, proves nothing' {
        $script:Box.Tamper = { param($t) $t.Replace('Id="w"', 'Id="x"').Replace('-other@x.test', '-other@y.test').Replace('&lt;lll', '&lt;mll') }
        $null = Confirm-CutMessage -Connection $script:Conn -Progress $script:Progress -Control $script:Control -Condition $script:Cond -Address 'a@x.test'
        @($script:Progress['a@x.test'].Found | Where-Object Cut).Count | Should -Be 3
    }

    It 'many go in several requests' {
        $script:Box.Items = @(1..150 | ForEach-Object { & $script:NewItem "i$_" 'F1' })
        (Read-EwsMessageId -Connection $script:Conn -Mailbox 'a@x.test' -ItemId @(1..150 | ForEach-Object { "i$_" })).Count | Should -Be 150
        $script:Box.Asked -join ',' | Should -Be 'GetItem 100,GetItem 50'
    }
}

Describe 'Until when a plan may be used' {
    BeforeAll {
        $script:Made = [datetime]::SpecifyKind([datetime]'2026-12-24T09:00:00', 'Utc')
        $script:Why = { param([hashtable]$With = @{}, [hashtable]$Fact = @{}) $f = [ordered]@{}; foreach ($k in $script:Facts.Keys) { $f[$k] = $script:Facts[$k] }; foreach ($k in $Fact.Keys) { $f[$k] = $Fact[$k] }; $a = @{ Now = $script:Made.AddMinutes(5); Uptime = 1300.5; Computer = 'PC1'; Operator = 'D\op'; Server = 'EX1'; Ews = 'mail.x.test'; Condition = (Get-ConditionKey $script:Facts.condition) }; foreach ($k in $With.Keys) { $a[$k] = $With[$k] }; Get-PlanReason -Fact ([PSCustomObject]$f) @a }
    }

    It 'is valid until its time is over, not a second longer' {
        & $script:Why | Should -BeNullOrEmpty
        & $script:Why @{ Now = $script:Made.AddSeconds(899); Uptime = 1899.5 } | Should -BeNullOrEmpty
        & $script:Why @{ Now = $script:Made.AddSeconds(900); Uptime = 1899.5 } | Should -Be "it was valid until $($script:Made.AddMinutes(15).ToLocalTime().ToString('HH:mm'))"
    }

    It 'the same quarantine mailbox is no reason' { & $script:Why @{ Quarantine = 'Q@x.test' } | Should -BeNullOrEmpty }

    It 'without a connection it can still be looked at' { & $script:Why @{ Server = ''; Ews = ''; Condition = '' } | Should -BeNullOrEmpty }

    It 'is out of date: <Name>' -TestCases @(
        @{ Name = 'the clock was set back, the time has run on'; With = @{ Uptime = 1900.6 }; Say = 'it was valid until*' }
        @{ Name = 'the clock was set back before it was made'; With = @{ Now = [datetime]::SpecifyKind([datetime]'2026-12-24T08:00:00', 'Utc') }; Say = 'the clock of this computer was changed*' }
        @{ Name = 'the clock was set back a little'; With = @{ Uptime = 1500.5 }; Say = 'the clock of this computer was changed*' }
        @{ Name = 'the computer was started again'; With = @{ Uptime = 60 }; Say = 'the computer was started again*' }
        @{ Name = 'started again long ago, clock set back'; With = @{ Uptime = 1010 }; Say = 'the clock of this computer was changed*' }
        @{ Name = 'another computer'; With = @{ Computer = 'PC2' }; Say = 'it was made on the computer PC1, and this is PC2' }
        @{ Name = 'another operator'; With = @{ Operator = 'D\other' }; Say = 'it was made by D\op, and you are D\other' }
        @{ Name = 'the same name in another domain'; With = @{ Operator = 'E\op' }; Say = 'it was made by D\op, and you are E\op' }
        @{ Name = 'another server'; With = @{ Server = 'EX2' }; Say = 'the window is connected to EX2, and it was made on EX1' }
        @{ Name = 'another EWS address'; With = @{ Ews = 'other.x.test' }; Say = 'mailboxes are read through other.x.test now*' }
        @{ Name = 'the computer was started again and has run for longer than then'; With = @{ Now = [datetime]::SpecifyKind([datetime]'2026-12-24T09:10:00', 'Utc'); Uptime = 100 }; Then = @{ uptime = 60 }; Say = 'the computer was started again since it was made' }
        @{ Name = 'other conditions'; With = @{ Condition = 'messageId=b@x.test' }; Say = 'the conditions of the search were changed' }
        @{ Name = 'another quarantine mailbox'; With = @{ Quarantine = 'a@x.test' }; Say = 'the quarantine mailbox is a@x.test now, and it was q@x.test' }
        @{ Name = 'no quarantine mailbox any more'; With = @{ Quarantine = '' }; Say = 'the quarantine mailbox is not set now, and it was q@x.test' }
    ) { & $script:Why $With $(if ($Then) { $Then } else { @{} }) | Should -BeLike $Say }

    It 'a plan without a proper time is never valid: <Name>' -TestCases @(@{ Name = 'none'; Fact = @{ until = '' } }, @{ Name = 'text'; Fact = @{ until = 'soon' } }, @{ Name = 'no uptime'; Fact = @{ uptime = $null } }, @{ Name = 'end before the beginning'; Fact = @{ until = '2026-12-24T08:00:00.000Z' } }) {
        & $script:Why @{} $Fact | Should -Be 'it does not say until when it is valid'
    }

    It 'conditions are the same after a file, and each of them counts' {
        $c = New-SearchCondition -Sender 'S' -Subject 'Pay "x"' -ReceivedFrom ([datetime]'2026-12-01') -ReceivedBefore ([datetime]'2026-12-02') -HasAttachment $true
        $key = Get-ConditionKey (ConvertTo-ConditionFact -Condition $c -Unit 'x/y')
        $back = ConvertTo-ConditionFact -Condition $c -Unit 'x/y' | ConvertTo-Json | ConvertFrom-Json
        Get-ConditionKey $back | Should -BeExactly $key
        Get-ConditionKey (ConvertTo-ConditionFact -Condition (ConvertFrom-ConditionFact $back) -Unit 'x/y') | Should -BeExactly $key
        foreach ($name in 'Sender', 'Subject', 'From', 'Before', 'HasAttachment') { $o = $c.Clone(); $o[$name] = $null; Get-ConditionKey (ConvertTo-ConditionFact -Condition $o -Unit 'x/y') | Should -Not -BeExactly $key -Because $name }
        Get-ConditionKey (ConvertTo-ConditionFact -Condition $c -Unit 'x') | Should -Not -BeExactly $key
    }
}

Describe 'How old a search may be for a plan' {
    BeforeEach {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') }; 'b@x.test' = @{}; 'c@x.test' = @{ Bad = 'refused' } })
        $n = 0; foreach ($a in 'a@x.test', 'b@x.test', 'c@x.test') { $n++; $script:Progress[$a].Part = $n }
    }

    It 'the oldest part that is still in use counts' {
        $age = Get-SearchAge -Progress $script:Progress -Parts (& $script:Part @{ 1 = 1; 2 = 3; 3 = 9 })
        [math]::Round($age.Seconds / 3600, 2) | Should -Be 3 -Because 'nothing of part 3 is used: its mailbox was not read'
        $script:Progress['c@x.test'].Found = @(& $script:Item 'i3')
        [math]::Round((Get-SearchAge -Progress $script:Progress -Parts (& $script:Part @{ 1 = 1; 2 = 3; 3 = 9 })).Seconds / 3600, 2) | Should -Be 9 -Because 'what was found in it is used'
    }

    It 'cannot be told: <Name>' -TestCases @(
        @{ Name = 'a part without its time'; Do = { param($p) $p.Remove('2') }; Say = 'when a part of this search was made is not known' }
        @{ Name = 'a time that is none'; Do = { param($p) $p['2'].started = 'soon' }; Say = 'when a part of this search was made is not known' }
        @{ Name = 'the clock was set back'; Do = { param($p) $p['2'].uptime -= 7200 }; Say = 'the clock of this computer was changed since the search' }
        @{ Name = 'it is of tomorrow'; Do = { param($p) $p['2'].started = $p['2'].ended = Format-UtcTime ([datetime]::UtcNow.AddDays(1)); $p['2'].computer = 'OTHER' }; Say = 'the clock of this computer was changed since the search' }
    ) {
        $p = & $script:Part @{ 1 = 1; 2 = 1; 3 = 1 }
        & $Do $p
        (Get-SearchAge -Progress $script:Progress -Parts $p).Wrong | Should -Be $Say
        { Assert-SearchAge -Progress $script:Progress -Parts $p -Hours 4 } | Should -Throw "*$Say. Search again"
    }

    It 'the longer one of the two times counts' {
        $p = & $script:Part @{ 1 = 1; 2 = 1; 3 = 1 }
        foreach ($k in $p.Keys) { $p[$k].uptime -= 40 }
        $s = (Get-SearchAge -Progress $script:Progress -Parts $p).Seconds
        $s | Should -BeGreaterOrEqual 3639
        $s | Should -BeLessThan 3660
    }

    It 'counts from the beginning of a part, not from its end' {
        $p = & $script:Part @{ 1 = 3; 2 = 3; 3 = 3 }
        foreach ($k in $p.Keys) { $p[$k].ended = Format-UtcTime ([datetime]::UtcNow) }
        [math]::Round((Get-SearchAge -Progress $script:Progress -Parts $p).Seconds / 3600, 2) | Should -Be 3
        $p['2'].started = Format-UtcTime ([datetime]::UtcNow.AddHours(-5)); $p['2'].uptime = (Get-UptimeSec) - 5 * 3600
        { Assert-SearchAge -Progress $script:Progress -Parts $p -Hours 4 } | Should -Throw 'The oldest part of this search began at *raise this limit in Settings: Search for a plan begun at most, hours ago'
    }

    It 'the computer and its clock: <Name>' -TestCases @(
        # The part began 3 h ago and ran for 10 min, the computer had been running for 10 min then
        @{ Name = 'started again, running for less time than then'; Uptime = 300; Back = 0; Hours = 3; Wrong = $false }
        @{ Name = 'started again, running for longer than then'; Uptime = 1800; Back = 0; Hours = 3; Wrong = $false }
        @{ Name = 'not started again'; Uptime = 600 + 3 * 3600; Back = 0; Hours = 3; Wrong = $false }
        @{ Name = 'not started again, set back'; Uptime = 600 + 3 * 3600; Back = 90; Hours = 3; Wrong = $true }
        @{ Name = 'started again, set back before the end of the search'; Uptime = 300; Back = 175; Hours = 0; Wrong = $true }
        @{ Name = 'started again long ago, set back before the end of the search'; Uptime = 3600; Back = 160; Hours = 0; Wrong = $true }
    ) {
        $now = [datetime]::UtcNow
        $p = & $script:Part @{ 1 = 3; 2 = 3; 3 = 3 }
        foreach ($k in $p.Keys) { $p[$k].started = Format-UtcTime $now.AddHours(-3); $p[$k].ended = Format-UtcTime $now.AddMinutes(-170); $p[$k].uptime = 600 }
        $age = Get-SearchAge -Progress $script:Progress -Parts $p -Now $now.AddMinutes(-$Back) -Uptime $Uptime
        [bool]$age.Wrong | Should -Be $Wrong
        if (-not $Wrong) { [math]::Round($age.Seconds / 3600, 2) | Should -Be $Hours }
    }

    It 'a plan: <Name>' -TestCases @(
        @{ Name = 'of a young search has its whole time'; Hours = 1; Minutes = 15 }
        @{ Name = 'is never valid beyond the limit'; Hours = 3.95; Minutes = 3 }
        @{ Name = 'is refused when the search is too old'; Hours = 4.01; Minutes = 0 }
    ) {
        Mock Read-PlanMailbox { @{} }
        $path = Join-Path $TestDrive "$([guid]::NewGuid().ToString('N')).jsonl"
        $make = { New-DeletionPlan -Path $path -Mailbox $script:Mailbox -Progress $script:Progress -Control $script:Control -Condition (New-SearchCondition -MessageId 'a@x.test') -Connection @{} -With ([ordered]@{ incident = 'I'; plan = 1 }) -Minutes 15 -Hours 4 -Parts (& $script:Part @{ 1 = 0; 2 = $Hours; 3 = 0 }) }
        if (-not $Minutes) { $make | Should -Throw 'The oldest part of this search began at *less than 4 hours ago. Search again*'; Should -Invoke Read-PlanMailbox -Times 0 -Exactly; return }
        $f = (& $make).Fact
        [math]::Round(((ConvertTo-UtcTime $f.until) - (ConvertTo-UtcTime $f.made)).TotalMinutes) | Should -Be $Minutes
        [math]::Round(((ConvertTo-UtcTime $f.made) - (ConvertTo-UtcTime $f.searched)).TotalHours, 1) | Should -Be ([math]::Round($Hours, 1))
        @(Get-PlanNumber -Fact $f | Where-Object Name -EQ 'Search begun')[0].Value | Should -BeLike '20*, * before the plan'
    }

    It 'the age reads as a person says it' { "$(Format-Age 59)|$(Format-Age 60)|$(Format-Age 3599)|$(Format-Age 7800)|$(Format-Age -5)" | Should -Be 'less than a minute|1 min|59 min|2 h 10 min|less than a minute' }
}

Describe 'The rows of section 3 that a plan has' {
    BeforeAll { $script:F = [PSCustomObject]@{ until = '2026-12-24T09:15:00.000Z'; counts = [PSCustomObject]@{ messages = 11; mailboxes = 9 } }; $script:At = ([datetime]::SpecifyKind([datetime]'2026-12-24T09:15:00', 'Utc')).ToLocalTime().ToString('HH:mm') }
    It 'Plan ready' { $v = Get-PlanState -Fact $script:F; "$($v.State)|$($v.Text)|$($v.Level)" | Should -BeExactly "Plan ready|11 messages in 9 mailboxes. Valid until $($script:At)|Working" }
    It 'Plan ready, one' { (Get-PlanState -Fact ([PSCustomObject]@{ until = $script:F.until; counts = [PSCustomObject]@{ messages = 1; mailboxes = 1 } })).Text | Should -BeExactly "1 message in 1 mailbox. Valid until $($script:At)" }
    It 'Plan ready is yellow when something is open: <Name>' -TestCases @(
        @{ Name = 'a mailbox was not read'; NotRead = 1; HeldBack = 0; Want = 'Warning' }
        @{ Name = 'a message is held back'; NotRead = 0; HeldBack = 1; Want = 'Warning' }
        @{ Name = 'nothing is open'; NotRead = 0; HeldBack = 0; Want = 'Working' }
        @{ Name = 'a mailbox was left out'; LeftOut = 1; Want = 'Warning' }
        @{ Name = 'something is not mail'; NotMail = 1; Want = 'Warning' }
        @{ Name = 'an entry of another meeting'; Calendar = 1; Want = 'Warning' }
        @{ Name = 'the list of mailboxes is in doubt'; Doubt = 'may not be complete'; Want = 'Warning' }
    ) {
        (Get-PlanState -Fact ([PSCustomObject]@{ until = $script:F.until; doubt = $Doubt; counts = [PSCustomObject]@{ messages = 1; mailboxes = 1; notRead = $NotRead; heldBack = $HeldBack; leftOut = $LeftOut; notMail = $NotMail; calendarHeld = $Calendar } })).Level | Should -Be $Want
    }
    It 'Plan expired' { $v = Get-PlanState -Fact $script:F -Reason 'the reason'; "$($v.State)|$($v.Text)|$($v.Level)" | Should -BeExactly 'Plan expired|The plan is out of date: the reason. Search again|Warning' }
}

Describe 'The file of a plan' {
    BeforeEach {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @((& $script:Item 'i1'), (& $script:Item 'i2' @{ FolderPath = '\Sent' })); Fact = (& $script:Fact 'yes') }; 'b@x.test' = @{ Found = @(& $script:Item 'i3' @{ Subject = '=1+1' }) }; 'c@x.test' = @{ Bad = 'refused' } })
        $script:Dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8)); $null = [System.IO.Directory]::CreateDirectory($script:Dir)
        $script:File = Join-Path $script:Dir 'plan-001.jsonl'
        $p = & $script:Content @{ Exclude = @('b@x.test') }
        $script:Sha = Write-IncidentFile -Path $script:File -Kind 'plan' -Fact $p.Fact -Line $p.Line
    }

    It 'the table has the mailboxes with a message, and the ticks of the plan' {
        $p = Read-DeletionPlan -Path $script:File -Sha256 $script:Sha
        (@($p.Table.Rows | ForEach-Object { "$($_['Include'])/$($_['Mailbox'])/$($_['Messages'])/$($_['Folder'])/$($_['Hold'])/$($_['Read'])/$($_['RowLevel'])/$($_['ReadLevel'])" }) -join ' ') | Should -Be 'True/a@x.test/2/\Inbox and 1 more/yes: litigation hold/yes/Warning/ False/b@x.test/1/\Inbox/no/yes//'
        $p.Table.Columns['Include'].DataType | Should -Be ([bool])
    }

    It 'a mailbox that was not read whole says so in its row, apart from its hold' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1'); Bad = 'archive: refused' } })
        $p = & $script:Content
        $file = Join-Path $script:Dir 'plan-003.jsonl'
        $row = (Read-DeletionPlan -Path $file -Sha256 (Write-IncidentFile -Path $file -Kind 'plan' -Fact $p.Fact -Line $p.Line)).Table.Rows[0]
        "$($row['Hold'])|$($row['RowLevel'])|$($row['Read'])|$($row['ReadLevel'])" | Should -Be 'no||not all: archive: refused|Warning'
    }

    It 'the numbers beside it have all that the table of section 4 names' {
        $n = @{}; foreach ($r in Get-PlanNumber -Fact (Read-DeletionPlan -Path $script:File).Fact) { $n[$r.Name] = $r.Value }
        "$($n.Messages)|$($n['Mailboxes with them'])|$($n['Mailboxes searched'])|$($n['On hold'])|$($n['Could not be checked'])|$($n['Left out by you'])|$($n['Similar, not in the plan'])|$($n['Held back, MessageId cut'])" | Should -Be '2|1|3|1, the hold copy stays|1|1 mailbox, 1 message|0|0'
        $n['Hold of the whole organization'] | Should -BeLike 'not known*'
    }

    It 'the exported list names what is not in the plan too' {
        $rows = @(ConvertTo-PlanExport -Path $script:File -Sha256 $script:Sha)
        (@($rows | ForEach-Object { "$($_.State)/$($_.Mailbox -replace '@.*')/$($_.Messages)" }) -join ' | ') | Should -Be 'in the plan/a/1 | in the plan/a/1 | left out by the operator/b/1 | could not be checked/c/0'
        $rows[0].Plan | Should -Be 'INC-2026-0001 plan 1'
        $rows[3].Reason | Should -Be 'refused'
    }

    It 'the exported list says when the plan was out of date, and of what time the search is' {
        $rows = @(ConvertTo-PlanExport -Path $script:File -Sha256 $script:Sha -Reason 'it was valid until 09:15')
        @($rows | Where-Object PlanState -CNE 'OUT OF DATE: it was valid until 09:15').Count | Should -Be 0
        @(ConvertTo-PlanExport -Path $script:File -Sha256 $script:Sha)[0].PlanState | Should -BeLike 'valid when exported, 20*'
    }

    It 'a line of an unknown kind refuses the file' {
        $p = & $script:Content
        $file = Join-Path $script:Dir 'plan-004.jsonl'
        $sha = Write-IncidentFile -Path $file -Kind 'plan' -Fact $p.Fact -Line ($p.Line + '{"t":"never-delete","no":1}')
        { Read-DeletionPlan -Path $file -Sha256 $sha } | Should -Throw '*of a kind this version does not know: never-delete'
        { ConvertTo-PlanExport -Path $file -Sha256 $sha } | Should -Throw '*of a kind this version does not know: never-delete'
    }

    It 'messages without a gap in their numbers' {
        $p = & $script:Content
        $file = Join-Path $script:Dir 'plan-005.jsonl'
        $sha = Write-IncidentFile -Path $file -Kind 'plan' -Fact $p.Fact -Line @($p.Line | ForEach-Object { $_.Replace('"t":"item","no":2', '"t":"item","no":7') })
        { Read-DeletionPlan -Path $file -Sha256 $sha } | Should -Throw '*message 2 is missing'
    }

    It 'a changed file gives neither a table nor a list' {
        [System.IO.File]::WriteAllText($script:File, [System.IO.File]::ReadAllText($script:File).Replace('"i2"', '"i9"'))
        { Read-DeletionPlan -Path $script:File -Sha256 $script:Sha } | Should -Throw '*was changed or damaged*'
        { ConvertTo-PlanExport -Path $script:File -Sha256 $script:Sha } | Should -Throw '*was changed or damaged*'
    }

    It 'a plan whose messages do not fit its number is refused, whatever its sum is' {
        $p = & $script:Content
        $file = Join-Path $script:Dir 'plan-002.jsonl'
        $sha = Write-IncidentFile -Path $file -Kind 'plan' -Fact $p.Fact -Line @($p.Line | Where-Object { $_ -notlike '*"i3"*' })
        { Read-DeletionPlan -Path $file -Sha256 $sha } | Should -Throw '*it has 2 messages and says 3'
    }
}

Describe 'What the folders tell after a restart' {
    BeforeEach {
        $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        # Again: goes on from the entry with the outcome in Before
        $script:Begin = {
            param([switch]$Again, [int]$Total = 3, [int]$Before, [string]$MessageId = 'a@x.test', [string]$Doubt = '', [string]$Server = 'EX1')
            $scope = "scope-001.jsonl"
            if (-not $script:ScopeSha) { $script:ScopeSha = Write-IncidentFile -Path (Join-Path $script:Inc.Path $scope) -Kind 'scope' -Fact ([ordered]@{ mailboxes = $Total }) -Line ([string[]]@(ConvertTo-ScopeText -Mailbox $script:Mailbox)) }
            Add-IncidentEntry -Incident $script:Inc -Type INTENT -With @{ action = 'Search'; search = 1; again = [bool]$Again; before = $Before; scope = $scope; scopeSha256 = $script:ScopeSha; total = $Total; condition = (ConvertTo-ConditionFact -Condition (New-SearchCondition -MessageId $MessageId)); text = "MessageId $MessageId"; server = $Server; ews = 'mail.x.test'; doubt = $Doubt }
        }
        # Returns the number of the outcome
        $script:End = {
            param([int]$Of, [bool]$Interrupted, [string]$Name = 'search-001.jsonl', [string[]]$Known = @(), [string[]]$More = @())
            $c = @{}; foreach ($n in 'Checked', 'Messages', 'With', 'Similar', 'SimilarWith', 'Cut', 'Recoverable') { $c[$n] = $script:Control[$n] }
            $sha = Write-IncidentFile -Path (Join-Path $script:Inc.Path $Name) -Kind 'search' -Fact ([ordered]@{ search = 1; parts = @((& $script:Part @{ 1 = 1 }).Values) }) -Line ([string[]](@(ConvertTo-SearchText -Progress $script:Progress | ForEach-Object { $_ }) + $More))
            $script:Result = Add-IncidentEntry -Incident $script:Inc -Type RESULT -With @{ of = $Of; action = 'Search'; result = 'OK'; file = $Name; sha256 = $sha; counts = $c; interrupted = $Interrupted; reason = $(if ($Interrupted) { 'stopped by the operator' } else { '' }); known = $Known }
        }
        $script:MakePlan = {
            param([hashtable]$With = @{}, [int]$Of = $script:Result)
            $f = [ordered]@{}; foreach ($k in $script:Facts.Keys) { $f[$k] = $script:Facts[$k] }
            $f.made = Format-UtcTime ([datetime]::UtcNow); $f.until = Format-UtcTime ([datetime]::UtcNow.AddMinutes(15)); $f.uptime = Get-UptimeSec; $f.computer = [Environment]::MachineName; $f.operator = Get-OperatorName
            foreach ($k in $With.Keys) { $f[$k] = $With[$k] }
            $p = & $script:Content @{ With = $f }
            $sha = Write-IncidentFile -Path (Join-Path $script:Inc.Path 'plan-001.jsonl') -Kind 'plan' -Fact $p.Fact -Line $p.Line
            $null = Add-IncidentEntry -Incident $script:Inc -Type PLAN -With @{ plan = 1; searchResult = $Of; file = 'plan-001.jsonl'; sha256 = $sha; made = $f.made; until = $f.until; uptime = $f.uptime; computer = $f.computer; operator = $f.operator; server = 'EX1'; ews = 'mail.x.test'; condition = $f.condition; counts = $p.Fact.counts; doubt = "$($f.doubt)" }
        }
        $script:Told = { Close-Incident -Incident $script:Inc; $l = Read-IncidentList -Root (Get-IncidentRoot); "$(@($l.Rows | ForEach-Object { "$($_.State)|$($_.Why)|$($_.RowLevel)" }) -join ' // ')$(if ($l.Errors) { " !! $($l.Errors -join ' // ')" })" }
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1'); NotExact = @(& $script:Item 'i8' @{ Exact = $false }) }; 'b@x.test' = @{ Bad = 'say "no"' }; 'c@x.test' = @{} })
        foreach ($a in 'a@x.test', 'c@x.test') { $script:Progress[$a].Part = 1 }
        $script:ScopeSha = ''; $script:Result = 0
        $script:Inc = New-Incident -With @{ operator = 'D\op' }
    }
    AfterEach { Close-Incident -Incident $script:Inc }

    It 'a program that was killed while it searched: no mailbox is checked' {
        $null = & $script:Begin
        & $script:Told | Should -Be 'Search not finished: 3 mailboxes not checked|the program ended while it searched|Warning'
        $r = Read-Incident -Path $script:Inc.Path
        "$($r.Progress.Count) $(@($r.Progress.Values | Where-Object State -EQ 'Checked').Count) $($r.Mailbox.Count)" | Should -Be '3 0 3'
    }

    It 'killed while it went on: what was read before still counts' {
        & $script:End (& $script:Begin) $true
        $null = & $script:Begin -Again -Before $script:Result
        & $script:Told | Should -Be 'Search not finished: 1 mailbox not checked|the program ended while it searched|Warning'
        @((Read-Incident -Path $script:Inc.Path).Progress['a@x.test'].Found).Count | Should -Be 1
    }

    It 'a search never goes on from the results of another one: <Name>' -TestCases @(
        @{ Name = 'started anew'; Do = { $null = & $script:Begin -MessageId 'zzz@x.test' }; Damage = '' }
        @{ Name = 'started anew, killed, gone on, killed'; Do = { $null = & $script:Begin -MessageId 'zzz@x.test'; $null = & $script:Begin -Again -MessageId 'zzz@x.test' }; Damage = '' }
        @{ Name = 'an entry that names the result of other conditions'; Do = { $null = & $script:Begin -Again -Before $script:Result -MessageId 'zzz@x.test' }; Damage = 'the search in entry 4 of the journal goes on from another search' }
        @{ Name = 'an entry that names the result of another server'; Do = { $null = & $script:Begin -Again -Before $script:Result -Server 'EX2' }; Damage = 'the search in entry 4 of the journal goes on from another search' }
        @{ Name = 'an entry that names the result of another list'; Do = { $script:ScopeSha = 'x'; $null = & $script:Begin -Again -Before $script:Result }; Damage = 'the search in entry 4 of the journal goes on from another search' }
        @{ Name = 'an entry that names something else'; Do = { $null = & $script:Begin -Again -Before 2 }; Damage = 'the search in entry 4 of the journal goes on from another search' }
    ) {
        & $script:End (& $script:Begin) $true
        & $Do
        Close-Incident -Incident $script:Inc
        $s = Get-IncidentStory -Path $script:Inc.Path
        "$($s.Damage)|$($s.Search.Before)" | Should -Be "$Damage|"
        if (-not $Damage) { $r = Read-Incident -Path $script:Inc.Path; "$($r.Condition.MessageId) $(@($r.Progress.Values | ForEach-Object Found).Count) $(@($r.Progress.Values | Where-Object State -EQ 'Checked').Count)" | Should -Be 'zzz@x.test 0 0' }
    }

    It 'a plan that is not of the search before it is damage, not a plan' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan -Of 1
        & $script:Told | Should -BeLike 'The plan is out of date: the plan in entry 4 of the journal is not of the search before it*'
    }

    It 'a plan may be made of what a killed Continue went on from' {
        & $script:End (& $script:Begin) $true
        $null = & $script:Begin -Again -Before $script:Result
        & $script:MakePlan
        & $script:Told | Should -BeLike '1 message in 1 mailbox. Valid until *'
        $s = Get-IncidentStory -Path $script:Inc.Path
        "$($s.Damage)|$($s.Plan.plan)" | Should -Be '|1'
    }

    It 'a plan of an older result is damage, also when a killed Continue came after it' {
        & $script:End (& $script:Begin) $true
        $old = $script:Result
        & $script:End (& $script:Begin -Again -Before $old) $true 'search-002.jsonl'
        $null = & $script:Begin -Again -Before $script:Result
        & $script:MakePlan -Of $old
        & $script:Told | Should -BeLike '*is not of the search before it*'
    }

    It 'the word that a plan is over may be in a line that was cut: <Name>' -TestCases @(
        @{ Name = 'EXPIRED'; Text = '{"v":1,"n":5,"at":"x","type":"EXPIRED","pl'; Over = $true }
        @{ Name = 'CUT, after another line was cut'; Text = '{"v":1,"n":5,"at":"x","type":"CUT","by'; Over = $true }
        @{ Name = 'nobody knows'; Text = '{"v":1,"n":5'; Over = $true }
        @{ Name = 'CLOSED'; Text = '{"v":1,"n":5,"at":"x","type":"CLOSED","re'; Over = $false }
    ) {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        Close-Incident -Incident $script:Inc
        $file = Join-Path $script:Inc.Path 'journal.jsonl'
        $good = [System.IO.File]::ReadAllText($file)
        [System.IO.File]::AppendAllText($file, $Text)
        $want = if ($Over) { 'the last entry of its journal was written only in part' } else { '' }
        (Get-IncidentStory -Path $script:Inc.Path).Expired | Should -Be $want
        $script:Inc.Lock = Lock-Incident -Path $script:Inc.Path
        Repair-Incident -Incident $script:Inc
        (Get-IncidentStory -Path $script:Inc.Path).Expired | Should -Be $want -Because 'the entry CUT says it'
        # The program ended after the cut and before the entry
        [System.IO.File]::WriteAllText($file, $good)
        (Get-IncidentStory -Path $script:Inc.Path).Expired | Should -Be 'the last entry of its journal was written only in part' -Because 'no entry names the file'
        # The next opening writes the entry, and a new plan is not touched by the old line
        Repair-Incident -Incident $script:Inc
        $s = Get-IncidentStory -Path $script:Inc.Path
        "$($s.Damage)|$($s.Expired)" | Should -Be "|$want"
        Repair-Incident -Incident $script:Inc
        @((Read-IncidentJournal -Path $script:Inc.Path).Entries | Where-Object type -EQ 'CUT').Count | Should -Be 1
    }

    It 'the window keeps of a message of the plan only what it shows' {
        & $script:End (& $script:Begin) $true
        & $script:MakePlan
        $r = Read-Incident -Path $script:Inc.Path
        $r.Plan.Items.Count | Should -BeGreaterThan 0
        (@($r.Plan.Items[0].PSObject.Properties | ForEach-Object Name) -join ',') | Should -Be 'no,mailbox,folder,archive'
    }

    It 'opening reads the journal once, and again only when a line was cut off' {
        & $script:End (& $script:Begin) $true
        $script:RealRead = ${function:Read-IncidentJournal}
        Mock Read-IncidentJournal { & $script:RealRead -Path $Path }
        $null = Read-Incident -Path $script:Inc.Path -Incident $script:Inc
        Should -Invoke Read-IncidentJournal -Times 1 -Exactly
        [System.IO.File]::AppendAllText((Join-Path $script:Inc.Path 'journal.jsonl'), '{"v":1,"n":5')
        $r = Read-Incident -Path $script:Inc.Path -Incident $script:Inc
        Should -Invoke Read-IncidentJournal -Times 3 -Exactly
        "$($r.Story.Torn)|$($r.Story.Next)" | Should -Be "|$($script:Inc.Next)"
    }

    It 'nothing is written into an incident that can only be looked at' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan -Of 1
        $file = Join-Path $script:Inc.Path 'journal.jsonl'
        [System.IO.File]::AppendAllText($file, '{"v":1,"n":5')
        $size = (Get-Item $file).Length
        Repair-Incident -Incident $script:Inc
        $script:Inc.Damage | Should -BeLike '*is not of the search before it'
        (Get-Item $file).Length | Should -Be $size
        { Add-IncidentEntry -Incident $script:Inc -Type ENDED } | Should -Throw '*is not of the search before it*'
    }

    It 'what goes on after opening is all there: keys of invitations, open calendars, tries, parts, doubt' {
        $b = $script:Progress['b@x.test']; $b.Kind = 'Waiting'; $b.NextKind = 'NotExact'; $b.NextReason = 'later'; $b.Late = 3
        & $script:End (& $script:Begin -Doubt 'The list may not be complete') $false -Known 'SK==', 'SL=='
        & $script:Told | Out-Null
        $r = Read-Incident -Path $script:Inc.Path
        $o = $r.Progress['b@x.test']
        "$($r.Control.Known -join ',')|$($o.NextKind)|$($o.NextReason)|$($o.Late)|$($r.Progress['a@x.test'].Part)|$($r.Parts.Keys)|$([math]::Round($r.Age.Seconds / 3600))" | Should -Be 'SK==,SL==|NotExact|later|3|1|1|1'
        $r.Story.Search.Intent.doubt | Should -Be 'The list may not be complete'
    }

    It 'the list has the doubt about its mailboxes and the unproven messages too: <Name>' -TestCases @(
        @{ Name = 'doubt'; Doubt = 'x'; Cut = $false; Level = 'Warning'; Rows = 1 }
        @{ Name = 'cut'; Doubt = ''; Cut = $true; Level = 'Warning'; Rows = 1 }
        @{ Name = 'neither'; Doubt = ''; Cut = $false; Level = 'Working'; Rows = 1 }
    ) {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1' @{ Cut = $Cut }) }; 'b@x.test' = @{}; 'c@x.test' = @{} })
        & $script:End (& $script:Begin -Doubt $Doubt) $false
        Close-Incident -Incident $script:Inc
        @((Read-IncidentList -Root (Get-IncidentRoot)).Rows | ForEach-Object RowLevel) | Should -Be @($Level)
    }

    It 'a result that is not whole is not opened: <Name>' -TestCases @(
        @{ Name = 'a mailbox is missing in the list'; Total = 4; More = @(); Drop = ''; Say = '*the list of the mailboxes is not complete' }
        @{ Name = 'a mailbox is missing in the result'; Total = 3; More = @(); Drop = 'c@x.test'; Say = '*the result has 2 of 3 mailboxes' }
        @{ Name = 'a line of an unknown kind'; Total = 3; More = @('{"t":"later"}'); Drop = ''; Say = '*of a kind this version does not know: later' }
    ) {
        $of = & $script:Begin -Total $Total
        if ($Drop) { $script:Progress.Remove($Drop) }
        & $script:End $of $false -More $More
        Close-Incident -Incident $script:Inc
        { Read-Incident -Path $script:Inc.Path } | Should -Throw $Say
    }

    It 'a copy of the folder is no second plan' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        Close-Incident -Incident $script:Inc
        $copy = "$($script:Inc.Path) - Copy"
        Copy-Item $script:Inc.Path $copy -Recurse
        $l = Read-IncidentList -Root (Get-IncidentRoot)
        (@($l.Rows | Where-Object { $_.State -like '*Valid until*' } | ForEach-Object Incident)) | Should -Be @($script:Inc.Number)
        @($l.Rows | Where-Object Incident -Like '*Copy')[0].State | Should -Be "The plan is out of date: this is a copy of the folder of $($script:Inc.Number). Search again"
    }

    It 'an incident that cannot be read at all stays in the list' {
        & $script:End (& $script:Begin) $false
        Close-Incident -Incident $script:Inc
        Mock Get-IncidentStory { throw 'odd' }
        $l = Read-IncidentList -Root (Get-IncidentRoot)
        "$($l.Rows[0].Incident) $($l.Rows[0].State) $($l.Rows[0].Why) $($l.Rows[0].RowLevel)" | Should -Be "$($script:Inc.Number) Not known odd Warning"
    }

    It 'a last entry that was written only in part: <Name>' -TestCases @(
        @{ Name = 'that the plan is over'; Text = '{"v":1,"n":5,"at":"2026-12-24T01:02:03Z","type":"EXPIRED","pl'; Say = 'The plan is out of date: the last entry of its journal was written only in part. Search again|*' }
        @{ Name = 'nobody knows what'; Text = '{"v":1,"n"'; Say = 'The plan is out of date: the last entry of its journal was written only in part. Search again|*' }
        @{ Name = 'something else'; Text = '{"v":1,"n":5,"at":"2026-12-24T01:02:03Z","type":"CLOSED"'; Say = '1 message in 1 mailbox. Valid until ??:??|its last entry was written only in part|*' }
    ) {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        [System.IO.File]::AppendAllText((Join-Path $script:Inc.Path 'journal.jsonl'), $Text)
        & $script:Told | Should -BeLike $Say
        # The same after the cut
        $script:Inc.Lock = Lock-Incident -Path $script:Inc.Path
        Repair-IncidentJournal -Incident $script:Inc
        & $script:Told | Should -BeLike ($Say -replace '\|its last entry was written only in part\|', '||')
    }

    It 'an outcome that was written only in part: the search is open, not done' {
        & $script:End (& $script:Begin) $false
        $f = Join-Path $script:Inc.Path 'journal.jsonl'
        $b = [System.IO.File]::ReadAllBytes($f)
        [System.IO.File]::WriteAllBytes($f, $b[0..($b.Length - 2)])
        & $script:Told | Should -Be 'Search not finished: 3 mailboxes not checked|the program ended while it searched|Warning'
    }

    It 'a reason that ends in a line break comes back' {
        $script:Progress['b@x.test'].Reason = "access is denied`n"
        & $script:End (& $script:Begin) $false
        Close-Incident -Incident $script:Inc
        (Read-Incident -Path $script:Inc.Path).Progress['b@x.test'].Reason | Should -BeExactly "access is denied`n"
    }

    It 'a stopped search comes back as it was, with every message and reason' {
        & $script:End (& $script:Begin) $true
        & $script:Told | Should -Be 'Search not finished: 1 mailbox not checked|stopped by the operator|Warning'
        $r = Read-Incident -Path $script:Inc.Path
        $i = $r.Progress['a@x.test'].Found[0]
        foreach ($name in 'Mailbox', 'Type', 'FolderPath', 'FolderId', 'ItemId', 'ItemClass', 'Exact', 'MessageId', 'Cut', 'SearchKey', 'Subject', 'SenderName', 'SenderAddress', 'Received', 'Size', 'HasAttachment') { $i.$name | Should -BeExactly $script:Progress['a@x.test'].Found[0].$name -Because $name }
        $i.Json | Should -BeExactly (ConvertTo-ItemText -Item $script:Progress['a@x.test'].Found[0] -First ([ordered]@{ t = 'item' }))
        "$($r.Progress['a@x.test'].NotExact[0].Exact)|$($r.Progress['b@x.test'].State)|$($r.Progress['b@x.test'].Reason)|$($r.Condition.MessageId)|$($r.Mailbox[0].Fact.Guid)|$($r.Progress['a@x.test'].Rows.Count)" | Should -Be 'False|NotChecked|say "no"|a@x.test|g1|1'
    }

    It 'a plan that is valid, and the same one when its time is over' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        & $script:Told | Should -BeLike '1 message in 1 mailbox. Valid until ??:??||Warning'
        (Read-Incident -Path $script:Inc.Path).Plan.Fact.counts.messages | Should -Be 1
    }

    It 'a plan that is out of date says why: <Name>' -TestCases @(
        @{ Name = 'time'; With = @{ made = '2026-12-01T09:00:00.000Z'; until = '2026-12-01T09:15:00.000Z' }; Do = {}; Say = 'The plan is out of date: it was valid until ??:??. Search again||Warning' }
        @{ Name = 'computer'; With = @{ computer = 'OTHER' }; Do = {}; Say = 'The plan is out of date: it was made on the computer OTHER*' }
        @{ Name = 'written down'; With = @{}; Do = { $null = Add-IncidentEntry -Incident $script:Inc -Type EXPIRED -With @{ plan = 1; reason = 'the window was connected to EX2' } }; Say = 'The plan is out of date: the window was connected to EX2. Search again||Warning' }
        @{ Name = 'file'; With = @{}; Do = { [System.IO.File]::AppendAllText((Join-Path $script:Inc.Path 'plan-001.jsonl'), ' ') }; Say = 'The plan is out of date: plan-001.jsonl was changed or damaged*' }
        @{ Name = 'a later version has done something new'; With = @{}; Do = { $null = Add-IncidentEntry -Incident $script:Inc -Type INTENT -With @{ action = 'Purge'; plan = 1; run = 1; batch = 1; items = @(1) } }; Say = 'The plan is out of date: line * of the journal is an action this version does not know: Purge*' }
        @{ Name = 'restored without a deletion'; With = @{}; Do = { $null = Add-IncidentEntry -Incident $script:Inc -Type INTENT -With @{ action = 'Restore'; plan = 1; run = 1; batch = 1; items = @(1) } }; Say = 'The plan is out of date: entry * of the journal restores messages of a plan that has deleted none*' }
        @{ Name = 'file gone'; With = @{}; Do = { [System.IO.File]::Delete((Join-Path $script:Inc.Path 'plan-001.jsonl')) }; Say = 'The plan is out of date: plan-001.jsonl cannot be read*' }
    ) {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan $With
        & $Do
        & $script:Told | Should -BeLike $Say
    }

    It 'a later search takes the place of the plan' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        $null = & $script:Begin -Again
        & $script:Told | Should -BeLike 'Search not finished*'
    }

    It 'a file of a plan that is not in the journal is no plan' {
        & $script:End (& $script:Begin) $false
        $p = & $script:Content
        $null = Write-IncidentFile -Path (Join-Path $script:Inc.Path 'plan-001.jsonl') -Kind 'plan' -Fact $p.Fact -Line $p.Line
        & $script:Told | Should -Be '1 message in 1 mailbox, 1 could not be checked||Warning'
    }

    It 'one that is finished or taken off is not listed: <Name>' -TestCases @(@{ Name = 'nothing found' }, @{ Name = 'taken off' }, @{ Name = 'never searched' }) {
        if ($Name -eq 'nothing found') { & $script:Search ([ordered]@{ 'a@x.test' = @{}; 'b@x.test' = @{}; 'c@x.test' = @{} }) }
        if ($Name -ne 'never searched') { & $script:End (& $script:Begin) $false }
        if ($Name -eq 'taken off') { $null = Add-IncidentEntry -Incident $script:Inc -Type ENDED }
        & $script:Told | Should -Be ''
    }

    It 'a damaged journal is always listed and named, also of one that was taken off' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        $null = Add-IncidentEntry -Incident $script:Inc -Type ENDED
        [System.IO.File]::AppendAllText((Join-Path $script:Inc.Path 'journal.jsonl'), "{`"v`":1,`"n`"`n")
        & $script:Told | Should -BeLike 'The plan is out of date: line 6 of the journal is damaged. Search again|*|Warning !! INC-*: line 6 of the journal is damaged. It can be looked at*'
    }

    It 'one that is open elsewhere is listed and says so' {
        & $script:End (& $script:Begin) $true
        (Read-IncidentList -Root (Get-IncidentRoot)).Rows[0].Why | Should -Be 'another window has this incident open'
    }

    It 'a damaged result is not opened as nothing found' {
        & $script:End (& $script:Begin) $false
        Close-Incident -Incident $script:Inc
        $f = Join-Path $script:Inc.Path 'search-001.jsonl'
        $text = [System.IO.File]::ReadAllText($f)
        [System.IO.File]::AppendAllText($f, 'x')
        { Read-Incident -Path $script:Inc.Path } | Should -Throw '*search-001.jsonl was changed or damaged*'
        # Edited, and its own sum made anew
        [System.IO.File]::Delete($f)
        $null = Write-IncidentFile -Path $f -Kind 'search' -Fact ([ordered]@{ search = 1 }) -Line ([string[]]@($text.TrimEnd("`n") -split "`n" | Select-Object -Skip 2 | ForEach-Object { $_.Replace('"i1"', '"i2"') }))
        { Read-Incident -Path $script:Inc.Path } | Should -Throw '*search-001.jsonl was changed or damaged*'
    }

    It 'asks no server' {
        & $script:End (& $script:Begin) $false
        & $script:MakePlan
        Mock Send-EwsBytes { throw 'asked' }
        Mock Read-PlanMailbox { throw 'asked' }
        & $script:Told | Should -Not -BeLike '*asked*'
        { Read-Incident -Path $script:Inc.Path } | Should -Not -Throw
    }
}
