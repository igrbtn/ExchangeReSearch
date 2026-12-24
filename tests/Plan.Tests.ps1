# The plan of a deletion: what comes into it, what refuses it, and until when it may be used

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    . (Join-Path $PSScriptRoot 'EwsStandIns.ps1')
    $script:Item = {
        param([string]$Id = 'i1', [hashtable]$With = @{})
        $i = [PSCustomObject]@{ Mailbox = 'a@x.test'; Type = 'Message'; InArchive = $false; InRecoverable = $false; FolderPath = '\Inbox'; FolderId = 'F1'; ItemId = $Id; ItemClass = 'IPM.Note'; Exact = $true; MessageId = '<a@x.test>'; Cut = $false; SearchKey = 'U0s='; MeetingKey = ''; Subject = 'Pay "now"'; SenderName = 'S'; SenderAddress = 's@x.test'; Received = [datetime]::SpecifyKind([datetime]'2026-12-24T01:02:03', 'Utc'); HasAttachment = $false; Size = 2049 }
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
    $script:Content = { param([hashtable]$With = @{}) New-PlanContent -Mailbox $script:Mailbox -Progress $script:Progress -Fact @{} -With $script:Facts @With }
    $script:Counts = { param($Content) ($Content.Fact.counts.GetEnumerator() | Where-Object Value | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ' ' }
    $script:Rows = { param($Content) $Content.Line | ConvertFrom-Json }
}

Describe 'What comes into a plan' {
    It 'every message with its ids, every mailbox with its properties, and numbers that add up' {
        & $script:Search ([ordered]@{
            'a@x.test' = @{ Found = @((& $script:Item 'i1'), (& $script:Item 'I1' @{ InArchive = $true; FolderPath = '\Old' })); Fact = (& $script:Fact 'yes' 'gA') }
            'b@x.test' = @{ Found = @(& $script:Item 'i2' @{ Type = 'Meeting'; ItemClass = 'IPM.Appointment'; MessageId = '' }); Bad = 'archive: refused' }
            'c@x.test' = @{ NotExact = @(& $script:Item 'i3' @{ Exact = $false }) }
            'd@x.test' = @{ Bad = 'no answer' }
            'e@x.test' = @{ Found = @((& $script:Item 'i4' @{ InRecoverable = $true }), (& $script:Item 'i5' @{ Type = 'Other' }), (& $script:Item 'i6' @{ Cut = $true })) }
            'f@x.test' = @{ Found = @(& $script:Item 'i7'); Fact = (& $script:Fact 'not known') }
        })
        $p = & $script:Content
        & $script:Counts $p | Should -Be 'messages=4 mailboxes=3 onHold=1 holdNotKnown=1 scope=6 read=4 notRead=2 similar=1 heldBack=1 recoverable=1 notMail=1'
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
        & $script:Counts $p | Should -Be 'messages=1 mailboxes=1 scope=2 read=1 leftOut=1 leftOutMessages=2'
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

    It 'never takes messages of the quarantine, nor a list that does not add up' {
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1') } })
        { & $script:Content @{ Quarantine = 'A@x.test' } } | Should -Throw '*is the quarantine mailbox*'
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
        $p = & $script:Content @{ HeldWhy = $why }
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
        { & $script:Content @{ HeldWhy = $why } } | Should -Throw '*3 held back*'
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
        @{ Name = 'other conditions'; With = @{ Condition = 'messageId=b@x.test' }; Say = 'the conditions of the search were changed' }
    ) { & $script:Why $With | Should -BeLike $Say }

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

Describe 'The rows of section 3 that a plan has' {
    BeforeAll { $script:F = [PSCustomObject]@{ until = '2026-12-24T09:15:00.000Z'; counts = [PSCustomObject]@{ messages = 11; mailboxes = 9 } }; $script:At = ([datetime]::SpecifyKind([datetime]'2026-12-24T09:15:00', 'Utc')).ToLocalTime().ToString('HH:mm') }
    It 'Plan ready' { $v = Get-PlanState -Fact $script:F; "$($v.State)|$($v.Text)|$($v.Level)" | Should -BeExactly "Plan ready|11 messages in 9 mailboxes. Valid until $($script:At)|Working" }
    It 'Plan ready, one' { (Get-PlanState -Fact ([PSCustomObject]@{ until = $script:F.until; counts = [PSCustomObject]@{ messages = 1; mailboxes = 1 } })).Text | Should -BeExactly "1 message in 1 mailbox. Valid until $($script:At)" }
    It 'Plan ready is yellow when something is open: <Name>' -TestCases @(
        @{ Name = 'a mailbox was not read'; NotRead = 1; HeldBack = 0; Want = 'Warning' }
        @{ Name = 'a message is held back'; NotRead = 0; HeldBack = 1; Want = 'Warning' }
        @{ Name = 'nothing is open'; NotRead = 0; HeldBack = 0; Want = 'Working' }
    ) {
        (Get-PlanState -Fact ([PSCustomObject]@{ until = $script:F.until; counts = [PSCustomObject]@{ messages = 1; mailboxes = 1; notRead = $NotRead; heldBack = $HeldBack } })).Level | Should -Be $Want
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
        $script:Begin = {
            param([switch]$Again, [int]$Total = 3)
            $scope = "scope-001.jsonl"
            if (-not $Again) { $script:ScopeSha = Write-IncidentFile -Path (Join-Path $script:Inc.Path $scope) -Kind 'scope' -Fact ([ordered]@{ mailboxes = $Total }) -Line ([string[]]@(ConvertTo-ScopeText -Mailbox $script:Mailbox)) }
            Add-IncidentEntry -Incident $script:Inc -Type INTENT -With @{ action = 'Search'; search = 1; again = [bool]$Again; scope = $scope; scopeSha256 = $script:ScopeSha; total = $Total; condition = $script:Facts.condition; text = 'MessageId a@x.test'; server = 'EX1'; ews = 'mail.x.test'; doubt = '' }
        }
        $script:End = {
            param([int]$Of, [bool]$Interrupted, [string]$Name = 'search-001.jsonl')
            $c = @{}; foreach ($n in 'Checked', 'Messages', 'With', 'Similar', 'SimilarWith', 'Cut', 'Recoverable') { $c[$n] = $script:Control[$n] }
            $sha = Write-IncidentFile -Path (Join-Path $script:Inc.Path $Name) -Kind 'search' -Fact ([ordered]@{ search = 1 }) -Line (ConvertTo-SearchText -Progress $script:Progress)
            $null = Add-IncidentEntry -Incident $script:Inc -Type RESULT -With @{ of = $Of; action = 'Search'; result = 'OK'; file = $Name; sha256 = $sha; counts = $c; interrupted = $Interrupted; reason = $(if ($Interrupted) { 'stopped by the operator' } else { '' }); known = @() }
        }
        $script:MakePlan = {
            param([hashtable]$With = @{})
            $f = [ordered]@{}; foreach ($k in $script:Facts.Keys) { $f[$k] = $script:Facts[$k] }
            $f.made = Format-UtcTime ([datetime]::UtcNow); $f.until = Format-UtcTime ([datetime]::UtcNow.AddMinutes(15)); $f.uptime = Get-UptimeSec; $f.computer = [Environment]::MachineName; $f.operator = Get-OperatorName
            foreach ($k in $With.Keys) { $f[$k] = $With[$k] }
            $p = New-PlanContent -Mailbox $script:Mailbox -Progress $script:Progress -Fact @{} -With $f
            $sha = Write-IncidentFile -Path (Join-Path $script:Inc.Path 'plan-001.jsonl') -Kind 'plan' -Fact $p.Fact -Line $p.Line
            $null = Add-IncidentEntry -Incident $script:Inc -Type PLAN -With @{ plan = 1; file = 'plan-001.jsonl'; sha256 = $sha; made = $f.made; until = $f.until; uptime = $f.uptime; computer = $f.computer; operator = $f.operator; server = 'EX1'; ews = 'mail.x.test'; condition = $f.condition; counts = $p.Fact.counts }
        }
        $script:Told = { Close-Incident -Incident $script:Inc; $l = Read-IncidentList -Root (Get-IncidentRoot); "$(@($l.Rows | ForEach-Object { "$($_.State)|$($_.Why)|$($_.RowLevel)" }) -join ' // ')$(if ($l.Errors) { " !! $($l.Errors -join ' // ')" })" }
        & $script:Search ([ordered]@{ 'a@x.test' = @{ Found = @(& $script:Item 'i1'); NotExact = @(& $script:Item 'i8' @{ Exact = $false }) }; 'b@x.test' = @{ Bad = 'say "no"' }; 'c@x.test' = @{} })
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
        $null = & $script:Begin -Again
        & $script:Told | Should -Be 'Search not finished: 1 mailbox not checked|the program ended while it searched|Warning'
        @((Read-Incident -Path $script:Inc.Path).Progress['a@x.test'].Found).Count | Should -Be 1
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
        @{ Name = 'a later version has begun to delete'; With = @{}; Do = { $null = Add-IncidentEntry -Incident $script:Inc -Type INTENT -With @{ action = 'Delete'; plan = 1; run = 1; batch = 1; items = @(1) } }; Say = 'The plan is out of date: line * of the journal is an action this version does not know: Delete*' }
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
        [System.IO.File]::AppendAllText((Join-Path $script:Inc.Path 'journal.jsonl'), '{"v":1,"n"')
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
