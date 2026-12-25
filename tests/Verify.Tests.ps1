# The check of all mailboxes after a deletion, what counts as left, the events of Windows, and what
# of a former quarantine never comes into a plan

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    $script:Row = { param([hashtable]$With) [PSCustomObject]$With }
    # A plan: a, b and c were searched, d was left out by the operator. a has two messages of it
    $script:File = {
        param([string]$Doubt)
        [PSCustomObject]@{ Fact = [PSCustomObject]@{ doubt = $Doubt }; Rows = @(
            foreach ($a in 'a', 'b', 'c') { & $script:Row @{ t = 'mailbox'; address = "$a@x.test"; state = 'read'; hold = $(switch ($a) { 'a' { 'yes' } 'b' { 'not known' } default { 'no' } }) } }
            & $script:Row @{ t = 'mailbox'; address = 'd@x.test'; state = 'left out'; hold = 'no' }
            & $script:Row @{ t = 'item'; no = 1; mailbox = 'a@x.test'; itemId = 'i1'; searchKey = 'K1'; messageId = '<a@x.test>' }
            & $script:Row @{ t = 'item'; no = 2; mailbox = 'a@x.test'; itemId = 'i2'; searchKey = 'K2'; messageId = '<a@x.test>' }
            & $script:Row @{ t = 'item'; no = 3; mailbox = 'b@x.test'; itemId = 'i3'; searchKey = 'K1'; messageId = '<a@x.test>' }
            & $script:Row @{ t = 'skipped'; mailbox = 'b@x.test'; itemId = 's1'; searchKey = 'K9'; messageId = '<a@x.test>' }
        ) }
    }
    $script:Left = { param([string]$Id, [string]$Key = 'K0', [hashtable]$With = @{}) $i = @{ ItemId = $Id; SearchKey = $Key; MessageId = '<a@x.test>'; InRecoverable = $false; InArchive = $false; FolderPath = '\Inbox' }; foreach ($k in $With.Keys) { $i[$k] = $With[$k] }; [PSCustomObject]$i }
    # What the check finds: Found and NotExact by mailbox, Bad: a mailbox that was not read
    $script:Result = {
        param([hashtable]$Found = @{}, [hashtable]$NotExact = @{}, [string]$Bad, [string]$Doubt, [string[]]$Without = @())
        $progress = @{}
        foreach ($a in 'a', 'b', 'c') { if ($a -in $Without) { continue }; $r = New-MailboxResult -Address "$a@x.test"; $r.Found = @($Found[$a]); $r.NotExact = @($NotExact[$a]); if ($a -ceq $Bad) { $r.Reason = 'no right' } else { $r.State = 'Checked' }; $progress["$a@x.test"] = $r }
        $ok = @{}; foreach ($n in 1..3) { $ok[$n] = New-DeleteOutcome -No $n -Outcome OK }
        Get-VerifyResult -File (& $script:File $Doubt) -Progress $progress -Outcome $ok -Copy $ok
    }
    $script:Is = { param($R) (@($R.Rows | ForEach-Object { "$($_.address -replace '@.*')=$($_.state)" }) -join ' ') }
    $script:StateOf = { param($R, [int]$Unknown = 0) $s = Get-DeleteState -Count @{ total = 3; ok = 3 - $Unknown; failed = 0; unknown = $Unknown; gone = 0; notStarted = 0; noCopy = 0 } -Verify $R.Count; "$($s.State)|$($s.Level)" }
}

Describe 'What the check finds' {
    It 'nothing left, one mailbox left out: never counted as clean, never green' {
        $r = & $script:Result
        & $script:Is $r | Should -Be 'a=clean b=clean c=clean d=left out'
        "$($r.Count.scope) $($r.Count.read) $($r.Count.leftOut) $($r.Count.left) $($r.Count.removed) $($r.Count.removedIn) $($r.Count.onHold) $($r.Count.holdNotKnown)" | Should -Be '4 3 1 0 3 2 1 1'
        & $script:StateOf $r | Should -Be 'Done, partial scope|'
        $r.Count.leftOut = 0
        & $script:StateOf $r | Should -Be 'Done|Ok'
    }

    It '<Name>' -TestCases @(
        @{ Name = 'still at its place'; With = @{ Found = @{ a = 'i1' } }; Kind = 'planned'; Reason = '1 still at the place of the plan, in \Inbox'; State = 'Not finished|Error' }
        @{ Name = 'put back by its owner: another id'; With = @{ Found = @{ a = 'x1,K1' } }; Kind = 'moved'; Reason = '1 moved or put back since the plan, in \Inbox'; State = 'Not finished|Error' }
        @{ Name = 'new since the plan'; With = @{ Found = @{ a = 'x1' } }; Kind = 'fresh'; Reason = '1 new since the plan, in \Inbox'; State = 'Not finished|Error' }
        @{ Name = 'a message of the plan of another mailbox is new here'; With = @{ Found = @{ c = 'x1,K1' } }; Kind = 'fresh'; Reason = '1 new since the plan, in \Inbox'; State = 'Not finished|Error' }
        @{ Name = 'held back by the plan is left too'; With = @{ Found = @{ b = 's1' } }; Kind = 'heldBack'; Reason = '1 held back by the plan, in \Inbox'; State = 'Not finished|Error' }
    ) {
        $found = @{}
        foreach ($k in $With.Found.Keys) { $id, $key = $With.Found[$k] -split ','; $found[$k] = @(& $script:Left $id $(if ($key) { $key } else { 'K0' })) }
        $r = & $script:Result -Found $found
        "$($r.Count.left) $($r.Count.leftIn) $($r.Count[$Kind])" | Should -Be '1 1 1'
        @($r.Rows | Where-Object state -CEQ 'left')[0].reason | Should -Be $Reason
        & $script:StateOf $r | Should -Be $State
    }

    It 'what lies in Recoverable Items or among copies of an incident is not left' {
        $r = & $script:Result -Found @{ a = @((& $script:Left 'x1' 'K1' @{ InRecoverable = $true }), (& $script:Left 'x2' 'K1' @{ FolderPath = '\INC-2026-0004 plan 001 0123456789AB\00001 x' })) }
        "$($r.Count.left) $($r.Count.recoverable) $($r.Count.copies)" | Should -Be '0 1 1'
        $r.Rows[0].reason | Should -Be '1 in a folder of quarantine copies, not touched'
        & $script:StateOf $r | Should -Be 'Done, copies left|'
    }

    It 'a similar one is named and not left, one in Recoverable Items is not' {
        $r = & $script:Result -NotExact @{ b = @((& $script:Left 'n1'), (& $script:Left 'n2' 'K0' @{ InRecoverable = $true })) }
        "$($r.Count.left) $($r.Count.similar) $($r.Rows[1].state)" | Should -Be '0 1 similar'
        & $script:StateOf $r | Should -Be 'Done, similar left|Warning'
    }

    It 'not proven: <Name>' -TestCases @(
        @{ Name = 'a mailbox was not read'; With = @{ Bad = 'b' }; Unknown = 0 }
        @{ Name = 'a mailbox has no result'; With = @{ Without = @('b') }; Unknown = 0 }
        @{ Name = 'the list of mailboxes may not be complete'; With = @{ Doubt = 'x' }; Unknown = 0 }
        @{ Name = 'an outcome is unknown'; With = @{}; Unknown = 1 }
    ) {
        $r = & $script:Result @With
        & $script:StateOf $r $Unknown | Should -Be 'Not proven|Warning'
        if ($With.Bad -or $With.Without) { "$($r.Count.read) $($r.Count.notRead) $($r.Rows[1].state)" | Should -Be '2 1 not checked' }
    }

    It 'something left in a mailbox that was not read whole is still left' {
        $r = & $script:Result -Bad 'b' -Found @{ b = @(& $script:Left 'i3' 'K1') }
        $r.Rows[1].state | Should -Be 'left'
        $r.Rows[1].reason | Should -Be '1 still at the place of the plan, in \Inbox; not checked: no right'
        & $script:StateOf $r | Should -Be 'Not finished|Error'
    }

    It 'the table: what is wrong first, what is not known is not a 0' {
        $r = & $script:Result -Bad 'b' -Found @{ c = @(& $script:Left 'x') }
        $t = Get-VerifyRow -Row $r.Rows
        (@($t.Rows | ForEach-Object { "$($_.Mailbox -replace '@.*') $($_.Left) $($_.Outcome) $($_.RowLevel)".Trim() }) -join ', ') | Should -Be 'c 1 not finished Error, b not known not checked Warning, d not known left out, a 0 nothing left'
        $t = Get-VerifyRow -Row $r.Rows -Most 2
        "$($t.Rows.Count) $($t.Total)" | Should -Be '2 4'
    }
}

Describe 'The job of the check' {
    BeforeEach {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
        & $script:NewDeleteCase
        $script:Boxes = @('a@x.test', 'b@x.test', 'c@x.test', 'e@x.test' | ForEach-Object { [PSCustomObject]@{ Address = $_; HasArchive = $false } })
        $script:Verify = {
            $c = $script:Case
            $progress = New-SearchProgress -Mailbox $script:Boxes
            $control = New-SearchControl -Mailbox $script:Boxes -Progress $progress
            $answer = @{ Count = $null }
            $entry = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
            Invoke-PlanVerify -Connection (& $script:Https) -Mailbox $script:Boxes -Condition (New-SearchCondition -MessageId 'a@x.test') -Progress $progress -Control $control -Answer $answer -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; Entry = $entry; PlanPath = $c.Path; Sha256 = $c.Sha; Outcome = $c.Control.Outcome; Copies = $c.Copies }
            $answer
        }
    }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'reads all mailboxes of the scope, writes its file and its entry, and a restart knows it' {
        & $script:Delete
        $a = & $script:Verify
        "$($a.Count.left) $($a.Count.read) $($a.Count.recoverable) $($a.File)" | Should -Be '0 3 3 verify-001.jsonl'
        # e was searched, although the plan has nothing of it
        $script:Calls -join ',' | Should -Match 'FindItem e'
        $e = @(& $script:Entries)[-1]
        "$($e.type) $($e.result) $($e.file) $($e.sha256 -ceq $a.Sha256)" | Should -Be 'VERIFY OK verify-001.jsonl True'
        & $script:Requests | Should -Be 3
        $story = & $script:Reopen
        (Get-StoryView -Story $story).State | Should -Be 'Done'
        $again = Read-VerifyFile -Path (Join-Path $script:Case.Incident.Path $a.File) -Sha256 $a.Sha256
        "$($again.Count.left) $($again.Table.Total)" | Should -Be '0 3'
        { Read-VerifyFile -Path (Join-Path $script:Case.Incident.Path $a.File) -Sha256 ('F' * 64) } | Should -Throw '*SHA-256*'
    }

    It 'new mail after the plan keeps the incident open, also after a restart' {
        & $script:Delete
        & $script:AddMail 'b@x.test' 'new' @{ Key = 'TkVX' }
        $a = & $script:Verify
        "$($a.Count.left) $($a.Count.fresh)" | Should -Be '1 1'
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State) $($v.Open)" | Should -Be 'Not finished True'
    }

    It 'killed during the check: not green after a restart' {
        & $script:Delete
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $script:Case.Run }
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State)|$($v.Level)|$($v.Open)" | Should -Be 'Interrupted|Warning|True'
    }

    It 'a message deleted later makes the check before it worthless' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Delete
        $null = & $script:Verify
        $script:Hook.Clear()
        & $script:Delete
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be 'Interrupted'
    }

    It 'two mailboxes with and without a result' {
        & $script:Delete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead)" | Should -Be '2 1'
        @(& $script:Entries)[-1].result | Should -Be 'INCOMPLETE'
    }
}

Describe 'Former quarantines and folders of copies' {
    BeforeAll {
        $script:Plan = {
            param([hashtable]$Item = @{}, [string[]]$Former = @(), [string[]]$Alias = @())
            $r = New-MailboxResult -Address 'a@x.test'; $r.State = 'Checked'
            $i = @{ Mailbox = 'a@x.test'; ItemId = 'i1'; FolderId = 'F1'; FolderPath = '\Inbox'; Type = 'Message'; Exact = $true; Cut = $false; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 'S'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = ''; SearchKey = 'U0s='; ChangeKey = 'c' }
            foreach ($k in $Item.Keys) { $i[$k] = $Item[$k] }
            $r.Found = @([PSCustomObject]$i, [PSCustomObject]($i + @{} | ForEach-Object { $n = $_.Clone(); $n.ItemId = 'i2'; $n.FolderPath = '\Inbox'; $n }))
            $fact = [PSCustomObject]@{ Guid = 'g'; Type = 'UserMailbox'; Hold = 'no'; HoldKind = ''; Archive = 'no'; Dn = 'CN=a'; Why = ''; Alias = $Alias }
            New-PlanContent -Mailbox @([PSCustomObject]@{ Address = 'a@x.test'; HasArchive = $false; Fact = $fact }) -Progress @{ 'a@x.test' = $r } -Fact @{ 'a@x.test' = $fact } -Condition (New-SearchCondition -MessageId 'a@x.test') -With ([ordered]@{ incident = 'INC-2026-0001'; plan = 1 }) -Former $Former
        }
        $script:Of = { param($P) "$($P.Fact.counts.messages) $($P.Fact.counts.copies)" }
    }

    It 'nothing comes into a plan from <Name>' -TestCases @(
        @{ Name = 'a mailbox that was a quarantine'; With = @{ Former = @('A@x.test') } }
        @{ Name = 'the same mailbox under an address of before'; With = @{ Former = @('old@x.test'); Alias = @('old@x.test') } }
    ) { { & $script:Plan @With } | Should -Throw '*2 in a former quarantine or in a folder of quarantine copies' }

    It 'a message in a folder of copies stays out of the plan and is named, the other one is in it' {
        $p = & $script:Plan -Item @{ FolderPath = '\INC-2026-0004 plan 001 0123456789AB\00001 x' }
        & $script:Of $p | Should -Be '1 1'
        @($p.Line | Where-Object { $_ -like '*"t":"skipped"*' })[0] | Should -BeLike '*"copy in a quarantine"*it lies in a folder of quarantine copies*'
    }

    It 'a usual folder with such a word in its name is a usual folder: <Path>' -TestCases @(@{ Path = '\INC-2026-0004' }, @{ Path = '\Re INC-2026-0004 plan 001 x' }, @{ Path = '\INC-26-1 plan 1' }) {
        & $script:Of (& $script:Plan -Item @{ FolderPath = $Path }) | Should -Be '2 0'
    }
}

Describe 'Windows Event Log' {
    It 'a missing source is named and stops nobody' {
        Mock Get-EventLogReason { 'the source is missing' }
        Write-WindowsEvent -Kind PLAN -Text 'x' | Should -Be 'the source is missing'
    }

    It 'this computer without the source says what to do' {
        if ([Environment]::OSVersion.Platform -eq 'Win32NT') { $script:EventSource = 'ExchangeReSearch-not-there' }
        try { Get-EventLogReason | Should -Match 'has none|New-EventSource\.ps1' } finally { $script:EventSource = 'ExchangeReSearch' }
    }

    It 'a deletion says why its event was not written, and has deleted' {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
        Mock Write-WindowsEvent { $script:Event = "$Kind|$Text|$($Line -join ';')|$Warning"; 'the source is missing' }
        & $script:NewDeleteCase
        try {
            & $script:Delete
            $script:Case.Control.EventLog | Should -Be 'the source is missing'
            & $script:Fate | Should -Be 'OK OK OK'
            $script:Event | Should -BeLike 'DELETED|*plan 1 run 2*'
        } finally { Close-Incident -Incident $script:Case.Incident }
    }
}
