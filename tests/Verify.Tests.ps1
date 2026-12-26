# The check of all mailboxes after a deletion, what counts as left, the events of Windows, and what
# of a former quarantine never comes into a plan

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    $script:Row = { param([hashtable]$With) [PSCustomObject]$With }
    # A plan: a, b and c were searched, d was left out by the operator. a has two messages of it
    $script:File = {
        [PSCustomObject]@{ Fact = [PSCustomObject]@{ doubt = 'of the first search' }; Rows = @(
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
        param([hashtable]$Found = @{}, [hashtable]$NotExact = @{}, [string]$Bad, [string]$Doubt, [string[]]$Without = @(), [hashtable]$Place = @{}, [string[]]$Added = @(), [hashtable]$Fate = @{}, [hashtable]$Other = @{}, [hashtable]$Unlooked = @{}, [hashtable]$Renamed = @{}, [hashtable]$Copy = @{ 1 = (New-DeleteOutcome -No 1 -Outcome OK); 2 = (New-DeleteOutcome -No 2 -Outcome OK); 3 = (New-DeleteOutcome -No 3 -Outcome OK) })
        $progress = @{}
        foreach ($a in 'a', 'b', 'c') { if ($a -in $Without) { continue }; $r = New-MailboxResult -Address "$a@x.test"; $r.Found = @($Found[$a]); $r.NotExact = @($NotExact[$a]); if ($a -ceq $Bad) { $r.Reason = 'no right' } else { $r.State = 'Checked' }; $progress["$a@x.test"] = $r }
        $ok = @{}; foreach ($n in 1..3) { $ok[$n] = New-DeleteOutcome -No $n -Outcome OK }
        $all = $ok.Clone(); foreach ($n in $Fate.Keys) { $all[$n] = New-DeleteOutcome -No $n -Outcome $Fate[$n] }
        foreach ($a in $Added) { $r = New-MailboxResult -Address $a; $r.State = 'Checked'; $r.Found = @($Found[$a]); $progress[$a] = $r }
        $file = & $script:File
        $at = Find-DeletedMessage -File $file -Outcome $all -Progress $progress
        foreach ($n in $Place.Keys) { $at[$n] = $Place[$n] }
        $r = Get-VerifyResult -File $file -Progress $progress -Outcome $all -Copy $Copy -Look @{ Place = $at; Other = $Other; Unlooked = $Unlooked; Everywhere = $true } -Doubt:([bool]$Doubt) -Scope @{ Added = @(foreach ($a in $Added) { [PSCustomObject]@{ Address = $a; Guid = "g-$a" } }); Renamed = $Renamed }
        $r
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

    It 'a message of the plan that the conditions do not find any more: <Name>' -TestCases @(
        @{ Name = 'at its place'; Place = 'There'; Is = 'b=left'; Kind = 'planned'; Say = '*1 still at the place of the plan*'; State = 'Not finished|Error' }
        @{ Name = 'in another folder'; Place = 'Elsewhere'; Is = 'b=left'; Kind = 'moved'; Say = '*1 moved or put back since the plan, in \Old'; State = 'Not finished|Error' }
        @{ Name = 'nobody could look'; Place = 'Unread'; Is = 'b=not checked'; Kind = 'notRead'; Say = 'not checked: what became of 1 message of the plan is not known: it lies in \Old'; State = 'Not proven|Warning' }
        @{ Name = 'in Recoverable Items'; Place = 'Recoverable'; Is = 'b=clean'; Kind = ''; Say = '*'; State = 'Done, partial scope|' }
    ) {
        $p = [PSCustomObject]@{ Place = $Place; Text = 'it lies in \Old'; Kind = ''; Ids = @('moved3') }
        $r = & $script:Result -Fate @{ 3 = 'FAILED' } -Place @{ 3 = $p }
        & $script:Is $r | Should -BeLike "*$Is*"
        if ($Kind) { $r.Count[$Kind] | Should -Be 1 }
        $r.Rows[1].reason | Should -BeLike $Say
        & $script:StateOf $r | Should -Be $State
        # Found by the search as well: it is one message
        if ($Place -in 'There', 'Elsewhere') {
            $r = & $script:Result -Fate @{ 3 = 'FAILED' } -Place @{ 3 = $p } -Found @{ b = @(& $script:Left $(if ($Place -eq 'There') { 'i3' } else { 'moved3' }) 'K1') }
            $r.Count.left | Should -Be 1
        }
    }

    It 'a mailbox that is new since the search is counted, checked and named' {
        $r = & $script:Result -Added 'n@x.test' -Found @{ 'n@x.test' = @(& $script:Left 'x') }
        "$($r.Count.scope) $($r.Count.read) $($r.Count.added) $($r.Count.addedRead) $($r.Count.left)" | Should -Be '5 4 1 1 1'
        (& $script:Result -Added 'n@x.test' -Unlooked @{ 'n@x.test' = 'x' }).Count.addedRead | Should -Be 0
        $r.Rows[-1].reason | Should -BeLike 'new since the search*'
    }

    It 'how many of the deleted messages are in Recoverable Items: each stands for one, and what lay there before for none' {
        $bin = @{ InRecoverable = $true; FolderPath = '\Deletions' }
        $r = & $script:Result -Found @{ a = @((& $script:Left 'r1' 'K1' $bin), (& $script:Left 'r2' 'K1' $bin), (& $script:Left 'r3' 'K7' $bin)); b = @(& $script:Left 's1' 'K1' $bin) }
        "$($r.Count.recoverable) $($r.Count.inBin)" | Should -Be '4 1'
        # Deleted, but its subject was changed before: the search does not find it, the look by its id does
        $r = & $script:Result -Place @{ 3 = [PSCustomObject]@{ Place = 'Recoverable'; Text = ''; Kind = ''; Ids = @(); Purged = $false } }
        $r.Count.inBin | Should -Be 1
    }

    It 'only what lies in Deletions can be recovered by users: <Folder>' -TestCases @(
        @{ Folder = '\Deletions'; Is = '1 0' }
        @{ Folder = '\Deletions\Old'; Is = '1 0' }
        @{ Folder = '\Purges'; Is = '0 1' }
        @{ Folder = '\DiscoveryHolds'; Is = '0 1' }
        @{ Folder = '\Versions'; Is = '0 0' }
    ) {
        $r = & $script:Result -Found @{ a = @(& $script:Left 'r1' 'K1' @{ InRecoverable = $true; FolderPath = $Folder }) }
        "$($r.Count.inBin) $($r.Count.inPurges)" | Should -Be $Is
        "$($r.Count.recoverable) $($r.Count.left)" | Should -Be '1 0'
    }

    It 'found in another mailbox: left there, once' {
        $x = & $script:Left 'far'
        $r = & $script:Result -Other @{ 'c@x.test' = @($x) }
        "$(& $script:Is $r) $($r.Count.moved)" | Should -Be 'a=clean b=clean c=left d=left out 1'
        $r.Rows[2].reason | Should -Be '1 moved or put back since the plan, in \Inbox'
        # The conditions have found it too
        (& $script:Result -Other @{ 'c@x.test' = @($x) } -Found @{ c = @($x) }).Count.left | Should -Be 1
        # A copy of an incident is no message that is left
        $r = & $script:Result -Other @{ 'c@x.test' = @(& $script:Left 'q' 'K0' @{ FolderPath = '\INC-2026-0004 plan 001 0123456789AB\00001 x' }) }
        "$($r.Count.left) $($r.Count.copies)" | Should -Be '0 1'
    }

    It 'a mailbox in which nobody could look for the messages of the plan is not checked' {
        $r = & $script:Result -Unlooked @{ 'c@x.test' = 'no right' }
        "$(& $script:Is $r) $($r.Count.read)" | Should -Be 'a=clean b=clean c=not checked d=left out 2'
        $r.Rows[2].reason | Should -Be 'not checked: messages of the plan could not be looked for in it: no right'
    }

    It 'a message without a copy that is gone is counted: <Place>' -TestCases @(@{ Place = 'Nowhere'; Is = 1 }, @{ Place = 'Recoverable'; Is = 1 }, @{ Place = 'There'; Is = 0 }, @{ Place = 'Unread'; Is = 0 }) {
        $p = [PSCustomObject]@{ Place = $Place; Text = 'x'; Kind = ''; Ids = @(); Purged = $false }
        $r = & $script:Result -Fate @{ 3 = 'NOT STARTED' } -Place @{ 3 = $p } -Copy @{ 1 = (New-DeleteOutcome -No 1 -Outcome OK); 2 = (New-DeleteOutcome -No 2 -Outcome OK) }
        $r.Count.noCopyGone | Should -Be $Is
        # With a copy it is told by its outcome
        (& $script:Result -Fate @{ 3 = 'NOT STARTED' } -Place @{ 3 = $p }).Count.noCopyGone | Should -Be 0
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
        $script:Scope = @('a@x.test', 'b@x.test', 'c@x.test' | ForEach-Object { [PSCustomObject]@{ Address = $_; HasArchive = $false } })
        # The window keeps what was read
        $script:Kept = $null
        $script:RowsOf = { param($Answer) (Read-IncidentFile -Path (Join-Path $script:Case.Incident.Path $Answer.File) -Kind verify -Sha256 $Answer.Sha256).Rows }
        $script:Verify = {
            param([hashtable]$Condition = (New-SearchCondition -MessageId 'a@x.test'), [switch]$Rest, [int]$AtOnce = 1)
            $c = $script:Case
            $progress = if ($Rest) { $script:Kept } else { New-SearchProgress -Mailbox $script:Scope }
            if ($Rest) { Reset-OldReading -Progress $progress }
            $pending = if ($Rest) { @(Reset-UncheckedMailbox -Mailbox $script:Scope -Progress $progress) } else { $script:Scope }
            $script:Kept = $progress
            $control = New-SearchControl -Mailbox $pending -Progress $progress
            $script:Control = $control
            $answer = @{ Count = $null }
            $entry = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
            Invoke-PlanVerify -Connection (& $script:Https) -Condition $Condition -Progress $progress -Control $control -Answer $answer -AtOnce $AtOnce -Init 'x' -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; Entry = $entry; PlanPath = $c.Path; Sha256 = $c.Sha; Deletion = $c.Control; Copies = $c.Copies }
            $answer
        }
    }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'reads all mailboxes of the scope, writes its file and its entry, and a restart knows it' {
        & $script:Delete
        $script:Boxes['e@x.test'] = @{}
        $a = & $script:Verify
        "$($a.Count.left) $($a.Count.read) $($a.Count.recoverable) $($a.Count.inBin) $($a.Count.added) $($a.File)" | Should -Be '0 4 3 3 1 verify-001.jsonl'
        ((ConvertTo-UtcTime $a.Count.to) - (ConvertTo-UtcTime $a.Count.from)).TotalSeconds | Should -BeGreaterOrEqual 0
        # e has come since the search: it was searched too
        $script:Calls -join ',' | Should -Match 'FindItem e'
        $e = @(& $script:Entries)[-1]
        "$($e.type) $($e.result) $($e.file) $($e.sha256 -ceq $a.Sha256)" | Should -Be 'VERIFY OK verify-001.jsonl True'
        & $script:Requests | Should -Be 3
        $story = & $script:Reopen
        (Get-StoryView -Story $story).State | Should -Be 'Done'
        $again = Read-VerifyFile -Path (Join-Path $script:Case.Incident.Path $a.File) -Sha256 $a.Sha256
        "$($again.Count.left) $($again.Table.Total)" | Should -Be '0 4'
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

    It 'the subject was changed, so the conditions do not find it: <Name>' -TestCases @(
        @{ Name = 'at its place'; Do = {}; Count = '1 1 0'; State = 'Not finished' }
        @{ Name = 'and it was moved'; Do = { $script:Mail[1].Folder = 'F2'; $script:Mail[1].Id = 'other' }; Count = '1 0 1'; State = 'Not finished' }
        @{ Name = 'and it lies in an archive that is new since the search'; Do = { $script:Boxes['b@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111112' }; $script:Mail[1].Folder = 'A1'; $script:Mail[1].Id = 'other' }; Count = '1 0 1'; State = 'Not finished' }
        @{ Name = 'and the mailbox cannot be looked into by the id'; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } } }; Count = '1 1 0'; State = 'Not finished' }
    ) {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Delete
        $script:Hook.Clear()
        $script:Mail[1].Subject = 'note to self'
        & $Do
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.planned) $($a.Count.moved)" | Should -Be $Count
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be $State
        @(& $script:Entries)[-1].result | Should -Be 'INCOMPLETE'
    }

    It 'green speaks of every message of the plan: <Name>' -TestCases @(
        @{ Name = 'all in Recoverable Items'; Do = {}; Is = '0 0 0 0|'; Result = 'OK' }
        @{ Name = 'one is purged by its owner'; Do = { $script:Mail.RemoveAt(1) }; Is = '0 0 0 0|'; Result = 'OK' }
        @{ Name = 'put back with another subject'; Do = { $m = $script:Mail[1]; $m.Id = 'back'; $m.Folder = 'F1'; $m.Subject = 'note' }; Is = '1 1 0 0|b=1 moved or put back since the plan, in \Inbox'; Result = 'INCOMPLETE' }
        @{ Name = 'put back into another mailbox with another subject'; Do = { $m = $script:Mail[1]; $m.Id = 'back'; $m.Mailbox = 'c@x.test'; $m.Folder = 'F2'; $m.Subject = 'note' }; Is = '1 1 0 0|c=1 moved or put back since the plan, in \2026'; Result = 'INCOMPLETE' }
        @{ Name = 'gone from its own, and another mailbox cannot be looked into for it'; Do = { $script:Mail.RemoveAt(1); $script:Hook.FindItem = { param($Who, $Ask) if ($Who -like 'c*' -and "$($Ask.OuterXml)" -match 'InternetMessageId"[^>]*/><t:Constant') { 'ErrorAccessDenied' } } }; Is = '0 0 0 1|c=not checked: messages of the plan could not be looked for in it: *'; Result = 'INCOMPLETE' }
    ) {
        & $script:Delete
        & $Do
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        $said = (@(& $script:RowsOf $a | Where-Object { $_.state -cne 'clean' } | ForEach-Object { "$($_.address -replace '@.*')=$($_.reason)" }) -join ' ')
        "$($a.Count.left) $($a.Count.moved) $($a.Count.fresh) $($a.Count.notRead)|$said" | Should -BeLike $Is
        @(& $script:Entries)[-1].result | Should -Be $Result
        # What the program has deleted stays deleted by it
        & $script:Fate | Should -Be 'OK OK OK'
    }

    It 'moved by its owner to another mailbox with another subject, <Name>' -TestCases @(@{ Name = 'nothing stays behind'; Bin = $false }, @{ Name = 'one stays in Recoverable Items, as Outlook does it'; Bin = $true }) {
        $m = $script:Mail[1]
        if ($Bin) { & $script:AddMail 'b@x.test' 'trace' @{ Folder = 'R1' } }
        $m.Mailbox = 'c@x.test'; $m.Id = 'shared'; $m.Subject = 'note'
        & $script:Delete
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.moved)" | Should -Be '1 1'
        & $script:Fate | Should -BeLike 'OK MOVED OR GONE:* OK'
        @(& $script:RowsOf $a | Where-Object address -eq 'c@x.test')[0].reason | Should -BeLike '1 moved*'
    }

    It 'one in Recoverable Items does not speak for the message in another mailbox: <Name>' -TestCases @(
        @{ Name = 'deleted by the program, put back, and moved with a trace'; Lost = ''; Check = $false; Fate = 'OK OK OK' }
        @{ Name = 'the answer was lost, nothing was deleted, its owner has moved it'; Lost = 'silent'; Check = $false; Fate = 'OK OK OK:OnlyFound' }
        @{ Name = 'the same, and Check unknown came first'; Lost = 'silent'; Check = $true; Fate = 'OK OK OK:OnlyFound' }
    ) {
        $script:Lost = $Lost
        if ($Lost) { $script:Hook.DeleteItem = { param($Who) if ($Who -like 'c*') { $script:Lost } } }
        & $script:Delete
        $script:Hook.Clear()
        if ($Lost) { $m = $script:Mail[2]; & $script:AddMail 'c@x.test' 'trace' @{ Folder = 'R1' }; $m.Mailbox = 'a@x.test'; $m.Id = 'shared'; $m.Subject = 'note' }
        else { & $script:AddMail 'a@x.test' 'shared' @{ Subject = 'note' } }
        if ($Check) { & $script:Delete -Check -Messages 0; & $script:Fate | Should -Be $Fate }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        & $script:Fate | Should -Be $Fate
        "$($a.Count.left) $($a.Count.moved) $($a.Count.notRead)" | Should -Be '1 1 0'
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be 'Not finished'
    }

    It 'found only in Recoverable Items and nowhere else: green, and not called removed' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'c*') { 'lost' } }
        & $script:Delete
        $script:Hook.Clear()
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.notRead) $($a.Count.removed) $($a.Count.removedIn) $($a.Count.inBin)" | Should -Be '0 0 2 2 3'
        $row = @(& $script:RowsOf $a | Where-Object address -eq 'c@x.test')[0]
        "$($row.state) $($row.deleted) $($row.reason)" | Should -Be 'clean 0 1 found in Recoverable Items, not confirmed by the server'
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State) $($v.Text)" | Should -BeLike 'Done*Removed: 2 messages from 2 mailboxes, 1 message found in Recoverable Items, 0 left'
        # With too many MessageIds nobody can say it of that one
        $was = $script:VerifyMostIds; $script:VerifyMostIds = 0
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay') } finally { $script:VerifyMostIds = $was }
        "$($a.Count.notRead) $($a.Count.inBin)" | Should -Be '1 3'
    }

    It 'a calendar entry without an answer that lies in Recoverable Items: not green' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('c@x.test', 'i2', @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }))
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'c*') { 'lost' } }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Delete -Check -Messages 0
        & $script:Fate | Should -Be 'OK OK:OnlyFound'
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.notRead) $($a.Count.inBin)" | Should -Be '1 2'
        @(& $script:RowsOf $a | Where-Object address -eq 'c@x.test')[0].reason | Should -BeLike '*who has put it there is not known, and without a whole MessageId*'
    }

    It 'an older one that was purged since does not stand for the one that was put back' {
        Close-Incident -Incident $script:Case.Incident
        $line = ConvertTo-Json -Compress ([ordered]@{ t = 'skipped'; skip = 'in Recoverable Items'; mailbox = 'a@x.test'; itemId = 'old'; folderId = 'R1'; folder = '\Deletions'; archive = $false; type = 'Message'; meetingKey = ''; messageId = '<a@x.test>'; cut = $false; searchKey = 'U0s='; class = 'IPM.Note' })
        & $script:NewDeleteCase -More @(, @('a@x.test', 'old', @{ Folder = 'R1' })) -Skip @($line)
        & $script:Delete
        $m = $script:Mail[0]; $m.Id = 'back'; $m.Folder = 'F1'; $m.Subject = 'note'
        @($script:Mail | Where-Object Id -eq 'old')[0].Id = 'old-again'
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.moved)" | Should -Be '1 1'
    }

    It 'the MessageId of a message held back is looked for in all mailboxes too' {
        Close-Incident -Incident $script:Case.Incident
        $line = ConvertTo-Json -Compress ([ordered]@{ t = 'skipped'; skip = 'not mail'; mailbox = 'c@x.test'; itemId = 'h1'; folderId = 'F1'; folder = '\Inbox'; archive = $false; type = 'Message'; meetingKey = ''; messageId = '<h@x.test>'; cut = $false; searchKey = 'SEVMRA=='; class = 'IPM.Task' })
        & $script:NewDeleteCase -More @(@('c@x.test', 'h1', @{ Mid = '<h@x.test>'; Key = 'SEVMRA=='; Subject = 'note' }), @('a@x.test', 'h2', @{ Mid = '<h@x.test>'; Key = 'SEVMRA=='; Subject = 'note' })) -Skip @($line)
        & $script:Delete
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.leftIn)" | Should -Be '2 2'
    }

    It 'more MessageIds than are looked for: what the server has confirmed stays green, and the page says so' {
        & $script:Delete
        $was = $script:VerifyMostIds; $script:VerifyMostIds = 0
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay') } finally { $script:VerifyMostIds = $was }
        "$($a.Count.notRead) $($a.Count.notAsked)" | Should -Be '0 3'
        @(& $script:Entries)[-1].counts.notAsked | Should -Be 3
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be 'Done'
        # The search by that MessageId has looked for it everywhere already
        $script:VerifyMostIds = 0
        try { $a = & $script:Verify } finally { $script:VerifyMostIds = $was }
        $a.Count.notAsked | Should -Be 0
    }

    It 'all mailboxes are searched a second time only when the conditions were not the MessageId alone: <Name>' -TestCases @(
        @{ Name = 'the MessageId'; With = @{ MessageId = 'a@x.test' }; Twice = $false }
        @{ Name = 'another MessageId'; With = @{ MessageId = 'b@x.test' }; Twice = $true }
        @{ Name = 'and a subject'; With = @{ MessageId = 'a@x.test'; Subject = 'Pay' }; Twice = $true }
        @{ Name = 'and a sender'; With = @{ MessageId = 'a@x.test'; Sender = 'x' }; Twice = $true }
        @{ Name = 'and a time from'; With = @{ MessageId = 'a@x.test'; From = [datetime]'2026-12-25' }; Twice = $true }
        @{ Name = 'and a time to'; With = @{ MessageId = 'a@x.test'; Before = [datetime]'2026-12-25' }; Twice = $true }
        @{ Name = 'and an attachment'; With = @{ MessageId = 'a@x.test'; HasAttachment = $false }; Twice = $true }
    ) {
        & $script:Delete
        $c = @{ MessageId = ''; Sender = ''; Subject = ''; From = $null; Before = $null; HasAttachment = $null }
        foreach ($k in $With.Keys) { $c[$k] = $With[$k] }
        $script:Asked2 = 0
        Mock Search-EwsMailboxList { $script:Asked2++; foreach ($m in $Mailbox) { $Progress["$($m.Address)"].State = 'Checked' } }
        $f = Read-IncidentFile -Path $script:Case.Path -Kind plan
        $p = New-SearchProgress -Mailbox $script:Scope
        foreach ($m in $script:Scope) { $r = $p[$m.Address]; $r.State = 'Checked'; $r.Found = @([PSCustomObject]@{ ItemId = "r-$($m.Address)"; SearchKey = 'U0s='; MessageId = '<a@x.test>'; InRecoverable = $true; FolderPath = '\Deletions' }) }
        $null = Find-OpenMessage -Connection @{} -File $f -Outcome $script:Case.Control.Outcome -Progress $p -Control (New-SearchControl -Mailbox $script:Scope -Progress $p) -Mailbox $script:Scope -Condition $c
        $script:Asked2 | Should -Be ([int]$Twice)
    }

    It 'stopped before the other mailboxes were searched: none of them is checked' {
        & $script:Delete
        $script:Mail.RemoveAt(1)
        $script:Hook.GetItem = { $script:Control.Stop = $true; $script:Control.Halted = 'stopped by the operator' }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.read) $($a.Count.notRead)" | Should -Be '0 3'
        @(& $script:RowsOf $a | Where-Object address -eq 'a@x.test')[0].reason | Should -Be 'not checked: messages of the plan could not be looked for in it: the check was ended before'
    }

    It 'the connection is lost while the other mailboxes are searched: the check says why' {
        & $script:Delete
        $script:Hook.FindItem = { param($Who, $Ask) if ("$($Ask.OuterXml)" -match 'InternetMessageId"[^>]*/><t:Constant') { 'silent' } }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        $a.Count.notRead | Should -Be 3
        $a.Reason | Should -Not -BeNullOrEmpty
    }

    It 'a MessageId with spaces around it is found in another mailbox' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('b@x.test', 'i2', @{ Mid = ' <sp@x.test> '; Key = 'S1g=' }))
        & $script:Delete
        $m = $script:Mail[1]; $m.Id = 'far'; $m.Mailbox = 'a@x.test'; $m.Folder = 'F1'; $m.Subject = 'note'
        (& $script:Verify -Condition (New-SearchCondition -Subject 'Pay')).Count.left | Should -Be 1
    }

    It 'Retry unchecked finds a message that was put back into a mailbox after its reading' {
        & $script:Delete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        (& $script:Verify).Count.notRead | Should -Be 1
        $script:Hook.Clear()
        $m = $script:Mail[0]; $m.Folder = 'F1'; $m.Id = 'back'
        $a = & $script:Verify -Rest
        "$($a.Count.left) $($a.Count.leftIn) $($a.Count.notRead)" | Should -Be '1 1 0'
    }

    It 'a hold copy stays also of a message that was only found' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'lost' } }
        & $script:Delete
        $script:Hook.Clear()
        $null = & $script:Delete -Check -Messages 0
        & $script:Fate | Should -Be 'OK:OnlyFound - -'
        "$((& $script:Verify).Count.onHold)" | Should -Be '1'
    }

    It 'two of the same in Recoverable Items: the one its user can recover counts first' {
        $bin = { param($Id, $Folder) & $script:Left $Id 'K1' @{ InRecoverable = $true; FolderPath = $Folder } }
        $r = & $script:Result -Found @{ a = @((& $bin 'r1' '\Purges'), (& $bin 'r2' '\Deletions')) }
        "$($r.Count.inBin) $($r.Count.inPurges)" | Should -Be '1 0'
        # The look by the id does the same
        $script:Two = @((& $bin 'p1' '\Purges'), (& $bin 'p2' '\Deletions'))
        Mock Read-PlannedItem { @{ 1 = [PSCustomObject]@{ Code = 'ErrorItemNotFound' } } }
        Mock Search-EwsMailbox { [PSCustomObject]@{ State = 'Checked'; Found = $script:Two } }
        $of = @{ Items = @([PSCustomObject]@{ no = 1; itemId = 'i1'; messageId = '<a@x.test>'; searchKey = 'K1' }); Before = @{}; Now = @{ Has = $false; Why = '' } }
        $p = (Find-PlannedItem -Run @{ Mailboxes = @{ 'a@x.test' = $of }; Control = @{ Outcome = @{} }; Connection = @{} } -Mailbox 'a@x.test' -Item $of.Items)[1]
        "$($p.Place) $($p.Purged)" | Should -Be 'Recoverable False'
    }

    It 'nothing is asked again for what the search has found in Recoverable Items' {
        & $script:Delete
        $null = & $script:Verify
        @($script:Calls | Where-Object { $_ -like 'GetItem [abc]' }).Count | Should -BeGreaterThan 0
        $script:Calls.Clear()
        $null = & $script:Verify
        @($script:Calls | Where-Object { $_ -like 'GetItem*' }).Count | Should -Be 0
    }

    It 'held back by the plan, <Name>' -TestCases @(
        @{ Name = 'a calendar entry with another subject'; With = @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }; Do = {}; Is = '1 1 0'; Reason = '1 held back by the plan, in \Inbox' }
        @{ Name = 'a calendar entry that was moved too'; With = @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }; Do = { $script:Mail[3].Id = 'x'; $script:Mail[3].Folder = 'F2' }; Is = '1 1 0'; Reason = '1 held back by the plan, in \2026' }
        @{ Name = 'a calendar entry its owner has deleted'; With = @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }; Do = { $script:Mail[3].Id = 'x'; $script:Mail[3].Folder = 'R1' }; Is = '0 0 1'; Reason = '*it lies in Recoverable Items, but who has put it there is not known, and without a whole MessageId*' }
        @{ Name = 'a calendar entry that is nowhere'; With = @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }; Do = { $script:Mail.RemoveAt(3) }; Is = '0 0 1'; Reason = '*without a whole MessageId it cannot be looked for in the others' }
        @{ Name = 'a message whose MessageId is known in part'; With = @{ Mid = "<$('y' * 254)"; Cut = $true }; Do = {}; Is = '1 1 0'; Reason = '1 held back by the plan, in \Inbox' }
        @{ Name = 'a message whose MessageId is known in part, moved to another mailbox with a trace'; With = @{ Mid = "<$('y' * 254)"; Cut = $true }; Do = { $script:Mail[3].Id = 'x'; $script:Mail[3].Folder = 'R1' }; Is = '0 0 1'; Reason = '*who has put it there is not known*' }
        @{ Name = 'a message whose MessageId is known in part, nowhere'; With = @{ Mid = "<$('y' * 254)"; Cut = $true }; Do = { $script:Mail.RemoveAt(3) }; Is = '0 0 1'; Reason = '*without a whole MessageId*' }
        @{ Name = 'no mail and no MessageId, moved'; With = @{ Class = 'IPM.Contact'; Mid = '' }; Do = { $script:Mail[3].Id = 'x'; $script:Mail[3].Folder = 'F2' }; Is = '1 1 0'; Reason = '1 held back by the plan, in \2026' }
        @{ Name = 'its mailbox gives no answer to the id'; With = @{ Class = 'IPM.Contact'; Mid = '' }; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } } }; Is = '0 0 1'; Reason = '*what became of 1 message of the plan is not known*' }
    ) {
        Close-Incident -Incident $script:Case.Incident
        $line = [ordered]@{ t = 'skipped'; skip = 'held back'; mailbox = 'c@x.test'; itemId = 'h1'; folderId = 'F1'; folder = '\Inbox'; archive = $false; type = $(if ($With.Meet) { 'Meeting' } else { 'Message' }); meetingKey = "$($With.Meet)"; messageId = $With.Mid; cut = [bool]$With.Cut; searchKey = 'SEVMRA=='; class = "$($With.Class)" }
        $mail = $With.Clone(); $mail.Remove('Cut'); $mail.Key = 'SEVMRA=='
        & $script:NewDeleteCase -More @(, @('c@x.test', 'h1', $mail)) -Skip @(ConvertTo-Json -Compress $line)
        & $script:Delete
        $script:Mail[3].Subject = 'note'
        & $Do
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.heldBack) $($a.Count.notRead)" | Should -Be $Is
        @(& $script:RowsOf $a | Where-Object address -eq 'c@x.test')[0].reason | Should -BeLike $Reason
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be $(if ($Is[0] -eq '1') { 'Not finished' } elseif ($Is -like '*1') { 'Not proven' } else { 'Done' })
    }

    It 'what lay in Recoverable Items, is a copy, or belongs to a mailbox left out needs no answer' {
        $row = { param($Skip, $Box, $Id) [PSCustomObject]@{ t = 'skipped'; skip = $Skip; mailbox = $Box; itemId = $Id } }
        $f = [PSCustomObject]@{ Rows = @([PSCustomObject]@{ t = 'mailbox'; address = 'a'; state = 'read' }, [PSCustomObject]@{ t = 'mailbox'; address = 'd'; state = 'left out' }, (& $row 'in Recoverable Items' 'a' '1'), (& $row 'copy in a quarantine' 'a' '2'), (& $row 'held back' 'D' '3'), (& $row 'not mail' 'a' '4'), (& $row 'calendar entry held back' 'a' '5')) }
        (@(Get-HeldRow -File $f | ForEach-Object { "$($_.itemId):$($_.no)" }) -join ' ') | Should -Be '4:-1 5:-2'
    }

    It 'more than <Most> MessageIds are not looked for in all mailboxes, and it says so' -TestCases @(@{ Most = 1; Not = 2 }, @{ Most = 2; Not = 0 }) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = '<1@x.test>' }), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }), @('c@x.test', 'i3'))
        & $script:Delete
        # The server has not confirmed these two
        foreach ($n in 1, 2) { $script:Case.Control.Outcome[$n].code = $script:OnlyFound }
        $script:Mail.RemoveAt(0); $script:Mail.RemoveAt(0)
        $was = $script:VerifyMostIds; $script:VerifyMostIds = $Most
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay') } finally { $script:VerifyMostIds = $was }
        "$($a.Count.left) $($a.Count.notRead)" | Should -Be "0 $Not"
        if ($Not) { @(& $script:RowsOf $a)[0].reason | Should -BeLike '*2 messages are not in their mailboxes any more, or nobody knows who has deleted them. More than 1 are not looked for in the others*' }
        # The third one was deleted by this program: with it there are more than two of them
        $a.Count.notAsked | Should -Be 1
    }

    It 'deleted with an answer of the server and nowhere in its mailbox: these are looked for first, and those above the limit make it grey' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = '<1@x.test>' }), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }), @('c@x.test', 'i3'))
        & $script:Delete
        $script:Mail.RemoveAt(0); $script:Mail.RemoveAt(0)
        $was = $script:VerifyMostIds; $script:VerifyMostIds = 1
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay') } finally { $script:VerifyMostIds = $was }
        "$($a.Count.left) $($a.Count.notRead) $($a.Count.purged) $($a.Count.notAsked) $($a.Count.notSought)" | Should -Be '0 0 1 1 1'
        @(& $script:RowsOf $a)[0].reason | Should -Be '1 deleted by this program, purged since'
        @(& $script:RowsOf $a)[1].reason | Should -Be '1 deleted by this program, not in the mailbox any more and could not be looked for in the others'
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State)|$($v.Level)|$($v.Open)|$($v.Text)" | Should -Be 'Done, not all looked for||False|0 left where they were. 1 deleted message could not be looked for in other mailboxes'
        $rep = Get-IncidentReport -Path $script:Case.Incident.Path
        "$($rep.Text)" | Should -Be '0 left where they were. 1 deleted message could not be looked for in other mailboxes'
        ($rep.Numbers | Where-Object Name -Like '*could not be looked for in others').Value | Should -Be 1
        "$(@($rep.Mailboxes).Count) $($rep.Mailboxes[0].Mailbox) $($rep.Mailboxes[0].State)" | Should -Be '1 b@x.test not looked for in others'
        @(Get-DeleteDetail -Count (Get-DeleteCount -Control $script:Case.Control) -Verify $a.Count -Quarantine 'q' -Folder 'f') -join "`n" | Should -BeLike '*1 deleted message is in no part of its mailbox any more: purged, or put back and moved to somebody else. It could not be looked for*1 of 3 deleted messages is not in Recoverable Items any more: deleted by this program, purged since*'
    }

    It 'confirmed, brought back by its owner and moved to another mailbox: <Name>' -TestCases @(
        @{ Name = 'found, although there are more MessageIds than the limit'; Mid = '<1@x.test>'; Most = 2; Is = '1 0 Not finished' }
        @{ Name = 'a MessageId that is cut off'; Mid = "<$('x' * 300)@x.test>"; Most = 200; Is = '0 1 Done, not all looked for' }
        @{ Name = 'no MessageId'; Mid = ''; Most = 200; Is = '0 1 Done, not all looked for' }
        @{ Name = 'a MessageId of a few characters'; Mid = '<1>'; Most = 200; Is = '0 1 Done, not all looked for' }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', (@{ Mid = $Mid; Key = 'S0VZMQ==' } + $(if ($Mid) { @{} } else { @{ Class = 'IPM.Appointment'; Meet = 'TUs=' } }))), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }), @('c@x.test', 'i3'))
        & $script:Delete
        $script:Mail.RemoveAt(0)
        & $script:AddMail 'c@x.test' 'z1' @{ Mid = $Mid; Key = 'S0VZMQ=='; Subject = 'note'; Folder = 'F2' }
        $was = $script:VerifyMostIds; $script:VerifyMostIds = $Most
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay') } finally { $script:VerifyMostIds = $was }
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($a.Count.left) $($a.Count.notSought) $($v.State)" | Should -Be $Is
        $v.Level | Should -Not -Be 'Ok'
    }

    It 'not in Recoverable Items any more, and <Name>: <Is>' -TestCases @(
        @{ Name = 'every mailbox was looked through'; Do = {}; Is = 'purged' }
        @{ Name = 'the look for it broke off'; Do = { $script:Hook.FindItem = { param($Who, $Ask) if ($Who -like 'c*' -and @(Get-EwsNode $Ask '//t:Contains/t:Constant' | Where-Object { $_.GetAttribute('Value') -like '*1@x.test*' }).Count) { 'silent' } } }; Is = 'away' }
        @{ Name = 'it lies in the mailbox of somebody else'; Do = { & $script:AddMail 'c@x.test' 'z1' @{ Mid = '<1@x.test>'; Key = 'S0VZMQ=='; Subject = 'note'; Folder = 'F2' } }; Is = 'away' }
        @{ Name = 'somebody else has deleted it there'; Do = { & $script:AddMail 'c@x.test' 'z1' @{ Mid = '<1@x.test>'; Key = 'S0VZMQ=='; Subject = 'note'; Folder = 'R1' } }; Is = 'away' }
    ) {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = '<1@x.test>'; Key = 'S0VZMQ==' }), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }), @('c@x.test', 'i3'))
        & $script:Delete
        $script:Mail.RemoveAt(0)
        & $Do
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.purged) $($a.Count.away)" | Should -Be $(if ($Is -eq 'purged') { '1 0' } else { '0 1' })
        $row = @(& $script:RowsOf $a | Where-Object address -EQ 'a@x.test')[0].reason
        $row | Should -BeLike $(if ($Is -eq 'purged') { '1 deleted by this program, purged since' } else { '*1 deleted by this program, not in Recoverable Items any more, and where it is is not known*' })
        $said = @(Get-DeleteDetail -Count (Get-DeleteCount -Control $script:Case.Control) -Verify $a.Count -Quarantine 'q' -Folder 'f') -join "`n"
        $said | Should -BeLike $(if ($Is -eq 'purged') { '*1 of 3 deleted messages is not in Recoverable Items any more: deleted by this program, purged since*' } else { '*1 of 3 deleted messages is not in Recoverable Items any more, and where it is is not known*' })
        $said | Should -Not -BeLike '*not found in Recoverable Items*'
        (Get-IncidentReport -Path $script:Case.Incident.Path).Numbers | Where-Object { $_.Name -like '*where they are is not known' } | ForEach-Object Value | Should -Be ([int]($Is -eq 'away'))
    }

    It 'purged since is not said when <Name>' -TestCases @(
        @{ Name = 'a mailbox was not read'; With = @{ Bad = 'c' } }
        @{ Name = 'a mailbox was left out'; With = @{}; Out = $true }
        @{ Name = 'the list of the mailboxes may not be complete'; With = @{ Doubt = 'x' } }
        @{ Name = 'nothing of that'; With = @{}; Purged = 1 }
    ) {
        param($Name, $With, [switch]$Out, [int]$Purged = 0)
        # Only what the name says is wrong
        $script:Was = $script:File; $script:Out = $Out
        $script:File = { $f = & $script:Was; $f.Rows = @($f.Rows | Where-Object { $script:Out -or $_.state -cne 'left out' }); $f }
        try { $r = & $script:Result @With -Place @{ 1 = [PSCustomObject]@{ Place = 'Nowhere'; Text = ''; Kind = ''; Ids = @(); Purged = $false; Bin = $false } } } finally { $script:File = $script:Was }
        $r.Count.leftOut | Should -Be ([int][bool]$Out)
        "$($r.Count.purged) $($r.Count.away)" | Should -Be "$Purged $(1 - $Purged)"
    }

    It 'the search itself has looked for its MessageId everywhere, however short it is: green' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Mid = '<ab>' }))
        & $script:Delete
        $script:Mail.RemoveAt(0)
        $a = & $script:Verify -Condition (New-SearchCondition -MessageId 'ab')
        "$($a.Count.tooShort) $($a.Count.notSought) $((Get-StoryView -Story (& $script:Reopen)).State)" | Should -Be '0 0 Done'
    }

    It 'Stop while the messages are looked for in their own mailboxes: no other one is asked, and those messages count as not known' {
        & $script:Delete
        $script:Calls.Clear()
        $script:Hook.GetItem = { $script:Control.Stop = $true; $script:Control.Halted = 'stopped by the operator' }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'other')
        (@($script:Calls | Where-Object { $_ -like 'GetItem*' } | ForEach-Object { ($_ -split ' ')[1] } | Select-Object -Unique) -join ',') | Should -Be 'a'
        $a.Count.notRead | Should -Be 3
        @(& $script:RowsOf $a | Where-Object address -EQ 'c@x.test')[0].reason | Should -BeLike '*they were not looked for, the check was ended before*'
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be 'Not proven'
    }

    It 'an answer that comes after three silent mailboxes does not let the look go on' {
        $work = @{ Queue = (New-Object System.Collections.Queue (, @('a', 'b'))); Open = @{ a = @(1); b = @(1) }; Found = @{}; Done = 0; Silent = 2 }
        # Another thread has counted the third one meanwhile
        Mock Find-PlannedItem { $work.Silent = 3; @{ 1 = [PSCustomObject]@{ Kind = '' } } }
        Step-PlannedLook -Run @{} -Work $work -Control @{ Stop = $false; Lost = '' }
        "$($work.Silent) $($work.Queue.Count)" | Should -Be '3 1'
    }

    It 'without a MessageId, deleted with an answer and nowhere any more: grey, it cannot be looked for' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Class = 'IPM.Appointment'; Mid = ''; Meet = 'TUs=' }))
        & $script:Delete
        & $script:Fate | Should -Be 'OK'
        $script:Mail.RemoveAt(0)
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.notRead) $($a.Count.purged) $($a.Count.notSought)" | Should -Be '0 0 1'
        (Get-StoryView -Story (& $script:Reopen)).State | Should -Be 'Done, not all looked for'
    }

    It 'a MessageId of a few characters is searched for nowhere, and named: found in Recoverable Items or not' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = '<1>' }), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }))
        & $script:Delete
        $script:Mail.RemoveAt(0)
        $script:Ids = @()
        $script:Hook.FindItem = { param($Who, $Ask) foreach ($n in Get-EwsNode $Ask '//t:Contains/t:Constant') { $script:Ids += $n.GetAttribute('Value') } }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        $script:Ids | Should -Contain '<2@x.test>'
        $script:Ids | Should -Not -Contain '<1>'
        "$($a.Count.left) $($a.Count.notRead) $($a.Count.tooShort) $($a.Count.notSought)" | Should -Be '0 0 0 1'
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State)|$($v.Level)|$($v.Text)" | Should -Be 'Done, not all looked for||0 left where they were. 1 deleted message could not be looked for in other mailboxes'
        & $script:AddMail 'a@x.test' 'bin' @{ Mid = '<1>'; Folder = 'R1' }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.tooShort) $($a.Count.notSought) $((Get-StoryView -Story (& $script:Reopen)).State)" | Should -Be '1 0 Done'
        @(Get-DeleteDetail -Count (Get-DeleteCount -Control $script:Case.Control) -Verify $a.Count -Quarantine 'q' -Folder 'f') -join "`n" | Should -BeLike '*1 message has a MessageId that is too short to be looked for in other mailboxes*'
    }

    It 'a message with a MessageId of a few characters that nobody has confirmed: its mailbox is not checked' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(, @('a@x.test', 'i1', @{ Mid = '<1>' }))
        & $script:Delete
        $script:Case.Control.Outcome[1].code = $script:OnlyFound
        $script:Mail.RemoveAt(0)
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        @(& $script:RowsOf $a)[0].reason | Should -BeLike '*with a MessageId as short as <1> it cannot be looked for in the others*'
        # In its own mailbox it is found by its SearchKey
        & $script:AddMail 'a@x.test' 'x1' @{ Mid = '<1>'; Subject = 'note'; Folder = 'F2' }
        (& $script:Verify -Condition (New-SearchCondition -Subject 'Pay')).Count.left | Should -Be 1
    }

    It 'the copy of an earlier incident is not left, also with too many MessageIds' {
        & $script:Delete
        & $script:AddMail 'a@x.test' 'copy' @{ Folder = 'FC'; Subject = 'note' }
        $script:Mail[0].Folder = 'RV'
        $was = $script:VerifyMostIds; $script:VerifyMostIds = 0
        try { $a = & $script:Verify -Condition (New-SearchCondition -Subject 'other') } finally { $script:VerifyMostIds = $was }
        $a.Count.left | Should -Be 0
    }

    It 'the messages of the plan are looked for in several mailboxes at once, and the page says how far it is' {
        & $script:Delete
        $script:Workers = @()
        Mock Invoke-Worker { $script:Workers += "$Command $Count"; & $Command @Parameters }
        $script:Far = @()
        $script:Hook.GetItem = { $script:Far += (Get-DeleteState -Count @{ total = 3 } -Phase Verifying -Look (Get-VerifyLook -Control $script:Control)).Text }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'other') -AtOnce 2
        $script:Workers | Should -Contain 'Step-PlannedLook 2'
        $a.Count.notRead | Should -Be 0
        $script:Far -join '|' | Should -Be ((0..2 | ForEach-Object { "Checking again: looking for the messages of the plan in their own mailboxes, $_ of 3" }) -join '|')
        (Get-DeleteState -Count @{ total = 3 } -Phase Verifying -Look (Get-VerifyLook -Control $script:Control)).Text | Should -Be 'Checking again: looking for 1 MessageId in all mailboxes, 3 of 3'
    }

    It 'three mailboxes without an answer end the look: the others are not checked' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        & $script:Delete
        $script:Boxes['d@x.test'] = @{}; $script:Calls.Clear()
        $script:Hook.GetItem = { 'silent' }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'other')
        (@($script:Calls | Where-Object { $_ -like 'GetItem*' } | ForEach-Object { ($_ -split ' ')[1] } | Select-Object -Unique) -join ',') | Should -Be 'a,b,c'
        $a.Count.read | Should -Be 0
    }

    It 'the other mailboxes are asked for several MessageIds at once' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = '<1@x.test>' }), @('b@x.test', 'i2', @{ Mid = '<2@x.test>' }), @('c@x.test', 'i3'))
        & $script:Delete
        $script:Mail.RemoveAt(0); $script:Mail.RemoveAt(0)
        $script:Most = 0
        $script:Hook.FindItem = { param($Who, $Ask) $n = @(Get-EwsNode $Ask '//t:Contains').Count; if ($n -gt $script:Most) { $script:Most = $n } }
        $null = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        # Also for the one that lies in Recoverable Items
        $script:Most | Should -Be 3
    }

    It 'in the other mailboxes only the whole MessageId counts, and what somebody has deleted there does not' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1', @{ Mid = 'a@x.test' }), @('c@x.test', 'i3')) -More @(@('c@x.test', 'near', @{ Mid = '<xa@x.test>' }), @('b@x.test', 'gone', @{ Mid = 'a@x.test'; Folder = 'R1' }))
        & $script:Delete
        $script:Mail.RemoveAt(0)
        foreach ($m in $script:Mail) { $m.Subject = 'note' }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.notRead)" | Should -Be '0 0'
    }

    It 'Stop while the other mailboxes are searched: nothing more is read, and it is not green' {
        & $script:Delete
        $script:Mail.RemoveAt(1)
        $script:Hook.FindItem = { param($Who, $Ask) if ("$($Ask.OuterXml)" -match 'InternetMessageId"[^>]*/><t:Constant' -and $Who -like 'a*') { $script:Control.Stop = $true; $script:Control.Halted = 'stopped by the operator'; $script:Calls.Clear() } }
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        $script:Calls -join ',' | Should -Not -Match ' [bc]'
        "$($a.Count.notRead) $($a.Reason)" | Should -Be '2 stopped by the operator'
    }

    It 'after three mailboxes without an answer no other one is asked by the id' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @('a', 'b', 'c', 'd', 'e' | ForEach-Object { , @("$_@x.test", "i$_") })
        $script:Hook.DeleteItem = { 'ErrorAccessDenied' }
        & $script:Delete
        $script:Hook.Clear()
        foreach ($m in $script:Mail) { $m.Subject = 'note' }
        $script:Scope = @('a', 'b', 'c', 'd', 'e' | ForEach-Object { [PSCustomObject]@{ Address = "$_@x.test"; HasArchive = $false } })
        $script:Hook.GetItem = { 'silent' }
        $script:Calls.Clear()
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        (@($script:Calls | Where-Object { $_ -like 'GetItem*' } | Select-Object -Unique) -join ',') | Should -Be 'GetItem a,GetItem b,GetItem c'
        $a.Count.notRead | Should -Be 5
        # And none of them is searched by the MessageId
        $script:Second = 0
        $script:Hook.FindItem = { param($Who, $Ask) if ("$($Ask.OuterXml)" -match 'InternetMessageId"[^>]*/><t:Constant') { $script:Second++ } }
        $null = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        $script:Second | Should -Be 0
    }

    It 'the doubt of the first search is not kept when the list is whole now' {
        & $script:Delete
        $script:RealRead = ${function:Read-IncidentFile}
        Mock Read-IncidentFile { $f = & $script:RealRead -Path $Path -Kind $Kind -Sha256 $Sha256; if ($Kind -eq 'plan') { $f.Fact | Add-Member doubt 'The list may not be complete' -Force }; $f }
        (& $script:Verify).Count.doubt | Should -BeFalse
        @(& $script:Entries)[-1].result | Should -Be 'OK'
    }

    It 'an unknown one that lies in Recoverable Items gets its outcome, one the owner has deleted is not ours' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } else { 'lost' } }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Fate | Should -BeLike 'FAILED:* UNKNOWN:* -'
        $script:Mail[0].Folder = 'R1'; $script:Mail[0].Id = 'by-owner'
        $null = & $script:Verify
        & $script:Fate | Should -Be 'MOVED OR GONE:InRecoverable OK:OnlyFound -'
        $before = & $script:Fate
        $null = & $script:Reopen
        & $script:Fate | Should -Be $before
    }

    It 'while the outcome of one is unknown the entry is not OK' {
        $script:Hook.DeleteItem = { 'silent' }
        & $script:Delete
        $script:Hook.Clear()
        $script:Case.Copies[1].outcome | Should -Be 'OK'
        # At its place it would be left: here nobody finds it anywhere but in the outcome
        Mock Find-OpenMessage { @{ Place = @{}; Other = @{}; Unlooked = @{} } }
        $script:Mail.RemoveAt(0); $script:Mail.RemoveAt(0); $script:Mail.RemoveAt(0)
        $a = & $script:Verify
        $a.Count.left | Should -Be 0
        @(& $script:Entries)[-1].result | Should -Be 'INCOMPLETE'
    }

    It 'the entry says INCOMPLETE as the page does: <Name>' -TestCases @(
        @{ Name = 'something is left'; Do = { & $script:AddMail 'c@x.test' 'new' @{ Key = 'TkVX' } } }
        @{ Name = 'a similar one is there'; Do = { & $script:AddMail 'c@x.test' 'near' @{ Mid = '<xa@x.test>' } } }
        @{ Name = 'the list may not be complete'; Do = { $script:Real = Get-Command Read-MailboxList; Mock Read-MailboxList { $l = [PSCustomObject]@{ Rows = @('a@x.test', 'b@x.test', 'c@x.test' | ForEach-Object { [PSCustomObject]@{ Address = $_; HasArchive = $false; Fact = [PSCustomObject]@{ Guid = "g-$_"; Archive = 'no' } } }); Map = @{}; Warnings = @('one is corrupt') }; $l } } }
    ) {
        & $script:Delete
        . $Do
        $null = & $script:Verify
        @(& $script:Entries)[-1].result | Should -Be 'INCOMPLETE'
        (Get-StoryView -Story (& $script:Reopen)).Level | Should -Not -Be 'Ok'
    }

    It 'the list of mailboxes is read again: <Name>' -TestCases @(
        @{ Name = 'one is gone'; Do = { $script:Gone = @('c@x.test') }; Say = 'not checked: it is not in the list of mailboxes any more' }
        @{ Name = 'nobody says whether it has an archive'; Do = { $script:Boxes['c@x.test'] = @{ ArchiveGuid = $null } }; Say = 'not checked: Exchange did not say whether it has an archive' }
    ) {
        & $script:Delete
        & $Do
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.scope)" | Should -Be '2 1 3'
        $f = Read-IncidentFile -Path (Join-Path $script:Case.Incident.Path $a.File) -Kind verify
        @($f.Rows | Where-Object address -eq 'c@x.test')[0].reason | Should -Be $Say
        $script:Calls -join ',' | Should -Not -Match 'FindItem c'
    }

    It 'the address belongs to another mailbox now: that one is checked as a new one, and the mailbox of the plan is not checked' {
        & $script:Delete
        $script:Boxes['c@x.test'] = @{ ExchangeGuid = 'new' }
        & $script:AddMail 'c@x.test' 'later' @{ Key = 'TkVX' }
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.scope) $($a.Count.added) $($a.Count.left)" | Should -Be '3 1 4 1 1'
        $rows = & $script:RowsOf $a
        @($rows | Where-Object address -eq 'c@x.test')[0].reason | Should -Be 'not checked: its address belongs to another mailbox now'
        @($rows | Where-Object address -eq 'c@x.test (new)')[0].reason | Should -Be 'new since the search; 1 new since the plan, in \Inbox'
    }

    It 'a mailbox of the plan has another address now: known by its GUID, checked there, and green is possible' {
        & $script:Delete
        $script:Gone = @('b@x.test'); $script:Boxes['b2@x.test'] = @{ ExchangeGuid = 'g-b@x.test' }
        $script:Calls.Clear()
        foreach ($m in $script:Mail) { if ($m.Mailbox -eq 'b@x.test') { $m.Mailbox = 'b2@x.test' } }
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.scope) $($a.Count.added) $($a.Count.inBin)" | Should -Be '3 0 3 0 3'
        @(& $script:RowsOf $a | Where-Object address -eq 'b@x.test')[0].reason | Should -Be 'its address is b2@x.test now'
        @(& $script:Entries)[-1].result | Should -Be 'OK'
        $script:Calls -join ',' | Should -Not -Match 'Find\w+ b,'
        # Also by the id, and what is left there is found
        $m = @($script:Mail | Where-Object Mailbox -eq 'b2@x.test')[0]; $m.Id = 'back'; $m.Folder = 'F2'; $m.Subject = 'note'
        $a = & $script:Verify -Condition (New-SearchCondition -Subject 'Pay')
        "$($a.Count.left) $($a.Count.moved) $($a.Count.notRead)" | Should -Be '1 1 0'
        $script:Calls -join ',' | Should -Not -Match 'Item b,'
    }

    It 'a mailbox the operator has left out stays out also with another address' {
        $file = [PSCustomObject]@{ Rows = @([PSCustomObject]@{ t = 'mailbox'; address = 'd@x.test'; guid = 'g-d'; state = 'left out' }) }
        $c = New-SearchControl -Mailbox @() -Progress @{}
        $s = Set-VerifyScope -File $file -Progress @{} -Control $c -Row @([PSCustomObject]@{ Address = 'd2@x.test'; HasArchive = $false; Fact = [PSCustomObject]@{ Guid = 'g-d'; Archive = 'no' } })
        "$($s.Mailbox.Count) $($s.Added.Count) $($c.Queue.Count) $($c.Scope)" | Should -Be '0 0 0 0'
    }

    It 'a mailbox that has come since the search cannot leave the list without a word' {
        & $script:Delete
        & $script:AddMail 'n@x.test' 'later' @{ Key = 'TkVX' }
        (& $script:Verify).Count.left | Should -Be 1
        $script:Gone = @('n@x.test')
        foreach ($k in 1..2) {
            $a = & $script:Verify
            "$($a.Count.left) $($a.Count.notRead) $($a.Count.added) $($a.Count.addedRead)" | Should -Be '0 1 1 0'
        }
        @(& $script:RowsOf $a | Where-Object address -eq 'n@x.test')[0].reason | Should -Be 'new since the search; not checked: it is not in the list of mailboxes any more'
        $script:Gone = @(); $script:Mail.RemoveAt(3); $script:Boxes['n@x.test'] = @{}
        "$((& $script:Verify).Count.notRead)" | Should -Be '0'
    }

    It 'the file of the last check is damaged: which mailboxes had come is not known, so it is never green' {
        & $script:Delete
        $a = & $script:Verify
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path $a.File), 'x')
        # Good checks after it do not make up for it
        foreach ($k in 1..2) {
            (& $script:Verify).Count.doubt | Should -BeTrue
            @(& $script:Entries)[-1].result | Should -Be 'INCOMPLETE'
        }
    }

    It 'a mailbox that had come is known from every check, not only from the last one' {
        & $script:Delete
        & $script:AddMail 'n@x.test' 'later' @{ Key = 'TkVX' }
        $null = & $script:Verify
        $script:RealAdded = ${function:Get-AddedMailbox}
        # As if the check in between had not known it
        Mock Get-AddedMailbox { [PSCustomObject]@{ Mailbox = @(); Broken = $false } }
        $script:Gone = @('n@x.test')
        $null = & $script:Verify
        $r = & $script:RealAdded -Path $script:Case.Incident.Path -Plan 1
        "$(@($r.Mailbox).Count) $($r.Mailbox[0].Address) $($r.Broken)" | Should -Be '1 n@x.test False'
        @((& $script:RealAdded -Path $script:Case.Incident.Path -Plan 2).Mailbox).Count | Should -Be 0
    }

    It 'Exchange does not say now which mailbox has the address: it is not taken for the one of the plan, nor for a new one' {
        & $script:Delete
        $script:RealList = ${function:Read-MailboxList}
        Mock Read-MailboxList { $l = & $script:RealList -Unit $Unit; foreach ($m in $l.Rows) { if ($m.Address -eq 'c@x.test') { $m.Fact.Guid = 'not known' } }; $l }
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.scope) $($a.Count.added)" | Should -Be '2 1 3 0'
        @(& $script:RowsOf $a | Where-Object address -eq 'c@x.test')[0].reason | Should -Be 'not checked: Exchange did not say which mailbox has its address now'
    }

    It 'the list is asked for the unit of the incident and with the link of the job' {
        & $script:Delete
        $script:RealRead = ${function:Read-IncidentFile}
        Mock Read-IncidentFile { $f = & $script:RealRead -Path $Path -Kind $Kind -Sha256 $Sha256; if ($Kind -eq 'plan') { $f.Fact.condition | Add-Member unit 'x.test/Staff' -Force }; $f }
        Mock Read-MailboxList { $script:AskedList = "$Unit $($Link.Mark)"; throw 'enough' }
        $c = $script:Case
        { Invoke-PlanVerify -Connection (& $script:Https) -Condition @{} -Progress @{} -Control @{} -Answer @{} -Link @{ Mark = 'link' } -With @{ Incident = $c.Incident; PlanPath = $c.Path; Sha256 = $c.Sha } } | Should -Throw '*enough'
        $script:AskedList | Should -Be 'x.test/Staff link'
    }

    It 'a new mailbox of which nobody says whether it has an archive is not checked' {
        & $script:Delete
        $script:Boxes['e@x.test'] = @{ ArchiveGuid = $null }
        $a = & $script:Verify
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.added)" | Should -Be '3 1 1'
    }

    It 'the list cannot be read: there is no check' {
        & $script:Delete
        $script:AskFails = 'the server is busy'
        { & $script:Verify } | Should -Throw '*list of the mailboxes could not be read again*the server is busy*'
    }

    It 'the message lies in an archive that is new since the search' {
        & $script:Delete
        & $script:AddMail 'a@x.test' 'arch' @{ Folder = 'A1' }
        (& $script:Verify).Count.left | Should -Be 0
        $script:Boxes['a@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111112' }
        (& $script:Verify).Count.left | Should -Be 1
        # Also when only the rest is read: that mailbox was read without its archive
        $script:Boxes['a@x.test'] = @{}
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        $null = & $script:Verify
        $script:Hook.Clear()
        $script:Boxes['a@x.test'] = @{ ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111112' }
        (& $script:Verify -Rest).Count.left | Should -Be 1
    }

    It 'the rest only: what was read less than an hour ago is kept, older readings are not' {
        & $script:Delete
        $script:Hook.FindItem = { param($Who) if ($Who -like 'c*') { 'ErrorAccessDenied' } }
        $null = & $script:Verify
        $script:Hook.Clear()
        $script:Kept['a@x.test'].At = [datetime]::UtcNow.AddMinutes(-59)
        $script:Kept['b@x.test'].At = [datetime]::UtcNow.AddMinutes(-61)
        $a = & $script:Verify -Rest
        $old = [datetime]::UtcNow.AddMinutes(-5)
        ('a', 'b', 'c' | ForEach-Object { $script:Kept["$_@x.test"].At -lt $old }) -join ' ' | Should -Be 'True False False'
        "$($a.Count.read) $($a.Count.notRead) $($a.Count.left)" | Should -Be '3 0 0'
        ((ConvertTo-UtcTime $a.Count.to) - (ConvertTo-UtcTime $a.Count.from)).TotalMinutes | Should -BeGreaterThan 58
    }

    It 'a reading of the future is not kept either' {
        $p = @{ x = (New-MailboxResult -Address 'x') }; $p.x.State = 'Checked'; $p.x.At = [datetime]::UtcNow.AddMinutes(5)
        Reset-OldReading -Progress $p
        $p.x.State | Should -Be 'NotChecked'
    }

    It 'Stop: what was not looked for is not known, and the search leaves nothing running' {
        $script:Hook.DeleteItem = { 'ErrorAccessDenied' }
        & $script:Delete
        $script:Hook.Clear()
        $script:Hook.FindItem = { param($Who) if ($Who -like 'a*') { $script:Control.Stop = $true; $script:Control.Halted = 'stopped by the operator' }; '' }
        $a = & $script:Verify
        $a.Count.notRead | Should -BeGreaterThan 0
        @(& $script:Entries)[-1].reason | Should -Be 'stopped by the operator'
    }

    It 'after a check nothing of its search can write any more' {
        & $script:Delete
        $null = & $script:Verify
        $r = New-MailboxResult -Address 'a@x.test'; $r.Reason = 'late'
        Save-MailboxResult -Control $script:Control -Progress $script:Kept -Key 'a@x.test' -Result $r
        $script:Kept['a@x.test'].State | Should -Be 'Checked'
    }

    It 'the same message twice in a mailbox, one deleted before: one in Recoverable Items does not stand for both' {
        Close-Incident -Incident $script:Case.Incident
        & $script:NewDeleteCase -Of @(@('a@x.test', 'i1'), @('a@x.test', 'i2'))
        $script:Hook.DeleteItem = { 'odd:ErrorAccessDenied' }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK:OnlyFound'
        $script:Mail.RemoveAt(0)
        $a = & $script:Verify
        & $script:Fate | Should -Be 'MOVED OR GONE:Nowhere OK:OnlyFound'
        $a.Count.inBin | Should -Be 1
    }

    It 'a check that is killed takes the green of the one before with it' {
        & $script:Delete
        $null = & $script:Verify
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $script:Case.Run }
        $v = Get-StoryView -Story (& $script:Reopen)
        "$($v.State)|$($v.Level)" | Should -Be 'Interrupted|Warning'
    }

    It 'a journal with damage says nothing of the messages, whatever the check has found' {
        & $script:Delete
        $null = & $script:Verify
        $story = & $script:Reopen
        $story.Damage = 'x'
        (Get-StoryView -Story $story).State | Should -Be 'Not known'
    }
}

Describe 'Former quarantines and folders of copies' {
    BeforeAll {
        $script:Plan = {
            param([hashtable]$Item = @{}, [string[]]$Former = @(), [string[]]$Alias = @(), $Now)
            $r = New-MailboxResult -Address 'a@x.test'; $r.State = 'Checked'
            $i = @{ Mailbox = 'a@x.test'; ItemId = 'i1'; FolderId = 'F1'; FolderPath = '\Inbox'; Type = 'Message'; Exact = $true; Cut = $false; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 'S'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = ''; SearchKey = 'U0s='; ChangeKey = 'c' }
            foreach ($k in $Item.Keys) { $i[$k] = $Item[$k] }
            $r.Found = @([PSCustomObject]$i, [PSCustomObject]($i + @{} | ForEach-Object { $n = $_.Clone(); $n.ItemId = 'i2'; $n.FolderPath = '\Inbox'; $n }))
            $fact = [PSCustomObject]@{ Guid = 'g'; Type = 'UserMailbox'; Hold = 'no'; HoldKind = ''; Archive = 'no'; Dn = 'CN=a'; Why = ''; Alias = $Alias }
            New-PlanContent -Mailbox @([PSCustomObject]@{ Address = 'a@x.test'; HasArchive = $false; Fact = $fact }) -Progress @{ 'a@x.test' = $r } -Fact @{ 'a@x.test' = $(if ($null -ne $Now) { $x = $fact.PSObject.Copy(); $x.Alias = $Now; $x } else { $fact }) } -Condition (New-SearchCondition -MessageId 'a@x.test') -With ([ordered]@{ incident = 'INC-2026-0001'; plan = 1 }) -Former $Former
        }
        $script:Of = { param($P) "$($P.Fact.counts.messages) $($P.Fact.counts.copies)" }
    }

    It 'nothing comes into a plan from <Name>' -TestCases @(
        @{ Name = 'a mailbox that was a quarantine'; With = @{ Former = @('A@x.test') } }
        @{ Name = 'the same mailbox under an address of before'; With = @{ Former = @('old@x.test'); Alias = @('old@x.test') } }
        @{ Name = 'a mailbox whose GUID was that of a quarantine, whatever its addresses are'; With = @{ Former = @('guid:G') } }
    ) { { & $script:Plan @With } | Should -Throw '*2 in a former quarantine or in a folder of quarantine copies' }

    It 'the address of before is known only from <Name>' -TestCases @(@{ Name = 'the search'; Now = @(); Then = @('old@x.test') }, @{ Name = 'the properties of now'; Now = @('old@x.test'); Then = @() }) {
        { & $script:Plan -Former 'old@x.test' -Alias $Then -Now $Now } | Should -Throw '*2 in a former quarantine or in a folder of quarantine copies'
    }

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

    It 'the event says moved only of what the server has confirmed' {
        Mock Write-WindowsEvent { $script:EventText = $Text }
        $c = New-DeleteControl -Messages 3 -Copy @{ 1 = (New-CopyOutcome -No 1 -Outcome OK); 2 = (New-CopyOutcome -No 2 -Outcome OK); 3 = (New-CopyOutcome -No 3 -Outcome OK) } -Outcome @{ 1 = (New-DeleteOutcome -No 1 -Outcome OK -Code OnlyFound); 2 = (New-DeleteOutcome -No 2 -Outcome OK); 3 = (New-DeleteOutcome -No 3 -Outcome OK) }
        Write-DeleteEvent -Run @{ Control = $c } -Work ([ordered]@{ 'a@x.test' = @([PSCustomObject]@{ no = 1 }) }) -Plan 'P'
        $script:EventText | Should -BeLike 'P. Moved to Recoverable Items 2, found there without an answer of the server 1, failed 0*'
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
