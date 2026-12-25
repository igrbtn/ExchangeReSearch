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
        param([hashtable]$Found = @{}, [hashtable]$NotExact = @{}, [string]$Bad, [string]$Doubt, [string[]]$Without = @(), [hashtable]$Place = @{}, [string[]]$Added = @(), [hashtable]$Fate = @{})
        $progress = @{}
        foreach ($a in 'a', 'b', 'c') { if ($a -in $Without) { continue }; $r = New-MailboxResult -Address "$a@x.test"; $r.Found = @($Found[$a]); $r.NotExact = @($NotExact[$a]); if ($a -ceq $Bad) { $r.Reason = 'no right' } else { $r.State = 'Checked' }; $progress["$a@x.test"] = $r }
        $ok = @{}; foreach ($n in 1..3) { $ok[$n] = New-DeleteOutcome -No $n -Outcome OK }
        $all = $ok.Clone(); foreach ($n in $Fate.Keys) { $all[$n] = New-DeleteOutcome -No $n -Outcome $Fate[$n] }
        foreach ($a in $Added) { $r = New-MailboxResult -Address $a; $r.State = 'Checked'; $r.Found = @($Found[$a]); $progress[$a] = $r }
        Get-VerifyResult -File (& $script:File $Doubt) -Progress $progress -Outcome $all -Copy $ok -Place $Place -Added $Added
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
        "$($r.Count.scope) $($r.Count.read) $($r.Count.added) $($r.Count.left)" | Should -Be '5 4 1 1'
        $r.Rows[-1].reason | Should -BeLike 'new since the search*'
    }

    It 'how many of the deleted messages are in Recoverable Items: each stands for one, and what lay there before for none' {
        $bin = @{ InRecoverable = $true }
        $r = & $script:Result -Found @{ a = @((& $script:Left 'r1' 'K1' $bin), (& $script:Left 'r2' 'K1' $bin), (& $script:Left 'r3' 'K7' $bin)); b = @(& $script:Left 's1' 'K1' $bin) }
        "$($r.Count.recoverable) $($r.Count.inBin)" | Should -Be '4 1'
        # Deleted, but its subject was changed before: the search does not find it, the look by its id does
        $r = & $script:Result -Place @{ 3 = [PSCustomObject]@{ Place = 'Recoverable'; Text = ''; Kind = ''; Ids = @() } }
        $r.Count.inBin | Should -Be 1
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
        $script:Verify = {
            param([hashtable]$Condition = (New-SearchCondition -MessageId 'a@x.test'), [switch]$Rest)
            $c = $script:Case
            $progress = if ($Rest) { $script:Kept } else { New-SearchProgress -Mailbox $script:Scope }
            if ($Rest) { Reset-OldReading -Progress $progress }
            $pending = if ($Rest) { @(Reset-UncheckedMailbox -Mailbox $script:Scope -Progress $progress) } else { $script:Scope }
            $script:Kept = $progress
            $control = New-SearchControl -Mailbox $pending -Progress $progress
            $script:Control = $control
            $answer = @{ Count = $null }
            $entry = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
            Invoke-PlanVerify -Connection (& $script:Https) -Condition $Condition -Progress $progress -Control $control -Answer $answer -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; Entry = $entry; PlanPath = $c.Path; Sha256 = $c.Sha; Deletion = $c.Control; Copies = $c.Copies }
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
        @{ Name = 'and the mailbox cannot be looked into by the id'; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } } }; Count = '0 0 0'; State = 'Not proven' }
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

    It 'an unknown one that lies in Recoverable Items gets its outcome, one the owner has deleted is not ours' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } else { 'lost' } }
        & $script:Delete
        $script:Hook.Clear()
        & $script:Fate | Should -BeLike 'FAILED:* UNKNOWN:* -'
        $script:Mail[0].Folder = 'R1'; $script:Mail[0].Id = 'by-owner'
        $null = & $script:Verify
        & $script:Fate | Should -Be 'MOVED OR GONE:InRecoverable OK -'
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
        Mock Find-OpenMessage { @{} }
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
        @{ Name = 'its address belongs to another one'; Do = { $script:Boxes['c@x.test'] = @{ ExchangeGuid = 'new' } }; Say = 'not checked: its address belongs to another mailbox now' }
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
        $script:Hook.Clear(); $script:Calls.Clear()
        $script:Kept['a@x.test'].At = [datetime]::UtcNow.AddMinutes(-59)
        $script:Kept['b@x.test'].At = [datetime]::UtcNow.AddMinutes(-61)
        $a = & $script:Verify -Rest
        $said = $script:Calls -join ','
        "$($said -match 'FindItem a') $($said -match 'FindItem b') $($said -match 'FindItem c')" | Should -Be 'False True True'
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
        & $script:Fate | Should -Be 'FAILED:ErrorAccessDenied OK'
        $script:Mail.RemoveAt(0)
        $a = & $script:Verify
        & $script:Fate | Should -Be 'MOVED OR GONE:Nowhere OK'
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
