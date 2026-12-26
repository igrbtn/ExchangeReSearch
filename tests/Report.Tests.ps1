# The report of an incident: its numbers are those of the journal in every end state, what is not known
# stays so, what a sender has written is text, and both files are written or none

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns', 'RestoreStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }

    $script:Lines = { @([System.IO.File]::ReadAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl')) -split "`n" | Where-Object { $_ } | ConvertFrom-Json) }
    # Counted from the lines of the journal alone, by none of the functions of the program: the last outcome
    # of each message in each step. A begun batch without an outcome is unknown
    $script:Recount = {
        $steps = @{ Copy = @{}; Delete = @{}; Restore = @{} }
        $now = 'Copy'; $chosen = @{}; $plan = 0; $verify = $null; $boxes = 0
        foreach ($e in & $script:Lines) {
            $key = "$($e.type) $($e.action)".Trim()
            if ($e.type -ceq 'PLAN') { $plan = [int]$e.counts.messages }
            if ($key -ceq 'INTENT Search') { $boxes = [int]$e.total }
            if ($e.type -ceq 'VERIFY') { $verify = $e.counts }
            if ($e.type -ceq 'CONFIRMED') {
                $now = if ($e.action) { $e.action } else { 'Copy' }
                if ($now -ceq 'Delete' -and -not $e.check) { $verify = $null }
                if ($now -ceq 'Restore') { foreach ($n in @($e.items) + @($e.found)) { if ($n) { $chosen["$n"] = 1 } } }
            }
            if ($key -cin 'INTENT Copy', 'INTENT Delete', 'INTENT Restore') { foreach ($n in $e.items) { $steps[$now]["$n"] = 'UNKNOWN' } }
            if ($key -cin 'RESULT Copy', 'RESULT Delete', 'RESULT Restore', 'RESULT Check') { foreach ($i in $e.items) { $steps[$now]["$($i.no)"] = "$($i.outcome)$(if ($i.code -in 'OnlyFound', $script:OnlyFound, 'AlreadyThere') { "/$($i.code)" })" } }
        }
        $n = { param($Step, $Like) @($steps[$Step].Values | Where-Object { $_ -clike $Like }).Count }
        [ordered]@{
            'Search|Mailboxes to be searched' = $boxes
            'Plan|Messages' = $plan
            'Quarantine copy|Copied and checked' = & $n Copy 'OK*'
            'Quarantine copy|No proven copy' = & $n Copy 'FAILED*'
            'Quarantine copy|Not known whether copied' = & $n Copy 'UNKNOWN*'
            'Quarantine copy|Not started' = $plan - $steps.Copy.Count + (& $n Copy 'NOT STARTED*')
            'Deletion|Deleted, confirmed by the server' = (& $n Delete 'OK*') - (& $n Delete "OK/$script:OnlyFound")
            'Deletion|Found in Recoverable Items, not confirmed' = & $n Delete "OK/$script:OnlyFound"
            'Deletion|Not deleted' = & $n Delete 'FAILED*'
            'Deletion|Not known whether deleted' = & $n Delete 'UNKNOWN*'
            'Deletion|Moved or deleted by others' = & $n Delete 'MOVED OR GONE*'
            'Check after the deletion|Mailboxes checked' = if ($verify) { [int]$verify.read } else { 'not known' }
            'Check after the deletion|Messages left' = if ($verify) { [int]$verify.left } else { 'not known' }
            'Restore|Chosen to be restored' = $chosen.Count
            'Restore|Restored' = & $n Restore 'OK*'
            'Restore|There already, not moved' = & $n Restore '*/AlreadyThere'
            'Restore|Not known whether restored' = & $n Restore 'UNKNOWN*'
            'Restore|Not restored' = & $n Restore 'FAILED*'
        }
    }
    # A check of all mailboxes with its list, as the window writes it
    $script:Check = {
        $box = @('a@x.test', 'b@x.test', 'c@x.test' | ForEach-Object { [PSCustomObject]@{ Address = $_; HasArchive = $false; Fact = [PSCustomObject]@{ Guid = "g-$_"; Type = 'UserMailbox'; Hold = 'no'; HoldKind = ''; Archive = 'no'; Dn = "CN=$_"; Why = ''; Alias = @($_) } } })
        $p = New-SearchProgress -Mailbox $box
        $a = @{ Count = $null }; $c = $script:Case
        $entry = Add-IncidentEntry -Incident $c.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $c.Run }
        Invoke-PlanVerify -Connection (& $script:Https) -Condition (New-SearchCondition -MessageId 'a@x.test') -Progress $p -Control (New-SearchControl -Mailbox $box -Progress $p) -Answer $a -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; Entry = $entry; PlanPath = $c.Path; Sha256 = $c.Sha; Deletion = $c.Control; Copies = $c.Copies }
    }
    $script:Shut = {
        param([hashtable]$Of = @{})
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONCLUDED -With @{ plan = 1; reason = '=cmd <b>gone</b>'; operator = 'op'; computer = 'pc'; state = 'Not finished'; text = 'Not finished: 1 message is left'; open = (Get-CloseOpen @Of) }
    }
    # The journal as it was at a moment
    $script:Keep = { $script:Bytes = [System.IO.File]::ReadAllBytes((Join-Path $script:Case.Incident.Path 'journal.jsonl')) }
    $script:PutBack = { [System.IO.File]::WriteAllBytes((Join-Path $script:Case.Incident.Path 'journal.jsonl'), $script:Bytes) }
}

Describe 'The numbers of the report are those of the journal' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {} }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It '<Name>: <State>' -TestCases @(
        @{ Name = 'copied'; State = 'Copied'; Do = { & $script:NewDeleteCase } }
        @{ Name = 'one without a copy'; State = 'Copy incomplete'; Do = { & $script:NewDeleteCase -NoCopy 'i2' } }
        @{ Name = 'killed while it deleted'; State = 'Interrupted'; Do = { & $script:NewDeleteCase; $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { & $script:Keep }; '' }; & $script:Delete; & $script:PutBack } }
        @{ Name = 'a lost answer'; State = 'Interrupted'; Do = { & $script:NewDeleteCase; $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'lost' } }; & $script:Delete } }
        @{ Name = 'one was refused'; State = 'Not finished'; Do = { & $script:NewDeleteCase; $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }; & $script:Delete; $script:Hook.Clear(); & $script:Check } }
        @{ Name = 'not checked again'; State = 'Interrupted'; Do = { & $script:NewRestoreCase } }
        @{ Name = 'only found'; State = 'Interrupted'; Do = { & $script:NewRestoreCase -Unsure 2 } }
        @{ Name = 'green'; State = 'Done'; Do = { & $script:NewDeleteCase; & $script:Delete; & $script:Check } }
        @{ Name = 'all are back'; State = 'Restored'; Do = { & $script:NewRestoreCase; & $script:Check; & $script:Restore } }
        @{ Name = 'one was there already'; State = 'Restored'; Do = { & $script:NewRestoreCase; $m = @($script:Mail | Where-Object Mailbox -EQ 'a@x.test')[0]; $m.Folder = 'F1'; & $script:Restore } }
        @{ Name = 'some are back'; State = 'Partly restored'; Do = { & $script:NewRestoreCase; $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }; & $script:Restore } }
        @{ Name = 'a lost move'; State = 'Restore interrupted'; Do = { & $script:NewRestoreCase; $script:Hook.MoveItem = { param($Who) if ($Who -like 'b*') { 'lost' } }; & $script:Restore } }
        @{ Name = 'closed'; State = 'Closed'; Do = { & $script:NewDeleteCase; $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }; & $script:Delete; $script:Hook.Clear(); & $script:Check; & $script:Shut @{ Delete = (Get-DeleteCount -Control $script:Case.Control); Verify = @{ left = 1; leftIn = 1 } } } }
    ) {
        & $Do
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        $r.State | Should -Be $State
        $r.Text | Should -Be (Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)).Text
        $by = @{}
        foreach ($n in $r.Numbers) { $by["$($n.Part)|$($n.Name)"] = if ($null -eq $n.Value) { 'not known' } else { $n.Value } }
        $again = & $script:Recount
        $parts = @($r.Numbers | ForEach-Object Part | Select-Object -Unique)
        foreach ($k in $again.Keys) { if (($k -split '\|')[0] -in $parts) { "$k = $($by[$k])" | Should -Be "$k = $($again[$k])" } }
        # The rows of the messages say the same as the numbers
        $r.Messages.Count | Should -Be $again['Plan|Messages']
        @($r.Messages | Where-Object Copy -EQ 'copied and checked').Count | Should -Be $again['Quarantine copy|Copied and checked']
        if ('Deletion' -in $parts) {
            foreach ($x in @('deleted', 'Deletion|Deleted, confirmed by the server'), @('found in Recoverable Items, not confirmed', 'Deletion|Found in Recoverable Items, not confirmed'), @('not known', 'Deletion|Not known whether deleted'), @('not deleted', 'Deletion|Not deleted')) { @($r.Messages | Where-Object Deleted -EQ $x[0]).Count | Should -Be $again[$x[1]] -Because $x[0] }
        } else { @($r.Messages | Where-Object Deleted -NE 'not begun').Count | Should -Be 0 }
        if ('Restore' -in $parts) { @($r.Messages | Where-Object { $_.Restored -in 'restored', 'moved, not read again', 'found in its folder, not confirmed' }).Count | Should -Be $again['Restore|Restored'] }
        # And so does each file
        $html = ConvertTo-ReportPage -Report $r -Made 'x'
        $rows = @(ConvertTo-ReportRow -Report $r -Made 'x')
        foreach ($n in $r.Numbers) {
            $v = if ($null -eq $n.Value) { 'not known' } else { "$($n.Value)" }
            $html.Contains("<td>$($n.Part)</td><td>$($n.Name)</td><td>$v</td>") | Should -BeTrue -Because "$($n.Part) $($n.Name)"
            @($rows | Where-Object { $_.Row -eq 'number' -and $_.Step -eq $n.Part -and $_.Name -eq $n.Name })[0].Value | Should -Be $v
        }
        @($rows | Where-Object Row -EQ 'message').Count | Should -Be $r.Messages.Count
    }

    It 'a search without a plan, and one that was killed, have a report of their own' {
        & $script:NewDeleteCase
        $all = [System.IO.File]::ReadAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl')) -split "`n"
        $write = { param($Count) [System.IO.File]::WriteAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl'), "$(@($all | Select-Object -First $Count) -join "`n")`n") }
        & $write 2
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        @($r.Numbers | ForEach-Object { "$($_.Name) $(if ($null -eq $_.Value) { '?' } else { $_.Value })" }) -join ',' | Should -Be 'Mailboxes to be searched 3,Mailboxes checked ?,Mailboxes not checked ?,Messages found ?'
        ($r.Facts | Where-Object Name -EQ 'Search ended').Value | Should -BeLike 'not known*'
        "$($r.Messages.Count) $($r.Level)" | Should -Be '0 Warning'
        & $write 4
        (Get-IncidentReport -Path $script:Case.Incident.Path).Messages[0].Copy | Should -Be 'not begun'
    }

    It 'with a journal that is damaged nothing is said about what became of the messages' {
        & $script:NewRestoreCase
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl'), "{`"v`":1,`"n`":99,`"type`":`"PURGE`"}`n")
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        @($r.Numbers | Where-Object { $_.Part -in 'Quarantine copy', 'Deletion' -and $null -ne $_.Value }).Count | Should -Be 0
        @($r.Messages | Where-Object { $_.Copy -ne 'not known' -or $_.Deleted -ne 'not known' }).Count | Should -Be 0
        $r.Notes[0] | Should -BeLike 'The journal cannot be read to its end*'
        $r.Level | Should -Be 'Warning'
    }

    It 'a list that was changed is named and not used' {
        & $script:NewRestoreCase
        [System.IO.File]::AppendAllText($script:Case.Path, ' ')
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        $r.Messages.Count | Should -Be 0
        ($r.Notes -join "`n") | Should -BeLike '*The messages of the plan are not known: plan-001.jsonl cannot be used*'
        ($r.Files | Where-Object File -EQ 'plan-001.jsonl').State | Should -BeLike 'cannot be used*'
    }

    It 'names the operator, the server, the times, the quarantine and the hashes' {
        & $script:NewRestoreCase
        & $script:Restore -No 1
        $r = Get-IncidentReport -Path $script:Case.Incident.Path
        $f = @{}; foreach ($x in $r.Facts) { $f[$x.Name] = $x.Value }
        "$($f['Searched for'])|$($f['Exchange server'])|$($f['Quarantine mailbox'])|$($f['SHA-256 of the plan'])" | Should -Be "MessageId a@x.test|EX1|quar@x.test|$($script:Case.Sha)"
        $f['Folder of the copies'] | Should -Be (Get-CopyFolderName -Incident $script:Case.Incident.Number -Plan 1 -Sha256 $script:Case.Sha)
        foreach ($n in 'Begun', 'Search begun', 'Search ended', 'Last entry of the journal') { $f[$n] | Should -Match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d [+-]\d\d:\d\d' }
        ($r.Messages | ForEach-Object Restored) -join ',' | Should -Be 'restored,not chosen,not chosen'
        $r.Messages[0].RestoredTo | Should -Be '\Inbox'
        $r.Messages[0].Sha256 | Should -Be $script:Case.Copies[1].sha256
        ($r.History | ForEach-Object What) -join "`n" | Should -BeLike '*deletion of 3 messages confirmed*restore of 1 messages confirmed*'
    }
}

Describe 'What is not proven is said' {
    BeforeAll {
        $script:Boxes3 = { param($R) @($R.Mailboxes | ForEach-Object { "$($_.Mailbox -replace '@.*')=$($_.State)" }) -join ',' }
        $script:PageOf = { param($R) $h = ConvertTo-ReportPage -Report $R -Made 'x'; ($h -split 'Mailboxes that are not proven clean ')[1].Substring(0, 160) }
        $script:Rep = { Get-IncidentReport -Path $script:Case.Incident.Path }
        $script:FactOf = { param($R, $Name) ($R.Facts | Where-Object Name -EQ $Name).Value }
        $script:Deny = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        $script:Lose = { param($Who) if ($Who -like 'b*') { 'lost' } }
    }
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {} }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'every mailbox with messages is named until a check has read it: <Name>' -TestCases @(
        @{ Name = 'copied, nothing deleted'; Do = { & $script:NewDeleteCase } }
        @{ Name = 'a deletion that was refused'; Do = { & $script:NewDeleteCase; $script:Hook.DeleteItem = $script:Deny; & $script:Delete } }
        @{ Name = 'deleted, not checked again'; Do = { & $script:NewDeleteCase; & $script:Delete } }
    ) {
        & $Do
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -Be 'a=not checked again,b=not checked again,c=not checked again'
        $r.Mailboxes[0].Reason | Should -Be '1 message found in it before the plan was made'
        $r.Clean | Should -BeFalse
        & $script:PageOf $r | Should -BeLike '(3)*'
        @(ConvertTo-ReportRow -Report $r -Made 'x' | Where-Object Row -EQ 'mailbox').Count | Should -Be 3
        @($r.Notes | Where-Object { $_ -ceq 'The mailboxes were not checked again after the last deletion' }).Count | Should -Be ([int]($Name -notlike '*nothing deleted'))
    }

    It 'green, and then the messages are put back: the mailboxes are named again, and the check is from before that' {
        & $script:NewRestoreCase; & $script:Check
        $r = & $script:Rep
        "$($r.Clean) $($r.Mailboxes.Count)" | Should -Be 'True 0'
        & $script:PageOf $r | Should -BeLike '(0)*None: the last check has read all of them*'
        "$($r.Notes -join '|')" | Should -Not -Match 'not checked again'
        & $script:FactOf $r 'Mailboxes checked again' | Should -Not -BeLike '*restore*'
        & $script:Restore
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -Be 'a=messages were put back,b=messages were put back,c=messages were put back'
        $r.Mailboxes[0].Reason | Should -Be 'of 1 chosen to be restored 1 in the mailbox again'
        & $script:PageOf $r | Should -BeLike '(3)*'
        "$($r.Notes -join '|')" | Should -BeLike '*Messages were put back into mailboxes: users see them again. What the check after the deletion has found is from before that*'
        & $script:FactOf $r 'Mailboxes checked again' | Should -BeLike '*, before the restore'
    }

    It 'a restore that <Name>: neither the note nor the list says more than that' -TestCases @(
        @{ Name = 'was refused in b'; Hook = 'Deny'; No = 1, 2, 3; Is = 'a=messages were put back,b=not checked again,c=messages were put back'; Say = 'Messages were put back into*' }
        @{ Name = 'got no answer from b'; Hook = 'Lose'; No = 1, 2, 3; Is = 'a=messages were put back,b=not known,c=not checked again'; Say = 'Messages were put back into*' }
        @{ Name = 'moved nothing'; Hook = 'Deny'; No = @(2); Is = 'b=not checked again'; Say = 'A restore was confirmed, and it has moved no message*' }
        @{ Name = 'got no answer at all'; Hook = 'Lose'; No = @(2); Is = 'b=not known'; Say = 'Whether messages were put back into mailboxes is not known*' }
    ) {
        & $script:NewRestoreCase; & $script:Check
        & $script:Shut @{ Delete = (Get-DeleteCount -Control $script:Case.Control) }
        $script:Hook.MoveItem = Get-Variable -Name $Hook -Scope Script -ValueOnly
        & $script:Restore -No $No
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -Be $Is
        @($r.Notes | Where-Object { $_ -like $Say }).Count | Should -Be 1
        & $script:FactOf $r 'Closed' | Should -BeLike $(if ($No.Count -eq 3) { '*, and messages were restored after that' } elseif ($Hook -eq 'Deny') { '*, and a restore after that has moved no message' } else { '*, and whether messages were restored after that is not known' })
    }

    It 'a file that cannot be used takes the green away: <Name>' -TestCases @(@{ Name = 'plan' }, @{ Name = 'copies' }, @{ Name = 'verify' }) {
        & $script:NewRestoreCase; & $script:Check
        (& $script:Rep).Level | Should -Be 'Ok'
        [System.IO.File]::AppendAllText(@([System.IO.Directory]::GetFiles($script:Case.Incident.Path, "$Name*.jsonl"))[0], ' ')
        # The list of the incidents says the same
        $view = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path) -Check
        "$($view.Level) $($view.Open)" | Should -Be 'Warning True'
        $view.Why | Should -BeLike '*SHA-256*'
        $view.State | Should -Not -BeLike 'Done*'
        Get-CloseReason -State $view.State | Should -BeNullOrEmpty
        if ($Name -ne 'verify') { $view.Text | Should -BeLike 'Not proven, the * cannot be used. Removed: 3 messages*' }
        $r = & $script:Rep
        $r.Text | Should -Be $view.Text
        $r.Level | Should -Be 'Warning'
        $r.Clean | Should -Be ($Name -eq 'copies')
        if ($Name -eq 'plan') { & $script:PageOf $r | Should -BeLike '(0)*Not known: the files of the incident do not say*' }
        if ($Name -eq 'verify') {
            @($r.Numbers | Where-Object { $_.Part -eq 'Check after the deletion' -and $null -ne $_.Value }).Count | Should -Be 0
            $r.Mailboxes.Count | Should -Be 3
        }
    }

    It 'a restored incident with a changed <Name> is open again' -TestCases @(@{ Name = 'plan' }, @{ Name = 'copies' }) {
        & $script:NewRestoreCase; & $script:Check; & $script:Restore
        (Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path) -Check).Open | Should -BeFalse
        [System.IO.File]::AppendAllText(@([System.IO.Directory]::GetFiles($script:Case.Incident.Path, "$Name*.jsonl"))[0], ' ')
        $view = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path) -Check
        "$($view.State) $($view.Level) $($view.Open)" | Should -Be 'Not proven Warning True'
        $view.Text | Should -BeLike 'Not proven, the * cannot be used. Restored: 3 of 3'
    }

    It 'a check that could not list all mailboxes for certain does not say that it has read all of them' {
        & $script:NewRestoreCase; & $script:Check
        $path = Join-Path $script:Case.Incident.Path 'journal.jsonl'
        $text = [System.IO.File]::ReadAllText($path)
        $text | Should -Match '"doubt":false'
        [System.IO.File]::WriteAllText($path, $text.Replace('"doubt":false', '"doubt":true'))
        $r = & $script:Rep
        "$($r.Clean) $($r.Mailboxes.Count) $($r.Level)" | Should -Be 'False 0 Warning'
        & $script:PageOf $r | Should -BeLike '(0)*None of those that were checked. The list of the mailboxes may not have been complete*'
        # After a restore and without its plan the report does not know which mailboxes have mail again
        & $script:Restore
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path 'plan-001.jsonl'), ' ')
        $r = & $script:Rep
        "$($r.Clean) $($r.Doubt)" | Should -Be 'False False'
        if (-not $r.Mailboxes.Count) { & $script:PageOf $r | Should -BeLike '(0)*Not known: the files of the incident do not say*' }
    }

    It 'each mailbox keeps what the last check has said of it, also beside a restore: <State>' -TestCases @(
        @{ State = 'left'; With = @{ left = 1 }; Is = '1 left' }
        @{ State = 'not checked'; With = @{}; Is = 'not checked' }
        @{ State = 'similar'; With = @{ similar = 1 }; Is = 'similar' }
        @{ State = 'left out'; With = @{}; Is = 'left out' }
        @{ State = 'clean'; With = @{ notSought = 1 }; Is = 'not looked for in others' }
    ) {
        & $script:NewRestoreCase
        $rows = foreach ($a in 'a', 'b', 'c') { $m = @{ t = 'mailbox'; address = "$a@x.test"; state = 'clean'; left = 0; similar = 0; reason = '' }; if ($a -eq 'a') { $m.state = $State; $m.reason = 'as it was'; foreach ($k in $With.Keys) { $m[$k] = $With[$k] } }; ConvertTo-Json -Compress $m }
        $sha = Write-IncidentFile -Path (Join-Path $script:Case.Incident.Path 'verify-001.jsonl') -Kind 'verify' -Fact @{ plan = 1 } -Line @($rows)
        $e = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $script:Case.Run }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type VERIFY -With @{ of = $e; plan = 1; run = $script:Case.Run; result = 'OK'; counts = @{ read = 3; scope = 3; left = 0; removedIn = 3 }; file = 'verify-001.jsonl'; sha256 = $sha }
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -Be "a=$Is"
        $r.Mailboxes[0].Reason | Should -Be 'as it was'
        $script:Hook.MoveItem = { 'ErrorAccessDenied' }
        & $script:Restore -No 1, 2
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -Be "a=not checked again, before that $Is,b=not checked again"
        $r.Mailboxes[0].Reason | Should -Be "of 1 chosen to be restored 0 in the mailbox again; the check before the restore: $Is, as it was"
        $r.Mailboxes[1].Reason | Should -Be 'of 1 chosen to be restored 0 in the mailbox again'
        # One that has no part in the restore is listed as before
        Close-Incident -Incident $script:Case.Incident
    }

    It 'messages that were never deleted, or perhaps, are named beside a restore: <Name>' -TestCases @(
        @{ Name = 'refused'; Hook = 'Deny'; Say = '1 message was not deleted by this program' }
        @{ Name = 'no answer'; Hook = 'Lose'; Say = 'It is not known whether 1 message of the plan was deleted' }
    ) {
        & $script:NewDeleteCase
        $script:Hook.DeleteItem = Get-Variable -Name $Hook -Scope Script -ValueOnly
        & $script:Delete
        $script:Hook.Clear()
        $script:Case.Back = $null; $script:Case.Chosen = @{}
        & $script:Restore -No 1
        $r = & $script:Rep
        "$($r.State)|$($r.Level)" | Should -Be 'Restored, still open|Warning'
        $r.Notes | Should -Contain $Say
    }

    It 'what the plan has held back and what the last check has found are named beside a restore' {
        & $script:NewDeleteCase
        & $script:Delete
        $script:Case.Back = $null; $script:Case.Chosen = @{}
        $e = Add-IncidentEntry -Incident $script:Case.Incident -Type INTENT -With @{ action = 'Verify'; plan = 1; run = $script:Case.Run }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type VERIFY -With @{ of = $e; plan = 1; run = $script:Case.Run; result = 'OK'; counts = @{ read = 3; scope = 3; left = 2; leftIn = 1; removedIn = 3 }; file = 'verify-001.jsonl'; sha256 = 'x' }
        & $script:Restore -No 1
        $path = Join-Path $script:Case.Incident.Path 'journal.jsonl'
        $text = [System.IO.File]::ReadAllText($path)
        $text | Should -Match '"type":"PLAN"'
        [System.IO.File]::WriteAllText($path, ($text -replace '("type":"PLAN".*?"counts":\{)', '$1"heldBack":2,'))
        $r = & $script:Rep
        $r.State | Should -Be 'Restored, still open'
        $r.Notes | Should -Contain '2 messages were not deleted by this program'
        $r.Notes | Should -Contain 'The last check, before the restore, found 2 messages left in the mailboxes'
    }

    It 'the history: <Is>' -TestCases @(
        @{ Of = @{ type = 'INTENT'; action = 'Search'; again = $true; text = 't'; where = 'w' }; Is = 'Search went on: t, w' }
        @{ Of = @{ type = 'INTENT'; action = 'Search'; again = $false; text = 't'; where = 'w' }; Is = 'Search begun: t, w' }
        @{ Of = @{ type = 'RESULT'; action = 'Search'; result = 'STOPPED'; reason = 'why' }; Is = 'Search ended: STOPPED, why' }
        @{ Of = @{ type = 'CONFIRMED'; run = 2; check = $true }; Is = 'Run 2: looked for the copies without a known outcome' }
        @{ Of = @{ type = 'CONFIRMED'; action = 'Delete'; run = 2; check = $true }; Is = 'Run 2: looked for the deleted messages without a known outcome' }
        @{ Of = @{ type = 'CONFIRMED'; action = 'Delete'; run = 2; messages = 3 }; Is = 'Run 2: deletion of 3 messages confirmed, the number was typed' }
        @{ Of = @{ type = 'CONFIRMED'; action = 'Restore'; run = 2; check = $true }; Is = 'Run 2: looked for the restored messages without a known outcome' }
        @{ Of = @{ type = 'CONFIRMED'; action = 'Restore'; run = 2; messages = 3; found = @(1, 2) }; Is = 'Run 2: restore of 3 messages confirmed, the number was typed; 2 of them only found in Recoverable Items' }
        @{ Of = @{ type = 'VERIFY'; counts = @{ read = 1; scope = 2; left = 3 }; reason = 'why' }; Is = 'Mailboxes checked again: 1 of 2 read, 3 messages left, why' }
    ) { (Get-ReportHistory -Entry @([PSCustomObject]($Of + @{ Time = [datetime]::UtcNow }))).What | Should -Be $Is }

    It 'who, where and what is doubtful stand in the report, and an unknown operator is not known' {
        & $script:NewDeleteCase -Skip (ConvertTo-Json -Compress @{ t = 'skipped'; mailbox = 'a@x.test'; folder = '\Old'; archive = $true; skip = 'held back'; why = 'a similar message' })
        $path = Join-Path $script:Case.Incident.Path 'journal.jsonl'
        $old = [System.IO.File]::ReadAllText($path)
        $r = & $script:Rep
        & $script:FactOf $r 'Scope' | Should -BeLike 'the whole organization, *'
        $r.Kept[0].Folder | Should -Be 'Archive \Old'
        $r.Kept[0].Why | Should -Be 'held back: a similar message'
        $html = ConvertTo-ReportPage -Report $r -Made 'x'
        $html | Should -Match 'Found and kept out of the plan \(1\)'
        $html | Should -Not -Match '<th>Restore</th>'
        $html | Should -Match "<div class=`"state( Warning| Error| Ok)?`">"
        $n = 0
        $lines = @(foreach ($line in $old.TrimEnd("`n") -split "`n") {
            $e = $line | ConvertFrom-Json
            if ($e.type -ceq 'INCIDENT') { $e.PSObject.Properties.Remove('operator') }
            if ($e.type -ceq 'INTENT' -and $e.action -ceq 'Search') { $e.condition | Add-Member unit 'x.test/Staff' -Force; $e | Add-Member doubt 'a list was cut' -Force; $n++ }
            ConvertTo-Json -InputObject $e -Compress -Depth 9
        })
        $n | Should -Be 1
        [System.IO.File]::WriteAllText($path, ($lines -join "`n") + "`n")
        $r = & $script:Rep
        & $script:FactOf $r 'Operator' | Should -Be 'not known'
        & $script:FactOf $r 'Scope' | Should -BeLike 'x.test/Staff, *'
        & $script:FactOf $r 'Doubt about the scope' | Should -Be 'a list was cut'
    }

    It 'the page of a restore has its columns, the colour of its state and the hashes as hashes' {
        & $script:NewRestoreCase
        $script:Hook.MoveItem = $script:Deny
        & $script:Restore
        $r = & $script:Rep
        $html = ConvertTo-ReportPage -Report $r -Made 'x'
        $r.Level | Should -Be 'Warning'
        $html | Should -Match '<div class="state Warning">'
        $html | Should -Match '<th>Restore</th>'
        $html | Should -Match '<td class="hash">[0-9a-f]{64}</td>'
        $html | Should -Match "<table class='pair'>"
    }

    It 'mailboxes that were left out, those not read and the last line that was cut are named' {
        & $script:NewDeleteCase -Skip @((ConvertTo-Json -Compress @{ t = 'mailbox'; address = 'd@x.test'; guid = 'g-d'; state = 'left out'; reason = 'by the operator'; hold = 'no' }), (ConvertTo-Json -Compress @{ t = 'mailbox'; address = 'e@x.test'; guid = 'g-e'; state = 'not read'; reason = 'no answer'; hold = 'no' }))
        $path = Join-Path $script:Case.Incident.Path 'journal.jsonl'
        $text = [System.IO.File]::ReadAllText($path)
        $text | Should -Match '"counts":\{\}'
        [System.IO.File]::WriteAllText($path, ($text -replace '"counts":\{\}', '"counts":{"checked":1,"messages":3}') + '{"v":1,"n":')
        $r = & $script:Rep
        & $script:Boxes3 $r | Should -BeLike '*d=left out,e=not checked'
        ($r.Numbers | Where-Object { $_.Part -eq 'Search' -and $_.Name -eq 'Mailboxes not checked' }).Value | Should -Be 2
        "$($r.Notes -join '|')" | Should -BeLike '*The last line of the journal was written only in part*'
    }

    It 'the words for one message: <Is>' -TestCases @(
        @{ Of = @{ Copied = $true; Copy = @{ outcome = 'MOVED OR GONE' }; Deletion = $true }; Name = 'Deleted'; Is = 'not deleted, it was not at its place' }
        @{ Of = @{ Copied = $true; Copy = @{ outcome = 'FAILED' }; Deletion = $true }; Name = 'Deleted'; Is = 'not deleted, no proven copy' }
        @{ Of = @{ Restoring = $true; Chosen = $true; Restore = @{ outcome = 'OK'; code = 'NotRead' } }; Name = 'Restored'; Is = 'moved, not read again' }
        @{ Of = @{ Restoring = $true; Chosen = $true; Restore = @{ outcome = 'OK'; code = '' } }; Name = 'Restored'; Is = 'restored' }
    ) {
        $script:RestoreNotRead | Should -Be 'NotRead'
        (Get-ReportOutcome @Of)[$Name] | Should -Be $Is
        & $script:NewDeleteCase
    }
}

Describe 'What a sender has written is text' {
    BeforeEach {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}
        & $script:NewRestoreCase
        $script:Bad = '=HYPERLINK("http://x")<script>alert(1)</script>&"''' + [char]0x202E + [char]0
        $script:Report = Get-IncidentReport -Path $script:Case.Incident.Path
        $m = $script:Report.Messages[0]; $m.Subject = $m.Sender = $m.MessageId = $m.Folder = $script:Bad
        $script:Report.Facts += [PSCustomObject]@{ Name = 'x'; Value = $script:Bad }
        $script:Report.Notes += $script:Bad
        $script:Report.Mailboxes = @([PSCustomObject]@{ Mailbox = $script:Bad; State = 'x'; Reason = $script:Bad })
        $script:Report.Kept = @([PSCustomObject]@{ Mailbox = 'a'; Folder = ''; Received = ''; Sender = $script:Bad; Subject = $script:Bad; Why = $script:Bad; MessageId = '' })
    }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the page has no markup from it, no script and nothing from outside' {
        $html = ConvertTo-ReportPage -Report $script:Report -Made 'x'
        $html | Should -Not -Match '<script|<img|<link|src=|href=|javascript:|[\u202E\x00]'
        $html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;&amp;&quot;&#39;\\u202E\\u0000'
        $html | Should -Match "Content-Security-Policy`" content=`"default-src 'none'"
        # Well formed: nothing has closed an element
        { [xml](($html -replace '<!DOCTYPE html>') -replace '(<meta [^>]*)>', '$1/>') } | Should -Not -Throw
    }

    It 'the table of the messages is narrow enough for paper: long text has places to go on, words have none, and nothing of it is lost' {
        $box = 'a.very-long.mailbox-name.of.somebody@department.contoso.example'
        $m = $script:Report.Messages[0]; $m.Mailbox = $box; $m.Folder = '\Inbox\Extraordinarily'; $m.Subject = 'Kindly acknowledge'; $m.Sender = 'x' * 60
        $m.Restored = 'restored'; $m.RestoredTo = '\Inbox'; $m.RestoredReason = 'r1'; $m.Erased = 'not erased'; $m.LeftAfterErasing = 'users reach it'; $m.ErasedReason = 'r2'
        $html = ConvertTo-ReportPage -Report $script:Report -Made 'x'
        $table = @($html -split '<h2>' | Where-Object { $_ -like 'Messages of the plan*' })[0]
        @([regex]::Matches($table, '<th>([^<]*)</th>') | ForEach-Object { $_.Groups[1].Value }) -join ',' | Should -Be 'No.,Mailbox and folder,Message,Copy,Deletion,Restore,Erasing'
        $table | Should -Match '<div class="sub">to \\Inbox</div><div class="sub">r1</div>'
        $table | Should -Match '<div class="sub">left after it: users reach it</div><div class="sub">r2</div>'
        # Words stay whole
        ($table -replace '<wbr/>', '|') | Should -Match 'Kindly acknowledge'
        ($table -replace '<wbr/>', '|') | Should -Match 'Extraordinarily<'
        $cells = @([regex]::Matches($table, '(?<=<td[^>]*>).*?(?=</td>)') | ForEach-Object Value)
        @($cells | ForEach-Object { $_ -replace '<wbr/>' }) -join "`n" | Should -Match ([regex]::Escape($box) + '<div class="sub">\\Inbox\\Extraordinarily</div>')
        # Nothing is left that is wider than its column
        foreach ($word in (($cells -join ' ') -replace '<wbr/>', ' ' -replace '<[^>]*>', ' ' -split '\s+')) { $word.Length | Should -BeLessOrEqual 24 -Because $word }
        $script:ReportStyle | Should -Match '@page\{size:A4 landscape'
        $script:ReportStyle | Should -Not -Match 'anywhere'
    }

    It 'the CSV has no formula from it, and gives the text back' {
        $path = Join-Path $TestDrive 'bad.csv'
        Export-CsvFile -Data @(ConvertTo-ReportRow -Report $script:Report -Made 'x') -Path $path
        $rows = @(Import-Csv -LiteralPath $path)
        foreach ($row in $rows) { foreach ($p in $row.PSObject.Properties) { $p.Value | Should -Not -Match '^[=+\-@\t\r]' -Because $p.Name } }
        @($rows | Where-Object Row -EQ 'message')[0].Subject | Should -Be "'=HYPERLINK(`"http://x`")<script>alert(1)</script>&`"'\u202E\u0000"
    }
}

Describe 'Both files, or none' {
    BeforeEach {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}
        & $script:NewDeleteCase
        $script:Out = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $null = [System.IO.Directory]::CreateDirectory($script:Out)
        $script:There = { @([System.IO.Directory]::GetFiles($script:Out) | ForEach-Object { Split-Path $_ -Leaf } | Sort-Object) -join ',' }
    }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the name is taken literally: <Name>' -TestCases @(@{ Name = 'a [1] $x `y.html'; Is = 'a [1] $x `y' }, @{ Name = 'report'; Is = 'report' }, @{ Name = 'v1.2.htm'; Is = 'v1.2' }) {
        $a = Save-IncidentReport -Path $script:Case.Incident.Path -File (Join-Path $script:Out $Name)
        & $script:There | Should -Be "$Is.csv,$Is.html"
        "$($a.Html)|$($a.Csv)" | Should -Be "$(Join-Path $script:Out "$Is.html")|$(Join-Path $script:Out "$Is.csv")"
        @(Import-Csv -LiteralPath $a.Csv).Count | Should -BeGreaterThan 20
    }

    It 'a page of that name is replaced, a CSV is not' {
        $file = Join-Path $script:Out 'r.html'
        [System.IO.File]::WriteAllText($file, 'old')
        $null = Save-IncidentReport -Path $script:Case.Incident.Path -File $file
        [System.IO.File]::ReadAllText($file) | Should -Match '^<!DOCTYPE html>'
        $csv = [System.IO.File]::ReadAllText((Join-Path $script:Out 'r.csv'))
        { Save-IncidentReport -Path $script:Case.Incident.Path -File $file } | Should -Throw '*r.csv is there already*'
        [System.IO.File]::ReadAllText((Join-Path $script:Out 'r.csv')) | Should -Be $csv
        & $script:There | Should -Be 'r.csv,r.html'
    }

    It 'nothing is left behind when <Name>' -TestCases @(
        @{ Name = 'the page cannot be written'; Do = { Mock ConvertTo-ReportPage { throw 'x' } } }
        @{ Name = 'the CSV cannot be written'; Do = { Mock Export-CsvFile { [System.IO.File]::WriteAllText($Path, 'half'); throw 'disk full' } } }
        @{ Name = 'the page cannot get its name'; Do = { $null = [System.IO.Directory]::CreateDirectory((Join-Path $script:Out 'r.html')) } }
    ) {
        & $Do
        { Save-IncidentReport -Path $script:Case.Incident.Path -File (Join-Path $script:Out 'r.html') } | Should -Throw 'The report was not written*'
        & $script:There | Should -Be ''
    }

    It 'refused: <Name>' -TestCases @(
        @{ Name = 'a stream of another file'; File = { Join-Path $script:Out 'a.txt:r.html' }; Say = '*not a name for a file*' }
        @{ Name = 'no folder'; File = { Join-Path $script:Out 'none/r.html' }; Say = '*There is no folder*' }
        @{ Name = 'no whole path'; File = { 'r.html' }; Say = '*whole path*' }
        @{ Name = 'only an ending'; File = { Join-Path $script:Out '.html' }; Say = '*not a name for a file*' }
        @{ Name = 'the folder of the incident'; File = { Join-Path $script:Case.Incident.Path 'r.html' }; Say = '*Save the report somewhere else*' }
    ) {
        $files = @([System.IO.Directory]::GetFiles($script:Case.Incident.Path)).Count
        { Save-IncidentReport -Path $script:Case.Incident.Path -File (& $File) } | Should -Throw $Say
        @([System.IO.Directory]::GetFiles($script:Case.Incident.Path)).Count | Should -Be $files
    }
}

Describe 'Closing an incident' {
    It 'cannot be closed: <Name>' -TestCases @(
        @{ Name = 'while something runs'; With = @{ State = 'Not finished'; Running = $true }; Say = '*still running*' }
        @{ Name = 'before anybody has looked for the unknown'; With = @{ State = 'Interrupted'; Unlooked = 2 }; Say = '*2 messages is not known. Press Check unknown first*' }
        @{ Name = 'green'; With = @{ State = 'Done' }; Say = '*finished already*' }
        @{ Name = 'restored'; With = @{ State = 'Restored' }; Say = '*finished already*' }
        @{ Name = 'damaged'; With = @{ State = 'Not known'; Damage = 'x' }; Say = '*only be looked at: x*' }
    ) { Get-CloseReason @With | Should -BeLike $Say }

    It 'can be closed once Check unknown has looked and still nothing is known' {
        Get-CloseReason -State 'Interrupted' | Should -BeNullOrEmpty
        $c = @{ Unknown = 2; Outcome = @{ 1 = [PSCustomObject]@{ outcome = 'UNKNOWN'; looked = $true; at = '' }; 2 = [PSCustomObject]@{ outcome = 'UNKNOWN'; looked = $false; at = '' } }; Changes = 0 }
        Mock Get-CopyOutcome { $Control.Outcome }
        Get-NeverLooked -Control $c | Should -Be 1
        $c.Outcome[2].looked = $true
        Get-NeverLooked -Control $c | Should -Be 0
        # alpha6 has written the time of its look, and no word that it has looked
        $c.Outcome[2].looked = $false; $c.Outcome[2].at = '2026-12-25T10:00:00Z'
        Get-NeverLooked -Control $c | Should -Be 0
    }

    It 'what was open is named: <Is>' -TestCases @(
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ read = 3 } }; Is = 'nothing was open' }
        @{ Of = @{ Delete = @{ ok = 3 } }; Is = 'the mailboxes were not checked again' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ doubt = $true } }; Is = 'the list of the mailboxes may not be complete' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ notRead = 2 } }; Is = '2 mailboxes could not be checked' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ notSought = 2 } }; Is = '2 deleted messages could not be looked for in other mailboxes' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ similar = 2 } }; Is = '2 similar messages not touched' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ leftOut = 4 } }; Is = '4 mailboxes left out by the operator' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ copies = 2 } }; Is = '2 messages in folders of quarantine copies' }
        @{ Of = @{ Delete = @{ ok = 1; noCopy = 2 } }; Is = '2 messages not deleted without a proven copy, the mailboxes were not checked again' }
        @{ Of = @{ Copy = @{ ok = 1 } }; Is = 'nothing was deleted' }
        @{ Of = @{ Copy = @{ unknown = 1 } }; Is = 'nothing was deleted, whether 1 message was copied is not known' }
        @{ Of = @{ Copy = @{ unknown = 2 } }; Is = 'nothing was deleted, whether 2 messages were copied is not known' }
        @{ Of = @{ Delete = @{ unknown = 1; failed = 2; notStarted = 3 }; Verify = @{ left = 5; leftIn = 4 } }; Is = '5 messages left in 4 mailboxes, what became of 1 message is not known, 2 messages not deleted, 3 messages not started' }
        @{ Of = @{ Delete = @{ ok = 6 }; Restore = @{ unknown = 2; notStarted = 4 } }; Is = 'whether 2 messages were restored is not known, 4 messages not started to be restored, the mailboxes were not checked after the restore' }
        @{ Of = @{ Delete = @{ ok = 3; onlyFound = 1; gone = 2 }; Verify = @{ read = 3 } }; Is = '2 messages moved or deleted by others, 1 message only found in Recoverable Items' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ read = 3 }; Held = 2 }; Is = '2 messages held back by the plan' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ read = 3 }; Unusable = 'the plan cannot be used' }; Is = 'the plan cannot be used' }
        @{ Of = @{ Delete = @{ ok = 11 }; Verify = @{ read = 3 }; Restore = @{ ok = 10; failed = 1 } }; Is = '10 messages put back into the mailboxes, 1 message not restored, the mailboxes were not checked after the restore' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ read = 3 }; Restore = @{ ok = 3; odd = 1; notRead = 1 } }; Is = '3 messages put back into the mailboxes, 1 restored message not where or not as often as expected, 1 restored message not read again, the mailboxes were not checked after the restore' }
        @{ Of = @{ Delete = @{ ok = 3 }; Verify = @{ read = 3 }; Restore = @{ gone = 2; there = 1 } }; Is = '1 message back before the restore, 2 messages not restored, the mailboxes were not checked after the restore' }
    ) { Get-CloseText -Open (Get-CloseOpen @Of) | Should -Be $Is }

    It 'the reason: <Name>' -TestCases @(
        @{ Name = 'the longest one'; Text = 'x' * 1000; Say = '' }
        @{ Name = 'one more'; Text = 'x' * 1001; Say = '*1001 characters, at most 1000*' }
        @{ Name = 'characters nobody sees'; Text = "$([char]0x200B)" * 6; Say = '*nobody sees*' }
        @{ Name = 'one that turns the line'; Text = "gone for good$([char]0x202E)"; Say = '*nobody sees*' }
        @{ Name = 'Cyrillic'; Text = "$([char]0x044F)$([char]0x0449)$([char]0x0438)$([char]0x043A) 5"; Say = '' }
    ) { "$(Test-CloseText -Text $Text)" | Should -BeLike $Say }

    It 'nothing is checked in a closed incident: such an entry of the journal is damage' {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}
        & $script:NewDeleteCase; & $script:Delete; & $script:Check
        $was = @(& $script:Lines)[-1]
        & $script:Shut @{ Delete = @{ ok = 3 } }
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeNullOrEmpty
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type VERIFY -With @{ of = $was.of; plan = 1; run = $was.run; result = 'OK'; reason = ''; counts = $was.counts; file = $was.file; sha256 = $was.sha256 }
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeLike '*goes on with an incident that was closed'
        Close-Incident -Incident $script:Case.Incident
    }

    It 'the lines below a restore have each number in words' {
        $of = @{ Held = 0; Verify = $null; Quarantine = 'q@x'; Folder = 'f'; Deleted = @{} }
        $all = @(Get-RestoreDetail @of -Stay 9 -Count @{ ok = 2; inbox = 3; found = 4; there = 5; gone = 6; failed = 7; notRead = 8; unknown = 10 })
        $all | Should -Be @(
            '2 messages are in the mailboxes again: users see them and can open them'
            '3 messages went to the Inbox: the folder they were deleted from is gone'
            '4 messages were found in their folders: the server did not confirm the move'
            '5 messages were there already and were not moved'
            '6 messages are not in Recoverable Items any more, the reason is in the list. This program does not put copies into mailboxes: an administrator can bring them back from the quarantine'
            '7 messages were not moved, the reason is in the list'
            '8 messages were moved and not read again yet: press Check unknown'
            'What became of 10 messages is not known: press Check unknown'
            '9 deleted messages were not chosen to be restored and stay deleted'
            'This plan deletes nothing any more. To delete again press New search'
            'The copies are in q@x, folder f'
        )
        @(Get-RestoreDetail @of -Stay 0 -Count @{ ok = 1 }) | Should -Be @('1 message is in the mailboxes again: users see it and can open it', 'This plan deletes nothing any more. To delete again press New search', 'The copies are in q@x, folder f')
    }

    It 'the table of a restore: what is odd comes first, and what was not chosen is not in it' {
        $say = { param($No, $Outcome, $Code, $Inbox) New-RestoreOutcome -No $No -Outcome $Outcome -Code "$Code" -Reason "why $No" -Target ([PSCustomObject]@{ folder = '\F'; inbox = [bool]$Inbox }) }
        $c = New-RestoreControl -Chosen @{ 1 = 1; 2 = 1; 3 = 1; 4 = 1; 5 = 1; 6 = 1 } -Outcome @{ 1 = (& $say 1 'OK'); 2 = (& $say 2 'FAILED' 'Changed'); 3 = (& $say 3 'OK' $script:RestoreFound); 4 = (& $say 4 'OK' $script:RestoreNotRead); 5 = (& $say 5 'OK' '' $true) }
        $c.Rows = @(foreach ($n in 1..7) { [PSCustomObject]@{ no = $n; mailbox = "m$n"; folder = '\Inbox'; archive = $n -eq 1 } })
        $t = Get-RestoreRow -Control $c
        $t.Total | Should -Be 6
        @($t.Rows | ForEach-Object { "$($_.No)|$($_.From)|$($_.Outcome)|$($_.Folder)|$($_.RowLevel)" }) | Should -Be @(
            '2|\Inbox|not restored||Error', '3|\Inbox|found in its folder|\F|', '4|\Inbox|moved, not read again|\F|Warning'
            '1|Archive \Inbox|restored|\F|', '5|\Inbox|restored|\F, its folder is gone|Warning', '6|\Inbox|not started||')
    }

    It 'the lines below a restore say what was never deleted and what is not known' {
        $of = @{ Count = @{ ok = 1; total = 1 }; Held = 0; Verify = $null; Stay = 0; Quarantine = 'q'; Folder = 'f' }
        @(Get-RestoreDetail @of -Deleted @{ failed = 1; noCopy = 2 }) | Should -Contain '3 messages were not deleted by this program'
        @(Get-RestoreDetail @of -Deleted @{ unknown = 2 }) | Should -Contain 'Whether 2 messages of the plan were deleted is not known'
        $of.Held = 2; $of.Verify = @{ left = 1 }
        $all = @(Get-RestoreDetail @of -Deleted @{ gone = 1 })
        $all | Should -Contain '3 messages were not deleted by this program: 1 moved or deleted by others, 2 held back by the plan'
        $all | Should -Contain 'The last check, before the restore, found 1 message left in the mailboxes'
    }

    It 'a closed incident is never green, whatever its last check has found' {
        $s = Get-ClosedState -Entry ([PSCustomObject]@{ operator = 'op'; open = (Get-CloseOpen -Delete @{ ok = 3; onlyFound = 0; unknown = 1 } -Verify @{ left = 0 }) })
        "$($s.State)|$($s.Level)|$($s.Text)" | Should -Be 'Closed||Closed by op: what became of 1 message is not known'
    }
}
