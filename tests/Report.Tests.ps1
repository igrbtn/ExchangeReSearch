# The report of an incident: its numbers are those of the journal in every end state, what is not known
# stays so, what a sender has written is text, and both files are written or none

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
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
    }

    It 'a closed incident is never green, whatever its last check has found' {
        $s = Get-ClosedState -Entry ([PSCustomObject]@{ operator = 'op'; open = (Get-CloseOpen -Delete @{ ok = 3; onlyFound = 0; unknown = 1 } -Verify @{ left = 0 }) })
        "$($s.State)|$($s.Level)|$($s.Text)" | Should -Be 'Closed||Closed by op: what became of 1 message is not known'
    }
}
