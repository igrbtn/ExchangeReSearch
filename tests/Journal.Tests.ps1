# The folder of an incident: the journal, the files beside it, the lock and the rights

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Csv', 'Settings', 'Journal') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:Fresh = { $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8)); New-Incident -With @{ operator = 'D\op' } }
    $script:Lines = { param($Incident) , @([System.IO.File]::ReadAllText((Join-Path $Incident.Path 'journal.jsonl')) -split "`n" | Where-Object { $_ }) }
    $script:Append = { param($Incident, [string]$Text) [System.IO.File]::AppendAllText((Join-Path $Incident.Path 'journal.jsonl'), $Text) }
}

BeforeDiscovery { $script:OnWindows = $PSVersionTable.PSVersion.Major -le 5 }

Describe 'The journal' {
    It 'has a line of JSON for each entry, numbered, with the time in UTC and the version' {
        $i = & $script:Fresh
        Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search'; text = "a`nb" } | Should -Be 2
        Close-Incident -Incident $i
        $lines = & $script:Lines $i
        $lines.Count | Should -Be 2
        $lines[0] | Should -BeLike '{"v":1,"n":1,"at":"20*Z","type":"INCIDENT","incident":"INC-*","operator":"D\\op"}'
        $j = Read-IncidentJournal -Path $i.Path
        "$($j.Damage)|$($j.Next)|$(($j.Entries | ForEach-Object type) -join ',')|$($j.Entries[1].text)" | Should -Be "|3|INCIDENT,INTENT|a`nb"
        ([datetime]::UtcNow - $j.Entries[0].Time).TotalSeconds | Should -BeLessThan 60
    }

    It 'only ever grows: what stands in it stays byte for byte' {
        $i = & $script:Fresh
        $before = [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl'))
        $null = Add-IncidentEntry -Incident $i -Type CLOSED
        Close-Incident -Incident $i
        [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl')).StartsWith($before) | Should -BeTrue
    }

    It 'an entry that cannot be written is an error, and the next one keeps the number' {
        $i = & $script:Fresh
        $hold = [System.IO.File]::Open((Join-Path $i.Path 'journal.jsonl'), 'Open', 'ReadWrite', 'None')
        try { { Add-IncidentEntry -Incident $i -Type INTENT } | Should -Throw 'The journal of the incident cannot be written*' } finally { $hold.Dispose() }
        Add-IncidentEntry -Incident $i -Type INTENT | Should -Be 2
        Close-Incident -Incident $i
        { Add-IncidentEntry -Incident $i -Type INTENT } | Should -Throw '*not open for writing*'
    }

    It 'names the damage and gives the rest: <Name>' -TestCases @(
        @{ Name = 'a number no journal has'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":99999999999,`"at`":`"2026-12-24T01:02:03Z`",`"type`":`"CLOSED`"}`n" }; Say = 'line 3 of the journal has the impossible number 99999999999'; Left = 2 }
        @{ Name = 'a number beyond every type'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":99999999999999999999999999999999,`"at`":`"x`",`"type`":`"CLOSED`"}`n" }; Say = 'line 3 of the journal *'; Left = 2 }
        @{ Name = 'the number zero'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":0,`"at`":`"x`",`"type`":`"CLOSED`"}`n" }; Say = 'line 3 of the journal has the impossible number 0'; Left = 2 }
        @{ Name = 'a line without an end of a newer version'; Do = { param($i) & $script:Append $i '{"v":2,"n":3,"at":"2026' }; Say = '*newer version of the program (format 2, this version knows 1)'; Left = 2 }
        @{ Name = 'no JSON'; Do = { param($i) & $script:Append $i "xx`n" }; Say = 'line 3 of the journal is damaged'; Left = 2 }
        @{ Name = 'an empty line'; Do = { param($i) & $script:Append $i "`n" }; Say = 'line 3 of the journal is damaged'; Left = 2 }
        @{ Name = 'an entry is missing'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":5,`"at`":`"2026-12-24T01:02:03Z`",`"type`":`"CLOSED`"}`n" }; Say = 'in line 3 of the journal the entry 3 should be and 5 is'; Left = 3 }
        @{ Name = 'an unknown kind'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":3,`"at`":`"2026-12-24T01:02:03Z`",`"type`":`"RESTORED`"}`n" }; Say = '*does not know: RESTORED'; Left = 2 }
        @{ Name = 'an unknown action'; Do = { param($i) & $script:Append $i "{`"v`":1,`"n`":3,`"at`":`"2026-12-24T01:02:03Z`",`"type`":`"INTENT`",`"action`":`"Purge`"}`n" }; Say = '*an action this version does not know: Purge'; Left = 3 }
        @{ Name = 'a newer version'; Do = { param($i) & $script:Append $i "{`"v`":2,`"n`":3,`"at`":`"2026-12-24T01:02:03Z`",`"type`":`"CLOSED`"}`n" }; Say = '*newer version of the program (format 2, this version knows 1)'; Left = 2 }
        @{ Name = 'an empty file'; Do = { param($i) [System.IO.File]::WriteAllText((Join-Path $i.Path 'journal.jsonl'), '') }; Say = 'the journal has no beginning'; Left = 0 }
        @{ Name = 'no file'; Do = { param($i) [System.IO.File]::Delete((Join-Path $i.Path 'journal.jsonl')) }; Say = 'the journal cannot be read*'; Left = 0 }
    ) {
        $i = & $script:Fresh
        $null = Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search' }
        Close-Incident -Incident $i
        & $Do $i
        $j = Read-IncidentJournal -Path $i.Path
        $j.Damage | Should -BeLike $Say
        @($j.Entries).Count | Should -Be $Left
    }

    It 'a disk that takes only half an entry: the half goes away again and the next entry fits' {
        $i = & $script:Fresh
        $before = [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl'))
        Mock Save-StreamByte { $Stream.Write($Bytes, 0, 20); throw 'disk full' }
        { Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search' } } | Should -Throw '*disk full*'
        [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl')) | Should -BeExactly $before
        Mock Save-StreamByte { $Stream.Write($Bytes, 0, $Bytes.Length) }
        Add-IncidentEntry -Incident $i -Type CLOSED | Should -Be 2
        Close-Incident -Incident $i
        (Read-IncidentJournal -Path $i.Path).Damage | Should -BeNullOrEmpty
    }

    It 'every entry and every file goes to the disk before anything relies on it' {
        $s = [PSCustomObject]@{ Did = '' }
        $s | Add-Member ScriptMethod Write { param($b, $from, $n) $this.Did += "write $from $n;" }
        $s | Add-Member ScriptMethod Flush { param($disk) $this.Did += "flush $disk;" }
        Save-StreamByte -Stream $s -Bytes ([byte[]](1, 2, 3))
        $s.Did | Should -Be 'write 0 3;flush True;'
        $i = & $script:Fresh
        Mock Save-StreamByte { $Stream.Write($Bytes, 0, $Bytes.Length) }
        $null = Add-IncidentEntry -Incident $i -Type CLOSED
        Should -Invoke Save-StreamByte -Times 1 -Exactly
        $null = Write-IncidentFile -Path (Join-Path $i.Path 'plan-001.jsonl') -Kind 'plan' -Fact ([ordered]@{ plan = 1 })
        Should -Invoke Save-StreamByte -Times 3 -Exactly
        Close-Incident -Incident $i
    }

    It 'a last line without its end is no damage, and only that is cut off: <Name>' -TestCases @(
        @{ Name = 'half of it'; Text = '{"v":1,"n":3,"at":"2026-12-24T01'; Type = '' }
        @{ Name = 'only the end is missing'; Text = '{"v":1,"n":3,"at":"2026-12-24T01:02:03Z","type":"RESULT","action":"Search","of":2}'; Type = 'RESULT' }
        @{ Name = 'in the middle of a letter'; Text = '{"v":1,"n":3,"at":"2026-12-24T01:02:03Z","type":"INTENT","text":"' + [char]0x0436; Type = 'INTENT' }
    ) {
        $i = & $script:Fresh
        $null = Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search' }
        Close-Incident -Incident $i
        $file = Join-Path $i.Path 'journal.jsonl'
        $good = [System.IO.File]::ReadAllBytes($file)
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
        if ($Name -like '*letter') { $bytes = $bytes[0..($bytes.Length - 2)] }
        [System.IO.File]::WriteAllBytes($file, [byte[]]($good + $bytes))
        $j = Read-IncidentJournal -Path $i.Path
        "$($j.Damage)|$($j.Next)|$($j.Entries.Count)|$($j.Torn.Line)|$($j.Torn.Bytes)|$(Get-TornType -Text $j.Torn.Text)" | Should -Be "|3|2|3|$($bytes.Length)|$Type"
        # Reading alone changes nothing
        [System.IO.File]::ReadAllBytes($file).Length | Should -Be ($good.Length + $bytes.Length)
        $h = New-IncidentHandle -Path $i.Path
        { Repair-IncidentJournal -Incident $h } | Should -Throw '*not open for writing*'
        $h.Lock = Lock-Incident -Path $i.Path
        Repair-IncidentJournal -Incident $h
        "$($h.Damage)|$($h.Next)" | Should -Be '|4'
        Close-Incident -Incident $h
        $j = Read-IncidentJournal -Path $i.Path
        "$($j.Damage)|$([bool]$j.Torn)|$(($j.Entries | ForEach-Object type) -join ',')" | Should -Be '|False|INCIDENT,INTENT,CUT'
        "$($j.Entries[2].line)|$($j.Entries[2].bytes)|$($j.Entries[2].entry)|$($j.Entries[2].file)" | Should -Be "3|$($bytes.Length)|$Type|cut-001.jsonl"
        (Read-IncidentFile -Path (Join-Path $i.Path 'cut-001.jsonl') -Kind 'cut').Fact.text.StartsWith($Text.Substring(0, 30)) | Should -BeTrue
        [BitConverter]::ToString([Convert]::FromBase64String((Read-IncidentFile -Path (Join-Path $i.Path 'cut-001.jsonl') -Kind 'cut').Fact.base64)) | Should -Be ([BitConverter]::ToString($bytes))
        # What was whole is there byte for byte
        $now = [System.IO.File]::ReadAllBytes($file)
        [BitConverter]::ToString($now, 0, $good.Length) | Should -Be ([BitConverter]::ToString($good))
    }

    It 'nothing else is repaired, also not together with a line without an end' {
        $i = & $script:Fresh
        & $script:Append $i "xx`n{`"v`":1"
        $size = (Get-Item (Join-Path $i.Path 'journal.jsonl')).Length
        Repair-IncidentJournal -Incident $i
        $i.Damage | Should -Be 'line 2 of the journal is damaged'
        (Get-Item (Join-Path $i.Path 'journal.jsonl')).Length | Should -Be $size
        Close-Incident -Incident $i
        # Without its first line there is no journal to go on with
        $i = & $script:Fresh
        [System.IO.File]::WriteAllText((Join-Path $i.Path 'journal.jsonl'), '{"v":1,"n":1')
        Repair-IncidentJournal -Incident $i
        $i.Damage | Should -Be 'the journal has no beginning'
        Close-Incident -Incident $i
    }

    It 'a journal that has grown meanwhile is not cut' {
        $i = & $script:Fresh
        & $script:Append $i '{"v":1,"n":2'
        Mock Write-IncidentFile { & $script:Append $i 'more' }
        { Repair-IncidentJournal -Incident $i } | Should -Throw '*it has changed meanwhile'
        [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl')) | Should -BeLike '*{"v":1,"n":2more'
        Close-Incident -Incident $i
    }

    It 'when the entry about a cut cannot be written, the next opening writes it' {
        $i = & $script:Fresh
        & $script:Append $i '{"v":1,"n":2,"at":"x","type":"EXPIRED"'
        Mock Add-IncidentEntry { throw 'disk full' }
        { Repair-IncidentJournal -Incident $i } | Should -Throw '*disk full'
        (Read-IncidentJournal -Path $i.Path).Torn | Should -BeNullOrEmpty
        Get-LooseCut -Path $i.Path -Entry (Read-IncidentJournal -Path $i.Path).Entries | Should -Be 'cut-001.jsonl'
        Mock Add-IncidentEntry { $script:Told = "$Type $($With.entry) $($With.file) $($With.line)" }
        Repair-IncidentJournal -Incident $i
        $script:Told | Should -Be 'CUT EXPIRED cut-001.jsonl 2'
        [System.IO.File]::WriteAllText((Join-Path $i.Path 'cut-001.jsonl'), 'x')
        Repair-IncidentJournal -Incident $i
        $script:Told | Should -Be 'CUT  cut-001.jsonl ' -Because 'it may have been anything'
        Close-Incident -Incident $i
    }

    It 'the program ended between the file of a cut and the cut: one file and one entry for one line' {
        $i = & $script:Fresh
        $file = Join-Path $i.Path 'journal.jsonl'
        & $script:Append $i '{"v":1,"n":2,"at":"x"'
        $torn = [System.IO.File]::ReadAllBytes($file)
        Repair-IncidentJournal -Incident $i
        # As it was then: the file is there, the line is not cut off
        [System.IO.File]::WriteAllBytes($file, $torn)
        Repair-IncidentJournal -Incident $i
        "$([System.IO.Directory]::GetFiles($i.Path, 'cut-*').Count)|$(@((Read-IncidentJournal -Path $i.Path).Entries | Where-Object type -EQ 'CUT' | ForEach-Object file) -join ',')" | Should -Be '1|cut-001.jsonl'
        # The file of another line, which nothing names, is not that of this one
        $null = Write-IncidentFile -Path (Join-Path $i.Path 'cut-002.jsonl') -Kind 'cut' -Fact ([ordered]@{ incident = $i.Number; line = 9; from = 9; bytes = 1; text = 'z'; base64 = 'eg==' })
        & $script:Append $i '{"v":1,"n":3,"at":"z"'
        Repair-IncidentJournal -Incident $i
        [System.IO.File]::Exists((Join-Path $i.Path 'cut-003.jsonl')) | Should -BeTrue
        Close-Incident -Incident $i
        # Another line needs a file of its own
        $i = & $script:Fresh
        & $script:Append $i '{"v":1,"n":2,"at":"x"'
        Repair-IncidentJournal -Incident $i
        & $script:Append $i '{"v":1,"n":3,"at":"y"'
        Repair-IncidentJournal -Incident $i
        (@((Read-IncidentJournal -Path $i.Path).Entries | Where-Object type -EQ 'CUT' | ForEach-Object file) -join ',') | Should -Be 'cut-001.jsonl,cut-002.jsonl'
        Close-Incident -Incident $i
    }

    It 'what was cut is kept before the cut' {
        $i = & $script:Fresh
        & $script:Append $i '{"v":1,"n":2'
        Mock Write-IncidentFile { throw 'disk full' }
        { Repair-IncidentJournal -Incident $i } | Should -Throw '*could not be cut off: disk full'
        [System.IO.File]::ReadAllText((Join-Path $i.Path 'journal.jsonl')) | Should -BeLike '*{"v":1,"n":2'
        Close-Incident -Incident $i
    }

    It 'nothing is added to a damaged one' {
        $i = & $script:Fresh
        $i.Damage = 'line 2 of the journal is damaged'
        { Add-IncidentEntry -Incident $i -Type CLOSED } | Should -Throw '*line 2 of the journal is damaged*'
        Close-Incident -Incident $i
        (& $script:Lines $i).Count | Should -Be 1
    }

    It 'a closed incident takes no confirmation but that of a restore, which opens it again, as a new plan does: <Name>' -TestCases @(
        @{ Name = 'closed'; After = @(); Open = $false }
        @{ Name = 'closed, and a check of the report after it'; After = @(@{ Type = 'CLOSED'; With = @{} }); Open = $false }
        @{ Name = 'a restore'; After = @(@{ Type = 'CONFIRMED'; With = @{ action = 'Restore' } }); Open = $true }
        @{ Name = 'a look for restored messages, written by an older version'; After = @(@{ Raw = '"type":"CONFIRMED","action":"Restore","check":true' }); Open = $false }
        @{ Name = 'a restore, and closed again'; After = @(@{ Type = 'CONFIRMED'; With = @{ action = 'Restore' } }, @{ Type = 'CONCLUDED'; With = @{ reason = 'x' } }); Open = $false }
        @{ Name = 'a new plan'; After = @(@{ Type = 'PLAN'; With = @{ plan = 2 } }); Open = $true }
        @{ Name = 'a reason that looks like a plan'; After = @(@{ Type = 'STOPPED'; With = @{ reason = '","type":"PLAN","x":"' } }); Open = $false }
    ) {
        $i = & $script:Fresh
        $null = Add-IncidentEntry -Incident $i -Type PLAN -With @{ plan = 1; note = '"type":"CONCLUDED"' }
        Test-IncidentClosed -Path $i.Path | Should -BeFalse
        $null = Add-IncidentEntry -Incident $i -Type CONFIRMED -With @{ action = 'Erase' }
        $null = Add-IncidentEntry -Incident $i -Type CONCLUDED -With @{ reason = 'done' }
        foreach ($e in $After) {
            if ($e.Raw) { [System.IO.File]::AppendAllText((Join-Path $i.Path 'journal.jsonl'), "{`"v`":1,`"n`":$($i.Next),`"at`":`"2026-12-26T10:00:00.000Z`",$($e.Raw)}`n"); $i.Next++ }
            else { $null = Add-IncidentEntry -Incident $i @e }
        }
        Test-IncidentClosed -Path $i.Path | Should -Be (-not $Open)
        $was = (& $script:Lines $i).Count
        $next = $i.Next
        foreach ($action in 'Erase', 'Delete', '') {
            $with = if ($action) { @{ action = $action } } else { @{} }
            if ($Open) { Add-IncidentEntry -Incident $i -Type CONFIRMED -With $with | Should -Be $next; $next++ }
            else { { Add-IncidentEntry -Incident $i -Type CONFIRMED -With $with } | Should -Throw '*the incident is closed' }
        }
        # Check unknown of a restore puts nothing back, so it opens nothing
        if (-not $Open) { { Add-IncidentEntry -Incident $i -Type CONFIRMED -With @{ action = 'Restore'; check = $true } } | Should -Throw '*the incident is closed' }
        (& $script:Lines $i).Count | Should -Be $(if ($Open) { $was + 3 } else { $was })
        $i.Next | Should -Be $next
        Close-Incident -Incident $i
    }
}

Describe 'Folders and the lock' {
    It 'each incident gets the next number, also after a folder without a journal' {
        $a = & $script:Fresh
        $year = [datetime]::Now.Year
        $a.Number | Should -Be "INC-$year-0001"
        $null = [System.IO.Directory]::CreateDirectory((Join-Path (Get-IncidentRoot) "INC-$year-0007"))
        $b = New-Incident
        $b.Number | Should -Be "INC-$year-0008"
        Close-Incident -Incident $a; Close-Incident -Incident $b
    }

    It 'a second window cannot open an incident until the first has let go of it' {
        $i = & $script:Fresh
        { Lock-Incident -Path $i.Path -Tries 2 } | Should -Throw 'another window has this incident open'
        Close-Incident -Incident $i
        $lock = Lock-Incident -Path $i.Path -Tries 2
        $lock | Should -Not -BeNullOrEmpty
        $lock.Dispose()
    }

    It 'a folder that cannot be made is an error with the reason and the place' {
        $script:AppDataPath = Join-Path $TestDrive 'afile'
        [System.IO.File]::WriteAllText($script:AppDataPath, 'x')
        { New-Incident } | Should -Throw 'The folder of the incident cannot be written*incidents'
    }

    It 'names everybody but the operator, SYSTEM and the administrators' {
        $rule = { param($Sid, $Name, $Allow = $true) [PSCustomObject]@{ Sid = $Sid; Name = $Name; Allow = $Allow } }
        $own = @((& $rule 'S-1-5-21-1-2-3-1001' 'D\op'), (& $rule 'S-1-5-18' 'SYSTEM'), (& $rule 'S-1-5-32-544' 'Administrators'))
        Get-WiderRight -Rule $own -Operator 'S-1-5-21-1-2-3-1001' | Should -BeNullOrEmpty
        $more = $own + (& $rule 'S-1-5-32-545' 'BUILTIN\Users') + (& $rule 'S-1-5-32-545' 'BUILTIN\Users') + (& $rule 'S-1-1-0' '') + (& $rule 'S-1-5-7' 'Anonymous' $false)
        (Get-WiderRight -Rule $more -Operator 'S-1-5-21-1-2-3-1001') -join '|' | Should -Be 'BUILTIN\Users|S-1-1-0'
        Get-WiderRight -Rule $own -Operator 'S-1-5-21-1-2-3-1002' | Should -Be 'D\op'
    }

    It 'on Windows the folder is made for these three only, and a wider one is told' -Skip:(-not $script:OnWindows) {
        # Below a folder that everybody may read
        $script:AppDataPath = Join-Path $TestDrive 'open'
        $acl = Get-Acl -LiteralPath ([System.IO.Directory]::CreateDirectory($script:AppDataPath).FullName)
        $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule (New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-32-545'), 'Read', 'ContainerInherit, ObjectInherit', 'None', 'Allow'))
        Set-Acl -LiteralPath $script:AppDataPath -AclObject $acl
        $i = New-Incident
        Close-Incident -Incident $i
        @(Get-FolderRule -Path $i.Path | ForEach-Object Sid | Sort-Object -Unique) | Should -Be @(@([System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value, 'S-1-5-18', 'S-1-5-32-544') | Sort-Object)
        Get-FolderWarning -Path $i.Path | Should -BeNullOrEmpty
        $acl = Get-Acl -LiteralPath $i.Path
        $acl.AreAccessRulesProtected | Should -BeTrue -Because 'rights given later to the folder above must not come down'
        $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule (New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-32-545'), 'Read', 'ObjectInherit', 'None', 'Allow'))
        Set-Acl -LiteralPath $i.Path -AclObject $acl
        Get-FolderWarning -Path $i.Path | Should -BeLike "*can be read by others than you, SYSTEM and the administrators: $((New-Object System.Security.Principal.SecurityIdentifier 'S-1-5-32-545').Translate([System.Security.Principal.NTAccount]).Value)"
    }
}

Describe 'The files beside the journal' {
    BeforeEach {
        $script:Dir = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        $null = [System.IO.Directory]::CreateDirectory($script:Dir)
        $script:File = Join-Path $script:Dir 'plan-001.jsonl'
        $script:Sha = Write-IncidentFile -Path $script:File -Kind 'plan' -Fact ([ordered]@{ plan = 1 }) -Line '{"t":"item","subject":"\u003cb\u003e"}', '{"t":"item","subject":"two"}'
    }

    It 'comes back as it was written' {
        $f = Read-IncidentFile -Path $script:File -Kind 'plan' -Sha256 $script:Sha
        "$($f.Fact.plan)|$($f.Fact.version)|$(($f.Rows | ForEach-Object subject) -join ',')|$($f.Sha256 -ceq $script:Sha)" | Should -Be '1|1|<b>,two|True'
        [System.IO.File]::Exists("$($script:File).new") | Should -BeFalse
    }

    It 'the sum is that of the bytes after the first line' {
        $bytes = [System.IO.File]::ReadAllBytes($script:File)
        $from = [Array]::IndexOf($bytes, [byte]10) + 1
        $h = [System.Security.Cryptography.SHA256]::Create()
        [BitConverter]::ToString($h.ComputeHash($bytes, $from, $bytes.Length - $from)).Replace('-', '') | Should -Be $script:Sha
    }

    It 'is never written over' {
        { Write-IncidentFile -Path $script:File -Kind 'plan' -Fact ([ordered]@{ plan = 2 }) } | Should -Throw '*is there already'
        Test-IncidentFile -Path $script:File -Sha256 $script:Sha | Should -BeNullOrEmpty
    }

    It 'a crash before the end leaves no file of that name, and the number is not used again' {
        [System.IO.File]::WriteAllText((Join-Path $script:Dir 'plan-002.jsonl.new'), '{"format":"Exch')
        [System.IO.File]::Exists((Join-Path $script:Dir 'plan-002.jsonl')) | Should -BeFalse
        Get-NextFileNumber -Path $script:Dir -Kind 'plan' | Should -Be 3
        Get-NextFileNumber -Path $script:Dir -Kind 'search' | Should -Be 1
    }

    It 'must not be used: <Name>' -TestCases @(
        @{ Name = 'one letter changed'; Do = { param($f) [System.IO.File]::WriteAllText($f, [System.IO.File]::ReadAllText($f).Replace('two', 'tow')) }; Say = 'plan-001.jsonl was changed or damaged after it was written*' }
        @{ Name = 'a line taken out, and the sum in the file made anew'; Do = { param($f) $t = [System.IO.File]::ReadAllText($f) -split "`n"; [System.IO.File]::Delete($f); $null = Write-IncidentFile -Path $f -Kind 'plan' -Fact ([ordered]@{ plan = 1 }) -Line $t[2] }; Say = '*was changed or damaged*' }
        @{ Name = 'cut'; Do = { param($f) $b = [System.IO.File]::ReadAllBytes($f); [System.IO.File]::WriteAllBytes($f, $b[0..($b.Length - 9)]) }; Say = '*was changed or damaged*' }
        @{ Name = 'empty'; Do = { param($f) [System.IO.File]::WriteAllText($f, '') }; Say = 'plan-001.jsonl is damaged' }
        @{ Name = 'gone'; Do = { param($f) [System.IO.File]::Delete($f) }; Say = 'plan-001.jsonl cannot be read*' }
        @{ Name = 'newer'; Do = { param($f) [System.IO.File]::WriteAllText($f, [System.IO.File]::ReadAllText($f).Replace('"version":1,"lines"', '"version":2,"lines"')) }; Say = '*newer version of the program (format 2, this version knows 1)' }
    ) {
        & $Do $script:File
        Test-IncidentFile -Path $script:File -Sha256 $script:Sha | Should -BeLike $Say
        { Read-IncidentFile -Path $script:File -Kind 'plan' -Sha256 $script:Sha } | Should -Throw $Say
    }

    It 'gets its name only when it is whole' {
        $path = Join-Path $script:Dir 'plan-005.jsonl'
        Mock Save-StreamByte { $Stream.Write($Bytes, 0, 9); throw 'power cut' }
        { Write-IncidentFile -Path $path -Kind 'plan' -Fact ([ordered]@{ plan = 5 }) } | Should -Throw '*power cut*'
        "$([System.IO.File]::Exists($path)) $([System.IO.File]::Exists("$path.new"))" | Should -Be 'False True'
    }

    It 'is read again before it counts: <Name>' -TestCases @(
        @{ Name = 'a line break in a line'; Line = @("{`"t`":`"item`",`"subject`":`"a`n`"}"); Break = $false; Say = '*was not written as it should be: one of its lines has a line break in it' }
        @{ Name = 'other bytes on the disk'; Line = @('{"t":"item"}'); Break = $true; Say = '*was not written as it should be: *changed or damaged*' }
    ) {
        $path = Join-Path $script:Dir 'plan-006.jsonl'
        if ($Break) { Mock Save-StreamByte { $b = [byte[]]$Bytes.Clone(); $b[$b.Length - 3] = 65; $Stream.Write($b, 0, $b.Length) } -ParameterFilter { $Bytes.Length -lt 100 } }
        { Write-IncidentFile -Path $path -Kind 'plan' -Fact ([ordered]@{ plan = 6 }) -Line $Line } | Should -Throw $Say
        [System.IO.File]::Exists($path) | Should -BeFalse
    }

    It 'a newer version only in the second line is refused too' {
        $path = Join-Path $script:Dir 'plan-007.jsonl'
        $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact ([ordered]@{ version = 2 })
        { Read-IncidentFile -Path $path -Kind 'plan' -Sha256 $sha } | Should -Throw '*newer version of the program (format 2, this version knows 1)'
    }

    It 'a file of another kind is refused' {
        { Read-IncidentFile -Path $script:File -Kind 'search' } | Should -Throw '*not a whole file of the kind search'
    }
}
