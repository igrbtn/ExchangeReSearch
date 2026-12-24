# settings.json and the operator log: what they keep, and that a failed write is an error

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Csv', 'Views', 'Settings') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    # A new folder for the test, with this settings.json
    $script:NewFolder = {
        param([string]$Json)
        $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        if ($Json) {
            $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
            [System.IO.File]::WriteAllText((Join-Path $script:AppDataPath 'settings.json'), $Json)
        }
        $script:File = Join-Path $script:AppDataPath 'settings.json'
    }
    # As 1.4.0 has saved it
    $script:Old = '{"WindowWidth":1200,"WindowHeight":850,"LastServer":"ex1.x.test","RecentServers":["ex1.x.test"],"Theme":"Light","SplitterPositions":{"Main":300},"DefaultScope":"a@x.test"}'
}

Describe 'Settings' {
    BeforeEach { & $script:NewFolder }

    It 'without a file: the defaults of the design, no note, and nothing is written' {
        $s = Get-AppSettings
        "$($s.PlanValidMinutes) $($s.MailboxesAtOnce) '$($s.QuarantineMailbox)' '$($s.SharedLogFolder)'" | Should -Be "15 4 '' ''"
        $s.SearchValidHours | Should -Be 4
        $script:SettingsNotes | Should -BeNullOrEmpty
        Get-UnusedSetting | Should -BeNullOrEmpty
        $script:AppDataPath | Should -Not -Exist
    }

    It 'the file of 1.4.0: the server is taken over, everything else stays in it' {
        & $script:NewFolder $script:Old
        $s = Get-AppSettings
        "$($s.LastServer) $($s.RecentServers -join ',') $($s.WpfWindow.Width)" | Should -Be 'ex1.x.test ex1.x.test 1680'
        $script:SettingsNotes | Should -BeNullOrEmpty
        @(Get-UnusedSetting | Sort-Object) -join ' ' | Should -Be 'DefaultScope SplitterPositions Theme WindowHeight WindowWidth'
        Save-AppSettings -Settings @{ PlanValidMinutes = 20 }
        Update-RecentServers -Server 'ex2.x.test'
        $now = [System.IO.File]::ReadAllText($script:File) | ConvertFrom-Json
        $before = $script:Old | ConvertFrom-Json
        foreach ($name in 'WindowWidth', 'WindowHeight', 'Theme', 'DefaultScope') { $now.$name | Should -Be $before.$name -Because $name }
        $now.SplitterPositions.Main | Should -Be 300
        "$($now.LastServer) $($now.PlanValidMinutes)" | Should -Be 'ex2.x.test 20'
        # A list, also with one entry and after the second round
        , (Get-AppSettings).RecentServers | Should -BeOfType [array]
        (Get-AppSettings).RecentServers | Should -Be @('ex2.x.test', 'ex1.x.test')
    }

    It 'every value survives saving and reading, with its type' {
        Save-AppSettings -Settings @{ QuarantineMailbox = 'q@x.test'; PlanValidMinutes = 30; MailboxesAtOnce = 8; SharedLogFolder = '\\fs\log'; WpfWindow = @{ Left = 1.5; Top = 2; Width = 1300; Height = 800; Maximized = $true } }
        $s = Get-AppSettings
        "$($s.QuarantineMailbox) $($s.PlanValidMinutes) $($s.MailboxesAtOnce) $($s.SharedLogFolder)" | Should -Be 'q@x.test 30 8 \\fs\log'
        $s.PlanValidMinutes | Should -BeOfType [int]
        $s.WpfWindow | Should -BeOfType [hashtable]
        "$($s.WpfWindow.Left -eq 1.5) $($s.WpfWindow.Maximized)" | Should -Be 'True True'
        Update-RecentServers -Server 'one'
        (Get-AppSettings).RecentServers | Should -Be @('one')
        foreach ($i in 1..12) { Update-RecentServers -Server "ex$i" }
        (Get-AppSettings).RecentServers | Should -Be @(12..3 | ForEach-Object { "ex$_" })
    }

    It 'a value that is not possible: the default, with a note, and the file keeps it' {
        & $script:NewFolder '{"PlanValidMinutes":9999,"MailboxesAtOnce":"many","QuarantineMailbox":"q@x.test"}'
        $s = Get-AppSettings
        "$($s.PlanValidMinutes) $($s.MailboxesAtOnce) $($s.QuarantineMailbox)" | Should -Be '15 4 q@x.test'
        $script:SettingsNotes.Count | Should -Be 2
        ($script:SettingsNotes -join '|') | Should -Match "'9999' is not a whole number from 1 to 240\. The default is used: '15'"
        [System.IO.File]::ReadAllText($script:File) | Should -Match '9999'
    }

    It 'a damaged file (<Text>): the defaults with a note, a copy is kept, and saving works again' -TestCases @(
        @{ Text = '{ "PlanValidMinutes": 77, ' }, @{ Text = '"text"' }, @{ Text = '[1]' }
    ) {
        & $script:NewFolder $Text
        (Get-AppSettings).PlanValidMinutes | Should -Be 15
        $script:SettingsNotes | Should -BeLike 'The defaults are used: settings.json is damaged*settings.json.bad*'
        Save-AppSettings -Settings @{ PlanValidMinutes = 16 }
        [System.IO.File]::ReadAllText("$($script:File).bad") | Should -Be $Text
        (Get-AppSettings).PlanValidMinutes | Should -Be 16
    }

    It 'a file that cannot be written is an error with the reason' {
        # A file where the folder should be
        [System.IO.File]::WriteAllText($script:AppDataPath, 'x')
        { Save-AppSettings -Settings @{ PlanValidMinutes = 16 } } | Should -Throw 'The settings were not saved: *'
    }

    It 'a file held by another program: defaults with the reason, nothing written over it' -Skip:(-not $script:OnWindows) {
        & $script:NewFolder $script:Old
        $hold = [System.IO.File]::Open($script:File, 'Open', 'ReadWrite', 'None')
        try {
            (Get-AppSettings).LastServer | Should -Be ''
            $script:SettingsNotes | Should -BeLike 'The defaults are used: *another process*'
            { Save-AppSettings -Settings @{ PlanValidMinutes = 16 } } | Should -Throw 'The settings were not saved: *another process*'
        } finally { $hold.Dispose() }
        [System.IO.File]::ReadAllText($script:File) | Should -Be $script:Old
        "$($script:File).bad" | Should -Not -Exist
    }

    It 'the server list is not shortened to one when the file could not be read for a moment' {
        & $script:NewFolder $script:Old
        Mock Read-SettingsFile { throw (New-Object System.IO.IOException 'in use') }
        Mock Save-AppSettings {}
        { Update-RecentServers -Server 'new' } | Should -Throw 'The settings were not saved: in use'
        Should -Invoke Save-AppSettings -Times 0
    }

    It 'a window that hangs with the lock costs its wait once, not at every step inside' {
        $name = [regex]::Match([System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Settings.ps1')), 'Global\\[\w.]+').Value + [Environment]::UserName
        $ready = New-Object System.Threading.ManualResetEvent $false
        $done = New-Object System.Threading.ManualResetEvent $false
        # A mutex belongs to a thread: another one of this process will do
        $other = [powershell]::Create()
        $null = $other.AddScript('param($Name, $Ready, $Done) $m = New-Object System.Threading.Mutex $false, $Name; $null = $m.WaitOne(20000); $null = $Ready.Set(); $null = $Done.WaitOne(30000); $m.ReleaseMutex()').AddArgument($name).AddArgument($ready).AddArgument($done)
        $run = $other.BeginInvoke()
        try {
            $ready.WaitOne(20000) | Should -BeTrue
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            Update-RecentServers -Server 'EX1'
            $sw.Elapsed.TotalSeconds | Should -BeGreaterThan 1.5
            $sw.Elapsed.TotalSeconds | Should -BeLessThan 3.8
        } finally { $null = $done.Set(); $null = $other.EndInvoke($run); $other.Dispose() }
        (Get-AppSettings).LastServer | Should -Be 'EX1'
    }

    It 'two processes that save different values at the same time lose none' {
        Save-AppSettings -Settings @{ LastServer = 'keep' }
        $loop = {
            param($Root, $Data, $Name)
            . (Join-Path $Root 'lib/Settings.ps1')
            $script:AppDataPath = $Data
            foreach ($i in 1..60) { Save-AppSettings -Settings @{ $Name = "$i" }; if ((Get-AppSettings).LastServer -ne 'keep') { 'reset' } }
        }
        $jobs = foreach ($n in 'QuarantineOne', 'QuarantineTwo') { Start-Job -ScriptBlock $loop -ArgumentList $script:RepoRoot, $script:AppDataPath, $n }
        $out = $jobs | Wait-Job -Timeout 90 | Receive-Job
        $jobs | Remove-Job -Force
        $out | Should -BeNullOrEmpty
        $now = [System.IO.File]::ReadAllText($script:File) | ConvertFrom-Json
        "$($now.LastServer) $($now.QuarantineOne) $($now.QuarantineTwo)" | Should -Be 'keep 60 60'
    }

    It '<Name> <Value>: <Good>' -TestCases @(
        @{ Name = 'QuarantineMailbox'; Value = ''; Good = $true }, @{ Name = 'QuarantineMailbox'; Value = ' q@x.test '; Good = $true }, @{ Name = 'QuarantineMailbox'; Value = 'quarantine'; Good = $false }, @{ Name = 'QuarantineMailbox'; Value = 'a b@x'; Good = $false }
        @{ Name = 'PlanValidMinutes'; Value = 1; Good = $true }, @{ Name = 'PlanValidMinutes'; Value = '240'; Good = $true }, @{ Name = 'PlanValidMinutes'; Value = '0'; Good = $false }, @{ Name = 'PlanValidMinutes'; Value = '241'; Good = $false }, @{ Name = 'PlanValidMinutes'; Value = '1.5'; Good = $false }, @{ Name = 'PlanValidMinutes'; Value = ''; Good = $false }
        @{ Name = 'SearchValidHours'; Value = '1'; Good = $true }, @{ Name = 'SearchValidHours'; Value = 24; Good = $true }, @{ Name = 'SearchValidHours'; Value = 0; Good = $false }, @{ Name = 'SearchValidHours'; Value = 25; Good = $false }, @{ Name = 'SearchValidHours'; Value = 'x'; Good = $false }
        @{ Name = 'TrustedCertificates'; Value = "ex1|$('A' * 64)"; Good = $true }, @{ Name = 'TrustedCertificates'; Value = "ex1|$('A' * 64)`n"; Good = $false }
        @{ Name = 'MailboxesAtOnce'; Value = '8'; Good = $true }, @{ Name = 'MailboxesAtOnce'; Value = '9'; Good = $false }, @{ Name = 'MailboxesAtOnce'; Value = '99999999999'; Good = $false }
        @{ Name = 'SharedLogFolder'; Value = '\\fs\log\a'; Good = $true }, @{ Name = 'SharedLogFolder'; Value = 'D:\log'; Good = $true }, @{ Name = 'SharedLogFolder'; Value = 'log'; Good = $false }, @{ Name = 'SharedLogFolder'; Value = '\\fs'; Good = $false }, @{ Name = 'SharedLogFolder'; Value = 'D:\a?b'; Good = $false }
    ) {
        -not (Get-SettingError -Name $Name -Value $Value) | Should -Be $Good
    }
}

Describe 'Operator log' {
    BeforeEach {
        & $script:NewFolder
        $script:Log = Get-OperatorLogPath
    }

    It 'an entry has the domain and the computer, and the file is one that Excel reads' {
        Write-OperatorLog -Action 'Connect' -Target 'EX1' -Result STARTED
        Write-OperatorLog -Action 'Connect' -Target 'EX1' -Result FAILED -Details "first`r`n  second"
        $rows = @(Import-Csv $script:Log)
        $rows[0].PSObject.Properties.Name -join ' ' | Should -Be 'Timestamp Domain Operator Computer Action Target Result Details'
        "$($rows.Count) $($rows[0].Domain) $($rows[0].Operator) $($rows[0].Computer)" | Should -Be "2 $([Environment]::UserDomainName) $([Environment]::UserName) $([Environment]::MachineName)"
        "$($rows[1].Result) $($rows[1].Details)" | Should -Be 'FAILED first second'
        [datetime]::Parse($rows[0].Timestamp) | Should -BeGreaterThan (Get-Date).AddMinutes(-5)
        [System.IO.File]::ReadAllBytes($script:Log)[0..2] | Should -Be @(0xEF, 0xBB, 0xBF)
        [System.IO.File]::ReadAllLines($script:Log).Count | Should -Be 3
    }

    It 'a text that begins like a formula gets an apostrophe: <Text>' -TestCases @(@{ Text = '=cmd|1' }, @{ Text = '+1' }, @{ Text = '-1' }, @{ Text = '@x' }) {
        Write-OperatorLog -Action $Text -Target $Text -Result OK -Details $Text
        $r = Import-Csv $script:Log
        "$($r.Action) $($r.Target) $($r.Details)" | Should -Be "'$Text '$Text '$Text"
    }

    It 'quotes, commas and other letters come back as they were' {
        $odd = "a ""b"", c; " + [char]0x0416 + ' ' + [char]0x00E9
        Write-OperatorLog -Action 'A' -Target $odd -Result OK
        (Get-OperatorLog -Folder $script:AppDataPath).Rows[0].Target | Should -Be $odd
    }

    It 'a file that another program holds: an error with the reason and the file, and no row' {
        Write-OperatorLog -Action 'A' -Target 'T' -Result OK
        $before = (Get-FileHash $script:Log).Hash
        $hold = [System.IO.File]::Open($script:Log, 'Open', 'ReadWrite', 'None')
        try { { Write-OperatorLog -Action 'B' -Target 'T' -Result OK } | Should -Throw "The operator log cannot be written: *File: $($script:Log)" }
        finally { $hold.Dispose() }
        (Get-FileHash $script:Log).Hash | Should -Be $before
        Write-OperatorLog -Action 'C' -Target 'T' -Result OK
        @(Import-Csv $script:Log).Action | Should -Be @('A', 'C')
    }

    It 'a file with other columns, and a folder that cannot be made: an error, and the file stays' {
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        [System.IO.File]::WriteAllText($script:Log, "a;b`r`n1;2`r`n")
        { Write-OperatorLog -Action 'A' -Target 'T' -Result OK } | Should -Throw '*other columns*Rename it*'
        [System.IO.File]::ReadAllText($script:Log) | Should -Be "a;b`r`n1;2`r`n"
        & $script:NewFolder
        [System.IO.File]::WriteAllText($script:AppDataPath, 'x')
        { Write-OperatorLog -Action 'A' -Target 'T' -Result OK } | Should -Throw 'The operator log cannot be written: *'
    }

    It 'a last line without an end does not swallow the next entry' {
        Write-OperatorLog -Action 'A' -Target 'T' -Result OK
        [System.IO.File]::WriteAllText($script:Log, [System.IO.File]::ReadAllText($script:Log).TrimEnd(), (New-Object System.Text.UTF8Encoding $true))
        Write-OperatorLog -Action 'B' -Target 'T' -Result OK
        @(Import-Csv $script:Log).Action | Should -Be @('A', 'B')
    }

    It 'two processes that write at the same time lose no entry' {
        $loop = {
            param($Root, $Data, $Name)
            foreach ($n in 'Csv', 'Settings') { . (Join-Path $Root "lib/$n.ps1") }
            $script:AppDataPath = $Data
            foreach ($i in 1..60) { Write-OperatorLog -Action $Name -Target "$i" -Result OK }
        }
        $jobs = foreach ($n in 'one', 'two') { Start-Job -ScriptBlock $loop -ArgumentList $script:RepoRoot, $script:AppDataPath, $n }
        $out = $jobs | Wait-Job -Timeout 90 | Receive-Job
        $jobs | Remove-Job -Force
        $out | Should -BeNullOrEmpty
        @(Import-Csv $script:Log | Group-Object Action | ForEach-Object { "$($_.Name) $($_.Count)" } | Sort-Object) | Should -Be @('one 60', 'two 60')
    }

    Context 'read with the entries of 1.4.0' {
        BeforeEach {
            $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
            $script:OldLog = Join-Path $script:AppDataPath 'operator-log.csv'
            $script:OldAudit = Join-Path $script:AppDataPath 'search-audit.csv'
            [System.IO.File]::WriteAllText($script:OldLog, "`"Timestamp`",`"Operator`",`"Action`",`"Target`",`"Details`",`"Computer`"`r`n`"2020-01-02 03:04:05`",`"old`",`"Delete`",`"a@x.test`",`"3 items`",`"PC1`"`r`n")
            [System.IO.File]::WriteAllText($script:OldAudit, "`"Timestamp`",`"Operator`",`"Action`",`"SearchQuery`",`"Scope`",`"Result`",`"Details`",`"Computer`"`r`n`"2020-01-03 03:04:05`",`"old`",`"Estimate`",`"subject:x`",`"all`",`"5 items`",`"`",`"PC1`"`r`n")
        }

        It 'all three files, the newest first, the old ones unchanged' {
            $before = (Get-FileHash $script:OldLog, $script:OldAudit).Hash
            Write-OperatorLog -Action 'Connect' -Target 'EX1' -Result OK
            $a = Get-OperatorLog -Folder $script:AppDataPath
            "$($a.Total) $($a.Errors.Count)" | Should -Be '3 0'
            @($a.Rows | ForEach-Object { "$($_.Source)|$($_.Action)|$($_.Target)|$($_.Result)|$($_.Details)" }) | Should -Be @(
                '2.0|Connect|EX1|OK|', '1.4.0 searches|Estimate|all||subject:x; 5 items', '1.4.0|Delete|a@x.test||3 items')
            "$($a.Rows[2].Time) $($a.Rows[2].Day) $($a.Rows[2].Operator) $($a.Rows[2].Computer)" | Should -Be '2020-01-02 03:04:05 2020-01-02 old PC1'
            @($a.Rows.RowKey | Select-Object -Unique).Count | Should -Be 3
            (Get-FileHash $script:OldLog, $script:OldAudit).Hash | Should -Be $before
        }

        It 'a file that is no log is named, the others are shown; -Last counts from the newest' {
            [System.IO.File]::WriteAllText($script:OldLog, "a,b`r`n1,2`r`n")
            foreach ($i in 1..4) { Write-OperatorLog -Action "A$i" -Target 'T' -Result OK }
            $a = Get-OperatorLog -Folder $script:AppDataPath -Last 2
            $a.Rows.Action | Should -Be @('A4', 'A3')
            "$($a.Total) $($a.Errors)" | Should -Be '5 operator-log.csv: no column Timestamp, Operator, Action, Target, Details, Computer'
        }

        It 'a file that somebody has open for writing can be read' {
            $hold = [System.IO.File]::Open($script:OldLog, 'Open', 'ReadWrite', 'ReadWrite')
            try { (Get-OperatorLog -Folder $script:AppDataPath).Total | Should -Be 2 } finally { $hold.Dispose() }
        }

        It 'no file at all is an empty log' {
            $a = Get-OperatorLog -Folder (Join-Path $TestDrive 'nothing')
            "$($a.Total) $(@($a.Rows).Count) $($a.Errors.Count)" | Should -Be '0 0 0'
        }
    }
}
