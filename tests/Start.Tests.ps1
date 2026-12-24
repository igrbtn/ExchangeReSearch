# Copied from ExchangeRetry 0.11.2 and cut to what this program has
# How ExchangeReSearch.ps1 starts. Every start is a process of its
# own on a copy of the script. The files it loads are stand-ins that say what was called, so
# no window opens; in the copy a message box never waits for an answer.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:Entry = Join-Path $script:RepoRoot 'ExchangeReSearch.ps1'
    $script:Text = [System.IO.File]::ReadAllText($script:Entry)
    $script:Loaded = @([regex]::Matches($script:Text, "'((?:lib|gui)/[\w/]+\.ps1)'") | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
    $script:Host1 = (Get-Process -Id $PID).Path

    # A folder with the script, with these changes, and with a stand-in of each file it loads
    $script:NewCopy = {
        param([hashtable]$Change = @{}, [string]$Shell = '', [string]$Omit = '', [string]$Folder = 'copy')
        $root = Join-Path (Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))) $Folder
        foreach ($rel in $script:Loaded) {
            $file = Join-Path $root $rel
            $null = [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($file))
            if ($rel -ne $Omit) { [System.IO.File]::WriteAllText($file, '') }
        }
        $tabs = 'function Initialize-IncidentTab { param($XamlRoot) "TAB Incident;" }', 'function Initialize-MailboxTab { param($XamlRoot) "TAB Mailbox;" }', 'function Initialize-PlannedTab { param($XamlRoot, $Title) "TAB $Title;" }', 'function Initialize-AuditTab { param($XamlRoot) "TAB Audit;" }', 'function Initialize-SettingsTab { param($XamlRoot) "TAB Settings;" }'
        $stand = @('function Get-AppSettings { @{ LastServer = "saved" } }', 'function Initialize-Shell { param($Settings) $script:App = @{}; "SETTINGS $($Settings.LastServer)" }',
            'function New-ShellWindow { param($XamlRoot) "XAML $(Test-Path (Split-Path (Split-Path $XamlRoot)))" }',
            'function Show-ShellWindow { $script:App.Opened = $true; "SHOWN $env:EXCHANGE_SERVER" }') + $tabs + $Shell
        if ($Omit -ne 'gui/Shell.ps1') { [System.IO.File]::WriteAllText((Join-Path $root 'gui/Shell.ps1'), ($stand -join "`n")) }
        $all = @{ '[Environment]::UserInteractive' = '$false'; '"$([System.Threading.Thread]::CurrentThread.GetApartmentState())"' = "'STA'"; 'Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop' = '$null = 1' }
        foreach ($key in $Change.Keys) { $all[$key] = $Change[$key] }
        $text = $script:Text
        foreach ($key in $all.Keys) {
            if (-not $text.Contains($key)) { throw "not in the script: $key" }
            $text = $text.Replace($key, $all[$key])
        }
        [System.IO.File]::WriteAllText((Join-Path $root 'ExchangeReSearch.ps1'), $text)
        Join-Path $root 'ExchangeReSearch.ps1'
    }
    $script:Start = {
        param([string[]]$With, [string]$From = $TestDrive)
        Push-Location $From
        try { $out = & $script:Host1 -NoProfile @With 2>&1 | Out-String } finally { Pop-Location }
        # The console may have wrapped a long line
        [PSCustomObject]@{ Out = $out; Flat = $out -replace '\r?\n', ' '; Code = $LASTEXITCODE }
    }
    $script:NoWpf = @{ 'Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop' = "throw 'no such assembly'" }
}

Describe 'The start of the window' {
    AfterEach { $env:EXCHANGE_SERVER = $null }

    It '<Way>: every tab, then the window; the server of the environment is there' -TestCases @(
        @{ Way = '-File, from another folder' }, @{ Way = 'from an open console, as in EMS' }, @{ Way = 'Run with PowerShell' }
    ) {
        $env:EXCHANGE_SERVER = 'ex-env.x.test'
        $file = & $script:NewCopy
        $with = switch -Wildcard ($Way) {
            '-File*' { '-File', $file }
            'from*'  { '-Command', "Set-Location '$(Split-Path $file)'; .\ExchangeReSearch.ps1; exit `$LASTEXITCODE" }
            # The command Explorer runs
            'Run*'   { '-Command', "if((Get-ExecutionPolicy ) -ne 'AllSigned') { `$null = 1 }; & '$file'" }
        }
        $r = & $script:Start $with
        $r.Out | Should -Match 'SHOWN ex-env\.x\.test'
        $r.Out | Should -Match 'XAML True'
        $r.Flat | Should -Match 'SETTINGS saved.*XAML'
        @([regex]::Matches($r.Out, 'TAB (\w+);') | ForEach-Object { $_.Groups[1].Value }) -join ' ' | Should -BeExactly 'Incident Mailbox Export Cleanup eDiscovery Audit Settings'
        $r.Out | Should -Not -Match 'no parameters|cannot start'
        $r.Code | Should -Be 0
    }

    It 'dot-sourced it only loads' {
        $r = & $script:Start '-Command', ". '$(& $script:NewCopy)'; 'HAS ' + [bool](Get-Command Show-ExchangeReSearchWindow)"
        $r.Out | Should -Match 'HAS True'
        $r.Out | Should -Not -Match 'SHOWN'
    }

    It 'the files are unblocked before they are loaded, in a folder with any name' {
        $file = & $script:NewCopy -Folder "a [1] b's"
        # Instead of the cmdlet, which needs Windows
        $r = & $script:Start '-Command', "function Unblock-File { [CmdletBinding()] param([Parameter(ValueFromPipeline)]`$File) process { 'FREE ' + `$File.Name } }; & '$($file -replace "'", "''")'"
        @([regex]::Matches($r.Out, 'FREE ')).Count | Should -Be ($script:Loaded.Count + 1)
        $r.Flat | Should -Match 'FREE.*SHOWN'
    }

    It 'parameters are counted, nothing of them is shown, and the window opens: <With>' -TestCases @(
        @{ With = '-Server', 'EX1', '-Password=geheim'; Count = 3 }
        @{ With = '-Password', '-geheim'; Count = 2 }
        @{ With = , 'geheim'; Count = 1 }
    ) {
        $r = & $script:Start (@('-File', (& $script:NewCopy)) + $With)
        $r.Flat | Should -Match "takes no parameters, ignored: $Count\. .*\`$env:EXCHANGE_SERVER"
        $r.Out | Should -Not -Match 'geheim|EX1|Password|-Server'
        $r.Out | Should -Match 'SHOWN'
    }
}

Describe 'A start that cannot work says why, and what to do' {
    It '<Why>' -TestCases @(
        @{ Why = 'no WPF'; Change = $null; Omit = ''; Shell = ''; Say = 'cannot start\. The window needs WPF, .*no such assembly.*Server Core' }
        @{ Why = 'no STA'; Change = @{ '"$([System.Threading.Thread]::CurrentThread.GetApartmentState())"' = "'MTA'" }; Omit = ''; Shell = ''; Say = 'cannot start\. .*without STA.*powershell\.exe -ExecutionPolicy Bypass -STA -File ".*[\\/]ExchangeReSearch\.ps1"' }
        @{ Why = 'a missing file of the window'; Change = @{}; Omit = 'gui/Tables.ps1'; Shell = ''; Say = 'cannot start\. gui/Tables\.ps1: .*Copy the whole folder.*Unblock-File' }
        @{ Why = 'a missing file of lib'; Change = @{}; Omit = 'lib/Views.ps1'; Shell = ''; Say = 'cannot start\. lib/Views\.ps1: .*Copy the whole folder.*Unblock-File' }
        @{ Why = 'a missing XAML file'; Change = @{}; Omit = ''; Shell = 'function New-ShellWindow { param($XamlRoot) $null = [System.IO.File]::OpenRead((Join-Path $XamlRoot "MainWindow.xaml")) }'; Say = 'cannot start\. .*MainWindow\.xaml.*Copy the whole folder.*Unblock-File' }
        @{ Why = 'an open window that fails'; Change = @{}; Omit = ''; Shell = 'function Show-ShellWindow { $script:App.Opened = $true; throw "broken" }'; Say = 'has stopped\. broken.*operator log, then start ExchangeReSearch again' }
        @{ Why = 'a window that cannot be built'; Change = @{}; Omit = ''; Shell = 'function New-ShellWindow { param($XamlRoot) throw "bad" }'; Say = 'cannot start\. bad.*Copy the whole folder' }
    ) {
        if ($null -eq $Change) { $Change = $script:NoWpf }
        $file = & $script:NewCopy $Change $Shell $Omit
        $r = & $script:Start '-File', $file
        $r.Flat | Should -Match $Say
        $r.Out -match 'operator log' | Should -Be ($Why -eq 'an open window that fails')
        $r.Out | Should -Not -Match 'SHOWN'
        $r.Code | Should -Be 1
    }

    It 'the printed command finds the files in a folder with any name' {
        $file = & $script:NewCopy -Omit 'gui/Tables.ps1' -Folder "a[1]b's"
        $r = & $script:Start '-File', $file
        $command = [regex]::Match($r.Flat, 'Get-ChildItem .*?-Filter \*\.ps1').Value
        $command | Should -Not -BeNullOrEmpty
        @(& ([scriptblock]::Create($command))).Count | Should -Be $script:Loaded.Count
    }

    It 'the script itself, on a computer without WPF' -Skip:$OnWindows {
        $r = & $script:Start '-File', $script:Entry
        $r.Flat | Should -Match 'cannot start\. The window needs WPF'
        $r.Code | Should -Be 1
    }

    It 'a box shows the text too: the console of Run with PowerShell closes at once' -Skip:$OnWindows {
        $box = 'namespace System.Windows.Forms { public static class MessageBox { public static string Show(string a, string b, string c, string d) { System.Console.WriteLine("BOX " + b + " " + d + " " + a.Contains("cannot start")); return "OK"; } } }'
        $r = & $script:Start '-Command', "Add-Type -TypeDefinition '$box'; function Add-Type { if (`"`$args`" -match 'Presentation') { throw 'none' } }; & '$($script:Entry)'"
        $r.Out | Should -Match 'BOX ExchangeReSearch Error True'
    }
}
