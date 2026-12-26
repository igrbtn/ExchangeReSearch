# The tabs: the pages of later versions, Audit, Settings; and that nothing touches mail

BeforeDiscovery {
    $script:Planned = @('Export', 'Cleanup', 'eDiscovery' | ForEach-Object { @{ Title = $_ } })
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'tabs/Planned', 'tabs/Audit', 'tabs/Settings') { . (Join-Path $script:GuiRoot "$n.ps1") }
    . (Join-Path $PSScriptRoot 'WpfStandIns.ps1')
    $script:Program = @(Get-Item (Join-Path $script:RepoRoot 'ExchangeReSearch.ps1')) + @(foreach ($d in 'lib', 'gui') { Get-ChildItem (Join-Path $script:RepoRoot $d) -Recurse -File -Filter '*.ps1' })
    $script:Later = '\b(not available|not used yet|not written|not checked) ?(in this version)?'
    # A tab with stand-ins of the controls in its XAML file
    $script:OpenTab = {
        param([string]$Name)
        & $script:Reset
        $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        $root = [PSCustomObject]@{}
        $root | Add-Member ScriptMethod FindResource { param($k) $k }
        Mock Import-Xaml { $root }
        Mock Get-XamlElement { & $script:XamlUi $Name }
        Mock Add-CellTip {}
        Mock Set-GridTable $script:FillGrid
        Mock Add-ShellTab $script:AddTab
        & "Initialize-${Name}Tab" -XamlRoot 'x'
        $script:Tab = $script:App.Ui[$Name]
    }
}

AfterAll {
    Set-AsyncUi
    Set-AsyncExchangeModule -Path $null
}

Describe 'What this version must not do' {
    It 'takes these commands from Exchange and no others: each new one is a decision' {
        $script:ExchangeCommands | Should -Be @('Get-ExchangeServer', 'Get-Mailbox', 'Get-MailboxStatistics', 'Get-MessageTrackingLog')
        $text = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Remote.ps1'))
        @([regex]::Matches($text, '(?m)^[^#\r\n]*(?:Import|Export)-PSSession -Session[^\r\n]*')).Count | Should -Be 2
        foreach ($m in [regex]::Matches($text, '(?m)^[^#\r\n]*(?:Import|Export)-PSSession -Session[^\r\n]*')) { $m.Value | Should -Match '-CommandName \$CommandName ' }
    }

    It 'no command of the program searches, copies, deletes or changes mail, or creates an object' {
        $allowed = 'Get-ExchangeServer', 'Get-Mailbox', 'Get-MailboxStatistics', 'Get-MessageTrackingLog'
        $exchange = '^(Get|Set|New|Remove|Search|Start|Stop|Add|Enable|Disable|Restore|Suspend|Resume)-(Mailbox|MailboxSearch|MailboxFolder\w*|Mailbox\w*|Message\w*|Compliance\w*|RecoverableItems|Role\w*|Management\w*|Recipient|User|InboxRule|MoveRequest|Exchange\w*)$'
        $own = foreach ($f in $script:Program) { [regex]::Matches([System.IO.File]::ReadAllText($f.FullName), '(?m)^function (?:script:)?([\w-]+)') | ForEach-Object { $_.Groups[1].Value } }
        $called = foreach ($f in $script:Program) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
            foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) { $c.GetCommandName() }
        }
        @($called | Where-Object { $_ -match $exchange -and $_ -notin $own } | Sort-Object -Unique) | Should -Be $allowed
    }

    It 'one way to EWS, no operation that changes anything by name, no snap-in, no check of certificates that is off for all' {
        foreach ($f in $script:Program) {
            $code = @([System.IO.File]::ReadAllLines($f.FullName) | Where-Object { $_ -notmatch '^\s*#' }) -join "`n"
            $code = $code -replace '(?s)<#.*?#>'
            # The one operation that deletes: its name is in the list of the client, and in the two calls
            if ($f.Name -in 'Ews.ps1', 'Deletion.ps1' -or $f.FullName -like '*lib?Erase.ps1') { ([regex]::Matches($code, 'DeleteItem')).Count | Should -Be 1 -Because $f.Name; $code = $code -replace "'DeleteItem'" }
            # And the one that puts back what was deleted
            if ($f.Name -eq 'Ews.ps1' -or $f.FullName -like '*lib?Restore.ps1') { ([regex]::Matches($code, "'MoveItem'")).Count | Should -Be 1 -Because $f.Name; $code = $code -replace "'MoveItem'" }
            if ($f.Name -ne 'Ews.ps1') { $code | Should -Not -Match 'WebRequest|HttpClient|WebClient|TcpClient|Send-EwsBytes' -Because $f.Name }
            $code | Should -Not -Match 'ExchangeService|WebServices|Invoke-RestMethod|Invoke-WebRequest' -Because $f.Name
            $code | Should -Not -Match '(?-i:(?<![\w-])(Delete|Move|Copy|Create|Update|Send|Archive|Mark)(Item|Items|AllItemsAsRead|AsJunk)|(?<![\w-])(Delete|Move|Copy|Update|Empty)Folder)\b' -Because $f.Name
            $code | Should -Not -Match 'ServicePointManager\]::(ServerCertificateValidationCallback|CertificatePolicy)|SkipCertificateCheck' -Because $f.Name
            $code | Should -Not -Match 'PSSnapin|Exchange\.Management\.PowerShell|RemoteExchange\.ps1|ExInstall' -Because $f.Name
        }
        # What writes is in two files and nowhere else
        @($script:Program | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -cmatch "'(CreateFolder|UploadItems)'" } | ForEach-Object Name | Sort-Object) -join ',' | Should -Be 'Ews.ps1,Quarantine.ps1'
        @($script:Program | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -cmatch "'DeleteItem'" } | ForEach-Object Name | Sort-Object) -join ',' | Should -Be 'Deletion.ps1,Erase.ps1,Ews.ps1'
        @($script:Program | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -cmatch "'HardDelete'" } | ForEach-Object Name | Sort-Object) -join ',' | Should -Be 'Ews.ps1' -Because 'the form of the request is that of the client'
        @($script:Program | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -cmatch "'MoveItem'" } | ForEach-Object Name | Sort-Object) -join ',' | Should -Be 'Ews.ps1,Restore.ps1'
        # Inside the client bytes leave by one function, and that is called behind the check
        $client = [System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Ews.ps1'))
        [regex]::Matches($client, '= Send-EwsBytes ').Count | Should -Be 1
        $client.IndexOf('Assert-EwsRequest -Document $Request.Document') | Should -BeLessThan $client.IndexOf('= Send-EwsBytes ')
    }

    It 'a job loads no snap-in, on a computer that has it either' {
        $init = New-AsyncInitScript -ScriptRoot (Join-Path $script:RepoRoot 'lib') -WorkingDirectory $TestDrive
        $ps = [powershell]::Create()
        try {
            # Both ways to it are watched in the runspace itself
            $null = $ps.AddScript('$global:Loads = 0; function global:Add-PSSnapin { $global:Loads++ }; function global:Get-PSSnapin { $global:Loads++ }').Invoke()
            $ps.Commands.Clear()
            Invoke-AsyncInitScript -PowerShell $ps -Init $init | Should -BeNullOrEmpty
            $null = $ps.AddScript('"$global:Loads $([bool](Get-Command Get-OperatorLog -ErrorAction SilentlyContinue))"')
            $ps.Invoke() | Should -Be '0 True'
        } finally { $ps.Dispose() }
    }

    It 'a wrong server name is refused before the logon, in plain words' {
        Mock New-PSSession { throw 'must not be asked' }
        { Open-ExchangeRemoteModule -Server 'no-such-server.invalid' } | Should -Throw "There is no computer with the name 'no-such-server.invalid' in DNS. Check the server name."
        { Open-ExchangeRemoteModule -Server 'http://ex1' } | Should -Throw "*is not a server name*"
        Should -Invoke New-PSSession -Times 0 -Exactly
    }

    It 'an account without any of the commands is told so, and what to do' {
        Mock New-PSSession { [PSCustomObject]@{ Name = 's' } }
        Mock Remove-PSSession {} -RemoveParameterType Session
        Mock Import-PSSession { throw (New-Object System.Management.Automation.ErrorRecord (New-Object System.ArgumentException 'Running the Get-Command command in a remote session returned no results.'), 'ErrorNoResultsFromRemoteEnd', 'InvalidResult', $null) } -RemoveParameterType Session
        { Connect-ExchangeRemote -Server 'ex1' } | Should -Throw "*the logon has worked, but this account has no right to any command this program uses (Get-ExchangeServer, Get-Mailbox, Get-MailboxStatistics, Get-MessageTrackingLog)*New-OperatorRoleGroup.ps1*"
        Mock Import-PSSession { throw 'something else' } -RemoveParameterType Session
        { Connect-ExchangeRemote -Server 'ex1' } | Should -Throw '*something else'
    }

    It 'an operator without the right to list the servers is connected all the same, with the reason' {
        $r = Get-ExchangeServerList -Server 'EX1'
        "$(@($r.Servers).Count) $($r.Error)" | Should -Be '0 this account has no right to Get-ExchangeServer'
        function script:Get-ExchangeServer { [CmdletBinding()] param() [PSCustomObject]@{ Name = 'EX1'; Fqdn = 'ex1.x.test'; AdminDisplayVersion = 'V1' }; [PSCustomObject]@{ Name = 'EX2'; Fqdn = 'ex2.x.test'; AdminDisplayVersion = 'V2' } }
        $r = Get-ExchangeServerList -Server 'ex2.x.test'
        "$($r.Servers -join ',') $($r.Version) '$($r.Error)'" | Should -Be "EX1,EX2 V2 ''"
    }
}

Describe 'Pages of later versions' {
    It '<Title>: says so on top, and every control is in the part that is switched off' -TestCases $script:Planned {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot "xaml/$Title.xaml"))
        $bar = $xml.SelectSingleNode("//*[@Style='{DynamicResource NotReadyText}']")
        $bar.GetAttribute('Text') | Should -Match '^Not available in this version: .*Nothing on this page reads or changes mail\.$'
        $controls = $xml.SelectNodes("//*[local-name()='Button' or local-name()='TextBox' or local-name()='ComboBox' or local-name()='CheckBox' or local-name()='RadioButton' or local-name()='DatePicker' or local-name()='DataGrid' or local-name()='ListBox']")
        $controls.Count | Should -BeGreaterThan 5
        foreach ($c in $controls) { $c.SelectSingleNode("ancestor::*[local-name()='ContentControl' and @Style='{DynamicResource NotReadyArea}']") | Should -Not -BeNullOrEmpty -Because $c.OuterXml }
        # Without a name no code can reach a control, and no value of its own can look like a result
        $xml.SelectNodes("//@*[local-name()='Name' and namespace-uri()='http://schemas.microsoft.com/winfx/2006/xaml']").Count | Should -Be 0
        $xml.OuterXml | Should -Not -Match 'IsEnabled="True"'
    }

    It 'the part is switched off by its style' {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Theme.xaml'))
        $xml.SelectSingleNode("//*[local-name()='Style' and @*[local-name()='Key']='NotReadyArea']/*[@Property='IsEnabled']/@Value").Value | Should -Be 'False'
    }

    It 'the state of an incident is the one of the design' {
        [System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Incident.xaml')) | Should -Match 'Text="Not searched yet"'
    }

    It 'every control has a name for a screen reader or a text' {
        foreach ($f in Get-ChildItem (Join-Path $script:GuiRoot 'xaml') -Filter '*.xaml') {
            $xml = [xml][System.IO.File]::ReadAllText($f.FullName)
            foreach ($c in $xml.SelectNodes("//*[local-name()='TextBox' or local-name()='ComboBox' or local-name()='DatePicker' or local-name()='DataGrid' or local-name()='ListBox']")) {
                $c.GetAttribute('AutomationProperties.Name') | Should -Not -BeNullOrEmpty -Because "$($f.Name): $($c.OuterXml)"
            }
        }
    }
}

Describe 'Filter of the operator log' {
    BeforeAll {
        $row = { param($Key, $Day, $Operator, $Target, $Result) [PSCustomObject]@{ RowKey = $Key; Time = "$Day 10:00:00"; Day = $Day; Operator = $Operator; Computer = 'PC'; Action = 'A'; Target = $Target; Result = $Result; Details = ''; Source = '2.0' } }
        $script:Rows = @(
            & $row '1' '2026-12-01' 'L\a' 'x[1]%*' 'OK'
            & $row '2' '2026-12-02' "L\o'b" 'plain' 'FAILED'
            & $row '3' '2026-12-03' 'L\a' "it's" 'STARTED'
            & $row '4' '' 'L\a' 'x1' '')
    }

    It '<Name>: <Want>' -TestCases @(
        @{ Name = 'nothing'; With = @{}; Want = '1 2 3 4' }
        @{ Name = 'from a day'; With = @{ From = [datetime]'2026-12-02 15:00' }; Want = '2 3' }
        @{ Name = 'to a day, with it'; With = @{ To = [datetime]'2026-12-02' }; Want = '1 2' }
        @{ Name = 'an operator with an apostrophe'; With = @{ Operator = "L\o'b" }; Want = '2' }
        @{ Name = 'brackets and marks are taken literally'; With = @{ Target = '[1]%*' }; Want = '1' }
        @{ Name = 'an apostrophe'; With = @{ Target = "'S" }; Want = '3' }
        @{ Name = 'a percent sign'; With = @{ Target = '%' }; Want = '1' }
        @{ Name = 'two at once'; With = @{ Result = 'OK'; Operator = 'L\a' }; Want = '1' }
    ) {
        $v = New-Object System.Data.DataView (ConvertTo-AuditTable -Row $script:Rows)
        $v.RowFilter = ConvertTo-AuditFilter @With
        @($v | ForEach-Object { $_['RowKey'] }) -join ' ' | Should -Be $Want
    }

    It 'the colour follows the result' {
        @((ConvertTo-AuditTable -Row $script:Rows).Rows | ForEach-Object { "$($_['RowLevel'])" }) -join ',' | Should -Be 'Ok,Error,,'
    }
}

Describe 'Audit tab' {
    BeforeEach {
        & $script:OpenTab 'Audit'
        $script:Row = { param($Key, $Action, $Result) [PSCustomObject]@{ RowKey = $Key; Time = '2026-12-01 10:00:00'; Day = '2026-12-01'; Operator = 'L\a'; Computer = 'PC'; Action = $Action; Target = 'T'; Result = $Result; Details = ''; Source = '2.0' } }
        $script:Two = [PSCustomObject]@{ Rows = @((& $script:Row 1 'Connect' 'OK'), (& $script:Row 2 'Settings' 'FAILED')); Total = 2; Errors = @() }
        $script:Head = { & $script:HeadText $script:Tab.HeadAudit 'Audit' 'Operator log' }
    }

    It 'reads when it is opened, on Refresh and after a Connect, from the folder of this window' {
        & $script:Head | Should -Be 'Operator log|Not read yet||'
        & $script:App.Tabs[0].Shown; & $script:Click 'BtnRefresh'; & $script:App.Tabs[0].Refresh; & $script:App.Tabs[0].Connected
        & $script:JobCount 'Audit' | Should -Be 4
        (& $script:LastJob 'Audit').Request.Parameters.Folder | Should -Be $script:AppDataPath
        $script:Tab.TxtSource.Text | Should -Be "Source: $(Get-OperatorLogPath)"
        Mock Test-Path { "$LiteralPath" -like '*search-audit.csv' }
        & $script:Click 'BtnRefresh'
        $script:Tab.TxtSource.Text | Should -Be "Source: $(Get-OperatorLogPath), and of version 1.4.0 search-audit.csv"
    }

    It 'the time and the computer are never cut, and all columns fit the smallest window' {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Audit.xaml'))
        $least = @{}
        foreach ($c in $xml.SelectNodes("//*[local-name()='DataGridTextColumn']")) { $least[$c.Header] = [int]$c.MinWidth }
        $least.Time | Should -BeGreaterThan 140
        $least.Computer | Should -BeGreaterThan 109
        ($least.Values | Measure-Object -Sum).Sum | Should -BeLessThan 890
    }

    It 'shows the rows, and a filter without another read' {
        & $script:App.Tabs[0].Shown
        & $script:Bring 'Audit' $script:Two
        & $script:Head | Should -Be 'Operator log (2)|Read at HH:mm:ss||'
        $script:Tab.CmbAction.Items.List -join ',' | Should -Be '(All),Connect,Settings'
        $script:Tab.CmbAction.SelectedItem = 'Settings'
        & $script:Handlers['CmbAction.SelectionChanged']
        $script:Tab.HeadAudit.DataContext.Title | Should -Be 'Operator log (1 of 2)'
        # The choice survives the next read
        & $script:App.Tabs[0].Shown
        & $script:Bring 'Audit' $script:Two
        "$($script:Tab.CmbAction.SelectedItem) $($script:Tab.HeadAudit.DataContext.Title)" | Should -Be 'Settings Operator log (1 of 2)'
        $script:Tab.TxtTarget.Text = 'nothing like it'
        $script:Tab.LblNoRows.Text | Should -Be 'No entry matches the filters'
        & $script:App.Tabs[0].Reset
        "$($script:Tab.HeadAudit.DataContext.Title) $($script:Tab.CmbAction.SelectedItem) '$($script:Tab.LblNoRows.Text)'" | Should -Be "Operator log (2) (All) ''"
    }

    It 'an empty log, a damaged file and a failed read do not look alike' {
        & $script:App.Tabs[0].Shown
        & $script:Bring 'Audit' ([PSCustomObject]@{ Rows = @(); Total = 0; Errors = @() })
        "$($script:Tab.LblNoRows.Text)|$(& $script:Head)" | Should -Be 'No entries yet|Operator log (0)|Read at HH:mm:ss||'
        & $script:App.Tabs[0].Shown
        & $script:Bring 'Audit' ([PSCustomObject]@{ Rows = $script:Two.Rows; Total = 9; Errors = @('operator-log.csv: no column X') })
        & $script:Head | Should -Be 'Operator log (2)|Read at HH:mm:ss||Incomplete This computer: operator-log.csv: no column X; Limit This computer: Only the newest 2 of 9 entries are shown, the files have all of them'
        & $script:App.Tabs[0].Shown
        & $script:Fail 'Audit' 'no access'
        & $script:Head | Should -Be 'Operator log|||!Failed This computer: no access'
        "$($script:Tab.LblNoRows.Text)$($script:Tab.GridAudit.Items.Count)" | Should -Be '0'
    }

    It 'the export has the rows that are shown' {
        & $script:App.Tabs[0].Shown
        & $script:Bring 'Audit' $script:Two
        $script:Tab.CmbResult.SelectedItem = 'FAILED'; & $script:Handlers['CmbResult.SelectionChanged']
        $file = Join-Path $TestDrive 'export.csv'
        Mock Get-SavePath { $file }
        & $script:Click 'BtnExport'
        $r = @(Import-Csv $file)
        "$($r.Count) $($r[0].Action) $($r[0].PSObject.Properties.Name -join ',')" | Should -Be '1 Settings Time,Operator,Computer,Action,Target,Result,Details,Source'
    }
}

Describe 'An action that cannot be logged' {
    BeforeEach { & $script:Reset }

    It 'Connect does not start, the reason is on the label, in a message and behind the badge' {
        $script:LogFails = 'STARTED'
        & $script:Click 'BtnConnect'
        $script:Started.Count | Should -Be 0
        & $script:Shown | Should -Be 'Connection failed|Error|True|Collapsed'
        $script:Boxes | Should -Be 'Error|Connection Error|Not connected to EX1: The operator log cannot be written: in use'
        @(Get-AppProblem -Tab 'Audit').Reason | Should -Be 'The operator log cannot be written: in use'
        $script:Ui.BtnProblems.Visibility | Should -Be 'Visible'
        # The next entry that is written takes the problem away
        $script:LogFails = @()
        & $script:Connected
        & $script:Shown | Should -Be 'Connected: EX1|Ok|True|Visible'
        $script:Ui.BtnProblems.Visibility | Should -Be 'Collapsed'
    }

    It 'held only when the server has answered: no connection, the module is removed, the earlier server stays' {
        & $script:Connected
        $script:LogFails = 'OK'
        $script:Reply.ModulePath = 'mod2'; $script:Ui.CmbServer.Text = 'EX9'
        & $script:Connected
        & $script:Shown | Should -Be 'Connected: EX1 (connect to EX9 failed)|Warning|True|Visible'
        "$($script:Removed) $(Get-AsyncExchangeModule) $($script:AppState.Server)" | Should -Be 'mod2 mod1 EX1'
        $script:Boxes | Should -BeLike 'Error|Connection Error|Not connected to EX9: The operator log*'
    }

    It 'a failed Connect and a cancelled one are in the log' {
        & $script:Click 'BtnConnect'
        & $script:Started[0].OnError 'no answer' $script:Started[0].State
        & $script:Click 'BtnConnect'
        & $script:Started[1].OnStale $script:Reply $script:Started[1].State
        $script:OpLog | Should -Be @('Connect|EX1|STARTED|', 'Connect|EX1|FAILED|no answer', 'Connect|EX1|STARTED|', 'Connect|EX1|FAILED|cancelled by Disconnect')
    }
}

Describe 'What is typed as a server' {
    BeforeEach { & $script:Reset }

    It 'something else than a name is refused before it gets into a file' {
        $script:Ui.CmbServer.Text = 'user:secret@ex1'
        & $script:Click 'BtnConnect'
        $script:Boxes | Should -BeLike "Warning|Connect|*is not a server name*"
        "$($script:OpLog.Count) $($script:Started.Count)" | Should -Be '0 0'
        Mock Save-AppSettings { $script:Saved = $Settings }
        Save-ShellSettings
        $script:Saved.ContainsKey('LastServer') | Should -BeFalse
        $script:Ui.CmbServer.Text = 'ex1'
        Save-ShellSettings
        $script:Saved.LastServer | Should -Be 'ex1'
    }

    It 'a Connect cut off by closing the window has its outcome in the log' {
        & $script:Click 'BtnConnect'
        [void]$script:AsyncJobs.Add(@{ Name = 'Connect'; Status = 'Running'; State = $script:Started[-1].State; PowerShell = $null; Runspace = $null })
        Stop-AppJobs
        $script:OpLog[-1] | Should -Be 'Connect|EX1|FAILED|the window was closed before the answer'
        Stop-AppJobs
        $script:OpLog.Count | Should -Be 2
    }

    It 'a Connect that Disconnect had cancelled before the window closed is logged as that' {
        & $script:Click 'BtnConnect'
        [void]$script:AsyncJobs.Add(@{ Name = 'Connect'; Status = 'Running'; State = $script:Started[-1].State; StaleReason = { param($s) 'disconnected meanwhile' }; PowerShell = $null; Runspace = $null })
        Stop-AppJobs
        $script:OpLog[-1] | Should -Be 'Connect|EX1|FAILED|disconnected meanwhile'
    }
}

Describe 'Settings tab' {
    BeforeEach {
        & $script:OpenTab 'Settings'
        $script:Say = { "$($script:Tab.LblResult.Tag)|$($script:Tab.LblResult.Text)" -replace '\d\d:\d\d:\d\d', 'T' }
    }

    It 'shows the defaults and saves a change, with both entries in the log' {
        "$($script:Tab.TxtAtOnce.Text) $($script:Tab.TxtPlanValid.Text) '$($script:Tab.TxtQuarantine.Text)'" | Should -Be "4 15 ''"
        $script:Tab.TxtAtOnce.Text = ' 6 '; $script:Tab.TxtQuarantine.Text = 'q@x.test'
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Ok|Saved at T'
        "$((Get-AppSettings).MailboxesAtOnce) $((Get-AppSettings).QuarantineMailbox)" | Should -Be '6 q@x.test'
        $script:Tab.TxtAtOnce.Text | Should -Be '6'
        $script:OpLog | Should -Be @(foreach ($r in 'STARTED', 'OK') { "Settings|settings.json|$r|QuarantineMailbox: '' -> 'q@x.test'; MailboxesAtOnce: '4' -> '6'" })
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be '|Nothing has changed'
        $script:OpLog.Count | Should -Be 2
    }

    It 'a value that is not possible: nothing is saved, nothing is logged, the text stays' {
        $script:Tab.TxtAtOnce.Text = '99'; $script:Tab.TxtSharedLog.Text = 'x'
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be "Error|Not saved. Mailboxes checked at once: '99' is not a whole number from 1 to 8. Shared log folder: 'x' is not a full path such as \\server\share\folder"
        "$($script:OpLog.Count) $($script:Tab.TxtAtOnce.Text) $(Test-Path $script:AppDataPath)" | Should -Be '0 99 False'
        & $script:Click 'BtnDiscard'
        "$(& $script:Say) $($script:Tab.TxtAtOnce.Text)" | Should -Be '|Changes discarded 4'
    }

    It 'without the entry in the log it is not saved; with a failed save the log says so' {
        $script:Tab.TxtAtOnce.Text = '6'
        $script:LogFails = 'STARTED'
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Error|Not saved. The operator log cannot be written: in use'
        "$((Get-AppSettings).MailboxesAtOnce) $($script:Tab.TxtAtOnce.Text)" | Should -Be '4 6'
        $script:LogFails = 'OK'
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Warning|Saved, but the outcome is not in the operator log. The operator log cannot be written: in use'
        (Get-AppSettings).MailboxesAtOnce | Should -Be 6
        $script:LogFails = @(); $script:Tab.TxtAtOnce.Text = '7'
        Mock Save-AppSettings { throw 'The settings were not saved: disk full' }
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Error|The settings were not saved: disk full'
        $script:OpLog[-1] | Should -Be 'Settings|settings.json|FAILED|The settings were not saved: disk full'
    }

    It 'values of 1.4.0 are named; one that cannot be used is a problem until it is saved' {
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        [System.IO.File]::WriteAllText((Join-Path $script:AppDataPath 'settings.json'), '{"Theme":"Light","WindowWidth":5,"LastServer":"ex1","PlanValidMinutes":0}')
        & $script:App.Tabs[0].Shown
        $script:Tab.LblOldValues.Text | Should -Be 'Values of version 1.4.0 that this version does not use. They stay in settings.json: Theme, WindowWidth.'
        "$($script:Tab.TxtLastServer.Text) $($script:Tab.TxtPlanValid.Text)" | Should -Be 'ex1 15'
        & $script:Told 'Settings' 'Settings' | Should -Be "Warning This computer: Plan is valid for: '0' is not a whole number from 1 to 240. The default is used: '15'"
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Ok|Saved at T'
        & $script:Told 'Settings' 'Settings' | Should -BeNullOrEmpty
        $now = [System.IO.File]::ReadAllText((Join-Path $script:AppDataPath 'settings.json')) | ConvertFrom-Json
        "$($now.PlanValidMinutes) $($now.Theme)" | Should -Be '15 Light'
    }

    It 'saving one field leaves alone what another window has saved meanwhile' {
        Save-AppSettings -Settings @{ QuarantineMailbox = 'q@x.test' }
        $script:Tab.TxtAtOnce.Text = '6'
        & $script:Click 'BtnSave'
        "$((Get-AppSettings).QuarantineMailbox) $((Get-AppSettings).MailboxesAtOnce) $($script:Tab.TxtQuarantine.Text)" | Should -Be 'q@x.test 6 q@x.test'
        $script:OpLog[-1] | Should -Be "Settings|settings.json|OK|MailboxesAtOnce: '4' -> '6'"
    }

    It 'opened while the file could not be read: the defaults it shows are not written over the values' {
        Save-AppSettings -Settings @{ QuarantineMailbox = 'q@x.test'; PlanValidMinutes = 30 }
        $script:Held = $true
        $script:RealRead = ${function:Read-SettingsFile}
        Mock Read-SettingsFile { if ($script:Held) { throw (New-Object System.IO.IOException 'in use') }; & $script:RealRead }
        & $script:App.Tabs[0].Shown
        $script:Tab.TxtPlanValid.Text | Should -Be '15'
        $script:Tab.TxtAtOnce.Text = '6'
        & $script:Click 'BtnSave'
        & $script:Say | Should -Be 'Error|Not saved. settings.json cannot be read: in use'
        $script:OpLog.Count | Should -Be 0
        $script:Held = $false
        & $script:Click 'BtnSave'
        "$((Get-AppSettings).QuarantineMailbox) $((Get-AppSettings).PlanValidMinutes) $((Get-AppSettings).MailboxesAtOnce)" | Should -Be 'q@x.test 30 6'
    }

    It 'only the value that could not be used is replaced' {
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        $file = Join-Path $script:AppDataPath 'settings.json'
        [System.IO.File]::WriteAllText($file, '{"PlanValidMinutes":0}')
        & $script:App.Tabs[0].Shown
        [System.IO.File]::WriteAllText($file, '{"PlanValidMinutes":0,"QuarantineMailbox":"q@x.test"}')
        & $script:Click 'BtnSave'
        "$((Get-AppSettings).QuarantineMailbox) $((Get-AppSettings).PlanValidMinutes)" | Should -Be 'q@x.test 15'
    }

    It 'what was typed stays when the tab is opened again' {
        $script:Tab.TxtQuarantine.Text = 'typed'
        Save-AppSettings -Settings @{ LastServer = 'EX7' }
        & $script:App.Tabs[0].Shown
        "$($script:Tab.TxtQuarantine.Text) $($script:Tab.TxtLastServer.Text)" | Should -Be 'typed EX7'
    }

    It 'the EWS address is saved like the others; what is no address is not' {
        $script:Tab.TxtEws.Text = 'http://x/EWS/Exchange.asmx'
        & $script:Click 'BtnSave'
        & $script:Say | Should -BeLike 'Error|Not saved. EWS address:*'
        $script:Tab.TxtEws.Text = 'https://mail.x.test/EWS/Exchange.asmx'
        & $script:Click 'BtnSave'
        (Get-AppSettings).EwsAddress | Should -Be 'https://mail.x.test/EWS/Exchange.asmx'
    }

    It 'every control that does nothing is off, and what is only saved says so' {
        $xml = [xml][System.IO.File]::ReadAllText((Join-Path $script:GuiRoot 'xaml/Settings.xaml'))
        foreach ($c in $xml.SelectNodes("//*[local-name()='Button' or local-name()='TextBox' or local-name()='CheckBox' or local-name()='ListBox']")) {
            $named = $c.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
            if ($named) { $c.GetAttribute('IsEnabled') | Should -Be '' -Because $named }
            else { "$($c.GetAttribute('IsEnabled')) $($c.GetAttribute('ToolTip'))" | Should -Be 'False Not available in this version' -Because $c.OuterXml }
        }
        foreach ($x in @('TxtQuarantine', 'Copies of the messages of a plan are put into this mailbox*'), @('TxtSharedLog', 'Saved, but not used yet*')) {
            $field = $xml.SelectSingleNode("//*[@*[local-name()='Name']='$($x[0])']")
            $field.SelectSingleNode("parent::*/following-sibling::*[1]").GetAttribute('Text') | Should -BeLike $x[1] -Because $x[0]
        }
    }
}

Describe 'The EWS address in Settings' {
    BeforeEach {
        & $script:OpenTab 'Settings'
        $script:Ews = { "$($script:Tab.LblEws.Tag)|$($script:Tab.LblEws.Text)|$($script:Tab.BtnEwsTest.Content)|$($script:Tab.BtnEwsTrust.Visibility)" -replace '\d\d:\d\d:\d\d', 'T' }
        $script:Found = { param([hashtable]$With = @{}) $r = @{ Address = 'https://ex1.x.test/EWS/Exchange.asmx'; Ok = $true; Kind = ''; Code = ''; Text = ''; Ms = 12; ByPin = $false; Thumbprint = 'AB'; Sha256 = 'C' * 64; Tried = @() }; foreach ($k in $With.Keys) { $r[$k] = $With[$k] }; [PSCustomObject]$r }
        $script:Refusal = @{ Ok = $false; Kind = 'Certificate'; Text = 'The certificate is not trusted' }
    }

    It 'is looked for after a Connect and shown; Disconnect takes it away' {
        & $script:Ews | Should -Be '|Not checked yet|Test|Collapsed'
        & $script:Connected
        & $script:Ews | Should -Be 'Busy|Looking for the address|Stop|Collapsed'
        $p = (& $script:LastJob 'EwsCheck').Request
        "$($p.Parameters.Server) '$($p.Parameters.Address)' $($p.AnyConnection)" | Should -Be "EX1 '' False"
        & $script:Bring 'EwsCheck' (& $script:Found @{ Tried = @('ex0: no') })
        & $script:Ews | Should -Be "Ok|Works: https://ex1.x.test/EWS/Exchange.asmx, 12 ms, checked at T`nTried before: ex0: no|Test|Collapsed"
        & $script:Click 'BtnDisconnect'
        & $script:Ews | Should -Be '|Not checked yet. Disconnected|Test|Collapsed'
        $script:App.Ews.Answer | Should -BeNullOrEmpty
    }

    It 'a typed one is checked without a connection, a wrong one is not sent anywhere' {
        & $script:Click 'BtnEwsTest'
        & $script:Ews | Should -Be '|Connect to a server to find the address, or type it here|Test|Collapsed'
        $script:Tab.TxtEws.Text = 'https://a/b'
        & $script:Click 'BtnEwsTest'
        & $script:Ews | Should -BeLike 'Error|EWS address:*'
        & $script:JobCount 'EwsCheck' | Should -Be 0
        $script:Tab.TxtEws.Text = ' https://mail.x.test/EWS/Exchange.asmx '
        & $script:Click 'BtnEwsTest'
        (& $script:LastJob 'EwsCheck').Request.Parameters.Address | Should -Be 'https://mail.x.test/EWS/Exchange.asmx'
        & $script:Fail 'EwsCheck' 'broken'
        & $script:Ews | Should -Be 'Error|Not checked: broken|Test|Collapsed'
    }

    It 'another address in the field: the last answer does not count any more, not for Check rights either' {
        $script:Tab.TxtEws.Text = 'https://mail.x.test/EWS/Exchange.asmx'
        & $script:Click 'BtnEwsTest'
        & $script:Bring 'EwsCheck' (& $script:Found @{ Address = 'https://mail.x.test/EWS/Exchange.asmx'; ByPin = $true })
        # A space is no other address
        $script:Tab.TxtEws.Text = 'https://mail.x.test/EWS/Exchange.asmx '
        $script:App.Ews.Answer | Should -Not -BeNullOrEmpty
        $script:Tab.TxtEws.Text = 'https://other.x.test/EWS/Exchange.asmx'
        & $script:Ews | Should -Be '|Not checked yet: the address was changed|Test|Collapsed'
        & $script:Click 'BtnRights'
        (& $script:LastJob 'Rights').Request.Parameters.EwsAddress | Should -Be ''
        # A check that still runs is for the former address
        & $script:Click 'BtnEwsTest'
        $script:Tab.TxtEws.Text = 'https://third.x.test/EWS/Exchange.asmx'
        & $script:Ews | Should -Be '|Not checked yet: the address was changed|Test|Collapsed'
    }

    It 'the button stops a running check' {
        & $script:Connected
        & $script:Click 'BtnEwsTest'
        & $script:Ews | Should -Be 'Warning|The check was stopped|Test|Collapsed'
        & $script:JobCount 'EwsCheck' | Should -Be 1
    }

    It 'trust: only after a refusal, with both entries in the log, and it can be taken back' {
        & $script:Connected
        & $script:Bring 'EwsCheck' (& $script:Found $script:Refusal)
        & $script:Ews | Should -Be 'Error|Does not work: https://ex1.x.test/EWS/Exchange.asmx. The certificate is not trusted|Test|Visible'
        $script:OpLog = @()
        & $script:Click 'BtnEwsTrust'
        (Get-AppSettings).TrustedCertificates | Should -Be "ex1.x.test|$('C' * 64)"
        $script:OpLog | Should -Be @(foreach ($r in 'STARTED', 'OK') { "Trust certificate|ex1.x.test|$r|SHA-256 $('C' * 64), thumbprint AB" })
        (& $script:LastJob 'EwsCheck').Request.Parameters.Trusted | Should -Be "ex1.x.test|$('C' * 64)"
        & $script:Bring 'EwsCheck' (& $script:Found @{ ByPin = $true })
        & $script:Ews | Should -BeLike 'Warning|Works:*Windows does not trust the certificate of this server, you do. Thumbprint AB|Test|Visible'
        $script:Tab.BtnEwsTrust.Content | Should -Be 'Stop trusting this certificate'
        & $script:Click 'BtnEwsTrust'
        @((Get-AppSettings).TrustedCertificates).Count | Should -Be 0
    }

    It 'no trust without its entry in the log' {
        & $script:Connected
        & $script:Bring 'EwsCheck' (& $script:Found $script:Refusal)
        $script:LogFails = 'STARTED'
        & $script:Click 'BtnEwsTrust'
        & $script:Ews | Should -BeLike 'Error|Not saved. The operator log cannot be written*'
        @((Get-AppSettings).TrustedCertificates).Count | Should -Be 0
    }

    It 'another server that is trusted already stays so' {
        Save-AppSettings -Settings @{ TrustedCertificates = @("ex2.x.test|$('D' * 64)", "ex1.x.test|$('E' * 64)") }
        & $script:Connected
        & $script:Bring 'EwsCheck' (& $script:Found $script:Refusal)
        & $script:Click 'BtnEwsTrust'
        (Get-AppSettings).TrustedCertificates | Should -Be "ex2.x.test|$('D' * 64)", "ex1.x.test|$('C' * 64)"
    }
}

Describe 'Check rights in Settings' {
    BeforeEach {
        & $script:OpenTab 'Settings'
        $script:Rights = { "$($script:Tab.LblRights.Tag)|$($script:Tab.LblRights.Text)|$($script:Tab.BtnRights.Content)" -replace '\d\d:\d\d:\d\d', 'T' }
        $script:RightLines = { @(foreach ($i in 1..5) { $l = $script:Tab["LblRight$i"]; if ("$($l.Visibility)" -eq 'Visible') { "$($l.Tag)|$($l.Text)" } }) -join '; ' }
    }

    It 'asks with the address that works and shows a line for each right' {
        & $script:Connected
        & $script:Click 'BtnRights'
        & $script:Rights | Should -Be 'Warning|Rights not checked: the EWS address is still being checked|Check rights'
        & $script:Bring 'EwsCheck' ([PSCustomObject]@{ Address = 'https://ex1/EWS/Exchange.asmx'; Ok = $true; ByPin = $false; Tried = @() })
        $script:Tab.TxtQuarantine.Text = 'q@x.test'
        & $script:Click 'BtnRights'
        & $script:Rights | Should -Be 'Busy|Checking rights|Stop'
        $p = (& $script:LastJob 'Rights').Request.Parameters
        "$($p.Connected) $($p.Quarantine) $($p.EwsAddress)" | Should -Be 'True q@x.test https://ex1/EWS/Exchange.asmx'
        & $script:Bring 'Rights' @((New-RightRow 'A' Ok 'x'), (New-RightRow 'B' Missing "y`nz"))
        & $script:Rights | Should -Be '|Checked at T|Check rights'
        & $script:RightLines | Should -Be 'Ok|OK - A: x; Error|MISSING - B: y z'
        & $script:Click 'BtnDisconnect'
        & $script:Rights | Should -Be '|Rights: not checked yet. Disconnected|Check rights'
        & $script:RightLines | Should -Be ''
    }

    It 'can be stopped, and a failure is no result' {
        & $script:Click 'BtnRights'; & $script:Click 'BtnRights'
        & $script:Rights | Should -Be 'Warning|Rights: the check was stopped|Check rights'
        & $script:Click 'BtnRights'
        & $script:Fail 'Rights' 'broken'
        & $script:Rights | Should -Be 'Error|Rights not checked: broken|Check rights'
    }
}
