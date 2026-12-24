# Copied from ExchangeRetry 0.11.2 and cut to what this program has
# A server that goes silent: clean-up of finished jobs outside the thread of the
# window, the real reason of a lost connection, the mark of the window, the operator log

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Views', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'Dialogs', 'Shell') { . (Join-Path $script:RepoRoot "gui/$n.ps1") }

    # A folder like the one Export-PSSession makes
    $script:Module = Join-Path $TestDrive 'ExchangeReSearchRemote-test'
    $null = New-Item -ItemType Directory -Path $script:Module
    Copy-Item (Join-Path $PSScriptRoot 'fixtures/implicit-remoting.psm1') (Join-Path $script:Module 'ExchangeReSearchRemote-test.psm1')

    # Run a job to its end against the played server; the job, with Answer, Failure and Link
    function script:Invoke-Played {
        param([scriptblock]$Code, [hashtable]$Server, [hashtable]$State = @{})
        $script:Out = @{ Answer = $null; Failure = $null; Link = $null }
        Set-AsyncUi -JobEnded { param($Job, $Link) $script:Out.Link = $Link }
        $fake = [hashtable]::Synchronized(@{ Opened = 0; Commands = '' } + $Server)
        $code = [scriptblock]::Create('param($Fake) $global:FakeServer = $Fake; ' + $Code)
        $null = Start-AsyncJob -Name 'played' -ScriptBlock $code -Parameters @{ Fake = $fake } -State $State -OnComplete { param($r) $script:Out.Answer = @($r) } -OnError { param($e) $script:Out.Failure = "$e" }
        $until = (Get-Date).AddSeconds(30)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        $script:Out.Server = $fake
        [PSCustomObject]$script:Out
    }
    function script:Wait-Cleanup {
        $until = (Get-Date).AddSeconds(30)
        while ((Get-AsyncCleanupCount) -gt 0 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 20 }
    }
}

AfterAll {
    Set-AsyncUi
    Set-AsyncExchangeModule -Path $null
}

Describe 'Clean-up of a finished job' {
    BeforeEach {
        Wait-Cleanup
        $script:AsyncJobs.Clear()
        $script:Seen = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        # The session of the job takes 3 s to close, as with a server that is gone
        $script:Slow = {
            param($Seen, $End)
            $global:Seen = $Seen
            function global:Get-PSSession { [PSCustomObject]@{ Name = 'one' } }
            function global:Remove-PSSession { process { Start-Sleep 3; [void]$global:Seen.Add("removed $($_.Name) in $([runspace]::DefaultRunspace.RunspaceStateInfo.State)") } }
            & ([scriptblock]::Create($End))
        }
    }

    It 'does not hold up the thread of the window after <Case>: callback at once, not running, closed later' -TestCases @(
        @{ Case = 'an answer'; End = '1'; Want = 'answer 1' }, @{ Case = 'a failure'; End = 'throw "boom"'; Want = 'error boom' }
    ) {
        $job = Start-AsyncJob -Name 'A' -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = $End } -OnComplete { param($r) [void]$script:Seen.Add("answer $r") } -OnError { param($e) [void]$script:Seen.Add("error $e") }
        $runspace = $job.Runspace
        while (-not $job.AsyncResult.IsCompleted) { Start-Sleep -Milliseconds 20 }
        (Measure-Command { Update-AsyncJobs }).TotalSeconds | Should -BeLessThan 1
        @($script:Seen) | Should -Be @($Want)
        Get-RunningJobCount | Should -Be 0
        Get-AwaitedJobCount | Should -Be 0
        (Measure-Command { $script:Left = Get-AsyncCleanupCount }).TotalSeconds | Should -BeLessThan 1
        $script:Left | Should -Be 1
        # Nobody asks meanwhile: it goes on by itself, also when the window is gone
        Start-Sleep 4
        @($script:Seen)[1] | Should -Be 'removed one in Opened'
        "$($runspace.RunspaceStateInfo.State)" | Should -Be 'Closed'
        Get-AsyncCleanupCount | Should -Be 0
    }

    It 'a job cut off in the middle closes its session as well, after it has stopped' {
        $null = Start-AsyncJob -Name 'A' -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = 'try { [void]$global:Seen.Add("runs"); Start-Sleep 60 } finally { [System.Threading.Thread]::Sleep(1500) }' }
        $until = (Get-Date).AddSeconds(20)
        while ($script:Seen.Count -eq 0 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 20 }
        (Measure-Command { Stop-AppJobs }).TotalSeconds | Should -BeLessThan 1
        Get-RunningJobCount | Should -Be 0
        Stop-AppJobs
        Get-AsyncCleanupCount | Should -Be 1 -Because 'a second call finds nothing to stop'
        Wait-Cleanup
        @($script:Seen) | Should -Be @('runs', 'removed one in Opened')
    }

    It 'the polling drops what is done, a finished job keeps nothing, and the runspaces go at the end' {
        $job = Start-AsyncJob -Name 'A' -ScriptBlock { 1 }
        $until = (Get-Date).AddSeconds(20)
        while (($job.Status -eq 'Running' -or $script:AsyncCleanups.Count -gt 0) -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        $script:AsyncCleanups.Count | Should -Be 0
        foreach ($part in 'Link', 'PowerShell', 'Runspace', 'Result') { $null -eq $job[$part] | Should -BeTrue -Because "$part holds memory" }
        $pool = $script:AsyncCleaner
        Close-AsyncCleaner
        "$($pool.RunspacePoolStateInfo.State)" | Should -Be 'Closed'
        $script:AsyncCleaner | Should -BeNullOrEmpty
        # A later job gets new ones
        $null = Start-AsyncJob -Name 'B' -ScriptBlock { 1 }
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        Wait-Cleanup
        Get-AsyncCleanupCount | Should -Be 0
        Mock Remove-StaleExchangeRemoteModules {}
        Wait-AppJobs
        $script:AsyncCleaner | Should -BeNullOrEmpty -Because 'the end of the window closes them'
    }

    It 'several of them close side by side' {
        foreach ($i in 1..4) { $null = Start-AsyncJob -Name "A$i" -ScriptBlock $script:Slow -Parameters @{ Seen = $script:Seen; End = '1' } }
        $until = (Get-Date).AddSeconds(20)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
        (Measure-Command { Wait-Cleanup }).TotalSeconds | Should -BeLessThan 9
        $script:Seen.Count | Should -Be 4
    }

    It 'at the limit no read and no action starts and the reason is told; a Connect and DNS go on' {
        Reset-AppState; Set-AppConnected -Server 'EX1'
        Mock Start-AsyncJob { 'started' }
        $read = @{ Name = 'Queues'; Slot = 'Queues'; ScriptBlock = {}; Parameters = @{} }
        $act = @{ Name = 'Suspend'; ScriptBlock = {}; Parameters = @{} }
        Mock Get-AsyncCleanupCount { 29 }
        Start-Request -Request $read | Should -Be 'started'
        Mock Get-AsyncCleanupCount { 30 }
        { Start-Request -Request $read } | Should -Throw '30 finished jobs still close*'
        $script:AppState.Requests['Queues'] | Should -Be 1 -Because 'the earlier read is still the current one'
        { Start-Request -Request $act -Stamp (New-RequestStamp) } | Should -Throw '30 finished jobs*'
        Start-Request -Request @{ Name = 'Connect'; Slot = 'Connect'; AnyConnection = $true; ScriptBlock = {}; Parameters = @{} } | Should -Be 'started'
        $script:AsyncCleanupLimit | Should -Be 30
    }
}

Describe 'Why there is no connection' {
    BeforeAll { Set-AsyncExchangeModule -Path $script:Module }
    AfterAll { Set-AsyncExchangeModule -Path $null }

    It 'a server that answers: one session for all commands, nothing sent besides them' {
        $r = Invoke-Played { Get-Mailbox; $null = Get-Mailbox -Server EX1 -ErrorAction Stop; Get-Mailbox } @{}
        $r.Failure | Should -BeNullOrEmpty
        $r.Answer.Count | Should -Be 2
        $r.Server.Opened | Should -Be 1
        $r.Server.Commands | Should -Be 'Get-Mailbox Get-Mailbox Get-Mailbox '
        "$($r.Link.Answered)|$($r.Link.Reason)" | Should -Be 'True|'
    }

    It 'no session: the tab gets the reason of New-PSSession, not that of the module' {
        $r = Invoke-Played { try { Get-Mailbox -ErrorAction Stop } catch { throw "Failed to get mailboxes: EX1: $_" } } @{ Silent = $true }
        $r.Failure | Should -Be 'Failed to get mailboxes: EX1: no connection to the server: [ex1] Connecting to remote server ex1 failed: WinRM cannot complete the operation.'
        $r.Link.Answered | Should -BeFalse
        $r.Link.Reason | Should -BeLike 'no connection to the server:*WinRM*'
    }

    It 'an older transport error is not given as the reason' {
        $r = Invoke-Played {
            Write-Error -ErrorAction SilentlyContinue -ErrorRecord (New-Object System.Management.Automation.ErrorRecord (New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'an older cut'), 'x', 'OpenError', $null)
            Get-Mailbox
        } @{ Quiet = $true }
        $r.Failure | Should -BeLike '*no connection to the server: No session has been associated*'
        $r.Link.Reason | Should -Not -BeLike '*older*'
    }

    It 'the time of the command that got no answer is known, not that of the later ones' {
        $r = Invoke-Played { Start-Sleep -Milliseconds 700; try { Get-Mailbox } catch {}; Start-Sleep -Milliseconds 700; Get-Date; try { Get-Mailbox } catch {} } @{ Silent = $true }
        $r.Link.Asked | Should -BeGreaterThan $script:AsyncJobs[-1].StartTime.AddMilliseconds(600)
        $r.Link.Asked | Should -BeLessThan ([datetime]$r.Answer[0]).AddMilliseconds(-600)
    }

    It 'a job waits for the silent server once, not at every command' {
        $r = Invoke-Played { foreach ($i in 1..5) { try { Get-Mailbox } catch { "$_" } } } @{ Silent = $true; OpenMs = 700 }
        $r.Answer.Count | Should -Be 5
        @($r.Answer | Select-Object -Unique).Count | Should -Be 1
        $job = $script:AsyncJobs[-1]
        $job.Duration.TotalMilliseconds | Should -BeLessThan 2000
    }

    It 'cut during a command, the session <State> after it: not answered, with the reason' -TestCases @(
        @{ State = 'broken'; Breaks = $true }, @{ State = 'seems open'; Breaks = $false }
    ) {
        $r = Invoke-Played { try { Get-Mailbox -ErrorAction Stop } catch { throw "Failed to get mailboxes: EX1: $_" } } @{ Cut = $true; Breaks = $Breaks }
        $r.Failure | Should -BeLike 'Failed to get mailboxes: EX1: *Processing data from remote server*'
        $r.Link.Answered | Should -BeFalse
        $r.Link.Reason | Should -Match 'Processing data from remote server|Broken'
    }

    It 'cut, then answered again in the same job: the last command counts' {
        $r = Invoke-Played { try { Get-Mailbox } catch {}; Get-Mailbox } @{ Cut = $true; Breaks = $true }
        $r.Server.Opened | Should -Be 2
        $r.Link.Answered | Should -BeTrue
    }

    It 'an error the server sends is an answer' {
        $r = Invoke-Played { Get-Mailbox } @{ Refuse = $true }
        $r.Failure | Should -BeLike '*the queue does not exist*'
        $r.Link.Answered | Should -BeTrue
    }

    It 'a job that asks no server says nothing about it' {
        (Invoke-Played { 1 } @{}).Link | Should -BeNullOrEmpty
        Set-AsyncExchangeModule -Path $null
        try { (Invoke-Played { throw 'The RPC server is unavailable' } @{}).Link | Should -BeNullOrEmpty }
        finally { Set-AsyncExchangeModule -Path $script:Module }
    }

    It 'a module without the functions of Export-PSSession stays as it is' {
        $m = New-Module -ScriptBlock { function Get-Thing { 'thing' } }
        $link = @{}
        { Add-ServerSessionCheck -Module $m -Link $link } | Should -Not -Throw
        & $m { Get-Thing } | Should -Be 'thing'
        & $m { Test-Path function:Get-PSImplicitRemotingClientSideParameters } | Should -BeFalse
        Get-ServerLink -Link $link | Should -BeNullOrEmpty
    }
}

Describe 'What a job learned about the server' {
    It 'a session that is <State>, no error noted: <Want>' -TestCases @(@{ State = 'Opened'; Want = 'True|' }, @{ State = 'Broken'; Want = 'False|the session is Broken' }) {
        $r = Get-ServerLink -Link @{ Session = [PSCustomObject]@{ State = $State }; Errors = @() }
        "$($r.Answered)|$($r.Reason)" | Should -Be $Want
    }

    It 'a broken connection is found in <Name>' -TestCases @(
        @{ Name = 'the exception'; Wrap = { param($x) $x } }
        @{ Name = 'a record'; Wrap = { param($x) New-Object System.Management.Automation.ErrorRecord $x, 'JobFailure', 'OpenError', $null } }
        @{ Name = 'the id of a session that could not be disconnected'; Wrap = { param($x) New-Object System.Management.Automation.ErrorRecord (New-Object System.Management.Automation.RuntimeException "$x"), $(if ("$x" -like '*cut*') { 'PowerShellNetworkFailedStartDisconnect,Suspend-Message' } else { 'Other' }), 'OperationStopped', $null } }
        @{ Name = 'the same id inside the exception'; Wrap = { param($x) New-Object System.Management.Automation.RuntimeException 'stopped', $null, (New-Object System.Management.Automation.ErrorRecord (New-Object System.Exception 'stopped'), $(if ("$x" -like '*cut*') { 'PowerShellNetworkFailedStartDisconnect' } else { 'Other' }), 'OperationStopped', $null) } }
        @{ Name = 'an inner exception'; Wrap = { param($x) New-Object System.Exception 'outer', $x } }
        @{ Name = 'the stop of -ErrorAction Stop'; Wrap = { param($x)
            # Its own ErrorRecord carries the cause, its InnerException nothing
            $e = New-Object System.Management.Automation.ActionPreferenceStopException 'stopped'
            $e | Add-Member -NotePropertyName ErrorRecord -NotePropertyValue (New-Object System.Management.Automation.ErrorRecord $x, 'JobFailure', 'OpenError', $null) -Force -PassThru
        } }
    ) {
        Test-ConnectionCut (& $Wrap (New-Object System.Management.Automation.Remoting.PSRemotingTransportException 'cut')) | Should -BeTrue
        Test-ConnectionCut (& $Wrap (New-Object System.InvalidOperationException 'refused')) | Should -BeFalse
    }
}

Describe 'The mark of the connection' {
    BeforeEach {
        Reset-AppState
        Set-AppConnected -Server 'EX1' -Servers 'EX1'
        $script:App = @{ Ui = @{ Shell = @{
            LblConn = [PSCustomObject]@{ Text = 'Connected: EX1'; Tag = 'Ok' }; LblStatus = [PSCustomObject]@{ Text = '' }; LblStatusTime = [PSCustomObject]@{ Text = '' }
            BtnConnect = [PSCustomObject]@{ IsEnabled = $true }; BtnDisconnect = [PSCustomObject]@{ Visibility = 'Visible' }; CmbServer = [PSCustomObject]@{ Text = 'typed' }
            LblRunning = [PSCustomObject]@{ Text = '' }
        } } }
        $script:Ui = $script:App.Ui.Shell
        $script:No = [PSCustomObject]@{ Answered = $false; Reason = "no`r`nanswer" }
        $script:Yes = [PSCustomObject]@{ Answered = $true; Reason = '' }
        $script:NewJob = { param([int]$Sec) @{ StartTime = (Get-Date).AddSeconds($Sec); State = @{ Stamp = New-RequestStamp -Slot 'x' } } }
        $script:Mark = { "$($script:Ui.LblConn.Tag) $($script:Ui.LblConn.Text -replace '\d\d:\d\d:\d\d', 'T')" }
    }

    It 'red when a job got no answer, green after the answer to a later job' {
        $early = & $script:NewJob -30
        Update-ShellLink -Job $early -Link $script:Yes
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        Update-ShellLink -Job (& $script:NewJob -20) -Link $script:No
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
        $script:Ui.LblStatus.Text | Should -Be 'No connection to EX1: no answer'
        # Started before the loss was found: its answer may be older
        Update-ShellLink -Job (& $script:NewJob -1) -Link $script:Yes
        & $script:Mark | Should -BeLike 'Error No connection*'
        # Tells nothing about the server
        Update-ShellLink -Job (& $script:NewJob 1) -Link $null
        & $script:Mark | Should -BeLike 'Error No connection*'
        $since = $script:AppState.LostSince
        Update-ShellLink -Job (& $script:NewJob 1) -Link $script:No
        $script:AppState.LostSince | Should -Be $since -Because 'it is the time of the first failure'
        Update-ShellLink -Job (& $script:NewJob 2) -Link $script:Yes
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        $script:Ui.LblStatus.Text | Should -Be 'The connection to EX1 is back'
        $script:Ui.CmbServer.Text | Should -Be 'typed'
        # A read from before the return that times out only now
        Update-ShellLink -Job $early -Link $script:No
        & $script:Mark | Should -Be 'Ok Connected: EX1'
    }

    It 'a short cut: a read that hung and fails after a later one was answered does not turn it red' {
        $hung = & $script:NewJob -60
        Update-ShellLink -Job (& $script:NewJob -20) -Link $script:Yes
        # An answer to an older job does not move the time back
        Update-ShellLink -Job (& $script:NewJob -90) -Link $script:Yes
        Update-ShellLink -Job $hung -Link $script:No
        & $script:Mark | Should -Be 'Ok Connected: EX1'
        # The same job, but its last command was sent after the answered one began
        Update-ShellLink -Job $hung -Link ([PSCustomObject]@{ Answered = $false; Reason = 'cut'; Asked = (Get-Date).AddSeconds(-10) })
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
    }

    It 'a refused session is no silent server: the words fit both, the reason tells' {
        Update-ShellLink -Job (& $script:NewJob 0) -Link ([PSCustomObject]@{ Answered = $false; Reason = 'no connection to the server: Access is denied.' })
        & $script:Mark | Should -Be 'Error No connection: EX1 (since T)'
        $script:Ui.LblStatus.Text | Should -Be 'No connection to EX1: Access is denied.'
    }

    It 'a job of another connection, and one that needs none, leave the mark alone' {
        $old = & $script:NewJob 0
        Set-AppConnected -Server 'EX2'
        Update-ShellLink -Job $old -Link $script:No
        Update-ShellLink -Job @{ StartTime = Get-Date; State = @{ Stamp = New-RequestStamp -Slot 'Dns' -AnyConnection } } -Link $script:No
        $script:AppState.LostSince | Should -BeNullOrEmpty
        Set-AppDisconnected
        Update-ShellLink -Job (& $script:NewJob 0) -Link $script:No
        $script:AppState.LostSince | Should -BeNullOrEmpty
    }

    It 'while a Connect runs its label stays, and its failure knows of the loss' {
        $script:Ui.BtnConnect.IsEnabled = $false; $script:Ui.LblConn.Text = 'Connecting...'
        Update-ShellLink -Job (& $script:NewJob 0) -Link $script:No
        $script:Ui.LblConn.Text | Should -Be 'Connecting...'
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'r'
        "$($v.Level) $($v.Text)" | Should -Be 'Error No connection: EX1 (connect to bad failed)'
        $script:AppState.SetupError = 'no grid'
        Set-AppConnected -Server 'EX1'
        $script:AppState.LostSince | Should -BeNullOrEmpty
        $script:AppState.SetupError | Should -BeNullOrEmpty -Because 'it belongs to the connection before'
    }

    It 'after the return the label keeps what was incomplete before' {
        $script:AppState.SetupError = 'no grid'
        $v = Get-ConnectionView -Step Back
        "$($v.Level) $($v.Text)" | Should -Be 'Warning Connected: EX1 (setup incomplete: no grid)'
        $v.Server | Should -BeNullOrEmpty -Because 'the operator may be typing another name'
        $script:AppState.SetupError = ''; $script:AppState.ServersError = 'denied'
        (Get-ConnectionView -Step Back).Text | Should -Be 'Connected: EX1 (server list not read)'
    }

    It 'the runner tells the window before the callback, so the reason of the tab is the last word' {
        Set-AsyncExchangeModule -Path $script:Module
        try {
            Connect-ShellJobs
            $script:App.Ui.Shell.TxtJobs = [PSCustomObject]@{}
            $null = Start-AsyncJob -Name 'q' -ScriptBlock { $global:FakeServer = @{ Silent = $true }; Get-Mailbox } -State @{ Stamp = New-RequestStamp -Slot 'Queues' } -OnError {
                param($e) $script:AtCallback = $script:Ui.LblConn.Text; Set-ShellStatus "Queue error: $e"
            }
            $until = (Get-Date).AddSeconds(20)
            while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 20 }
            $script:AtCallback | Should -BeLike 'No connection: EX1*'
            $script:Ui.LblStatus.Text | Should -BeLike 'Queue error: no connection to the server:*'
        } finally { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }
    }
}
