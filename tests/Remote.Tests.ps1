# Copied from ExchangeRetry 0.11.2 and cut to what this program has
BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    . (Join-Path $script:RepoRoot 'lib/Remote.ps1')
}

Describe 'Remote mode: Exchange cmdlets in background jobs' {
    BeforeAll {
        . (Join-Path $script:RepoRoot 'lib/AsyncRunner.ps1')
        $script:LibRoot = Join-Path $script:RepoRoot 'lib'
        $script:WorkDir = [System.IO.Path]::GetTempPath()

        function script:Invoke-InitInRunspace {
            param($Init, [string]$Probe)
            $rs = [runspacefactory]::CreateRunspace()
            $rs.Open()
            $ps = [powershell]::Create()
            $ps.Runspace = $rs
            try {
                $failure = Invoke-AsyncInitScript -PowerShell $ps -Init $Init
                $out = $null
                if ($Probe) { [void]$ps.AddScript($Probe); $out = $ps.Invoke() }
                [PSCustomObject]@{ Failure = $failure; Output = $out }
            } finally {
                $ps.Dispose(); $rs.Dispose()
            }
        }

        # Folder with a module whose Get-Mailbox answers 'from-module'; the folder and
        # module name may carry any characters a user's TEMP path can have
        function script:New-FakeExchangeModule {
            param([string]$Name = "ExRemoteTest-$([guid]::NewGuid())")
            $dir = Join-Path ([System.IO.Path]::GetTempPath()) $Name
            $null = New-Item -ItemType Directory -Path $dir
            $psm1 = Join-Path $dir ((Split-Path $dir -Leaf) + '.psm1')
            [System.IO.File]::WriteAllText($psm1, "function Get-Mailbox { 'from-module' }")
            $dir
        }

        # Poll like the GUI timer until every tracked job has finished
        function script:Wait-AsyncJobs {
            param([int]$TimeoutSec = 60)
            $deadline = (Get-Date).AddSeconds($TimeoutSec)
            do {
                Update-AsyncJobs
                if (-not ($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' })) { return }
                Start-Sleep -Milliseconds 100
            } while ((Get-Date) -lt $deadline)
            throw 'async jobs did not finish in time'
        }
    }

    Context 'Connect-ExchangeRemote' {
        BeforeAll {
            Mock New-PSSession { [PSCustomObject]@{ Name = 'fake' } }
            Mock Import-PSSession {} -RemoveParameterType Session
            Mock Remove-PSSession {} -RemoveParameterType Session
        }

        It 'reports the exported module path, unique per process and connection' {
            Mock Export-PSSession {} -RemoveParameterType Session
            $s = Connect-ExchangeRemote -Server 'ex01.contoso.com'
            $s.Name | Should -Be 'fake'
            $first = Get-ExchangeRemoteModule
            $first.Error | Should -BeNullOrEmpty
            Split-Path $first.Path -Leaf | Should -Match "^ExchangeReSearchRemote-$PID-$(Get-ProcessStartStamp -Id $PID)-[0-9a-f]{12}$"
            Should -Invoke Export-PSSession -Times 1 -ParameterFilter { $CommandName -contains 'Get-ExchangeServer' -and $CommandName -contains 'Get-Mailbox' }

            $null = Connect-ExchangeRemote -Server 'ex02.contoso.com'
            (Get-ExchangeRemoteModule).Path | Should -Not -Be $first.Path
        }

        It 'reports why the module was not exported instead of hiding it' {
            Mock Export-PSSession { throw 'access denied' } -RemoveParameterType Session
            $null = Connect-ExchangeRemote -Server 'ex01.contoso.com'
            $m = Get-ExchangeRemoteModule
            $m.Path | Should -BeNullOrEmpty
            $m.Error | Should -Match 'access denied'
        }

        It 'closes the session when Import-PSSession fails' {
            Mock Import-PSSession { throw 'import broke' } -RemoveParameterType Session
            { Connect-ExchangeRemote -Server 'ex01.contoso.com' } | Should -Throw '*import broke*'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'Open-ExchangeRemoteModule returns the module and servers and closes its session' {
            Mock Export-PSSession {} -RemoveParameterType Session
            Mock Assert-ServerNameKnown {}
            Mock Get-ExchangeServerList { [PSCustomObject]@{ Servers = @('EX01', 'EX02'); Version = 'V'; Error = '' } }
            $r = Open-ExchangeRemoteModule -Server 'ex01.contoso.com'
            $r.ModulePath | Should -Match 'ExchangeReSearchRemote-'
            $r.Servers | Should -Be @('EX01', 'EX02')
            $r.PSObject.Properties.Name | Should -Not -Contain 'Session'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

        It 'Open-ExchangeRemoteModule fails with the reason when the export fails, and closes its session' {
            Mock Export-PSSession { throw 'access denied' } -RemoveParameterType Session
            Mock Assert-ServerNameKnown {}
            { Open-ExchangeRemoteModule -Server 'ex01.contoso.com' } | Should -Throw '*Export-PSSession failed*access denied*'
            Should -Invoke Remove-PSSession -Times 1 -Exactly
        }

    }

    Context 'Remove-ExchangeRemoteModule' {
        It 'deletes a module folder in TEMP' {
            $dir = New-FakeExchangeModule -Name "ExchangeReSearchRemote-$PID-test$([guid]::NewGuid().ToString('N').Substring(0, 8))"
            Remove-ExchangeRemoteModule -Path $dir
            Test-Path -LiteralPath $dir | Should -BeFalse
        }

        It 'accepts a folder that is already gone' {
            { Remove-ExchangeRemoteModule -Path (Join-Path ([System.IO.Path]::GetTempPath()) 'ExchangeReSearchRemote-gone') } | Should -Not -Throw
        }

        It 'refuses a folder that is not an ExchangeReSearch module folder' {
            $dir = New-FakeExchangeModule -Name "NotOurs-$([guid]::NewGuid())"
            try {
                { Remove-ExchangeRemoteModule -Path $dir } | Should -Throw '*Refusing*'
                Test-Path -LiteralPath $dir | Should -BeTrue
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'works when TEMP is a drive root (V6)' {
            $root = [System.IO.Path]::GetPathRoot([System.IO.Path]::GetTempPath())
            $gone = Join-Path $root "ExchangeReSearchRemote-gone-$([guid]::NewGuid().ToString('N'))"
            { Remove-ExchangeRemoteModule -Path $gone -TempRoot $root } | Should -Not -Throw
            { Remove-ExchangeRemoteModule -Path (Join-Path $root 'Other') -TempRoot $root } | Should -Throw '*Refusing*'
        }

        It 'refuses a module folder that is a link and leaves its target alone (V6)' {
            $target = New-FakeExchangeModule -Name "LinkTarget-$([guid]::NewGuid())"
            $link = Join-Path ([System.IO.Path]::GetTempPath()) "ExchangeReSearchRemote-link-$([guid]::NewGuid().ToString('N').Substring(0, 8))"
            $onWindows = [System.Environment]::OSVersion.Platform -eq 'Win32NT'
            $type = if ($onWindows) { 'Junction' } else { 'SymbolicLink' }
            $null = New-Item -ItemType $type -Path $link -Value $target
            try {
                { Remove-ExchangeRemoteModule -Path $link } | Should -Throw '*reparse point*'
                @(Get-ChildItem -LiteralPath $target).Count | Should -Be 1
            } finally {
                if ($onWindows) { cmd /c rmdir "$link" | Out-Null } else { [System.IO.Directory]::Delete($link) }
                Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'refuses an ExchangeReSearchRemote-* folder outside TEMP' {
            $parent = New-FakeExchangeModule -Name "Outer-$([guid]::NewGuid())"
            $dir = Join-Path $parent 'ExchangeReSearchRemote-nested'
            $null = New-Item -ItemType Directory -Path $dir
            try {
                { Remove-ExchangeRemoteModule -Path $dir } | Should -Throw '*Refusing*'
                Test-Path -LiteralPath $dir | Should -BeTrue
            } finally {
                Remove-Item -LiteralPath $parent -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    Context 'Remove-StaleExchangeRemoteModules (V3)' {
        BeforeEach {
            $script:StaleRoot = Join-Path ([System.IO.Path]::GetTempPath()) "StaleTest-$([guid]::NewGuid().ToString('N'))"
            $null = New-Item -ItemType Directory -Path $script:StaleRoot
            $script:MkDir = {
                param([string]$Name)
                $null = New-Item -ItemType Directory -Path (Join-Path $script:StaleRoot $Name)
                $Name
            }
            $script:Hex = { [guid]::NewGuid().ToString('N').Substring(0, 12) }
            # A PID that is not running
            $script:DeadPid = 2147480000
            while (Get-Process -Id $script:DeadPid -ErrorAction SilentlyContinue) { $script:DeadPid++ }
            # A live process of our own that stays alive for the whole test: an
            # arbitrary process of the machine may exit meanwhile (W6)
            $exe = (Get-Process -Id $PID).Path
            $spArgs = @{ FilePath = $exe; ArgumentList = @('-NoProfile', '-NonInteractive', '-Command', 'Start-Sleep -Seconds 120'); PassThru = $true }
            # -WindowStyle exists only on Windows
            if ($env:OS -eq 'Windows_NT') { $spArgs['WindowStyle'] = 'Hidden' }
            $script:Other = Start-Process @spArgs
            $deadline = (Get-Date).AddSeconds(10)
            while (-not (Get-ProcessStartStamp -Id $script:Other.Id) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 100 }
        }
        AfterEach {
            if ($script:Other -and -not $script:Other.HasExited) { $script:Other.Kill() }
            Remove-Item -LiteralPath $script:StaleRoot -Recurse -Force -ErrorAction SilentlyContinue
        }

        It 'removes folders of dead or replaced processes and keeps folders of live ones' {
            $me = Get-ProcessStartStamp -Id $PID
            $dead       = & $script:MkDir "ExchangeReSearchRemote-$($script:DeadPid)-20200101000000-$(& $script:Hex)"
            $deadOld    = & $script:MkDir "ExchangeReSearchRemote-$($script:DeadPid)-$(& $script:Hex)"
            $reusedPid  = & $script:MkDir "ExchangeReSearchRemote-$PID-20000101000000-$(& $script:Hex)"
            $mine       = & $script:MkDir "ExchangeReSearchRemote-$PID-$me-$(& $script:Hex)"
            $liveOther  = & $script:MkDir "ExchangeReSearchRemote-$($script:Other.Id)-$(Get-ProcessStartStamp -Id $script:Other.Id)-$(& $script:Hex)"
            $liveOld    = & $script:MkDir "ExchangeReSearchRemote-$($script:Other.Id)-$(& $script:Hex)"
            $notOurs    = & $script:MkDir 'ExchangeReSearchRemote-handmade'

            $r = Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot
            @($r.Removed) | Sort-Object | Should -Be (@($dead, $deadOld, $reusedPid) | Sort-Object)
            @($r.Failed).Count | Should -Be 0
            $left = @(Get-ChildItem -LiteralPath $script:StaleRoot | ForEach-Object Name)
            $left | Should -Contain $mine
            $left | Should -Contain $liveOther
            $left | Should -Contain $liveOld
            $left | Should -Contain $notOurs
        }

        It 'removes the own folders only with -IncludeCurrentProcess' {
            $mine = & $script:MkDir "ExchangeReSearchRemote-$PID-$(Get-ProcessStartStamp -Id $PID)-$(& $script:Hex)"
            @((Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot).Removed).Count | Should -Be 0
            @((Remove-StaleExchangeRemoteModules -TempRoot $script:StaleRoot -IncludeCurrentProcess).Removed) | Should -Be @($mine)
        }
    }

    Context 'Runspace init script' {
        It 'keeps values out of the script text' {
            $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule 'C:\Temp\Odd''Path$x'
            $init.Script | Should -Not -Match 'Odd'
            $init.Parameters.ExchangeReSearchRemoteModule | Should -Be 'C:\Temp\Odd''Path$x'
            $init.Script | Should -Not -Match 'SilentlyContinue'
        }

        It 'Set-AsyncExchangeModule registers the path for later jobs' {
            Set-AsyncExchangeModule -Path 'C:\Temp\ExchangeReSearchRemote-1-abc'
            Get-AsyncExchangeModule | Should -Be 'C:\Temp\ExchangeReSearchRemote-1-abc'
            Set-AsyncExchangeModule -Path $null
            Get-AsyncExchangeModule | Should -BeNullOrEmpty
        }

        It 'makes module commands available in a fresh runspace' {
            $dir = New-FakeExchangeModule
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Mailbox'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'imports a module from a path with every kind of quote, $ and backtick' {
            # U+0027 and U+2018..U+201B all end a single-quoted string in PowerShell
            $odd = "ExRemote q' " + [char]0x2018 + [char]0x2019 + [char]0x201A + [char]0x201B + ' $x `n ' + [guid]::NewGuid()
            $dir = New-FakeExchangeModule -Name $odd
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $dir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Mailbox; (Get-Location).Path'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
                @($r.Output)[1] | Should -Be $dir
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'imports a module from a path with [ ] that Import-Module -Name would read as a wildcard (V5)' {
            $dir = New-FakeExchangeModule -Name "ExRemote [x] [1] $([guid]::NewGuid())"
            try {
                $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $dir
                $r = Invoke-InitInRunspace -Init $init -Probe 'Get-Mailbox'
                $r.Failure | Should -BeNullOrEmpty
                @($r.Output)[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'returns a visible error when the module cannot be imported, and still loads lib functions' {
            $missing = Join-Path ([System.IO.Path]::GetTempPath()) "NoSuchModule-$([guid]::NewGuid())"
            $init = New-AsyncInitScript -ScriptRoot $script:LibRoot -WorkingDirectory $script:WorkDir -RemoteModule $missing
            $r = Invoke-InitInRunspace -Init $init -Probe "[bool](Get-Command Get-OperatorLog -ErrorAction SilentlyContinue)"
            $r.Failure | Should -Match 'Exchange remoting module import failed'
            $r.Failure | Should -Match ([regex]::Escape($missing))
            @($r.Output)[0] | Should -BeTrue
        }

    }

    Context 'Start-AsyncJob' {
        BeforeEach {
            $script:AsyncJobs.Clear()
            $script:Seen = [System.Collections.Generic.List[object]]::new()
        }
        AfterEach {
            Set-AsyncExchangeModule -Path $null
        }

        It 'a job sees the command of the module registered in the UI scope' {
            $dir = New-FakeExchangeModule
            try {
                Set-AsyncExchangeModule -Path $dir
                $job = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Mailbox } -OnComplete { param($r) $script:Seen.Add($r) }
                $job.InitError | Should -BeNullOrEmpty
                Wait-AsyncJobs
                $job.Status | Should -Be 'Completed'
                @($script:Seen[0])[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }

        It 'a job has no module command when nothing is registered' {
            $job = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Mailbox } -OnError { param($e) $script:Seen.Add($e) }
            Wait-AsyncJobs
            $job.Status | Should -Be 'Failed'
            $script:Seen[0] | Should -Match 'Get-Mailbox'
        }

        It 'passes -State to the callbacks after the caller is gone (V1)' {
            function script:Invoke-FakeClick {
                $identity = 'EX01\7'
                $null = Start-AsyncJob -Name 'RetryQueue' -ScriptBlock { 'ok' } -State @{ Identity = $identity } -OnComplete {
                    param($r, $state)
                    $script:Seen.Add("$($state.Identity)|$r")
                }
                $null = Start-AsyncJob -Name 'Broken' -ScriptBlock { throw 'boom' } -State @{ Identity = $identity } -OnError {
                    param($err, $state)
                    $script:Seen.Add("$($state.Identity)|error")
                }
            }
            Invoke-FakeClick
            Wait-AsyncJobs
            $script:Seen | Should -Contain 'EX01\7|ok'
            $script:Seen | Should -Contain 'EX01\7|error'
        }

        It 'a callback that reads a variable of the finished click handler fails visibly, not silently (N3)' {
            function script:Invoke-OldStyleClick {
                $identity = 'EX01\7'
                Start-AsyncJob -Name 'RetryQueue' -ScriptBlock { 'ok' } -OnComplete {
                    param($r)
                    if (-not $identity) { throw 'identity is empty in the callback' }
                }
            }
            $job = Invoke-OldStyleClick
            Wait-AsyncJobs
            $job.CallbackError | Should -Match 'identity is empty'
        }

        It 'the module path returned by a Connect job reaches the next job (D2 chain)' {
            $dir = New-FakeExchangeModule
            try {
                $null = Start-AsyncJob -Name 'Connect' -ScriptBlock {
                    param($Path)
                    [PSCustomObject]@{ ModulePath = $Path }
                } -Parameters @{ Path = $dir } -OnComplete {
                    param($result)
                    Set-AsyncExchangeModule -Path $result.ModulePath
                    $null = Start-AsyncJob -Name 'Queues' -ScriptBlock { Get-Mailbox } -OnComplete { param($r) $script:Seen.Add($r) }
                }
                Wait-AsyncJobs
                Wait-AsyncJobs
                @($script:AsyncJobs | Where-Object { $_.Name -eq 'Queues' }).Count | Should -Be 1
                @($script:Seen[0])[0] | Should -Be 'from-module'
            } finally {
                Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }
}
