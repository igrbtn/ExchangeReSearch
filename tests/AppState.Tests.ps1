# Copied from ExchangeRetry 0.11.2 and cut to what this program has
# Connection state and stale answers

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Views', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:Read = { param($Value, $Slot = 'Search') @{ Name = "read $Value"; Slot = $Slot; ScriptBlock = { param($V) $V }; Parameters = @{ V = $Value } } }
    $script:Finish = {
        $until = (Get-Date).AddSeconds(60)
        while ((Get-RunningJobCount) -gt 0 -and (Get-Date) -lt $until) { Update-AsyncJobs; Start-Sleep -Milliseconds 50 }
        Get-RunningJobCount | Should -Be 0
    }
}

Describe 'Connection state' {
    BeforeEach { Reset-AppState }

    It 'Connect, a second Connect and Disconnect each start a new generation' {
        $script:AppState.Connected | Should -BeFalse
        Set-AppConnected -Server 'EX1' -Servers 'EX1', 'EX2'
        $script:AppState.Connected | Should -BeTrue
        $script:AppState.Server | Should -Be 'EX1'
        $first = $script:AppState.Generation
        Set-AppConnected -Server 'EX1' -Servers 'EX1'
        $script:AppState.Generation | Should -BeGreaterThan $first
        $second = $script:AppState.Generation
        Set-AppDisconnected
        $script:AppState.Generation | Should -BeGreaterThan $second
        $script:AppState.Connected | Should -BeFalse
        $script:AppState.Server | Should -BeNullOrEmpty
        $script:AppState.Servers.Count | Should -Be 0
    }

    It 'a stamp is current until the connection changes, also to the same server' {
        Set-AppConnected -Server 'EX1'
        $stamp = New-RequestStamp
        Get-StaleReason -Stamp $stamp | Should -BeNullOrEmpty
        Set-AppConnected -Server 'EX1'
        Get-StaleReason -Stamp $stamp | Should -Be 'the window has connected to EX1 again since'
        Set-AppConnected -Server 'EX2'
        Get-StaleReason -Stamp $stamp | Should -Match 'asked for EX1.*connected to EX2$'
        Set-AppDisconnected
        Get-StaleReason -Stamp $stamp | Should -Match 'disconnected'
    }

    It 'a later request replaces the earlier one of its slot only' {
        $a = New-RequestStamp -Slot 'Search'
        $other = New-RequestStamp -Slot 'Report'
        $b = New-RequestStamp -Slot 'Search'
        Get-StaleReason -Stamp $a | Should -Match 'later request'
        Get-StaleReason -Stamp $b | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $other | Should -BeNullOrEmpty
    }

    It 'what asks no Exchange server outlives a connection change; Disconnect cancels a running Connect' {
        $log = New-RequestStamp -Slot 'Audit' -AnyConnection
        $connect = New-RequestStamp -Slot 'Connect' -AnyConnection
        Set-AppConnected -Server 'EX1'
        Get-StaleReason -Stamp $log | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $connect | Should -BeNullOrEmpty
        Set-AppDisconnected
        Get-StaleReason -Stamp $log | Should -BeNullOrEmpty
        Get-StaleReason -Stamp $connect | Should -Be 'cancelled by Disconnect'
    }

}

Describe 'Late answers' {
    BeforeEach { Reset-AppState; $script:Seen = @() }

    It 'of an earlier search is not shown, the last one is' {
        $done = { param($r, $state) $script:Seen += "$r" }
        $null = Start-Request -Request (& $script:Read 'first') -OnComplete $done
        $null = Start-Request -Request (& $script:Read 'second') -OnComplete $done
        & $script:Finish
        $script:Seen | Should -Be @('second')
    }

    It 'of the server connected before is not shown, nor its error; OnStale gets the result' {
        Set-AppConnected -Server 'EX1'
        Mock Write-AsyncLog {}
        $show = { param($r, $state) $script:Seen += "shown $r" }
        $null = Start-Request -Request (& $script:Read 'rows') -OnComplete $show -OnStale { param($r, $state) $script:Seen += "dropped $r" }
        $null = Start-Request -Request @{ Name = 'bad'; Slot = 'Report'; ScriptBlock = { throw 'timed out' }; Parameters = @{} } -OnComplete $show -OnError $show
        Set-AppConnected -Server 'EX2'
        & $script:Finish
        $script:Seen | Should -Be @('dropped rows')
        Should -Invoke Write-AsyncLog -Times 2 -Exactly -ParameterFilter { $Level -eq 'STALE' }
    }

    It 'of an action always reaches its callback' {
        Set-AppConnected -Server 'EX1'
        $null = Start-Request -Request @{ Name = 'act'; ScriptBlock = { 'OK' }; Parameters = @{} } -Stamp (New-RequestStamp) -OnComplete { param($r, $state) $script:Seen += "$r $(Get-StaleReason -Stamp $state.Stamp)" }
        Set-AppDisconnected
        & $script:Finish
        $script:Seen | Should -BeLike 'OK *disconnected'
    }

    It 'an action confirmed for an earlier connection does not start' {
        Mock Start-AsyncJob {}
        $act = @{ Name = 'act'; ScriptBlock = { 'OK' }; Parameters = @{} }
        Set-AppConnected -Server 'EX1'
        $stamp = New-RequestStamp
        Set-AppConnected -Server 'EX2'
        { Start-Request -Request $act -Stamp $stamp } | Should -Throw '*not done*EX1*EX2*'
        { Start-Request -Request $act } | Should -Throw '*stamp*'
        Should -Invoke Start-AsyncJob -Times 0 -Exactly
    }

    It 'every request has a slot of its own' {
        $text = Get-Content (Join-Path $script:RepoRoot 'lib/Requests.ps1') -Raw
        $functions = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -like 'New-*Request' }, $true)
        $slots = foreach ($f in $functions) { "$([regex]::Match($f.Extent.Text, '(?m)^\s+Slot\s+= (.+)$').Groups[1].Value)" }
        $slots -join ' ' | Should -Be "'Connect' 'Audit' 'EwsCheck' 'Rights' 'MailboxList' 'Search' 'OneMailbox' 'Tracking' 'SearchExport' 'IncidentList' 'IncidentOpen' 'Plan' 'PlanExport' 'CopyCheck'  'CopyExport' 'DeleteCheck'   'RestoreChoice' 'RestoreCheck'  'RestoreExport' 'EraseChoice' 'EraseCheck'  'EraseExport' 'Report' 'DeleteExport'" -Because 'the copy, the deletion, the check after it, the restore and the erasing have none: what came of it always reaches the window'
    }
}

Describe 'Connect' {
    BeforeEach { Reset-AppState }

    It 'a failure keeps the earlier connection, and says Connection failed without one' {
        . (Join-Path $script:RepoRoot 'lib/Connection.ps1')
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'no answer'
        "$($v.Text)|$($v.CanConnect)" | Should -Be 'Connection failed|True'
        Set-AppConnected -Server 'EX1'
        $generation = $script:AppState.Generation
        $v = Get-ConnectionView -Step Failed -Server 'bad' -Reason 'no answer'
        "$($v.Text)|$($v.Server)" | Should -Be 'Connected: EX1 (connect to bad failed)|EX1'
        $script:AppState.Generation | Should -Be $generation
    }
}
