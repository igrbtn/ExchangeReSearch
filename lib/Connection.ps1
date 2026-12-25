#Requires -Version 5.1
<#
.SYNOPSIS
    Connecting, disconnecting and closing of the window.
.DESCRIPTION
    No controls here. The window gives Start-Connect the scriptblocks that show a
    state, and draws the views of Get-ConnectionView with its own controls and
    colours. Callbacks run after the function that started the job has returned, so
    everything they need travels in the state of the job.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: only a remote session, no Exchange Management Shell and no scope; the first tab
    is Incident; a Connect that cannot be written into the operator log is refused.
#>

function Get-ConnectionView {
    <#
    .SYNOPSIS
        What a window shows for a step of the connection.
    .DESCRIPTION
        Text and Level (Idle, Busy, Ok, Warning, Error) of the connection label,
        Status for the status line, CanConnect and CanDisconnect for the buttons.
        Server is the name to put into the server field, or nothing to leave it.
    .PARAMETER Step
        Connecting, Connected, Failed, SetupFailed (the jobs already go to the new
        server, but the window could not finish), Lost (a job got no answer), Back (a
        later one did) or Disconnected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Connecting', 'Connected', 'Failed', 'SetupFailed', 'Lost', 'Back', 'Disconnected')][string]$Step,
        [string]$Server,
        [string]$Reason
    )

    $s = $script:AppState
    $view = @{ Text = ''; Level = 'Idle'; Status = ''; CanConnect = $true; CanDisconnect = $true; Server = '' }
    switch ($Step) {
        'Connecting' {
            $view.Text = 'Connecting...'
            $view.Level = 'Busy'
            $view.Status = "Connecting to $Server..."
            # Disconnect is there also before the first connection: it cancels a
            # Connect that hangs
            $view.CanConnect = $false
        }
        'Connected' {
            $view.Text = "Connected: $($s.Server)"
            $view.Level = 'Ok'
            if ($s.ServersError) {
                $view.Text += ' (server list not read)'
                $view.Level = 'Warning'
            }
            $view.Status = "Connected to $($s.Server)$(if ($s.Version) { ", $($s.Version)" })"
        }
        'Failed' {
            # An earlier connection, if any, still works (its module stays
            # registered), so say so instead of 'Connection failed' (V2)
            if ($s.Connected) {
                $view.Text = "$(if ($s.LostSince) { 'No connection' } else { 'Connected' }): $($s.Server) (connect to $Server failed)"
                $view.Level = if ($s.LostSince) { 'Error' } else { 'Warning' }
                $view.Server = $s.Server
            } else {
                $view.Text = 'Connection failed'
                $view.Level = 'Error'
                $view.CanDisconnect = $false
            }
            $view.Status = "Connection to $Server failed: $Reason"
        }
        'SetupFailed' {
            # The label follows the module: 'connected to the old one' would be wrong (W6)
            $view.Text = "Connected: $Server (setup incomplete: $Reason)"
            $view.Level = 'Warning'
            $view.Server = $Server
            $view.Status = "Connected to $Server, setup incomplete: $Reason"
        }
        'Lost' {
            # Connect stays possible, and so do the reads: the next one that gets an answer
            # brings the mark back. The server may be silent or may refuse the session: the
            # text fits both, the reason tells
            $view.Text = "No connection: $($s.Server) (since $($s.LostSince.ToString('HH:mm:ss')))"
            $view.Level = 'Error'
            $view.Status = "No connection to $($s.Server): $($Reason -replace '^no connection to the server: ')"
        }
        'Back' {
            $view = Get-ConnectionView -Step $(if ($s.SetupError) { 'SetupFailed' } else { 'Connected' }) -Server $s.Server -Reason $s.SetupError
            # The operator may have typed another name meanwhile
            $view.Server = ''
            $view.Status = "The connection to $($s.Server) is back"
        }
        'Disconnected' {
            $view.Text = 'Disconnected'
            $view.CanDisconnect = $false
            $view.Status = 'Disconnected'
        }
    }
    $view
}

function Start-Connect {
    <#
    .SYNOPSIS
        Connect to a server in a job and tell the window how it went.
    .PARAMETER Log
        param($server, $result, $details): write the outcome into the operator log. When it throws
        the Connect fails.
    .PARAMETER Show
        param($view): draw a view of Get-ConnectionView.
    .PARAMETER OnConnected
        The jobs go to the new server from now on: empty the tabs of the earlier one,
        show the Connected view and read.
    .PARAMETER OnRefused
        param($text): the job itself failed, for a message box.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][scriptblock]$Log,
        [Parameter(Mandatory)][scriptblock]$Show,
        [Parameter(Mandatory)][scriptblock]$OnConnected,
        [Parameter(Mandatory)][scriptblock]$OnRefused
    )

    try { & $Log $Server 'STARTED' '' }
    catch {
        & $Show (Get-ConnectionView -Step Failed -Server $Server -Reason "$_")
        & $OnRefused "Not connected to ${Server}: $_"
        return
    }
    & $Show (Get-ConnectionView -Step Connecting -Server $Server)
    $request = New-ConnectRequest -Server $Server
    try {
        $null = Start-Request -Request $request -State @{ Server = $Server; Log = $Log; Show = $Show; OnConnected = $OnConnected; OnRefused = $OnRefused } -OnStale {
            param($result, $state)
            # Disconnect was pressed meanwhile; nobody else knows this module folder
            Remove-RemoteModuleFolder -Path "$($result.ModulePath)"
            try { & $state.Log $state.Server 'FAILED' 'cancelled by Disconnect' } catch { Write-AsyncLog ERROR "$_" }
        } -OnComplete {
            param($result, $state)
            Complete-Connect -Answer (@($result) | Select-Object -First 1) -State $state
        } -OnError {
            param($err, $state)
            try { & $state.Log $state.Server 'FAILED' "$err" } catch { $err = "$err ($_)" }
            & $state.Show (Get-ConnectionView -Step Failed -Server $state.Server -Reason "$err")
            & $state.OnRefused "Failed to connect to $($state.Server): $err"
        }
    } catch {
        $why = "$_"
        try { & $Log $Server 'FAILED' $why } catch { $why = "$why ($_)" }
        & $Show (Get-ConnectionView -Step Failed -Server $Server -Reason $why)
    }
}

function Complete-Connect {
    # The Connect job has succeeded: switch the jobs to the new server, then the window
    [CmdletBinding()]
    param($Answer, [Parameter(Mandatory)][hashtable]$State)

    $switched = $false
    try {
        # First: a connection that is not in the log must not begin
        & $State.Log $State.Server 'OK' "$($Answer.Version)"
        # The module was exported in the runspace of the Connect job; register it
        # before OnConnected starts the first background jobs
        $oldModule = Get-AsyncExchangeModule
        Set-AsyncExchangeModule -Path $Answer.ModulePath
        Set-AppConnected -Server $State.Server -Servers $Answer.Servers -ServersError $Answer.ServersError -Version $Answer.Version
        # Set-AppConnected has emptied the list; OnConnected draws it
        Set-AppProblem -Tab 'Incident' -Table 'Exchange servers' -At (Get-Date) -Problem @(
            if ($Answer.ServersError) { New-Problem -Kind Failed -Server $State.Server -Text $Answer.ServersError })
        $switched = $true
        if ($oldModule -and $oldModule -ne $Answer.ModulePath) { Remove-RemoteModuleFolder -Path $oldModule }
        if ($Answer.ServersError) {
            Write-AsyncLog WARN "Exchange server list not read: $($Answer.ServersError)"
        }
        & $State.OnConnected
    } catch {
        if ($switched) { $script:AppState.SetupError = "$_" }
        $why = "$_"
        if ($switched) { & $State.Show (Get-ConnectionView -Step SetupFailed -Server $State.Server -Reason $why); return }
        # Nobody else knows the folder of the new module
        if ("$($Answer.ModulePath)" -ne "$(Get-AsyncExchangeModule)") { Remove-RemoteModuleFolder -Path "$($Answer.ModulePath)" }
        & $State.Show (Get-ConnectionView -Step Failed -Server $State.Server -Reason $why)
        & $State.OnRefused "Not connected to $($State.Server): $why"
    }
}

function Stop-Connection {
    # Disconnect: no server and no module any more, a Connect that still runs is cancelled
    [CmdletBinding()]
    param()
    Set-AppDisconnected
    $module = Get-AsyncExchangeModule
    Set-AsyncExchangeModule -Path $null
    Remove-RemoteModuleFolder -Path $module
}

function Remove-RemoteModuleFolder {
    # Delete a remoting module folder; a failure is shown, not fatal
    [CmdletBinding()]
    param([string]$Path)
    if (-not $Path) { return }
    try { Remove-ExchangeRemoteModule -Path $Path }
    catch { Write-AsyncLog WARN "$_" }
}

function Clear-LeftoverModule {
    # Folders of instances that crashed or closed during Connect (V3)
    [CmdletBinding()]
    param()
    try {
        $stale = Remove-StaleExchangeRemoteModules
        foreach ($f in @($stale.Failed)) { Write-AsyncLog WARN "$f" }
    } catch {}
}

function Stop-AppJobs {
    <#
    .SYNOPSIS
        The window closes: stop the jobs, without waiting for them: a job may be inside a call to a server that is silent. The
        window must have stopped its polling before. Wait-AppJobs does the rest when the
        window is gone.
        An action whose outcome is now not known to anybody gets its last entry in the log.
    #>
    [CmdletBinding()]
    param()

    foreach ($job in @($script:AsyncJobs)) {
        if ($job.Status -ne 'Running') { continue }
        $job.Status = 'Stopped'
        if ($job.State -and $job.State.Log) {
            # Cancelled by the operator before, and only not ended yet
            $why = if ($job.StaleReason) { try { "$(& $job.StaleReason $job.State)" } catch { '' } } else { '' }
            if (-not $why) { $why = 'the window was closed before the answer' }
            try { & $job.State.Log $job.State.Server 'FAILED' $why } catch { try { Write-AsyncLog ERROR "$_" } catch {} }
        }
        try { Start-AsyncCleanup -PowerShell $job.PowerShell -Runspace $job.Runspace -Stop (Start-PowerShellStop -PowerShell $job.PowerShell) } catch {}
    }
}

function Wait-AppJobs {
    <#
    .SYNOPSIS
        The window is gone: let the jobs close their sessions on the server, then delete
        the module folders.
    .PARAMETER WaitSec
        For all of them together. A silent server would hold it up for minutes. What is
        not closed by then ends with the process, which waits for calls that cannot be
        interrupted.
    #>
    [CmdletBinding()]
    param([int]$WaitSec = 5)

    $until = (Get-Date).AddSeconds($WaitSec)
    while ((Get-AsyncCleanupCount) -gt 0 -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 50 }
    Close-AsyncCleaner
    Close-AsyncSpare

    # Including the folder of a Connect job that had just exported it (V3)
    Remove-RemoteModuleFolder -Path (Get-AsyncExchangeModule)
    try { [void](Remove-StaleExchangeRemoteModules -IncludeCurrentProcess) } catch {}
}
