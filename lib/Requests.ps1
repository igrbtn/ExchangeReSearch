#Requires -Version 5.1
<#
.SYNOPSIS
    Requests of the GUI: what a job runs.
.DESCRIPTION
    No controls here. A New-...Request function turns the values read from the
    fields of a tab into the job name, its scriptblock and the parameters of that
    scriptblock. The window passes the result to Start-Request with its callbacks.
    The scriptblocks run in a job runspace: they see lib/*.ps1 and Exchange
    cmdlets, nothing of the window.
    Slot names the place on the screen that shows the answer; a later request of
    the same slot replaces an earlier one (AppState.ps1). A request without Slot is
    an action: it changes something on the server, so its outcome always reaches
    the callbacks, and it runs only on the connection it was confirmed for.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: only Start-Request is copied. Actions on mail, and what is written about them,
    come with the first of them.
#>

function Start-Request {
    <#
    .SYNOPSIS
        Run a request in a job. The callbacks of a request with a slot run only when
        its answer is still current, those of an action always.
    .PARAMETER State
        Values the callbacks need from the caller, their second argument. Stamp is
        added to them.
    .PARAMETER Stamp
        For an action: New-RequestStamp from the moment of the click. Throws when the
        connection has changed since.
    .PARAMETER OnStale
        Runs instead of the other callbacks when the answer is not current any more.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Request,
        [scriptblock]$OnComplete,
        [scriptblock]$OnError,
        [scriptblock]$OnStale,
        [hashtable]$State = @{},
        [hashtable]$Stamp
    )

    $job = @{ Name = $Request.Name; ScriptBlock = $Request.ScriptBlock; Parameters = $Request.Parameters; OnComplete = $OnComplete; OnError = $OnError }
    if ($Request.Slot) {
        $Stamp = New-RequestStamp -Slot $Request.Slot -AnyConnection:([bool]$Request.AnyConnection)
        $job['StaleReason'] = { param($state) Get-StaleReason -Stamp $state.Stamp }
        $job['OnStale'] = $OnStale
    } else {
        if (-not $Stamp) { throw "$($Request.Name): an action needs the stamp of its click" }
        $reason = Get-StaleReason -Stamp $Stamp
        if ($reason) { throw "$($Request.Name) not done: $reason" }
    }
    if ($Request.Quiet) { $job['Quiet'] = $true }
    $job['State'] = $State + @{ Stamp = $Stamp }
    try {
        # Each of them holds memory until the silent server is given up. A Connect must stay possible
        if (-not $Request.AnyConnection -and (Get-AsyncCleanupCount) -ge $script:AsyncCleanupLimit) {
            throw "$script:AsyncCleanupLimit finished jobs still close their connection to a server that does not answer; try again in a minute"
        }
        Start-AsyncJob @job
    }
    catch {
        # No job, no answer: the earlier request of the slot is still the current one
        if ($Request.Slot) { Undo-RequestStamp -Stamp $Stamp }
        throw
    }
}

function New-ConnectRequest {
    # Connect to a server. Throws with the reason, so nothing is marked connected when it did not work
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)

    @{
        Name          = "Connect $Server"
        Slot          = 'Connect'
        AnyConnection = $true
        ScriptBlock   = {
            param($Server)
            Open-ExchangeRemoteModule -Server $Server
        }
        Parameters    = @{ Server = $Server }
    }
}

function New-AuditRequest {
    # Read the operator logs. The folder goes along: the job loads lib by itself
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Folder, [int]$Last = 5000)

    @{
        Name          = 'Read the operator log'
        Slot          = 'Audit'
        AnyConnection = $true
        ScriptBlock   = {
            param($Folder, $Last)
            Get-OperatorLog -Folder $Folder -Last $Last
        }
        Parameters    = @{ Folder = $Folder; Last = $Last }
    }
}
