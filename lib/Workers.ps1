#Requires -Version 5.1
<#
.SYNOPSIS
    Several threads inside one job.
.DESCRIPTION
    A job of the window (AsyncRunner.ps1) is one runspace, prepared in the thread of the window.
    What works on many mailboxes or servers at once starts the others here, inside the job, so
    the window does not wait for them, and one Stop ends all.
#>

function Invoke-Worker {
    <#
    .SYNOPSIS
        Run a command of lib/ in this many runspaces and wait for all of them. Throws when one of
        them has failed, after the others have ended.
    .DESCRIPTION
        When the job is stopped, the runspaces are stopped too, and their sessions on the server
        are closed.
    .PARAMETER Parameters
        The same for all: what differs they take from a shared table.
    .PARAMETER Init
        New-AsyncInitScript.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Count, [Parameter(Mandatory)][string]$Command, [Parameter(Mandatory)][hashtable]$Parameters, [Parameter(Mandatory)]$Init)

    $workers = New-Object System.Collections.ArrayList
    $failed = @()
    try {
        for ($i = 0; $i -lt $Count; $i++) {
            $runspace = [runspacefactory]::CreateRunspace()
            $runspace.Open()
            $ps = [powershell]::Create()
            $ps.Runspace = $runspace
            $w = @{ PowerShell = $ps; Runspace = $runspace; Handle = $null }
            $null = $workers.Add($w)
            $with = $Init.Parameters.Clone()
            # What a runspace learns about its session is its own
            $with.ExchangeReSearchLink = [hashtable]::Synchronized(@{})
            $null = $ps.AddScript($Init.Script).AddParameters($with)
            $null = $ps.AddStatement().AddCommand($Command).AddParameters($Parameters)
            $w.Handle = $ps.BeginInvoke()
        }
        foreach ($w in $workers) {
            # In short steps, so that the job can be stopped meanwhile
            while (-not $w.Handle.AsyncWaitHandle.WaitOne(100)) {}
            try {
                $null = $w.PowerShell.EndInvoke($w.Handle)
                foreach ($e in $w.PowerShell.Streams.Error) { $failed += "$e" }
            } catch {
                $e = $_.Exception
                if ($e -is [System.Management.Automation.MethodInvocationException] -and $e.InnerException) { $e = $e.InnerException }
                $failed += $e.Message
            }
        }
    }
    finally {
        $stops = @(foreach ($w in $workers) { if ($w.Handle -and -not $w.Handle.IsCompleted) { @{ PowerShell = $w.PowerShell; Stop = $w.PowerShell.BeginStop($null, $null) } } })
        foreach ($s in $stops) { try { $s.PowerShell.EndStop($s.Stop) } catch {} }
        foreach ($w in $workers) {
            if ($Init.Parameters.ExchangeReSearchRemoteModule) {
                try {
                    $w.PowerShell.Commands.Clear()
                    $null = $w.PowerShell.AddScript('Get-PSSession | Remove-PSSession').Invoke()
                } catch {}
            }
            try { $w.PowerShell.Dispose() } catch {}
            try { $w.Runspace.Dispose() } catch {}
        }
    }
    if ($failed) { throw (@($failed | Select-Object -Unique) -join '; ') }
}
