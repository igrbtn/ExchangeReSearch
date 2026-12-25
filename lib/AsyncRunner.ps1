<#
.SYNOPSIS
    Async execution framework of the GUI: jobs in PowerShell runspaces.
.DESCRIPTION
    No controls here. The window gives two scriptblocks to Set-AsyncUi, one that
    writes a log line and one that shows the number of running jobs, and calls
    Update-AsyncJobs periodically from its own thread.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: jobs never load an Exchange snap-in, only the module of the remote session;
    other lib files are loaded into the runspace of a job; a job can be stopped, and a job
    without Exchange commands of its own does not load the module; a stop does not hold the window;
    the files and the module are loaded in the thread of the job, and its runspace is opened ahead.
#>

# --- Job Tracker -------------------------------------------------------------

$script:AsyncJobs = [System.Collections.Generic.List[hashtable]]::new()
$script:AsyncJobId = 0

# Finished jobs whose session and runspace are being closed, and the runspaces that do it.
# Closing waits for a server that went silent, 21 to 42 s a job: never in the UI thread
$script:AsyncCleanups = [System.Collections.Generic.List[hashtable]]::new()
$script:AsyncCleaner = $null
# With so many of them no read and no action is started any more (Start-Request)
$script:AsyncCleanupLimit = 30

# A job has handed over its answer since the caller last set this to false
$script:AsyncAnswered = $false

# How the window shows log lines and the number of running jobs (Set-AsyncUi)
$script:AsyncWriteLog = $null
$script:AsyncShowRunning = $null
$script:AsyncJobEnded = $null

# Last failure reported by Invoke-AsyncPoll
$script:AsyncPollerError = $null

function Set-AsyncUi {
    <#
    .SYNOPSIS
        Connect the job runner to a window. Both scriptblocks run in the thread
        that calls Start-AsyncJob and Update-AsyncJobs; without them nothing is shown.
    .PARAMETER WriteLog
        param([string]$Line): add a line to the job log.
    .PARAMETER ShowRunning
        param([int]$Count): show how many jobs run, 0 hides the indicator.
    .PARAMETER JobEnded
        param($Job, $Link): a job has ended, before its callback runs. Link is what it
        learned about the server (Get-ServerLink) or nothing.
    #>
    [CmdletBinding()]
    param([scriptblock]$WriteLog, [scriptblock]$ShowRunning, [scriptblock]$JobEnded)
    $script:AsyncWriteLog = $WriteLog
    $script:AsyncShowRunning = $ShowRunning
    $script:AsyncJobEnded = $JobEnded
}

function Write-AsyncLog {
    # One line of the job log. A window that cannot show it must not break the job.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('START', 'DONE', 'WARN', 'FAIL', 'ERROR', 'STALE', 'STOP')][string]$Level,
        [Parameter(Mandatory)][AllowEmptyString()][string]$Text
    )
    if (-not $script:AsyncWriteLog) { return }
    try { $null = & $script:AsyncWriteLog ('[{0}] {1,-6} {2}' -f (Get-Date).ToString('HH:mm:ss'), $Level, $Text) } catch {}
}

# Implicit-remoting module exported by Connect-ExchangeRemote. Connect runs in its
# own async runspace, so the GUI passes the path here when Connect completes.
$script:ExchangeRemoteModule = $null

function Set-AsyncExchangeModule {
    [CmdletBinding()]
    param([string]$Path)
    $script:ExchangeRemoteModule = if ($Path) { $Path } else { $null }
}

function Get-AsyncExchangeModule {
    [CmdletBinding()]
    param()
    $script:ExchangeRemoteModule
}

# Values reach the init script as parameters, never spliced into its text: a path
# with any quote character (PowerShell also treats U+2018..U+201B as quotes) or
# a '$' cannot break out of a string literal.
$script:AsyncInitScriptText = @'
param([string]$ExchangeReSearchLibRoot, [string]$ExchangeReSearchWorkDir, [string]$ExchangeReSearchRemoteModule, [hashtable]$ExchangeReSearchLink)
Set-Location -LiteralPath $ExchangeReSearchWorkDir
foreach ($ExchangeReSearchLib in 'Remote.ps1', 'Csv.ps1', 'Settings.ps1', 'Ews.ps1', 'MailboxSearch.ps1', 'Views.ps1', 'Incident.ps1', 'Workers.ps1', 'Tracking.ps1', 'Rights.ps1', 'Journal.ps1', 'Plan.ps1', 'Quarantine.ps1', 'EventLog.ps1', 'Deletion.ps1', 'Verify.ps1', 'Restore.ps1', 'Closing.ps1', 'Report.ps1') {
    . (Join-Path $ExchangeReSearchLibRoot $ExchangeReSearchLib)
}
if ($ExchangeReSearchRemoteModule) {
    # Import the module file, not the folder: Import-Module -Name treats a folder
    # path as a wildcard pattern, so a TEMP path with [ ] would never resolve
    try {
        $ExchangeReSearchModLeaf = Split-Path -Path $ExchangeReSearchRemoteModule -Leaf
        $ExchangeReSearchModFile = $null
        foreach ($ExchangeReSearchExt in '.psd1', '.psm1') {
            $ExchangeReSearchCandidate = Join-Path $ExchangeReSearchRemoteModule ($ExchangeReSearchModLeaf + $ExchangeReSearchExt)
            if (Test-Path -LiteralPath $ExchangeReSearchCandidate -PathType Leaf) { $ExchangeReSearchModFile = $ExchangeReSearchCandidate; break }
        }
        if (-not $ExchangeReSearchModFile) { throw "no $ExchangeReSearchModLeaf.psd1 or .psm1 in the folder" }
        $ExchangeReSearchModule = Import-Module -Name $ExchangeReSearchModFile -DisableNameChecking -PassThru -ErrorAction Stop
        if ($ExchangeReSearchLink) { Add-ServerSessionCheck -Module $ExchangeReSearchModule -Link $ExchangeReSearchLink }
    }
    catch { Write-Error ("Exchange remoting module import failed ($ExchangeReSearchRemoteModule): $_") }
}
'@

function New-AsyncInitScript {
    <#
    .SYNOPSIS
        Init script and its parameters for a job runspace: lib functions plus
        Exchange cmdlets from the implicit-remoting module, also on an Exchange server:
        a snap-in would go past the roles of the operator. A failed import is written to
        the error stream, never swallowed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ScriptRoot,
        [Parameter(Mandatory)][string]$WorkingDirectory,
        [string]$RemoteModule,
        # Of Add-ServerSessionCheck
        [hashtable]$Link
    )

    [PSCustomObject]@{
        Script     = $script:AsyncInitScriptText
        Parameters = @{
            ExchangeReSearchLibRoot      = $ScriptRoot
            ExchangeReSearchWorkDir      = $WorkingDirectory
            ExchangeReSearchRemoteModule = $RemoteModule
            ExchangeReSearchLink         = $Link
        }
    }
}

# Runs the init script in front of the work, in the thread of the job. What failed goes to Said: the error
# stream belongs to the job. One script: a batch of two statements never ends with BeginInvoke (PowerShell 7.6)
$script:AsyncInitCallText = @'
param($ExchangeReSearchInit, $ExchangeReSearchSaid, $ExchangeReSearchWork, $ExchangeReSearchValues)
try {
    $ExchangeReSearchWith = $ExchangeReSearchInit.Parameters
    $ExchangeReSearchBad = @(. ([scriptblock]::Create($ExchangeReSearchInit.Script)) @ExchangeReSearchWith 2>&1 | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] })
    if ($ExchangeReSearchBad.Count) { $ExchangeReSearchSaid.Error = ($ExchangeReSearchBad | ForEach-Object { "$_" }) -join '; ' }
} catch { $ExchangeReSearchSaid.Error = "$_" }
$Error.Clear()
& ([scriptblock]::Create($ExchangeReSearchWork)) @ExchangeReSearchValues
'@

function Add-AsyncWork {
    <#
    .SYNOPSIS
        Give a job its script, with the init script before it. Nothing runs here: loading the files and the
        module took up to 0.6 s, and longer in a window that had been idle, all of it in its thread.
    .PARAMETER Said
        Synchronized. Error: the text when anything failed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][powershell]$PowerShell, [Parameter(Mandatory)]$Init, [Parameter(Mandatory)][hashtable]$Said, [Parameter(Mandatory)][string]$Work, [hashtable]$Values = @{})
    $null = $PowerShell.AddScript($script:AsyncInitCallText).AddArgument($Init).AddArgument($Said).AddArgument($Work).AddArgument($Values)
}

# The runspace for the next job, opened in the background
$script:AsyncSpare = $null

function New-AsyncRunspace {
    # The one that is ready, or a new one when it is not. The next is opened meanwhile
    [CmdletBinding()]
    param()
    $make = { $r = [runspacefactory]::CreateRunspace(); $r.ApartmentState = 'STA'; $r.ThreadOptions = 'ReuseThread'; $r }
    $now = $script:AsyncSpare
    $script:AsyncSpare = $null
    if (-not $now -or "$($now.RunspaceStateInfo.State)" -ne 'Opened') {
        # Still opening: it is kept for the next one
        if ($now -and "$($now.RunspaceStateInfo.State)" -eq 'Opening') { $script:AsyncSpare = $now } elseif ($now) { $now.Dispose() }
        $now = & $make
        $now.Open()
    }
    if (-not $script:AsyncSpare) { $script:AsyncSpare = & $make; $script:AsyncSpare.OpenAsync() }
    $now
}

function Close-AsyncSpare {
    [CmdletBinding()]
    param()
    if ($script:AsyncSpare) { $script:AsyncSpare.Dispose() }
    $script:AsyncSpare = $null
}

function Start-AsyncJob {
    <#
    .SYNOPSIS
        Run a scriptblock asynchronously in a runspace.
        Returns job hashtable with Id, Name, Status, StartTime.
        Update-AsyncJobs, called by the window's timer, runs the completion callbacks.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [hashtable]$Parameters = @{},
        [scriptblock]$OnComplete,
        [scriptblock]$OnError,
        # Values the callbacks need from the caller. Callbacks run later from the
        # poller timer, when the caller's local variables are gone, so they get
        # this hashtable as their second argument: param($result, $state)
        [hashtable]$State = @{},
        # param($state): text when the answer must not be shown any more, nothing
        # when it is still wanted. Asked right before the callback.
        [scriptblock]$StaleReason,
        # Runs instead of OnComplete and OnError for such an answer, same arguments
        [scriptblock]$OnStale,
        # A read that is repeated all the time (Follow): the job log has only its
        # failures, and it does not hold up the auto-refresh
        [switch]$Quiet,
        # Calls no Exchange command, so the module is not loaded
        [switch]$NoExchange
    )

    $script:AsyncJobId++
    $jobId = $script:AsyncJobId

    $runspace = New-AsyncRunspace

    $link = [hashtable]::Synchronized(@{})
    $init = New-AsyncInitScript -Link $link -ScriptRoot $PSScriptRoot -WorkingDirectory $PWD.Path `
        -RemoteModule $(if ($NoExchange) { '' } else { $script:ExchangeRemoteModule })

    $ps = [powershell]::Create()
    $ps.Runspace = $runspace

    $said = [hashtable]::Synchronized(@{ Error = '' })
    Add-AsyncWork -PowerShell $ps -Init $init -Said $said -Work "$ScriptBlock" -Values $Parameters

    $asyncResult = $ps.BeginInvoke()

    $job = @{
        Id          = $jobId
        Name        = $Name
        Status      = 'Running'
        StartTime   = Get-Date
        EndTime     = $null
        Duration    = $null
        PowerShell  = $ps
        AsyncResult = $asyncResult
        Runspace    = $runspace
        Link        = $link
        OnComplete  = $OnComplete
        OnError     = $OnError
        State       = $State
        StaleReason = $StaleReason
        OnStale     = $OnStale
        Quiet       = [bool]$Quiet
        Result      = $null
        Error       = $null
        Init        = $said
        InitError   = $null
        CallbackError = $null
    }

    $script:AsyncJobs.Add($job)

    if (-not $Quiet) { Write-AsyncLog START "#$jobId $Name" }
    Update-AsyncProgress

    return $job
}

function Stop-AsyncJob {
    <#
    .SYNOPSIS
        The operator stops a job: its answer is dropped and no callback runs. Does not wait for
        its end. Returns whether it was running.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Job)
    if ($Job.Status -ne 'Running') { return $false }
    $Job.Status = 'Stopped'
    $Job.EndTime = Get-Date
    $Job.Duration = $Job.EndTime - $Job.StartTime
    Write-AsyncLog STOP "#$($Job.Id) $($Job.Name) ($([math]::Round($Job.Duration.TotalSeconds, 1))s)"
    try { Start-AsyncCleanup -PowerShell $Job.PowerShell -Runspace $Job.Runspace -Stop (Start-PowerShellStop -PowerShell $Job.PowerShell) }
    catch { Write-AsyncLog WARN "#$($Job.Id) $($Job.Name): its session was not closed: $_" }
    $Job.PowerShell = $Job.Runspace = $Job.Link = $Job.AsyncResult = $null
    Update-AsyncProgress
    Clear-CompletedJobs
    $true
}

$script:AsyncCleanupScript = @'
param($PowerShell, $Runspace, $Stop)
if ($Stop) { try { $Stop.Wait() } catch {} }
# The remoting module opened a session in the runspace: closed only together with the
# runspace, it stays in memory for good (about 2 MB and 20 handles per job)
try {
    $PowerShell.Commands.Clear()
    [void]$PowerShell.AddScript('Get-PSSession | Remove-PSSession')
    [void]$PowerShell.Invoke()
} catch {}
try { $PowerShell.Dispose() } catch {}
try { $Runspace.Close() } catch {}
try { $Runspace.Dispose() } catch {}
'@

function Start-PowerShellStop {
    # Stop a pipeline from another thread. BeginStop held the window for up to 2.5 s when a search
    # and the tracking were running (measured with Windows PowerShell 5.1; why, is not known)
    [CmdletBinding()]
    param([Parameter(Mandatory)][powershell]$PowerShell)
    [System.Threading.Tasks.Task]::Run([Action][Delegate]::CreateDelegate([Action], $PowerShell, 'Stop'))
}

function Start-AsyncCleanup {
    <#
    .SYNOPSIS
        Close the session and the runspace of a job in the background. It goes on by
        itself, also when nobody calls Update-AsyncCleanup any more.
    .PARAMETER Stop
        Result of Start-PowerShellStop when the job is cut off.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][powershell]$PowerShell, [Parameter(Mandatory)]$Runspace, $Stop)

    if (-not $script:AsyncCleaner) {
        $script:AsyncCleaner = [runspacefactory]::CreateRunspacePool(1, $script:AsyncCleanupLimit)
        $script:AsyncCleaner.Open()
    }
    $ps = [powershell]::Create()
    $ps.RunspacePool = $script:AsyncCleaner
    [void]$ps.AddScript($script:AsyncCleanupScript).AddArgument($PowerShell).AddArgument($Runspace).AddArgument($Stop)
    $script:AsyncCleanups.Add(@{ PowerShell = $ps; Handle = $ps.BeginInvoke() })
}

function Update-AsyncCleanup {
    # Drop the clean-ups that are done
    [CmdletBinding()]
    param()
    for ($i = $script:AsyncCleanups.Count - 1; $i -ge 0; $i--) {
        $c = $script:AsyncCleanups[$i]
        if (-not $c.Handle.IsCompleted) { continue }
        $script:AsyncCleanups.RemoveAt($i)
        try { [void]$c.PowerShell.EndInvoke($c.Handle) } catch {}
        $c.PowerShell.Dispose()
    }
}

function Get-AsyncCleanupCount {
    # Finished jobs that still close their session
    [CmdletBinding()]
    param()
    Update-AsyncCleanup
    $script:AsyncCleanups.Count
}

function Close-AsyncCleaner {
    # Close the runspaces of the clean-ups. With one still busy this would wait for it
    [CmdletBinding()]
    param()
    if (-not $script:AsyncCleaner -or (Get-AsyncCleanupCount) -gt 0) { return }
    $script:AsyncCleaner.Close()
    $script:AsyncCleaner.Dispose()
    $script:AsyncCleaner = $null
}

function Get-AwaitedJobCount {
    # Running jobs whose answer is still wanted. A dropped one, such as a cancelled
    # Connect waiting for its timeout, must not hold up the auto-refresh, nor a quiet one.
    [CmdletBinding()]
    param()
    @($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' -and -not $_.Quiet -and -not ($_.StaleReason -and "$(& $_.StaleReason $_.State)") }).Count
}

function Invoke-AsyncCallback {
    <#
    .SYNOPSIS
        Run a job callback as & $Callback $Argument $Job.State. An exception in
        the callback is kept on the job and written to the job log instead of
        being dropped: a silent failure here leaves stale data on screen.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Job,
        [Parameter(Mandatory)][scriptblock]$Callback,
        $Argument
    )

    $state = if ($Job.State) { $Job.State } else { @{} }
    try {
        & $Callback $Argument $state
    } catch {
        $Job.CallbackError = "$_ (line $($_.InvocationInfo.ScriptLineNumber))"
        Write-AsyncLog ERROR "#$($Job.Id) $($Job.Name) callback: $($Job.CallbackError)"
    }
}

function Complete-AsyncJob {
    # Hand the answer to its callback, unless it is stale: then only the job log
    # and OnStale hear of it
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Job,
        [scriptblock]$Callback,
        $Argument
    )

    $script:AsyncAnswered = $true
    if ($script:AsyncJobEnded) {
        try { $null = & $script:AsyncJobEnded $Job (Get-ServerLink -Link $Job.Link) }
        catch { Write-AsyncLog ERROR "#$($Job.Id) $($Job.Name) connection: $_" }
    }
    $reason = if ($Job.StaleReason) { "$(& $Job.StaleReason $Job.State)" }
    if ($reason) {
        Write-AsyncLog STALE "#$($Job.Id) $($Job.Name) not shown: $reason"
        $Callback = $Job.OnStale
    }
    if ($Callback) { Invoke-AsyncCallback -Job $Job -Callback $Callback -Argument $Argument }
}

function Update-AsyncJobs {
    <#
    .SYNOPSIS
        Called by the window's timer. Checks all running jobs, invokes callbacks on completion.
        Must be called from the UI thread.
        Order for a finished job: log line, number of running jobs, connection, callback. A
        callback may keep a dialog open, the indicator must not run meanwhile.
    #>
    [CmdletBinding()]
    param()

    for ($i = $script:AsyncJobs.Count - 1; $i -ge 0; $i--) {
        $job = $script:AsyncJobs[$i]
        if ($job.Status -ne 'Running') { continue }

        if ($job.AsyncResult.IsCompleted) {
            $job.InitError = $job.Init.Error
            try {
                $result = $job.PowerShell.EndInvoke($job.AsyncResult)
                $errors = $job.PowerShell.Streams.Error

                $job.EndTime = Get-Date
                $job.Duration = ($job.EndTime - $job.StartTime)

                $resultCount = if ($null -ne $result) { @($result).Count } else { 0 }

                if ($errors.Count -gt 0 -and $resultCount -eq 0) {
                    $job.Status = 'Failed'
                    $job.Error = ($errors | ForEach-Object { $_.ToString() }) -join '; '
                    if ($job.InitError) { $job.Error = "$($job.InitError); $($job.Error)" }

                    Write-AsyncLog FAIL "#$($job.Id) $($job.Name) ($([math]::Round($job.Duration.TotalSeconds, 1))s) $($job.Error)"
                    Update-AsyncProgress

                    Complete-AsyncJob -Job $job -Callback $job.OnError -Argument $job.Error
                } else {
                    # Non-terminating errors with a usable result: complete, but surface a warning
                    $job.Status = 'Completed'
                    $job.Result = $result

                    if ($job.InitError) { Write-AsyncLog WARN "#$($job.Id) $($job.Name) finished despite runspace init error: $($job.InitError)" }
                    if ($errors.Count -gt 0) { Write-AsyncLog WARN "#$($job.Id) $($job.Name): $($errors[0])" }
                    if (-not $job.Quiet) { Write-AsyncLog DONE "#$($job.Id) $($job.Name) ($([math]::Round($job.Duration.TotalSeconds, 1))s)" }
                    Update-AsyncProgress

                    Complete-AsyncJob -Job $job -Callback $job.OnComplete -Argument $result
                }
            }
            catch {
                $job.Status = 'Failed'
                # A job that threw arrives wrapped as 'Exception calling "EndInvoke"...':
                # on a tab that text pushed the reason out of sight
                $ex = $_.Exception
                if ($ex -is [System.Management.Automation.MethodInvocationException] -and $ex.InnerException) { $ex = $ex.InnerException }
                $job.Error = $ex.Message
                if ($job.InitError) { $job.Error = "$($job.InitError); $($job.Error)" }
                $job.EndTime = Get-Date
                $job.Duration = ($job.EndTime - $job.StartTime)

                Write-AsyncLog ERROR "#$($job.Id) $($job.Name): $($job.Error)"
                Update-AsyncProgress

                Complete-AsyncJob -Job $job -Callback $job.OnError -Argument $job.Error
            }
            finally {
                # Release the references, so completed jobs do not hold memory
                try { Start-AsyncCleanup -PowerShell $job.PowerShell -Runspace $job.Runspace }
                catch { Write-AsyncLog WARN "#$($job.Id) $($job.Name): its session was not closed: $_" }
                $job.PowerShell  = $null
                $job.Runspace    = $null
                $job.Link        = $null
                $job.AsyncResult = $null
                $job.Result      = $null
            }

            Clear-CompletedJobs
        }
    }
    Update-AsyncCleanup
}

function Invoke-AsyncPoll {
    # Update-AsyncJobs for a periodic caller: a failure is written to the job log,
    # once per different error, and the polling goes on
    [CmdletBinding()]
    param()
    try { Update-AsyncJobs }
    catch {
        if ("$_" -ne $script:AsyncPollerError) {
            $script:AsyncPollerError = "$_"
            Write-AsyncLog ERROR "job polling: $_"
        }
    }
}

function Update-AsyncProgress {
    # Tell the window how many jobs run now
    if (-not $script:AsyncShowRunning) { return }
    try { $null = & $script:AsyncShowRunning (Get-RunningJobCount) } catch {}
}

function Get-RunningJobCount {
    # @(): a job is a hashtable, .Count of a single one is its number of keys (B8)
    return @($script:AsyncJobs | Where-Object { $_.Status -eq 'Running' }).Count
}

function Clear-CompletedJobs {
    <#
    .SYNOPSIS
        Remove completed/failed jobs from the tracker (keep last 50).
    #>
    $completed = @($script:AsyncJobs | Where-Object { $_.Status -ne 'Running' })
    if ($completed.Count -gt 50) {
        $toRemove = $completed | Select-Object -First ($completed.Count - 50)
        foreach ($j in $toRemove) { $script:AsyncJobs.Remove($j) }
    }
}
