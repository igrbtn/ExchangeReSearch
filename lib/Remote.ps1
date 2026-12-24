#Requires -Version 5.1
<#
.SYNOPSIS
    The remote session to Exchange and the module that jobs take its commands from.
.DESCRIPTION
    A remote session is the only way to Exchange. A snap-in would go past the roles of the
    operator, so it is never loaded, not on an Exchange server either.
.NOTES
    Copied from ExchangeRetry 0.11.2 (lib/Core.ps1, the connection)
    Changed: the list of commands and the name of the module folder are parameters, the
    name of the server is looked up before the logon, the job reads the Exchange servers,
    an account without any of the commands is told so.
#>

# First part of the name of the module folders in %TEMP%
$script:RemoteModulePrefix = 'ExchangeReSearchRemote'
# What the program may call. An account that lacks some of them still connects
$script:ExchangeCommands = @('Get-ExchangeServer', 'Get-Mailbox', 'Get-MailboxStatistics', 'Get-MessageTrackingLog')

function Assert-ExchangeServerName {
    <#
    .SYNOPSIS
        Throws unless the value is a plain host name, FQDN or IPv4 address (R15).
        It goes into http://<Server>/PowerShell/, so a slash, port, '@' or space
        would send the Kerberos logon somewhere else than the operator thinks.
    #>
    [CmdletBinding()]
    param([string]$Server)

    $label = '[A-Za-z0-9_]([A-Za-z0-9_-]{0,61}[A-Za-z0-9_])?'
    if ($Server.Length -gt 253 -or $Server -notmatch "\A$label(\.$label)*\z") {
        throw "'$Server' is not a server name: use a host name or FQDN such as ex01.contoso.com, without http://, port or path"
    }
}

function New-ExchangeRemoteModulePath {
    # One folder per process and connection: a second instance connected to another
    # server must not overwrite the module the first one uses. PID and process start
    # time in the name let a later start tell leftovers of a dead process from
    # folders of a live one (Remove-StaleExchangeRemoteModules).
    param([string]$Prefix = $script:RemoteModulePrefix)
    Join-Path ([System.IO.Path]::GetTempPath()) (
        '{0}-{1}-{2}-{3}' -f $Prefix, $PID, (Get-ProcessStartStamp -Id $PID),
        [guid]::NewGuid().ToString('N').Substring(0, 12))
}

function Connect-ExchangeRemote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Server,

        [PSCredential]$Credential,

        [string]$ConfigurationName = 'Microsoft.Exchange',

        [string[]]$CommandName = $script:ExchangeCommands
    )

    Assert-ExchangeServerName -Server $Server
    $session = $null
    $module = $null
    try {
        $sessionParams = @{
            ConfigurationName = $ConfigurationName
            ConnectionUri     = "http://$Server/PowerShell/"
            Authentication    = 'Kerberos'
            ErrorAction       = 'Stop'
        }
        if ($Credential) {
            $sessionParams['Credential'] = $Credential
        }

        $session = New-PSSession @sessionParams

        try { $module = Import-PSSession -Session $session -CommandName $CommandName -DisableNameChecking -AllowClobber -ErrorAction Stop }
        catch {
            if ($_.FullyQualifiedErrorId -notlike 'ErrorNoResultsFromRemoteEnd*') { throw }
            throw "the logon has worked, but this account has no right to any command this program uses ($($CommandName -join ', ')). Add it to the role group of the operators; scripts/New-OperatorRoleGroup.ps1 creates one"
        }

        # Export an implicit-remoting module for async runspaces: the session
        # imported above only exists in this runspace. The exported module reconnects on demand.
        # The GUI runs this inside an async job, so the caller must hand the result
        # of Get-ExchangeRemoteModule back to the UI runspace (Set-AsyncExchangeModule).
        $script:ExchangeRemoteModule = $null
        $script:ExchangeRemoteModuleError = $null
        $modPath = New-ExchangeRemoteModulePath
        try {
            $null = Export-PSSession -Session $session -OutputModule $modPath -CommandName $CommandName `
                -AllowClobber -Force -ErrorAction Stop
            $script:ExchangeRemoteModule = $modPath
        }
        catch {
            $script:ExchangeRemoteModuleError = "Export-PSSession failed, background jobs will not have Exchange cmdlets: $_"
            try { Remove-ExchangeRemoteModule -Path $modPath } catch {}
        }

        return $session
    }
    catch {
        # The caller never gets a session or proxy commands it could remove
        if ($module) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue }
        if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
        throw "Failed to connect to Exchange server '$Server': $_"
    }
}

function Assert-ServerNameKnown {
    # WinRM takes a page of text to say that there is no such name
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)
    try { $null = [System.Net.Dns]::GetHostAddresses($Server) }
    catch { throw "There is no computer with the name '$Server' in DNS. Check the server name." }
}

function Get-ExchangeServerList {
    # Exchange servers of the organization: Servers (names), Version of the connected one,
    # and Error when they were not read, which does not stop a connection
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)
    try {
        if (-not (Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue)) { throw 'this account has no right to Get-ExchangeServer' }
        $all = @(Get-ExchangeServer -ErrorAction Stop)
        $own = @($all | Where-Object { $_.Name -eq $Server -or $_.Fqdn -eq $Server })[0]
        [PSCustomObject]@{ Servers = @($all | ForEach-Object { "$($_.Name)" }); Version = "$($own.AdminDisplayVersion)"; Error = '' }
    } catch { [PSCustomObject]@{ Servers = @(); Version = ''; Error = "$_" } }
}

function Open-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        For the Connect job: exports the implicit-remoting module for the other jobs, reads
        the Exchange servers, then closes its own session (the job runspace is disposed
        right after, so a session handed to the UI would be dead). Throws with the reason
        when the module was not exported: without it no job has Exchange cmdlets.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)

    Assert-ExchangeServerName -Server $Server
    Assert-ServerNameKnown -Server $Server
    $session = Connect-ExchangeRemote -Server $Server
    try {
        $module = Get-ExchangeRemoteModule
        if (-not $module.Path) { throw $module.Error }
        $list = Get-ExchangeServerList -Server $Server
        [PSCustomObject]@{
            ModulePath   = $module.Path
            Servers      = $list.Servers
            ServersError = $list.Error
            Version      = $list.Version
        }
    }
    finally {
        Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }
}

function Get-ProcessStartStamp {
    <#
    .SYNOPSIS
        Start time of a process as yyyyMMddHHmmss (UTC), or $null when the process
        does not exist or its start time cannot be read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Id)

    try { (Get-Process -Id $Id -ErrorAction Stop).StartTime.ToUniversalTime().ToString('yyyyMMddHHmmss') }
    catch { $null }
}

function Remove-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Delete a module folder made by Connect-ExchangeRemote. Refuses any path that
        is not a <Prefix>-* folder directly in %TEMP% (also when TEMP is
        a drive root), and refuses a folder that is a link: removing a junction or
        symlink recursively could delete what it points to.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        # Only tests pass another root
        [string]$TempRoot = [System.IO.Path]::GetTempPath(),
        [string]$Prefix = $script:RemoteModulePrefix
    )

    $withSep = {
        param([string]$p)
        $f = [System.IO.Path]::GetFullPath($p)
        if ($f.EndsWith('\') -or $f.EndsWith('/')) { $f } else { $f + [System.IO.Path]::DirectorySeparatorChar }
    }
    $temp = & $withSep $TempRoot
    $full = [System.IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    $parentDir = [System.IO.Path]::GetDirectoryName($full)
    $parent = if ($parentDir) { & $withSep $parentDir } else { '' }
    $leaf = [System.IO.Path]::GetFileName($full)
    if ($parent -ne $temp -or $leaf -notlike "$Prefix-*") {
        throw "Refusing to remove '$Path': not an ExchangeReSearch module folder in $temp"
    }
    $item = Get-Item -LiteralPath $full -Force -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
        throw "Refusing to remove '$full': it is a link (reparse point), not a module folder"
    }
    try { Remove-Item -LiteralPath $full -Recurse -Force -ErrorAction Stop }
    catch { throw "Failed to remove Exchange module folder '$full': $_" }
}

function Remove-StaleExchangeRemoteModules {
    <#
    .SYNOPSIS
        Delete module folders left in %TEMP% by ExchangeReSearch processes that are
        gone (crashed, or closed while Connect was still running). A folder is
        kept when its process still runs or that cannot be ruled out: same PID
        alive and the start time matches, is unreadable, or the folder name has
        no start time. -IncludeCurrentProcess also removes
        this process's own folders; use it only when no job can still need them.
        Returns Removed (folder names) and Failed (messages).
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeCurrentProcess,
        [string]$TempRoot = [System.IO.Path]::GetTempPath(),
        [string]$Prefix = $script:RemoteModulePrefix
    )

    $removed = [System.Collections.Generic.List[string]]::new()
    $failed  = [System.Collections.Generic.List[string]]::new()
    $myStamp = Get-ProcessStartStamp -Id $PID

    $dirs = @(Get-ChildItem -LiteralPath $TempRoot -Directory -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -like "$Prefix-*" })
    foreach ($dir in $dirs) {
        if ($dir.Name -notmatch "^$([regex]::Escape($Prefix))-(\d+)-(?:(\d{14})-)?[0-9a-f]{12}$") { continue }
        $ownerPid = [int]$Matches[1]
        $stamp = $Matches[2]

        if ($ownerPid -eq $PID -and $stamp -and $stamp -eq $myStamp) {
            if (-not $IncludeCurrentProcess) { continue }
        }
        elseif (Get-Process -Id $ownerPid -ErrorAction SilentlyContinue) {
            $liveStamp = Get-ProcessStartStamp -Id $ownerPid
            if (-not $stamp -or -not $liveStamp -or $liveStamp -eq $stamp) { continue }
            # Same PID, other start time: the PID was reused, the owner is gone
        }

        try {
            Remove-ExchangeRemoteModule -Path $dir.FullName -TempRoot $TempRoot -Prefix $Prefix
            $removed.Add($dir.Name)
        }
        catch { $failed.Add("$_") }
    }

    [PSCustomObject]@{
        Removed = $removed.ToArray()
        Failed  = $failed.ToArray()
    }
}

function Get-ExchangeRemoteModule {
    <#
    .SYNOPSIS
        Result of the last Connect-ExchangeRemote in this runspace: path of the
        exported implicit-remoting module (Path) or why it was not exported (Error).
    #>
    [CmdletBinding()]
    param()

    [PSCustomObject]@{
        Path  = $script:ExchangeRemoteModule
        Error = $script:ExchangeRemoteModuleError
    }
}

function Test-ConnectionCut {
    <#
    .SYNOPSIS
        Whether the error (an ErrorRecord or an exception) says that the connection to
        the server broke while a command ran. An error the server itself sent does not.
        What such a command did on the server is not known.
    #>
    [CmdletBinding()]
    param($ErrorItem)

    $x = $ErrorItem
    for ($depth = 0; $x -and $depth -lt 10; $depth++) {
        # A command whose session could not even be kept as disconnected: a plain
        # RuntimeException, only the id tells
        $id = if ($x -is [System.Management.Automation.ErrorRecord]) { $x.FullyQualifiedErrorId } else { $x.ErrorRecord.FullyQualifiedErrorId }
        if ("$id" -like 'PowerShellNetworkFailedStartDisconnect*') { return $true }
        if ($x -is [System.Management.Automation.ErrorRecord]) { $x = $x.Exception; continue }
        if ($x -is [System.Management.Automation.Remoting.PSRemotingTransportException]) { return $true }
        # -ErrorAction Stop wraps the record of the command
        $x = if ($x -is [System.Management.Automation.ActionPreferenceStopException]) { $x.ErrorRecord } else { $x.InnerException }
    }
    $false
}

function Add-ServerSessionCheck {
    <#
    .SYNOPSIS
        Let the commands of an exported remoting module say why there is no session, and
        keep in -Link what the job learned about the server.
    .DESCRIPTION
        By itself the module reports only 'No session has been associated with this
        implicit remoting module', and every command of a job waits for a silent server
        again. Each command calls Get-PSImplicitRemotingClientSideParameters before it is
        sent; the version put in here opens the session first. An open session is only
        looked at, nothing is sent for that. After a failure the later commands of the
        job fail at once with the same reason. A module without these two functions
        stays as it is.
    .PARAMETER Link
        Filled for Get-ServerLink: Session, Lost (the reason), Asked (when the last command
        began), Errors and Mark (the errors of the runspace, and the newest one then).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Module, [Parameter(Mandatory)][hashtable]$Link)

    $Link.Errors = $global:Error
    & $Module {
        param($Link)
        foreach ($name in 'Get-PSImplicitRemotingSession', 'Get-PSImplicitRemotingClientSideParameters') {
            if (-not (Test-Path -Path "function:$name")) { return }
        }
        $script:ExchangeReSearchLink = $Link
        $script:ExchangeReSearchParameters = ${function:Get-PSImplicitRemotingClientSideParameters}
        function script:Get-PSImplicitRemotingClientSideParameters {
            $link = $script:ExchangeReSearchLink
            if ($link.Lost) { throw $link.Lost }
            $link.Asked = Get-Date
            $newest = if ($global:Error.Count -gt 0) { $global:Error[0] }
            try { $link.Session = Get-PSImplicitRemotingSession -commandName 'Exchange' }
            catch {
                $why = "$_"
                # New-PSSession has written the real reason just before
                foreach ($e in @($global:Error)) {
                    if ([object]::ReferenceEquals($e, $newest)) { break }
                    if ($e -is [System.Management.Automation.ErrorRecord] -and $e.Exception -is [System.Management.Automation.Remoting.PSRemotingTransportException]) { $why = $e.Exception.Message; break }
                }
                $link.Lost = "no connection to the server: $why"
                throw $link.Lost
            }
            $link.Mark = if ($global:Error.Count -gt 0) { $global:Error[0] }
            & $script:ExchangeReSearchParameters @args
        }
    } $Link
}

function Get-ServerLink {
    <#
    .SYNOPSIS
        What a finished job learned about the connection: Answered, and Reason when the
        server did not answer, with Asked, the time of the command that got none. Nothing when the job sent no command through the remoting
        module.
    .PARAMETER Link
        Of Add-ServerSessionCheck. Its runspace must not run any more.
    #>
    [CmdletBinding()]
    param([hashtable]$Link)

    if (-not $Link) { return }
    if ($Link.Lost) { return [PSCustomObject]@{ Answered = $false; Reason = "$($Link.Lost)"; Asked = $Link.Asked } }
    if (-not $Link.Session) { return }
    # Only errors of the last command: after an earlier one the session was opened again
    foreach ($e in @($Link.Errors)) {
        if ([object]::ReferenceEquals($e, $Link.Mark)) { break }
        if (Test-ConnectionCut $e) { return [PSCustomObject]@{ Answered = $false; Reason = "$e"; Asked = $Link.Asked } }
    }
    if ("$($Link.Session.State)" -ne 'Opened') { return [PSCustomObject]@{ Answered = $false; Reason = "the session is $($Link.Session.State)"; Asked = $Link.Asked } }
    [PSCustomObject]@{ Answered = $true; Reason = '' }
}
