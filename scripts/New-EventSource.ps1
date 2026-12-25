#Requires -Version 5.1
<#
.SYNOPSIS
    Create the source ExchangeReSearch in the Windows Event Log of this computer. Without -Apply it
    only shows what it would do.
.DESCRIPTION
    ExchangeReSearch writes its plans, confirmations and deletions into the log Application, where
    an operator cannot change them. Windows lets only an administrator create the source, once on
    each computer the program is used on. Without it the program works too and says
    "Windows Event Log: not written".

    Run it in Windows PowerShell as administrator. A second run changes nothing.
.PARAMETER Remove
    Take the source away again. The events that were written stay.
.PARAMETER Apply
    Do it.
.EXAMPLE
    .\New-EventSource.ps1 -Apply
#>
[CmdletBinding()]
param([switch]$Remove, [switch]$Apply)

$ErrorActionPreference = 'Stop'
$source = 'ExchangeReSearch'
$log = 'Application'
$key = 'HKLM:\SYSTEM\CurrentControlSet\Services\EventLog'

$there = @(Get-ChildItem -LiteralPath $key -ErrorAction SilentlyContinue | Where-Object { Test-Path -LiteralPath (Join-Path $_.PSPath $source) } | ForEach-Object { $_.PSChildName })
if ($there -and $there -notcontains $log) { throw "The source $source belongs to the log $($there -join ', ') on this computer, not to $log. Nothing was changed." }
if ([bool]$there -ne [bool]$Remove) { "Nothing to do: the source $source is $(if ($there) { "in the log $log already" } else { 'not there' })."; return }
$what = if ($Remove) { "remove the source $source from the log $log" } else { "create the source $source in the log $log" }
if (-not $Apply) { "Would $what. Run it again with -Apply."; return }
$me = New-Object System.Security.Principal.WindowsPrincipal ([System.Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $me.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)) { throw "Only an administrator can $what. Start Windows PowerShell with Run as administrator." }
if ($Remove) { [System.Diagnostics.EventLog]::DeleteEventSource($source) } else { [System.Diagnostics.EventLog]::CreateEventSource($source, $log) }
if ((Test-Path -LiteralPath "$key\$log\$source") -eq [bool]$Remove) { throw "Windows reported no error, but could not $what." }
"Done: $what."
