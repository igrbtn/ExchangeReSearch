#Requires -Version 5.1
<#
.SYNOPSIS
    Plans and deletions in the Windows Event Log, where an operator cannot change them.
.DESCRIPTION
    docs/design.md, section 7. The source is made once by an administrator with
    scripts/New-EventSource.ps1. Without it nothing is written, the window says so, and the work
    goes on: the operator log is the one that has to be written.
#>

$script:EventSource = 'ExchangeReSearch'
$script:EventIds = @{ PLAN = 100; CONFIRMED = 101; DELETED = 102; VERIFIED = 103; RESTORED = 104; CLOSED = 105; ERASED = 106 }
# Windows takes 31839 characters
$script:EventMost = 30000

function Get-EventLogReason {
    # Why nothing can be written, or nothing
    [CmdletBinding()]
    param()
    if ([Environment]::OSVersion.Platform -ne 'Win32NT') { return 'this computer has none' }
    # EventLog.SourceExists looks into the log Security and fails for everybody but administrators
    if (-not (Test-Path -LiteralPath "HKLM:\SYSTEM\CurrentControlSet\Services\EventLog\Application\$script:EventSource")) { return "the source $script:EventSource is missing. An administrator creates it once with scripts\New-EventSource.ps1" }
}

function Write-WindowsEvent {
    <#
    .SYNOPSIS
        One event, or several when the lines do not fit into one. Returns why it was not
        written, or nothing. Never throws: this log stops nobody.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('PLAN', 'CONFIRMED', 'DELETED', 'VERIFIED', 'RESTORED', 'ERASED', 'CLOSED')][string]$Kind, [Parameter(Mandatory)][string]$Text, [AllowEmptyCollection()][string[]]$Line = @(), [switch]$Warning)
    $why = Get-EventLogReason
    if ($why) { return $why }
    try {
        $parts = New-Object System.Collections.ArrayList
        $now = New-Object System.Text.StringBuilder
        foreach ($l in $Line) {
            if ($now.Length + $l.Length + $Text.Length -gt $script:EventMost) { $null = $parts.Add($now.ToString()); $null = $now.Clear() }
            $null = $now.Append("`r`n").Append($l)
        }
        $null = $parts.Add($now.ToString())
        foreach ($p in $parts) { [System.Diagnostics.EventLog]::WriteEntry($script:EventSource, "$Text$p", $(if ($Warning) { 'Warning' } else { 'Information' }), $script:EventIds[$Kind]) }
    } catch { Get-PlainError $_ }
}
