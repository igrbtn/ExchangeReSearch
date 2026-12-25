#Requires -Version 5.1
<#
.SYNOPSIS
    What the account of the operator can do: Check rights of the Settings tab.
.DESCRIPTION
    Looks at the commands of the session, tries a read of the quarantine mailbox, and asks Exchange
    whether it may be written to: nothing is left there. Names of role groups are not asked: a group may have lost its roles. Runs in a job, reads only.
#>

function New-RightRow {
    # State: Ok, Missing (the account has not got it) or Unknown (it could not be checked)
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][ValidateSet('Ok', 'Missing', 'Unknown')][string]$State, [Parameter(Mandatory)][string]$Text)
    [PSCustomObject]@{ Name = $Name; State = $State; Text = $Text }
}

function Get-OperatorRight {
    <#
    .SYNOPSIS
        One row of New-RightRow for each thing the program needs. A missing one says what
        will not work without it.
    .PARAMETER Connected
        Without a session only the read through EWS can be tried.
    .PARAMETER Quarantine
        SMTP address of the quarantine mailbox.
    .PARAMETER EwsAddress
        Without it nothing is read.
    #>
    [CmdletBinding()]
    param([bool]$Connected, [string]$Quarantine, [string]$EwsAddress, [string[]]$Trusted = @())

    $has = { param($Name) [bool](Get-Command -Name $Name -ErrorAction SilentlyContinue) }
    $lists = 'Without it the program cannot list the mailboxes or see their archive and hold, so nothing can be searched in the whole organization. The role View-Only Recipients gives it.'
    $found = $true
    if (-not $Connected) {
        foreach ($name in 'List of mailboxes', 'Message tracking', 'List of Exchange servers') { New-RightRow $name Unknown 'connect to a server first' }
    } else {
        if (-not (& $has 'Get-Mailbox')) { New-RightRow 'List of mailboxes' Missing "no Get-Mailbox. $lists" }
        else {
            try {
                # Everybody has the command for the own mailbox: only a second one proves the right
                if (@(Get-Mailbox -ResultSize 2 -WarningAction SilentlyContinue -ErrorAction Stop).Count -gt 1) { New-RightRow 'List of mailboxes' Ok 'Get-Mailbox shows other mailboxes than the own one. Whether it shows all of them is not checked' }
                else { New-RightRow 'List of mailboxes' Missing "Get-Mailbox shows no mailbox but the own one. $lists" }
                if ($Quarantine) { try { $null = Get-MailboxFact -Identity $Quarantine } catch { $found = $false } }
            } catch { New-RightRow 'List of mailboxes' Unknown "Get-Mailbox failed: $_" }
        }
        if (& $has 'Get-MessageTrackingLog') { New-RightRow 'Message tracking' Ok 'Get-MessageTrackingLog is there' }
        else { New-RightRow 'Message tracking' Missing 'no Get-MessageTrackingLog. Without it the step Delivered to does not work. The role View-Only Recipients gives it.' }
        if (& $has 'Get-ExchangeServer') { New-RightRow 'List of Exchange servers' Ok 'Get-ExchangeServer is there' }
        else { New-RightRow 'List of Exchange servers' Missing 'no Get-ExchangeServer. Without it the program does not know the other servers, so the step Delivered to can ask only the connected one. The role ExchangeReSearch Server List gives it, scripts/New-OperatorRoleGroup.ps1 creates it; searching mailboxes does not need it.' }
    }

    $name = 'Reading mailboxes'
    $write = 'Writing to the quarantine'
    if (-not $Quarantine) { New-RightRow $name Unknown 'no quarantine mailbox is entered: it is the one that is read as a trial'; New-RightRow $write Unknown 'no quarantine mailbox is entered'; return }
    if (-not $EwsAddress) { New-RightRow $name Unknown 'there is no EWS address that works, see EWS address'; New-RightRow $write Unknown 'there is no EWS address that works'; return }
    $r = Test-EwsAddress -Address $EwsAddress -Trusted $Trusted -Mailbox $Quarantine
    if ($r.Ok) { New-RightRow $name Ok "the quarantine mailbox $Quarantine was opened through $EwsAddress" }
    elseif ($r.Code -match '^ErrorImpersonat|^ErrorAccessDenied') {
        New-RightRow $name Missing "$EwsAddress refuses $Quarantine ($($r.Code)). Without it no mailbox can be searched, and nothing can be copied, deleted or restored. The role ApplicationImpersonation gives it, and the quarantine mailbox must be in its scope."
    }
    elseif ($r.Kind -eq 'NoMailbox') { New-RightRow $name Unknown "$EwsAddress has no mailbox $Quarantine that can be opened ($($r.Code)). Correct the address of the quarantine mailbox" }
    else { New-RightRow $name Unknown "$(if (-not $found) { "$Quarantine is not among the mailboxes. " })$EwsAddress`: $($r.Text)" }
    if (-not $r.Ok) { New-RightRow $write Unknown 'the quarantine mailbox could not be opened'; return }
    $may = Get-WriteRight -Connection (New-EwsConnection -Address $EwsAddress -Trusted $Trusted -TimeoutSec 30 -BusyRetries 1 -BusyMaxSec 60) -Mailbox $Quarantine
    New-RightRow $write $may.State $may.Text
}

function Get-RightsView {
    # For the window: a heading and one line per right, each with the Level of its own state
    [CmdletBinding()]
    param([Parameter(Mandatory)][array]$Row, [datetime]$At = (Get-Date))
    $words = @{ Ok = 'OK'; Missing = 'MISSING'; Unknown = 'NOT CHECKED' }
    $levels = @{ Ok = 'Ok'; Missing = 'Error'; Unknown = 'Warning' }
    [PSCustomObject]@{
        Text = "Checked at $($At.ToString('HH:mm:ss'))"
        Line = @(foreach ($r in $Row) { [PSCustomObject]@{ Text = "$($words[$r.State]) - $($r.Name): $(("$($r.Text)" -replace '\s*[\r\n]+\s*', ' ').Trim())"; Level = $levels[$r.State] } })
    }
}
