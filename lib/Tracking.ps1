#Requires -Version 5.1
<#
.SYNOPSIS
    To whom a message was delivered: message tracking of every Exchange server.
.DESCRIPTION
    Tracking never narrows a search: a message can come into a mailbox without it. It gives an
    order, and the mailboxes that got the message and do not have it any more. A list from which
    a server or a part is missing says so.
#>

# Events of one server that are read at most
$script:TrackingLimit = 5000
# Servers asked at once: each takes a session, and an account has 18
$script:TrackingAtOnce = 4

function Get-TrackingAsk {
    <#
    .SYNOPSIS
        How a condition of New-SearchCondition is asked of message tracking. Returns With (a
        table of parameters), SenderPart (to be compared here), Text (what was asked) and Why
        (nothing can be asked, and the reason).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Condition)
    $c = $Condition
    $r = [PSCustomObject]@{ With = @{}; SenderPart = ''; Text = ''; Why = '' }
    $said = @()
    if ($c.MessageId) { $r.With.MessageId = "<$($c.MessageId)>"; $said += 'this MessageId' }
    else {
        if ($c.Sender -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $r.With.Sender = $c.Sender; $said += 'this sender' }
        elseif ($c.Sender -match '[^\x21-\x7E]') { $r.Why = 'Tracking knows only the address of a sender, not the name. Enter the whole address, or a MessageId'; return $r }
        elseif ($c.Sender -and -not $c.Subject) { $r.Why = 'Tracking needs the whole address of the sender, or a subject, or a MessageId'; return $r }
        elseif ($c.Sender) { $r.SenderPart = $c.Sender; $said += "senders with '$($c.Sender)' in the address" }
        if ($c.Subject) { $r.With.MessageSubject = $c.Subject; $said += 'this subject' }
    }
    if ($r.With.Count -eq 0) { $r.Why = 'Tracking needs a MessageId, a sender or a subject'; return $r }
    # The cmdlet takes the time of this computer
    if ($c.From) { $r.With.Start = $c.From.ToLocalTime() }
    if ($c.Before) { $r.With.End = $c.Before.ToLocalTime() }
    if ($c.From -or $c.Before) { $said += 'this time' }
    $r.Text = "asked for $($said -join ', ')"
    $r
}

function New-TrackingControl {
    # Shared by the threads and the window. By server: State (Waiting, Read or Failed), Error, Limit, Rows
    [CmdletBinding()]
    param([Parameter(Mandatory)][string[]]$Server)
    $control = [hashtable]::Synchronized(@{ Queue = (New-Object System.Collections.Queue); Servers = [ordered]@{}; Done = 0; Stop = $false; Lost = ''; Asked = $null })
    foreach ($s in $Server) {
        if ($control.Servers.Contains($s)) { continue }
        $control.Servers[$s] = [PSCustomObject]@{ Server = $s; State = 'Waiting'; Error = 'The server was not asked to the end'; Limit = $false; Rows = @() }
        $control.Queue.Enqueue($s)
    }
    $control
}

function Read-TrackingLog {
    <#
    .SYNOPSIS
        Deliveries into mailboxes that one server has noted, one row per recipient. Limit tells
        that there are more than were read. Throws when the server does not answer.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [Parameter(Mandatory)]$Ask, [int]$Limit = $script:TrackingLimit)
    $with = $Ask.With
    $warned = @()
    $events = New-Object System.Collections.ArrayList
    # One more than wanted: the cmdlet cuts without a word
    foreach ($e in Get-MessageTrackingLog @with -Server $Server -EventId DELIVER -ResultSize ($Limit + 1) -ErrorAction Stop 3>&1) {
        if ($e -is [System.Management.Automation.WarningRecord]) { $warned += "$e" } else { $null = $events.Add($e) }
    }
    $rows = @(foreach ($e in @($events | Select-Object -First $Limit)) {
        if ($Ask.SenderPart -and "$($e.Sender)".IndexOf($Ask.SenderPart, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        foreach ($to in $e.Recipients) {
            New-DeliveryRow -Recipient "$to" -Time ([datetime]$e.Timestamp).ToLocalTime() -Server $Server -MessageId "$($e.MessageId)" -Sender "$($e.Sender)" -Subject "$($e.MessageSubject)"
        }
    })
    [PSCustomObject]@{ Rows = $rows; Limit = $events.Count -gt $Limit; Warnings = $warned }
}

function Step-TrackingRead {
    # Ask one server after the other until none is left. Several threads run this at once
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Ask, [int]$Limit = $script:TrackingLimit)
    while ($true) {
        $server = Invoke-SearchLocked $Control { if (-not $Control.Stop -and $Control.Queue.Count -gt 0) { $Control.Queue.Dequeue() } }
        if (-not $server) { return }
        $r = [PSCustomObject]@{ Server = $server; State = 'Read'; Error = ''; Limit = $false; Rows = @() }
        try {
            if (-not (Get-Command Get-MessageTrackingLog -ErrorAction SilentlyContinue)) { throw 'this account has no right to Get-MessageTrackingLog' }
            $read = Read-TrackingLog -Server $server -Ask $Ask -Limit $Limit
            $r.Rows = $read.Rows
            $r.Limit = $read.Limit
            if ($read.Warnings) { $r.Error = $read.Warnings -join '; ' }
        } catch {
            $r.State = 'Failed'
            $r.Error = "$_"
            # Tells the window, as a job that has a session of its own does
            if ($global:ExchangeReSearchLink -and $global:ExchangeReSearchLink.Lost) { $Control.Lost = "$($global:ExchangeReSearchLink.Lost)"; $Control.Asked = $global:ExchangeReSearchLink.Asked }
        }
        Invoke-SearchLocked $Control { if (-not $Control.Stop) { $Control.Servers[$server] = $r; $Control.Done++ } }
    }
}

function Read-TrackingServer {
    # Ask all servers of the control. Link is that of the job
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Ask, [Parameter(Mandatory)]$Init, [hashtable]$Link, [int]$Limit = $script:TrackingLimit)
    Invoke-Worker -Count ([math]::Min($script:TrackingAtOnce, $Control.Queue.Count)) -Command 'Step-TrackingRead' -Parameters @{ Control = $Control; Ask = $Ask; Limit = $Limit } -Init $Init
    if ($Link -and $Control.Lost) { $Link.Asked = $Control.Asked; $Link.Lost = $Control.Lost }
}

function Merge-TrackingRow {
    # One row per recipient and message, with the last delivery, in the order of the recipients
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    $all = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($s in @($Control.Servers.Values)) {
        foreach ($r in $s.Rows) {
            $had = $all[$r.RowKey]
            if (-not $had -or $had.Time -lt $r.Time) { $all[$r.RowKey] = $r }
        }
    }
    @($all.Values | Sort-Object -Property Recipient)
}

function New-DeliveryRow {
    # One delivery as the table shows it. Made in the job that reads the log; the window only fills
    # in what the search says about it (Set-DeliveryState)
    [CmdletBinding()]
    param([string]$Recipient, [datetime]$Time, [string]$Server, [string]$MessageId, [string]$Sender, [string]$Subject)
    [PSCustomObject]@{
        RowKey = "$Recipient|$MessageId"; Recipient = $Recipient; State = ''; Server = $Server; Sender = $Sender; Subject = $Subject; MessageId = $MessageId; RowLevel = ''
        Delivered = $Time.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz', [cultureinfo]::InvariantCulture); Time = $Time
    }
}

function Set-DeliveryState {
    <#
    .SYNOPSIS
        Write into each delivery what the search says about it: found, not found in the mailbox,
        or why that is not known. Returns the rows, first the ones that are missing: Rows and
        Missing.
    .DESCRIPTION
        One loop without a call for each row: the thread of the window does this again and again
        while the search runs, and for 5000 rows the calls alone took three seconds.
    .PARAMETER Map
        Addresses of the mailboxes by each of their addresses (Read-MailboxList).
    .PARAMETER ById
        The search was for this very MessageId. Otherwise the message is compared.
    #>
    [CmdletBinding()]
    param([AllowEmptyCollection()][array]$Row = @(), [Parameter(Mandatory)][hashtable]$Map, [hashtable]$Progress, [switch]$ById, [switch]$Running)
    $gone = New-Object System.Collections.ArrayList
    $rest = New-Object System.Collections.ArrayList
    foreach ($d in $Row) {
        $address = $Map[$d.Recipient]
        $r = if ($address -and $Progress) { $Progress[$address] }
        $there = $false
        if ($r -and $r.Found.Count -gt 0) {
            if ($ById) { $there = $true }
            else {
                # The same header first: it saves the call
                foreach ($f in $r.Found) { if ($d.MessageId -and $f.MessageId -eq $d.MessageId) { $there = $true; break } }
                $id = $d.MessageId.Trim('<', '>', ' ')
                if (-not $there -and $id) { foreach ($f in $r.Found) { if (Test-MessageId -Text $f.MessageId -Id $id) { $there = $true; break } } }
            }
        }
        $level = 'Warning'
        $missing = $false
        if ($there) { $text = 'found'; $level = '' }
        elseif (-not $address -or ($Progress -and -not $r)) { $text = 'not among the searched mailboxes' }
        elseif (-not $r -or ($Running -and $r.Kind -eq 'Waiting')) { $text = 'not searched yet'; $level = '' }
        elseif ($r.Kind -eq 'Waiting') { $text = 'the mailbox was not searched' }
        elseif ($r.State -ne 'Checked') { $text = 'the mailbox could not be checked' }
        else { $text = 'delivered, but not found in the mailbox'; $missing = $true }
        $d.State = $text
        $d.RowLevel = $level
        if ($missing) { $null = $gone.Add($d) } else { $null = $rest.Add($d) }
    }
    [PSCustomObject]@{ Rows = @($gone) + @($rest); Missing = $gone.Count }
}

# --- The list of mailboxes ---------------------------------------------------

function Read-MailboxList {
    <#
    .SYNOPSIS
        The mailboxes to search: Rows (Address, HasArchive), Map (their address by each of
        their addresses) and Warnings. Throws when the list was not read to its end.
    .PARAMETER Unit
        Only this organizational unit and those below it.
    .PARAMETER Link
        Of the job: tells whether the connection broke in the middle.
    #>
    [CmdletBinding()]
    param([string]$Unit, [hashtable]$Link)
    if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) { throw 'this account has no right to Get-Mailbox' }
    # Without IgnoreDefaultScope the mailboxes of the other domains of the forest are missing, without a word
    $with = @{ ResultSize = 'Unlimited'; IgnoreDefaultScope = $true; ErrorAction = 'Stop' }
    if ($Unit) { $with.OrganizationalUnit = $Unit }
    $warned = @()
    $rows = New-Object System.Collections.ArrayList
    $map = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($m in Get-Mailbox @with 3>&1) {
        if ($m -is [System.Management.Automation.WarningRecord]) { $warned += "$m"; continue }
        # One without an address is in the list all the same, and cannot be checked
        $address = if ("$($m.PrimarySmtpAddress)") { "$($m.PrimarySmtpAddress)" } else { "$($m.Guid)" }
        $null = $rows.Add([PSCustomObject]@{ Address = $address; HasArchive = "$($m.ArchiveGuid)" -ne [guid]::Empty.ToString() })
        foreach ($a in $m.EmailAddresses) { if ("$a" -match '^smtp:(.+)$') { $map[$Matches[1]] = $address } }
        $map[$address] = $address
    }
    if ($Link) {
        $state = Get-ServerLink -Link $Link
        if ($state -and -not $state.Answered) { throw "the list was not read to its end: $($state.Reason)" }
    }
    [PSCustomObject]@{ Rows = @($rows); Map = $map; Warnings = $warned }
}

function Select-SearchMailbox {
    # The mailboxes of the list without the quarantine: Rows, and Left (its address when it was in the list)
    [CmdletBinding()]
    param([Parameter(Mandatory)]$List, [string]$Quarantine)
    $out = if ($Quarantine) { "$($List.Map[$Quarantine])" } else { '' }
    [PSCustomObject]@{ Rows = @($List.Rows | Where-Object { -not $out -or $_.Address -ne $out }); Left = $out }
}
