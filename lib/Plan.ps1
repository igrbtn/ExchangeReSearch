#Requires -Version 5.1
<#
.SYNOPSIS
    The plan of a deletion: exactly these messages, and until when it may be used. And what
    the folders of incidents tell after a restart.
.DESCRIPTION
    docs/design.md, section 4. A plan is made once and never changed: another choice makes
    another plan. Nothing here copies or deletes anything.
    The SHA-256 of a plan finds a damaged or an edited file. It is no proof of who wrote it:
    whoever can write the folder can write a new sum too.
#>

$script:ProgramVersion = '2.0.0-alpha7'
# Properties of this many mailboxes are read one by one, of more with the whole list
$script:PlanSingleReads = 50
# The clock may be corrected a little while a plan is valid
$script:PlanClockSec = 60
$script:PlanCut = 'the last entry of its journal was written only in part'
# Kinds of a line without its end that may have ended the plan. CUT stands for an earlier one
$script:MayExpire = 'EXPIRED', 'CUT', ''

function Get-OperatorName {
    # Of the logon, not of the environment, which anybody can set
    [CmdletBinding()]
    param()
    "$([Environment]::UserDomainName)\$([Environment]::UserName)"
}

function Get-UptimeSec {
    # Runs on when the clock is set back, and starts anew with the computer
    [CmdletBinding()]
    param()
    [math]::Round([System.Diagnostics.Stopwatch]::GetTimestamp() / [System.Diagnostics.Stopwatch]::Frequency, 1)
}

# --- Conditions in a file ----------------------------------------------------

function ConvertTo-ConditionFact {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Condition, [string]$Unit)
    [ordered]@{
        messageId = "$($Condition.MessageId)"; sender = "$($Condition.Sender)"; subject = "$($Condition.Subject)"
        from = "$(Format-UtcTime $Condition.From)"; before = "$(Format-UtcTime $Condition.Before)"
        attachment = $(if ($null -eq $Condition.HasAttachment) { '' } else { "$([bool]$Condition.HasAttachment)" }); unit = $Unit
    }
}

function ConvertFrom-ConditionFact {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Fact)
    $c = @{ MessageId = "$($Fact.messageId)"; Sender = "$($Fact.sender)"; Subject = "$($Fact.subject)"; From = $null; Before = $null; HasAttachment = $null; MeetingKey = @() }
    if ("$($Fact.from)") { $c.From = ConvertTo-UtcTime $Fact.from }
    if ("$($Fact.before)") { $c.Before = ConvertTo-UtcTime $Fact.before }
    if ("$($Fact.attachment)") { $c.HasAttachment = "$($Fact.attachment)" -eq 'True' }
    $c
}

function Get-ConditionKey {
    # The same text for the same conditions, to compare them
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Fact)
    @(foreach ($name in 'messageId', 'sender', 'subject', 'from', 'before', 'attachment', 'unit') { $v = $Fact.$name; "$name=$(if ($v -is [datetime]) { Format-UtcTime $v } else { $v })" }) -join "`n"
}

# --- May it be used ----------------------------------------------------------

function Get-PlanReason {
    <#
    .SYNOPSIS
        Why a plan is out of date, or nothing. The file itself is checked by Test-IncidentFile.
    .PARAMETER Fact
        Facts of the plan.
    .PARAMETER Uptime
        Get-UptimeSec of now. The longer one of the two times counts, so a clock that was set
        back gives no more time.
    .PARAMETER Server
        The server the window is connected to; empty without a connection.
    .PARAMETER Condition
        Get-ConditionKey of what is asked for now; empty when that is not known.
    .PARAMETER Quarantine
        The quarantine mailbox as it is set now. Left out when that is not known.
    .PARAMETER Begun
        Copies of it are made already. Its time is over for a beginning only, all else still counts.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Fact, [Parameter(Mandatory)][datetime]$Now, [Parameter(Mandatory)][double]$Uptime,
        [Parameter(Mandatory)][string]$Computer, [Parameter(Mandatory)][string]$Operator, [string]$Server, [string]$Ews, [string]$Condition, [string]$Quarantine, [switch]$Begun
    )
    $made = ConvertTo-UtcTime $Fact.made
    $until = ConvertTo-UtcTime $Fact.until
    if ($null -eq $made -or $null -eq $until -or $until -le $made -or $Fact.uptime -isnot [ValueType]) { return 'it does not say until when it is valid' }
    if ($Operator -ne "$($Fact.operator)") { return "it was made by $($Fact.operator), and you are $Operator" }
    if ($Computer -ne "$($Fact.computer)") { return "it was made on the computer $($Fact.computer), and this is $Computer" }
    if (-not $Begun) {
        $byClock = ($Now.ToUniversalTime() - $made).TotalSeconds
        $byUptime = $Uptime - [double]$Fact.uptime
        if ([math]::Max($byClock, $byUptime) -ge ($until - $made).TotalSeconds) { return "it was valid until $($until.ToLocalTime().ToString('HH:mm', [cultureinfo]::InvariantCulture))" }
        # The second: it was started after the plan was made
        if ($byUptime -lt 0 -or $byClock -ge $Uptime) { return 'the computer was started again since it was made' }
        if ([math]::Abs($byClock - $byUptime) -gt $script:PlanClockSec) { return 'the clock of this computer was changed since it was made' }
    }
    if ($Server -and $Server -ne "$($Fact.server)") { return "the window is connected to $Server, and it was made on $($Fact.server)" }
    if ($Ews -and $Ews -ne "$($Fact.ews)") { return "mailboxes are read through $Ews now, and it was made through $($Fact.ews)" }
    if ($Condition -and $Condition -cne (Get-ConditionKey $Fact.condition)) { return 'the conditions of the search were changed' }
    # A plan could take mail out of the quarantine itself, or copy into another one than it says
    if ($PSBoundParameters.ContainsKey('Quarantine') -and $Quarantine -ne "$($Fact.quarantine)") { return "the quarantine mailbox is $(if ($Quarantine) { $Quarantine } else { 'not set' }) now, and it was $(if ("$($Fact.quarantine)") { $Fact.quarantine } else { 'not set' })" }
}

function Get-PlanState {
    # Rows Plan ready and Plan expired of docs/design.md, section 3
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Fact, [string]$Reason)
    if ($Reason) { return [PSCustomObject]@{ State = 'Plan expired'; Text = "The plan is out of date: $Reason. Search again"; Level = 'Warning' } }
    $until = (ConvertTo-UtcTime $Fact.until).ToLocalTime().ToString('HH:mm', [cultureinfo]::InvariantCulture)
    # Something may be left when all of this is deleted: not all is well
    $c = $Fact.counts
    $open = $c.notRead -or $c.heldBack -or $c.leftOut -or $c.notMail -or $c.calendarHeld -or $c.copies -or "$($Fact.doubt)"
    [PSCustomObject]@{ State = 'Plan ready'; Text = "$(Format-Count $Fact.counts.messages message) in $(Format-Count $Fact.counts.mailboxes mailbox). Valid until $until"; Level = $(if ($open) { 'Warning' } else { 'Working' }) }
}

# --- How old a search is -----------------------------------------------------

function Get-SearchAge {
    <#
    .SYNOPSIS
        Age of what a search has found: Began and Seconds of the oldest part that is still in
        use, and Wrong, why it cannot be told. Nothing when no mailbox was read.
    .DESCRIPTION
        Counted from the beginning of a part: its first mailbox was read then. Continue reads
        only what is open, so results of several times stand side by side. The longer one of the
        two times counts, as for a plan.
    .PARAMETER Parts
        By the number of the search: search, started, uptime (of the start), ended and computer.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Parts, [datetime]$Now = [datetime]::UtcNow, [double]$Uptime = (Get-UptimeSec))
    $used = @{}
    foreach ($r in $Progress.Values) { if ($r.State -eq 'Checked' -or $r.Found) { $used["$($r.Part)"] = $true } }
    $utc = $Now.ToUniversalTime()
    # When this computer was started, as its clock has it now
    $boot = $utc.AddSeconds(-$Uptime)
    $age = $null
    foreach ($key in $used.Keys) {
        $part = $Parts[$key]
        $began = if ($part) { ConvertTo-UtcTime $part.started }
        $ended = if ($part) { ConvertTo-UtcTime $part.ended }
        if ($null -eq $began -or $null -eq $ended -or $part.uptime -isnot [ValueType]) { return [PSCustomObject]@{ Began = $null; Seconds = 0; Wrong = 'when a part of this search was made is not known' } }
        $sec = $byClock = ($utc - $began).TotalSeconds
        $changed = ($utc - $ended).TotalSeconds -lt -$script:PlanClockSec
        if ("$($part.computer)" -eq [Environment]::MachineName) {
            $byUptime = $Uptime - [double]$part.uptime
            # Started again after the part has ended: only the clock is left. Else both times have to agree
            if ($boot -lt $ended) {
                if ([math]::Abs($byClock - $byUptime) -gt $script:PlanClockSec) { $changed = $true }
                $sec = [math]::Max($byClock, $byUptime)
            }
        }
        if ($changed) { return [PSCustomObject]@{ Began = $began; Seconds = $sec; Wrong = 'the clock of this computer was changed since the search' } }
        if ($null -eq $age -or $sec -gt $age.Seconds) { $age = [PSCustomObject]@{ Began = $began; Seconds = $sec; Wrong = '' } }
    }
    $age
}

function Assert-SearchAge {
    # Get-SearchAge of a search that is young enough for a plan. Throws when it is not
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Parts, [Parameter(Mandatory)][int]$Hours)
    $age = Get-SearchAge -Progress $Progress -Parts $Parts
    if (-not $age) { throw 'No mailbox was read. Search again' }
    if ($age.Wrong) { throw "How old this search is cannot be told: $($age.Wrong). Search again" }
    if ($age.Seconds -ge $Hours * 3600) { throw "$(if ($Parts.Count -gt 1) { 'The oldest part of this search' } else { 'This search' }) began at $(Format-LocalTime $age.Began), and a plan needs one that began less than $(Format-Count $Hours hour) ago. Search again. If a search itself takes that long, raise this limit in Settings: Search for a plan begun at most, hours ago" }
    $age
}

function Format-Age {
    [CmdletBinding()]
    param([double]$Seconds)
    $m = [int][math]::Floor([math]::Max(0, $Seconds) / 60)
    if ($m -lt 1) { 'less than a minute' } elseif ($m -lt 60) { "$m min" } else { "$([math]::Floor($m / 60)) h $($m % 60) min" }
}

# --- Mailboxes ---------------------------------------------------------------

function ConvertTo-MailboxFact {
    <#
    .SYNOPSIS
        What the plan says of a mailbox, from an object of Get-Mailbox: Guid, Type, Hold (yes,
        no or not known), HoldKind, Archive, Dn, Alias, and Keep: for how many days it keeps a deleted
        message, database when that is a setting of its database, which the role of an operator does
        not show, and Single: whether it has single item recovery (yes, no or not known). A property that
        did not come is not known, never no.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Mailbox)
    $p = $Mailbox.PSObject.Properties
    $get = { param($Name) if ($p[$Name]) { , $p[$Name].Value } }
    $kinds = @()
    $unknown = @()
    foreach ($one in @{ N = 'LitigationHoldEnabled'; T = 'litigation hold' }, @{ N = 'ComplianceTagHoldApplied'; T = 'retention label' }, @{ N = 'DelayHoldApplied'; T = 'delay hold' }) {
        $v = & $get $one.N
        if ("$v" -eq 'True') { $kinds += $one.T } elseif ("$v" -ne 'False') { $unknown += $one.N }
    }
    $single = "$(& $get 'SingleItemRecoveryEnabled')"
    $places = & $get 'InPlaceHolds'
    # One with a minus before it takes the mailbox out of a hold of the organization
    if ($null -eq $places) { $unknown += 'InPlaceHolds' } elseif (@($places | Where-Object { "$_" -and "$_" -notlike '-*' }).Count -gt 0) { $kinds += 'in-place hold' }
    # Into a variable first: a loop over the call itself would get the whole list as one value
    $addresses = & $get 'EmailAddresses'
    $archive = "$(& $get 'ArchiveGuid')"
    $guid = "$(& $get 'ExchangeGuid')"
    $type = "$(& $get 'RecipientTypeDetails')"
    $keep = $null
    $time = [timespan]::Zero
    if ("$(& $get 'UseDatabaseRetentionDefaults')" -eq 'True') { $keep = 'database' }
    elseif ("$(& $get 'UseDatabaseRetentionDefaults')" -eq 'False' -and [timespan]::TryParse("$(& $get 'RetainDeletedItemsFor')", [cultureinfo]::InvariantCulture, [ref]$time)) { $keep = [int][math]::Floor($time.TotalDays) }
    [PSCustomObject]@{
        Guid = $(if ($guid) { $guid } else { 'not known' }); Type = $(if ($type) { $type } else { 'not known' })
        Hold = $(if ($kinds) { 'yes' } elseif ($unknown) { 'not known' } else { 'no' }); HoldKind = $kinds -join ', '
        Archive = $(if (-not $archive) { 'not known' } elseif ($archive -eq [guid]::Empty.ToString()) { 'no' } else { 'yes' })
        Dn = "$(& $get 'DistinguishedName')"; Why = $(if ($unknown -and -not $kinds) { "Exchange did not give $($unknown -join ', ')" } else { '' })
        Alias = @(foreach ($a in $addresses) { if ("$a" -match '^smtp:(.+)\z') { $Matches[1] } }); Keep = $keep
        Single = $(if ($single -eq 'True') { 'yes' } elseif ($single -eq 'False') { 'no' } else { 'not known' })
    }
}

function New-UnknownFact {
    # Nothing could be read now. What cannot change, the GUID and the type, stays from the list
    [CmdletBinding()]
    param($Former, [Parameter(Mandatory)][string]$Why)
    [PSCustomObject]@{
        Guid = $(if ("$($Former.Guid)") { "$($Former.Guid)" } else { 'not known' }); Type = $(if ("$($Former.Type)") { "$($Former.Type)" } else { 'not known' })
        Hold = 'not known'; HoldKind = ''; Archive = 'not known'; Dn = "$($Former.Dn)"; Why = $Why; Alias = @($Former.Alias); Keep = $null; Single = 'not known'
    }
}

function Read-PlanMailbox {
    <#
    .SYNOPSIS
        The properties of these mailboxes as they are now, by address. One that cannot be read
        is not known, with the reason. Throws when an address belongs to another mailbox now, or
        when the mailbox does not have it any more.
    .PARAMETER Mailbox
        Rows of the search: Address and Fact.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Mailbox)
    $facts = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $all = $null
    $lost = ''
    if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) { $lost = 'this account has no right to Get-Mailbox' }
    elseif ($Mailbox.Count -gt $script:PlanSingleReads) {
        try { $all = @{}; foreach ($m in Get-Mailbox -ResultSize Unlimited -IgnoreDefaultScope -ErrorAction Stop -WarningAction SilentlyContinue) { $all["$($m.ExchangeGuid)"] = ConvertTo-MailboxFact -Mailbox $m } }
        catch { $lost = "$_" }
    }
    foreach ($m in $Mailbox) {
        $old = $m.Fact
        $new = $null
        $why = $lost
        if (-not $why) {
            if ($all) { $new = $all["$($old.Guid)"]; if (-not $new) { $why = 'the mailbox is not in the list of Exchange any more' } }
            else {
                try {
                    # Only a distinguished name reaches the other domains of the forest
                    $who = if ("$($old.Dn)") { @{ Identity = "$($old.Dn)"; IgnoreDefaultScope = $true } } else { @{ Identity = $m.Address } }
                    $found = @(Get-Mailbox @who -ErrorAction Stop -WarningAction SilentlyContinue)
                    if ($found.Count -ne 1) { throw "Exchange answered with $($found.Count) mailboxes" }
                    $new = ConvertTo-MailboxFact -Mailbox $found[0]
                } catch {
                    $why = "$_"
                    # The next ones would wait as long
                    if (Test-ConnectionCut $_) { $lost = $why }
                }
            }
        }
        if ($why) { $facts[$m.Address] = New-UnknownFact -Former $old -Why $why; continue }
        if ("$($old.Guid)" -and "$($old.Guid)" -ne 'not known' -and $new.Guid -ne 'not known' -and $new.Guid -ne $old.Guid) { throw "$($m.Address) is another mailbox now than the one that was searched. Search again" }
        # Deleting goes by the address: it has to lead to this mailbox
        if (-not $new.Alias) { $facts[$m.Address] = New-UnknownFact -Former $old -Why 'Exchange did not give the addresses of the mailbox'; continue }
        if ($new.Alias -notcontains $m.Address) { throw "The mailbox that was searched as $($m.Address) does not have this address any more. Search again" }
        $facts[$m.Address] = $new
    }
    Write-Output -InputObject $facts -NoEnumerate
}

function Read-MailboxByAddress {
    <#
    .SYNOPSIS
        Which mailbox has each of these addresses now, by address: Fact (ConvertTo-MailboxFact), nothing
        when no mailbox has it, and Why when that could not be read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Address)
    $r = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $lost = ''
    $all = $null
    # Without IgnoreDefaultScope a mailbox of another domain of the forest would look like one that is gone
    $with = @{ ResultSize = 'Unlimited'; IgnoreDefaultScope = $true; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
    if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) { $lost = 'this account has no right to Get-Mailbox' }
    elseif ($Address.Count -gt $script:PlanSingleReads) {
        $all = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
        # One without addresses may be any of those that are not found
        $bare = 0
        try { foreach ($m in Get-Mailbox @with) { $f = ConvertTo-MailboxFact -Mailbox $m; if (-not $f.Alias) { $bare++ }; foreach ($a in $f.Alias) { $all[$a] = $f } } } catch { $lost = "$_" }
    }
    foreach ($a in $Address) {
        $r[$a] = @{ Fact = $null; Why = $lost }
        if ($lost) { continue }
        if ($all) {
            if (-not $all[$a] -and $bare) { $r[$a].Why = "no mailbox has this address, and Exchange did not give the addresses of $(Format-Count $bare mailbox)" }
            elseif ($all[$a].Guid -eq 'not known') { $r[$a].Why = 'Exchange did not give the GUID of the mailbox' }
            else { $r[$a].Fact = $all[$a] }
            continue
        }
        try {
            $found = @(Get-Mailbox @with -Filter "EmailAddresses -eq 'smtp:$($a -replace "'", "''")'")
            if ($found.Count -gt 1) { throw "Exchange answered with $($found.Count) mailboxes" }
            if (-not $found) { continue }
            $f = ConvertTo-MailboxFact -Mailbox $found[0]
            if ($f.Guid -eq 'not known' -or $f.Alias -notcontains $a) { throw 'Exchange did not give the GUID and the addresses of the mailbox' }
            $r[$a].Fact = $f
        } catch { $r[$a].Why = "$_"; if (Test-ConnectionCut $_) { $lost = "$_" } }
    }
    Write-Output -InputObject $r -NoEnumerate
}

# --- Messages of which only the beginning of the MessageId is known ----------

function Confirm-CutMessage {
    <#
    .SYNOPSIS
        Read the whole header of the messages whose MessageId was cut, and compare it. One that
        fits is proven, one that does not is similar from now on. What cannot be read stays as
        it is. Returns the reasons by ItemId.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Condition, [string[]]$Address = @())
    $why = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($a in $Address) {
        $r = $Progress[$a]
        $cut = @($r.Found | Where-Object { $_.Cut -and $_.ItemId })
        if ($cut.Count -eq 0) { continue }
        $heads = Read-EwsMessageId -Connection $Connection -Mailbox $a -ItemId @($cut | ForEach-Object { $_.ItemId })
        $stay = @(); $other = @()
        foreach ($i in $r.Found) {
            $head = if ($i.Cut -and $i.ItemId) { $heads[$i.ItemId] }
            if (-not $head) { $stay += $i; continue }
            if ($head.Error -or -not $head.Text.StartsWith($i.MessageId.TrimEnd(), [System.StringComparison]::Ordinal)) {
                $why[$i.ItemId] = if ($head.Error) { $head.Error } else { 'the server gave another header than before' }
                $stay += $i; continue
            }
            $new = $i.PSObject.Copy()
            $new.MessageId = $head.Text
            $new.Cut = $false
            # Without a MessageId in the conditions, and for a calendar entry, there is nothing to compare
            if ($Condition.MessageId -and $i.Type -ne 'Meeting' -and -not (Test-FullMessageId -Text $head.Text -Id $Condition.MessageId)) { $new.Exact = $false; $other += $new } else { $stay += $new }
        }
        $result = $r.PSObject.Copy()
        $result.Found = $stay
        $result.NotExact = @($r.NotExact) + $other
        if ($result.State -eq 'Checked' -and $result.NotExact.Count -gt 0) { $result.Kind = 'NotExact' }
        Add-ItemText -Result $result
        Invoke-SearchLocked $Control {
            Set-ResultRow -Result $result -Condition $Condition
            Add-SearchCount -Control $Control -Result $r -Sign -1
            Add-SearchCount -Control $Control -Result $result -Sign 1
            $Progress[$a] = $result
            $Control.Changes++
        }
    }
    Write-Output -InputObject $why -NoEnumerate
}

# --- What is written ---------------------------------------------------------

function ConvertTo-ItemText {
    # A message as a line of a file
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][System.Collections.IDictionary]$First)
    $line = $First
    $line.mailbox = $Item.Mailbox; $line.itemId = $Item.ItemId; $line.changeKey = "$($Item.ChangeKey)"; $line.folderId = $Item.FolderId; $line.folder = $Item.FolderPath
    $line.archive = [bool]$Item.InArchive; $line.recoverable = [bool]$Item.InRecoverable
    $line.type = $Item.Type; $line.class = $Item.ItemClass; $line.exact = [bool]$Item.Exact; $line.cut = [bool]$Item.Cut
    $line.messageId = $Item.MessageId; $line.searchKey = $Item.SearchKey; $line.meetingKey = $Item.MeetingKey; $line.organizer = "$($Item.Organizer)"
    $line.subject = $Item.Subject; $line.sender = $Item.SenderAddress; $line.senderName = $Item.SenderName
    $line.received = "$(Format-UtcTime $Item.Received)"; $line.size = $Item.Size; $line.attachment = [bool]$Item.HasAttachment
    ConvertTo-Json -InputObject $line -Compress
}

function ConvertFrom-ItemText {
    # The message of such a line, as a search gives it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Row)
    [PSCustomObject]@{
        Mailbox = "$($Row.mailbox)"; Type = "$($Row.type)"; InArchive = [bool]$Row.archive; InRecoverable = [bool]$Row.recoverable
        FolderPath = "$($Row.folder)"; FolderId = "$($Row.folderId)"; ItemId = "$($Row.itemId)"; ChangeKey = "$($Row.changeKey)"; ItemClass = "$($Row.class)"
        Exact = $Row.exact -eq $true; MessageId = "$($Row.messageId)"; Cut = $Row.cut -ne $false; SearchKey = "$($Row.searchKey)"; MeetingKey = "$($Row.meetingKey)"; Organizer = "$($Row.organizer)"
        Subject = "$($Row.subject)"; SenderName = "$($Row.senderName)"; SenderAddress = "$($Row.sender)"
        Received = (ConvertTo-UtcTime $Row.received); HasAttachment = [bool]$Row.attachment; Size = [long]$Row.size; Json = $null
    }
}

function Get-InvitationSender {
    <#
    .SYNOPSIS
        Who has sent the invitations that were found, by the key of their meeting.
    .DESCRIPTION
        The key comes with the mail. Whoever knows the key of a real meeting can put it into his
        own invitation, and the entries of everybody in that meeting are found with it. Only an
        entry of the same sender belongs to the invitation. An answer of a guest has the key too
        and says nothing about who has called the meeting.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress)
    $by = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($r in $Progress.Values) {
        foreach ($i in $r.Found) {
            if ($i.ItemClass -notmatch '^IPM\.Schedule\.Meeting\.(Request|Canceled)' -or -not $i.MeetingKey -or -not $i.Organizer -or $i.Exact -ne $true -or $i.Cut) { continue }
            if (-not $by.ContainsKey($i.MeetingKey)) { $by[$i.MeetingKey] = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase) }
            $null = $by[$i.MeetingKey].Add($i.Organizer)
        }
    }
    Write-Output -InputObject $by -NoEnumerate
}

function New-PlanContent {
    <#
    .SYNOPSIS
        A plan from the results of a search: Fact, Line (for Write-IncidentFile). Throws with
        the reason when there can be none.
    .PARAMETER Progress
        Results by address.
    .PARAMETER Condition
        What was searched for. Each message is compared with it once more.
    .PARAMETER Fact
        Properties by address (Read-PlanMailbox), for the mailboxes with a message.
    .PARAMETER Exclude
        Addresses that the operator has left out.
    .PARAMETER HeldWhy
        Reasons by ItemId of the messages whose whole MessageId is not known.
    .PARAMETER With
        Facts that are known before: incident, plan, made, until and the like.
    .PARAMETER Former
        Get-FormerQuarantine. Nothing of such a mailbox comes into a plan, and nothing that lies in a
        folder of copies in any other one.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Fact,
        [AllowEmptyCollection()][string[]]$Exclude = @(), [hashtable]$HeldWhy = @{}, [Parameter(Mandatory)][System.Collections.IDictionary]$With, [string]$Quarantine, $Former = @()
    )
    $out = New-Object 'System.Collections.Generic.HashSet[string]' ([string[]]@($Exclude), [System.StringComparer]::OrdinalIgnoreCase)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $n = [ordered]@{ messages = 0; mailboxes = 0; onHold = 0; holdNotKnown = 0; scope = 0; read = 0; notRead = 0; leftOut = 0; leftOutMessages = 0; leftOutNotRead = 0; similar = 0; heldBack = 0; recoverable = 0; notMail = 0; calendar = 0; calendarHeld = 0; copies = 0 }
    $senders = Get-InvitationSender -Progress $Progress
    $boxes = New-Object System.Collections.ArrayList
    $items = New-Object System.Collections.ArrayList
    $skipped = New-Object System.Collections.ArrayList
    foreach ($m in $Mailbox | Sort-Object -Property Address) {
        $address = "$($m.Address)"
        $r = $Progress[$address]
        if (-not $r) { throw "There is no result for $address. Search again" }
        # It was set after the search: the copies are in it
        if ($Quarantine -and $address -eq $Quarantine) { throw "$address is the quarantine mailbox now, and it was searched as a usual one. Nothing is deleted from it. Search again" }
        $was = @(@($address) + @($m.Fact.Alias) + @($Fact[$address].Alias) + @(foreach ($g in $m.Fact.Guid, $Fact[$address].Guid) { if ($g) { "guid:$g" } }) | Where-Object { $_ -and @($Former) -contains $_ }).Count -gt 0
        $n.scope++
        $n.similar += @($r.NotExact).Count
        $left = $out.Contains($address)
        $live = 0
        $dates = 0
        $names = [ordered]@{}
        $last = $null
        foreach ($i in $r.Found) {
            if ($i.Exact -ne $true) { throw "A message in $address has another MessageId than the one that was searched for. Such a message is never deleted, so no plan was made" }
            if (-not "$($i.ItemId)" -or -not "$($i.FolderId)") { throw "A message in $address came without its id. What exactly would be deleted is not known, so no plan was made" }
            if (-not $seen.Add("$($i.ItemId)")) { throw "A message in $address is in the result twice. No plan was made, search again" }
            # The header against the condition, whoever has said that it fits
            if ($Condition.MessageId -and $i.Type -ne 'Meeting' -and -not $i.Cut -and -not (Test-FullMessageId -Text $i.MessageId -Id $Condition.MessageId)) { throw "A message in $address is not the one that was searched for: its MessageId is $($i.MessageId). No plan was made, search again" }
            $skip = $why = ''
            if (-not $i.InRecoverable -and ($was -or (Test-CopyPlace $i.FolderPath))) {
                $skip = 'copy in a quarantine'; $n.copies++
                $why = if ($was) { 'the mailbox was the quarantine of an incident before' } else { 'it lies in a folder of quarantine copies' }
            }
            elseif ($i.Type -notin 'Message', 'Meeting') { $skip = 'not mail'; $n.notMail++ }
            elseif ($i.InRecoverable) { $skip = 'in Recoverable Items'; $n.recoverable++ }
            elseif ($i.Cut -and $i.Type -ne 'Meeting') {
                $skip = 'held back'; $n.heldBack++
                $why = "only the beginning of its MessageId is known: $(if ($HeldWhy[$i.ItemId]) { $HeldWhy[$i.ItemId] } else { 'the whole header was not read' })"
            }
            elseif ($i.Type -eq 'Meeting') {
                $from = $senders[$i.MeetingKey]
                if (-not $from) { $why = 'no invitation that was found for certain belongs to it' }
                elseif (-not $i.Organizer) { $why = 'who has called this meeting is not known' }
                elseif (-not $from.Contains($i.Organizer)) { $why = "the meeting was called by $($i.Organizer), and the invitation is from $(@($from) -join ', ')" }
                if ($why) { $skip = 'calendar entry held back'; $n.calendarHeld++ }
            }
            if ($skip) {
                $null = $skipped.Add((ConvertTo-ItemText -Item $i -First ([ordered]@{ t = 'skipped'; skip = $skip; why = $why })))
                continue
            }
            $live++
            $names["$(if ($i.InArchive) { 'Archive ' })$($i.FolderPath)"] = $true
            if ($i.Received -and ($null -eq $last -or $i.Received -gt $last)) { $last = $i.Received }
            if ($i.Type -eq 'Meeting') { $dates++ }
            if ($left) { $n.leftOutMessages++; continue }
            if ($i.Type -eq 'Meeting') { $n.calendar++ }
            $n.messages++
            $null = $items.Add((ConvertTo-ItemText -Item $i -First ([ordered]@{ t = 'item'; no = $n.messages })))
        }
        $f = if ($Fact[$address]) { $Fact[$address] } elseif ($m.Fact) { $m.Fact } else { New-UnknownFact -Why 'the properties were not read' }
        if ($left) { $state = 'left out'; $n.leftOut++; if ($r.State -ne 'Checked') { $n.leftOutNotRead++ } }
        elseif ($r.State -eq 'Checked') { $state = 'read'; $n.read++ }
        else { $state = 'not read'; $n.notRead++ }
        if ($live -and -not $left) {
            $n.mailboxes++
            if ($f.Hold -eq 'yes') { $n.onHold++ } elseif ($f.Hold -ne 'no') { $n.holdNotKnown++ }
        }
        $null = $boxes.Add((ConvertTo-Json -Compress -InputObject ([ordered]@{
            t = 'mailbox'; address = $address; guid = $f.Guid; type = $f.Type; hold = $f.Hold; holdKind = $f.HoldKind; archive = $f.Archive; why = $f.Why
            state = $state; read = $r.State -eq 'Checked'; reason = $(if ($r.State -eq 'Checked') { '' } else { "$($r.Reason)" }); messages = $live; calendar = $dates; similar = @($r.NotExact).Count; folders = @($names.Keys); last = "$(Format-UtcTime $last)"
        })))
    }
    if ($n.scope -ne $n.read + $n.notRead + $n.leftOut -or $n.scope -ne $Progress.Count) { throw 'The number of mailboxes does not add up. Search again' }
    if ($n.messages -eq 0) {
        $rest = @(
            if ($n.leftOutMessages) { 'all mailboxes with a message are left out' }
            if ($n.recoverable) { "$($n.recoverable) in Recoverable Items, which this version does not delete" }
            if ($n.heldBack) { "$($n.heldBack) held back, only the beginning of the MessageId is known" }
            if ($n.notMail) { "$($n.notMail) that is not mail" }
            if ($n.copies) { "$($n.copies) in a former quarantine or in a folder of quarantine copies" }
            if ($n.calendarHeld) { "$(Format-Count $n.calendarHeld 'calendar entry') of a meeting that somebody else has called" }
        )
        throw "There is no message for a plan$(if ($rest) { ": $($rest -join '; ')" })"
    }
    $facts = [ordered]@{}
    foreach ($key in $With.Keys) { $facts[$key] = $With[$key] }
    $facts.counts = $n
    [PSCustomObject]@{ Fact = $facts; Line = [string[]]@(@($boxes) + @($items) + @($skipped)) }
}

function New-DeletionPlan {
    <#
    .SYNOPSIS
        Job of Make plan: read what is still missing, write the file and read it again. Returns
        Read-DeletionPlan. Everything it asks a server for only reads.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control,
        [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Connection, [AllowEmptyCollection()][string[]]$Exclude = @(), [Parameter(Mandatory)][System.Collections.IDictionary]$With,
        [Parameter(Mandatory)][int]$Minutes, [Parameter(Mandatory)][int]$Hours, [Parameter(Mandatory)][hashtable]$Parts, [string]$Quarantine
    )
    $null = Assert-SearchAge -Progress $Progress -Parts $Parts -Hours $Hours
    $hits = @(Get-ControlAddress -Control $Control -List Hits)
    $why = Confirm-CutMessage -Connection $Connection -Progress $Progress -Control $Control -Condition $Condition -Address $hits
    $some = @($Mailbox | Where-Object { @($Progress["$($_.Address)"].Found).Count -gt 0 })
    $facts = Read-PlanMailbox -Mailbox $some
    $age = Assert-SearchAge -Progress $Progress -Parts $Parts -Hours $Hours
    $made = [datetime]::UtcNow
    # The time to confirm it, and never beyond what the search is good for
    $sec = [math]::Min($Minutes * 60, $Hours * 3600 - $age.Seconds)
    $all = [ordered]@{}
    foreach ($key in $With.Keys) { $all[$key] = $With[$key] }
    $all.made = Format-UtcTime $made
    $all.until = Format-UtcTime $made.AddSeconds($sec)
    $all.uptime = Get-UptimeSec
    $all.searched = Format-UtcTime $age.Began
    $all.computer = [Environment]::MachineName
    $all.operator = Get-OperatorName
    $all.program = $script:ProgramVersion
    # Former quarantines were kept out of it. A plan without this is never deleted from
    $all.forDeletion = 1
    $content = New-PlanContent -Mailbox $Mailbox -Progress $Progress -Condition $Condition -Fact $facts -Exclude $Exclude -HeldWhy $why -With $all -Quarantine $Quarantine -Former (Get-FormerQuarantine -Root (Split-Path (Split-Path $Path)))
    $sha = Write-IncidentFile -Path $Path -Kind 'plan' -Fact $content.Fact -Line $content.Line
    Read-DeletionPlan -Path $Path -Sha256 $sha
}

# --- What is read ------------------------------------------------------------

function Assert-RowKind {
    # A line of a kind this version does not know may say that something must not be touched
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Row, [Parameter(Mandatory)][string[]]$Kind)
    foreach ($r in $Row) { if ($Kind -cnotcontains $r.t) { throw "$Name has a line of a kind this version does not know: $($r.t)" } }
}

function Read-DeletionPlan {
    # Fact, Sha256, Items (rows of the messages) and the table of the mailboxes that have one. Throws when the file must not be used
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [string]$Sha256)
    $file = Read-IncidentFile -Path $Path -Kind 'plan' -Sha256 $Sha256
    $n = 0
    Assert-RowKind -Name (Split-Path $Path -Leaf) -Row $file.Rows -Kind 'mailbox', 'item', 'skipped'
    foreach ($r in $file.Rows) { if ($r.t -ceq 'item') { $n++; if ($r.no -ne $n) { throw "$(Split-Path $Path -Leaf) is damaged: message $n is missing" } } }
    if ($n -ne $file.Fact.counts.messages) { throw "$(Split-Path $Path -Leaf) is damaged: it has $n messages and says $($file.Fact.counts.messages)" }
    $rows = @(foreach ($r in $file.Rows) {
        if ($r.t -cne 'mailbox' -or -not $r.messages) { continue }
        $names = @($r.folders)
        [PSCustomObject]@{
            RowKey = "$($r.address)"; Include = $r.state -cne 'left out'; Planned = $r.state -cne 'left out'; Mailbox = "$($r.address)"; Messages = [int]$r.messages; Calendar = $(if ($r.calendar) { "$($r.calendar)" } else { '' })
            Folder = $(if ($names.Count -gt 1) { "$($names[0]) and $($names.Count - 1) more" } elseif ($names) { $names[0] } else { '' }); Received = (Format-LocalTime (ConvertTo-UtcTime $r.last))
            Type = "$($r.type)"; Hold = $(if ($r.hold -ceq 'yes') { "yes: $($r.holdKind)" } elseif ($r.hold -ceq 'no') { 'no' } else { "not known$(if ($r.why) { ": $($r.why)" })" }); Archive = "$($r.archive)"
            Read = $(if ($r.read) { 'yes' } else { "not all: $($r.reason)" }); RowLevel = $(if ($r.hold -cne 'no') { 'Warning' } else { '' }); ReadLevel = $(if (-not $r.read) { 'Warning' } else { '' })
        }
    })
    [PSCustomObject]@{ Fact = $file.Fact; Sha256 = $file.Sha256; Table = (ConvertTo-DataTable $rows); Items = @(foreach ($i in $file.Rows) { if ($i.t -ceq 'item') { [PSCustomObject]@{ no = [int]$i.no; mailbox = "$($i.mailbox)"; folder = "$($i.folder)"; archive = [bool]$i.archive } } }) }
}

function Get-PlanNumber {
    # Rows for the numbers beside the table: Name, Value, RowLevel
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Fact)
    $c = $Fact.counts
    $row = { param($Name, $Value, [bool]$Warn) [PSCustomObject]@{ RowKey = $Name; Name = $Name; Value = "$Value"; RowLevel = $(if ($Warn) { 'Warning' } else { '' }) } }
    & $row 'Plan' "$($Fact.plan) of $($Fact.incident)"
    & $row 'Messages' $c.messages
    & $row 'Of them calendar entries' $c.calendar
    & $row 'Mailboxes with them' $c.mailboxes
    & $row 'Mailboxes searched' $c.scope
    & $row 'On hold' $(if ($c.onHold) { "$($c.onHold), the hold copy stays" } else { 0 }) ($c.onHold -gt 0)
    if ($c.holdNotKnown) { & $row 'Hold not known' $c.holdNotKnown $true }
    & $row 'Hold of the whole organization' 'not known: your role does not show it'
    & $row 'Could not be checked' $c.notRead ($c.notRead -gt 0)
    & $row 'Left out by you' $(if ($c.leftOut) { "$(Format-Count $c.leftOut mailbox), $(Format-Count $c.leftOutMessages message)$(if ($c.leftOutNotRead) { ", $($c.leftOutNotRead) not read whole" })" } else { 0 }) ($c.leftOut -gt 0)
    & $row 'Similar, not in the plan' $c.similar ($c.similar -gt 0)
    & $row 'Held back, MessageId cut' $c.heldBack ($c.heldBack -gt 0)
    & $row 'Held back, meeting of others' $(if ($c.calendarHeld) { "$($c.calendarHeld), not in the plan" } else { 0 }) ($c.calendarHeld -gt 0)
    & $row 'In Recoverable Items' $(if ($c.recoverable) { "$($c.recoverable), not in the plan" } else { 0 }) ($c.recoverable -gt 0)
    if ($c.copies) { & $row 'Copies of incidents' "$($c.copies), not in the plan" $true }
    if ($c.notMail) { & $row 'Not mail' "$($c.notMail), not in the plan" $true }
    if ("$($Fact.doubt)") { & $row 'List of mailboxes' 'may not be complete' $true }
    & $row 'Quarantine mailbox' $(if ("$($Fact.quarantine)") { $Fact.quarantine } else { 'not set' }) (-not "$($Fact.quarantine)")
    $made = ConvertTo-UtcTime $Fact.made
    $searched = ConvertTo-UtcTime $Fact.searched
    & $row 'Search begun' $(if ($searched) { "$(Format-LocalTime $searched), $(Format-Age ($made - $searched).TotalSeconds) before the plan" } else { 'not known' })
    & $row 'Made' "$(Format-LocalTime (ConvertTo-UtcTime $Fact.made)) by $($Fact.operator)"
    & $row 'Valid until' (Format-LocalTime (ConvertTo-UtcTime $Fact.until))
    & $row 'Server' "$($Fact.server), read through $($Fact.ews)"
}

function ConvertTo-PlanExport {
    # Rows of a file: every message of the plan, then everything that is not in it, with the reason.
    # Reason: why the plan is out of date. The file goes on without the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [string]$Sha256, [string]$Reason)
    $file = Read-IncidentFile -Path $Path -Kind 'plan' -Sha256 $Sha256
    Assert-RowKind -Name (Split-Path $Path -Leaf) -Row $file.Rows -Kind 'mailbox', 'item', 'skipped'
    $boxes = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $file.Rows) { if ($r.t -ceq 'mailbox') { $boxes[$r.address] = $r } }
    $plan = "$($file.Fact.incident) plan $($file.Fact.plan)"
    $until = Format-LocalTime (ConvertTo-UtcTime $file.Fact.until) -Zone
    $searched = Format-LocalTime (ConvertTo-UtcTime $file.Fact.searched) -Zone
    $state = if ($Reason) { "OUT OF DATE: $Reason" } else { "valid when exported, $(Format-LocalTime ([datetime]::UtcNow) -Zone)" }
    $row = {
        param($What, $Why, $Box, $Item)
        [PSCustomObject]@{
            Plan = $plan; PlanState = $state; ValidUntil = $until; Searched = $searched; State = $What; Reason = $Why; Mailbox = $Box.address; Type = $Box.type; Hold = $(if ($Box.holdKind) { $Box.holdKind } else { $Box.hold }); Archive = $Box.archive
            Messages = $(if ($Item) { 1 } else { $Box.messages }); Place = $(if ($Item) { if ($Item.archive) { if ($Item.recoverable) { 'Archive, Recoverable Items' } else { 'Archive' } } elseif ($Item.recoverable) { 'Recoverable Items' } else { 'Mailbox' } } else { '' })
            Folder = $Item.folder; Received = $(if ($Item) { Format-LocalTime (ConvertTo-UtcTime $Item.received) -Zone } else { '' }); From = $Item.sender; Subject = $Item.subject; MessageId = $Item.messageId; Organizer = $Item.organizer; Class = $Item.class; ItemId = $Item.itemId
        }
    }
    foreach ($r in $file.Rows) { if ($r.t -ceq 'item') { & $row 'in the plan' '' $boxes[$r.mailbox] $r } }
    foreach ($r in $file.Rows) { if ($r.t -ceq 'skipped') { & $row "not in the plan: $($r.skip)" $r.why $boxes[$r.mailbox] $r } }
    foreach ($r in $file.Rows) {
        if ($r.t -cne 'mailbox') { continue }
        if ($r.state -ceq 'left out') { & $row 'left out by the operator' '' $r $null }
        if (-not $r.read) { & $row 'could not be checked' $r.reason $r $null }
        if ($r.similar) { & $row 'similar messages, not in the plan' "$($r.similar) with another MessageId that contains this one" $r $null }
    }
}

# --- A search in the folder --------------------------------------------------

function Add-ItemText {
    # The lines of the messages of a result. Made by the thread that has read the mailbox: for
    # thousands of them the window would stand still
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result)
    foreach ($i in @($Result.Found) + @($Result.NotExact)) { if ($i) { $i | Add-Member -NotePropertyName Json -NotePropertyValue (ConvertTo-ItemText -Item $i -First ([ordered]@{ t = 'item' })) -Force } }
}

function ConvertTo-ScopeText {
    # The mailboxes of a search with what is known of them, one line for each
    [CmdletBinding()]
    param([Parameter(Mandatory)][array]$Mailbox)
    foreach ($m in $Mailbox) {
        # Made by the job that has read the list
        if ($m.Json) { $m.Json } else { ConvertTo-Json -Compress -InputObject ([ordered]@{ t = 'mailbox'; address = "$($m.Address)"; hasArchive = [bool]$m.HasArchive; guid = "$($m.Fact.Guid)"; type = "$($m.Fact.Type)"; hold = "$($m.Fact.Hold)"; holdKind = "$($m.Fact.HoldKind)"; archive = "$($m.Fact.Archive)"; dn = "$($m.Fact.Dn)"; why = "$($m.Fact.Why)"; alias = @($m.Fact.Alias | Where-Object { $_ }) }) }
    }
}

function ConvertTo-SearchText {
    <#
    .SYNOPSIS
        The results of a search as lines. In the thread of the window, also for 5000 mailboxes:
        no call of a function for each of them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress)
    $lines = New-Object System.Collections.ArrayList $Progress.Count
    $plain = New-Object regex '\A[ !#-\[\]-~]*\z'
    foreach ($r in $Progress.Values) {
        # One look at all six: most of them have nothing that JSON would write in another way
        if ($plain.IsMatch("$($r.Address)$($r.State)$($r.Kind)$($r.Reason)$($r.NextKind)$($r.NextReason)")) {
            $null = $lines.Add("{`"t`":`"mailbox`",`"address`":`"$($r.Address)`",`"state`":`"$($r.State)`",`"kind`":`"$($r.Kind)`",`"reason`":`"$($r.Reason)`",`"nextKind`":`"$($r.NextKind)`",`"nextReason`":`"$($r.NextReason)`",`"late`":$([int]$r.Late),`"part`":$([int]$r.Part)}")
        } else {
            $null = $lines.Add((ConvertTo-Json -Compress -InputObject ([ordered]@{ t = 'mailbox'; address = "$($r.Address)"; state = "$($r.State)"; kind = "$($r.Kind)"; reason = "$($r.Reason)"; nextKind = "$($r.NextKind)"; nextReason = "$($r.NextReason)"; late = [int]$r.Late; part = [int]$r.Part })))
        }
        foreach ($i in $r.Found) { if ($i) { $null = $lines.Add($(if ($i.Json) { $i.Json } else { ConvertTo-ItemText -Item $i -First ([ordered]@{ t = 'item' }) })) } }
        foreach ($i in $r.NotExact) { if ($i) { $null = $lines.Add($(if ($i.Json) { $i.Json } else { ConvertTo-ItemText -Item $i -First ([ordered]@{ t = 'item' }) })) } }
    }
    , [string[]]$lines.ToArray()
}

function Get-IncidentStory {
    <#
    .SYNOPSIS
        What the journal of an incident tells: Search (the last one with its outcome), Plan (the
        last one, when no search came after it), Copy (Add-CopyStory), Delete and Verify (Add-DeleteStory),
        Restore (Add-RestoreStory), Erase (Add-EraseStory), Turn (Delete, Restore or Erase: what was confirmed
        last), Checking (a check of all mailboxes has begun, and its end is not written), Closed (the entry CONCLUDED, and ClosedNow while nothing came after it),
        Ended, Damage and Torn.
        Reads the journal only.
    .PARAMETER Journal
        Read-IncidentJournal of the same folder, when the caller has it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, $Journal)
    $journal = if ($Journal) { $Journal } else { Read-IncidentJournal -Path $Path }
    $story = [PSCustomObject]@{ Path = $Path; Number = (Split-Path $Path -Leaf); Damage = $journal.Damage; Next = $journal.Next; Search = $null; Plan = $null; Copy = $null; Delete = $null; Verify = $null; Restore = $null; Erase = $null; Turn = ''; Checking = $false; Closed = $null; ClosedNow = $false; Expired = ''; Ended = $false; Changed = $null; Operator = ''; Torn = $journal.Torn }
    $results = @{}
    foreach ($e in $journal.Entries) { if ($e.type -ceq 'RESULT') { $results["$($e.of)"] = $e } }
    # Searches with an outcome, by the number of that entry
    $ended = @{}
    foreach ($e in $journal.Entries) {
        $story.Changed = $e.Time
        $wrong = ''
        $what = "$($e.type) $($e.action)".Trim()
        # What a check of all mailboxes finds out on its way belongs to the deletion, also after an erasing
        if ($what -ceq 'INTENT Verify') { $story.Checking = $true } elseif ($e.type -cin 'CONFIRMED', 'VERIFY' -or $what -ceq 'RESULT Verify') { $story.Checking = $false }
        switch -CaseSensitive ($what) {
            'INCIDENT' {
                $story.Operator = "$($e.operator)"
                if ("$($e.incident)" -ne $story.Number) { $wrong = "this is a copy of the folder of $($e.incident)" }
            }
            'INTENT Search' {
                $outcome = $results["$($e.n)"]
                # A search that never began has changed nothing
                if ($outcome -and -not $outcome.file) { break }
                $before = $null
                # Continue names the result it goes on from. No other one has its mailboxes and conditions
                if ($e.again -eq $true -and $e.before) {
                    $of = $ended["$($e.before)"]
                    if ($of -and $of.Intent.scopeSha256 -ceq $e.scopeSha256 -and "$($of.Intent.server)" -eq "$($e.server)" -and (Get-ConditionKey $of.Intent.condition) -ceq (Get-ConditionKey $e.condition)) { $before = $of.Outcome }
                    else { $wrong = "the search in entry $($e.n) of the journal goes on from another search" }
                }
                $story.Search = [PSCustomObject]@{ Intent = $e; Outcome = $outcome; Before = $before }
                if ($outcome) { $ended["$($outcome.n)"] = $story.Search }
                $story.Plan = $null; $story.Copy = $story.Delete = $story.Verify = $story.Restore = $story.Erase = $story.Closed = $null; $story.Turn = ''; $story.ClosedNow = $false; $story.Expired = ''; $story.Ended = $false
            }
            'PLAN' {
                $story.Plan = $e; $story.Copy = $story.Delete = $story.Verify = $story.Restore = $story.Erase = $story.Closed = $null; $story.Turn = ''; $story.ClosedNow = $false; $story.Expired = '' ; $story.Ended = $false
                # A Continue that was killed leaves the result it went on from, and a plan may be made of that
                $of = if ($story.Search) { if ($story.Search.Outcome) { $story.Search.Outcome } else { $story.Search.Before } }
                if (-not $of -or $e.searchResult -ne $of.n) { $wrong = "the plan in entry $($e.n) of the journal is not of the search before it" }
            }
            'EXPIRED' { if ($story.Plan -and $e.plan -eq $story.Plan.plan) { $story.Expired = "$($e.reason)" } }
            'ENDED' { $story.Ended = $true }
            'CONCLUDED' {
                if (-not $story.Copy -or $e.plan -ne $story.Plan.plan -or -not "$($e.reason)".Trim()) { $wrong = "entry $($e.n) of the journal closes an incident that has no copies, or gives no reason" }
                $story.Closed = $e; $story.ClosedNow = $true
            }
            # Check unknown of a restore opens nothing: only putting messages back does
            { $story.ClosedNow -and ($_ -ceq 'CONFIRMED Restore' -and $e.check -eq $true -or $_ -cin 'CONFIRMED', 'CONFIRMED Delete', 'CONFIRMED Erase', 'STOPPED', 'INTENT Restore', 'RESULT Restore', 'INTENT Erase', 'RESULT Erase', 'INTENT Copy', 'INTENT Delete', 'INTENT Check', 'RESULT Check', 'INTENT Verify', 'VERIFY') } { $wrong = "entry $($e.n) of the journal goes on with an incident that was closed"; break }
            # After an erasing, what follows a confirmation belongs to that one. Only a check of all mailboxes
            # is still one of the deletion, as long as nothing was put back
            { $_ -cin 'CONFIRMED Erase', 'INTENT Erase', 'RESULT Erase' -or ($story.Turn -ceq 'Erase' -and -not ($story.Checking -and $_ -cin 'INTENT Check', 'RESULT Check') -and $_ -cin 'CONFIRMED Delete', 'CONFIRMED', 'RESUMED', 'STOPPED', 'INTENT Check', 'RESULT Check', 'INTENT Delete', 'RESULT Delete') } {
                $wrong = "$(Add-EraseStory -Story $story -Entry $e)"
                if ($e.type -ceq 'CONFIRMED') { $story.Turn = 'Erase'; $story.Ended = $story.ClosedNow = $false }
                break
            }
            { $_ -cin 'CONFIRMED Restore', 'INTENT Restore', 'RESULT Restore' -or ($story.Restore -and $_ -cin 'CONFIRMED Delete', 'CONFIRMED', 'RESUMED', 'STOPPED', 'VERIFY', 'INTENT Check', 'RESULT Check', 'INTENT Delete', 'RESULT Delete', 'INTENT Verify', 'RESULT Verify') } {
                $wrong = "$(Add-RestoreStory -Story $story -Entry $e)"
                if ($e.type -ceq 'CONFIRMED') { $story.Turn = 'Restore'; $story.Ended = $story.ClosedNow = $false }
                break
            }
            { $_ -cin 'CONFIRMED Delete', 'RESUMED', 'STOPPED', 'VERIFY', 'INTENT Delete', 'RESULT Delete', 'INTENT Verify', 'RESULT Verify' -or ($story.Delete -and $_ -cin 'INTENT Check', 'RESULT Check') } { $wrong = "$(Add-DeleteStory -Story $story -Entry $e)"; if ($e.type -ceq 'CONFIRMED') { $story.Turn = 'Delete'; $story.Ended = $false }; break }
            { $_ -cin 'CONFIRMED', 'COPIES', 'INTENT Copy', 'RESULT Copy', 'INTENT Check', 'RESULT Check', 'INTENT Folder', 'RESULT Folder' } { $wrong = "$(Add-CopyStory -Story $story -Entry $e)"; if ($e.type -ceq 'CONFIRMED') { $story.Ended = $false } }
            'CUT' { if ($story.Plan -and -not $story.Expired -and $e.entry -cin $script:MayExpire) { $story.Expired = $script:PlanCut } }
        }
        if ($wrong -and -not $story.Damage) { $story.Damage = $wrong }
    }
    # The line without an end may have been the word that the plan is over
    if ($story.Torn -and $story.Plan -and -not $story.Expired -and (Get-TornType -Text $story.Torn.Text) -cin $script:MayExpire) { $story.Expired = $script:PlanCut }
    # Cut off, and the entry that says so is not there: nobody knows what it was
    if ($story.Plan -and -not $story.Expired -and @(Get-LooseCut -Path $Path -Entry $journal.Entries).Count) { $story.Expired = $script:PlanCut }
    $story
}

function Repair-Incident {
    # Repair-IncidentJournal, but nothing is written into an incident that can only be looked at:
    # a copy of a folder or a wrong chain is seen only in the whole journal.
    # PassThru: the story of the journal as it stands now
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Incident, [switch]$PassThru)
    $journal = Read-IncidentJournal -Path $Incident.Path
    $story = Get-IncidentStory -Path $Incident.Path -Journal $journal
    if ($story.Damage) { $Incident.Damage = $story.Damage } else { Repair-IncidentJournal -Incident $Incident -Journal $journal }
    if (-not $PassThru) { return }
    # Ten thousand entries take half a minute to read: again only when something was written
    if ($story.Damage -or (-not $journal.Torn -and $Incident.Next -eq $story.Next)) { $story } else { Get-IncidentStory -Path $Incident.Path }
}

function Get-StoryFault {
    <#
    .SYNOPSIS
        What is wrong with the files of an incident that has begun to copy, by their SHA-256 in the
        journal: Broken, a text or nothing, for the plan (then Plan is true) or the list of the copies,
        and Lost for the list of the last check.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story)
    $file = { param($Of) if ("$($Of.file)") { Test-IncidentFile -Path (Join-Path $Story.Path (Split-Path "$($Of.file)" -Leaf)) -Sha256 $Of.sha256 } }
    $r = [PSCustomObject]@{ Broken = ''; Plan = $false; Lost = '' }
    if (-not $Story.Copy) { return $r }
    $why = & $file $Story.Plan
    if ($why) { $r.Broken = "the plan cannot be used: $why"; $r.Plan = $true }
    else { $why = & $file $Story.Copy.End; if ($why) { $r.Broken = "the list of the copies cannot be used: $why" } }
    $why = & $file $Story.Verify
    if ($why) { $r.Lost = "the list of the last check cannot be used: $why" }
    $r
}

function Set-NotProvenView {
    # A state with a changed file: whatever it was, never green or finished. Fault: Get-StoryFault
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View, $Fault)
    if (-not $Fault.Broken) { return }
    $View.State = 'Not proven'
    $View.Text = "Not proven, $($Fault.Broken -replace ':.*'). $($View.Text)"
    if ($View.Level -ne 'Error') { $View.Level = 'Warning' }
}

function Get-StoryView {
    <#
    .SYNOPSIS
        State, Text and Level of an incident as the journal has it, with the texts of
        docs/design.md, section 3; Why, and Open: whether there is something left to do.
    .PARAMETER Check
        Look at the files of the plan, the copies and the last check too: with a changed one nothing is
        proven any more.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [datetime]$Now = [datetime]::UtcNow, [double]$Uptime = (Get-UptimeSec), [switch]$Check)
    $fault = if ($Check) { Get-StoryFault -Story $Story }
    $lost = $fault.Lost
    $seen = if (-not $lost) { $Story.Verify }
    $view = [PSCustomObject]@{ State = 'Damaged'; Text = 'Not known'; Level = 'Warning'; Why = $Story.Damage; Open = $true; CanShowSimilar = $false; CanContinue = $false }
    if ($Story.ClosedNow -and -not $Story.Damage) {
        $state = Get-ClosedState -Entry $Story.Closed
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        $view.Why = "$($Story.Closed.reason)"
        $view.Open = $false
        if ($fault.Broken) { $view.Level = 'Warning'; $view.Text += ". Not proven any more, $($fault.Broken -replace ':.*')"; $view.Why = $fault.Broken }
    } elseif ($Story.Turn -ceq 'Erase') {
        $control = New-DeleteControl -Messages ([int]$Story.Plan.counts.messages) -Copy $Story.Copy.Outcome -Outcome $Story.Delete.Outcome
        $deleted = Get-DeleteCount -Control $control
        $of = @{ Count = (Get-StoryEraseCount -Story $Story); Before = [int]$Story.Plan.counts.recoverable; Damage = $Story.Damage }
        $of.After = Get-DeleteState -Count $deleted -Unlooked (Get-DeleteUnlooked -Control $control) -Verify $seen.counts
        $state = Get-EraseState @of
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        if (-not $view.Why) { $view.Why = if ($lost) { $lost } else { $Story.Erase.Reason } }
        if ($state.State -cin $script:EraseDone) { $view.Open = [bool]$Story.Damage }
    } elseif ($Story.Restore) {
        $deleted = Get-DeleteCount -Control (New-DeleteControl -Messages ([int]$Story.Plan.counts.messages) -Copy $Story.Copy.Outcome -Outcome $Story.Delete.Outcome)
        $state = Get-RestoreState -Count (Get-RestoreCount -Control (New-RestoreControl -Chosen $Story.Restore.Chosen -Outcome $Story.Restore.Outcome)) -Deleted $deleted -Held (Get-HeldCount -Counts $Story.Plan.counts) -Verify $seen.counts -Erased (Get-StoryEraseCount -Story $Story) -Damage $Story.Damage
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        if (-not $view.Why) { $view.Why = if ($lost) { $lost } else { $Story.Restore.Reason } }
        if ($state.State -eq 'Restored') { $view.Open = [bool]$Story.Damage }
    } elseif ($Story.Delete) {
        $control = New-DeleteControl -Messages ([int]$Story.Plan.counts.messages) -Copy $Story.Copy.Outcome -Outcome $Story.Delete.Outcome
        # Without its list a check proves nothing any more
        if ($lost -and -not $view.Why) { $view.Why = $lost }
        $state = Get-DeleteState -Count (Get-DeleteCount -Control $control) -Unlooked (Get-DeleteUnlooked -Control $control) -Verify $seen.counts -Damage $Story.Damage
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        if (-not $view.Why) { $view.Why = $Story.Delete.Reason }
        if ($state.State -like 'Done*') { $view.Open = [bool]$Story.Damage }
    } elseif ($Story.Copy) {
        # Copies are there: whether the plan may still begin something says nothing about them
        $count = Get-CopyCount -Control (New-CopyControl -Total ([int]$Story.Plan.counts.messages) -Outcome $Story.Copy.Outcome)
        $end = $Story.Copy.End
        $state = Get-CopyState -Count $count -Ended:([bool]$end) -InFolder $end.inFolder -InList ([int]$end.inList) -Damage $Story.Damage
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        if (-not $view.Why) { $view.Why = if ($end) { "$($end.reason)" } else { 'the program ended while it copied' } }
    } elseif ($Story.Plan) {
        $p = $Story.Plan
        $why = $Story.Expired
        if (-not $why -and $Story.Damage) { $why = $Story.Damage }
        if (-not $why -and $Check) { $why = Test-IncidentFile -Path (Join-Path $Story.Path (Split-Path "$($p.file)" -Leaf)) -Sha256 $p.sha256 }
        if (-not $why) { $why = Get-PlanReason -Fact $p -Now $Now -Uptime $Uptime -Computer ([Environment]::MachineName) -Operator (Get-OperatorName) }
        $state = Get-PlanState -Fact $p -Reason $why
        $view.State = $state.State; $view.Text = $state.Text; $view.Level = $state.Level
    } elseif ($Story.Search) {
        $s = $Story.Search
        $o = if ($s.Outcome) { $s.Outcome } else { $s.Before }
        $count = @{ Checked = 0; Messages = 0; With = 0; Similar = 0; SimilarWith = 0; Cut = 0; Recoverable = 0 }
        if ($o) { foreach ($name in @($count.Keys)) { $count[$name] = [int]$o.counts.$name } }
        $state = Get-SearchState -Phase Ended -Total ([int]$s.Intent.total) -Count $count -Interrupted:(-not $s.Outcome -or $s.Outcome.interrupted -eq $true) -Doubt:([bool]"$($s.Intent.doubt)") -Unproven:([bool]("$($s.Intent.condition.messageId)" -and $count.Cut))
        foreach ($name in 'State', 'Text', 'Level') { $view.$name = $state.$name }
        if (-not $view.Why) { $view.Why = if ($s.Outcome) { "$($s.Outcome.reason)" } else { 'the program ended while it searched' } }
        if ($state.State -in 'Nothing found', 'Nothing found, similar only') { $view.Open = [bool]$Story.Damage }
    }
    # An incident without a search is one that never began
    elseif (-not $Story.Damage) { $view.State = 'Draft'; $view.Text = 'Not searched yet'; $view.Level = ''; $view.Open = $false }
    if ($fault.Broken -and -not $Story.Damage -and -not $Story.ClosedNow) {
        Set-NotProvenView -View $view -Fault $fault
        $view.Open = $true; $view.Why = $fault.Broken
    }
    if ($Story.Torn -and -not $view.Why) { $view.Why = 'its last entry was written only in part' }
    if ($Story.Damage) { $view.Level = 'Warning' } elseif ($Story.Ended) { $view.Open = $false }
    $view
}

function Read-IncidentList {
    # Rows of the incidents that are not finished, the newest first, Errors, and Finished: how many
    # others there are. All: those too, for their report or a restore
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root, [switch]$All)
    $rows = @(); $errors = @(); $finished = 0
    if ([System.IO.Directory]::Exists($Root)) {
        try {
            $folders = @([System.IO.Directory]::GetDirectories($Root, 'INC-*') | Sort-Object -Descending)
            $wide = Get-FolderWarning -Path $Root
            if ($wide) { $errors += $wide }
        } catch { $folders = @(); $errors += "The folder of the incidents cannot be read: $(Get-PlainError $_)" }
        foreach ($path in $folders) {
            $number = Split-Path $path -Leaf
            try {
                $story = Get-IncidentStory -Path $path
                $view = Get-StoryView -Story $story -Check
                if (-not $view.Open) {
                    if (-not $story.Search) { continue }
                    $finished++
                    if (-not $All) { continue }
                }
                $busy = ''
                try { (Lock-Incident -Path $path -Tries 1).Dispose() } catch { $busy = Get-PlainError $_ }
                $what = $story.Search.Intent
                $rows += [PSCustomObject]@{
                    RowKey = $number; Incident = $number; State = $view.Text; Why = $(if ($busy) { $busy } else { $view.Why }); Condition = "$($what.text)"; Server = "$($what.server)"
                    Changed = (Format-LocalTime $story.Changed); Operator = $story.Operator; RowLevel = $view.Level
                }
                if ($story.Damage) { $errors += "${number}: $($story.Damage). It can be looked at, but nothing is added to it" }
            } catch {
                # Whatever is wrong with it: it is not gone
                $errors += "${number}: $(Get-PlainError $_)"
                $rows += [PSCustomObject]@{ RowKey = $number; Incident = $number; State = 'Not known'; Why = (Get-PlainError $_); Condition = ''; Server = ''; Changed = ''; Operator = ''; RowLevel = 'Warning' }
            }
        }
    }
    [PSCustomObject]@{ Rows = $rows; Errors = $errors; Finished = $finished }
}

function Read-Incident {
    <#
    .SYNOPSIS
        Everything the window needs to show an incident again: Story, Warning, Mailbox, Map,
        Progress, Control, Condition, Plan (Read-DeletionPlan) or PlanError, and Copy, the control
        of the copies when some were begun, Delete, that of the deletion, Verify (Read-VerifyFile) and
        Restore, the control of the messages that were put back, and Erase, that of the erased ones.
        Fault: Get-StoryFault.
        Asks no server.
        Control.Ready is the table of the messages that were found, filled here and not in the window,
        Copy.Ready that of the copies.
        Throws when the search cannot be shown.
    .PARAMETER Incident
        The open handle: a last line without its end is cut off first (Repair-Incident).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [int]$Most = 1000, [int]$MostCopies = 300, [hashtable]$Incident)
    $story = if ($Incident) { Repair-Incident -Incident $Incident -PassThru } else { Get-IncidentStory -Path $Path }
    if (-not $story.Search) { throw $(if ($story.Damage) { "$($story.Number): $($story.Damage)" } else { "$($story.Number) has no search in it" }) }
    $r = [PSCustomObject]@{ Story = $story; Warning = "$(Get-FolderWarning -Path $Path)"; Mailbox = @(); Map = (New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)); Progress = $null; Control = $null; Condition = $null; Plan = $null; PlanError = ''; Copy = $null; Delete = $null; Verify = $null; Restore = $null; Erase = $null; Parts = @{}; Age = $null; Fault = (Get-StoryFault -Story $story) }
    $intent = $story.Search.Intent
    $file = { param($Name) Join-Path $Path (Split-Path "$Name" -Leaf) }
    $r.Condition = ConvertFrom-ConditionFact $intent.condition
    $scope = Read-IncidentFile -Path (& $file $intent.scope) -Kind 'scope' -Sha256 $intent.scopeSha256
    Assert-RowKind -Name "$($intent.scope)" -Row $scope.Rows -Kind 'mailbox'
    $r.Mailbox = @(foreach ($m in $scope.Rows) {
        $address = "$($m.address)"
        $r.Map[$address] = $address
        foreach ($a in $m.alias) { $r.Map["$a"] = $address }
        [PSCustomObject]@{ Address = $address; HasArchive = [bool]$m.hasArchive; Json = $null; Fact = [PSCustomObject]@{ Guid = "$($m.guid)"; Type = "$($m.type)"; Hold = "$($m.hold)"; HoldKind = "$($m.holdKind)"; Archive = "$($m.archive)"; Dn = "$($m.dn)"; Why = "$($m.why)"; Alias = @($m.alias) } }
    })
    if ($r.Mailbox.Count -ne $intent.total) { throw "$($story.Number): the list of the mailboxes is not complete" }
    $r.Progress = New-SearchProgress -Mailbox $r.Mailbox
    $done = if ($story.Search.Outcome) { $story.Search.Outcome } else { $story.Search.Before }
    if ($done) {
        $found = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
        $n = 0
        $k = -1
        $result = Read-IncidentFile -Path (& $file $done.file) -Kind 'search' -Sha256 $done.sha256
        Assert-RowKind -Name "$($done.file)" -Row $result.Rows -Kind 'mailbox', 'item'
        foreach ($part in $result.Fact.parts) { $r.Parts["$($part.search)"] = $part }
        foreach ($row in $result.Rows) {
            $k++
            if ($row.t -ceq 'mailbox') {
                $one = $r.Progress["$($row.address)"]
                if (-not $one) { throw "$($story.Number): the result has a mailbox that was not searched" }
                $n++
                $one.State = $(if ($row.state -ceq 'Checked') { 'Checked' } else { 'NotChecked' }); $one.Kind = "$($row.kind)"; $one.Reason = "$($row.reason)"
                $one.NextKind = "$($row.nextKind)"; $one.NextReason = "$($row.nextReason)"; $one.Late = [int]$row.late; $one.Part = [int]$row.part
            } else {
                $i = ConvertFrom-ItemText -Row $row
                # As it stands there: making thousands of lines anew takes seconds
                $i.Json = $result.Text[$k]
                if (-not $found.ContainsKey($i.Mailbox)) { $found[$i.Mailbox] = @{ Found = @(); NotExact = @() } }
                $found[$i.Mailbox][$(if ($i.Exact) { 'Found' } else { 'NotExact' })] += $i
            }
        }
        if ($n -ne $r.Mailbox.Count) { throw "$($story.Number): the result has $n of $($r.Mailbox.Count) mailboxes" }
        foreach ($address in $found.Keys) {
            $one = $r.Progress[$address]
            $one.Found = $found[$address].Found; $one.NotExact = $found[$address].NotExact
            Set-ResultRow -Result $one -Condition $r.Condition
        }
    }
    $r.Age = Get-SearchAge -Progress $r.Progress -Parts $r.Parts
    # Counted here: in the window it would take too long
    $r.Control = New-SearchControl -Mailbox @() -Progress $r.Progress -MeetingKey ([string[]]@($done.known))
    $rows = Get-MailboxRow -Progress $r.Progress -Show Found -Most $Most -Address ([string[]]@($r.Control.Hits.Keys))
    $r.Control.Ready = @{ Show = 'Found'; Changes = $r.Control.Changes; Total = $rows.Total; Count = $rows.Rows.Count; Table = (ConvertTo-DataTable @($rows.Rows)) }
    if ($story.Plan) {
        try { $r.Plan = Read-DeletionPlan -Path (& $file $story.Plan.file) -Sha256 $story.Plan.sha256 } catch { $r.PlanError = "$_" }
    }
    if ($story.Copy) {
        $r.Copy = New-CopyControl -Total ([int]$story.Plan.counts.messages) -Outcome $story.Copy.Outcome
        if ($r.Plan) { $r.Copy.Rows = $r.Plan.Items }
        $end = $story.Copy.End
        if ($end) { $r.Copy.InFolder = $end.inFolder; $r.Copy.InList = [int]$end.inList; $r.Copy.File = "$($end.file)"; $r.Copy.Sha256 = "$($end.sha256)"; $r.Copy.Reason = "$($end.reason)" }
        else { $r.Copy.Reason = 'the program ended while it copied' }
        # Drawn here and not in the window, as the table of the messages that were found
        $rows = Get-CopyRow -Control $r.Copy -Most $MostCopies
        $r.Copy.Ready = @{ Changes = $r.Copy.Changes; Total = $rows.Total; Count = $rows.Rows.Count; Table = (ConvertTo-DataTable @($rows.Rows)) }
    }
    if ($story.Delete) {
        $r.Delete = New-DeleteControl -Messages ([int]$story.Plan.counts.messages) -Copy $story.Copy.Outcome -Outcome $story.Delete.Outcome
        if ($r.Plan) { $r.Delete.Rows = $r.Plan.Items }
        $r.Delete.Reason = $story.Delete.Reason
        $rows = Get-DeleteRow -Control $r.Delete -Most $MostCopies
        $r.Delete.Ready = @{ Changes = $r.Delete.Changes; Total = $rows.Total; Count = $rows.Rows.Count; Table = (ConvertTo-DataTable @($rows.Rows)) }
        # A list that is damaged takes away the check, not the incident: the mailboxes can be checked again
        if ($story.Verify) {
            try { $r.Verify = Read-VerifyFile -Path (& $file $story.Verify.file) -Sha256 $story.Verify.sha256 -Most $MostCopies }
            catch { $story.Verify = $null; $r.Delete.Reason = "the list of the last check cannot be used: $_" }
        }
    }
    if ($story.Restore) {
        $r.Restore = New-RestoreControl -Chosen $story.Restore.Chosen -Outcome $story.Restore.Outcome
        if ($r.Plan) { $r.Restore.Rows = $r.Plan.Items }
        $r.Restore.Reason = $story.Restore.Reason
        $rows = Get-RestoreRow -Control $r.Restore -Most $MostCopies
        $r.Restore.Ready = @{ Changes = $r.Restore.Changes; Total = $rows.Total; Count = $rows.Rows.Count; Table = (ConvertTo-DataTable @($rows.Rows)) }
    }
    if ($story.Erase) {
        $r.Erase = New-EraseControl -Chosen $story.Erase.Chosen -Outcome $story.Erase.Outcome
        if ($r.Plan) { $r.Erase.Rows = $r.Plan.Items }
        $r.Erase.Reason = $story.Erase.Reason
        $rows = Get-EraseRow -Control $r.Erase -Restored $(if ($r.Restore) { $r.Restore.Outcome }) -Most $MostCopies
        $r.Erase.Ready = @{ Changes = $r.Erase.Changes; Total = $rows.Total; Count = $rows.Rows.Count; Table = (ConvertTo-DataTable @($rows.Rows)) }
    }
    $r
}
