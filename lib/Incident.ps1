#Requires -Version 5.1
<#
.SYNOPSIS
    What a search says: its state with the exact texts of docs/design.md, section 3, and the
    rows of its tables.
.DESCRIPTION
    No controls and no server here. A level is a name: Working (blue), Warning (yellow) or
    nothing (grey). No search is green: only a proven deletion is (Get-DeleteState).
#>

function ConvertTo-Sentence {
    # A reason that stands alone: with a capital letter
    [CmdletBinding()]
    param([string]$Text)
    if ($Text) { $Text.Substring(0, 1).ToUpperInvariant() + $Text.Substring(1) }
}

function Format-Count {
    # '1 mailbox', '3 mailboxes'
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Count, [Parameter(Mandatory)][ValidateSet('mailbox', 'message', 'deleted message', 'restored message', 'erased message', 'other message', 'other deleted message', 'similar message', 'calendar entry', 'hour', 'copy')][string]$Of)
    "$Count $(if ($Count -eq 1) { $Of } else { switch ($Of) { 'mailbox' { 'mailboxes' } 'calendar entry' { 'calendar entries' } 'copy' { 'copies' } default { "${Of}s" } } })"
}

function Format-LocalTime {
    # In the time of the operator. The window names the zone once, a file in every row
    [CmdletBinding()]
    param($Time, [switch]$Zone)
    if ($null -eq $Time) { return '' }
    ([datetime]$Time).ToLocalTime().ToString($(if ($Zone) { 'yyyy-MM-dd HH:mm:ss zzz' } else { 'yyyy-MM-dd HH:mm:ss' }), [cultureinfo]::InvariantCulture)
}

function Get-ZoneText {
    # Once on a page and not in every row
    [CmdletBinding()]
    param()
    "Times: $([System.TimeZoneInfo]::Local.DisplayName)"
}

function Format-SearchCondition {
    # What was really searched for, for the window, the operator log and a file
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Condition)
    $c = $Condition
    @(
        if ($c.MessageId) { "MessageId $($c.MessageId)" }
        if ($c.Sender) { "sender contains '$($c.Sender)'" }
        if ($c.Subject) { "subject contains '$($c.Subject)'" }
        if ($c.From) { "received from $(Format-LocalTime $c.From -Zone)" }
        if ($c.Before) { "received before $(Format-LocalTime $c.Before -Zone)" }
        if ($null -ne $c.HasAttachment) { if ($c.HasAttachment) { 'with attachment' } else { 'without attachment' } }
    ) -join '; '
}

function Get-SearchState {
    <#
    .SYNOPSIS
        State of a search: State, Text, Level, and what can be done: CanStop, CanContinue (with
        ContinueText) and CanShowSimilar.
    .PARAMETER Phase
        Draft, Running or Ended.
    .PARAMETER Total
        Mailboxes that were asked for. All of them are in the text, read or not.
    .PARAMETER Count
        New-SearchControl.
    .PARAMETER Interrupted
        Stopped by the operator, or the connection was lost.
    .PARAMETER Doubt
        The list of mailboxes may not be complete: then nothing found is no good news.
    .PARAMETER Unproven
        Of a message among those that were found the server shows only the beginning of the MessageId.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Draft', 'Running', 'Ended')][string]$Phase, [int]$Total, [hashtable]$Count, [switch]$Interrupted, [switch]$Doubt, [switch]$Unproven)
    $view = [PSCustomObject]@{ State = 'Draft'; Text = 'Not searched yet'; Level = ''; CanStop = $false; CanContinue = $false; ContinueText = 'Continue'; CanShowSimilar = $false }
    if ($Phase -eq 'Draft') { return $view }
    $left = $Total - $Count.Checked
    $view.CanShowSimilar = $Count.Similar -gt 0
    if ($Phase -eq 'Running') {
        $view.State = 'Searching'
        $view.Text = "Checked $($Count.Checked) of $(Format-Count $Total mailbox), found $($Count.Messages)"
        $view.Level = 'Working'
        $view.CanStop = $true
        return $view
    }
    $view.CanContinue = $left -gt 0
    if ($Interrupted -and $left -gt 0) {
        $view.State = 'Search stopped'
        $view.Text = "Search not finished: $(Format-Count $left mailbox) not checked"
        $view.Level = 'Warning'
        return $view
    }
    $view.ContinueText = 'Retry unchecked'
    if ($Count.Messages -gt 0) {
        $view.State = if ($left) { 'Found, incomplete' } else { 'Found' }
        $view.Text = "$(Format-Count $Count.Messages message) in $(Format-Count $Count.With mailbox)$(if ($left) { ", $left could not be checked" })"
        $view.Level = if ($left) { 'Warning' } else { 'Working' }
    } elseif ($left -gt 0) {
        $view.State = 'Nothing found, incomplete'
        $view.Text = "Not found in $(Format-Count $Count.Checked mailbox), $left could not be checked"
        $view.Level = 'Warning'
    } elseif ($Count.Similar -gt 0) {
        $view.State = 'Nothing found, similar only'
        $view.Text = "Not found, but $(Format-Count $Count.Similar message) in $(Format-Count $Count.SimilarWith mailbox) $(if ($Count.Similar -eq 1) { 'has' } else { 'have' }) a MessageId that contains this one"
        $view.Level = 'Warning'
    } else {
        $view.State = 'Nothing found'
        $view.Text = "Not found in $(Format-Count $Total mailbox)"
    }
    if ($Doubt -or $Unproven) { $view.Level = 'Warning' }
    $view
}

function Get-SearchDetail {
    <#
    .SYNOPSIS
        The lines under the state: what was searched for, and all that its text leaves out.
    .PARAMETER Where
        The mailboxes in words, with the address of EWS.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Count, [string]$Where, [string]$Reason)
    $lines = @("Searched for: $(Format-SearchCondition $Condition). $Where".Trim())
    if ($Reason) { $lines += "Why: $Reason" }
    $more = @(
        if ($View.State -eq 'Search stopped' -and $Count.Messages) { "found so far: $(Format-Count $Count.Messages message) in $(Format-Count $Count.With mailbox)" }
        if ($Count.Recoverable) { "in Recoverable Items: $(Format-Count $Count.Recoverable message)" }
        if ($Count.Cut) { "$(Format-Count $Count.Cut message) $(if ($Condition.MessageId) { 'not proven: the server shows only the beginning of the MessageId' } else { 'with a MessageId of which the server shows only the beginning' })" }
        if ($Count.Similar -and $View.State -ne 'Nothing found, similar only') { "$(Format-Count $Count.Similar message) with a similar MessageId, listed apart" }
        if ($Count.Again -and $View.State -eq 'Searching') { 'an invitation was found: the other calendars are checked for its entry' }
    )
    if ($more) {
        $text = $more -join '; '
        $lines += $text.Substring(0, 1).ToUpperInvariant() + $text.Substring(1)
    }
    $lines -join "`n"
}

function Get-ItemPlace {
    # Where in the mailbox: the archive and Recoverable Items are named
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Item)
    if ($Item.InArchive) { if ($Item.InRecoverable) { 'Archive, Recoverable Items' } else { 'Archive' } }
    elseif ($Item.InRecoverable) { 'Recoverable Items' } else { 'Mailbox' }
}

function Get-ItemMatch {
    # How well a message fits the MessageId that was searched for. Empty without one
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)][hashtable]$Condition)
    if ($Item.Type -eq 'Meeting') { 'calendar entry of the invitation' }
    elseif (-not $Item.Exact) { 'another MessageId' }
    elseif (-not $Condition.MessageId) { if ($Item.Cut) { 'MessageId cut' } else { '' } }
    elseif ($Item.Cut) { 'not proven: MessageId cut' }
    else { 'exact' }
}

function ConvertTo-MessageRow {
    # One row per message, for the tab Mailbox and for files. Bytes of the size and the ids stay out of the table
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][array]$Item, [Parameter(Mandatory)][hashtable]$Condition, [switch]$Zone)
    foreach ($i in $Item) {
        if (-not $i) { continue }
        $match = Get-ItemMatch -Item $i -Condition $Condition
        [PSCustomObject]@{
            RowKey = $i.ItemId; Mailbox = $i.Mailbox; Place = (Get-ItemPlace -Item $i); Folder = $i.FolderPath
            Received = (Format-LocalTime $i.Received -Zone:$Zone); From = $(if ($i.SenderName -and $i.SenderName -ne $i.SenderAddress) { "$($i.SenderName) <$($i.SenderAddress)>" } else { $i.SenderAddress })
            Subject = $i.Subject; SizeKB = [int][math]::Ceiling($i.Size / 1024); Attachments = $(if ($i.HasAttachment) { 'yes' } else { 'no' })
            MessageId = $i.MessageId; Match = $match; Class = $i.ItemClass; SenderAddress = $i.SenderAddress
            RowLevel = $(if ($match -like 'not proven*' -or -not $i.Exact) { 'Warning' } else { '' })
        }
    }
}

function ConvertTo-FolderRow {
    # Rows of one mailbox for the tab Incident: its messages by folder
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [Parameter(Mandatory)][hashtable]$Condition, [switch]$Similar)
    # Folder ids may differ in upper and lower case only
    $groups = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::Ordinal)
    foreach ($i in $(if ($Similar) { $Result.NotExact } else { $Result.Found })) {
        if (-not $i) { continue }
        $match = Get-ItemMatch -Item $i -Condition $Condition
        $key = "$($Result.Address)|$($i.FolderId)|$($i.Type)|$match"
        if (-not $groups.Contains($key)) { $groups[$key] = @{ Item = $i; Match = $match; Count = 0; Last = $i.Received } }
        $g = $groups[$key]
        $g.Count++
        if ($i.Received -and (-not $g.Last -or $i.Received -gt $g.Last)) { $g.Last = $i.Received }
    }
    $note = if ($Result.State -ne 'Checked') { 'not all of the mailbox was read' } else { '' }
    foreach ($key in $groups.Keys) {
        $g = $groups[$key]
        [PSCustomObject]@{
            RowKey = $key; Mailbox = $Result.Address; Type = $(switch ($g.Item.Type) { 'Meeting' { 'Calendar' } default { $_ } }); Place = (Get-ItemPlace -Item $g.Item); Folder = $g.Item.FolderPath
            Messages = $g.Count; Received = (Format-LocalTime $g.Last); State = (@($g.Match, $note | Where-Object { $_ }) -join '; ')
            From = $g.Item.SenderAddress; Subject = $g.Item.Subject
            RowLevel = $(if ($note -or $Similar -or $g.Match -like 'not proven*') { 'Warning' } else { '' })
        }
    }
}

function Get-MailboxRow {
    <#
    .SYNOPSIS
        Rows for the table of the tab Incident. Returns Rows and Total.
    .PARAMETER Show
        Found, NotChecked, Similar or All: one row for each mailbox without a message too.
    .PARAMETER Most
        Rows at most. The file has all of them.
    .PARAMETER Address
        Only these mailboxes: the ones that have such a row.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][ValidateSet('Found', 'NotChecked', 'Similar', 'All')][string]$Show, [int]$Most = [int]::MaxValue, [AllowEmptyCollection()][string[]]$Address)
    $rows = New-Object System.Collections.ArrayList
    $total = 0
    $of = @{ Progress = $Progress }
    if ($PSBoundParameters.ContainsKey('Address')) { $of.Address = $Address }
    foreach ($r in Get-ProgressResult @of) {
        if ($Show -in 'Found', 'All') { foreach ($row in $r.Rows) { $total++; if ($rows.Count -lt $Most) { $null = $rows.Add($row) } } }
        if ($Show -in 'Similar', 'All') { foreach ($row in $r.SimilarRows) { $total++; if ($rows.Count -lt $Most) { $null = $rows.Add($row) } } }
        if (($Show -in 'NotChecked', 'All' -and $r.State -ne 'Checked') -or ($Show -eq 'All' -and $r.Found.Count + $r.NotExact.Count -eq 0)) {
            $total++
            if ($rows.Count -lt $Most) {
                $null = $rows.Add([PSCustomObject]@{ RowKey = "$($r.Address)|"; Mailbox = $r.Address; Type = ''; Place = ''; Folder = ''; Messages = 0; Received = ''; State = $(if ($r.State -eq 'Checked') { 'checked, not found' } else { "not checked: $($r.Reason)" }); From = ''; Subject = ''; RowLevel = $(if ($r.State -eq 'Checked') { '' } else { 'Warning' }) })
            }
        }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $total }
}

function Get-ProgressResult {
    # Results of a search in the order of their addresses. The job writes into the table meanwhile
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [AllowEmptyCollection()][string[]]$Address)
    [System.Threading.Monitor]::Enter($Progress.SyncRoot)
    try { $all = @(if ($PSBoundParameters.ContainsKey('Address')) { foreach ($a in $Address) { $Progress[$a] } } else { $Progress.Values }) } finally { [System.Threading.Monitor]::Exit($Progress.SyncRoot) }
    $all | Sort-Object -Property Address
}

function Get-UncheckedProblem {
    <#
    .SYNOPSIS
        Problems of a search that has ended: the mailboxes that could not be checked, by reason.
    .PARAMETER Server
        Who was asked for them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][string]$Server, [string]$Reason)
    $byReason = [ordered]@{}
    [System.Threading.Monitor]::Enter($Progress.SyncRoot)
    try { $all = @($Progress.Values) } finally { [System.Threading.Monitor]::Exit($Progress.SyncRoot) }
    foreach ($r in $all) {
        if ($r.State -eq 'Checked') { continue }
        $why = "$($r.Reason)"
        # The same answer names another mailbox each time
        if ($why.IndexOf($r.Address, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $why = $why -replace [regex]::Escape($r.Address), 'the mailbox' }
        if (-not $byReason.Contains($why)) { $byReason[$why] = New-Object System.Collections.ArrayList }
        $null = $byReason[$why].Add($r.Address)
    }
    if ($Reason) { New-Problem -Kind Incomplete -Server $Server -Text $Reason }
    $shown = 0
    foreach ($why in $byReason.Keys) {
        if (++$shown -gt 20) { New-Problem -Kind Incomplete -Server $Server -Text "$($byReason.Count - 20) more reasons: see the list of mailboxes that could not be checked"; break }
        $who = [string[]]$byReason[$why].ToArray()
        [array]::Sort($who)
        New-Problem -Kind Incomplete -Server $Server -Text $why -Detail "$(Format-Count $who.Count mailbox): $(@($who | Select-Object -First 5) -join ', ')$(if ($who.Count -gt 5) { " and $($who.Count - 5) more" })"
    }
}

function Get-TrackingProblem {
    # Problems of the list of deliveries, by server
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [string]$ServersError, [int]$Limit = $script:TrackingLimit)
    if ($ServersError) { New-Problem -Kind Incomplete -Text "The other Exchange servers are not known and were not asked: $ServersError" }
    foreach ($s in Get-TrackingServer -Control $Control) {
        if ($s.State -ne 'Read') { New-Problem -Kind Incomplete -Server $s.Server -Text $s.Error; continue }
        if ($s.Limit) { New-Problem -Kind Limit -Server $s.Server -Text "More than $Limit deliveries match, only $Limit were read" }
        if ($s.Error) { New-Problem -Kind Warning -Server $s.Server -Text $s.Error }
    }
}

function Get-TrackingView {
    <#
    .SYNOPSIS
        Head of the list of deliveries: Text and Level. A list from which something is missing
        says INCOMPLETE and names the servers.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Draft', 'Running', 'Ended')][string]$Phase, [hashtable]$Control, $Ask, [string]$ServersError, [int]$Missing, [string]$MissingText = 'delivered, but not found in the mailbox', [string]$Failed)
    if ($Phase -eq 'Draft') { return [PSCustomObject]@{ Text = 'Not asked yet'; Level = ''; Incomplete = $false } }
    if ($Ask.Why) { return [PSCustomObject]@{ Text = "Not asked. $($Ask.Why)"; Level = 'Warning'; Incomplete = $true } }
    $servers = @(Get-TrackingServer -Control $Control)
    if ($Phase -eq 'Running') { return [PSCustomObject]@{ Text = "Asked $($Control.Done) of $($servers.Count) servers"; Level = 'Working'; Incomplete = $true } }
    $bad = @($servers | Where-Object { $_.State -eq 'Failed' } | ForEach-Object { $_.Server })
    $open = @($servers | Where-Object { $_.State -eq 'Waiting' } | ForEach-Object { $_.Server })
    $limited = @($servers | Where-Object { $_.Limit } | ForEach-Object { $_.Server })
    $why = @(
        if ($Failed) { $Failed }
        if ($bad) { "no answer from $($bad -join ', ')" }
        if ($open) { "$($open -join ', ') not asked to the end" }
        if ($limited) { "only a part from $($limited -join ', ')" }
        if ($ServersError) { 'the other servers are not known' }
    )
    $lost = if ($Missing) { "$Missing $MissingText. " } else { '' }
    if ($why) { [PSCustomObject]@{ Text = "${lost}INCOMPLETE: $($why -join '; ')"; Level = 'Warning'; Incomplete = $true } }
    else { [PSCustomObject]@{ Text = "${lost}All $($servers.Count) servers have answered, $($Ask.Text)"; Level = $(if ($Missing) { 'Warning' } else { '' }); Incomplete = $false } }
}

function Get-SimilarCondition {
    <#
    .SYNOPSIS
        Find similar: Sender and Subject of a message, to search for others like it. The sender may
        give each recipient another MessageId.
    #>
    [CmdletBinding()]
    param([string]$Sender, [string]$Subject)
    # A control character cannot be searched for: the longest part without one
    $part = @("$Subject" -split '[\x00-\x1F]+' | Sort-Object -Property Length -Descending)[0]
    [PSCustomObject]@{ Sender = "$Sender".Trim(' ', '<', '>'); Subject = "$part".Trim() }
}

function Set-ResultRow {
    # The rows of a result for the table. Made by the thread that has read the mailbox: for
    # thousands of them the window would stand still
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result, [Parameter(Mandatory)][hashtable]$Condition)
    $Result.Rows = @(if (@($Result.Found).Count -gt 0) { ConvertTo-FolderRow -Result $Result -Condition $Condition })
    $Result.SimilarRows = @(if (@($Result.NotExact).Count -gt 0) { ConvertTo-FolderRow -Result $Result -Condition $Condition -Similar })
}

function ConvertTo-SearchExport {
    # Rows of a file: every message, and the mailboxes without one that belong to the choice. Those
    # that were not read are always in it: a file goes on without the window that names them
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][ValidateSet('Found', 'NotChecked', 'Similar', 'All')][string]$Show)
    $row = {
        param($Result, $Message)
        [PSCustomObject]@{
            Mailbox = $Result.Address; Checked = $(if ($Result.State -eq 'Checked') { 'yes' } else { 'no' }); Reason = $(if ($Result.State -eq 'Checked') { '' } else { $Result.Reason })
            Match = $Message.Match; Place = $Message.Place; Folder = $Message.Folder; Received = $Message.Received; From = $Message.From; Subject = $Message.Subject
            SizeKB = $Message.SizeKB; Attachments = $Message.Attachments; MessageId = $Message.MessageId; Class = $Message.Class
        }
    }
    foreach ($r in Get-ProgressResult -Progress $Progress) {
        $items = @(if ($Show -in 'Found', 'All') { $r.Found }; if ($Show -in 'Similar', 'All') { $r.NotExact }) | Where-Object { $_ }
        foreach ($m in ConvertTo-MessageRow -Item @($items) -Condition $Condition -Zone) { & $row $r $m }
        if (-not $items -and ($Show -eq 'All' -or $r.State -ne 'Checked')) { & $row $r $null }
    }
}
