#Requires -Version 5.1
<#
.SYNOPSIS
    The check after a deletion: search all mailboxes of the incident once more by its conditions.
.DESCRIPTION
    docs/design.md, section 3. The same search as at the beginning (lib/MailboxSearch.ps1), in the
    mailboxes that are there now: the list is read again. A message whose subject was changed does not
    fit the conditions any more, so green says something of every message of the plan, also of those it
    has held back: the server has confirmed its deletion, or it was looked for by its id, its MessageId
    and its SearchKey in its mailbox and by its MessageId in all others. While the plan has at most 200
    different MessageIds all mailboxes are searched for each of them: one that lies in Recoverable Items
    may have been put back since, or moved to somebody else. Mailboxes the operator has left out are not
    searched and are never counted as clean. It reads only.
#>

# Retry unchecked keeps what was read before, but not longer than this
$script:VerifyKeptMin = 60

function Reset-OldReading {
    # What was read too long ago says nothing of now: those mailboxes are read again
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [datetime]$Now = [datetime]::UtcNow)
    $before = $Now.AddMinutes(-$script:VerifyKeptMin)
    foreach ($r in $Progress.Values) {
        if ($r.State -ne 'Checked' -or ($r.At -and $r.At -ge $before -and $r.At -le $Now)) { continue }
        $r.State = 'NotChecked'; $r.Kind = 'Waiting'; $r.Reason = 'not read yet'; $r.At = $null
        $r.Found = $r.NotExact = $r.Rows = $r.SimilarRows = @()
    }
}

function Get-HeldRow {
    # The messages the plan has kept out although they were found, with a number below 0: a green word
    # speaks of them too. Not those that lay in Recoverable Items, not copies, and nothing of a mailbox left out
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File)
    $out = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $File.Rows) { if ($r.t -ceq 'mailbox' -and $r.state -ceq 'left out') { $null = $out.Add("$($r.address)") } }
    $n = 0
    foreach ($r in $File.Rows) {
        if ($r.t -cne 'skipped' -or $r.skip -cin 'in Recoverable Items', 'copy in a quarantine' -or $out.Contains("$($r.mailbox)")) { continue }
        $r | Add-Member -NotePropertyName no -NotePropertyValue (--$n) -Force
        $r
    }
}

function Get-AddedMailbox {
    # Those that had come since the search when one of the checks of this plan was made: Mailbox, rows with
    # Address and Guid, and Broken. With a file that is not what it was nobody knows all of them, however
    # many good checks came after it
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][int]$Plan)
    $by = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $broken = $false
    foreach ($e in (Read-IncidentJournal -Path $Path).Entries) {
        if ($e.type -cne 'VERIFY' -or [int]$e.plan -ne $Plan) { continue }
        try { $rows = (Read-IncidentFile -Path (Join-Path $Path (Split-Path "$($e.file)" -Leaf)) -Kind 'verify' -Sha256 $e.sha256).Rows } catch { $broken = $true; continue }
        foreach ($r in $rows) { if ($r.added -eq $true) { $by["$($r.address)"] = [PSCustomObject]@{ Address = "$($r.address)"; Guid = "$($r.guid)" } } }
    }
    [PSCustomObject]@{ Mailbox = @($by.Values); Broken = $broken }
}

function Set-VerifyScope {
    <#
    .SYNOPSIS
        Before the check begins: the mailboxes of the scope as they are now. Changes Progress and the
        queue of Control, and returns Mailbox, the rows to search, Added, those that were not there when
        the search was made (Address and Guid), and Renamed, new addresses by the ones of the plan.
    .DESCRIPTION
        A mailbox is known again by its GUID, and keeps the address of the plan as its name here. When
        Exchange does not give the GUID now, its address alone does not make it the same mailbox. One
        that is gone, or of which Exchange does not say whether it has an archive, stays not checked. One
        that has got an archive since it was read is read again.
    .PARAMETER Row
        Rows of Read-MailboxList without the quarantine.
    .PARAMETER Former
        Get-AddedMailbox: they cannot leave the list without a word either.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Row, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [AllowEmptyCollection()][array]$Former = @())
    $now = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $byGuid = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $Row) { $now["$($m.Address)"] = $m; if ("$($m.Fact.Guid)" -and "$($m.Fact.Guid)" -cne 'not known') { $byGuid["$($m.Fact.Guid)"] = $m } }
    # The names here, and the addresses of now that belong to one of them
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $taken = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $renamed = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $all = New-Object System.Collections.ArrayList
    $added = New-Object System.Collections.ArrayList
    $known = @(foreach ($m in $File.Rows) { if ($m.t -ceq 'mailbox') { $m } })
    Invoke-SearchLocked $Control {
        $put = {
            param($Address, $New)
            $Control.Rows.Remove($Address)
            if ($Progress[$Address]) { Add-SearchCount -Control $Control -Result $Progress[$Address] -Sign -1 }
            Add-SearchCount -Control $Control -Result $New -Sign 1
            $Progress[$Address] = $New
        }
        $take = {
            param($Address, $Mailbox)
            if ($Mailbox.Fact.Archive -cnotin 'yes', 'no') { & $put $Address (New-MailboxResult -Address $Address -Kind 'NoMailbox' -Reason 'Exchange did not say whether it has an archive'); return }
            if ("$($Mailbox.Address)" -ne $Address) { $Mailbox = [PSCustomObject]@{ Address = $Address; Smtp = "$($Mailbox.Address)"; HasArchive = $Mailbox.HasArchive; Fact = $Mailbox.Fact } }
            $null = $all.Add($Mailbox)
            $old = $Progress[$Address]
            if ($Control.Rows[$Address]) { $Control.Rows[$Address] = $Mailbox; return }
            if ($old.State -eq 'Checked' -and ($old.WithArchive -or -not $Mailbox.HasArchive)) { return }
            & $put $Address (New-MailboxResult -Address $Address)
            $Control.Rows[$Address] = $Mailbox
            $Control.Queue.Enqueue($Address)
        }
        $again = {
            param($Address, $Guid, $LeftOut)
            $null = $names.Add($Address)
            $n = $now[$Address]
            if ($Guid -and $Guid -cne 'not known' -and "$($n.Fact.Guid)" -ne $Guid) {
                $why = if (-not $n) { 'it is not in the list of mailboxes any more' } elseif ("$($n.Fact.Guid)" -cin '', 'not known') { 'Exchange did not say which mailbox has its address now' } else { 'its address belongs to another mailbox now' }
                # Nobody can call that one a new mailbox either
                if ($n -and "$($n.Fact.Guid)" -cin '', 'not known') { $null = $taken.Add("$($n.Address)") }
                $n = $byGuid[$Guid]
                if ($n) { $renamed[$Address] = "$($n.Address)" }
            } elseif (-not $n) { $why = 'it is not in the list of mailboxes any more' }
            if ($n) { $null = $taken.Add("$($n.Address)") }
            if ($LeftOut) { return }
            if ($n) { & $take $Address $n } else { & $put $Address (New-MailboxResult -Address $Address -Kind 'NoMailbox' -Reason $why) }
        }
        foreach ($m in $known) { & $again "$($m.address)" "$($m.guid)" ($m.state -ceq 'left out') }
        foreach ($m in $Former) { if (-not $names.Contains($m.Address)) { & $again $m.Address $m.Guid $false; $null = $added.Add($m) } }
        foreach ($m in $Row) {
            if ($taken.Contains("$($m.Address)")) { continue }
            $guid = "$($m.Fact.Guid)"
            # It has the address that one of the plan had
            $address = if ($names.Contains("$($m.Address)")) { "$($m.Address) ($guid)" } else { "$($m.Address)" }
            if (-not $names.Add($address)) { continue }
            $null = $added.Add([PSCustomObject]@{ Address = $address; Guid = $guid })
            & $take $address $m
        }
        $Control.Scope = $known.Count + $added.Count - @($known | Where-Object { $_.state -ceq 'left out' }).Count
    }
    [PSCustomObject]@{ Mailbox = @($all); Added = @($added); Renamed = $renamed }
}

function Get-ErasedNumber {
    # Messages the server has confirmed to be erased for good, by number. Outcome: of the erasing
    [CmdletBinding()]
    param([hashtable]$Outcome)
    $by = @{}
    if ($Outcome) { foreach ($no in $Outcome.Keys) { $o = $Outcome[$no]; if ($o.outcome -ceq 'OK' -and $o.code -cne $script:EraseNotSaid) { $by[[int]$no] = $true } } }
    $by
}

function Find-DeletedMessage {
    # The deleted messages of the plan that the search has found in Recoverable Items: Place as of Find-PlannedItem, by number
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Progress)
    $place = @{}
    $before = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $File.Rows) {
        if ($r.t -ceq 'mailbox') { continue }
        $null = $before.Add("$($r.itemId)")
        if ($r.t -cne 'item' -or $Outcome[[int]$r.no].outcome -cne 'OK') { continue }
        if (-not $of[$r.mailbox]) { $of[$r.mailbox] = New-Object System.Collections.ArrayList }
        $null = $of[$r.mailbox].Add($r)
    }
    foreach ($address in $of.Keys) {
        # What lay there when the plan was made is not one of its messages
        $bin = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
        foreach ($purged in $false, $true) {
            foreach ($i in $Progress[$address].Found) {
                if (-not $i -or -not $i.InRecoverable -or -not $i.SearchKey -or $before.Contains("$($i.ItemId)") -or $i.FolderPath -match $script:NotDeletedPlace -or ($i.FolderPath -notmatch $script:UserBin) -ne $purged) { continue }
                $mark = "$($i.SearchKey)`n$($i.MessageId)"
                if (-not $bin[$mark]) { $bin[$mark] = New-Object System.Collections.Queue }
                $bin[$mark].Enqueue($purged)
            }
        }
        foreach ($r in $of[$address]) {
            $mark = "$($r.searchKey)`n$($r.messageId)"
            if ($bin[$mark].Count) { $place[[int]$r.no] = [PSCustomObject]@{ Place = 'Recoverable'; Text = ''; Kind = ''; Ids = @(); Purged = $bin[$mark].Dequeue() } }
        }
    }
    $place
}

# More different MessageIds are not looked for in all mailboxes
$script:VerifyMostIds = 200

function Step-PlannedLook {
    <#
    .SYNOPSIS
        One thread of Find-OpenMessage: take one mailbox after the other and look for its messages.
        After three in a row that the server did not answer for, no other one is begun.
    .PARAMETER Work
        Queue of addresses, Open and Found by address, Done and Silent.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][hashtable]$Work, [Parameter(Mandatory)][hashtable]$Control)
    while ($true) {
        # Not inside the lock: $Control is another one there
        if ($Control.Stop -or $Control.Lost) { return }
        $address = Invoke-SearchLocked $Work { if ($Work.Queue.Count -and $Work.Silent -lt 3) { $Work.Queue.Dequeue() } }
        if (-not $address) { return }
        $found = Find-PlannedItem -Run $Run -Mailbox $address -Item @($Work.Open[$address])
        $quiet = @($found.Values | Where-Object { $_.Kind -in $script:SilentKinds }).Count -gt 0
        Invoke-SearchLocked $Work { $Work.Found[$address] = $found; $Work.Done++; if ($quiet) { $Work.Silent++ } elseif ($Work.Silent -lt 3) { $Work.Silent = 0 } }
    }
}

function Get-VerifyLook {
    # How far Find-OpenMessage is, for Get-DeleteState: Kind, Done, Total and Ids, or nothing before it
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    $l = $Control.Look
    if ($l) { @{ Kind = $l.Kind; Done = $(if ($l.Search) { [int]$l.Search.Checked } else { [int]$l.Done }); Total = [int]$l.Total; Ids = [int]$l.Ids } }
}

function Find-OpenMessage {
    <#
    .SYNOPSIS
        Where every message of the plan is now, also those it has held back (Get-HeldRow), whatever the
        conditions of the search find: Place by number (Find-PlannedItem), without those the search has
        found at their place, Other, messages found in other mailboxes, by address, and Unlooked,
        reasons by address of mailboxes in which they could not be looked for.
    .DESCRIPTION
        A message whose deletion the server has confirmed is answered for when it lies in Recoverable
        Items. Any other one is looked for by its id, its MessageId and its SearchKey in its own mailbox.
        A confirmed one that is nowhere there was purged, or put back and moved to somebody else: it is
        looked for in all mailboxes too, and NotSought has those for which that cannot be done, by number.
        When it is not there, or lies in Recoverable Items and nobody knows who has put it there, its
        owner may have moved it: then its MessageId is looked for in all mailboxes. Without a whole
        MessageId that cannot be done, and what became of it is not known.
        What was deleted can have been put back and moved too, so as long as they are not too many all
        MessageIds of the plan are looked for in all mailboxes. NotAsked: messages with whole ones for
        which that was not done. TooShort: messages whose MessageId has a few characters only, which fit
        thousands of others. Control.Look tells the window how far it is.
    .PARAMETER Condition
        Of the search that has filled Progress. A MessageId that was its only condition is not looked for again.
    .PARAMETER Erased
        Get-ErasedNumber: one of these that is nowhere is where it has to be, and nobody looks for it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Outcome, [hashtable]$Erased = @{}, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][array]$Mailbox, [hashtable]$Condition = @{}, [int]$AtOnce = 1, $Init)
    $boxes = Get-PlanBox -File $File
    foreach ($m in $Mailbox) { if ($boxes.Contains("$($m.Address)")) { $boxes["$($m.Address)"].Now = @{ Has = [bool]$m.HasArchive; Why = ''; Address = "$($m.Smtp)" } } }
    $run = @{ Connection = $Connection; Mailboxes = $boxes; Control = @{ Outcome = $Outcome } }
    $place = Find-DeletedMessage -File $File -Outcome $Outcome -Progress $Progress
    $held = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in Get-HeldRow -File $File) { if (-not $held[$r.mailbox]) { $held[$r.mailbox] = New-Object System.Collections.ArrayList }; $null = $held[$r.mailbox].Add($r) }
    # Bin: it lies in Recoverable Items all the same
    $unread = { param($Item, $Why) foreach ($i in $Item) { $was = $place[[int]$i.no]; $place[[int]$i.no] = [PSCustomObject]@{ Place = 'Unread'; Text = "$Why"; Kind = ''; Ids = @(); Purged = [bool]$was.Purged; Bin = $was.Place -eq 'Recoverable' } } }
    $far = New-Object System.Collections.ArrayList
    $lost = New-Object System.Collections.ArrayList
    $only = $Condition.MessageId -and -not ($Condition.Sender -or $Condition.Subject -or $Condition.From -or $Condition.Before -or $null -ne $Condition.HasAttachment)
    # The search before this has looked for it in all mailboxes, however short it is
    $sought = { param($Item) $id = "$($Item.messageId)".Trim(); $only -and $id -and $Item.cut -ne $true -and -not (Test-MessageIdCut $id) -and (Test-MessageId -Text $id -Id $Condition.MessageId) }
    $whole = { param($Item) $id = "$($Item.messageId)".Trim(); if ($id -and $Item.cut -ne $true -and -not (Test-MessageIdCut $id) -and -not (Test-MessageIdShort $id)) { $id } }
    # Whether its own mailbox is enough of an answer
    $settle = {
        param($Item)
        $p = $place[[int]$Item.no]
        $o = $Outcome[[int]$Item.no]
        if ($p.Place -notin 'Nowhere', 'Recoverable') { return }
        if ($o.outcome -ceq 'OK' -and $o.code -cne $script:OnlyFound) { if ($p.Place -eq 'Nowhere' -and -not $Erased[[int]$Item.no]) { $null = $lost.Add($Item) }; return }
        if (& $whole $Item) { $null = $far.Add($Item) }
        elseif (& $sought $Item) { return }
        else { & $unread $Item "$(if ($p.Place -eq 'Nowhere') { 'it is not in its mailbox any more' } else { 'it lies in Recoverable Items, but who has put it there is not known' }), and $(if ("$($Item.messageId)".Trim() -and (Test-MessageIdShort "$($Item.messageId)")) { "with a MessageId as short as $("$($Item.messageId)".Trim())" } else { 'without a whole MessageId' }) it cannot be looked for in the others" }
    }
    foreach ($r in $File.Rows) { if ($r.t -ceq 'item' -and $place[[int]$r.no]) { & $settle $r } }
    $todo = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($address in $boxes.Keys) {
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($i in $Progress[$address].Found) { if ($i) { $null = $seen.Add("$($i.ItemId)") } }
        $open = @(foreach ($i in @($boxes[$address].Items) + @($held[$address])) { if ($i -and -not $place[[int]$i.no] -and -not $seen.Contains("$($i.itemId)")) { $i } })
        if (-not $open) { continue }
        if (-not $boxes[$address].Now) { & $unread $open "$($Progress[$address].Reason)"; continue }
        $todo[$address] = $open
    }
    $work = [hashtable]::Synchronized(@{ Kind = 'Own'; Done = 0; Total = $todo.Count; Ids = 0; Silent = 0; Queue = (New-Object System.Collections.Queue (, @($todo.Keys))); Open = $todo; Found = @{} })
    if ($todo.Count) {
        $Control.Look = $work
        $with = @{ Run = $run; Work = $work; Control = $Control }
        if ($AtOnce -gt 1 -and $todo.Count -gt 1) { Invoke-Worker -Count ([math]::Min($AtOnce, $todo.Count)) -Command 'Step-PlannedLook' -Parameters $with -Init $Init } else { Step-PlannedLook @with }
    }
    $silent = $work.Silent
    foreach ($address in $todo.Keys) {
        $found = $work.Found[$address]
        if (-not $found) { & $unread $todo[$address] 'they were not looked for, the check was ended before'; continue }
        foreach ($i in $todo[$address]) { $place[[int]$i.no] = $found[[int]$i.no]; & $settle $i }
    }
    $r = [PSCustomObject]@{ Place = $place; Other = @{}; Unlooked = @{}; NotAsked = 0; TooShort = 0; NotSought = @{}; Everywhere = $false }
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($i in $far) { $null = $ids.Add((& $whole $i)) }
    foreach ($i in $lost) {
        if (& $sought $i) { continue }
        $id = & $whole $i
        if ($id -and ($ids.Contains($id) -or $ids.Count -lt $script:VerifyMostIds)) { $null = $ids.Add($id) } else { $r.NotSought[[int]$i.no] = $true }
    }
    $all = New-Object 'System.Collections.Generic.HashSet[string]' $ids, ([System.StringComparer]::OrdinalIgnoreCase)
    $more = 0
    foreach ($i in @($File.Rows | Where-Object { $_.t -ceq 'item' }) + @(foreach ($h in $held.Values) { $h })) {
        if ($r.NotSought[[int]$i.no] -or (& $sought $i)) { continue }
        $id = & $whole $i
        if (-not $id -and "$($i.messageId)".Trim() -and (Test-MessageIdShort "$($i.messageId)")) { $r.TooShort++ }
        if (-not $id -or $ids.Contains($id)) { continue }
        $null = $all.Add($id); $more++
    }
    if ($all.Count -le $script:VerifyMostIds) { $ids = $all } else { $r.NotAsked = $more }
    if (-not $ids.Count) { $r.Everywhere = $true; return $r }
    if ($ids.Count -gt $script:VerifyMostIds) { & $unread $far "$($ids.Count) messages are not in their mailboxes any more, or nobody knows who has deleted them. More than $script:VerifyMostIds are not looked for in the others"; return $r }
    # Those that were not read stay not checked as they are
    $to = @($Mailbox | Where-Object { $Progress["$($_.Address)"].State -eq 'Checked' })
    if ($Control.Stop -or $Control.Lost -or $silent -ge 3) {
        $why = 'the check was ended before'
        & $unread $far "they were not looked for in the other mailboxes, $why"
        foreach ($m in $to) { $r.Unlooked["$($m.Address)"] = $why }
        return $r
    }
    if (-not $to) { return $r }
    $results = New-SearchProgress -Mailbox $to
    $second = New-SearchControl -Mailbox $to -Progress $results -MeetingKey ([string[]]@($Control.Known))
    $second.Of = $Control
    $Control.Look = @{ Kind = 'All'; Search = $second; Total = $to.Count; Ids = $ids.Count }
    Search-EwsMailboxList -Connection $Connection -Mailbox $to -Progress $results -Control $second -AtOnce $AtOnce -Init $Init -Condition @{ MessageId = ''; Sender = ''; Subject = ''; From = $null; Before = $null; HasAttachment = $null; MeetingKey = @(); AnyId = @($ids | ForEach-Object { $_.Substring(0, [math]::Min(200, $_.Length)) }) }
    if ($second.Lost -and -not $Control.Lost) { $Control.Lost = $second.Lost }
    foreach ($m in $to) {
        $one = $results["$($m.Address)"]
        if ($one.State -ne 'Checked') { $r.Unlooked["$($m.Address)"] = "$($one.Reason)" }
        $r.Other["$($m.Address)"] = @($one.Found | Where-Object { $_ -and $ids.Contains("$($_.MessageId)".Trim()) })
    }
    $r.Everywhere = $r.Unlooked.Count -eq 0
    $r
}

function Get-VerifyResult {
    <#
    .SYNOPSIS
        What the check has found: Count, and Rows, one for each mailbox of the plan.
    .DESCRIPTION
        left: messages in folders that fit the conditions, or are one of the plan whatever they fit. Of
        them planned are at the place of the plan, moved are one of the plan at another place, heldBack
        were found before and kept out of the plan, and all others are fresh: they have come since.
        What lies in Recoverable Items is not left, and neither is a copy of an incident: those are in copies.
        removed: those the server has confirmed. inBin: deleted messages of the plan that their users can recover, inPurges: those only an
        administrator can, erased: those this program has erased for good and that are nowhere, purged: others that are nowhere any more, away: those of which that is not known, notSought: those that are not in their mailbox and could not be looked for in the others. noCopyGone: messages without a copy that are not in their mailbox any more.
        from and to: when the first and the last of the checked mailboxes were read.
    .PARAMETER Look
        Find-OpenMessage. What is there counts as left too, and what could not be looked for makes its
        mailbox not checked.
    .PARAMETER Scope
        Set-VerifyScope: Added, the mailboxes that are not in the plan, and Renamed.
    .PARAMETER Doubt
        The list of the mailboxes may not be complete.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Outcome, [hashtable]$Erased = @{}, [Parameter(Mandatory)][hashtable]$Copy, [Parameter(Mandatory)]$Look, $Scope, [switch]$Doubt)
    $n = [ordered]@{ scope = 0; read = 0; notRead = 0; leftOut = 0; left = 0; leftIn = 0; planned = 0; moved = 0; heldBack = 0; fresh = 0; copies = 0; similar = 0; recoverable = 0; removed = 0; removedIn = 0; onHold = 0; holdNotKnown = 0; doubt = [bool]$Doubt; added = 0; addedRead = 0; notAsked = [int]$Look.NotAsked; tooShort = [int]$Look.TooShort; notSought = [int]$Look.NotSought.Count; inBin = 0; inPurges = 0; erased = 0; purged = 0; away = 0; noCopyGone = 0; from = ''; to = '' }
    $Place = $Look.Place
    $ids = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $marks = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $first = $last = $null
    $key = { param($Mailbox, $SearchKey, $MessageId) "$("$Mailbox".ToLowerInvariant())`n$SearchKey`n$MessageId" }
    $null = Get-HeldRow -File $File
    # Purged is said only when every mailbox was looked through and it is in none of them. Another
    # recipient of the plan has a message of its own with the same MessageId
    $idOf = { param($Item) "$($Item.messageId)".Trim().ToLowerInvariant() }
    $listed = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($r in $File.Rows) { if ($r.t -cne 'mailbox') { $null = $listed.Add("$($r.itemId)"); $null = $listed.Add("$("$($r.mailbox)".ToLowerInvariant())`n$(& $idOf $r)") } }
    $far = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $everywhere = $Look.Everywhere -and -not $Doubt
    # Those left out by the operator have no result
    foreach ($m in $File.Rows) { if ($m.t -ceq 'mailbox' -and -not $Progress["$($m.address)"]) { $everywhere = $false } }
    foreach ($address in @($Progress.Keys)) {
        if ($Progress[$address].State -ne 'Checked') { $everywhere = $false }
        foreach ($i in @($Progress[$address].Found) + @($Look.Other[$address])) {
            if (-not $i -or $listed.Contains("$($i.ItemId)") -or (Test-CopyPlace $i.FolderPath)) { continue }
            if ($i.InRecoverable -and $listed.Contains("$("$address".ToLowerInvariant())`n$(& $idOf $i)")) { continue }
            $null = $far.Add((& $idOf $i))
        }
    }
    foreach ($r in $File.Rows) {
        if ($r.t -ceq 'mailbox') { continue }
        $ids["$($r.itemId)"] = "$($r.t)"
        $null = $marks.Add((& $key $r.mailbox $r.searchKey $r.messageId))
        if (-not $of[$r.mailbox]) { $of[$r.mailbox] = @{ Planned = 0; Copied = 0; Deleted = 0; OnlyFound = 0; Erased = 0; Purged = 0; Away = 0; NotSought = 0; Open = (New-Object System.Collections.ArrayList) } }
        $b = $of[$r.mailbox]
        $p = if ($r.no) { $Place[[int]$r.no] }
        if ($p) { $null = $b.Open.Add($r) }
        if ($r.t -cne 'item') { continue }
        $b.Planned++
        if ($Copy[[int]$r.no].outcome -ceq 'OK') { $b.Copied++ } elseif ($p.Place -in 'Nowhere', 'Recoverable') { $n.noCopyGone++ }
        $o = $Outcome[[int]$r.no]
        if ($o.outcome -cne 'OK') { continue }
        if ($o.code -ceq $script:OnlyFound) { $b.OnlyFound++ } else { $b.Deleted++; $n.removed++; if ($p.Place -eq 'Nowhere') { if ($Erased[[int]$r.no]) { $b.Erased++; $n.erased++ } elseif ($Look.NotSought.Count -and $Look.NotSought[[int]$r.no]) { $b.NotSought++ } elseif ($everywhere -and -not $far.Contains((& $idOf $r))) { $b.Purged++; $n.purged++ } else { $b.Away++; $n.away++ } } }
        if ($p.Place -eq 'Recoverable' -or $p.Bin) { if ($p.Purged) { $n.inPurges++ } else { $n.inBin++ } }
    }
    $rows = foreach ($m in @($File.Rows) + @(foreach ($a in $Scope.Added) { [PSCustomObject]@{ t = 'mailbox'; address = $a.Address; guid = $a.Guid; state = 'added'; hold = '' } })) {
        if ($m.t -cne 'mailbox') { continue }
        $address = "$($m.address)"
        $n.scope++
        $b = if ($of[$address]) { $of[$address] } else { @{ Planned = 0; Copied = 0; Deleted = 0; OnlyFound = 0; Erased = 0; Purged = 0; Away = 0; NotSought = 0; Open = @() } }
        $row = [ordered]@{ t = 'mailbox'; address = $address; state = ''; planned = $b.Planned; copied = $b.Copied; deleted = $b.Deleted; left = 0; similar = 0; recoverable = 0; reason = '' }
        if ($b.Deleted) { $n.removedIn++ }
        if ($b.Deleted -or $b.OnlyFound) { if ($m.hold -ceq 'yes') { $n.onHold++ } elseif ($m.hold -cne 'no') { $n.holdNotKnown++ } }
        if ($m.state -ceq 'left out') { $n.leftOut++; $row.state = 'left out'; $row.reason = 'left out by the operator, not checked'; [PSCustomObject]$row; continue }
        $r = $Progress[$address]
        $why = @()
        $what = @{ planned = 0; moved = 0; heldBack = 0; fresh = 0 }
        $where = ''
        $copies = 0
        # The next check needs them: Get-AddedMailbox
        if ($m.state -ceq 'added') { $n.added++; $row.added = $true; $row.guid = "$($m.guid)"; $why += 'new since the search' }
        if ($Scope.Renamed -and $Scope.Renamed[$address]) { $why += "its address is $($Scope.Renamed[$address]) now" }
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($i in @($r.Found) + @($Look.Other[$address] | Where-Object { $_ } | ForEach-Object { $_ | Select-Object *, @{ n = 'Far'; e = { $true } } })) {
            if (-not $i -or -not $seen.Add("$($i.ItemId)")) { continue }
            if ($i.InRecoverable) { $row.recoverable++; $n.recoverable++; continue }
            # Kept out of the plan too, and it is meant to be there
            if (Test-CopyPlace $i.FolderPath) { $copies++; $n.copies++; continue }
            $row.left++; $n.left++
            $was = $ids["$($i.ItemId)"]
            $kind = if ($was -ceq 'item') { 'planned' } elseif ($was) { 'heldBack' } elseif ($i.Far -or $marks.Contains((& $key $address $i.SearchKey $i.MessageId))) { 'moved' } else { 'fresh' }
            $what[$kind]++; $n[$kind]++
            if (-not $where) { $where = "$(if ($i.InArchive) { 'Archive ' })$($i.FolderPath)" }
        }
        # What the conditions do not find any more, for example because the subject was changed
        $dark = @()
        foreach ($i in $b.Open) {
            $p = $Place[[int]$i.no]
            $new = switch ($p.Place) { 'There' { "$($i.itemId)" } 'Elsewhere' { $p.Ids } 'Unread' { $dark += $p.Text } }
            foreach ($id in $new) {
                if (-not $id -or -not $seen.Add("$id")) { continue }
                $row.left++; $n.left++
                $kind = if ($i.t -cne 'item') { 'heldBack' } elseif ($p.Place -eq 'There') { 'planned' } else { 'moved' }
                $what[$kind]++; $n[$kind]++
                if (-not $where) { $where = if ($p.Place -eq 'There') { "$(if ($i.archive) { 'Archive ' })$($i.folder)" } else { $p.Text -replace '\Ait lies in ' } }
            }
        }
        # A similar one that somebody has deleted is not left either
        $row.similar = @($r.NotExact | Where-Object { $_ -and -not $_.InRecoverable }).Count
        $n.similar += $row.similar
        if ($row.left) {
            $n.leftIn++
            $why += "$(@(if ($what.planned) { "$($what.planned) still at the place of the plan" }; if ($what.moved) { "$($what.moved) moved or put back since the plan" }; if ($what.heldBack) { "$($what.heldBack) held back by the plan" }; if ($what.fresh) { "$($what.fresh) new since the plan" }) -join ', '), in $where"
        }
        $far = "$($Look.Unlooked[$address])"
        $whole = $r.State -eq 'Checked' -and -not $dark -and -not $far
        if ($whole) {
            $n.read++
            if ($m.state -ceq 'added') { $n.addedRead++ }
            if ($r.At) { if (-not $first -or $r.At -lt $first) { $first = $r.At }; if (-not $last -or $r.At -gt $last) { $last = $r.At } }
        } else { $n.notRead++; $why += "not checked: $(if (-not $r) { 'there is no result' } elseif ($r.State -ne 'Checked') { $r.Reason } elseif ($dark) { "what became of $(Format-Count $dark.Count message) of the plan is not known: $($dark[0])" } else { "messages of the plan could not be looked for in it: $far" })" }
        if ($b.OnlyFound) { $why += "$($b.OnlyFound) found in Recoverable Items, not confirmed by the server" }
        if ($b.Erased) { $why += "$($b.Erased) erased for good by this program" }
        if ($b.Purged) { $why += "$($b.Purged) deleted by this program, purged since" }
        if ($b.Away) { $why += "$($b.Away) deleted by this program, not in Recoverable Items any more, and where $(if ($b.Away -eq 1) { 'it is' } else { 'they are' }) is not known" }
        if ($b.NotSought) { $row.notSought = $b.NotSought; $why += "$($b.NotSought) deleted by this program, not in the mailbox any more and could not be looked for in the others" }
        if ($copies) { $why += "$copies in a folder of quarantine copies, not touched" }
        if ($row.similar) { $why += "$($row.similar) similar, not touched" }
        $row.state = if ($row.left) { 'left' } elseif (-not $whole) { 'not checked' } elseif ($row.similar) { 'similar' } else { 'clean' }
        $row.reason = $why -join '; '
        [PSCustomObject]$row
    }
    $n.from = "$(Format-UtcTime $first)"; $n.to = "$(Format-UtcTime $last)"
    [PSCustomObject]@{ Count = $n; Rows = @($rows) }
}

function Get-VerifyRow {
    # Rows of the table, those to look at first and then the mailboxes of the plan. Rows and Total
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Row, [int]$Most = 300)
    $words = @{ 'left' = 'not finished'; 'not checked' = 'not checked'; 'similar' = 'similar left'; 'clean' = 'nothing left'; 'left out' = 'left out' }
    $by = @{ 0 = @(); 1 = @(); 2 = @(); 3 = @() }
    foreach ($kind in 0..3) { $by[$kind] = New-Object System.Collections.ArrayList }
    foreach ($r in $Row) { $null = $by[$(if ($r.state -ceq 'left') { 0 } elseif ($r.state -cin 'not checked', 'similar', 'left out') { 1 } elseif ($r.planned) { 2 } else { 3 })].Add($r) }
    $pick = @(@($by[0]) + @($by[1]) + @($by[2]) + @($by[3]) | Select-Object -First $Most)
    $rows = foreach ($r in $pick) {
        [PSCustomObject]@{ RowKey = "$($r.address)"; Mailbox = "$($r.address)"; Planned = [int]$r.planned; Copied = [int]$r.copied; Deleted = [int]$r.deleted; Left = $(if ($r.state -cin 'not checked', 'left out' -and -not $r.left) { 'not known' } else { "$($r.left)" }); Recoverable = [int]$r.recoverable; Outcome = $words["$($r.state)"]; Reason = "$($r.reason)"; RowLevel = $(switch -CaseSensitive ("$($r.state)") { 'left' { 'Error' } 'clean' { '' } 'left out' { '' } default { 'Warning' } }) }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $Row.Count }
}

function Invoke-PlanVerify {
    <#
    .SYNOPSIS
        Job: read the list of the mailboxes again, search them, then write what was found into the folder of the incident. Fills Count,
        Table, File and Sha256 of Answer. Whatever mailboxes it is given: one of the plan that was not
        read counts as not checked, and one the operator has left out as left out.
    .PARAMETER With
        Incident (the open handle), Plan, Number (of the run), Entry (the INTENT), PlanPath, Sha256,
        Deletion (its control: a message without a good outcome that is found somewhere else gets the
        outcome of that place), Copies (by number) and Erased (outcomes of an erasing by number).
    .PARAMETER Link
        Read-MailboxList.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Answer, [int]$AtOnce = 1, $Init, [int]$Most = 300, [hashtable]$Link)
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    try { $list = Read-MailboxList -Unit "$($file.Fact.condition.unit)" -Link $Link } catch { throw "the list of the mailboxes could not be read again: $_" }
    $former = Get-AddedMailbox -Path $With.Incident.Path -Plan $With.Plan
    $doubt = @($list.Warnings).Count -gt 0 -or $former.Broken
    $scope = Set-VerifyScope -File $file -Row @((Select-SearchMailbox -List $list -Quarantine "$($file.Fact.quarantine)").Rows) -Progress $Progress -Control $Control -Former $former.Mailbox
    if (-not $scope.Mailbox) { throw 'none of the mailboxes that were searched is there any more' }
    # Retry unchecked keeps readings that can be an hour old: what came since is found by its MessageId only
    $kept = [bool]@($Progress.Values | Where-Object { $_.State -eq 'Checked' })
    Search-EwsMailboxList -Connection $Connection -Mailbox $scope.Mailbox -Condition $Condition -Progress $Progress -Control $Control -AtOnce $AtOnce -Init $Init
    $outcome = Get-CopyOutcome -Control $With.Deletion
    $erased = Get-ErasedNumber -Outcome $With.Erased
    $look = Find-OpenMessage -Connection $Connection -File $file -Outcome $outcome -Erased $erased -Progress $Progress -Control $Control -Mailbox $scope.Mailbox -Condition $(if ($kept) { @{} } else { $Condition }) -AtOnce $AtOnce -Init $Init
    $place = $look.Place
    # Stopped: calendar entries that were not looked for make a mailbox unchecked
    Stop-SearchControl -Control $Control -Progress $Progress
    $new = @(foreach ($no in @($place.Keys | Sort-Object)) {
        # Without a copy, held back by the plan (it has none), or known already
        if ("$($With.Copies[$no].outcome)" -cne 'OK' -or "$($outcome[$no].outcome)" -cin 'OK', 'MOVED OR GONE') { continue }
        $o = Get-PlaceOutcome -No $no -Place $place[$no] -Former $outcome[$no]
        if ($o) { $o }
    })
    if ($new) {
        $run = @{ Incident = $With.Incident; Control = $With.Deletion; Plan = $With.Plan; Number = $With.Number; Batch = 0 }
        Save-DeleteOutcome -Run $run -Entry (Add-DeleteIntent -Run $run -Mailbox '' -No @($new | ForEach-Object { $_.no }) -Action Check) -Action Check -Outcome $new
    }
    $r = Get-VerifyResult -File $file -Progress $Progress -Outcome (Get-CopyOutcome -Control $With.Deletion) -Erased $erased -Copy $With.Copies -Look $look -Scope $scope -Doubt:$doubt
    $reason = if ($Control.Lost) { $Control.Lost } elseif ($Control.Halted) { $Control.Halted } else { '' }
    $number = Get-NextFileNumber -Path $With.Incident.Path -Kind 'verify'
    $path = Get-IncidentFilePath -Path $With.Incident.Path -Kind 'verify' -Number $number
    $sha = Write-IncidentFile -Path $path -Kind 'verify' -Fact ([ordered]@{ incident = $file.Fact.incident; plan = $With.Plan; run = $With.Number; planSha256 = $With.Sha256; counts = $r.Count }) -Line ([string[]]@(foreach ($row in $r.Rows) { ConvertTo-Json -InputObject $row -Compress }))
    # The same word as on the page and in the operator log
    $result = if ((Get-DeleteState -Count (Get-DeleteCount -Control $With.Deletion) -Verify $r.Count).Level -in 'Ok', '') { 'OK' } else { 'INCOMPLETE' }
    $null = Add-IncidentEntry -Incident $With.Incident -Type VERIFY -With @{ of = $With.Entry; plan = $With.Plan; run = $With.Number; result = $result; reason = $reason; counts = $r.Count; file = (Split-Path $path -Leaf); sha256 = $sha }
    $rows = Get-VerifyRow -Row $r.Rows -Most $Most
    $Answer.Table = @{ Table = (ConvertTo-DataTable @($rows.Rows)); Total = $rows.Total; Shown = $rows.Rows.Count }
    $Answer.File = Split-Path $path -Leaf
    $Answer.Unread = Get-UnreadMailbox -Row $r.Rows -Count $r.Count.notRead
    $Answer.Sha256 = $sha
    $Answer.Reason = $reason
    # Last: with it the check is there
    $Answer.Count = $r.Count
}

function Read-VerifyFile {
    # Count and Table of a check as Invoke-PlanVerify fills them, from its file
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sha256, [int]$Most = 300)
    $file = Read-IncidentFile -Path $Path -Kind 'verify' -Sha256 $Sha256
    Assert-RowKind -Name (Split-Path $Path -Leaf) -Row $file.Rows -Kind 'mailbox'
    $rows = Get-VerifyRow -Row $file.Rows -Most $Most
    @{ Count = $file.Fact.counts; Table = @{ Table = (ConvertTo-DataTable @($rows.Rows)); Total = $rows.Total; Shown = $rows.Rows.Count }; File = (Split-Path $Path -Leaf); Sha256 = $Sha256; Reason = ''; Unread = (Get-UnreadMailbox -Row $file.Rows -Count $file.Fact.counts.notRead) }
}

function ConvertTo-VerifyExport {
    # Rows of a file: every mailbox of the scope and what the check has found in it
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sha256, [string]$State)
    $file = Read-IncidentFile -Path $Path -Kind 'verify' -Sha256 $Sha256
    foreach ($r in $file.Rows) { [PSCustomObject]@{ Plan = "$($file.Fact.incident) plan $($file.Fact.plan)"; State = $State; Mailbox = $r.address; Result = $r.state; Planned = $r.planned; Copied = $r.copied; Deleted = $r.deleted; Left = $r.left; InRecoverableItems = $r.recoverable; Similar = $r.similar; Reason = $r.reason; Exported = (Format-LocalTime ([datetime]::UtcNow) -Zone) } }
}
