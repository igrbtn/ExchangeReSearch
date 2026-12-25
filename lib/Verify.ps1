#Requires -Version 5.1
<#
.SYNOPSIS
    The check after a deletion: search all mailboxes of the incident once more by its conditions.
.DESCRIPTION
    docs/design.md, section 3. The same search as at the beginning (lib/MailboxSearch.ps1), in the
    mailboxes that are there now: the list is read again. A message whose subject was changed does not
    fit the conditions any more, so every message of the plan that is not known to be deleted is also
    looked for by its id, its MessageId and its SearchKey. Mailboxes the operator has left out are not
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

function Set-VerifyScope {
    <#
    .SYNOPSIS
        Before the check begins: the mailboxes of the scope as they are now. Changes Progress and the
        queue of Control, and returns Mailbox, the rows to search, and Added, addresses that were not
        there when the search was made.
    .DESCRIPTION
        A mailbox of the plan that is gone, whose address belongs to another one, or of which Exchange
        does not say whether it has an archive, stays not checked. One that has got an archive since it
        was read is read again.
    .PARAMETER Row
        Rows of Read-MailboxList without the quarantine.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Row, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control)
    $now = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $Row) { $now["$($m.Address)"] = $m }
    $was = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $all = New-Object System.Collections.ArrayList
    $added = New-Object System.Collections.ArrayList
    Invoke-SearchLocked $Control {
        $put = {
            param($Address, $New)
            if ($Progress[$Address]) { Add-SearchCount -Control $Control -Result $Progress[$Address] -Sign -1 }
            Add-SearchCount -Control $Control -Result $New -Sign 1
            $Progress[$Address] = $New
        }
        $take = {
            param($Address, $Mailbox)
            $null = $all.Add($Mailbox)
            $old = $Progress[$Address]
            if ($Control.Rows[$Address]) { $Control.Rows[$Address] = $Mailbox; return }
            if ($old.State -eq 'Checked' -and ($old.WithArchive -or -not $Mailbox.HasArchive)) { return }
            & $put $Address (New-MailboxResult -Address $Address)
            $Control.Rows[$Address] = $Mailbox
            $Control.Queue.Enqueue($Address)
        }
        foreach ($m in $File.Rows) {
            if ($m.t -cne 'mailbox') { continue }
            $address = "$($m.address)"
            $null = $was.Add($address)
            if ($m.state -ceq 'left out') { continue }
            $n = $now[$address]
            $why = if (-not $n) { 'it is not in the list of mailboxes any more' }
            elseif ("$($m.guid)" -and "$($m.guid)" -cne 'not known' -and $n.Fact.Guid -cne 'not known' -and "$($n.Fact.Guid)" -ne "$($m.guid)") { 'its address belongs to another mailbox now' }
            elseif ($n.Fact.Archive -cnotin 'yes', 'no') { 'Exchange did not say whether it has an archive' }
            if ($why) { $Control.Rows.Remove($address); & $put $address (New-MailboxResult -Address $address -Kind 'NoMailbox' -Reason $why) } else { & $take $address $n }
        }
        foreach ($m in $Row) {
            $address = "$($m.Address)"
            if ($was.Contains($address)) { continue }
            $null = $added.Add($address)
            if ($m.Fact.Archive -cnotin 'yes', 'no') { & $put $address (New-MailboxResult -Address $address -Kind 'NoMailbox' -Reason 'Exchange did not say whether it has an archive') } else { & $take $address $m }
        }
        $Control.Scope = $was.Count + $added.Count - @($File.Rows | Where-Object { $_.t -ceq 'mailbox' -and $_.state -ceq 'left out' }).Count
    }
    [PSCustomObject]@{ Mailbox = @($all); Added = @($added) }
}

function Find-OpenMessage {
    <#
    .SYNOPSIS
        Where the messages of the plan are that are not known to be deleted, by number (Find-PlannedItem),
        whatever the conditions of the search find. Those the search has found at their place are not
        asked for again.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][array]$Mailbox)
    $place = @{}
    $boxes = Get-PlanBox -File $File
    foreach ($m in $Mailbox) { if ($boxes.Contains("$($m.Address)")) { $boxes["$($m.Address)"].Now = @{ Has = [bool]$m.HasArchive; Why = '' } } }
    $run = @{ Connection = $Connection; Mailboxes = $boxes; Control = @{ Outcome = $Outcome } }
    $silent = 0
    foreach ($address in $boxes.Keys) {
        $of = $boxes[$address]
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($i in $Progress[$address].Found) { if ($i) { $null = $seen.Add("$($i.ItemId)") } }
        $open = @(foreach ($i in $of.Items) { if ("$($Outcome[[int]$i.no].outcome)" -cne 'OK' -and -not $seen.Contains("$($i.itemId)")) { $i } })
        if (-not $open) { continue }
        $why = if ($Control.Stop -or $Control.Lost -or $silent -ge 3) { 'they were not looked for, the check was ended before' } elseif (-not $of.Now) { "$($Progress[$address].Reason)" }
        if ($why) { foreach ($i in $open) { $place[[int]$i.no] = [PSCustomObject]@{ Place = 'Unread'; Text = $why; Kind = ''; Ids = @() } }; continue }
        $found = Find-PlannedItem -Run $run -Mailbox $address -Item $open
        $quiet = $false
        foreach ($no in $found.Keys) { $place[$no] = $found[$no]; if ($found[$no].Kind -in $script:SilentKinds) { $quiet = $true } }
        $silent = if ($quiet) { $silent + 1 } else { 0 }
    }
    $place
}

function Get-VerifyResult {
    <#
    .SYNOPSIS
        What the check has found: Count, and Rows, one for each mailbox of the plan.
    .DESCRIPTION
        left: messages in folders that fit the conditions. Of them planned are at the place of the
        plan, moved have the MessageId and SearchKey of one of the plan at another place, heldBack were
        found before and kept out of the plan, and all others are fresh: they have come since.
        What lies in Recoverable Items is not left, and neither is a copy of an incident: those are in copies.
        inBin: deleted messages of the plan that were found in Recoverable Items. from and to: when the
        first and the last of the checked mailboxes were read.
    .PARAMETER Place
        Find-OpenMessage. What is there counts as left too, and what could not be looked for makes its
        mailbox not checked.
    .PARAMETER Added
        Addresses of Set-VerifyScope. They are not in the plan.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Copy, [hashtable]$Place = @{}, [string[]]$Added = @())
    $n = [ordered]@{ scope = 0; read = 0; notRead = 0; leftOut = 0; left = 0; leftIn = 0; planned = 0; moved = 0; heldBack = 0; fresh = 0; copies = 0; similar = 0; recoverable = 0; removed = 0; removedIn = 0; onHold = 0; holdNotKnown = 0; doubt = [bool]"$($File.Fact.doubt)"; added = 0; inBin = 0; from = ''; to = '' }
    $ids = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $marks = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $first = $last = $null
    # Deleted messages of the plan by what they have kept, to know them again in Recoverable Items
    $bin = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $key = { param($Mailbox, $SearchKey, $MessageId) "$("$Mailbox".ToLowerInvariant())`n$SearchKey`n$MessageId" }
    foreach ($r in $File.Rows) {
        if ($r.t -ceq 'mailbox') { continue }
        $ids["$($r.itemId)"] = "$($r.t)"
        $mark = & $key $r.mailbox $r.searchKey $r.messageId
        $null = $marks.Add($mark)
        if ($r.t -cne 'item') { continue }
        if (-not $of[$r.mailbox]) { $of[$r.mailbox] = @{ Planned = 0; Copied = 0; Deleted = 0; Open = (New-Object System.Collections.ArrayList) } }
        $b = $of[$r.mailbox]
        $b.Planned++
        if ($Copy[[int]$r.no].outcome -ceq 'OK') { $b.Copied++ }
        if ($Outcome[[int]$r.no].outcome -ceq 'OK') { $b.Deleted++; $n.removed++; if ($Place[[int]$r.no].Place -eq 'Recoverable') { $n.inBin++ } else { $bin[$mark]++ } } elseif ($Place[[int]$r.no]) { $null = $b.Open.Add($r) }
    }
    $rows = foreach ($m in @($File.Rows) + @(foreach ($a in $Added) { [PSCustomObject]@{ t = 'mailbox'; address = $a; state = 'added'; hold = '' } })) {
        if ($m.t -cne 'mailbox') { continue }
        $address = "$($m.address)"
        $n.scope++
        $b = if ($of[$address]) { $of[$address] } else { @{ Planned = 0; Copied = 0; Deleted = 0; Open = @() } }
        $row = [ordered]@{ t = 'mailbox'; address = $address; state = ''; planned = $b.Planned; copied = $b.Copied; deleted = $b.Deleted; left = 0; similar = 0; recoverable = 0; reason = '' }
        if ($b.Deleted) { $n.removedIn++; if ($m.hold -ceq 'yes') { $n.onHold++ } elseif ($m.hold -cne 'no') { $n.holdNotKnown++ } }
        if ($m.state -ceq 'left out') { $n.leftOut++; $row.state = 'left out'; $row.reason = 'left out by the operator, not checked'; [PSCustomObject]$row; continue }
        $r = $Progress[$address]
        $why = @()
        $what = @{ planned = 0; moved = 0; heldBack = 0; fresh = 0 }
        $where = ''
        $copies = 0
        if ($m.state -ceq 'added') { $n.added++; $why += 'new since the search' }
        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($i in $r.Found) {
            if (-not $i) { continue }
            $null = $seen.Add("$($i.ItemId)")
            $mark = & $key $address $i.SearchKey $i.MessageId
            if ($i.InRecoverable) {
                $row.recoverable++; $n.recoverable++
                # What lay there when the plan was made is not one of its messages
                if ($bin[$mark] -gt 0 -and -not $ids["$($i.ItemId)"]) { $bin[$mark]--; $n.inBin++ }
                continue
            }
            # Kept out of the plan too, and it is meant to be there
            if (Test-CopyPlace $i.FolderPath) { $copies++; $n.copies++; continue }
            $row.left++; $n.left++
            $was = $ids["$($i.ItemId)"]
            $kind = if ($was -ceq 'item') { 'planned' } elseif ($was) { 'heldBack' } elseif ($marks.Contains($mark)) { 'moved' } else { 'fresh' }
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
                $kind = if ($p.Place -eq 'There') { 'planned' } else { 'moved' }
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
        $whole = $r.State -eq 'Checked' -and -not $dark
        if ($whole) {
            $n.read++
            if ($r.At) { if (-not $first -or $r.At -lt $first) { $first = $r.At }; if (-not $last -or $r.At -gt $last) { $last = $r.At } }
        } else { $n.notRead++; $why += "not checked: $(if (-not $r) { 'there is no result' } elseif ($r.State -ne 'Checked') { $r.Reason } else { "what became of $(Format-Count $dark.Count message) of the plan is not known: $($dark[0])" })" }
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
        outcome of that place) and Copies (by number).
    .PARAMETER Link
        Read-MailboxList.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Answer, [int]$AtOnce = 1, $Init, [int]$Most = 300, [hashtable]$Link)
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    try { $list = Read-MailboxList -Unit "$($file.Fact.condition.unit)" -Link $Link } catch { throw "the list of the mailboxes could not be read again: $_" }
    $scope = Set-VerifyScope -File $file -Row @((Select-SearchMailbox -List $list -Quarantine "$($file.Fact.quarantine)").Rows) -Progress $Progress -Control $Control
    if (-not $scope.Mailbox) { throw 'none of the mailboxes that were searched is there any more' }
    Search-EwsMailboxList -Connection $Connection -Mailbox $scope.Mailbox -Condition $Condition -Progress $Progress -Control $Control -AtOnce $AtOnce -Init $Init
    $outcome = Get-CopyOutcome -Control $With.Deletion
    $place = Find-OpenMessage -Connection $Connection -File $file -Outcome $outcome -Progress $Progress -Control $Control -Mailbox $scope.Mailbox
    # Stopped: calendar entries that were not looked for make a mailbox unchecked
    Stop-SearchControl -Control $Control -Progress $Progress
    $new = @(foreach ($no in @($place.Keys | Sort-Object)) {
        if ("$($With.Copies[$no].outcome)" -cne 'OK' -or "$($outcome[$no].outcome)" -ceq 'MOVED OR GONE') { continue }
        $o = Get-PlaceOutcome -No $no -Place $place[$no] -Former $outcome[$no]
        if ($o) { $o }
    })
    if ($new) {
        $run = @{ Incident = $With.Incident; Control = $With.Deletion; Plan = $With.Plan; Number = $With.Number; Batch = 0 }
        Save-DeleteOutcome -Run $run -Entry (Add-DeleteIntent -Run $run -Mailbox '' -No @($new | ForEach-Object { $_.no }) -Action Check) -Action Check -Outcome $new
    }
    $r = Get-VerifyResult -File $file -Progress $Progress -Outcome (Get-CopyOutcome -Control $With.Deletion) -Copy $With.Copies -Place $place -Added $scope.Added
    if ($list.Warnings) { $r.Count.doubt = $true }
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
    @{ Count = $file.Fact.counts; Table = @{ Table = (ConvertTo-DataTable @($rows.Rows)); Total = $rows.Total; Shown = $rows.Rows.Count }; File = (Split-Path $Path -Leaf); Sha256 = $Sha256; Reason = '' }
}

function ConvertTo-VerifyExport {
    # Rows of a file: every mailbox of the scope and what the check has found in it
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Sha256, [string]$State)
    $file = Read-IncidentFile -Path $Path -Kind 'verify' -Sha256 $Sha256
    foreach ($r in $file.Rows) { [PSCustomObject]@{ Plan = "$($file.Fact.incident) plan $($file.Fact.plan)"; State = $State; Mailbox = $r.address; Result = $r.state; Planned = $r.planned; Copied = $r.copied; Deleted = $r.deleted; Left = $r.left; InRecoverableItems = $r.recoverable; Similar = $r.similar; Reason = $r.reason; Exported = (Format-LocalTime ([datetime]::UtcNow) -Zone) } }
}
