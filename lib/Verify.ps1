#Requires -Version 5.1
<#
.SYNOPSIS
    The check after a deletion: search all mailboxes of the incident once more by its conditions.
.DESCRIPTION
    docs/design.md, section 3. It is the same search as at the beginning (lib/MailboxSearch.ps1), and
    it does not ask what was deleted: it says what is there now. Mailboxes the operator has left out
    are not searched and are never counted as clean. It reads only.
#>

function Get-VerifyResult {
    <#
    .SYNOPSIS
        What the check has found: Count, and Rows, one for each mailbox of the plan.
    .DESCRIPTION
        left: messages in folders that fit the conditions. Of them planned are at the place of the
        plan, moved have the MessageId and SearchKey of one of the plan at another place, heldBack were
        found before and kept out of the plan, and all others are fresh: they have come since.
        What lies in Recoverable Items is not left, and neither is a copy of an incident: those are in copies.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Copy)
    $n = [ordered]@{ scope = 0; read = 0; notRead = 0; leftOut = 0; left = 0; leftIn = 0; planned = 0; moved = 0; heldBack = 0; fresh = 0; copies = 0; similar = 0; recoverable = 0; removed = 0; removedIn = 0; onHold = 0; holdNotKnown = 0; doubt = [bool]"$($File.Fact.doubt)" }
    $ids = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $marks = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $File.Rows) {
        if ($r.t -ceq 'mailbox') { continue }
        $ids["$($r.itemId)"] = "$($r.t)"
        $null = $marks.Add("$("$($r.mailbox)".ToLowerInvariant())`n$($r.searchKey)`n$($r.messageId)")
        if ($r.t -cne 'item') { continue }
        if (-not $of[$r.mailbox]) { $of[$r.mailbox] = @{ Planned = 0; Copied = 0; Deleted = 0 } }
        $b = $of[$r.mailbox]
        $b.Planned++
        if ($Copy[[int]$r.no].outcome -ceq 'OK') { $b.Copied++ }
        if ($Outcome[[int]$r.no].outcome -ceq 'OK') { $b.Deleted++; $n.removed++ }
    }
    $rows = foreach ($m in $File.Rows) {
        if ($m.t -cne 'mailbox') { continue }
        $address = "$($m.address)"
        $n.scope++
        $b = if ($of[$address]) { $of[$address] } else { @{ Planned = 0; Copied = 0; Deleted = 0 } }
        $row = [ordered]@{ t = 'mailbox'; address = $address; state = ''; planned = $b.Planned; copied = $b.Copied; deleted = $b.Deleted; left = 0; similar = 0; recoverable = 0; reason = '' }
        if ($b.Deleted) { $n.removedIn++; if ($m.hold -ceq 'yes') { $n.onHold++ } elseif ($m.hold -cne 'no') { $n.holdNotKnown++ } }
        if ($m.state -ceq 'left out') { $n.leftOut++; $row.state = 'left out'; $row.reason = 'left out by the operator, not checked'; [PSCustomObject]$row; continue }
        $r = $Progress[$address]
        $why = @()
        $what = @{ planned = 0; moved = 0; heldBack = 0; fresh = 0 }
        $where = ''
        $copies = 0
        foreach ($i in $r.Found) {
            if (-not $i) { continue }
            if ($i.InRecoverable) { $row.recoverable++; $n.recoverable++; continue }
            # Kept out of the plan too, and it is meant to be there
            if (Test-CopyPlace $i.FolderPath) { $copies++; $n.copies++; continue }
            $row.left++; $n.left++
            $was = $ids["$($i.ItemId)"]
            $kind = if ($was -ceq 'item') { 'planned' } elseif ($was) { 'heldBack' } elseif ($marks.Contains("$($address.ToLowerInvariant())`n$($i.SearchKey)`n$($i.MessageId)")) { 'moved' } else { 'fresh' }
            $what[$kind]++; $n[$kind]++
            if (-not $where) { $where = "$(if ($i.InArchive) { 'Archive ' })$($i.FolderPath)" }
        }
        # A similar one that somebody has deleted is not left either
        $row.similar = @($r.NotExact | Where-Object { $_ -and -not $_.InRecoverable }).Count
        $n.similar += $row.similar
        if ($row.left) {
            $n.leftIn++
            $why += "$(@(if ($what.planned) { "$($what.planned) still at the place of the plan" }; if ($what.moved) { "$($what.moved) moved or put back since the plan" }; if ($what.heldBack) { "$($what.heldBack) held back by the plan" }; if ($what.fresh) { "$($what.fresh) new since the plan" }) -join ', '), in $where"
        }
        if ($r.State -eq 'Checked') { $n.read++ } else { $n.notRead++; $why += "not checked: $(if ($r) { $r.Reason } else { 'there is no result' })" }
        if ($copies) { $why += "$copies in a folder of quarantine copies, not touched" }
        if ($row.similar) { $why += "$($row.similar) similar, not touched" }
        $row.state = if ($row.left) { 'left' } elseif ($r.State -ne 'Checked') { 'not checked' } elseif ($row.similar) { 'similar' } else { 'clean' }
        $row.reason = $why -join '; '
        [PSCustomObject]$row
    }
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
        Job: search the mailboxes, then write what was found into the folder of the incident. Fills Count,
        Table, File and Sha256 of Answer. Whatever mailboxes it is given: one of the plan that was not
        read counts as not checked, and one the operator has left out as left out.
    .PARAMETER With
        Incident (the open handle), Plan, Number (of the run), Entry (the INTENT), PlanPath, Sha256,
        Outcome and Copies (by number).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Answer, [int]$AtOnce = 1, $Init, [int]$Most = 300)
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    Search-EwsMailboxList -Connection $Connection -Mailbox $Mailbox -Condition $Condition -Progress $Progress -Control $Control -AtOnce $AtOnce -Init $Init
    # Stopped: calendar entries that were not looked for make a mailbox unchecked
    Stop-SearchControl -Control $Control -Progress $Progress
    $r = Get-VerifyResult -File $file -Progress $Progress -Outcome $With.Outcome -Copy $With.Copies
    $reason = if ($Control.Lost) { $Control.Lost } elseif ($Control.Halted) { $Control.Halted } else { '' }
    $number = Get-NextFileNumber -Path $With.Incident.Path -Kind 'verify'
    $path = Get-IncidentFilePath -Path $With.Incident.Path -Kind 'verify' -Number $number
    $sha = Write-IncidentFile -Path $path -Kind 'verify' -Fact ([ordered]@{ incident = $file.Fact.incident; plan = $With.Plan; run = $With.Number; planSha256 = $With.Sha256; counts = $r.Count }) -Line ([string[]]@(foreach ($row in $r.Rows) { ConvertTo-Json -InputObject $row -Compress }))
    $clean = -not ($r.Count.left -or $r.Count.notRead -or $r.Count.similar -or $r.Count.doubt)
    $null = Add-IncidentEntry -Incident $With.Incident -Type VERIFY -With @{ of = $With.Entry; plan = $With.Plan; run = $With.Number; result = $(if ($clean) { 'OK' } else { 'INCOMPLETE' }); reason = $reason; counts = $r.Count; file = (Split-Path $path -Leaf); sha256 = $sha }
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
