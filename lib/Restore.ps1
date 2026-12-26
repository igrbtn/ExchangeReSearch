#Requires -Version 5.1
<#
.SYNOPSIS
    Put messages that a plan has deleted back into their mailboxes, and say of each what became of it.
.DESCRIPTION
    docs/design.md, section 9. A message is moved out of Recoverable Items only when all of this is so
    at that moment: this incident has deleted it, the operator has chosen it, it is in no folder of its
    mailbox, exactly one message in Recoverable Items has its SearchKey and MessageId, and the content
    of that one is the content of its proven copy. It goes to the folder it was deleted from, by the id
    of that folder, and to the Inbox when the folder is gone.
    One mailbox after the other. What is going to be moved stands in the journal before it is sent, the
    outcome after it. A request is sent once. When its answer is lost, its messages are UNKNOWN and
    nothing more is begun. Afterwards the mailbox is read again. The copies in the quarantine are never
    put into a mailbox: that would be another right.
#>

# Answers after which the server has moved nothing and will not
$script:RestoreRefused = '^Error(AccessDenied|ImpersonateUserDenied|ImpersonationDenied|ImpersonationFailed|ItemNotFound|FolderNotFound|ToFolderNotFound|ParentFolderNotFound|CannotDeleteObject|NonExistentMailbox|MissingEmailAddress|InvalidSmtpAddress|ServerBusy|SchemaValidation|InvalidRequest|QuotaExceeded|InvalidId\w*)\z'
# Codes of an outcome OK: moved but not read again yet, found at its target without an answer of the
# server, there more than once, and moved on by somebody
$script:RestoreNotRead = 'NotRead'
$script:RestoreFound = 'FoundThere'
$script:RestoreOdd = 'Twice', 'MovedOn'
# Code of MOVED OR GONE when somebody had put it back before
$script:RestoreThere = 'AlreadyThere'

# --- What cannot be told apart -----------------------------------------------

function Get-DeletionTime {
    <#
    .SYNOPSIS
        Messages of an incident that it has deleted, or may have, whatever came later in its journal:
        plan, no and time (of the last request). Journal: Read-IncidentJournal.
    .DESCRIPTION
        RESULT Check is written by every step. After the confirmation of a restore or an erasing it says what
        became of that, and only one within a check of all mailboxes still speaks of the deletion.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Journal)
    $by = [ordered]@{}
    $over = @{}; $checking = $false
    foreach ($e in $Journal.Entries) {
        $what = "$($e.type) $($e.action)".Trim()
        if ($what -ceq 'INTENT Verify') { $checking = $true } elseif ($e.type -cin 'CONFIRMED', 'VERIFY' -or $what -ceq 'RESULT Verify') { $checking = $false }
        if ($e.type -ceq 'INTENT' -and $e.action -ceq 'Delete') { foreach ($no in $e.items) { $by["$($e.plan)|$no"] = [PSCustomObject]@{ Plan = [int]$e.plan; No = [int]$no; Time = $e.Time; Outcome = 'UNKNOWN' } } }
        elseif ($what -ceq 'RESULT Delete' -or ($what -ceq 'RESULT Check' -and ($checking -or -not $over["$($e.plan)"]))) { foreach ($i in $e.items) { $is = $by["$($e.plan)|$($i.no)"]; if ($is) { $is.Outcome = "$($i.outcome)" } } }
        elseif ($what -cin 'CONFIRMED Restore', 'CONFIRMED Erase') { $over["$($e.plan)"] = $true }
    }
    @($by.Values)
}

function Get-PlannedPlace {
    # Numbers of the messages of this plan that a file names by mailbox and SearchKey. Reads what is there
    # line by line: the file may be damaged, and nothing of it is believed but that it names them
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][hashtable]$Mine)
    $guids = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $named = New-Object System.Collections.ArrayList
    foreach ($line in $Text -split "`n") {
        # What a plan has left out was not deleted by it
        if ($line -match '"t":"skipped"') { continue }
        $key = if ($line -match '"searchKey":"([^"\\]+)"') { $Matches[1] }
        # An apostrophe in an address is written as \u0027. Always text: 5.1 fails at Add with $null in an array
        if ($key) { if ($Mine.ContainsKey($key)) { $null = $named.Add(@($key, "$(if ($line -match '"mailbox":"([^"]+)"') { [regex]::Unescape($Matches[1]) })")) }; continue }
        if ($line -match '"address":"([^"]+)"') { $box = [regex]::Unescape($Matches[1]); if ($line -match '"guid":"([^"]+)"') { $guids[$box] = $Matches[1] } }
    }
    foreach ($n in $named) { foreach ($m in $Mine[$n[0]]) { if (-not $n[1] -or $n[1] -eq $m.Mailbox -or ($m.Guid -and "$($guids[$n[1]])" -eq $m.Guid)) { $m.No } } }
}

function Get-LaterDeletion {
    <#
    .SYNOPSIS
        Messages of a plan that another incident of this Windows account has deleted later, or may have:
        by the number, Incident and Known. What lies in Recoverable Items is what that one has deleted.
    .DESCRIPTION
        A journal or a plan that cannot be used says nothing about the time and the outcome: then the
        messages that its plans name are not known, and the others are not concerned. Only this
        computer is looked at: what was deleted from another one is not known here.
    .PARAMETER Dark
        Filled with the incidents of which it cannot be told what they have deleted: a plan is missing,
        cannot be read or is not the one of the journal, or the folder has neither a journal nor a plan.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)]$File, [System.Collections.ArrayList]$Dark = @())
    $found = @{}
    $path = Split-Path $PlanPath
    $guids = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $File.Rows) { if ($r.t -ceq 'mailbox') { $guids["$($r.address)"] = "$($r.guid)" } }
    $name = { param($Row, $Guid) "$($Guid["$($Row.mailbox)"])|$($Row.searchKey)|$($Row.messageId)" }
    # By the SearchKey the messages of this plan, for what cannot be read
    $keys = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($r in $File.Rows) {
        $key = "$($r.searchKey)"
        if ($r.t -cne 'item' -or -not $key) { continue }
        if (-not $keys.ContainsKey($key)) { $keys[$key] = New-Object System.Collections.ArrayList }
        $null = $keys[$key].Add([PSCustomObject]@{ No = [int]$r.no; Mailbox = "$($r.mailbox)"; Guid = "$($guids["$($r.mailbox)"])" })
    }
    $mine = $null
    foreach ($other in [System.IO.Directory]::GetDirectories((Split-Path $path), 'INC-*')) {
        $inc = Split-Path $other -Leaf
        if ($inc -eq (Split-Path $path -Leaf)) { continue }
        $all = try { Read-SharedText -Path (Join-Path $other 'journal.jsonl') } catch { '' }
        # Its first entry was written only in part: it has begun nothing
        if ($all -and $all.IndexOf("`n") -lt 0 -and -not @([System.IO.Directory]::GetFileSystemEntries($other) | Where-Object { (Split-Path $_ -Leaf) -notin 'journal.jsonl', 'incident.lock' }).Count) { continue }
        # A folder that was copied says what the first one says. One that was only renamed has more to
        # say than the folder that has its number now
        $of = try { "$((ConvertFrom-Json -InputObject ($all -split "`n", 2)[0] -ErrorAction Stop).incident)" } catch { '' }
        if ($of -and $of -ne $inc) {
            $origin = try { Read-SharedText -Path (Join-Path (Join-Path (Split-Path $other) $of) 'journal.jsonl') } catch { '' }
            if ($origin.StartsWith($all, [System.StringComparison]::Ordinal)) { continue }
        }
        # The lines of ten thousand entries take half a minute: only those that have one of these messages
        $plans = @{}; $texts = @{}; $whole = @{}
        foreach ($p in [System.IO.Directory]::GetFiles($other, 'plan-*.jsonl')) {
            $leaf = Split-Path $p -Leaf
            try { $bytes = [System.IO.File]::ReadAllBytes($p) } catch { continue }
            $texts[$leaf] = $script:IncidentUtf8.GetString($bytes)
            # As Write-IncidentFile: the hash in the journal is that of all after the first line
            $whole[$leaf] = $all.Contains((Get-Sha256Text -Bytes $bytes -From ([Array]::IndexOf($bytes, [byte]10) + 1)))
            foreach ($m in [regex]::Matches($texts[$leaf], '"searchKey":"([^"\\]+)"')) { if ($keys.ContainsKey($m.Groups[1].Value)) { $plans[$leaf] = $p; break } }
        }
        $gone = @([regex]::Matches($all, '"(plan-\d{3,9}\.jsonl)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique | Where-Object { -not $whole[$_] })
        # The entry PLAN with the name of the file can be damaged: the entries of the deletion have only its number
        $asked = foreach ($line in $all -split "`n") {
            if ($line -match '"type":"INTENT"' -and $line -match '"action":"Delete"' -and $line -match '"plan":(\d{1,9})[,}]') { Split-Path (Get-IncidentFilePath -Path $other -Kind 'plan' -Number ([int]$Matches[1])) -Leaf }
        }
        $gone = @(@($gone) + @($asked | Where-Object { $_ -and -not $texts.ContainsKey($_) }) | Select-Object -Unique)
        if (-not $of -and -not $texts.Count) {
            # Neither a journal nor a plan. One that never began has nothing else either
            if (@([System.IO.DirectoryInfo]::new($other).GetFiles() | Where-Object { $_.Name -ne 'incident.lock' -and $_.Length }).Count) { $null = $Dark.Add($inc) }
            continue
        }
        if (-not $plans.Count -and -not $gone.Count) { continue }
        $unsure = { param($Leaf) foreach ($no in Get-PlannedPlace -Text $texts[$Leaf] -Mine $keys) { if (-not $found[$no]) { $found[$no] = [PSCustomObject]@{ Incident = $inc; Known = $false } } } }
        $journal = Read-IncidentJournal -Path $other
        if ($journal.Damage) {
            foreach ($leaf in $plans.Keys) { & $unsure $leaf }
            if ($gone.Count) { $null = $Dark.Add($inc) }
            continue
        }
        if (-not $mine) {
            $mine = @{}
            $no = [int](@($File.Fact.plan)[0])
            foreach ($d in Get-DeletionTime -Journal (Read-IncidentJournal -Path $path)) { if ($d.Plan -eq $no) { $mine[$d.No] = $d.Time } }
            $mineOf = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
            foreach ($r in $File.Rows) { if ($r.t -ceq 'item' -and $mine.ContainsKey([int]$r.no)) { $mineOf[(& $name $r $guids)] = [int]$r.no } }
            $first = @($mine.Values | Sort-Object)[0]
        }
        $sums = @{}
        foreach ($e in $journal.Entries) { if ($e.type -ceq 'PLAN') { $sums["$($e.plan)"] = $e } }
        foreach ($set in @(Get-DeletionTime -Journal $journal | Where-Object { $_.Outcome -cin 'OK', 'UNKNOWN' } | Group-Object Plan)) {
            $e = $sums[$set.Name]
            $leaf = Split-Path "$($e.file)" -Leaf
            if ($gone -ccontains $leaf -and @($set.Group | Where-Object { $_.Time -ge $first })) { $null = $Dark.Add($inc) }
            if (-not $plans[$leaf]) { continue }
            $their = try { Read-IncidentFile -Path $plans[$leaf] -Kind 'plan' -Sha256 "$($e.sha256)" } catch { $null }
            if (-not $their) { & $unsure $leaf; continue }
            $g = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
            $rows = @{}
            foreach ($r in $their.Rows) { if ($r.t -ceq 'mailbox') { $g["$($r.address)"] = "$($r.guid)" } elseif ($r.t -ceq 'item') { $rows[[int]$r.no] = $r } }
            foreach ($d in $set.Group) {
                $no = $mineOf[(& $name $rows[$d.No] $g)]
                if ($no -and $d.Time -ge $mine[$no]) { $found[$no] = [PSCustomObject]@{ Incident = $inc; Known = $true } }
            }
        }
    }
    Write-Output -InputObject $found -NoEnumerate
}

function Get-RestoreBar {
    <#
    .SYNOPSIS
        Messages of a plan that are not put back whatever lies in Recoverable Items: by the number, Code
        and Text. One that is in the plan more than once in one mailbox, because which of them lies there
        cannot be told, and one that another incident has deleted later, or may have.
    .PARAMETER File
        Read-IncidentFile of the plan. Dark: as in Get-LaterDeletion.
    .PARAMETER Erase
        The same messages are not erased either: the texts are for that.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)]$File, [System.Collections.ArrayList]$Dark = @(), [switch]$Erase)
    $bar = @{}
    $by = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($r in $File.Rows) {
        # One that lay in Recoverable Items before the plan keeps its id and is known by it
        if ("$($r.searchKey)" -eq '' -or ($r.t -cne 'item' -and ($r.t -cne 'skipped' -or $r.skip -ceq 'in Recoverable Items'))) { continue }
        # The MessageId of a line that is not in the plan may be cut off, so the SearchKey is enough
        $key = "$($r.mailbox)".ToLowerInvariant() + '|' + $r.searchKey
        if (-not $by.ContainsKey($key)) { $by[$key] = New-Object System.Collections.ArrayList }
        $null = $by[$key].Add($r)
    }
    foreach ($set in $by.Values) {
        if ($set.Count -lt 2) { continue }
        foreach ($r in $set) {
            if ($r.t -ceq 'item' -and @($set | Where-Object { $_.t -cne 'item' -or $_.messageId -ceq $r.messageId }).Count -gt 1) { $bar[[int]$r.no] = [PSCustomObject]@{ Code = 'Several'; Text = "its mailbox had more than one message with this MessageId and this SearchKey when the plan was made. Which of them lies in Recoverable Items cannot be told, so none is $(if ($Erase) { 'erased' } else { 'moved' }). Its copy is in the quarantine" } }
        }
    }
    $later = Get-LaterDeletion -PlanPath $PlanPath -File $File -Dark $Dark
    foreach ($no in $later.Keys) {
        $of = $later[$no].Incident
        $bar[$no] = if ($later[$no].Known) { [PSCustomObject]@{ Code = 'DeletedLater'; Text = "$of has deleted this message after this incident did. $(if ($Erase) { 'It belongs to that one: erase it there' } else { 'Restore it there, if that was not done already' })" } }
        else { [PSCustomObject]@{ Code = 'MaybeLater'; Text = "$of has this message in a plan and is damaged: whether it has deleted the message later cannot be told$(if ($Erase) { ', so it is not erased' }). The copy is in the quarantine" } }
    }
    Write-Output -InputObject $bar -NoEnumerate
}

# --- Outcomes ----------------------------------------------------------------

function New-RestoreOutcome {
    <#
    .SYNOPSIS
        What became of one message that was to be put back. folder: the path it was moved to, folderId
        its id, inbox: that is not the folder it was deleted from. looked: Check unknown has asked for it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Outcome = 'NOT STARTED', [string]$Code, [string]$Reason, $Former, $Target)
    $to = if ($Target) { $Target } else { $Former }
    [PSCustomObject][ordered]@{ no = $No; outcome = $Outcome; code = $Code; reason = $Reason; at = ''; looked = $false; intent = $Former.intent -eq $true; folder = "$($to.folder)"; folderId = "$($to.folderId)"; inbox = $to.inbox -eq $true; bad = @(); extra = @(); proof = '' }
}

function New-RestoreControl {
    <#
    .SYNOPSIS
        What the job shares with the window (New-CopyControl), for the messages that were chosen.
    .PARAMETER Chosen
        By number OK, or OnlyFound for a message whose deletion the server did not confirm.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Chosen, [hashtable]$Outcome = @{})
    $c = New-CopyControl -Total $Chosen.Count -Outcome $Outcome
    $c.Chosen = $Chosen
    $c.EventLog = ''
    $c
}

function Get-RestoreCount {
    # Numbers of a restore. ok: moved back, there: somebody had done it before, notRead: moved, but not looked at again
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    $n = [ordered]@{ total = [int]$Control.Total; ok = 0; there = 0; notRead = 0; found = 0; odd = 0; inbox = 0; failed = 0; unknown = 0; unlooked = 0; gone = 0; notStarted = [int]$Control.Total }
    foreach ($o in (Get-CopyOutcome -Control $Control).Values) {
        if ($o.outcome -ceq 'NOT STARTED') { continue }
        $n.notStarted--
        switch -CaseSensitive ($o.outcome) {
            'OK' {
                $n.ok++
                if ($o.inbox) { $n.inbox++ }
                if ($o.code -ceq $script:RestoreNotRead) { $n.notRead++ } elseif ($o.code -ceq $script:RestoreFound) { $n.found++ } elseif ($o.code -cin $script:RestoreOdd) { $n.odd++ }
            }
            'FAILED' { $n.failed++ }
            'UNKNOWN' { $n.unknown++; if (-not $o.looked) { $n.unlooked++ } }
            'MOVED OR GONE' { if ($o.code -ceq $script:RestoreThere) { $n.there++ } else { $n.gone++ } }
        }
    }
    $n
}

function Save-RestoreOutcome {
    # The outcomes of an entry INTENT: on the disk first, then for the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][int]$Entry, [Parameter(Mandatory)][ValidateSet('Restore', 'Check')][string]$Action, [Parameter(Mandatory)][array]$Outcome)
    $lines = @(foreach ($o in $Outcome) { [ordered]@{ no = $o.no; outcome = $o.outcome; code = $o.code; reason = $o.reason; at = $o.at; looked = $o.looked; folder = $o.folder; folderId = $o.folderId; inbox = $o.inbox } })
    try { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $Entry; action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; items = $lines } }
    catch {
        if ($Action -ceq 'Restore') {
            # The next start will not know them either
            foreach ($o in $Outcome) { $o.outcome = 'UNKNOWN'; $o.code = 'NotWritten'; $o.looked = $false; $o.reason = "its outcome is not in the journal: $_"; Set-CopyOutcome -Control $Run.Control -Outcome $o }
        }
        throw
    }
    foreach ($o in $Outcome) { Set-CopyOutcome -Control $Run.Control -Outcome $o }
}

function Add-RestoreIntent {
    # What is going to be moved and where to, or only looked at. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][int[]]$No, [Parameter(Mandatory)][ValidateSet('Restore', 'Check')][string]$Action, $Target)
    $Run.Batch++
    $with = @{ action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; mailbox = $Mailbox; items = @($No) }
    if ($Target) { $with.folder = $Target.folder; $with.folderId = $Target.folderId; $with.inbox = [bool]$Target.inbox }
    Add-IncidentEntry -Incident $Run.Incident -Type INTENT -With $with
}

function Save-RestoreLeft {
    # Messages that are not moved now, each with its reason
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Outcome)
    if ($Outcome.Count -eq 0) { return }
    Save-RestoreOutcome -Run $Run -Entry (Add-RestoreIntent -Run $Run -Mailbox $Mailbox -No @($Outcome | ForEach-Object { $_.no }) -Action Check) -Action Check -Outcome $Outcome
}

# --- Where is it now ---------------------------------------------------------

function Find-DeletedItem {
    <#
    .SYNOPSIS
        Where messages that were deleted are now, by number: Live and Bin, the messages with the same
        SearchKey and MessageId in folders and in Recoverable Items where users reach it, Deep, how many
        lie in a part of it that only an administrator reaches, Kept, the same with older versions and with
        those from before the plan, Twin, how many from before the plan lie where users reach it, and
        Error with Kind when that could not be read. Reads only.
    .DESCRIPTION
        What was found before the plan was made and is not in it is another message, and so is one of
        the plan that was not deleted. Folders with copies of an incident do not count.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $r = @{}
    foreach ($i in $Item) { $r[[int]$i.no] = [PSCustomObject]@{ Live = @(); Bin = @(); Deep = 0; Kept = 0; Twin = 0; Error = ''; Kind = '' } }
    $bad = { param($Text, $Kind) foreach ($x in $r.Values) { $x.Error = "$Text"; $x.Kind = "$Kind" } }
    $of = $Run.Mailboxes[$Mailbox]
    $archive = Read-BoxArchive -Run $Run -Mailbox $Mailbox
    if ($archive.Why) { & $bad $archive.Why ''; return $r }
    $found = Search-PlannedItem -Run $Run -Address $Mailbox -HasArchive $archive.Has -Item $Item
    if ($found.State -ne 'Checked') { & $bad $found.Reason $found.Kind; return $r }
    $planned = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($i in $of.Items) { $null = $planned.Add("$($i.itemId)") }
    foreach ($i in $Item) {
        $x = $r[[int]$i.no]
        $any = @($found.Found | Where-Object { $_ -and $_.InRecoverable -and (Test-SameItem -Found $_ -Item $i) })
        $x.Kept = @($any | Where-Object { $_.FolderPath -notmatch $script:UserBin }).Count
        $x.Twin = @($any | Where-Object { $_.FolderPath -match $script:UserBin -and $of.Before.ContainsKey($_.ItemId) }).Count
        $same = @($found.Found | Where-Object { (Test-SameItem -Found $_ -Item $i) -and -not $of.Before.ContainsKey($_.ItemId) -and -not $planned.Contains($_.ItemId) })
        $x.Live = @($same | Where-Object { -not $_.InRecoverable -and -not (Test-CopyPlace $_.FolderPath) })
        $x.Bin = @($same | Where-Object { $_.InRecoverable -and $_.FolderPath -match $script:UserBin })
        $x.Deep = @($same | Where-Object { $_.InRecoverable -and $_.FolderPath -notmatch $script:UserBin -and $_.FolderPath -notmatch $script:NotDeletedPlace }).Count
    }
    $r
}

function Get-FoundPlace {
    # Path of a found message for people
    param([Parameter(Mandatory)]$Found)
    "$(if ($Found.InArchive) { 'Archive ' })$($Found.FolderPath)"
}

function Get-RestoreTarget {
    <#
    .SYNOPSIS
        The folder a message goes back to: folderId, folder (its path now) and inbox. The folder of the
        plan by its id, also when it was renamed or moved, else the Inbox of the mailbox.
    .PARAMETER Tree
        A table of the caller: the folders of this mailbox are read once.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)]$Item, [Parameter(Mandatory)][hashtable]$Tree)
    $archive = [bool]$Item.archive
    if (-not $Tree[$archive]) { $Tree[$archive] = Read-EwsTree -Connection $Run.Connection -Mailbox $Mailbox -Root $(if ($archive) { 'archivemsgfolderroot' } else { 'msgfolderroot' }) }
    $id = "$($Item.folderId)"
    if ($Tree[$archive].ContainsKey($id)) { return [PSCustomObject]@{ folderId = $id; folder = "$(if ($archive) { 'Archive ' })$($Tree[$archive][$id])"; inbox = $false } }
    if (-not $Tree.Inbox) { $Tree.Inbox = Read-EwsInbox -Connection $Run.Connection -Mailbox $Mailbox }
    if (-not $Tree[$false]) { $Tree[$false] = Read-EwsTree -Connection $Run.Connection -Mailbox $Mailbox -Root 'msgfolderroot' }
    $path = $Tree[$false][$Tree.Inbox]
    [PSCustomObject]@{ folderId = $Tree.Inbox; folder = $(if ($path) { $path } else { 'Inbox' }); inbox = $true }
}

function Get-RestoreAnswer {
    <#
    .SYNOPSIS
        The outcome of a message by what was found of it (Find-DeletedItem), without a word of the server
        about its move. Nothing when it lies in Recoverable Items, alone, as before.
    .PARAMETER Target
        The folder it was going to, when a move was sent.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [Parameter(Mandatory)]$Place, $Former, $Target)
    $new = @{ No = $No; Former = $Former; Target = $Target }
    $p = $Place
    if ($p.Live) {
        $here = @($p.Live | Where-Object { $Target -and $_.FolderId -ceq $Target.folderId })
        if ($p.Live.Count -gt 1) {
            $all = @($p.Live | ForEach-Object { Get-FoundPlace $_ } | Select-Object -Unique) -join ', '
            if ($here) { return New-RestoreOutcome @new -Outcome OK -Code 'Twice' -Reason "it is there $($p.Live.Count) times: $all. This program moves a message once, somebody else has made the others" }
            return New-RestoreOutcome @new -Outcome 'MOVED OR GONE' -Code $script:RestoreThere -Reason "it is there already, $($p.Live.Count) times: $all. Nothing was moved"
        }
        if ($here) { return New-RestoreOutcome @new -Outcome OK -Code $script:RestoreFound -Reason "found in $(Get-FoundPlace $here[0]). The server did not confirm that it was moved there" }
        return New-RestoreOutcome @new -Outcome 'MOVED OR GONE' -Code $script:RestoreThere -Reason "it is already there, in $(Get-FoundPlace $p.Live[0]): somebody has put it back"
    }
    if ($p.Bin) { return }
    if ($p.Deep) { return New-RestoreOutcome @new -Outcome 'MOVED OR GONE' -Code 'Purged' -Reason 'it was purged by its owner or by Exchange and lies in a part of Recoverable Items that only an administrator reaches. Its copy is in the quarantine' }
    New-RestoreOutcome @new -Outcome 'MOVED OR GONE' -Code 'Nowhere' -Reason 'it is not in Recoverable Items any more, purged by its owner or past its retention. Its copy is in the quarantine'
}

# --- The move ----------------------------------------------------------------

function Send-Restore {
    # Ask the server once to move these messages into this folder. Returns the codes in the order of its answer
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$FolderId, [Parameter(Mandatory)][array]$ItemId)
    $request = New-EwsRequest -Name 'MoveItem' -Mailbox $Mailbox
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ToFolderId') 't:FolderId' @{ Id = $FolderId }
    $ids = Add-EwsNode $request.Operation 'm:ItemIds'
    foreach ($id in $ItemId) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $id } }
    $null = Add-EwsNode $request.Operation 'm:ReturnNewItemIds' -Text 'true'
    foreach ($a in Get-EwsNode (Invoke-EwsRequest -Connection $Run.Connection -Request $request -Mailbox $Mailbox) '//m:ResponseMessages/*') {
        $code = Get-EwsText $a './m:ResponseCode'
        # Without a code it says nothing
        if (-not $code -or ($code -ceq 'NoError') -ne ($a.GetAttribute('ResponseClass') -ceq 'Success')) { $code = 'ErrorInternalServerError' }
        [PSCustomObject]@{ Code = $code; Text = "${code}: $(Get-EwsText $a './m:MessageText')" }
    }
}

function Move-Batch {
    <#
    .SYNOPSIS
        One batch for one folder, whose content was compared a moment ago: the look of the client itself,
        the entry in the journal, the move, the outcome of each. Returns why the server is silent, or nothing.
    .PARAMETER Ready
        no, itemId and changeKey in Recoverable Items, folderId, Item, Target and At.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Ready)
    $c = $Run.Control
    $to = $Ready[0].Target
    $outcome = { param($X, $Outcome, $Code, $Reason) New-RestoreOutcome -No $X.no -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$X.no] -Target $to }
    $now = Get-UptimeSec
    $late = @($Ready | Where-Object { $now - $_.At -gt $script:DeleteStaleSec })
    if ($late) { Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($x in $late) { & $outcome $x 'NOT STARTED' 'TooSlow' "it was compared more than $script:DeleteStaleSec s before it could be moved. The server is slow: continue later" }) }
    $some = @($Ready | Where-Object { $now - $_.At -le $script:DeleteStaleSec })
    if (-not $some -or $c.Stop) { return }
    try { $wrong = Register-EwsMove -Connection $Run.Connection -Mailbox $Mailbox -Item $some }
    catch {
        $f = Get-EwsFailure $_
        # Closed meanwhile: nothing is written into a closed incident either
        if ($f.Kind -ceq 'NotAllowed') { throw }
        $quiet = $f.Kind -in $script:SilentKinds
        Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($x in $some) { & $outcome $x $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "it could not be looked at again, so it was not moved: $($f.Text)" })
        return $(if ($quiet) { $f.Text })
    }
    Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($x in $some) { $w = $wrong[[int]$x.no]; if ($w) { & $outcome $x $(if ($w.Code -ceq 'Touched') { 'NOT STARTED' } else { 'FAILED' }) $w.Code "$($w.Text), so it was not moved" } })
    $go = @($some | Where-Object { -not $wrong[[int]$_.no] })
    if (-not $go -or $c.Stop) { return }

    $entry = Add-RestoreIntent -Run $Run -Mailbox $Mailbox -No @($go | ForEach-Object { [int]$_.no }) -Action Restore -Target $to
    $f = $null; $answers = @(); $lost = ''; $why = ''; $new = @()
    try { $answers = @(Send-Restore -Run $Run -Mailbox $Mailbox -FolderId $to.folderId -ItemId @($go | ForEach-Object { $_.itemId })) } catch { $f = Get-EwsFailure $_ }
    if ($f -and $f.Kind -ceq 'NotAllowed') {
        # The client has not sent it: something is wrong with the program or the plan, so no more of it
        $new = @(foreach ($x in $go) { & $outcome $x 'FAILED' $f.Kind $f.Text }); $lost = $f.Text
    }
    elseif ($f -and $f.Kind -ceq 'Refused' -and $f.Code -cmatch '^Error') { $new = @(foreach ($x in $go) { & $outcome $x 'FAILED' $f.Code "the server refused: $($f.Text)" }) }
    elseif ($f -and ($f.Code -cnotmatch '^Error' -or $f.Code -cmatch 'Timeout|InternalServer')) { $why = "the answer to the move was lost: $($f.Text)" }
    elseif (-not $f -and $answers.Count -ne $go.Count) { $why = "the server answered for $($answers.Count) of $($go.Count) messages of a move" }
    elseif (-not $f -and @($answers | Where-Object { $_.Code -cne 'NoError' }).Count -eq 0) { $new = @(foreach ($x in $go) { & $outcome $x 'OK' $script:RestoreNotRead 'moved, and not read again yet' }) }
    else {
        # An answer does not say which message it is about: with an error among them each one is looked for
        $e = Get-BatchError -Failure $f -Answer $answers -Refused $script:RestoreRefused
        $where = Find-DeletedItem -Run $Run -Mailbox $Mailbox -Item @($go | ForEach-Object { $_.Item })
        $new = @(foreach ($x in $go) {
            $p = $where[[int]$x.no]
            if ($p.Error) { & $outcome $x 'UNKNOWN' 'NotFound' "the server reported $($e.Code), and the mailbox could not be looked into: $($p.Error)"; $lost = "after an error in a move the mailbox $Mailbox could not be read"; continue }
            $o = Get-RestoreAnswer -No $x.no -Place $p -Former $c.Outcome[[int]$x.no] -Target $to
            if ($o) { $o }
            elseif ($e.Code -cmatch $script:RestoreRefused) { & $outcome $x 'FAILED' $e.Code "the server did not move it: $($e.Text)" }
            else { $o = & $outcome $x 'UNKNOWN' $e.Code "it is still in Recoverable Items, but the server may still be working on it: $($e.Text)"; $o.at = Format-UtcTime ([datetime]::UtcNow); $o }
        })
    }
    if ($why) { $new = @(foreach ($x in $go) { & $outcome $x 'UNKNOWN' $(if ($f) { $f.Kind } else { 'Partial' }) "whether it was moved is not known: $why" }); $lost = $why }
    foreach ($o in $new) { $o.intent = $o.outcome -cne 'FAILED' }
    # Before the journal: whatever happens to that, nothing more is begun
    if ($lost) { $c.Lost = $lost }
    Save-RestoreOutcome -Run $Run -Entry $entry -Action Restore -Outcome $new
}

function Restore-MailboxItem {
    <#
    .SYNOPSIS
        Put these messages of one mailbox back: find each, compare its content with that of its proven
        copy, move, and read the mailbox again. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $c = $Run.Control
    $say = { param($No, $Outcome, $Code, $Reason, $Target) New-RestoreOutcome -No $No -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$No] -Target $Target }
    $left = New-Object System.Collections.ArrayList
    $tree = @{}
    $todo = New-Object System.Collections.ArrayList
    $silent = ''
    try {
        $where = Find-DeletedItem -Run $Run -Mailbox $Mailbox -Item $Item
        foreach ($i in $Item) {
            $no = [int]$i.no
            $p = $where[$no]
            if ($p.Error) { $quiet = $p.Kind -in $script:SilentKinds; if ($quiet) { $silent = $p.Error }; $null = $left.Add((& $say $no $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($p.Kind) { $p.Kind } else { 'NotRead' }) "the mailbox could not be read, so it was not moved: $($p.Error)")); continue }
            # A lost move of an earlier run may have been carried out late
            $o = Get-RestoreAnswer -No $no -Place $p -Former $c.Outcome[$no] -Target $(if ($c.Outcome[$no].intent) { $c.Outcome[$no] })
            if ($o) { $null = $left.Add($o); continue }
            if ($p.Bin.Count -gt 1) { $null = $left.Add((& $say $no 'FAILED' 'Several' "$($p.Bin.Count) messages in Recoverable Items have its MessageId and its SearchKey. Which one was deleted by this incident cannot be told, so none was moved. Its copy is in the quarantine")); continue }
            if ([bool]$p.Bin[0].InArchive -ne [bool]$i.archive) { $null = $left.Add((& $say $no 'FAILED' 'OtherPlace' "it lies in Recoverable Items of the $(if ($i.archive) { 'mailbox and was in its archive' } else { 'archive and was in the mailbox' }), so somebody has moved it and it was left there")); continue }
            $null = $todo.Add(@{ Item = $i; Found = $p.Bin[0]; Target = (Get-RestoreTarget -Run $Run -Mailbox $Mailbox -Item $i -Tree $tree) })
        }
    } catch {
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($i in $Item) { & $say $i.no $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "the mailbox could not be read, so it was not moved: $($f.Text)" })
        return $(if ($quiet) { $f.Text })
    }
    Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @($left)
    if ($silent) { return $silent }
    $ready = New-Object System.Collections.ArrayList
    # One folder after the other: a request has one target
    foreach ($t in @($todo | Sort-Object -Property { $_.Target.folderId }, { [int]$_.Item.no })) {
        if ($ready.Count -and ($ready[0].folderId -cne $t.Target.folderId -or $ready.Count -ge $script:EwsMostDeletes -or (Get-UptimeSec) - $ready[0].At -ge $script:DeleteFlushSec)) {
            $silent = Move-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready)
            $ready.Clear()
            if ($silent) { break }
        }
        if ($c.Stop -or $c.Lost) { break }
        $no = [int]$t.Item.no
        $k = $Run.Copies[$no]
        # From its end on: the client compares the ChangeKey of this reading right before the move
        try { $is = Read-EwsProof -Connection (Get-CopyConnection -Connection $Run.Connection -Bytes (2 * [long]$k.length)) -Mailbox $Mailbox -ItemId $t.Found.ItemId; $at = Get-UptimeSec }
        catch {
            $f = Get-EwsFailure $_
            $quiet = $f.Kind -in $script:SilentKinds
            Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(& $say $no $(if ($quiet -or $f.Code -ceq 'ErrorItemNotFound') { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "its content could not be read, so it was not moved: $($f.Text)" $t.Target)
            if ($quiet) { $silent = Test-MailboxSilent -Connection $Run.Connection -Mailbox $Mailbox -FolderId $t.Found.FolderId; if ($silent) { break } }
            continue
        }
        Clear-CopyMemory -Bytes $is.Length
        $source = [PSCustomObject]@{ MessageId = $k.messageId; SearchKey = $k.searchKey; Length = $k.length; Sha256 = $k.sha256; Class = $k.class; Named = $k.named }
        $wrong = Compare-EwsProof -Source $source -Copy $is
        if ($wrong) { Save-RestoreLeft -Run $Run -Mailbox $Mailbox -Outcome @(& $say $no 'FAILED' 'Changed' "what lies in Recoverable Items is not what was deleted, so it was not moved: $wrong. Its copy is in the quarantine" $t.Target); continue }
        $null = $ready.Add([PSCustomObject]@{ no = $no; itemId = $t.Found.ItemId; changeKey = $is.ChangeKey; folderId = $t.Target.folderId; Item = $t.Item; Target = $t.Target; At = $at })
    }
    if ($ready.Count -and -not $silent -and -not $c.Stop -and -not $c.Lost) { $silent = Move-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) }
    # Also after Stop: what was moved is read again
    $moved = @($Item | Where-Object { $o = $c.Outcome[[int]$_.no]; $o.outcome -ceq 'OK' -and $o.code -ceq $script:RestoreNotRead })
    if ($moved -and -not $silent -and -not $c.Lost) { $silent = Resolve-RestoredItem -Run $Run -Mailbox $Mailbox -Item $moved }
    $silent
}

function Resolve-RestoredItem {
    <#
    .SYNOPSIS
        Read a mailbox after a move, or for Check unknown: is each message in the folder it was moved to,
        and once. Reads only. One without an answer that still lies in Recoverable Items is NOT STARTED
        only at the second look, five minutes after the first. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $c = $Run.Control
    $entry = Add-RestoreIntent -Run $Run -Mailbox $Mailbox -No @($Item | ForEach-Object { [int]$_.no }) -Action Check
    $where = Find-DeletedItem -Run $Run -Mailbox $Mailbox -Item $Item
    $silent = ''
    $now = [datetime]::UtcNow
    $all = foreach ($i in $Item) {
        $no = [int]$i.no
        $former = $c.Outcome[$no]
        $p = $where[$no]
        $sure = $former.outcome -ceq 'OK'
        if ($p.Error) {
            $new = $former.PSObject.Copy()
            $new.looked = $true
            $new.reason = "$(if ($sure) { 'moved, but the' } else { 'the' }) mailbox could not be looked into: $($p.Error)"
            if ($p.Kind -in $script:SilentKinds) { $silent = $p.Error }
            $new; continue
        }
        $o = Get-RestoreAnswer -No $no -Place $p -Former $former -Target $former
        if ($sure) {
            # The server has confirmed the move
            if (-not $o) { New-RestoreOutcome -No $no -Outcome 'MOVED OR GONE' -Code 'DeletedAgain' -Reason "it was moved to $($former.folder) and lies in Recoverable Items again: somebody has deleted it" -Former $former; continue }
            if ($o.code -ceq $script:RestoreFound) { $o.code = ''; $o.reason = '' }
            elseif ($o.code -ceq $script:RestoreThere) { $o.outcome = 'OK'; $o.code = 'MovedOn'; $o.reason = "it was moved to $($former.folder), and somebody has moved it on: $(@($p.Live | ForEach-Object { Get-FoundPlace $_ } | Select-Object -Unique) -join ', ')" }
            elseif ($o.outcome -cne 'OK') { $o.code = 'GoneAgain'; $o.reason = "it was moved to $($former.folder) and is not there any more: somebody has deleted it" }
            $o; continue
        }
        if ($o) { $o; continue }
        $first = ConvertTo-UtcTime $former.at
        if ($first -and ($now - $first).TotalSeconds -ge $script:CopyAgainSec) { New-RestoreOutcome -No $no -Code 'StillThere' -Reason 'looked for twice, it was not moved' -Former $former; continue }
        $new = $former.PSObject.Copy()
        if (-not $first) { $first = $now; $new.at = Format-UtcTime $now }
        $new.looked = $true
        $new.code = 'StillThere'
        $new.reason = "it is still in Recoverable Items. The server may still be working on it: check again after $($first.AddSeconds($script:CopyAgainSec).ToLocalTime().ToString('HH:mm:ss', [cultureinfo]::InvariantCulture))"
        $new
    }
    Save-RestoreOutcome -Run $Run -Entry $entry -Action Check -Outcome @($all)
    $silent
}

function Test-RestoreOpen {
    # Whether a run works on a message with this outcome. Check: only what is not known, or was not read again
    param($Outcome, [switch]$Check)
    $what = "$($Outcome.outcome)"
    if ($Check) { $what -ceq 'UNKNOWN' -or ($what -ceq 'OK' -and $Outcome.code -ceq $script:RestoreNotRead) } else { $what -cin '', 'NOT STARTED', 'FAILED' }
}

function Invoke-PlanRestore {
    <#
    .SYNOPSIS
        Job: put the messages of this run back. The control has the outcomes, also when it throws.
    .PARAMETER With
        Incident (the open handle), Plan, Number (of the run), PlanPath, Sha256, Quarantine, Copies and
        Deleted (outcomes of both by number), No, the messages of this run, and Messages: the number the
        operator has typed.
    .PARAMETER Check
        Look for the messages without a known outcome, and for those that were not read again. Move none.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Control, [switch]$Check)
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    if ("$($file.Fact.quarantine)" -ne $With.Quarantine) { throw "The plan names the quarantine $($file.Fact.quarantine), not $($With.Quarantine)" }
    $boxes = Get-PlanBox -File $file
    $wanted = New-Object 'System.Collections.Generic.HashSet[int]' (, [int[]]@($With.No))
    $work = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $no = New-Object System.Collections.ArrayList
    foreach ($i in $file.Rows) {
        if ($i.t -cne 'item') { continue }
        $n = [int]$i.no
        if (-not $Control.Chosen.ContainsKey($n) -or -not (Test-RestoreOpen -Outcome $Control.Outcome[$n] -Check:$Check)) { continue }
        if (-not $Check -and -not $wanted.Contains($n)) { continue }
        if ("$($With.Deleted[$n].outcome)" -cne 'OK') { throw "Message $n was not deleted by this incident" }
        $null = $no.Add($n)
        $box = "$($i.mailbox)"
        if (-not $work.Contains($box)) { $work[$box] = New-Object System.Collections.ArrayList }
        $null = $work[$box].Add($i)
    }
    if (-not $Check -and ($no.Count -ne $With.Messages -or $no.Count -ne $wanted.Count)) { throw "$($no.Count) messages are to be restored, and $($With.Messages) were confirmed" }
    $run = @{ Connection = $Connection; Incident = $With.Incident; Control = $Control; Quarantine = $With.Quarantine; Plan = $With.Plan; Number = $With.Number; Batch = 0; Copies = $With.Copies; Mailboxes = $boxes }
    $refused = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $bar = @{}
    try {
        if (-not $Check -and $no.Count) { $null = Register-EwsRestore -PlanPath $With.PlanPath -Sha256 $With.Sha256 -No ([int[]]@($no)) -Refused $refused -Barred $bar }
        $silent = 0; $asked = 0
        foreach ($box in @($work.Keys)) {
            if ($Control.Stop -or $Control.Lost) { break }
            $Control.Now = $box
            if ($refused[$box]) { Save-RestoreLeft -Run $run -Mailbox $box -Outcome @(foreach ($i in $work[$box]) { New-RestoreOutcome -No $i.no -Code 'Addresses' -Reason "nothing was moved in this mailbox: $($refused[$box])" -Former $Control.Outcome[[int]$i.no] }); continue }
            $some = @($work[$box] | Where-Object { -not $bar[[int]$_.no] })
            Save-RestoreLeft -Run $run -Mailbox $box -Outcome @(foreach ($i in $work[$box]) { $w = $bar[[int]$i.no]; if ($w) { New-RestoreOutcome -No $i.no -Outcome 'FAILED' -Code $w.Code -Reason $w.Text -Former $Control.Outcome[[int]$i.no] } })
            if (-not $some) { continue }
            $asked++
            $why = if ($Check) { Resolve-RestoredItem -Run $run -Mailbox $box -Item $some } else { Restore-MailboxItem -Run $run -Mailbox $box -Item $some }
            if ($why) { $silent++; if ($silent -ge 3 -and -not $Control.Lost) { $Control.Lost = "the server did not answer for three mailboxes in a row: $why" } } else { $silent = 0 }
        }
        if (-not $Control.Lost -and $asked -and $silent -eq $asked) { $Control.Lost = 'the server did not answer' }
    } finally { $script:EwsMayRestore = @{}; $script:EwsMayMove.Clear() }
    $count = Get-RestoreCount -Control $Control
    if (($Control.Stop -or $Control.Lost) -and ($count.notStarted -or $count.unknown -or $count.notRead)) { $null = Add-IncidentEntry -Incident $With.Incident -Type STOPPED -With @{ plan = $With.Plan; run = $With.Number; reason = $(if ($Control.Lost) { $Control.Lost } else { $Control.Reason }); counts = $count } }
    if (-not $Check) { $Control.EventLog = "$(Write-RestoreEvent -Control $Control -Work $work -Plan "$($file.Fact.incident) plan $($With.Plan) run $($With.Number)")" }
}

function Write-RestoreEvent {
    # What came of each mailbox of a run, for the Windows Event Log
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Work, [Parameter(Mandatory)][string]$Plan)
    $c = Get-RestoreCount -Control $Control
    $lines = foreach ($box in $Work.Keys) {
        $n = @{}
        foreach ($i in $Work[$box]) { $o = $Control.Outcome[[int]$i.no]; $n[$(if ($o) { $o.outcome } else { 'NOT STARTED' })]++ }
        "${box}: $(@(foreach ($name in $script:CopyOutcomes) { if ($n[$name]) { "$name $($n[$name])" } }) -join ', ')"
    }
    Write-WindowsEvent -Kind RESTORED -Text "$Plan. Moved back $($c.ok) of $($c.total), there already $($c.there), failed $($c.failed), unknown $($c.unknown), gone $($c.gone), not started $($c.notStarted). Operator $(Get-OperatorName)." -Line ([string[]]@($lines)) -Warning:($c.ok + $c.there -ne $c.total)
}

# --- Before the start --------------------------------------------------------

function Get-RestoreChoice {
    <#
    .SYNOPSIS
        Rows of the messages that can still be put back, for the operator to choose from. Include is set
        for all whose deletion the server has confirmed, and later for those that were chosen before. One
        that was only found in Recoverable Items is named as such and has to be chosen. What was erased, or
        may have been, is not among them.
    .PARAMETER Item
        Rows of the plan. Deleted, Restored, Erased: outcomes by number.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Item, [Parameter(Mandatory)][hashtable]$Deleted, [hashtable]$Restored = @{}, [hashtable]$Erased = @{}, [hashtable]$Chosen = @{})
    foreach ($i in $Item) {
        $no = [int]$i.no
        $d = $Deleted[$no]
        if ("$($d.outcome)" -cne 'OK' -or -not (Test-RestoreOpen -Outcome $Restored[$no]) -or -not (Test-RestoreOpen -Outcome $Erased[$no])) { continue }
        $found = $d.code -ceq $script:OnlyFound
        [PSCustomObject]@{
            RowKey = "$no"; Include = $(if ($Chosen.Count) { $Chosen.ContainsKey($no) } else { -not $found }); No = $no; Mailbox = "$($i.mailbox)"; Folder = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Found = $found
            Deleted = $(if ($found) { 'not confirmed: only found in Recoverable Items' } else { 'by this incident' }); Before = $(if ($Chosen.ContainsKey($no) -and $Restored[$no]) { "$($Restored[$no].reason)" } else { '' }); RowLevel = $(if ($found) { 'Warning' } else { '' })
        }
    }
}

function Test-Restore {
    <#
    .SYNOPSIS
        Job before a restore is confirmed: what comes back and what does not. Reads only. Returns as
        Test-Deletion Rows, Messages, Mailboxes and Ok.
    .PARAMETER No
        Numbers of the messages that were chosen.
    .PARAMETER Found
        Those of them whose deletion the server did not confirm.
    .PARAMETER Stay
        How many deleted messages were not chosen. Open: how many of the plan were not deleted. Erased: how
        many were erased for good.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$No, [AllowEmptyCollection()][int[]]$Found = @(), [int]$Stay, [int]$Open, [int]$Erased, [switch]$Again)
    $rows = New-Object System.Collections.ArrayList
    $say = { param($Name, $State, $Text) $null = $rows.Add([PSCustomObject]@{ Name = $Name; State = $State; Text = $Text }) }
    $result = [PSCustomObject]@{ Rows = @(); Messages = 0; Mailboxes = 0; Ok = $false }
    try { $plan = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256 } catch { & $say 'Plan' Stop "$_"; $plan = $null }
    if ($plan) {
        $want = New-Object 'System.Collections.Generic.HashSet[int]' (, $No)
        $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($i in $plan.Rows) { if ($i.t -ceq 'item' -and $want.Contains([int]$i.no)) { $result.Messages++; $null = $names.Add("$($i.mailbox)") } }
        $result.Mailboxes = $names.Count
        & $say 'Searched for' Ok "$($plan.Fact.text)"
        & $say 'Dangerous mail' Note 'users see these messages again and can open them, with their links and attachments'
        if ($Found.Count) { & $say 'Not proven' Note "the server did not confirm that this program deleted $(Format-Count $Found.Count message) of them: only found in Recoverable Items. Somebody else may have put $(if ($Found.Count -eq 1) { 'it' } else { 'them' }) there" }
        if ($Erased) { & $say 'Erased for good' Note "$(Format-Count $Erased message) $(if ($Erased -eq 1) { 'was' } else { 'were' }) erased and cannot be restored. $(if ($Erased -eq 1) { 'Its copy is' } else { 'Their copies are' }) in $($plan.Fact.quarantine), folder $(Get-CopyFolderName -Incident $plan.Fact.incident -Plan $plan.Fact.plan -Sha256 $Sha256)" }
        if ($Stay) { & $say 'Stay deleted' Ok "$(Format-Count $Stay message) not chosen" }
        if ($Open) { & $say 'Not deleted' Note "$(Format-Count $Open message) of the plan $(if ($Open -eq 1) { 'was' } else { 'were' }) not deleted. After a restore this plan deletes nothing any more: that needs a new search" }
        & $say 'Go to' Ok 'the folder each was deleted from. Is that folder gone: the Inbox of the same mailbox'
        try {
            $dark = New-Object System.Collections.ArrayList
            $bar = Get-RestoreBar -PlanPath $PlanPath -File $plan -Dark $dark
            $by = @($No | Where-Object { $bar[$_] } | ForEach-Object { $bar[$_] })
            foreach ($set in @($by | Group-Object Text)) { & $say 'Not moved' $(if ($set.Count -eq $No.Count) { 'Stop' } else { 'Unknown' }) "$(Format-Count $set.Count message)$(if ($set.Count -gt 1) { ', for each the same reason' }): $($set.Name)" }
            if ($dark.Count) { & $say 'Other incidents' Note "$(@($dark | Sort-Object -Unique) -join ', '): a plan is missing, was changed or cannot be read. $(if (@($dark | Sort-Object -Unique).Count -eq 1) { 'This incident' } else { 'These incidents' }) may have deleted some of the messages later" }
            if ($by.Count -lt $No.Count) { & $say 'Other computers' Note 'an incident of another computer or Windows account may have deleted the same messages later. This program cannot see that' }
            $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No -Word restored
            $not = @($names | Where-Object { $may.Refused.ContainsKey($_) } | Sort-Object)
            if ($not) { & $say 'Mailboxes' $(if ($not.Count -eq $names.Count) { 'Stop' } else { 'Unknown' }) "nothing is moved in $(Format-Count $not.Count mailbox). $($not[0]): $($may.Refused[$not[0]])" }
            if ($may.Lost) { & $say 'Former quarantine' Note "$($may.Lost -join ', '): no mailbox has this address any more. If the mailbox still exists under another address, it is not recognized as a former quarantine" }
        } catch { & $say 'Mailboxes' Stop "$_" }
        & $say 'Copies' Ok "stay in $($plan.Fact.quarantine)"
    }
    $why = Get-EventLogReason
    if ($why) { & $say 'Windows Event Log' Note "not written: $why. The operator log and the journal of the incident are" }
    $result.Rows = @($rows)
    $result.Ok = $result.Messages -gt 0 -and @($rows | Where-Object { $_.State -eq 'Stop' }).Count -eq 0
    $result
}

# --- What the journal tells --------------------------------------------------

function Add-RestoreStory {
    <#
    .SYNOPSIS
        Take one entry of the journal into the story of the restore of a plan: Restore with Chosen (every
        message chosen so far, by number), Now (those of the last confirmation), Outcome and Reason.
        Returns what is wrong with the entry.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [Parameter(Mandatory)]$Entry)
    $e = $Entry
    if (-not $Story.Delete -or $e.plan -ne $Story.Plan.plan) { return "entry $($e.n) of the journal restores messages of a plan that has deleted none" }
    $what = "$($e.type) $($e.action)".Trim()
    if ($e.type -ceq 'CONFIRMED') {
        if ($e.action -cne 'Restore') { return "entry $($e.n) of the journal goes on with a deletion after its messages were restored" }
        if ($e.run -ne $Story.Copy.Run + 1) { return "entry $($e.n) of the journal confirms the run $($e.run), and that is not the next one" }
        if (-not $Story.Restore) { $Story.Restore = @{ Chosen = @{}; Now = @{}; Outcome = @{}; Reason = ''; Run = 0 } }
        $r = $Story.Restore
        $Story.Copy.Run = $r.Run = [int]$e.run
        $r.Now = @{}
        foreach ($no in $e.items) { if ($null -ne $no) { $r.Now[[int]$no] = 'OK' } }
        foreach ($no in $e.found) { if ($null -ne $no) { $r.Now[[int]$no] = $script:OnlyFound } }
        foreach ($no in $r.Now.Keys) {
            $d = $Story.Delete.Outcome[$no]
            if ("$($d.outcome)" -cne 'OK' -or ($d.code -ceq $script:OnlyFound -and $r.Now[$no] -cne $script:OnlyFound)) { return "entry $($e.n) of the journal restores the message $no, and that was not deleted by this incident" }
            if ($Story.Erase -and "$($Story.Erase.Outcome[$no].outcome)" -cnotin '', 'NOT STARTED', 'FAILED') { return "entry $($e.n) of the journal restores the message $no, and that was erased" }
            $r.Chosen[$no] = $r.Now[$no]
        }
        $r.Reason = 'the program ended while it restored'
        return
    }
    $r = $Story.Restore
    if (-not $r) { return "entry $($e.n) of the journal belongs to a restore that nobody has confirmed" }
    if ($what -ceq 'RESUMED') { return }
    if ($e.run -ne $r.Run -or $e.run -ne $Story.Copy.Run) { return "entry $($e.n) of the journal belongs to a restore that nobody has confirmed" }
    $by = $r.Outcome
    switch -CaseSensitive ($what) {
        'INTENT Restore' {
            foreach ($no in $e.items) {
                if (-not $r.Now.ContainsKey([int]$no)) { return "entry $($e.n) of the journal restores the message $no, which nobody has chosen" }
                $by[[int]$no] = New-RestoreOutcome -No $no -Outcome UNKNOWN -Code 'NoOutcome' -Reason 'the program ended before the outcome of the move was written' -Former ([PSCustomObject]@{ intent = $true }) -Target $e
            }
        }
        { $_ -cin 'RESULT Restore', 'RESULT Check' } {
            foreach ($i in $e.items) {
                if ($script:CopyOutcomes -cnotcontains $i.outcome -or -not $r.Chosen.ContainsKey([int]$i.no)) { return "entry $($e.n) of the journal has an outcome this version does not know: $($i.no) $($i.outcome)" }
                $o = New-RestoreOutcome -No $i.no -Outcome $i.outcome -Code "$($i.code)" -Reason "$($i.reason)" -Former $by[[int]$i.no] -Target $i
                if ($what -ceq 'RESULT Restore') { $o.intent = $o.outcome -cne 'FAILED' }
                $o.looked = $i.looked -eq $true
                $o.at = if ($i.at -is [datetime]) { Format-UtcTime $i.at } else { "$($i.at)" }
                $by[[int]$i.no] = $o
            }
        }
        'STOPPED' { $r.Reason = "$($e.reason)" }
        'INTENT Check' { }
        default { return "entry $($e.n) of the journal goes on with a deletion after its messages were restored" }
    }
    # The last outcome is written: nothing was cut off
    if ($e.type -ceq 'RESULT' -and $r.Reason -ceq 'the program ended while it restored') {
        $c = Get-RestoreCount -Control (New-RestoreControl -Chosen $r.Chosen -Outcome $by)
        if (-not ($c.notStarted + $c.unknown + $c.notRead)) { $r.Reason = '' }
    }
}

# --- What the window says ----------------------------------------------------

function Get-HeldCount {
    # Messages that a plan has held back. Counts: those of the plan
    [CmdletBinding()]
    param($Counts)
    [int]$Counts.heldBack + [int]$Counts.calendarHeld
}

function Get-RestoreState {
    <#
    .SYNOPSIS
        State of a restore with the texts of docs/design.md, section 3: State, Text, Level, CanStop,
        CanCheck, CanContinue with ContinueText, CanChoose. Never green: the messages are in the
        mailboxes again.
    .PARAMETER Count
        Get-RestoreCount.
    .PARAMETER Phase
        Restoring, Looking (Check unknown) or Ended.
    .PARAMETER Deleted
        Get-DeleteCount of the deletion before it: what it has left in the mailboxes keeps the incident open.
    .PARAMETER Held
        How many messages the plan has held back (Get-HeldCount). Verify: the numbers of the last check
        after the deletion, nothing when there was none. Erased: Get-EraseCount, when something was
        chosen to be erased before.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [Parameter(Mandatory)]$Deleted, [Parameter(Mandatory)][int]$Held, [Parameter(Mandatory)][AllowNull()]$Verify, [ValidateSet('Restoring', 'Looking', 'Ended')][string]$Phase = 'Ended', [switch]$Stopping, $Erased, [string]$Damage)
    $r = [PSCustomObject]@{ State = ''; Text = ''; Level = 'Warning'; CanStop = $false; CanCheck = $false; CanContinue = $false; ContinueText = 'Continue'; CanChoose = $false }
    $c = $Count
    if ($Phase -ne 'Ended') {
        $r.State = 'Restoring'; $r.Level = 'Working'; $r.CanStop = -not $Stopping
        $r.Text = if ($Phase -eq 'Looking') { "Looking for $(Format-Count ($c.unknown + $c.notRead) message) in the mailboxes" } else { "$(if ($Stopping) { 'Stopping after the batch at hand. ' })Restored $($c.ok) of $($c.total)" }
        return $r
    }
    if ($Damage) { $r.State = 'Not known'; $r.Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged'; return $r }
    $r.CanCheck = $c.unknown + $c.notRead -gt 0
    $r.CanContinue = $c.failed + $c.notStarted -gt 0 -and $c.unlooked -eq 0
    $r.CanChoose = -not $c.unlooked
    $there = if ($c.there) { ", $($c.there) $(if ($c.there -eq 1) { 'was' } else { 'were' }) there already" }
    if ($c.notStarted -or $c.unknown -or $c.notRead) {
        $r.State = 'Restore interrupted'
        $r.Text = "Restore interrupted: $($c.ok) restored$there, $($c.notStarted) not started, $($c.unknown) unknown$(if ($c.notRead) { ", $($c.notRead) not read again" })$(if ($c.failed + $c.gone) { ", $($c.failed + $c.gone) not restored" })"
        return $r
    }
    if ($c.failed -or $c.gone -or $c.odd) {
        $not = $c.failed + $c.gone
        $r.State = 'Partly restored'; $r.ContinueText = 'Retry failed'
        $r.Text = "Partly restored: $($c.ok) of $($c.total)$there$(if ($not) { ", $not $(if ($not -eq 1) { 'was' } else { 'were' }) not brought back" })$(if ($c.odd) { ", $($c.odd) $(if ($c.odd -eq 1) { 'is' } else { 'are' }) not where or not as often as expected" })"
        return $r
    }
    $r.State = 'Restored'; $r.Level = ''; $r.Text = "Restored: $($c.ok) of $($c.total)$there"
    $v = $Verify
    $never = $Deleted.failed + $Deleted.notStarted + $Deleted.noCopy + $Deleted.gone
    # The operator took the whole deletion back: what the check had found does not matter any more
    $all = -not $never -and -not $Deleted.unknown -and $c.ok + $c.there -ge $Deleted.ok
    if (-not $all) {
        $never += $Held
        $open = @(
            if ($never) { "$(Format-Count $never message) $(if ($never -eq 1) { 'was' } else { 'were' }) not deleted by this program" }
            if ($Deleted.unknown) { "It is not known whether $(Format-Count $Deleted.unknown message) of the plan $(if ($Deleted.unknown -eq 1) { 'was' } else { 'were' }) deleted" }
            if (-not $v) { 'The mailboxes were not checked after the deletion' }
            if ($v.left) { "The last check found $(Format-Count $v.left message) left" }
            if ($v.notRead) { "$(Format-Count $v.notRead mailbox) could not be checked" }
            if ($v.doubt) { 'The list of the mailboxes may not be complete' }
        )
        if ($open) { $r.State = 'Restored, still open'; $r.Level = 'Warning'; $r.Text += ". $($open -join '. ')" }
    }
    $dark = $Erased.unknown + $Erased.notRead
    if ($dark) { $r.Text += ". It is not known whether $(Format-Count $dark 'other message') $(if ($dark -eq 1) { 'was' } else { 'were' }) erased" }
    if ($Erased.total) { $r.Text += ". $(Format-Count $Erased.sure message) erased for good$(Get-EraseTail -Count $Erased)$(if ($Erased.notStarted) { ", $($Erased.notStarted) not started to be erased" })" }
    if ($dark -or $Erased.back -or $Erased.gone -or $Erased.seen -or $Erased.twin -or $Erased.failed -or $Erased.notStarted) { $r.State = 'Restored, still open'; $r.Level = 'Warning' }
    if ($v.similar) { $r.Text += ". $(Format-Count $v.similar message) with a similar MessageId $(if ($v.similar -eq 1) { 'was' } else { 'were' }) not touched" }
    if ($v.notSought) { $r.Text += ". $(Format-Count $v.notSought 'deleted message') could not be looked for in other mailboxes" }
    $r
}

function Get-RestoreDetail {
    <#
    .SYNOPSIS
        The lines below the state: what came back and where to, what did not and why, and where the
        copies are.
    .PARAMETER Deleted
        Get-DeleteCount of the deletion before it. Stay: deleted messages that were not chosen. Held, Verify:
        as in Get-RestoreState. Erased: Get-EraseCount. Off: the plan was changed, and no step can be pressed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [Parameter(Mandatory)]$Deleted, [Parameter(Mandatory)][int]$Held, [Parameter(Mandatory)][AllowNull()]$Verify, $Erased, [switch]$Off, [Parameter(Mandatory)][int]$Stay, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][string]$Folder)
    $c = $Count; $d = $Deleted
    $many = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    if ($c.ok) { "$(Format-Count $c.ok message) $(& $many $c.ok 'is' 'are') in the mailboxes again: users see $(& $many $c.ok 'it' 'them') and can open $(& $many $c.ok 'it' 'them')" }
    if ($c.inbox) { "$(Format-Count $c.inbox message) went to the Inbox: the folder $(& $many $c.inbox 'it was' 'they were') deleted from is gone" }
    if ($c.found) { "$(Format-Count $c.found message) $(& $many $c.found 'was' 'were') found in $(& $many $c.found 'its folder' 'their folders'): the server did not confirm the move" }
    if ($c.there) { "$(Format-Count $c.there message) $(& $many $c.there 'was' 'were') there already and $(& $many $c.there 'was' 'were') not moved" }
    if ($c.gone) { "$(Format-Count $c.gone message) $(& $many $c.gone 'is' 'are') not in Recoverable Items any more, the reason is in the list. This program does not put copies into mailboxes: an administrator can bring $(& $many $c.gone 'it' 'them') back from the quarantine" }
    if ($c.failed) { "$(Format-Count $c.failed message) $(& $many $c.failed 'was' 'were') not moved, the reason is in the list" }
    if ($c.notRead) { "$(Format-Count $c.notRead message) $(& $many $c.notRead 'was' 'were') moved and not read again yet$(if (-not $Off) { ': press Check unknown' })" }
    if ($c.unknown) { "What became of $(Format-Count $c.unknown message) is not known$(if (-not $Off) { ': press Check unknown' })" }
    if ($Erased.sure) { "$(Format-Count $Erased.sure message) $(& $many $Erased.sure 'was' 'were') erased for good and cannot be restored: $(& $many $Erased.sure 'its copy is' 'their copies are') in the quarantine" }
    if ($Erased) { Get-EraseFate -Count $Erased -Off:$Off }
    if ($Stay) { "$(Format-Count $Stay 'deleted message') $(& $many $Stay 'was' 'were') not chosen to be restored and $(& $many $Stay 'stays' 'stay') deleted" }
    $open = $d.failed + $d.notStarted + $d.noCopy + $d.gone + $Held
    if ($open) { "$(Format-Count $open message) $(& $many $open 'was' 'were') not deleted by this program$(if ($d.gone -or $Held) { ": $(@(if ($d.gone) { "$($d.gone) moved or deleted by others" }; if ($Held) { "$Held held back by the plan" }) -join ', ')" })" }
    if ($Verify.left) { "The last check, before the restore, found $(Format-Count $Verify.left message) left in the mailboxes" }
    if ($d.unknown) { "Whether $(Format-Count $d.unknown message) of the plan $(& $many $d.unknown 'was' 'were') deleted is not known" }
    'This plan deletes nothing any more. To delete again press New search'
    "The copies are in $Quarantine, folder $Folder"
}

function Get-RestoreRow {
    # Rows of the table of a restore, those to look at first. Rows and Total
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Most = 1000)
    $words = @{ 'OK' = 'restored'; 'FAILED' = 'not restored'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not there any more'; 'NOT STARTED' = 'not started' }
    $by = Get-CopyOutcome -Control $Control
    $first = New-Object System.Collections.ArrayList; $rest = New-Object System.Collections.ArrayList
    foreach ($i in $Control.Rows) {
        $no = [int]$i.no
        if (-not $Control.Chosen.ContainsKey($no)) { continue }
        $o = $by[$no]
        if ($o -and ($o.outcome -cin $script:CopyOdd -or $o.code)) { $null = $first.Add($i) } else { $null = $rest.Add($i) }
    }
    $pick = @(@($first) + @($rest) | Select-Object -First $Most)
    $rows = foreach ($i in $pick) {
        $no = [int]$i.no
        $o = $by[$no]
        $what = if ($o) { $o.outcome } else { 'NOT STARTED' }
        $there = $o.code -ceq $script:RestoreThere
        [PSCustomObject]@{
            RowKey = "$no"; No = $no; Mailbox = "$($i.mailbox)"; From = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Outcome = $(if ($there) { 'already there' } elseif ($what -ceq 'OK' -and $o.code -ceq $script:RestoreNotRead) { 'moved, not read again' } elseif ($what -ceq 'OK' -and $o.code -ceq $script:RestoreFound) { 'found in its folder' } else { $words[$what] })
            Folder = $(if ($what -ceq 'OK') { "$($o.folder)$(if ($o.inbox) { ', its folder is gone' })" } else { '' }); Reason = "$($o.reason)"; Code = "$($o.code)"
            RowLevel = $(switch -CaseSensitive ($what) { 'FAILED' { 'Error' } 'NOT STARTED' { '' } 'OK' { if ($o.inbox -or ($o.code -and $o.code -cne $script:RestoreFound)) { 'Warning' } else { '' } } default { if ($there) { '' } else { 'Warning' } } })
        }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $first.Count + $rest.Count }
}

function Get-RestoreNumber {
    # Rows of the table beside the restore: Name, Value and RowLevel
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [Parameter(Mandatory)]$Deleted, [Parameter(Mandatory)][int]$Stay, [Parameter(Mandatory)]$Fact, [Parameter(Mandatory)][string]$Sha256, $Erased)
    $c = $Count
    $row = { param($Name, $Value, $Level) [PSCustomObject]@{ RowKey = $Name; Name = $Name; Value = "$Value"; RowLevel = "$Level" } }
    $warn = { param($n) if ($n) { 'Warning' } else { '' } }
    & $row 'Deleted by this incident' ($Deleted.ok - $Deleted.onlyFound)
    if ($Deleted.onlyFound) { & $row 'In Recoverable Items, not confirmed' $Deleted.onlyFound }
    & $row 'Chosen to be restored' $c.total
    & $row 'Restored' $c.ok
    & $row 'Of them to the Inbox' $c.inbox (& $warn $c.inbox)
    & $row 'There already, not moved' $c.there
    & $row 'Not restored' $c.failed (& $warn $c.failed)
    & $row 'Purged or gone' $c.gone (& $warn $c.gone)
    & $row 'Not known' $c.unknown (& $warn $c.unknown)
    & $row 'Moved, not read again' $c.notRead (& $warn $c.notRead)
    & $row 'Not started' $c.notStarted (& $warn $c.notStarted)
    & $row 'Not chosen, stay deleted' $Stay
    if ($Erased) {
        $not = $Erased.total - $Erased.sure
        & $row 'Erased for good' $Erased.sure
        if ($not) { & $row 'Chosen to be erased, not proven' $not 'Warning' }
    }
    & $row 'Quarantine' $Fact.quarantine
    & $row 'Folder of the copies' (Get-CopyFolderName -Incident $Fact.incident -Plan $Fact.plan -Sha256 $Sha256)
}

function ConvertTo-RestoreExport {
    # Rows of a file: every message of the plan with its copy, its deletion and its restore
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Copy, [Parameter(Mandatory)][hashtable]$Restored, [Parameter(Mandatory)][hashtable]$Chosen, [string]$State)
    foreach ($row in ConvertTo-DeleteExport -PlanPath $PlanPath -Sha256 $Sha256 -Outcome $Outcome -Copy $Copy -State $State) {
        $no = [int]$row.No
        $o = $Restored[$no]
        $row | Add-Member -NotePropertyMembers ([ordered]@{ Restored = $(if (-not $Chosen.ContainsKey($no)) { 'NOT CHOSEN' } elseif ($o.code -ceq $script:RestoreThere) { 'ALREADY THERE' } elseif ($o) { $o.outcome } else { 'NOT STARTED' }); RestoredTo = $(if ("$($o.outcome)" -ceq 'OK') { $o.folder } else { '' }); RestoredReason = "$($o.reason)"; RestoredCode = "$($o.code)" })
        $row
    }
}
