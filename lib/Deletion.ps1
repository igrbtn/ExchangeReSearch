#Requires -Version 5.1
<#
.SYNOPSIS
    Delete the messages of a plan that have a proven copy, and say of each what became of it.
.DESCRIPTION
    docs/design.md, sections 4, 5, 7 and 8. A message goes into Recoverable Items only when all of
    this is so at that moment: it is in the confirmed plan, its copy was read from the quarantine
    again and is the same, and the message itself is still the one that was copied, at its place.
    Whatever is not so is left where it is, with its reason.
    One mailbox after the other, in batches. What is going to be deleted stands in the journal
    before it is sent, the outcome after it. A request is sent once. When its answer is lost, its
    messages are UNKNOWN and nothing more is begun: only Check unknown finds out.
#>

# A batch is sent when the copy that was proven first in it is that old. So between the proof of a
# copy and the deletion are this many seconds and the time to read one more message
$script:DeleteFlushSec = 30
# A server that has become slow: such a proof does not count any more
$script:DeleteStaleSec = 120
# A first deletion does not begin on an older search
$script:DeleteOldDays = 7
# Folders of Recoverable Items that have versions of messages that are still in use
$script:NotDeletedPlace = '\A\\(Versions|Calendar Logging|Audits)(\\|\z)'

# --- Outcomes ----------------------------------------------------------------

function New-DeleteOutcome {
    <#
    .SYNOPSIS
        What became of one message of the plan. at: when a message without a known outcome was looked
        for the first time. intent: the journal of this incident says that it was going to be deleted.
    .DESCRIPTION
        bad, extra and proof are of the copies: the numbers of both are kept by the same functions.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Outcome = 'NOT STARTED', [string]$Code, [string]$Reason, $Former)
    [PSCustomObject][ordered]@{ no = $No; outcome = $Outcome; code = $Code; reason = $Reason; at = ''; intent = $Former.intent -eq $true; bad = @(); extra = @(); proof = '' }
}

function New-DeleteControl {
    <#
    .SYNOPSIS
        What the job shares with the window (New-CopyControl), for the messages with a proven copy.
    .PARAMETER Copy
        Outcomes of the copies by number. Those without a proven one are in Without and are not counted.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Messages, [Parameter(Mandatory)][hashtable]$Copy, [hashtable]$Outcome = @{})
    $without = @{}
    for ($n = 1; $n -le $Messages; $n++) { if ("$($Copy[$n].outcome)" -cne 'OK') { $without[$n] = $true } }
    $c = New-CopyControl -Total ($Messages - $without.Count) -Outcome $Outcome
    $c.Without = $without
    $c.EventLog = ''
    $c
}

function Get-DeleteUnlooked {
    # Messages without a known outcome that nobody has looked for yet
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    if (-not $Control.Unknown) { return 0 }
    $n = 0
    foreach ($o in (Get-CopyOutcome -Control $Control).Values) { if ($o.outcome -ceq 'UNKNOWN' -and -not $o.at) { $n++ } }
    $n
}

function Save-DeleteOutcome {
    # The outcomes of an entry INTENT: on the disk first, then for the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][int]$Entry, [Parameter(Mandatory)][ValidateSet('Delete', 'Check')][string]$Action, [Parameter(Mandatory)][array]$Outcome)
    $lines = @(foreach ($o in $Outcome) { [ordered]@{ no = $o.no; outcome = $o.outcome; code = $o.code; reason = $o.reason; at = $o.at } })
    try { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $Entry; action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; items = $lines } }
    catch {
        if ($Action -ceq 'Delete') {
            # The next start will not know them either
            foreach ($o in $Outcome) { $o.outcome = 'UNKNOWN'; $o.code = 'NotWritten'; $o.reason = "its outcome is not in the journal: $_"; Set-CopyOutcome -Control $Run.Control -Outcome $o }
        }
        throw
    }
    foreach ($o in $Outcome) { Set-CopyOutcome -Control $Run.Control -Outcome $o }
}

function Add-DeleteIntent {
    # What is going to be deleted, or only looked at. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][int[]]$No, [Parameter(Mandatory)][ValidateSet('Delete', 'Check')][string]$Action)
    $Run.Batch++
    Add-IncidentEntry -Incident $Run.Incident -Type INTENT -With @{ action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; mailbox = $Mailbox; items = @($No) }
}

function Save-DeleteLeft {
    # Messages that are not deleted now, each with its reason
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Outcome)
    if ($Outcome.Count -eq 0) { return }
    Save-DeleteOutcome -Run $Run -Entry (Add-DeleteIntent -Run $Run -Mailbox $Mailbox -No @($Outcome | ForEach-Object { $_.no }) -Action Check) -Action Check -Outcome $Outcome
}

# --- Is it still so ----------------------------------------------------------

function Test-DeleteCopy {
    <#
    .SYNOPSIS
        Read the copy of a message from the quarantine again. Returns nothing when it is proven by all
        rules of the copy, else the outcome with which its message stays where it is.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Item)
    $no = [int]$Item.no
    $c = $Run.Copies[$no]
    $say = { param($Outcome, $Code, $Reason) New-DeleteOutcome -No $no -Outcome $Outcome -Code $Code -Reason $Reason -Former $Run.Control.Outcome[$no] }
    if ("$($c.outcome)" -cne 'OK' -or -not $c.copyId -or -not $c.sha256) { return & $say 'FAILED' 'NoCopy' 'it has no proven copy, so it was not deleted' }
    if ("$($c.searchKey)" -cne "$($Item.searchKey)" -or $c.copyId -ceq "$($Item.itemId)") { return & $say 'FAILED' 'OtherCopy' 'the copy in the list is not one of this message, so it was not deleted' }
    $folder = $Run.Folder.Entry[$no]
    if (-not $folder) { return & $say 'FAILED' 'CopyGone' 'the folder of its copy is not in the quarantine any more, so it was not deleted' }
    try { $copy = Read-EwsProof -Connection (Get-CopyConnection -Connection $Run.Connection -Bytes (2 * [long]$c.length)) -Mailbox $Run.Quarantine -ItemId $c.copyId }
    catch {
        $f = Get-EwsFailure $_
        if ($f.Code -ceq 'ErrorItemNotFound') { return & $say 'FAILED' 'CopyGone' 'its copy is not in the quarantine any more, so it was not deleted' }
        if ($f.Kind -in $script:SilentKinds) {
            $all = Test-QuarantineSilent -Run $Run
            if ($all) { $Run.Control.Lost = "the quarantine did not answer: $all" }
            return & $say 'NOT STARTED' $f.Kind "its copy could not be read, so it was not deleted: $($f.Text)"
        }
        return & $say 'FAILED' $(if ($f.Code) { $f.Code } else { $f.Kind }) "its copy could not be read, so it was not deleted: $($f.Text)"
    }
    Clear-CopyMemory -Bytes $copy.Length
    $source = [PSCustomObject]@{ MessageId = $c.messageId; SearchKey = $c.searchKey; Length = $c.length; Sha256 = $c.sha256; Class = $c.class; Named = $c.named }
    $wrong = @(if ($copy.FolderId -cne $folder.Id) { 'it does not lie in the folder of its message' }; Compare-EwsProof -Source $source -Copy $copy).Where({ $_ }) -join ', '
    if ($wrong) { & $say 'FAILED' 'CopyChanged' "its copy in the quarantine is not good any more, so it was not deleted: $wrong" }
}

function Read-PlannedItem {
    # What the server says of these messages now, without their content: by number Code, Text, and of one
    # that is there ChangeKey, FolderId, Class, MessageId and SearchKey
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $all = @{}
    for ($k = 0; $k -lt $Item.Count; $k += $script:EwsMostDeletes) {
        $some = @($Item[$k..([math]::Min($k + $script:EwsMostDeletes, $Item.Count) - 1)])
        $request = New-EwsRequest -Name 'GetItem' -Mailbox $Mailbox
        $shape = Add-EwsNode $request.Operation 'm:ItemShape'
        $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
        $more = Add-EwsNode $shape 't:AdditionalProperties'
        foreach ($f in $script:EwsItemFields) { $null = Add-EwsNode $more 't:FieldURI' @{ FieldURI = $f } }
        $null = Add-EwsNode $more 't:ExtendedFieldURI' @{ PropertyTag = '0x300B'; PropertyType = 'Binary' }
        $ids = Add-EwsNode $request.Operation 'm:ItemIds'
        foreach ($i in $some) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $i.itemId } }
        $answers = @(Get-EwsNode (Invoke-EwsRequest -Connection $Run.Connection -Request $request -Mailbox $Mailbox) '//m:ResponseMessages/*')
        if ($answers.Count -ne $some.Count) { throw (New-EwsFailure -Kind Partial -Text "The server answered for $($answers.Count) of $($some.Count) messages") }
        for ($n = 0; $n -lt $some.Count; $n++) {
            $a = $answers[$n]
            $r = [PSCustomObject]@{ Code = (Get-EwsText $a './m:ResponseCode'); Text = (Get-EwsText $a './m:MessageText'); ChangeKey = ''; FolderId = ''; Class = ''; MessageId = ''; SearchKey = '' }
            $all[[int]$some[$n].no] = $r
            if ($r.Code -cne 'NoError') { continue }
            $id = @(Get-EwsNode $a './m:Items/*/t:ItemId')
            if ($id.Count -ne 1 -or $id[0].GetAttribute('Id') -cne "$($some[$n].itemId)") { $r.Code = 'OtherMessage'; $r.Text = 'the server answered with another message'; continue }
            $folder = @(Get-EwsNode $a './m:Items/*/t:ParentFolderId')
            $r.ChangeKey = $id[0].GetAttribute('ChangeKey'); $r.FolderId = $(if ($folder) { $folder[0].GetAttribute('Id') } else { '' })
            $r.Class = Get-EwsText $a './m:Items/*/t:ItemClass'; $r.MessageId = Get-EwsText $a './m:Items/*/t:InternetMessageId'; $r.SearchKey = Get-EwsText $a './m:Items/*/t:ExtendedProperty/t:Value'
        }
    }
    $all
}

function Read-BinFolder {
    # Ids of the folders of Recoverable Items, of the mailbox or of its archive
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [switch]$Archive)
    $list = @(Read-EwsList -Connection $Run.Connection -Ask @{ Name = 'FindFolder'; Mailbox = $Mailbox } -Parent $(if ($Archive) { 'archiverecoverableitemsroot' } else { 'recoverableitemsroot' }))[0]
    if ($list.Error) { throw (New-EwsFailure -Kind $list.Kind -Text "The folders of Recoverable Items cannot be read: $($list.Error)") }
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($id in $list.Nodes.Keys) { $null = $ids.Add($id) }
    Write-Output -InputObject $ids -NoEnumerate
}

function Test-DeleteSource {
    <#
    .SYNOPSIS
        The last look at the messages of a batch in their mailbox: is each still the one that was copied,
        at its place. Returns by number the outcome of those that are not.
    .DESCRIPTION
        The content is read again and compared when the message was touched since its copy was made. A
        mark as read is such a touch, and does not change the content.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item, [Parameter(Mandatory)][hashtable]$Bin)
    $wrong = @{}
    $now = Read-PlannedItem -Run $Run -Mailbox $Mailbox -Item $Item
    foreach ($i in $Item) {
        $no = [int]$i.no
        $n = $now[$no]
        $c = $Run.Copies[$no]
        $say = { param($Outcome, $Code, $Reason) $wrong[$no] = New-DeleteOutcome -No $no -Outcome $Outcome -Code $Code -Reason $Reason -Former $Run.Control.Outcome[$no] }
        if ($n.Code -ceq 'ErrorItemNotFound') { & $say 'MOVED OR GONE' $n.Code 'it is not at its place any more: moved or deleted since it was copied'; continue }
        if ($n.Code -cne 'NoError') { & $say 'FAILED' $n.Code "it could not be read again, so it was not deleted: $($n.Code): $($n.Text)"; continue }
        if (-not $n.FolderId -or $n.FolderId -cne "$($i.folderId)") { & $say 'MOVED OR GONE' 'Moved' 'it lies in another folder than in the plan'; continue }
        if ($Bin[[bool]$i.archive].Contains($n.FolderId)) { & $say 'MOVED OR GONE' 'InRecoverable' 'its folder is in Recoverable Items now'; continue }
        if ($n.MessageId -cne "$($c.messageId)" -or -not $n.SearchKey -or $n.SearchKey -cne "$($c.searchKey)" -or $n.Class -cne "$($c.class)") { & $say 'FAILED' 'OtherMessage' 'under its id there is another message than the one that was copied, so it was not deleted'; continue }
        if ($c.changeKey -and $n.ChangeKey -ceq "$($c.changeKey)") { continue }
        $full = Read-EwsProof -Connection (Get-CopyConnection -Connection $Run.Connection -Bytes (2 * [long]$c.length)) -Mailbox $Mailbox -ItemId $i.itemId
        Clear-CopyMemory -Bytes $full.Length
        if ($full.Sha256 -cne "$($c.sha256)" -or [long]$full.Length -ne [long]$c.length -or $full.MessageId -cne "$($c.messageId)" -or $full.SearchKey -cne "$($c.searchKey)" -or $full.FolderId -cne "$($i.folderId)") { & $say 'FAILED' 'Changed' 'it was changed after it was copied: its content is not that of its copy, so it was not deleted. Search again for a new plan and a new copy' }
    }
    $wrong
}

# --- Where is it now ---------------------------------------------------------

function Find-PlannedItem {
    <#
    .SYNOPSIS
        Where messages of the plan are now, by number: Place (There, Recoverable, Elsewhere, Nowhere or
        Unread), Text and Kind of what could not be read. Reads only.
    .DESCRIPTION
        A deleted message has another ItemId, so it is looked for in all folders of the mailbox by its
        MessageId and SearchKey, a calendar entry by the key of its meeting. Several messages of a
        mailbox can have both the same: then each one in Recoverable Items stands for one of them.
        Recoverable means in Recoverable Items and in no folder.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $r = @{}
    $put = { param($No, $Place, $Text, $Kind) $r[[int]$No] = [PSCustomObject]@{ Place = $Place; Text = "$Text"; Kind = "$Kind" } }
    try { $now = Read-PlannedItem -Run $Run -Mailbox $Mailbox -Item $Item }
    catch { $f = Get-EwsFailure $_; foreach ($i in $Item) { & $put $i.no 'Unread' $f.Text $f.Kind }; return $r }
    $lost = @(foreach ($i in $Item) {
        $n = $now[[int]$i.no]
        if ($n.Code -ceq 'NoError') { & $put $i.no 'There' }
        elseif ($n.Code -cne 'ErrorItemNotFound') { & $put $i.no 'Unread' "$($n.Code): $($n.Text)" (Get-EwsCodeKind $n.Code) }
        elseif (-not "$($i.messageId)".Trim() -and ("$($i.type)" -cne 'Meeting' -or -not $i.meetingKey)) { & $put $i.no 'Unread' 'it is not at its place, and without a MessageId it cannot be looked for' }
        else { $i }
    })
    if (-not $lost) { return $r }
    $of = $Run.Mailboxes[$Mailbox]
    # As the header stands there; the SearchKey decides, so its beginning is enough
    $ids = @($lost | ForEach-Object { $t = "$($_.messageId)".Trim(); $t.Substring(0, [math]::Min(200, $t.Length)) } | Where-Object { $_ } | Select-Object -Unique)
    $keys = @($lost | Where-Object { "$($_.type)" -ceq 'Meeting' } | ForEach-Object { "$($_.meetingKey)" } | Where-Object { $_ } | Select-Object -Unique)
    $found = Search-EwsMailbox -Connection $Run.Connection -Address $Mailbox -HasArchive ("$($of.archive)" -cne 'no') -Condition @{ MessageId = ''; Sender = ''; Subject = ''; From = $null; Before = $null; HasAttachment = $null; MeetingKey = $keys; AnyId = $ids }
    if ($found.State -ne 'Checked') { foreach ($i in $lost) { & $put $i.no 'Unread' $found.Reason $found.Kind }; return $r }
    $planned = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($i in $of.Items) { $null = $planned.Add("$($i.itemId)") }
    $asked = @{}
    foreach ($i in $Item) { $asked[[int]$i.no] = $true }
    $groups = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::Ordinal)
    foreach ($i in $lost) { $key = "$($i.searchKey)`n$($i.messageId)"; if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.ArrayList }; $null = $groups[$key].Add($i) }
    foreach ($key in $groups.Keys) {
        $one = $groups[$key][0]
        $same = @($found.Found | Where-Object { $_.SearchKey -and $_.SearchKey -ceq "$($one.searchKey)" -and ($_.MessageId -ceq "$($one.messageId)" -or ($_.Cut -and "$($one.messageId)".StartsWith($_.MessageId.TrimEnd(), [System.StringComparison]::Ordinal))) })
        $live = @($same | Where-Object { -not $_.InRecoverable -and -not $planned.Contains($_.ItemId) })
        if ($live) { foreach ($i in $groups[$key]) { & $put $i.no 'Elsewhere' "it lies in $($live[0].FolderPath)" }; continue }
        # What lay there when the plan was made was deleted by somebody else
        $gone = @($same | Where-Object { $_.InRecoverable -and -not $of.Before.ContainsKey($_.ItemId) -and $_.FolderPath -notmatch $script:NotDeletedPlace }).Count
        # Those that are known to be deleted already have taken theirs
        foreach ($i in $of.Items) { if (-not $asked[[int]$i.no] -and "$($i.searchKey)`n$($i.messageId)" -ceq $key -and $Run.Control.Outcome[[int]$i.no].outcome -ceq 'OK') { $gone-- } }
        foreach ($i in $groups[$key]) { if ($gone-- -gt 0) { & $put $i.no 'Recoverable' } else { & $put $i.no 'Nowhere' } }
    }
    $r
}

function Get-PlaceOutcome {
    # The outcome of a message by the place it was found at. Deleted by this program is only what it was going to delete
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [Parameter(Mandatory)]$Place, $Former)
    switch ($Place.Place) {
        'Recoverable' {
            if ($Former.intent -eq $true) { New-DeleteOutcome -No $No -Outcome OK -Reason 'found in Recoverable Items and in no folder' -Former $Former }
            else { New-DeleteOutcome -No $No -Outcome 'MOVED OR GONE' -Code 'InRecoverable' -Reason 'somebody else has deleted it: it is in Recoverable Items' -Former $Former }
        }
        'Elsewhere' { New-DeleteOutcome -No $No -Outcome 'MOVED OR GONE' -Code 'Moved' -Reason "it is not at its place any more: $($Place.Text)" -Former $Former }
        'Nowhere' { New-DeleteOutcome -No $No -Outcome 'MOVED OR GONE' -Code 'Nowhere' -Reason 'it is in no folder of the mailbox and not in Recoverable Items' -Former $Former }
    }
}

function Resolve-UnknownDeletion {
    <#
    .SYNOPSIS
        Check unknown for the messages of one mailbox. Reads only. A message that is still at its place
        is NOT STARTED only at the second look, five minutes after the first: a server may carry out a
        lost request late. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $entry = Add-DeleteIntent -Run $Run -Mailbox $Mailbox -No @($Item | ForEach-Object { [int]$_.no }) -Action Check
    $where = Find-PlannedItem -Run $Run -Mailbox $Mailbox -Item $Item
    $silent = ''
    $now = [datetime]::UtcNow
    $all = foreach ($i in $Item) {
        $no = [int]$i.no
        $former = $Run.Control.Outcome[$no]
        $p = $where[$no]
        if ($p.Place -eq 'Unread') {
            $new = $former.PSObject.Copy()
            $new.reason = "the mailbox could not be looked into: $($p.Text)"
            if ($p.Kind -in $script:SilentKinds) { $silent = $p.Text }
            $new; continue
        }
        if ($p.Place -ne 'There') { Get-PlaceOutcome -No $no -Place $p -Former $former; continue }
        $first = ConvertTo-UtcTime $former.at
        if ($first -and ($now - $first).TotalSeconds -ge $script:CopyAgainSec) { New-DeleteOutcome -No $no -Code 'StillThere' -Reason 'looked for twice, it was not deleted' -Former $former; continue }
        $new = $former.PSObject.Copy()
        if (-not $first) { $first = $now; $new.at = Format-UtcTime $now }
        $new.code = 'StillThere'
        $new.reason = "it is still at its place. The server may still be working on it: check again after $($first.AddSeconds($script:CopyAgainSec).ToLocalTime().ToString('HH:mm:ss', [cultureinfo]::InvariantCulture))"
        $new
    }
    Save-DeleteOutcome -Run $Run -Entry $entry -Action Check -Outcome @($all)
    $silent
}

# --- The deletion ------------------------------------------------------------

function Send-Deletion {
    # Ask the server once to move these messages to Recoverable Items. Returns the codes in the order of its answer
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $with = @{}
    foreach ($key in $script:EwsDeleteForm.Keys) { $with[$key] = $script:EwsDeleteForm[$key] }
    $request = New-EwsRequest -Name 'DeleteItem' -With $with -Mailbox $Mailbox
    $ids = Add-EwsNode $request.Operation 'm:ItemIds'
    foreach ($i in $Item) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $i.itemId } }
    foreach ($a in Get-EwsNode (Invoke-EwsRequest -Connection $Run.Connection -Request $request -Mailbox $Mailbox) '//m:ResponseMessages/*') {
        $code = Get-EwsText $a './m:ResponseCode'
        # Without a code it says nothing
        if (-not $code -or ($code -ceq 'NoError') -ne ($a.GetAttribute('ResponseClass') -ceq 'Success')) { $code = 'ErrorInternalServerError' }
        [PSCustomObject]@{ Code = $code; Text = "${code}: $(Get-EwsText $a './m:MessageText')" }
    }
}

function Remove-Batch {
    <#
    .SYNOPSIS
        One batch whose copies were proven a moment ago: the last look at the messages, the entry in the
        journal, the deletion, the outcome of each. Returns why the server is silent, or nothing.
    .PARAMETER Ready
        Item and At, when its copy was proven.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Ready, [Parameter(Mandatory)][hashtable]$Bin)
    $c = $Run.Control
    $items = @($Ready | ForEach-Object { $_.Item })
    $outcome = { param($Item, $Outcome, $Code, $Reason) New-DeleteOutcome -No $Item.no -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$Item.no] }
    try { $wrong = Test-DeleteSource -Run $Run -Mailbox $Mailbox -Item $items -Bin $Bin }
    catch {
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($i in $items) { & $outcome $i $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "it could not be read again, so it was not deleted: $($f.Text)" })
        return $(if ($quiet) { $f.Text })
    }
    # A lost request of an earlier run may have been carried out late
    $late = @($items | Where-Object { $wrong[[int]$_.no].outcome -ceq 'MOVED OR GONE' -and $c.Outcome[[int]$_.no].intent -eq $true })
    if ($late) {
        $where = Find-PlannedItem -Run $Run -Mailbox $Mailbox -Item $late
        foreach ($i in $late) { $at = $where[[int]$i.no]; $wrong[[int]$i.no] = if ($at.Place -in 'There', 'Unread') { & $outcome $i 'UNKNOWN' 'NotFound' "it was not at its place, and where it is could not be read: $($at.Text)" } else { Get-PlaceOutcome -No $i.no -Place $at -Former $c.Outcome[[int]$i.no] } }
    }
    $now = [datetime]::UtcNow
    foreach ($x in $Ready) { if (-not $wrong[[int]$x.Item.no] -and ($now - $x.At).TotalSeconds -gt $script:DeleteStaleSec) { $wrong[[int]$x.Item.no] = & $outcome $x.Item 'NOT STARTED' 'TooSlow' "its copy was proven more than $script:DeleteStaleSec s before it could be deleted. The server is slow: continue later" } }
    Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($i in $items) { if ($wrong[[int]$i.no]) { $wrong[[int]$i.no] } })
    $go = @($items | Where-Object { -not $wrong[[int]$_.no] })
    if (-not $go -or $c.Stop) { return }

    $entry = Add-DeleteIntent -Run $Run -Mailbox $Mailbox -No @($go | ForEach-Object { [int]$_.no }) -Action Delete
    $f = $null; $answers = @(); $lost = ''; $why = ''
    try { $answers = @(Send-Deletion -Run $Run -Mailbox $Mailbox -Item $go) } catch { $f = Get-EwsFailure $_ }
    $new = @()
    if ($f -and $f.Kind -ceq 'NotAllowed') {
        # The client has not sent it: something is wrong with the program or the plan, so no more of it
        $new = @(foreach ($i in $go) { & $outcome $i 'FAILED' $f.Kind $f.Text }); $lost = $f.Text
    }
    elseif ($f -and $f.Kind -cin 'Refused', 'NoMailbox') { $new = @(foreach ($i in $go) { & $outcome $i 'FAILED' $f.Code "the server refused: $($f.Text)" }) }
    elseif ($f -and ($f.Code -cnotmatch '^Error' -or $f.Code -cmatch 'Timeout|InternalServer')) { $why = "the answer to the deletion was lost: $($f.Text)" }
    elseif (-not $f -and $answers.Count -ne $go.Count) { $why = "the server answered for $($answers.Count) of $($go.Count) messages of a deletion" }
    elseif (-not $f -and @($answers | Where-Object { $_.Code -cne 'NoError' }).Count -eq 0) { $new = @(foreach ($i in $go) { & $outcome $i 'OK' '' '' }) }
    else {
        # An answer does not say which message it is about: with an error among them each one is looked for
        $first = if ($f) { [PSCustomObject]@{ Code = $f.Code; Text = $f.Text } } else { @($answers | Where-Object { $_.Code -cne 'NoError' })[0] }
        $where = Find-PlannedItem -Run $Run -Mailbox $Mailbox -Item $go
        $new = @(for ($n = 0; $n -lt $go.Count; $n++) {
            $i = $go[$n]
            $p = $where[[int]$i.no]
            $e = if (-not $f -and $answers[$n].Code -cne 'NoError') { $answers[$n] } else { $first }
            if ($p.Place -eq 'Unread') { & $outcome $i 'UNKNOWN' 'NotFound' "the server reported $($e.Code), and the mailbox could not be looked into: $($p.Text)"; $lost = "after an error in a deletion the mailbox $Mailbox could not be read" }
            elseif ($p.Place -eq 'There' -and $e.Code -cmatch 'Timeout|InternalServer') { $o = & $outcome $i 'UNKNOWN' $e.Code "it is still at its place, but the server may still be working on it: $($e.Text)"; $o.at = Format-UtcTime ([datetime]::UtcNow); $o }
            elseif ($p.Place -eq 'There') { & $outcome $i 'FAILED' $e.Code "the server did not delete it: $($e.Text)" }
            else { Get-PlaceOutcome -No $i.no -Place $p -Former ([PSCustomObject]@{ intent = $true }) }
        })
    }
    if ($why) { $new = @(foreach ($i in $go) { & $outcome $i 'UNKNOWN' $(if ($f) { $f.Kind } else { 'Partial' }) "whether it was deleted is not known: $why" }); $lost = $why }
    foreach ($o in $new) { $o.intent = $true }
    # Before the journal: whatever happens to that, nothing more is begun
    if ($lost) { $c.Lost = $lost }
    Save-DeleteOutcome -Run $Run -Entry $entry -Action Delete -Outcome $new
}

function Remove-MailboxItem {
    <#
    .SYNOPSIS
        Delete these messages of one mailbox in batches: prove copy after copy, and send what was
        proven before the first proof gets old. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $c = $Run.Control
    $bin = @{}
    try { foreach ($archive in @($Item | ForEach-Object { [bool]$_.archive } | Select-Object -Unique)) { $bin[$archive] = Read-BinFolder -Run $Run -Mailbox $Mailbox -Archive:$archive } }
    catch {
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($i in $Item) { New-DeleteOutcome -No $i.no -Outcome $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) -Code $(if ($f.Code) { $f.Code } else { $f.Kind }) -Reason "the mailbox could not be read, so it was not deleted: $($f.Text)" -Former $c.Outcome[[int]$i.no] })
        return $(if ($quiet) { $f.Text })
    }
    $ready = New-Object System.Collections.ArrayList
    $bytes = 0L
    foreach ($i in $Item) {
        $size = [math]::Max([long]$i.size, [long]$Run.Copies[[int]$i.no].length)
        if ($ready.Count -and ($ready.Count -ge $script:EwsMostDeletes -or $bytes + $size -gt $script:CopyUsualSize -or ([datetime]::UtcNow - $ready[0].At).TotalSeconds -ge $script:DeleteFlushSec)) {
            $silent = Remove-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) -Bin $bin
            $ready.Clear(); $bytes = 0L
            if ($silent) { return $silent }
        }
        # Nothing of a batch that is only being looked at is deleted after Stop
        if ($c.Stop -or $c.Lost) { return }
        $wrong = Test-DeleteCopy -Run $Run -Item $i
        if ($wrong) { Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @($wrong) } else { $null = $ready.Add(@{ Item = $i; At = [datetime]::UtcNow }); $bytes += $size }
    }
    if ($ready.Count -and -not $c.Stop -and -not $c.Lost) { Remove-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) -Bin $bin }
}

function Invoke-PlanDeletion {
    <#
    .SYNOPSIS
        Job: delete the messages of a plan that have a proven copy and are not deleted yet. The control
        has the outcomes, also when it throws.
    .PARAMETER With
        Incident (the open handle), Plan, Number (of the run), PlanPath, Sha256, Quarantine, Copies
        (outcomes of the copies by number) and Messages: the number the operator has typed.
    .PARAMETER Check
        Check unknown: look for the messages without a known outcome, delete none.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Control, [switch]$Check)
    $to = $Connection.Clone()
    $to.Quarantine = $With.Quarantine
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    if ("$($file.Fact.quarantine)" -ne $With.Quarantine) { throw "The plan names the quarantine $($file.Fact.quarantine), not $($With.Quarantine)" }
    $boxes = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $file.Rows) { if ($r.t -ceq 'mailbox') { $boxes["$($r.address)"] = @{ archive = "$($r.archive)"; Items = (New-Object System.Collections.ArrayList); Before = (New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)) } } }
    $total = 0; $open = 0
    $work = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $no = New-Object System.Collections.ArrayList
    foreach ($i in $file.Rows) {
        if ($i.t -ceq 'skipped' -and $boxes.Contains("$($i.mailbox)")) { $boxes["$($i.mailbox)"].Before["$($i.itemId)"] = $true }
        if ($i.t -cne 'item') { continue }
        $box = "$($i.mailbox)"
        if (-not $boxes.Contains($box)) { throw "The plan has a message in $box, and does not name that mailbox" }
        $null = $boxes[$box].Items.Add($i)
        if ("$($With.Copies[[int]$i.no].outcome)" -cne 'OK') { continue }
        $total++
        $what = "$($Control.Outcome[[int]$i.no].outcome)"
        if ($(if ($Check) { $what -cne 'UNKNOWN' } else { $what -cnotin '', 'NOT STARTED', 'FAILED' })) { continue }
        $open++
        $null = $no.Add([int]$i.no)
        if (-not $work.Contains($box)) { $work[$box] = New-Object System.Collections.ArrayList }
        $null = $work[$box].Add($i)
    }
    if ($total -ne $Control.Total) { throw 'The plan has another number of messages with a proven copy than was confirmed' }
    if (-not $Check -and $open -ne $With.Messages) { throw "$open messages are to be deleted, and $($With.Messages) were confirmed" }
    $run = @{ Connection = $to; Incident = $With.Incident; Control = $Control; Quarantine = $With.Quarantine; Plan = $With.Plan; Number = $With.Number; Batch = 0; Copies = $With.Copies; Mailboxes = $boxes; FolderId = ''; Folder = $null }
    try {
        if (-not $Check -and $open) {
            $Control.Now = 'the copies in the quarantine'
            $name = Get-CopyFolderName -Incident $file.Fact.incident -Plan $With.Plan -Sha256 $With.Sha256
            $run.FolderId = Find-CopyFolder -Connection $to -Mailbox $With.Quarantine -Name $name
            if (-not $run.FolderId) { throw "The quarantine has no folder $name any more: no message has a copy, so none is deleted" }
            $run.Folder = Read-CopyFolder -Connection $to -Mailbox $With.Quarantine -FolderId $run.FolderId
            $null = Register-EwsDeletion -PlanPath $With.PlanPath -Sha256 $With.Sha256 -No ([int[]]@($no))
        }
        $silent = 0; $asked = 0
        foreach ($box in @($work.Keys)) {
            if ($Control.Stop -or $Control.Lost) { break }
            $Control.Now = $box
            $asked++
            $why = if ($Check) { Resolve-UnknownDeletion -Run $run -Mailbox $box -Item @($work[$box]) } else { Remove-MailboxItem -Run $run -Mailbox $box -Item @($work[$box]) }
            if ($why) { $silent++; if ($silent -ge 3 -and -not $Control.Lost) { $Control.Lost = "the server did not answer for three mailboxes in a row: $why" } } else { $silent = 0 }
        }
        if (-not $Control.Lost -and $asked -and $silent -eq $asked) { $Control.Lost = 'the server did not answer' }
    } finally { $script:EwsMayDelete.Clear() }
    if (($Control.Stop -or $Control.Lost) -and ($Control.NotStarted -or $Control.Unknown)) { $null = Add-IncidentEntry -Incident $With.Incident -Type STOPPED -With @{ plan = $With.Plan; run = $With.Number; reason = $(if ($Control.Lost) { $Control.Lost } else { $Control.Reason }); counts = (Get-DeleteCount -Control $Control) } }
    if (-not $Check) { $Control.EventLog = "$(Write-DeleteEvent -Run $run -Work $work -Plan "$($file.Fact.incident) plan $($With.Plan) run $($With.Number)")" }
}

function Write-DeleteEvent {
    # What came of each mailbox of a run, for the Windows Event Log
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Work, [Parameter(Mandatory)][string]$Plan)
    $c = $Run.Control
    $lines = foreach ($box in $Work.Keys) {
        $n = @{}
        foreach ($i in $Work[$box]) { $o = $c.Outcome[[int]$i.no]; $n[$(if ($o) { $o.outcome } else { 'NOT STARTED' })]++ }
        "${box}: $(@(foreach ($name in $script:CopyOutcomes) { if ($n[$name]) { "$name $($n[$name])" } }) -join ', ')"
    }
    Write-WindowsEvent -Kind DELETED -Text "$Plan. Moved to Recoverable Items $($c.Ok), failed $($c.Failed), unknown $($c.Unknown), moved or gone $($c.Gone), not started $($c.NotStarted). Operator $(Get-OperatorName)." -Line ([string[]]@($lines)) -Warning:($c.Ok -ne $c.Total)
}

function Get-DeleteCount {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Control)
    [ordered]@{ total = [int]$Control.Total; ok = [int]$Control.Ok; failed = [int]$Control.Failed; unknown = [int]$Control.Unknown; gone = [int]$Control.Gone; notStarted = [int]$Control.NotStarted; noCopy = [int]$Control.Without.Count }
}

# --- Before the start --------------------------------------------------------

function Get-KeepText {
    <#
    .SYNOPSIS
        Until when a deleted message can be brought back, as far as Exchange says it: of the facts of
        its mailboxes (ConvertTo-MailboxFact).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Fact, [datetime]$Now = [datetime]::UtcNow)
    $days = @($Fact | Where-Object { $_.Keep -is [int] } | ForEach-Object { $_.Keep } | Sort-Object)
    $rest = $Fact.Count - $days.Count
    $text = @(
        if ($days) { "in $(Format-Count $days.Count mailbox) until about $($Now.ToLocalTime().AddDays($days[0]).ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)) or later" }
        if ($rest) { "in $(Format-Count $rest mailbox) as long as Exchange keeps deleted messages, which the role of an operator does not show (usually 14 days)" }
    ) -join ', '
    "The messages go to Recoverable Items and can be brought back $text. The owner of a mailbox can purge them there earlier. The copies in the quarantine stay"
}

function Get-DeletionAge {
    <#
    .SYNOPSIS
        How old the search and the copies of a plan are, as rows for the operator (Name, State, Text).
        Above the limit of the settings it is a warning: each message is compared before it is
        deleted, and new mail is found by the check after it. A first deletion does not begin on a
        search older than seven days, or when its age cannot be told: then State is Stop.
    .PARAMETER Copied
        When the first copy was begun.
    .PARAMETER Begun
        Messages of the plan were deleted already.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Fact, $Copied, [Parameter(Mandatory)][int]$Hours, [switch]$Begun, [datetime]$Now = [datetime]::UtcNow, [double]$Uptime = (Get-UptimeSec))
    $row = { param($Name, $State, $Text) [PSCustomObject]@{ Name = $Name; State = $State; Text = $Text } }
    $searched = ConvertTo-UtcTime $Fact.searched
    $made = ConvertTo-UtcTime $Fact.made
    $utc = $Now.ToUniversalTime()
    $stop = if ($Begun) { 'Unknown' } else { 'Stop' }
    $sec = if ($searched -and $made) { ($utc - $searched).TotalSeconds }
    if ($null -eq $sec -or $sec -lt -$script:PlanClockSec -or $utc -lt $made.AddSeconds(-$script:PlanClockSec)) { return & $row 'Age of the search' $stop 'not known: the clock of this computer was changed, or the plan does not say it. Search again' }
    # Without a restart since then the other time counts too, so a clock that was set back hides nothing
    $up = $Uptime - [double]$Fact.uptime
    if ($up -ge 0) { $sec = [math]::Max($sec, $up + ($made - $searched).TotalSeconds) }
    $text = "begun at $(Format-LocalTime $searched), $(Format-Age $sec) ago"
    if ($sec -gt $script:DeleteOldDays * 86400) { & $row 'Age of the search' $stop "$text. $(if ($Begun) { 'New mail is not in this plan: press New search for it' } else { "A deletion does not begin on a search older than $script:DeleteOldDays days: press New search" })" }
    elseif ($sec -ge $Hours * 3600) { & $row 'Age of the search' Note "$text, more than the $(Format-Count $Hours hour) of the settings. It can be deleted, each message is compared again. For mail that has come since press New search" }
    else { & $row 'Age of the search' Ok $text }
    $at = ConvertTo-UtcTime $Copied
    & $row 'Age of the copies' $(if ($at) { 'Ok' } else { 'Unknown' }) $(if ($at) { "begun at $(Format-LocalTime $at), $(Format-Age ($utc - $at).TotalSeconds) ago" } else { 'not known' })
}

function Test-Deletion {
    <#
    .SYNOPSIS
        Job before a deletion is confirmed: what will be deleted, what stays, and whether everything is
        still as it was. Reads only. Returns Rows (Name, State: Ok, Stop, Unknown or Note, Text),
        Messages, Mailboxes and Ok.
    .PARAMETER No
        Numbers of the messages with a proven copy that are to be deleted.
    .PARAMETER NoCopy
        How many of the plan have none.
    .PARAMETER Copied
        With Hours and Begun: Get-DeletionAge.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$No, [int]$NoCopy, $Copied, [int]$Hours = 4, [switch]$Begun)
    $rows = New-Object System.Collections.ArrayList
    $say = { param($Name, $State, $Text) $null = $rows.Add([PSCustomObject]@{ Name = $Name; State = $State; Text = $Text }) }
    $result = [PSCustomObject]@{ Rows = @(); Messages = 0; Mailboxes = 0; Ok = $false }
    $plan = $null
    try { $plan = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256 } catch { & $say 'Plan' Stop "$_" }
    if ($plan) {
        $want = New-Object 'System.Collections.Generic.HashSet[int]' (, $No)
        $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($i in $plan.Rows) { if ($i.t -ceq 'item' -and $want.Contains([int]$i.no)) { $result.Messages++; $null = $names.Add("$($i.mailbox)") } }
        $result.Mailboxes = $names.Count
        & $say 'Searched for' Ok "$($plan.Fact.text)"
        if ($NoCopy) { & $say 'Without a proven copy' Note "$(Format-Count $NoCopy message) $(if ($NoCopy -eq 1) { 'is' } else { 'are' }) not deleted and $(if ($NoCopy -eq 1) { 'stays' } else { 'stay' }) in the mailboxes. After this only a new search can take $(if ($NoCopy -eq 1) { 'it' } else { 'them' }) up" }
        foreach ($x in Get-DeletionAge -Fact $plan.Fact -Copied $Copied -Hours $Hours -Begun:$Begun) { $null = $rows.Add($x) }
        $c = $plan.Fact.counts
        if ($c.leftOut) { & $say 'Left out by you' Note "$(Format-Count $c.leftOut mailbox) with $(Format-Count $c.leftOutMessages message)" }
        if ($c.notRead) { & $say 'Could not be checked' Note "$(Format-Count $c.notRead mailbox): the message may be there too" }
        $name = Get-CopyFolderName -Incident $plan.Fact.incident -Plan $plan.Fact.plan -Sha256 $Sha256
        try {
            $id = Find-CopyFolder -Connection $Connection -Mailbox $Quarantine -Name $name
            if ($id) { & $say 'Copies' Ok "in $Quarantine, folder $name. Each one is read and compared again right before its message is deleted" } else { & $say 'Copies' Stop "the quarantine $Quarantine has no folder $name any more" }
        } catch { & $say 'Copies' Stop "the quarantine cannot be read: $_" }
        $some = @(foreach ($m in $plan.Rows) { if ($m.t -ceq 'mailbox' -and $names.Contains("$($m.address)")) { [PSCustomObject]@{ Address = "$($m.address)"; Fact = [PSCustomObject]@{ Guid = "$($m.guid)"; Type = "$($m.type)"; Hold = "$($m.hold)"; HoldKind = "$($m.holdKind)"; Archive = "$($m.archive)"; Dn = ''; Why = ''; Alias = @() } } } })
        try {
            $facts = Read-PlanMailbox -Mailbox $some
            $hold = @($facts.Values | Where-Object { $_.Hold -eq 'yes' }).Count
            $dark = @($facts.Values | Where-Object { $_.Why -and $_.Hold -ne 'yes' })
            if ($dark) { & $say 'Mailboxes' Unknown "the properties of $(Format-Count $dark.Count mailbox) could not be read again: $($dark[0].Why). Each message is compared before it is deleted" }
            if ($hold) { & $say 'On hold' Note "$(Format-Count $hold mailbox): the message goes from the mailbox, the hold copy stays" }
            & $say 'Can be undone' Ok (Get-KeepText -Fact @($facts.Values))
        } catch { & $say 'Mailboxes' Stop "$_" }
    }
    $why = Get-EventLogReason
    if ($why) { & $say 'Windows Event Log' Note "not written: $why. The operator log and the journal of the incident are" }
    $result.Rows = @($rows)
    $result.Ok = $result.Messages -gt 0 -and @($rows | Where-Object { $_.State -eq 'Stop' }).Count -eq 0
    $result
}

# --- What the journal tells --------------------------------------------------

function Add-DeleteStory {
    <#
    .SYNOPSIS
        Take one entry of the journal into the story of the deletion of its plan: Delete with Outcome
        (by number) and Reason (of the entry STOPPED), and Verify, the last check after it. Returns
        what is wrong with the entry.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [Parameter(Mandatory)]$Entry)
    $e = $Entry
    if (-not $Story.Copy -or $e.plan -ne $Story.Plan.plan) { return "entry $($e.n) of the journal deletes messages of a plan without copies" }
    $what = "$($e.type) $($e.action)".Trim()
    if ($e.type -ceq 'CONFIRMED') {
        if ($e.run -ne $Story.Copy.Run + 1) { return "entry $($e.n) of the journal confirms the run $($e.run), and that is not the next one" }
        if (-not $Story.Delete) { $Story.Delete = @{ Outcome = @{}; Reason = ''; Run = 0 } }
        $Story.Copy.Run = $Story.Delete.Run = [int]$e.run
        $Story.Delete.Reason = 'the program ended while it deleted'
        # What was found before says nothing of what is deleted now
        $Story.Verify = $null
        return
    }
    if (-not $Story.Delete) { return "entry $($e.n) of the journal belongs to a deletion that nobody has confirmed" }
    if ($what -ceq 'RESUMED') { return }
    if ($e.run -ne $Story.Delete.Run -or $e.run -ne $Story.Copy.Run) { return "entry $($e.n) of the journal belongs to a deletion that nobody has confirmed" }
    $by = $Story.Delete.Outcome
    switch -CaseSensitive ($what) {
        'INTENT Delete' {
            foreach ($no in $e.items) {
                if ("$($Story.Copy.Outcome[[int]$no].outcome)" -cne 'OK') { return "entry $($e.n) of the journal deletes the message $no, which has no proven copy" }
                $by[[int]$no] = New-DeleteOutcome -No $no -Outcome UNKNOWN -Code 'NoOutcome' -Reason 'the program ended before the outcome of the deletion was written' -Former ([PSCustomObject]@{ intent = $true })
            }
        }
        { $_ -cin 'RESULT Delete', 'RESULT Check' } {
            foreach ($i in $e.items) {
                if ($script:CopyOutcomes -cnotcontains $i.outcome -or $i.no -lt 1 -or $i.no -gt $Story.Plan.counts.messages) { return "entry $($e.n) of the journal has an outcome this version does not know: $($i.no) $($i.outcome)" }
                $o = New-DeleteOutcome -No $i.no -Outcome $i.outcome -Code "$($i.code)" -Reason "$($i.reason)" -Former $by[[int]$i.no]
                $o.at = if ($i.at -is [datetime]) { Format-UtcTime $i.at } else { "$($i.at)" }
                $by[[int]$i.no] = $o
            }
        }
        'STOPPED' { $Story.Delete.Reason = "$($e.reason)" }
        'RESULT Verify' { $Story.Delete.Reason = "the mailboxes were not checked again: $($e.reason)" }
        'INTENT Verify' { $Story.Verify = $null; $Story.Delete.Reason = 'the program ended while it checked again' }
        'VERIFY' { $Story.Verify = $e; $Story.Delete.Reason = "$($e.reason)" }
    }
}

# --- What the window says ----------------------------------------------------

function Get-DeleteState {
    <#
    .SYNOPSIS
        State of a deletion and of the check after it with the texts of docs/design.md, section 3: State,
        Text, Level, CanStop, CanCheck, CanContinue with ContinueText, CanVerify with VerifyText, and
        CanShowSimilar. Ok, the green one, is there only once: nothing is left, everything was read,
        nothing is unknown, nothing similar and no other copy is there, nothing was left out.
    .PARAMETER Count
        Get-DeleteCount.
    .PARAMETER Phase
        Deleting, Looking (Check unknown), Verifying or Ended.
    .PARAMETER Unlooked
        Get-DeleteUnlooked: Continue comes after Check unknown.
    .PARAMETER Verify
        Get-VerifyCount of the last check, nothing without one.
    .PARAMETER Read
        While it verifies: how many mailboxes were read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [ValidateSet('Deleting', 'Looking', 'Verifying', 'Ended')][string]$Phase = 'Ended', [switch]$Stopping, [int]$Unlooked, $Verify, [int]$Read, [int]$Asked, [string]$Damage)
    $r = [PSCustomObject]@{ State = ''; Text = ''; Level = 'Warning'; CanStop = $false; CanCheck = $false; CanContinue = $false; ContinueText = 'Continue'; CanVerify = $false; VerifyText = 'Check again'; CanShowSimilar = $false }
    $c = $Count
    if ($Phase -ne 'Ended') {
        $r.Level = 'Working'; $r.CanStop = -not $Stopping
        switch ($Phase) {
            'Deleting' { $r.State = 'Deleting'; $r.Text = "$(if ($Stopping) { 'Stopping after the batch at hand. ' })Deleted $($c.ok) of $($c.total)" }
            'Looking' { $r.State = 'Deleting'; $r.Text = "Looking for $(Format-Count $c.unknown message) without a known outcome in the mailboxes" }
            'Verifying' { $r.State = 'Verifying'; $r.Text = "$(if ($Stopping) { 'Stopping. ' })Checking again: $Read of $(Format-Count $Asked mailbox)" }
        }
        return $r
    }
    if ($Damage) { $r.State = 'Not known'; $r.Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged'; return $r }
    $open = $c.failed + $c.notStarted
    $r.CanCheck = $c.unknown -gt 0
    $r.CanContinue = $open -gt 0 -and $Unlooked -eq 0
    $r.CanVerify = $true
    $v = $Verify
    if (-not $v) {
        $r.State = 'Interrupted'
        $r.Text = "Interrupted: $($c.ok) deleted, $($c.notStarted) not started, $($c.unknown) unknown$(if ($c.failed) { ", $($c.failed) failed" })$(if ($c.gone) { ", $($c.gone) not at their place" })$(if (-not $c.notStarted -and -not $c.unknown) { '. The mailboxes were not checked again yet' })"
        return $r
    }
    $r.CanShowSimilar = $v.similar -gt 0
    if ($v.left) {
        $r.State = 'Not finished'; $r.Level = 'Error'; $r.ContinueText = 'Retry failed'
        $r.Text = "Not finished: $(Format-Count $v.left message) $(if ($v.left -eq 1) { 'is' } else { 'are' }) left in $(Format-Count $v.leftIn mailbox)$(if ($v.notRead) { ", $($v.notRead) could not be checked" })"
        return $r
    }
    if ($v.notRead -or $c.unknown -or $v.doubt) {
        $r.State = 'Not proven'
        if ($v.notRead) { $r.VerifyText = 'Retry unchecked' }
        $r.Text = "0 left in $(Format-Count $v.read mailbox)$(if ($v.notRead) { ", $($v.notRead) could not be checked" })$(if ($c.unknown) { ", what became of $(Format-Count $c.unknown message) is not known" })$(if ($v.doubt) { '. The list of the mailboxes may not be complete' })"
        return $r
    }
    # Nothing of the plan lies there any more: there is nothing to try again
    $r.CanContinue = $false
    if ($v.similar) { $r.State = 'Done, similar left'; $r.Text = "0 left. $(Format-Count $v.similar message) with a similar MessageId $(if ($v.similar -eq 1) { 'was' } else { 'were' }) not touched"; return $r }
    if ($v.copies) { $r.State = 'Done, copies left'; $r.Level = ''; $r.Text = "0 left. $(Format-Count $v.copies message) in folders of quarantine copies $(if ($v.copies -eq 1) { 'was' } else { 'were' }) not touched$(if ($v.leftOut) { ". $(Format-Count $v.leftOut mailbox) $(if ($v.leftOut -eq 1) { 'was' } else { 'were' }) left out by the operator" })"; return $r }
    if ($v.leftOut) { $r.State = 'Done, partial scope'; $r.Level = ''; $r.Text = "0 left in the checked mailboxes. $(Format-Count $v.leftOut mailbox) $(if ($v.leftOut -eq 1) { 'was' } else { 'were' }) left out by the operator"; return $r }
    $r.State = 'Done'; $r.Level = 'Ok'; $r.Text = "Removed: $(Format-Count $c.ok message) from $(Format-Count $v.removedIn mailbox), 0 left"
    $r
}

function Get-DeleteDetail {
    # The lines below the state: what is left and why, what is on hold, and where the messages are
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, $Verify, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][string]$Folder)
    $c = $Count; $v = $Verify
    $many = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    if ($c.noCopy) { "$(Format-Count $c.noCopy message) $(& $many $c.noCopy 'has' 'have') no proven copy and $(& $many $c.noCopy 'was' 'were') not deleted" }
    if ($v) {
        if ($v.fresh) { "$(Format-Count $v.fresh message) $(& $many $v.fresh 'is' 'are') new: $(& $many $v.fresh 'it is' 'they are') not in the plan. Search again for a new plan" }
        if ($v.moved) { "$(Format-Count $v.moved message) of the plan $(& $many $v.moved 'was' 'were') moved or put back since. Search again for a new plan" }
        if ($v.heldBack) { "$(Format-Count $v.heldBack message) $(& $many $v.heldBack 'was' 'were') held back by the plan and $(& $many $v.heldBack 'is' 'are') still there" }
        if ($v.leftOut) { "$(Format-Count $v.leftOut mailbox) left out by the operator, not checked" }
        if ($v.copies) { "$(Format-Count $v.copies message) in folders of quarantine copies, not touched" }
        if ($v.similar) { "$(Format-Count $v.similar message) with a similar MessageId, not touched" }
    }
    if ($c.gone) { "$(Format-Count $c.gone message) $(& $many $c.gone 'was' 'were') moved or deleted by somebody else" }
    if ($c.ok) {
        if ($v.onHold) { "Removed from the mailbox, the hold copy stays: $(Format-Count $v.onHold mailbox)" }
        if ($v.holdNotKnown) { "Whether a hold copy stays is not known: $(Format-Count $v.holdNotKnown mailbox)" }
        'Users can still recover the message from Recoverable Items'
        "Restore is not in this version. The messages are in Recoverable Items of their mailboxes, the copies in $Quarantine, folder $Folder"
    }
}

function Get-DeleteRow {
    # Rows of the table of the deletion, those to look at first. Rows and Total
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Most = 1000)
    $words = @{ 'OK' = 'deleted'; 'FAILED' = 'not deleted'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not at its place'; 'NOT STARTED' = 'not started' }
    $all = @($Control.Rows)
    $by = Get-CopyOutcome -Control $Control
    # As in Get-CopyRow: thousands of them, in the thread of the window
    $odd = Invoke-SearchLocked $Control { $Control.Odd.Clone() }
    foreach ($no in $Control.Without.Keys) { $odd[$no] = $true }
    $first = New-Object 'int[]' $odd.Count
    $odd.Keys.CopyTo($first, 0)
    [Array]::Sort($first)
    $pick = New-Object System.Collections.ArrayList
    foreach ($no in $first) { if ($pick.Count -ge $Most) { break }; if ($no -le $all.Count) { $null = $pick.Add($all[$no - 1]) } }
    foreach ($i in $all) { if ($pick.Count -ge $Most) { break }; if (-not $odd.ContainsKey([int]$i.no)) { $null = $pick.Add($i) } }
    $rows = foreach ($i in $pick) {
        $no = [int]$i.no
        $o = $by[$no]
        $what = if ($o) { $o.outcome } else { 'NOT STARTED' }
        $none = $Control.Without.ContainsKey($no)
        [PSCustomObject]@{
            RowKey = "$no"; No = $no; Mailbox = "$($i.mailbox)"; Folder = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Outcome = $(if ($none) { 'stays, no proven copy' } else { $words[$what] })
            Reason = $(if ($none) { 'only a message with a proven copy is deleted' } else { "$($o.reason)" }); Code = "$($o.code)"
            RowLevel = $(if ($none) { 'Warning' } else { switch -CaseSensitive ($what) { 'OK' { '' } 'NOT STARTED' { '' } 'FAILED' { 'Error' } default { 'Warning' } } })
        }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $all.Count }
}

function Get-DeleteNumber {
    # Rows of the table beside the deletion: Name, Value and RowLevel. Verify: Count of the last check
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Fact, [Parameter(Mandatory)][string]$Sha256, $Verify)
    $c = $Control; $v = $Verify
    $row = { param($Name, $Value, $Level) [PSCustomObject]@{ RowKey = $Name; Name = $Name; Value = "$Value"; RowLevel = "$Level" } }
    $warn = { param($n) if ($n) { 'Warning' } else { '' } }
    & $row 'Messages of the plan' ($c.Total + $c.Without.Count)
    & $row 'Without a proven copy, they stay' $c.Without.Count (& $warn $c.Without.Count)
    & $row 'Deleted' $c.Ok
    & $row 'Not deleted' $c.Failed (& $warn $c.Failed)
    & $row 'Not known whether deleted' $c.Unknown (& $warn $c.Unknown)
    & $row 'Moved or deleted by others' $c.Gone (& $warn $c.Gone)
    & $row 'Not started' $c.NotStarted (& $warn $c.NotStarted)
    if ($v) {
        & $row 'Mailboxes checked again' "$($v.read) of $($v.scope)" (& $warn $v.notRead)
        & $row 'Could not be checked' $v.notRead (& $warn $v.notRead)
        & $row 'Left out by you, not checked' $v.leftOut (& $warn $v.leftOut)
        & $row 'Messages left' $v.left $(if ($v.left) { 'Error' })
        if ($v.fresh) { & $row 'Of them new since the plan' $v.fresh 'Error' }
        & $row 'Similar, not touched' $v.similar (& $warn $v.similar)
        & $row 'Found in Recoverable Items' $v.recoverable
        & $row 'On hold, the hold copy stays' $v.onHold
    } else { & $row 'Mailboxes checked again' 'not yet' }
    & $row 'Quarantine' $Fact.quarantine
    & $row 'Folder of the copies' (Get-CopyFolderName -Incident $Fact.incident -Plan $Fact.plan -Sha256 $Sha256)
}

function ConvertTo-DeleteExport {
    # Rows of a file: every message of the plan, what became of it, and its copy
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Copy, [string]$State)
    foreach ($row in ConvertTo-CopyExport -PlanPath $PlanPath -Sha256 $Sha256 -Outcome $Copy -State $State) {
        $o = $Outcome[[int]$row.No]
        $proven = $row.Outcome -ceq 'OK'
        $row | Add-Member -NotePropertyMembers ([ordered]@{ Deleted = $(if (-not $proven) { 'NO COPY' } elseif ($o) { $o.outcome } else { 'NOT STARTED' }); DeletedReason = "$($o.reason)"; DeletedCode = "$($o.code)" })
        $row
    }
}
