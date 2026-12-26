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
# Answers after which nothing goes on in the server. After any other one a message that is still there may
# go later, so its outcome is not known
$script:DeleteRefused = '^Error(AccessDenied|ImpersonateUserDenied|ImpersonationDenied|ImpersonationFailed|CannotDeleteObject|ItemNotFound|NonExistentMailbox|MissingEmailAddress|InvalidSmtpAddress|ServerBusy|SchemaValidation|InvalidRequest|InvalidId\w*)\z'
# Folders of Recoverable Items that have versions of messages that are still in use
$script:NotDeletedPlace = '\A\\(Versions|Calendar Logging|Audits)(\\|\z)'
# The one of them whose messages users can recover themselves
$script:UserBin = '\A\\Deletions(\\|\z)'

# --- Outcomes ----------------------------------------------------------------

function New-DeleteOutcome {
    <#
    .SYNOPSIS
        What became of one message of the plan. at: when a message without a known outcome was looked
        for the first time. looked: Check unknown has asked for it, whatever came of that. intent: the
        journal of this incident says that it was going to be deleted.
    .DESCRIPTION
        bad, extra and proof are of the copies: the numbers of both are kept by the same functions.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Outcome = 'NOT STARTED', [string]$Code, [string]$Reason, $Former)
    [PSCustomObject][ordered]@{ no = $No; outcome = $Outcome; code = $Code; reason = $Reason; at = ''; looked = $false; intent = $Former.intent -eq $true; bad = @(); extra = @(); proof = '' }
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
    $lines = @(foreach ($o in $Outcome) { [ordered]@{ no = $o.no; outcome = $o.outcome; code = $o.code; reason = $o.reason; at = $o.at; looked = $o.looked } })
    try { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $Entry; action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; items = $lines } }
    catch {
        if ($Action -ceq 'Delete') {
            # The next start will not know them either
            foreach ($o in $Outcome) { $o.outcome = 'UNKNOWN'; $o.code = 'NotWritten'; $o.looked = $false; $o.reason = "its outcome is not in the journal: $_"; Set-CopyOutcome -Control $Run.Control -Outcome $o }
        }
        throw
    }
    foreach ($o in $Outcome) { Set-CopyOutcome -Control $Run.Control -Outcome $o }
}

function Add-DeleteIntent {
    # What is going to be deleted, or only looked at. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][AllowEmptyString()][string]$Mailbox, [Parameter(Mandatory)][int[]]$No, [Parameter(Mandatory)][ValidateSet('Delete', 'Check')][string]$Action)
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
        mark as read is such a touch, and does not change the content. Reading takes time, in which the
        others can be changed: Test-DeleteTouched looks at all of them again.
    .PARAMETER Proven
        Filled with the ChangeKey of each message, by number, whose content is that of its copy.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item, [Parameter(Mandatory)][hashtable]$Bin, [Parameter(Mandatory)][hashtable]$Proven)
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
        if ($c.changeKey -and $n.ChangeKey -ceq "$($c.changeKey)") { $Proven[$no] = $n.ChangeKey; continue }
        try { $full = Read-EwsProof -Connection (Get-CopyConnection -Connection $Run.Connection -Bytes (2 * [long]$c.length)) -Mailbox $Mailbox -ItemId $i.itemId }
        catch {
            $f = Get-EwsFailure $_
            if ($f.Code -ceq 'ErrorItemNotFound') { & $say 'MOVED OR GONE' $f.Code 'it is not at its place any more: moved or deleted since it was copied'; continue }
            # One message that cannot be read is no reason to leave the others
            if ($f.Kind -in $script:SilentKinds) { if (Test-MailboxSilent -Connection $Run.Connection -Mailbox $Mailbox -FolderId $n.FolderId) { throw }; & $say 'NOT STARTED' $f.Kind "it was changed after it was copied, and its content could not be read again, so it was not deleted: $($f.Text)"; continue }
            & $say 'FAILED' $(if ($f.Code) { $f.Code } else { $f.Kind }) "it was changed after it was copied, and its content could not be read again, so it was not deleted: $($f.Text)"; continue
        }
        Clear-CopyMemory -Bytes $full.Length
        if ($full.Sha256 -cne "$($c.sha256)" -or [long]$full.Length -ne [long]$c.length -or $full.MessageId -cne "$($c.messageId)" -or $full.SearchKey -cne "$($c.searchKey)" -or $full.FolderId -cne "$($i.folderId)") { & $say 'FAILED' 'Changed' 'it was changed after it was copied: its content is not that of its copy, so it was not deleted. Search again for a new plan and a new copy' }
        else { $Proven[$no] = $full.ChangeKey }
    }
    $wrong
}

function Test-DeleteTouched {
    <#
    .SYNOPSIS
        Directly before the entry in the journal: which of these messages are not any more what was
        proven a moment ago. One request, no content. Returns their outcomes by number.
    .DESCRIPTION
        The server deletes by the ItemId alone and does not mind an older ChangeKey
        (docs/lab-facts.md), so what the owner changes between this look and the deletion goes with it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item, [Parameter(Mandatory)][hashtable]$Proven)
    $wrong = @{}
    $now = Read-PlannedItem -Run $Run -Mailbox $Mailbox -Item $Item
    foreach ($i in $Item) {
        $no = [int]$i.no
        $n = $now[$no]
        $former = $Run.Control.Outcome[$no]
        $new = @{ No = $no; Former = $former }
        if ($n.Code -ceq 'ErrorItemNotFound') {
            # A lost request of an earlier run may be carried out just now
            if ($former.intent -eq $true) { $new.Outcome = 'UNKNOWN'; $new.Code = 'NotFound'; $new.Reason = 'it went from its place while it was looked at. Check unknown finds out where it is' }
            else { $new.Outcome = 'MOVED OR GONE'; $new.Code = $n.Code; $new.Reason = 'it was moved or deleted while it was looked at' }
        }
        elseif ($n.Code -cne 'NoError') { $new.Outcome = 'FAILED'; $new.Code = $n.Code; $new.Reason = "it could not be read again, so it was not deleted: $($n.Code): $($n.Text)" }
        elseif (-not $n.ChangeKey -or $n.ChangeKey -cne $Proven[$no] -or $n.FolderId -cne "$($i.folderId)") { $new.Outcome = 'NOT STARTED'; $new.Code = 'Touched'; $new.Reason = 'it was changed or moved while it was looked at, so it was not deleted. Continue compares it again' }
        else { continue }
        $wrong[$no] = New-DeleteOutcome @new
    }
    $wrong
}

# --- Where is it now ---------------------------------------------------------

function Read-BoxArchive {
    # Whether the mailbox has an archive now: Has, and Why when that is not known
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox)
    $of = $Run.Mailboxes[$Mailbox]
    # The check has read the list of all mailboxes a moment ago
    if ($of.Now) { return $of.Now }
    $now = (Read-MailboxByAddress -Address $Mailbox)[$Mailbox]
    $why = if ($now.Why) { "whether the mailbox has an archive now could not be read: $($now.Why)" }
    elseif (-not $now.Fact) { 'no mailbox has this address any more' }
    elseif ("$($of.guid)" -and $now.Fact.Guid -ne $of.guid) { 'its address belongs to another mailbox now' }
    elseif ($now.Fact.Archive -cnotin 'yes', 'no') { 'Exchange did not say whether the mailbox has an archive now' }
    @{ Has = $now.Fact.Archive -ceq 'yes'; Why = "$why" }
}

function Search-PlannedItem {
    # Look for messages of a plan in all folders of a mailbox: by the MessageId, a calendar entry by the
    # key of its meeting, one that has neither, or a MessageId of a few characters, by its SearchKey
    # alone. Returns Search-EwsMailbox
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Address, [Parameter(Mandatory)][bool]$HasArchive, [Parameter(Mandatory)][array]$Item)
    # As the header stands there; the SearchKey decides, so its beginning is enough
    $ids = @($Item | ForEach-Object { $t = "$($_.messageId)".Trim(); $t.Substring(0, [math]::Min(200, $t.Length)) } | Where-Object { $_ -and -not (Test-MessageIdShort $_) } | Select-Object -Unique)
    $keys = @($Item | Where-Object { "$($_.type)" -ceq 'Meeting' } | ForEach-Object { "$($_.meetingKey)" } | Where-Object { $_ } | Select-Object -Unique)
    $bare = @($Item | Where-Object { (-not "$($_.messageId)".Trim() -or (Test-MessageIdShort "$($_.messageId)".Trim())) -and ("$($_.type)" -cne 'Meeting' -or -not $_.meetingKey) } | ForEach-Object { "$($_.searchKey)" } | Select-Object -Unique)
    Search-EwsMailbox -Connection $Run.Connection -Address $Address -HasArchive $HasArchive -Condition @{ MessageId = ''; Sender = ''; Subject = ''; From = $null; Before = $null; HasAttachment = $null; MeetingKey = $keys; AnyId = $ids; AnySearchKey = $bare }
}

function Test-SameItem {
    # Whether a found message has the SearchKey and the MessageId of one of the plan
    param([Parameter(Mandatory)]$Found, [Parameter(Mandatory)]$Item)
    $Found.SearchKey -and $Found.SearchKey -ceq "$($Item.searchKey)" -and ($Found.MessageId -ceq "$($Item.messageId)" -or ($Found.Cut -and "$($Item.messageId)".StartsWith($Found.MessageId.TrimEnd(), [System.StringComparison]::Ordinal)))
}

function Find-PlannedItem {
    <#
    .SYNOPSIS
        Where messages of the plan are now, by number: Place (There, Recoverable, Elsewhere, Nowhere or
        Unread), Text and Kind of what could not be read. Reads only.
    .DESCRIPTION
        A deleted message has another ItemId, so it is looked for in all folders of the mailbox by its
        MessageId and SearchKey, a calendar entry by the key of its meeting, and one that has neither of
        them by its SearchKey alone. Several messages of a
        mailbox can have both the same: then each one in Recoverable Items stands for one of them.
        Recoverable means in Recoverable Items and in no folder. Ids are those of the messages that lie
        elsewhere. Purged: it lies there where only an administrator reaches it. An archive may have come since the plan was made, so Exchange is asked for it again:
        without its answer nothing is said of a message that is not at its place.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $r = @{}
    $put = { param($No, $Place, $Text, $Kind, $Ids = @(), $Purged = $false) $r[[int]$No] = [PSCustomObject]@{ Place = $Place; Text = "$Text"; Kind = "$Kind"; Ids = @($Ids); Purged = [bool]$Purged } }
    $of = $Run.Mailboxes[$Mailbox]
    # The address it has now, when the check has found it under another one
    $at = if ($of.Now.Address) { $of.Now.Address } else { $Mailbox }
    try { $now = Read-PlannedItem -Run $Run -Mailbox $at -Item $Item }
    catch { $f = Get-EwsFailure $_; foreach ($i in $Item) { & $put $i.no 'Unread' $f.Text $f.Kind }; return $r }
    $lost = @(foreach ($i in $Item) {
        $n = $now[[int]$i.no]
        if ($n.Code -ceq 'NoError') { & $put $i.no 'There' }
        elseif ($n.Code -cne 'ErrorItemNotFound') { & $put $i.no 'Unread' "$($n.Code): $($n.Text)" (Get-EwsCodeKind $n.Code) }
        elseif (-not "$($i.messageId)".Trim() -and -not $i.searchKey) { & $put $i.no 'Unread' 'it is not at its place, and without a MessageId and a SearchKey it cannot be looked for' }
        else { $i }
    })
    if (-not $lost) { return $r }
    $archive = Read-BoxArchive -Run $Run -Mailbox $Mailbox
    if ($archive.Why) { foreach ($i in $lost) { & $put $i.no 'Unread' $archive.Why }; return $r }
    $found = Search-PlannedItem -Run $Run -Address $at -HasArchive $archive.Has -Item $lost
    if ($found.State -ne 'Checked') { foreach ($i in $lost) { & $put $i.no 'Unread' $found.Reason $found.Kind }; return $r }
    $planned = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($i in $of.Items) { $null = $planned.Add("$($i.itemId)") }
    $asked = @{}
    foreach ($i in $Item) { $asked[[int]$i.no] = $true }
    $groups = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::Ordinal)
    foreach ($i in $lost) { $key = "$($i.searchKey)`n$($i.messageId)"; if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.ArrayList }; $null = $groups[$key].Add($i) }
    foreach ($key in $groups.Keys) {
        $one = $groups[$key][0]
        $same = @($found.Found | Where-Object { Test-SameItem -Found $_ -Item $one })
        # What was found before and kept out of the plan is another message
        $live = @($same | Where-Object { -not $_.InRecoverable -and -not (Test-CopyPlace $_.FolderPath) -and -not $planned.Contains($_.ItemId) -and -not $of.Before.ContainsKey($_.ItemId) })
        if ($live) { foreach ($i in $groups[$key]) { & $put $i.no 'Elsewhere' "it lies in $(if ($live[0].InArchive) { 'Archive ' })$($live[0].FolderPath)" '' @($live | ForEach-Object { $_.ItemId }) }; continue }
        # What lay there when the plan was made was deleted by somebody else
        $bin = @($same | Where-Object { $_.InRecoverable -and -not $of.Before.ContainsKey($_.ItemId) -and $_.FolderPath -notmatch $script:NotDeletedPlace } | Sort-Object -Property { $_.FolderPath -notmatch $script:UserBin })
        $gone = $bin.Count
        # Those that are known to be deleted already have taken theirs
        foreach ($i in $of.Items) { if (-not $asked[[int]$i.no] -and "$($i.searchKey)`n$($i.messageId)" -ceq $key -and $Run.Control.Outcome[[int]$i.no].outcome -ceq 'OK') { $gone-- } }
        # First those this program has deleted, then those it was going to
        $next = $bin.Count - [math]::Max(0, $gone)
        foreach ($i in $groups[$key] | Sort-Object -Property { $o = $Run.Control.Outcome[[int]$_.no]; if ($o.outcome -ceq 'OK') { 0 } elseif ($o.intent -eq $true) { 1 } else { 2 } }, { [math]::Abs([int]$_.no) }) {
            if ($next -lt $bin.Count) { & $put $i.no 'Recoverable' '' '' @() ($bin[$next].FolderPath -notmatch $script:UserBin); $next++ } else { & $put $i.no 'Nowhere' }
        }
    }
    $r
}

function Get-PlaceOutcome {
    # The outcome of a message by the place it was found at. Only what this program was going to delete can
    # be OK, and with a code of its own: its owner may have moved it, and left the same trace
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [Parameter(Mandatory)]$Place, $Former)
    switch ($Place.Place) {
        'Recoverable' {
            if ($Former.intent -eq $true) { New-DeleteOutcome -No $No -Outcome OK -Code $script:OnlyFound -Reason 'found in Recoverable Items and in no folder. The server did not confirm the deletion' -Former $Former }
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
            $new.looked = $true
            $new.reason = "the mailbox could not be looked into: $($p.Text)"
            if ($p.Kind -in $script:SilentKinds) { $silent = $p.Text }
            $new; continue
        }
        if ($p.Place -ne 'There') { Get-PlaceOutcome -No $no -Place $p -Former $former; continue }
        $first = ConvertTo-UtcTime $former.at
        if ($first -and ($now - $first).TotalSeconds -ge $script:CopyAgainSec) { New-DeleteOutcome -No $no -Code 'StillThere' -Reason 'looked for twice, it was not deleted' -Former $former; continue }
        $new = $former.PSObject.Copy()
        if (-not $first) { $first = $now; $new.at = Format-UtcTime $now }
        $new.looked = $true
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

function Get-BatchError {
    # The error of a batch that a message which is still there is judged by: Code and Text. An answer does not
    # say which message it is about, so one that is no refusal (Refused) may be the answer for any of them
    [CmdletBinding()]
    param([AllowNull()]$Failure, [array]$Answer = @(), [Parameter(Mandatory)][string]$Refused)
    if ($Failure) { return [PSCustomObject]@{ Code = $Failure.Code; Text = $Failure.Text } }
    $bad = @($Answer | Where-Object { $_.Code -cne 'NoError' })
    @(@($bad | Where-Object { $_.Code -cnotmatch $Refused }) + $bad)[0]
}

function Remove-Batch {
    <#
    .SYNOPSIS
        One batch whose copies were proven a moment ago: the last look at the messages, the entry in the
        journal, the deletion, the outcome of each. Returns why the server is silent, or nothing.
    .PARAMETER Ready
        Item and At, when its copy was proven (Get-UptimeSec: the clock can be set).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Ready, [Parameter(Mandatory)][hashtable]$Bin)
    $c = $Run.Control
    $items = @($Ready | ForEach-Object { $_.Item })
    $outcome = { param($Item, $Outcome, $Code, $Reason) New-DeleteOutcome -No $Item.no -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$Item.no] }
    $proven = @{}
    try {
        $wrong = Test-DeleteSource -Run $Run -Mailbox $Mailbox -Item $items -Bin $Bin -Proven $proven
        # A lost request of an earlier run may have been carried out late
        $late = @($items | Where-Object { $wrong[[int]$_.no].outcome -ceq 'MOVED OR GONE' -and $c.Outcome[[int]$_.no].intent -eq $true })
        if ($late) {
            $where = Find-PlannedItem -Run $Run -Mailbox $Mailbox -Item $late
            foreach ($i in $late) { $at = $where[[int]$i.no]; $wrong[[int]$i.no] = if ($at.Place -in 'There', 'Unread') { & $outcome $i 'UNKNOWN' 'NotFound' "it was not at its place, and where it is could not be read: $($at.Text)" } else { Get-PlaceOutcome -No $i.no -Place $at -Former $c.Outcome[[int]$i.no] } }
        }
        $last = @($items | Where-Object { -not $wrong[[int]$_.no] })
        if ($last) { $touched = Test-DeleteTouched -Run $Run -Mailbox $Mailbox -Item $last -Proven $proven; foreach ($no in $touched.Keys) { $wrong[$no] = $touched[$no] } }
    }
    catch {
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($i in $items) { & $outcome $i $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "it could not be read again, so it was not deleted: $($f.Text)" })
        return $(if ($quiet) { $f.Text })
    }
    $now = Get-UptimeSec
    foreach ($x in $Ready) { if (-not $wrong[[int]$x.Item.no] -and $now - $x.At -gt $script:DeleteStaleSec) { $wrong[[int]$x.Item.no] = & $outcome $x.Item 'NOT STARTED' 'TooSlow' "its copy was proven more than $script:DeleteStaleSec s before it could be deleted. The server is slow: continue later" } }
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
    elseif ($f -and $f.Kind -ceq 'Refused' -and $f.Code -cmatch '^Error') { $new = @(foreach ($i in $go) { & $outcome $i 'FAILED' $f.Code "the server refused: $($f.Text)" }) }
    elseif ($f -and ($f.Code -cnotmatch '^Error' -or $f.Code -cmatch 'Timeout|InternalServer')) { $why = "the answer to the deletion was lost: $($f.Text)" }
    elseif (-not $f -and $answers.Count -ne $go.Count) { $why = "the server answered for $($answers.Count) of $($go.Count) messages of a deletion" }
    elseif (-not $f -and @($answers | Where-Object { $_.Code -cne 'NoError' }).Count -eq 0) { $new = @(foreach ($i in $go) { & $outcome $i 'OK' '' '' }) }
    else {
        # An answer does not say which message it is about: with an error among them each one is looked for
        $e = Get-BatchError -Failure $f -Answer $answers -Refused $script:DeleteRefused
        $where = Find-PlannedItem -Run $Run -Mailbox $Mailbox -Item $go
        $new = @(foreach ($i in $go) {
            $p = $where[[int]$i.no]
            if ($p.Place -eq 'Unread') { & $outcome $i 'UNKNOWN' 'NotFound' "the server reported $($e.Code), and the mailbox could not be looked into: $($p.Text)"; $lost = "after an error in a deletion the mailbox $Mailbox could not be read" }
            elseif ($p.Place -eq 'There' -and $e.Code -cnotmatch $script:DeleteRefused) { $o = & $outcome $i 'UNKNOWN' $e.Code "it is still at its place, but the server may still be working on it: $($e.Text)"; $o.at = Format-UtcTime ([datetime]::UtcNow); $o }
            elseif ($p.Place -eq 'There') { & $outcome $i 'FAILED' $e.Code "the server did not delete it: $($e.Text)" }
            else { Get-PlaceOutcome -No $i.no -Place $p -Former ([PSCustomObject]@{ intent = $true }) }
        })
    }
    if ($why) { $new = @(foreach ($i in $go) { & $outcome $i 'UNKNOWN' $(if ($f) { $f.Kind } else { 'Partial' }) "whether it was deleted is not known: $why" }); $lost = $why }
    # Known not to be carried out: whoever deletes it later, it was not this attempt
    foreach ($o in $new) { $o.intent = $o.outcome -cne 'FAILED' }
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
    # One whose content did not come the last time took the time of its whole batch: last, and alone
    $slow = { param($One) "$($c.Outcome[[int]$One.no].code)" -in $script:SilentKinds }
    $alone = $false
    foreach ($i in @($Item | Where-Object { -not (& $slow $_) }) + @($Item | Where-Object { & $slow $_ })) {
        if (& $slow $i) { $alone = $true }
        $size = [math]::Max([long]$i.size, [long]$Run.Copies[[int]$i.no].length)
        if ($ready.Count -and ($alone -or $ready.Count -ge $script:EwsMostDeletes -or $bytes + $size -gt $script:CopyUsualSize -or (Get-UptimeSec) - $ready[0].At -ge $script:DeleteFlushSec)) {
            $silent = Remove-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) -Bin $bin
            $ready.Clear(); $bytes = 0L
            if ($silent) { return $silent }
        }
        # Nothing of a batch that is only being looked at is deleted after Stop
        if ($c.Stop -or $c.Lost) { return }
        $wrong = Test-DeleteCopy -Run $Run -Item $i
        if ($wrong) { Save-DeleteLeft -Run $Run -Mailbox $Mailbox -Outcome @($wrong) } else { $null = $ready.Add(@{ Item = $i; At = (Get-UptimeSec) }); $bytes += $size }
    }
    if ($ready.Count -and -not $c.Stop -and -not $c.Lost) { Remove-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) -Bin $bin }
}

function Get-PlanBox {
    # The mailboxes of a plan by address: Items, its messages, and Before, the ids of what was found
    # and is not in the plan, for example because it lay in Recoverable Items already
    [CmdletBinding()]
    param([Parameter(Mandatory)]$File)
    $boxes = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $File.Rows) { if ($r.t -ceq 'mailbox') { $boxes["$($r.address)"] = @{ guid = "$($r.guid)"; Items = (New-Object System.Collections.ArrayList); Before = (New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)); Now = $null } } }
    foreach ($i in $File.Rows) {
        $box = "$($i.mailbox)"
        if ($i.t -ceq 'skipped' -and $boxes.Contains($box)) { $boxes[$box].Before["$($i.itemId)"] = $true }
        if ($i.t -cne 'item') { continue }
        if (-not $boxes.Contains($box)) { throw "The plan has a message in $box, and does not name that mailbox" }
        $null = $boxes[$box].Items.Add($i)
    }
    Write-Output -InputObject $boxes -NoEnumerate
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
    $boxes = Get-PlanBox -File $file
    $total = 0; $open = 0
    $work = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $no = New-Object System.Collections.ArrayList
    foreach ($i in $file.Rows) {
        if ($i.t -cne 'item') { continue }
        $box = "$($i.mailbox)"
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
    $refused = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    try {
        if (-not $Check -and $open) {
            $Control.Now = 'the copies in the quarantine'
            $name = Get-CopyFolderName -Incident $file.Fact.incident -Plan $With.Plan -Sha256 $With.Sha256
            $run.FolderId = Find-CopyFolder -Connection $to -Mailbox $With.Quarantine -Name $name
            if (-not $run.FolderId) { throw "The quarantine has no folder $name any more: no message has a copy, so none is deleted" }
            $run.Folder = Read-CopyFolder -Connection $to -Mailbox $With.Quarantine -FolderId $run.FolderId
            $null = Register-EwsDeletion -PlanPath $With.PlanPath -Sha256 $With.Sha256 -No ([int[]]@($no)) -Refused $refused
        }
        $silent = 0; $asked = 0
        foreach ($box in @($work.Keys)) {
            if ($Control.Stop -or $Control.Lost) { break }
            $Control.Now = $box
            if ($refused[$box]) { Save-DeleteLeft -Run $run -Mailbox $box -Outcome @(foreach ($i in $work[$box]) { New-DeleteOutcome -No $i.no -Code 'Addresses' -Reason "nothing was deleted from this mailbox: $($refused[$box])" -Former $Control.Outcome[[int]$i.no] }); continue }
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
    Write-WindowsEvent -Kind DELETED -Text "$Plan. Moved to Recoverable Items $($c.Ok - $c.OnlyFound), found there without an answer of the server $($c.OnlyFound), failed $($c.Failed), unknown $($c.Unknown), moved or gone $($c.Gone), not started $($c.NotStarted). Operator $(Get-OperatorName)." -Line ([string[]]@($lines)) -Warning:($c.Ok -ne $c.Total)
}

function Get-DeleteCount {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Control)
    # onlyFound: of ok, those the server did not confirm
    [ordered]@{ total = [int]$Control.Total; ok = [int]$Control.Ok; onlyFound = [int]$Control.OnlyFound; failed = [int]$Control.Failed; unknown = [int]$Control.Unknown; gone = [int]$Control.Gone; notStarted = [int]$Control.NotStarted; noCopy = [int]$Control.Without.Count }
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
    $base = @($Fact | Where-Object { "$($_.Keep)" -ceq 'database' }).Count
    $rest = $Fact.Count - $days.Count - $base
    $text = @(
        if ($days) { "in $(Format-Count $days.Count mailbox) until about $($Now.ToLocalTime().AddDays($days[0]).ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)) or later" }
        if ($base) { "in $(Format-Count $base mailbox) for the time set on the database, which the role of an operator does not show" }
        if ($rest) { "in $(Format-Count $rest mailbox) for a time that was not read" }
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
        # What the client would refuse in the run stands here, before anything is confirmed
        try {
            $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No
            $facts = @(foreach ($a in $names) { if ($may.Fact[$a]) { $may.Fact[$a] } })
            $not = @($names | Where-Object { $may.Refused.ContainsKey($_) } | Sort-Object)
            $hold = @($facts | Where-Object { $_.Hold -eq 'yes' }).Count
            $dark = @($facts | Where-Object { $_.Hold -eq 'not known' }).Count
            if ($not) { & $say 'Mailboxes' $(if ($not.Count -eq $names.Count) { 'Stop' } else { 'Unknown' }) "nothing is deleted from $(Format-Count $not.Count mailbox). $($not[0]): $($may.Refused[$not[0]])" }
            if ($may.Lost) { & $say 'Former quarantine' Note "$($may.Lost -join ', '): no mailbox has this address any more. If the mailbox still exists under another address, it is not recognized as a former quarantine" }
            if ($hold) { & $say 'On hold' Note "$(Format-Count $hold mailbox): the message goes from the mailbox, the hold copy stays" }
            if ($dark) { & $say 'On hold, not known' Note "$(Format-Count $dark mailbox): Exchange did not say whether $(if ($dark -eq 1) { 'it is' } else { 'they are' }) on hold" }
            if ($facts) { & $say 'Can be undone' Ok (Get-KeepText -Fact $facts) }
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
    # After an erasing a check has the number of the last run, and so has what it finds out on its way
    $after = $Story.Erase -and ($what -cin 'INTENT Verify', 'RESULT Verify', 'VERIFY' -or ($Story.Checking -and $what -cin 'INTENT Check', 'RESULT Check'))
    if ($e.run -ne $Story.Copy.Run -or ($e.run -ne $Story.Delete.Run -and -not $after)) { return "entry $($e.n) of the journal belongs to a deletion that nobody has confirmed" }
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
                if ($what -ceq 'RESULT Delete') { $o.intent = $o.outcome -cne 'FAILED' }
                $o.looked = $i.looked -eq $true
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
        nothing is unknown, nothing similar and no other copy is there, nothing was left out, and every
        deleted message was found in Recoverable Items or looked for in all mailboxes.
    .PARAMETER Count
        Get-DeleteCount.
    .PARAMETER Phase
        Deleting, Looking (Check unknown), Verifying or Ended.
    .PARAMETER Unlooked
        Get-DeleteUnlooked: Continue comes after Check unknown.
    .PARAMETER Verify
        Get-VerifyCount of the last check, nothing without one.
    .PARAMETER Read
        While it verifies: how many mailboxes were read. Look: what it does after that (Find-OpenMessage).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [ValidateSet('Deleting', 'Looking', 'Verifying', 'Ended')][string]$Phase = 'Ended', [switch]$Stopping, [int]$Unlooked, $Verify, [int]$Read, [int]$Asked, $Look, [string]$Damage)
    $r = [PSCustomObject]@{ State = ''; Text = ''; Level = 'Warning'; CanStop = $false; CanCheck = $false; CanContinue = $false; ContinueText = 'Continue'; CanVerify = $false; VerifyText = 'Check again'; CanShowSimilar = $false }
    $c = $Count
    if ($Phase -ne 'Ended') {
        $r.Level = 'Working'; $r.CanStop = -not $Stopping
        switch ($Phase) {
            'Deleting' { $r.State = 'Deleting'; $r.Text = "$(if ($Stopping) { 'Stopping after the batch at hand. ' })Deleted $($c.ok - [int]$c.onlyFound) of $($c.total)$(if ($c.onlyFound) { ", $($c.onlyFound) found in Recoverable Items" })" }
            'Looking' { $r.State = 'Deleting'; $r.Text = "Looking for $(Format-Count $c.unknown message) without a known outcome in the mailboxes" }
            'Verifying' {
                $r.State = 'Verifying'
                $what = if (-not $Look) { "$Read of $(Format-Count $Asked mailbox)" } elseif ($Look.Kind -eq 'Own') { "looking for the messages of the plan in their own mailboxes, $($Look.Done) of $($Look.Total)" } else { "looking for $($Look.Ids) $(if ($Look.Ids -eq 1) { 'MessageId' } else { 'MessageIds' }) in all mailboxes, $($Look.Done) of $($Look.Total)" }
                $r.Text = "$(if ($Stopping) { 'Stopping. ' })Checking again: $what"
            }
        }
        return $r
    }
    if ($Damage) { $r.State = 'Not known'; $r.Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged'; return $r }
    $open = $c.failed + $c.notStarted
    $sure = $c.ok - [int]$c.onlyFound
    $r.CanCheck = $c.unknown -gt 0
    $r.CanContinue = $open -gt 0 -and $Unlooked -eq 0
    $r.CanVerify = $true
    $v = $Verify
    if (-not $v) {
        $r.State = 'Interrupted'
        $r.Text = "Interrupted: $sure deleted, $(if ($c.onlyFound) { "$($c.onlyFound) found in Recoverable Items, " })$($c.notStarted) not started, $($c.unknown) unknown$(if ($c.failed) { ", $($c.failed) failed" })$(if ($c.gone) { ", $($c.gone) not at their place" })$(if (-not $c.notStarted -and -not $c.unknown) { '. The mailboxes were not checked again yet' })"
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
    $far = if ($v.notSought) { ". $(Format-Count $v.notSought 'deleted message') could not be looked for in other mailboxes" }
    if ($v.similar) { $r.State = 'Done, similar left'; $r.Text = "0 left. $(Format-Count $v.similar message) with a similar MessageId $(if ($v.similar -eq 1) { 'was' } else { 'were' }) not touched$far"; return $r }
    if ($v.copies) { $r.State = 'Done, copies left'; $r.Level = ''; $r.Text = "0 left. $(Format-Count $v.copies message) in folders of quarantine copies $(if ($v.copies -eq 1) { 'was' } else { 'were' }) not touched$(if ($v.leftOut) { ". $(Format-Count $v.leftOut mailbox) $(if ($v.leftOut -eq 1) { 'was' } else { 'were' }) left out by the operator" })$far"; return $r }
    if ($v.leftOut) { $r.State = 'Done, partial scope'; $r.Level = ''; $r.Text = "0 left in the checked mailboxes. $(Format-Count $v.leftOut mailbox) $(if ($v.leftOut -eq 1) { 'was' } else { 'were' }) left out by the operator$far"; return $r }
    if ($far) { $r.State = 'Done, not all looked for'; $r.Level = ''; $r.Text = "0 left where they were$far"; return $r }
    $r.State = 'Done'; $r.Level = 'Ok'; $r.Text = "$(@(if ($sure -or -not $c.onlyFound) { "Removed: $(Format-Count $sure message) from $(Format-Count $v.removedIn mailbox)" }; if ($c.onlyFound) { "$(Format-Count $c.onlyFound message) found in Recoverable Items" }) -join ', '), 0 left"
    $r
}

function Get-DeleteDetail {
    # The lines below the state: what is left and why, what is on hold, and where the messages are.
    # Off: the plan was changed, and no step can be pressed
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, $Verify, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][string]$Folder, [string]$Unit, [switch]$Off)
    $c = $Count; $v = $Verify
    $many = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    $time = { param($t, $Form = 'yyyy-MM-dd HH:mm') $t = ConvertTo-UtcTime $t; if ($t) { $t.ToLocalTime().ToString($Form, [cultureinfo]::InvariantCulture) } }
    if ($v) {
        # Green is a word about this time and these mailboxes only
        $from = & $time $v.from; $to = & $time $v.to
        # The same day is named once
        if ($from -and "$to".Substring(0, 10) -ceq $from.Substring(0, 10)) { $to = & $time $v.to 'HH:mm' }
        "Checked$(if ($from) { " from $from to $to" }): $($v.read) of $(Format-Count $v.scope mailbox) $(if ($Unit) { "in $Unit" } else { 'of the organization' }), with their archives. Not in it: the quarantine and public folders"
        if ($v.notAsked) { "The other mailboxes were not searched for $(Format-Count $v.notAsked message) by the MessageId: that is done for at most $script:VerifyMostIds different ones" }
        if ($v.notSought) { "$(Format-Count $v.notSought 'deleted message') $(& $many $v.notSought 'is' 'are') in no part of $(& $many $v.notSought 'its' 'their') mailbox any more: purged, or put back and moved to somebody else. $(& $many $v.notSought 'It' 'They') could not be looked for in the other mailboxes: the MessageId is missing, cut off or too short, or there were more than $script:VerifyMostIds" }
        if ($v.tooShort) { "$(Format-Count $v.tooShort message) $(& $many $v.tooShort 'has' 'have') a MessageId that is too short to be looked for in other mailboxes" }
        if ($v.added) { "$(Format-Count $v.added mailbox) $(& $many $v.added 'has' 'have') come since the search, $([int]$v.addedRead) of them $(& $many ([int]$v.addedRead) 'was' 'were') checked too" }
    }
    if ($c.failed) { "$(Format-Count $c.failed message) $(& $many $c.failed 'was' 'were') not deleted, the reason is in the list of the messages" }
    if ($c.notStarted -and $v) { "$(Format-Count $c.notStarted message) $(& $many $c.notStarted 'was' 'were') not started" }
    if ($c.onlyFound) { "$(Format-Count $c.onlyFound message) $(& $many $c.onlyFound 'lies' 'lie') in Recoverable Items, but the server did not confirm that this program put $(& $many $c.onlyFound 'it' 'them') there" }
    if ($c.unknown -and $v) { "What became of $(Format-Count $c.unknown message) is not known$(if (-not $Off) { ': press Check unknown' })" }
    if ($c.noCopy) { "$(Format-Count $c.noCopy message) $(& $many $c.noCopy 'has' 'have') no proven copy and $(& $many $c.noCopy 'was' 'were') not deleted$(if ($v.noCopyGone) { ". $($v.noCopyGone) of them $(& $many $v.noCopyGone 'is' 'are') not in the mailbox any more: moved or deleted by somebody else" })" }
    if ($v) {
        if ($v.fresh) { "$(Format-Count $v.fresh message) $(& $many $v.fresh 'is' 'are') new: $(& $many $v.fresh 'it is' 'they are') not in the plan. Search again for a new plan" }
        if ($v.moved) { "$(Format-Count $v.moved message) of the plan $(& $many $v.moved 'was' 'were') moved or put back since. Search again for a new plan" }
        if ($v.heldBack) { "$(Format-Count $v.heldBack message) $(& $many $v.heldBack 'was' 'were') held back by the plan and $(& $many $v.heldBack 'is' 'are') still there. No plan of this program deletes $(& $many $v.heldBack 'it' 'them'): Show messages of the plan names the reason. Is $(& $many $v.heldBack 'it' 'one of them') dangerous, let its owner or an administrator remove it$(if (-not $Off) { ', then press Check again' }). Is $(& $many $v.heldBack 'it' 'it') to stay, press Close incident" }
        if ($v.leftOut) { "$(Format-Count $v.leftOut mailbox) left out by the operator, not checked" }
        if ($v.copies) { "$(Format-Count $v.copies message) in folders of quarantine copies, not touched" }
        if ($v.similar) { "$(Format-Count $v.similar message) with a similar MessageId, not touched" }
    }
    if ($c.gone) { "$(Format-Count $c.gone message) $(& $many $c.gone 'was' 'were') moved or deleted by somebody else" }
    if ($c.ok) {
        # One that was only found there is not called deleted
        $all = if ($c.onlyFound) { "$(Format-Count $c.ok message) ($($c.ok - $c.onlyFound) deleted, $($c.onlyFound) not confirmed)" } else { Format-Count $c.ok 'deleted message' }
        if ($v.onHold) { "$(if ($c.onlyFound) { 'Not in the folders of the mailbox' } else { 'Removed from the mailbox' }), the hold copy stays: $(Format-Count $v.onHold mailbox)" }
        if ($v.holdNotKnown) { "Whether a hold copy stays is not known: $(Format-Count $v.holdNotKnown mailbox)" }
        if (-not $v) { "Whether $(if ($c.onlyFound) { 'these' } else { 'the deleted' }) messages are still in Recoverable Items was not checked yet" }
        else {
            if ($v.inBin) { "Users can still recover $($v.inBin) of ${all}: the check has found $(& $many $v.inBin 'it' 'them') in Recoverable Items" }
            if ($v.inPurges) { "$($v.inPurges) of $all $(& $many $v.inPurges 'lies' 'lie') in the part of Recoverable Items that users do not see: only an administrator can recover $(& $many $v.inPurges 'it' 'them')" }
            if ($v.erased) { "$($v.erased) of $all $(& $many $v.erased 'was' 'were') erased for good by this program and $(& $many $v.erased 'is' 'are') in no part of Recoverable Items any more" }
            if ($v.purged) { "$($v.purged) of $all $(& $many $v.purged 'is' 'are') not in Recoverable Items any more: deleted by this program, purged since" }
            if ($v.away) { "$($v.away) of $all $(& $many $v.away 'is' 'are') not in Recoverable Items any more, and where $(& $many $v.away 'it is' 'they are') is not known: purged, or put back and moved to somebody else" }
            $none = $c.ok - $v.inBin - $v.inPurges - [int]$v.purged - [int]$v.away - [int]$v.notSought - [int]$v.erased
            if ($none -gt 0) { "$none of $all $(& $many $none 'was' 'were') not found in Recoverable Items$(if ($v.notRead) { ', and not every mailbox was read' })" }
        }
        "$(if (-not $Off) { 'To bring messages back press Restore. ' })The copies are in $Quarantine, folder $Folder"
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
            RowKey = "$no"; No = $no; Mailbox = "$($i.mailbox)"; Folder = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Outcome = $(if ($none) { 'stays, no proven copy' } elseif ($what -ceq 'OK' -and $o.code -ceq $script:OnlyFound) { 'in Recoverable Items' } else { $words[$what] })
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
    & $row 'Deleted' ($c.Ok - $c.OnlyFound)
    if ($c.OnlyFound) { & $row 'In Recoverable Items, not confirmed' $c.OnlyFound }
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
        if ($v.added) { & $row 'Mailboxes new since the search' $v.added }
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
        $row | Add-Member -NotePropertyMembers ([ordered]@{ Deleted = $(if (-not $proven) { 'NO COPY' } elseif ($o.outcome -ceq 'OK' -and $o.code -ceq $script:OnlyFound) { 'NOT CONFIRMED' } elseif ($o) { $o.outcome } else { 'NOT STARTED' }); DeletedReason = "$($o.reason)"; DeletedCode = "$($o.code)" })
        $row
    }
}
