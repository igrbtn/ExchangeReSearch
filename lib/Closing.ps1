#Requires -Version 5.1
<#
.SYNOPSIS
    Close an incident that cannot become green: who, when, why, and what was open at that time.
.DESCRIPTION
    docs/design.md, section 3. A mailbox may be gone for good, or a message without a MessageId.
    Then no check ever says that nothing is left, and the operator ends the incident with a reason.
    The state is grey and never becomes green. Closing deletes nothing and moves nothing. What is not
    known has to be looked for first (Check unknown). Is it still not known after that, the incident
    can be closed and says how many messages those are.
#>

$script:CloseLeast = 5
$script:CloseMost = 1000

function Get-NeverLooked {
    # Messages without a known outcome that Check unknown has not asked for yet. at: from 2.0.0-alpha6
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    if (-not $Control.Unknown) { return 0 }
    $n = 0
    foreach ($o in (Get-CopyOutcome -Control $Control).Values) { if ($o.outcome -ceq 'UNKNOWN' -and -not $o.looked -and -not $o.at) { $n++ } }
    $n
}

function Get-TakeOffBar {
    # Why an incident must not be taken off the list, or nothing: what was begun in the mailboxes and is not
    # finished has to stay in sight until somebody closes it with a reason. Story: Get-IncidentStory
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story)
    if (-not $Story.Delete -or $Story.ClosedNow) { return }
    $view = Get-StoryView -Story $Story -Check
    if ($view.Open) { "messages of it were deleted, or may have been, and it is not finished ($($view.Text)). Open it and press Close incident" }
}

function Get-RestoreWait {
    # Messages of a restore and of an erasing that Check unknown has to look for before anything is put back.
    # An incident is not closed before that either: Check unknown does not work in a closed one, and Restore,
    # the only thing left to do there, would wait for it for ever
    [CmdletBinding()]
    param([hashtable]$Restore, [hashtable]$Erase)
    $n = [ordered]@{ Restore = 0; Erase = 0 }
    if ($Restore) { $n.Restore = (Get-RestoreCount -Control $Restore).unlooked }
    if ($Erase) { foreach ($o in (Get-CopyOutcome -Control $Erase).Values) { if (-not $o.looked -and ($o.outcome -ceq 'UNKNOWN' -or $o.code -ceq $script:EraseNotRead)) { $n.Erase++ } } }
    [PSCustomObject]$n
}

function Get-CloseOpen {
    <#
    .SYNOPSIS
        What is open in an incident now, as numbers: of the deletion, of the last check and of the
        restore and the erasing. checked: the mailboxes were checked again after the last deletion and no restore came after it.
    .PARAMETER Copy
        Get-CopyCount, when nothing was deleted yet. Delete: Get-DeleteCount. Verify: numbers of the last
        check. Restore: Get-RestoreCount. Erase: Get-EraseCount. Held: messages that the plan held back. Unusable: which file of
        the incident cannot be used.
    #>
    [CmdletBinding()]
    param($Copy, $Delete, $Verify, $Restore, $Erase, [int]$Held, [string]$Unusable)
    $d = $Delete; $v = $Verify; $r = $Restore; $e = $Erase
    [ordered]@{
        deletion = [bool]$d; checked = [bool]$v -and -not $r; restored = [bool]$r
        copyUnknown = [int]$(if (-not $d) { $Copy.unknown }); copied = [int]$(if (-not $d) { $Copy.ok })
        deleted = [int]$d.ok - [int]$d.onlyFound; onlyFound = [int]$d.onlyFound; unknown = [int]$d.unknown; failed = [int]$d.failed; notStarted = [int]$d.notStarted; gone = [int]$d.gone; noCopy = [int]$d.noCopy
        left = [int]$v.left; leftIn = [int]$v.leftIn; notRead = [int]$v.notRead; leftOut = [int]$v.leftOut; notSought = [int]$v.notSought; similar = [int]$v.similar; copies = [int]$v.copies; doubt = [bool]$v.doubt
        restoredOk = [int]$r.ok; restoreUnknown = [int]$r.unknown; restoreNotRead = [int]$r.notRead; restoreFailed = [int]$r.failed + [int]$r.gone; restoreNotStarted = [int]$r.notStarted; restoreThere = [int]$r.there; restoreOdd = [int]$r.odd
        erased = [int]$e.sure; eraseNotSaid = [int]$e.notSaid; eraseUnknown = [int]$e.unknown; eraseNotRead = [int]$e.notRead; eraseFailed = [int]$e.failed; eraseNotStarted = [int]$e.notStarted; eraseElse = [int]$e.purged + [int]$e.back + [int]$e.gone; eraseSeen = [int]$e.seen; eraseKept = [int]$e.kept; eraseTwin = [int]$e.twin
        held = $Held; unusable = $Unusable
    }
}

function Get-CloseText {
    # What was open, in words: a list. That nothing was only when every number is 0 and a check came last
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Open)
    $o = $Open
    $is = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    $all = @(
        if ($o.unusable) { "$($o.unusable)" }
        if (-not $o.deletion) { "nothing was deleted$(if ($o.copyUnknown) { ", whether $(Format-Count $o.copyUnknown message) $(& $is $o.copyUnknown 'was' 'were') copied is not known" })" }
        if ($o.left) { "$(Format-Count $o.left message) left in $(Format-Count $o.leftIn mailbox)" }
        if ($o.unknown) { "what became of $(Format-Count $o.unknown message) is not known" }
        if ($o.failed) { "$(Format-Count $o.failed message) not deleted" }
        if ($o.notStarted) { "$(Format-Count $o.notStarted message) not started" }
        if ($o.noCopy) { "$(Format-Count $o.noCopy message) not deleted without a proven copy" }
        if ($o.gone) { "$(Format-Count $o.gone message) moved or deleted by others" }
        if ($o.held) { "$(Format-Count $o.held message) held back by the plan" }
        if ($o.onlyFound) { "$(Format-Count $o.onlyFound message) only found in Recoverable Items" }
        if ($o.notRead) { "$(Format-Count $o.notRead mailbox) could not be checked" }
        if ($o.leftOut) { "$(Format-Count $o.leftOut mailbox) left out by the operator" }
        if ($o.doubt) { 'the list of the mailboxes may not be complete' }
        if ($o.notSought) { "$(Format-Count $o.notSought 'deleted message') could not be looked for in other mailboxes" }
        if ($o.similar) { "$(Format-Count $o.similar 'similar message') not touched" }
        if ($o.copies) { "$(Format-Count $o.copies message) in folders of quarantine copies" }
        if ($o.restoredOk) { "$(Format-Count $o.restoredOk message) put back into the mailboxes" }
        if ($o.restoreThere) { "$(Format-Count $o.restoreThere message) back before the restore" }
        if ($o.restoreOdd) { "$(Format-Count $o.restoreOdd 'restored message') not where or not as often as expected" }
        if ($o.restoreUnknown) { "whether $(Format-Count $o.restoreUnknown message) $(& $is $o.restoreUnknown 'was' 'were') restored is not known" }
        if ($o.restoreNotRead) { "$(Format-Count $o.restoreNotRead 'restored message') not read again" }
        if ($o.restoreFailed) { "$(Format-Count $o.restoreFailed message) not restored" }
        if ($o.restoreNotStarted) { "$(Format-Count $o.restoreNotStarted message) not started to be restored" }
        if ($o.erased) { "$(Format-Count $o.erased message) erased for good" }
        if ($o.eraseNotSaid) { "$(Format-Count $o.eraseNotSaid message) gone without an answer of the server to the erasing" }
        if ($o.eraseUnknown) { "whether $(Format-Count $o.eraseUnknown message) $(& $is $o.eraseUnknown 'was' 'were') erased is not known" }
        if ($o.eraseNotRead) { "$(Format-Count $o.eraseNotRead 'erased message') not read again" }
        if ($o.eraseSeen) { "$(Format-Count $o.eraseSeen 'erased message') seen again" }
        if ($o.eraseElse) { "$(Format-Count $o.eraseElse message) purged, put back or gone before the erasing" }
        if ($o.eraseFailed) { "$(Format-Count $o.eraseFailed message) not erased" }
        if ($o.eraseNotStarted) { "$(Format-Count $o.eraseNotStarted message) not started to be erased" }
        if ($o.eraseKept) { "copies of $(Format-Count $o.eraseKept message) stay for an administrator" }
        if ($o.eraseTwin) { "of $(Format-Count $o.eraseTwin message) users can recover one from before the incident" }
        if ($o.deletion -and -not $o.checked) { if ($o.restored) { 'the mailboxes were not checked after the restore' } else { 'the mailboxes were not checked again' } }
    )
    if ($all) { $all -join ', ' } else { 'nothing was open' }
}

function Get-CloseReason {
    # Why an incident cannot be closed now, or nothing. Unlooked: messages that Check unknown has not looked for
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$State, [switch]$Running, [int]$Unlooked, [string]$Damage)
    if ($Damage) { return "it can only be looked at: $Damage" }
    if ($Running) { return 'something is still running. Press Stop first, and wait for its end' }
    if ($Unlooked) { return "what became of $(Format-Count $Unlooked message) is not known. Press Check unknown first. What is still not known after that does not keep it from being closed" }
    if ($State -in 'Done', 'Restored', 'Closed' -or $State -cin $script:EraseDone) { return 'it is finished already' }
}

function Test-CloseText {
    # What is wrong with the reason the operator has typed, or nothing
    [CmdletBinding()]
    param([string]$Text)
    $t = "$Text".Trim()
    if ($t.Length -lt $script:CloseLeast) { return "Type the reason, at least $script:CloseLeast characters" }
    if ($t.Length -gt $script:CloseMost) { return "The reason has $($t.Length) characters, at most $script:CloseMost are kept" }
    foreach ($c in $t.ToCharArray()) { if ([char]::IsControl($c)) { return 'The reason has a control character in it, such as a line break or a tab' }; if ([char]::GetUnicodeCategory($c) -eq 'Format') { return 'The reason has a character in it that nobody sees. Type it again' } }
}

function Get-ClosedState {
    # State, Text and Level of a closed incident, from the entry CONCLUDED of its journal. Never green
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Entry)
    [PSCustomObject]@{ State = 'Closed'; Text = "Closed by $($Entry.operator): $(Get-CloseText -Open $Entry.open)"; Level = '' }
}

function Get-ClosedDetail {
    # The lines below it: when, why, and that nothing more was done
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Entry)
    $at = ConvertTo-UtcTime $Entry.at
    "Closed at $(Format-LocalTime $at) by $($Entry.operator) on $($Entry.computer). Reason: $($Entry.reason)"
    "Before that: $($Entry.text)"
    'Closing has deleted nothing and moved nothing. It is no proof that the message is gone'
}
