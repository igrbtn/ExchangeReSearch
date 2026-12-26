#Requires -Version 5.1
<#
.SYNOPSIS
    Erase messages that a plan has deleted out of Recoverable Items for good, and say of each what
    became of it.
.DESCRIPTION
    docs/design.md, section 5. It is the second of two steps: a message goes to Recoverable Items first
    (lib/Deletion.ps1), and only from there it is erased. All of this has to be so at that moment: this
    incident has deleted it, all mailboxes were checked after that and not long ago, the operator has
    chosen it, it is in no folder of its mailbox, exactly one message in Recoverable Items has its
    SearchKey and MessageId, its content is the content of its proven copy, and that copy was read from
    the quarantine again.
    What is going to be erased stands in the journal before it is sent, the outcome after it. A request
    is sent once. When its answer is lost, its messages are UNKNOWN and nothing more is begun. Afterwards
    the mailbox is read again, and only that reading says what users or an administrator can still bring
    back. Nothing is ever taken out of the quarantine.
#>

# Answers after which the server has erased nothing and will not
$script:EraseRefused = '^Error(AccessDenied|ImpersonateUserDenied|ImpersonationDenied|ImpersonationFailed|ItemNotFound|CannotDeleteObject|NonExistentMailbox|MissingEmailAddress|InvalidSmtpAddress|ServerBusy|SchemaValidation|InvalidRequest|InvalidId\w*)\z'
# Codes of an outcome OK: erased but not read again yet, gone without an answer of the server, and seen
# again in a place where users reach it
$script:EraseNotRead = 'NotRead'
$script:EraseNotSaid = 'NotConfirmed'
$script:EraseSeen = 'SeenAgain'
# Codes of MOVED OR GONE: somebody else has purged it, or put it back
$script:ErasePurged = 'Purged'
$script:EraseBack = 'PutBack'
# States after which nothing is left to do
$script:EraseDone = 'Erased', 'Erased, copies stay'

# --- When it is not offered --------------------------------------------------

function Get-UnreadMailbox {
    # The mailboxes the last check could not read, with the reason. Row: of its file. Nothing when they
    # are not as many as the check has counted: then nobody knows which ones
    [CmdletBinding()]
    param([AllowEmptyCollection()][array]$Row = @(), [int]$Count)
    $by = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $Row) { if ("$($m.reason)" -cmatch '(?:\A|; )not checked: (.+)') { $by["$($m.address)"] = $Matches[1] } }
    if ($by.Count -eq $Count) { $by }
}

function Read-UnreadMailbox {
    # Get-UnreadMailbox of the last check of an incident, from its file
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story)
    $n = [int]$Story.Verify.counts.notRead
    $row = @()
    if ($n) { try { $row = (Read-IncidentFile -Path (Join-Path $Story.Path (Split-Path "$($Story.Verify.file)" -Leaf)) -Kind 'verify' -Sha256 "$($Story.Verify.sha256)").Rows } catch { return } }
    Get-UnreadMailbox -Row $row -Count $n
}

function Get-EraseStop {
    <#
    .SYNOPSIS
        Why nothing of this incident is erased now, or nothing: everything its journal and the clock
        say. The window asks before the question, and the client asks again before the first request.
    .DESCRIPTION
        The last check has to be no older than a plan may be (the hours of the settings): what was moved or
        came since then is not known. The files of the plan, the copies and that check have to be the ones
        the journal names. What concerns one mailbox only does not hold up the others: Get-EraseHeld.
    .PARAMETER Fault
        Get-StoryFault, when the caller has it. Unread: Get-UnreadMailbox of the last check, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, $Fault, [AllowNull()]$Unread, [int]$Hours, [datetime]$Now = [datetime]::UtcNow)
    if (-not $Hours) { $Hours = [int](Get-AppSettings).SearchValidHours }
    if (-not $Story.Delete) { return 'nothing was deleted by this plan' }
    if ($Story.ClosedNow) { return 'the incident is closed' }
    if (-not $Fault) { $Fault = Get-StoryFault -Story $Story }
    if ($Fault.Broken) { return $Fault.Broken }
    # The page asks this again and again: a pipeline over thousands of messages takes too long
    $dark = { param($Of, $Code) $n = 0; foreach ($o in $Of.Outcome.Values) { if (-not $o.looked -and -not $o.at -and ($o.outcome -ceq 'UNKNOWN' -or ($Code -and $o.code -ceq $Code -and $o.outcome -ceq 'OK'))) { $n++ } }; $n }
    $d = & $dark $Story.Delete
    if ($d) { return "what became of $(Format-Count $d message) of the deletion is not known. Press Check unknown first" }
    $u = & $dark $Story.Restore $script:RestoreNotRead
    if ($u) { return "whether $(Format-Count $u message) $(if ($u -eq 1) { 'was' } else { 'were' }) restored is not known. Press Check unknown first" }
    $u = & $dark $Story.Erase
    if ($u) { return "whether $(Format-Count $u message) $(if ($u -eq 1) { 'was' } else { 'were' }) erased is not known. Press Check unknown first" }
    # After a restore this plan checks nothing any more
    $again = if ($Story.Restore) { 'After a restore this plan cannot be checked again: Exchange removes the messages when their time in Recoverable Items is over' } else { 'Press Check again first' }
    if ($Fault.Lost) { return "$($Fault.Lost). $again" }
    $v = $Story.Verify.counts
    if (-not $v) { return "the mailboxes were not checked after the deletion. $again" }
    if ($v.doubt) { return "the last check is not complete: the list of the mailboxes may not be complete. $again" }
    if ($v.notRead -and ($null -eq $Unread -or $Unread.Count -ne $v.notRead)) { return "the last check is not complete: $(Format-Count $v.notRead mailbox) could not be checked, and which $(if ($v.notRead -eq 1) { 'one' } else { 'ones' }) is not known. $again" }
    $to = ConvertTo-UtcTime $v.to
    $sec = if ($to) { ($Now.ToUniversalTime() - $to).TotalSeconds }
    if ($null -eq $sec -or $sec -lt -$script:PlanClockSec) { return "how old the last check is cannot be told: the clock of this computer was changed. $again" }
    if ($sec -gt $Hours * 3600) { return "the last check is $(Format-Age $sec) old, more than the $(Format-Count $Hours hour) of the settings. $again" }
}

function Get-EraseHeld {
    <#
    .SYNOPSIS
        Mailboxes that nothing is erased from now, although others may be: by the address Text, the reason,
        and Messages, how many could be erased there otherwise. Those the last check could not read, and
        those with a message whose outcome is still not known after Check unknown.
    .PARAMETER Story
        As in Get-EraseStop. Item: rows of the plan, or the items of the page, which have no t. Unread: Get-UnreadMailbox of the last check.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Item, [AllowNull()]$Unread)
    $held = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $dark = @{}
    $wiped = if ($Story.Erase) { $Story.Erase.Outcome } else { @{} }
    $back = if ($Story.Restore) { $Story.Restore.Outcome } else { @{} }
    foreach ($o in $Story.Delete.Outcome.Values) { if ($o.outcome -ceq 'UNKNOWN') { $dark[[int]$o.no] = 'deleted' } }
    foreach ($o in $back.Values) { if ($o.outcome -ceq 'UNKNOWN' -or ($o.outcome -ceq 'OK' -and $o.code -ceq $script:RestoreNotRead)) { $dark[[int]$o.no] = 'restored' } }
    foreach ($o in $wiped.Values) { if ($o.outcome -ceq 'UNKNOWN') { $dark[[int]$o.no] = 'erased' } }
    if ($dark.Count -or $Unread.Count) {
        $why = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($box in $Unread.Keys) { $why[$box] = "the last check could not read it: $($Unread[$box])" }
        if ($dark.Count) { foreach ($i in $Item) { if ($i.t -cin $null, 'item' -and $dark[[int]$i.no] -and -not $why["$($i.mailbox)"]) { $why["$($i.mailbox)"] = "whether a message in it was $($dark[[int]$i.no]) is not known" } } }
        foreach ($i in $Item) {
            if ($i.t -cnotin $null, 'item') { continue }
            $text = $why["$($i.mailbox)"]
            $no = [int]$i.no
            if (-not $text -or "$($Story.Delete.Outcome[$no].outcome)" -cne 'OK' -or -not (Test-EraseOpen -Outcome $wiped[$no]) -or -not (Test-EraseOpen -Outcome $back[$no])) { continue }
            if (-not $held["$($i.mailbox)"]) { $held["$($i.mailbox)"] = [PSCustomObject]@{ Text = $text; Messages = 0 } }
            $held["$($i.mailbox)"].Messages++
        }
    }
    $held
}

function Get-HeldText {
    # Get-EraseHeld in one line, or nothing. The first ones are named
    [CmdletBinding()]
    param([AllowNull()]$Held, [int]$Most = 5)
    if (-not $Held.Count) { return }
    $n = 0
    foreach ($h in $Held.Values) { $n += $h.Messages }
    $names = @($Held.Keys | Sort-Object)
    "$(Format-Count $n message) of $(Format-Count $names.Count mailbox) $(if ($n -eq 1) { 'is' } else { 'are' }) left out and not erased now. $(@($names | Select-Object -First $Most | ForEach-Object { "${_}: $($Held[$_].Text)" }) -join '. ')$(if ($names.Count -gt $Most) { ". And $($names.Count - $Most) more" })"
}

# --- Outcomes ----------------------------------------------------------------

function New-EraseOutcome {
    <#
    .SYNOPSIS
        What became of one message that was to be erased. read: its mailbox was read after that, and then
        kept: how many of it lie where only an administrator reaches them, twin: how many the same ones lie
        there from before the incident, where users reach them. looked: Check unknown has asked for it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Outcome = 'NOT STARTED', [string]$Code, [string]$Reason, $Former, $Place)
    [PSCustomObject][ordered]@{
        no = $No; outcome = $Outcome; code = $Code; reason = $Reason; at = ''; looked = $false; intent = $Former.intent -eq $true
        read = [bool]($Place -and -not $Place.Error); kept = [int]$Place.Kept; twin = [int]$Place.Twin; bad = @(); extra = @(); proof = ''
    }
}

function New-EraseControl {
    # What the job shares with the window, for the messages that were chosen: New-RestoreControl
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Chosen, [hashtable]$Outcome = @{})
    New-RestoreControl -Chosen $Chosen -Outcome $Outcome
}

function Get-EraseCount {
    <#
    .SYNOPSIS
        What became of the messages, one by one: the page, the list, the report, the closing, the restore
        and the operator log all take their numbers from here.
    .DESCRIPTION
        Of the messages chosen to be erased and not put back by this incident (total): ok, gone from where
        users reach them: of them sure, confirmed by the server, read again and not seen, notSaid without an answer of
        the server, notRead not looked at again, seen seen again. purged: somebody else had done it, back:
        somebody else has put it back, gone: it is nowhere, failed, unknown (unlooked: Check unknown has not
        asked for it yet), notStarted.
        By the reading after it: kept: messages of which something stays for an administrator, twin: messages with
        the same one from before the incident, empty: neither, cannot: users find none in Recoverable Items.
        Of all deleted ones: stay: not chosen, restored: put back by this incident, lost: its restore did not
        find them, restoreUnknown, and restoreOpen: the restore has not finished with them, and nobody has erased them.
    .PARAMETER Deleted
        Outcomes of the deletion. Restored: the control of the restore (New-RestoreControl), or null: a caller
        that forgot it would count a message as not erased that is in the mailbox again.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [hashtable]$Deleted, [Parameter(Mandatory)][AllowNull()][hashtable]$Restored)
    $n = [ordered]@{ total = 0; ok = 0; sure = 0; notSaid = 0; notRead = 0; seen = 0; purged = 0; back = 0; gone = 0; failed = 0; unknown = 0; unlooked = 0; notStarted = 0; kept = 0; twin = 0; empty = 0; cannot = 0; stay = 0; restored = 0; lost = 0; restoreUnknown = 0; restoreOpen = 0 }
    $by = Get-CopyOutcome -Control $Control
    $again = if ($Restored) { Get-CopyOutcome -Control $Restored } else { @{} }
    # What the restore of this incident has done with a message that was not erased. True: it is not one of the erasing
    $put = {
        param($No)
        $b = $again[$No]
        if (-not $b) { if ($Restored -and $Restored.Chosen.ContainsKey($No)) { $n.restoreOpen++ }; return $false }
        if ($b.outcome -ceq 'OK' -or $b.code -ceq $script:RestoreThere) { $n.restored++; if ($b.code -ceq $script:RestoreNotRead) { $n.restoreOpen++ }; return $true }
        if ($b.outcome -ceq 'UNKNOWN') { $n.restoreUnknown++; $n.restoreOpen++; return $true }
        if ($b.outcome -ceq 'MOVED OR GONE') { $n.lost++; return $true }
        $n.restoreOpen++
        $false
    }
    foreach ($no in $Control.Chosen.Keys) {
        $o = $by[$no]
        if ($Restored -and (Test-EraseOpen -Outcome $o) -and (& $put $no)) { continue }
        $n.total++
        if (-not $o -or $o.outcome -ceq 'NOT STARTED') { $n.notStarted++; continue }
        $away = $false
        switch -CaseSensitive ($o.outcome) {
            'OK' {
                $n.ok++
                if ($o.code -ceq $script:EraseNotRead) { $n.notRead++ } elseif ($o.code -ceq $script:EraseSeen) { $n.seen++ } else { $away = $true; if ($o.code -ceq $script:EraseNotSaid) { $n.notSaid++ } else { $n.sure++ } }
            }
            'FAILED' { $n.failed++ }
            'UNKNOWN' { $n.unknown++; if (-not $o.looked) { $n.unlooked++ } }
            'MOVED OR GONE' { if ($o.code -ceq $script:ErasePurged) { $n.purged++; $away = $true } elseif ($o.code -ceq $script:EraseBack) { $n.back++ } else { $n.gone++ } }
        }
        if (-not $away -or -not $o.read) { continue }
        if ($o.kept) { $n.kept++ }
        if ($o.twin) { $n.twin++ } else { $n.cannot++; if (-not $o.kept) { $n.empty++ } }
    }
    if ($Deleted) {
        foreach ($d in $Deleted.Values) {
            $no = [int]$d.no
            if ($d.outcome -cne 'OK' -or $Control.Chosen.ContainsKey($no)) { continue }
            if (-not $Restored -or -not (& $put $no)) { $n.stay++ }
        }
    }
    $n
}

function Get-StoryEraseCount {
    # Get-EraseCount of an incident as its journal has it, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story)
    if (-not $Story.Erase) { return }
    $of = @{ Control = (New-EraseControl -Chosen $Story.Erase.Chosen -Outcome $Story.Erase.Outcome); Deleted = $Story.Delete.Outcome; Restored = $null }
    if ($Story.Restore) { $of.Restored = New-RestoreControl -Chosen $Story.Restore.Chosen -Outcome $Story.Restore.Outcome }
    Get-EraseCount @of
}

function Join-EraseFact {
    <#
    .SYNOPSIS
        The mailboxes on hold, with single item recovery and those of which that is not known, by all
        confirmations so far: hold, single and notKnown, each a list of addresses. A later run says nothing
        about the mailboxes of an earlier one.
    #>
    [CmdletBinding()]
    param($Former, $Fact)
    $r = [ordered]@{}
    foreach ($name in 'hold', 'single', 'notKnown') {
        $set = New-Object 'System.Collections.Generic.SortedSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($f in $Former, $Fact) { foreach ($a in $f.$name) { if ("$a" -like '*@*') { $null = $set.Add("$a") } } }
        $r[$name] = [string[]]@($set)
    }
    $r
}

function Get-FactCount {
    # How many mailboxes each list of Join-EraseFact has
    param($Fact)
    @{ hold = @($Fact.hold).Count; single = @($Fact.single).Count; notKnown = @($Fact.notKnown).Count }
}

function Save-EraseOutcome {
    # The outcomes of an entry INTENT: on the disk first, then for the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][int]$Entry, [Parameter(Mandatory)][ValidateSet('Erase', 'Check')][string]$Action, [Parameter(Mandatory)][array]$Outcome)
    $lines = @(foreach ($o in $Outcome) { [ordered]@{ no = $o.no; outcome = $o.outcome; code = $o.code; reason = $o.reason; at = $o.at; looked = $o.looked; read = $o.read; kept = $o.kept; twin = $o.twin } })
    try { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $Entry; action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; items = $lines } }
    catch {
        if ($Action -ceq 'Erase') {
            # The next start will not know them either
            foreach ($o in $Outcome) { $o.outcome = 'UNKNOWN'; $o.code = 'NotWritten'; $o.looked = $false; $o.reason = "its outcome is not in the journal: $_"; Set-CopyOutcome -Control $Run.Control -Outcome $o }
        }
        throw
    }
    foreach ($o in $Outcome) { Set-CopyOutcome -Control $Run.Control -Outcome $o }
}

function Add-EraseIntent {
    # What is going to be erased, or only looked at. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][int[]]$No, [Parameter(Mandatory)][ValidateSet('Erase', 'Check')][string]$Action)
    $Run.Batch++
    Add-IncidentEntry -Incident $Run.Incident -Type INTENT -With @{ action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; mailbox = $Mailbox; items = @($No) }
}

function Save-EraseLeft {
    # Messages that are not erased now, each with its reason
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Outcome)
    if ($Outcome.Count -eq 0) { return }
    Save-EraseOutcome -Run $Run -Entry (Add-EraseIntent -Run $Run -Mailbox $Mailbox -No @($Outcome | ForEach-Object { $_.no }) -Action Check) -Action Check -Outcome $Outcome
}

function Get-EraseAnswer {
    <#
    .SYNOPSIS
        The outcome of a message by what was found of it (Find-DeletedItem), without a word of the server.
        Nothing when it lies in Recoverable Items as before. Only what this program was going to erase can
        be OK, and with a code of its own: its owner may have purged it, and left the same trace.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [Parameter(Mandatory)]$Place, $Former)
    $p = $Place
    $new = @{ No = $No; Former = $Former; Place = $p }
    if ($p.Live) { return New-EraseOutcome @new -Outcome 'MOVED OR GONE' -Code $script:EraseBack -Reason "it is in $(@($p.Live | ForEach-Object { Get-FoundPlace $_ } | Select-Object -Unique) -join ', ') again: somebody has put it back. Nothing is erased from a folder" }
    if ($p.Bin) { return }
    if ($Former.intent -eq $true) { return New-EraseOutcome @new -Outcome OK -Code $script:EraseNotSaid -Reason 'it is not where users reach it any more. The server did not confirm that this program erased it' }
    if ($p.Kept) { return New-EraseOutcome @new -Outcome 'MOVED OR GONE' -Code $script:ErasePurged -Reason 'it was purged by its owner or by Exchange already, and lies where only an administrator reaches it' }
    New-EraseOutcome @new -Outcome 'MOVED OR GONE' -Code 'Nowhere' -Reason 'it is not in Recoverable Items any more: purged by its owner, past its retention, or put back and moved to somebody else'
}

# --- The erasing -------------------------------------------------------------

function Send-Erasing {
    # Ask the server once to erase these messages for good. Returns the codes in the order of its answer
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$ItemId)
    $with = @{}
    foreach ($key in $script:EwsEraseForm.Keys) { $with[$key] = $script:EwsEraseForm[$key] }
    $request = New-EwsRequest -Name 'DeleteItem' -With $with -Mailbox $Mailbox
    $ids = Add-EwsNode $request.Operation 'm:ItemIds'
    foreach ($id in $ItemId) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $id } }
    foreach ($a in Get-EwsNode (Invoke-EwsRequest -Connection $Run.Connection -Request $request -Mailbox $Mailbox) '//m:ResponseMessages/*') {
        $code = Get-EwsText $a './m:ResponseCode'
        # Without a code it says nothing
        if (-not $code -or ($code -ceq 'NoError') -ne ($a.GetAttribute('ResponseClass') -ceq 'Success')) { $code = 'ErrorInternalServerError' }
        [PSCustomObject]@{ Code = $code; Text = "${code}: $(Get-EwsText $a './m:MessageText')" }
    }
}

function Clear-Batch {
    <#
    .SYNOPSIS
        One batch whose contents and copies were compared a moment ago: the look of the client itself, the
        entry in the journal, the erasing, the outcome of each. Returns why the server is silent, or nothing.
    .PARAMETER Ready
        no, itemId and changeKey in Recoverable Items, Item and At, when its copy was proven.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Ready)
    $c = $Run.Control
    $outcome = { param($X, $Outcome, $Code, $Reason, $Place) New-EraseOutcome -No $X.no -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$X.no] -Place $Place }
    try { $wrong = Register-EwsEraseNow -Connection $Run.Connection -Mailbox $Mailbox -Item $Ready }
    catch {
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @(foreach ($x in $Ready) { & $outcome $x $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "it could not be looked at again, so it was not erased: $($f.Text)" })
        return $(if ($quiet) { $f.Text })
    }
    $now = Get-UptimeSec
    $left = foreach ($x in $Ready) {
        $w = $wrong[[int]$x.no]
        if ($w) { & $outcome $x $(if ($w.Code -ceq 'Touched') { 'NOT STARTED' } else { 'FAILED' }) $w.Code "$($w.Text), so it was not erased" }
        elseif ($now - $x.At -gt $script:DeleteStaleSec) { $wrong[[int]$x.no] = $true; & $outcome $x 'NOT STARTED' 'TooSlow' "its copy was proven more than $script:DeleteStaleSec s before it could be erased. The server is slow: continue later" }
    }
    Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @($left)
    $go = @($Ready | Where-Object { -not $wrong[[int]$_.no] })
    if (-not $go -or $c.Stop) { return }

    $entry = Add-EraseIntent -Run $Run -Mailbox $Mailbox -No @($go | ForEach-Object { [int]$_.no }) -Action Erase
    $f = $null; $answers = @(); $lost = ''; $why = ''; $new = @()
    try { $answers = @(Send-Erasing -Run $Run -Mailbox $Mailbox -ItemId @($go | ForEach-Object { $_.itemId })) } catch { $f = Get-EwsFailure $_ }
    if ($f -and $f.Kind -ceq 'NotAllowed') {
        # The client has not sent it: something is wrong with the program or the plan, so no more of it
        $new = @(foreach ($x in $go) { & $outcome $x 'FAILED' $f.Kind $f.Text }); $lost = $f.Text
    }
    elseif ($f -and $f.Kind -ceq 'Refused' -and $f.Code -cmatch '^Error') { $new = @(foreach ($x in $go) { & $outcome $x 'FAILED' $f.Code "the server refused: $($f.Text)" }) }
    elseif ($f -and ($f.Code -cnotmatch '^Error' -or $f.Code -cmatch 'Timeout|InternalServer')) { $why = "the answer to the erasing was lost: $($f.Text)" }
    elseif (-not $f -and $answers.Count -ne $go.Count) { $why = "the server answered for $($answers.Count) of $($go.Count) messages of an erasing" }
    elseif (-not $f -and @($answers | Where-Object { $_.Code -cne 'NoError' }).Count -eq 0) { $new = @(foreach ($x in $go) { & $outcome $x 'OK' $script:EraseNotRead 'erased, and its mailbox was not read again yet' }) }
    else {
        # An answer does not say which message it is about: with an error among them each one is looked for
        $e = Get-BatchError -Failure $f -Answer $answers -Refused $script:EraseRefused
        $where = Find-DeletedItem -Run $Run -Mailbox $Mailbox -Item @($go | ForEach-Object { $_.Item })
        $new = @(foreach ($x in $go) {
            $p = $where[[int]$x.no]
            if ($p.Error) { & $outcome $x 'UNKNOWN' 'NotFound' "the server reported $($e.Code), and the mailbox could not be looked into: $($p.Error)"; $lost = "after an error in an erasing the mailbox $Mailbox could not be read"; continue }
            $o = Get-EraseAnswer -No $x.no -Place $p -Former ([PSCustomObject]@{ intent = $true })
            if ($o) { $o }
            elseif ($e.Code -cmatch $script:EraseRefused) { & $outcome $x 'FAILED' $e.Code "the server did not erase it: $($e.Text)" $p }
            else { $o = & $outcome $x 'UNKNOWN' $e.Code "it is still in Recoverable Items, but the server may still be working on it: $($e.Text)"; $o.at = Format-UtcTime ([datetime]::UtcNow); $o }
        })
    }
    if ($why) { $new = @(foreach ($x in $go) { & $outcome $x 'UNKNOWN' $(if ($f) { $f.Kind } else { 'Partial' }) "whether it was erased is not known: $why" }); $lost = $why }
    foreach ($o in $new) { $o.intent = $o.outcome -cne 'FAILED' }
    # Before the journal: whatever happens to that, nothing more is begun
    if ($lost) { $c.Lost = $lost }
    Save-EraseOutcome -Run $Run -Entry $entry -Action Erase -Outcome $new
}

function Clear-DeletedItem {
    <#
    .SYNOPSIS
        Erase these messages of one mailbox: find each, compare its content with that of its proven copy,
        read that copy from the quarantine again, erase, and read the mailbox again. Returns why the server
        is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $c = $Run.Control
    $say = { param($No, $Outcome, $Code, $Reason, $Place) New-EraseOutcome -No $No -Outcome $Outcome -Code $Code -Reason $Reason -Former $c.Outcome[[int]$No] -Place $Place }
    $left = New-Object System.Collections.ArrayList
    $todo = New-Object System.Collections.ArrayList
    $silent = ''
    $where = Find-DeletedItem -Run $Run -Mailbox $Mailbox -Item $Item
    foreach ($i in $Item) {
        $no = [int]$i.no
        $p = $where[$no]
        if ($p.Error) { $quiet = $p.Kind -in $script:SilentKinds; if ($quiet) { $silent = $p.Error }; $null = $left.Add((& $say $no $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($p.Kind) { $p.Kind } else { 'NotRead' }) "the mailbox could not be read, so it was not erased: $($p.Error)")); continue }
        # A lost request of an earlier run may have been carried out late
        $o = Get-EraseAnswer -No $no -Place $p -Former $c.Outcome[$no]
        if ($o) { $null = $left.Add($o); continue }
        if ($p.Bin.Count -gt 1) { $null = $left.Add((& $say $no 'FAILED' 'Several' "$($p.Bin.Count) messages in Recoverable Items have its MessageId and its SearchKey. Which one was deleted by this incident cannot be told, so none was erased" $p)); continue }
        if ([bool]$p.Bin[0].InArchive -ne [bool]$i.archive) { $null = $left.Add((& $say $no 'FAILED' 'OtherPlace' "it lies in Recoverable Items of the $(if ($i.archive) { 'mailbox and was in its archive' } else { 'archive and was in the mailbox' }), so somebody has moved it and it was not erased" $p)); continue }
        $null = $todo.Add(@{ Item = $i; Found = $p.Bin[0] })
    }
    Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @($left)
    if ($silent) { return $silent }
    $ready = New-Object System.Collections.ArrayList
    $bytes = 0L
    foreach ($t in $todo) {
        $no = [int]$t.Item.no
        $k = $Run.Copies[$no]
        $size = [long]$k.length
        if ($ready.Count -and ($ready.Count -ge $script:EwsMostDeletes -or $bytes + $size -gt $script:CopyUsualSize -or (Get-UptimeSec) - $ready[0].At -ge $script:DeleteFlushSec)) {
            $silent = Clear-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready)
            $ready.Clear(); $bytes = 0L
            if ($silent) { break }
        }
        # Nothing of a batch that is only being looked at is erased after Stop
        if ($c.Stop -or $c.Lost) { break }
        try { $is = Read-EwsProof -Connection (Get-CopyConnection -Connection $Run.Connection -Bytes (2 * $size)) -Mailbox $Mailbox -ItemId $t.Found.ItemId }
        catch {
            $f = Get-EwsFailure $_
            $quiet = $f.Kind -in $script:SilentKinds
            Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @(& $say $no $(if ($quiet -or $f.Code -ceq 'ErrorItemNotFound') { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "its content could not be read, so it was not erased: $($f.Text)")
            if ($quiet) { $silent = Test-MailboxSilent -Connection $Run.Connection -Mailbox $Mailbox -FolderId $t.Found.FolderId; if ($silent) { break } }
            continue
        }
        Clear-CopyMemory -Bytes $is.Length
        $source = [PSCustomObject]@{ MessageId = $k.messageId; SearchKey = $k.searchKey; Length = $k.length; Sha256 = $k.sha256; Class = $k.class; Named = $k.named }
        $wrong = Compare-EwsProof -Source $source -Copy $is
        if ($wrong) { Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @(& $say $no 'FAILED' 'Changed' "what lies in Recoverable Items is not what was deleted and copied, so it was not erased: $wrong"); continue }
        # The last one that is left after this: read it from the quarantine now
        $bad = Test-DeleteCopy -Run $Run -Item $t.Item
        if ($bad) { Save-EraseLeft -Run $Run -Mailbox $Mailbox -Outcome @(& $say $no $bad.outcome $bad.code ($bad.reason -creplace 'not deleted', 'not erased')); continue }
        $null = $ready.Add([PSCustomObject]@{ no = $no; itemId = $t.Found.ItemId; changeKey = $is.ChangeKey; Item = $t.Item; At = (Get-UptimeSec) })
        $bytes += $size
    }
    if ($ready.Count -and -not $silent -and -not $c.Stop -and -not $c.Lost) { $silent = Clear-Batch -Run $Run -Mailbox $Mailbox -Ready @($ready) }
    # Also after Stop: what was erased is looked for again
    $done = @($Item | Where-Object { $o = $c.Outcome[[int]$_.no]; $o.outcome -ceq 'OK' -and $o.code -ceq $script:EraseNotRead })
    if ($done -and -not $silent -and -not $c.Lost) { $silent = Resolve-ErasedItem -Run $Run -Mailbox $Mailbox -Item $done }
    $silent
}

function Resolve-ErasedItem {
    <#
    .SYNOPSIS
        Read a mailbox after an erasing, or for Check unknown: is anything of each message left, and who
        reaches it. Reads only. One without an answer that still lies in Recoverable Items is NOT STARTED
        only at the second look, five minutes after the first. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $c = $Run.Control
    $entry = Add-EraseIntent -Run $Run -Mailbox $Mailbox -No @($Item | ForEach-Object { [int]$_.no }) -Action Check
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
            $new.reason = "$(if ($sure) { 'erased, but the' } else { 'the' }) mailbox could not be looked into: $($p.Error)"
            if ($p.Kind -in $script:SilentKinds) { $silent = $p.Error }
            $new; continue
        }
        if ($sure) {
            # The server has confirmed the erasing
            if ($p.Live -or $p.Bin) {
                $at = @(@($p.Live) + @($p.Bin) | Where-Object { $_ } | ForEach-Object { Get-FoundPlace $_ } | Select-Object -Unique) -join ', '
                New-EraseOutcome -No $no -Outcome OK -Code $script:EraseSeen -Reason "the server has confirmed the erasing, and the same message is in $at" -Former $former -Place $p
            } else { New-EraseOutcome -No $no -Outcome OK -Former $former -Place $p }
            continue
        }
        $o = Get-EraseAnswer -No $no -Place $p -Former $former
        if ($o) { $o; continue }
        $first = ConvertTo-UtcTime $former.at
        if ($first -and ($now - $first).TotalSeconds -ge $script:CopyAgainSec) { New-EraseOutcome -No $no -Code 'StillThere' -Reason 'looked for twice, it was not erased' -Former $former -Place $p; continue }
        $new = $former.PSObject.Copy()
        if (-not $first) { $first = $now; $new.at = Format-UtcTime $now }
        $new.looked = $true
        $new.code = 'StillThere'
        $new.reason = "it is still in Recoverable Items. The server may still be working on it: check again after $($first.AddSeconds($script:CopyAgainSec).ToLocalTime().ToString('HH:mm:ss', [cultureinfo]::InvariantCulture))"
        $new
    }
    Save-EraseOutcome -Run $Run -Entry $entry -Action Check -Outcome @($all)
    $silent
}

function Test-EraseOpen {
    # Whether a run works on a message with this outcome. Check: only what is not known, or was not read again
    param($Outcome, [switch]$Check)
    $what = "$($Outcome.outcome)"
    if ($Check) { $what -ceq 'UNKNOWN' -or ($what -ceq 'OK' -and $Outcome.code -ceq $script:EraseNotRead) } else { $what -cin '', 'NOT STARTED', 'FAILED' }
}

function Invoke-PlanErase {
    <#
    .SYNOPSIS
        Job: erase the messages of this run for good. The control has the outcomes, also when it throws.
    .PARAMETER With
        As for Invoke-PlanRestore: Incident, Plan, Number, PlanPath, Sha256, Quarantine, Copies, Deleted, No
        and Messages, the number the operator has typed.
    .PARAMETER Check
        Look for the messages without a known outcome, and for those that were not read again. Erase none.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Control, [switch]$Check)
    $to = $Connection.Clone()
    $to.Quarantine = $With.Quarantine
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    if ("$($file.Fact.quarantine)" -ne $With.Quarantine) { throw "The plan names the quarantine $($file.Fact.quarantine), not $($With.Quarantine)" }
    $boxes = Get-PlanBox -File $file
    $wanted = New-Object 'System.Collections.Generic.HashSet[int]' (, [int[]]@($With.No))
    $work = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $no = New-Object System.Collections.ArrayList
    foreach ($i in $file.Rows) {
        if ($i.t -cne 'item') { continue }
        $n = [int]$i.no
        if (-not $Control.Chosen.ContainsKey($n) -or -not (Test-EraseOpen -Outcome $Control.Outcome[$n] -Check:$Check)) { continue }
        if (-not $Check -and -not $wanted.Contains($n)) { continue }
        if ("$($With.Deleted[$n].outcome)" -cne 'OK') { throw "Message $n was not deleted by this incident" }
        $null = $no.Add($n)
        $box = "$($i.mailbox)"
        if (-not $work.Contains($box)) { $work[$box] = New-Object System.Collections.ArrayList }
        $null = $work[$box].Add($i)
    }
    if (-not $Check -and ($no.Count -ne $With.Messages -or $no.Count -ne $wanted.Count)) { throw "$($no.Count) messages are to be erased, and $($With.Messages) were confirmed" }
    $run = @{ Connection = $to; Incident = $With.Incident; Control = $Control; Quarantine = $With.Quarantine; Plan = $With.Plan; Number = $With.Number; Batch = 0; Copies = $With.Copies; Mailboxes = $boxes; FolderId = ''; Folder = $null }
    $refused = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $bar = @{}
    try {
        if (-not $Check -and $no.Count) {
            $Control.Now = 'the copies in the quarantine'
            $name = Get-CopyFolderName -Incident $file.Fact.incident -Plan $With.Plan -Sha256 $With.Sha256
            $run.FolderId = Find-CopyFolder -Connection $to -Mailbox $With.Quarantine -Name $name
            if (-not $run.FolderId) { throw "The quarantine has no folder $name any more: no message has a copy, so none is erased" }
            $run.Folder = Read-CopyFolder -Connection $to -Mailbox $With.Quarantine -FolderId $run.FolderId
            $null = Register-EwsErase -PlanPath $With.PlanPath -Sha256 $With.Sha256 -No ([int[]]@($no)) -Refused $refused -Barred $bar
        }
        $silent = 0; $asked = 0
        foreach ($box in @($work.Keys)) {
            if ($Control.Stop -or $Control.Lost) { break }
            $Control.Now = $box
            if ($refused[$box]) { Save-EraseLeft -Run $run -Mailbox $box -Outcome @(foreach ($i in $work[$box]) { New-EraseOutcome -No $i.no -Code 'Addresses' -Reason "nothing was erased from this mailbox: $($refused[$box])" -Former $Control.Outcome[[int]$i.no] }); continue }
            $some = @($work[$box] | Where-Object { -not $bar[[int]$_.no] })
            Save-EraseLeft -Run $run -Mailbox $box -Outcome @(foreach ($i in $work[$box]) { $w = $bar[[int]$i.no]; if ($w) { New-EraseOutcome -No $i.no -Outcome 'FAILED' -Code $w.Code -Reason $w.Text -Former $Control.Outcome[[int]$i.no] } })
            if (-not $some) { continue }
            $asked++
            $why = if ($Check) { Resolve-ErasedItem -Run $run -Mailbox $box -Item $some } else { Clear-DeletedItem -Run $run -Mailbox $box -Item $some }
            if ($why) { $silent++; if ($silent -ge 3 -and -not $Control.Lost) { $Control.Lost = "the server did not answer for three mailboxes in a row: $why" } } else { $silent = 0 }
        }
        if (-not $Control.Lost -and $asked -and $silent -eq $asked) { $Control.Lost = 'the server did not answer' }
    } finally { $script:EwsMayErase = @{}; $script:EwsMayEraseNow.Clear() }
    $count = Get-EraseCount -Control $Control -Restored $With.Restored
    # Without this entry a run that has ended looks like one that was cut off
    if (-not $Control.Stop -and -not $Control.Lost -and ($count.notStarted -or $count.unknown -or $count.notRead)) { $Control.Reason = 'it has come to its end, and not every message has an outcome' }
    if ($count.notStarted -or $count.unknown -or $count.notRead) { $null = Add-IncidentEntry -Incident $With.Incident -Type STOPPED -With @{ plan = $With.Plan; run = $With.Number; reason = $(if ($Control.Lost) { $Control.Lost } else { $Control.Reason }); counts = $count } }
    if (-not $Check) { $Control.EventLog = "$(Write-EraseEvent -Control $Control -Count $count -Work $work -Plan "$($file.Fact.incident) plan $($With.Plan) run $($With.Number)")" }
}

function Write-EraseEvent {
    # What came of each mailbox of a run, for the Windows Event Log
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Count, [Parameter(Mandatory)]$Work, [Parameter(Mandatory)][string]$Plan)
    $c = $Count
    $lines = foreach ($box in $Work.Keys) {
        $n = @{}
        foreach ($i in $Work[$box]) { $o = $Control.Outcome[[int]$i.no]; $n[$(if ($o) { $o.outcome } else { 'NOT STARTED' })]++ }
        "${box}: $(@(foreach ($name in $script:CopyOutcomes) { if ($n[$name]) { "$name $($n[$name])" } }) -join ', ')"
    }
    Write-WindowsEvent -Kind ERASED -Text "$Plan. Erased for good $($c.sure) of $($c.total), gone without an answer of the server $($c.notSaid), not read again $($c.notRead), seen again $($c.seen), failed $($c.failed), unknown $($c.unknown), purged, gone or put back by others $($c.purged + $c.gone + $c.back), not started $($c.notStarted). Something stays for an administrator of $($c.kept). Operator $(Get-OperatorName)." -Line ([string[]]@($lines)) -Warning:($c.cannot -ne $c.total)
}

# --- Before the start --------------------------------------------------------

function Get-EraseChoice {
    <#
    .SYNOPSIS
        Rows of the messages that can still be erased, as Get-RestoreChoice: those whose deletion the server
        has confirmed have a tick, those only found in Recoverable Items have none. What was put back, or
        may have been, is not among them, and neither is what lies in one of the mailboxes Held (Get-EraseHeld).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Item, [Parameter(Mandatory)][hashtable]$Deleted, [hashtable]$Restored = @{}, [hashtable]$Erased = @{}, [hashtable]$Chosen = @{}, [hashtable]$Held = @{})
    Get-RestoreChoice -Item @($Item | Where-Object { -not $Held["$($_.mailbox)"] -and (Test-EraseOpen -Outcome $Restored[[int]$_.no]) }) -Deleted $Deleted -Restored $Erased -Chosen $Chosen
}

function Get-HoldText {
    <#
    .SYNOPSIS
        Rows for the question: what stays after an erasing, by the facts of the mailboxes
        (ConvertTo-MailboxFact). Name, State and Text. What Exchange did not say is not known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Fact)
    $row = { param($Name, $State, $Text) [PSCustomObject]@{ Name = $Name; State = $State; Text = $Text } }
    $keep = @($Fact | Where-Object { $_.Hold -ceq 'yes' -or $_.Single -ceq 'yes' })
    $dark = @($Fact | Where-Object { $_.Hold -cne 'yes' -and $_.Single -cne 'yes' -and ($_.Hold -cne 'no' -or $_.Single -cne 'no') })
    $none = $Fact.Count - $keep.Count - $dark.Count
    $hold = @($keep | Where-Object { $_.Hold -ceq 'yes' }).Count
    $single = @($keep | Where-Object { $_.Single -ceq 'yes' }).Count
    if ($keep) { & $row 'A copy stays' Note "in $(Format-Count $keep.Count mailbox): $(@(if ($hold) { "$hold on hold" }; if ($single) { "$single with single item recovery" }) -join ', '). Users cannot recover the message there any more, an administrator can, until the hold or the retention time ends" }
    if ($dark) { & $row 'Not known' Note "$(Format-Count $dark.Count mailbox): Exchange did not say whether $(if ($dark.Count -eq 1) { 'it is' } else { 'they are' }) on hold or $(if ($dark.Count -eq 1) { 'has' } else { 'have' }) single item recovery. A copy may stay for an administrator" }
    if ($none) { & $row 'Without a hold' Note "$(Format-Count $none mailbox) without a hold of $(if ($none -eq 1) { 'its' } else { 'their' }) own and without single item recovery: nothing there is known to keep a copy of a message. An invitation or an entry of a calendar may still leave a copy for an administrator. A hold of the whole organization is not shown to your role" }
}

function Test-Erase {
    <#
    .SYNOPSIS
        Job before an erasing is confirmed: what goes for good, what stays, and whether everything is
        still as it was. Reads only. Returns as Test-Deletion Rows, Messages, Mailboxes and Ok.
    .PARAMETER No
        Numbers of the messages that were chosen. Found: those whose deletion the server did not confirm.
    .PARAMETER Stay
        How many deleted messages were not chosen and are not erased. Open: messages of the plan that were
        not deleted. Again: something of this plan was erased before.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$No, [AllowEmptyCollection()][int[]]$Found = @(), [int]$Stay, [int]$Open, [int]$Hours, [switch]$Again)
    $rows = New-Object System.Collections.ArrayList
    $say = { param($Name, $State, $Text) $null = $rows.Add([PSCustomObject]@{ Name = $Name; State = $State; Text = $Text }) }
    $result = [PSCustomObject]@{ Rows = @(); Messages = 0; Mailboxes = 0; Ok = $false; Fact = (Join-EraseFact) }
    try { $plan = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256 } catch { & $say 'Plan' Stop "$_"; $plan = $null }
    if ($plan) {
        $want = New-Object 'System.Collections.Generic.HashSet[int]' (, $No)
        $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $before = 0
        foreach ($i in $plan.Rows) {
            if ($i.t -ceq 'item' -and $want.Contains([int]$i.no)) { $result.Messages++; $null = $names.Add("$($i.mailbox)") }
            elseif ($i.t -ceq 'skipped' -and $i.skip -ceq 'in Recoverable Items') { $before++ }
        }
        $result.Mailboxes = $names.Count
        & $say 'Searched for' Ok "$($plan.Fact.text)"
        & $say 'Cannot be undone' Note 'Restore is not possible for these messages afterwards'
        $story = Get-IncidentStory -Path (Split-Path $PlanPath)
        $unread = Read-UnreadMailbox -Story $story
        $why = if ($story.Damage) { $story.Damage } else { Get-EraseStop -Story $story -Hours $Hours -Unread $unread }
        $held = if ($story.Delete) { Get-EraseHeld -Story $story -Item $plan.Rows -Unread $unread }
        if ($why) { & $say 'Last check' Stop $why } else { & $say 'Last check' $(if ($unread.Count) { 'Note' } else { 'Ok' }) "$(if ($unread.Count) { "$($story.Verify.counts.read) of $(Format-Count $story.Verify.counts.scope mailbox)" } else { "all $(Format-Count $story.Verify.counts.read mailbox)" }) read, $(Format-Age ([datetime]::UtcNow - (ConvertTo-UtcTime $story.Verify.counts.to)).TotalSeconds) ago" }
        if ($held.Count) { & $say 'Left out' Note (Get-HeldText -Held $held) }
        $name = Get-CopyFolderName -Incident $plan.Fact.incident -Plan $plan.Fact.plan -Sha256 $Sha256
        try {
            if (Find-CopyFolder -Connection $Connection -Mailbox $Quarantine -Name $name) { & $say 'The only copy' Note "is then in $Quarantine, folder $name. This program never cleans it. Each copy is read and compared again right before its message is erased" } else { & $say 'Copies' Stop "the quarantine $Quarantine has no folder $name any more" }
        } catch { & $say 'Copies' Stop "the quarantine cannot be read: $_" }
        if ($Found.Count) { & $say 'Not proven' Note "the server did not confirm that this program deleted $(Format-Count $Found.Count message) of them: only found in Recoverable Items. $(if ($Found.Count -eq 1) { 'Its owner' } else { 'Their owners' }) may have put $(if ($Found.Count -eq 1) { 'it' } else { 'them' }) there" }
        try {
            $dark = New-Object System.Collections.ArrayList
            $bar = Get-RestoreBar -PlanPath $PlanPath -File $plan -Dark $dark -Erase
            $by = @($No | Where-Object { $bar[$_] } | ForEach-Object { $bar[$_] })
            foreach ($set in @($by | Group-Object Text)) { & $say 'Not erased' $(if ($set.Count -eq $No.Count) { 'Stop' } else { 'Unknown' }) "$(Format-Count $set.Count message)$(if ($set.Count -gt 1) { ', for each the same reason' }): $($set.Name)" }
            $dark = @($dark | Sort-Object -Unique)
            if ($dark) { & $say 'Other incidents' Note "$($dark -join ', '): a plan is missing, was changed or cannot be read. $(if ($dark.Count -eq 1) { 'This incident' } else { 'These incidents' }) may have deleted some of the messages later" }
            $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No -Word erased
            $not = @($names | Where-Object { $may.Refused.ContainsKey($_) } | Sort-Object)
            if ($not) { & $say 'Mailboxes' $(if ($not.Count -eq $names.Count) { 'Stop' } else { 'Unknown' }) "nothing is erased from $(Format-Count $not.Count mailbox). $($not[0]): $($may.Refused[$not[0]])" }
            $facts = @(foreach ($a in $names) { if ($may.Fact[$a] -and -not $may.Refused.ContainsKey($a)) { $may.Fact[$a] } })
            foreach ($x in Get-HoldText -Fact $facts) { $null = $rows.Add($x) }
            $of = { param($Test) @(foreach ($a in $names) { $f = $may.Fact[$a]; if ($f -and -not $may.Refused.ContainsKey($a) -and (& $Test $f)) { $a } }) }
            $result.Fact = Join-EraseFact -Fact @{ hold = (& $of { param($f) $f.Hold -ceq 'yes' }); single = (& $of { param($f) $f.Single -ceq 'yes' }); notKnown = (& $of { param($f) $f.Hold -cnotin 'yes', 'no' -or $f.Single -cnotin 'yes', 'no' }) }
            if ($may.Lost) { & $say 'Former quarantine' Note "$($may.Lost -join ', '): no mailbox has this address any more. If the mailbox still exists under another address, it is not recognized as a former quarantine" }
        } catch { & $say 'Mailboxes' Stop "$_" }
        if ($Stay) { & $say 'Stay recoverable' Note "$(Format-Count $Stay 'deleted message') not chosen" }
        if ($before) { & $say 'Not of this incident' Note "$(Format-Count $before message) that lay in Recoverable Items before the plan $(if ($before -eq 1) { 'is' } else { 'are' }) not erased. Users may still recover $(if ($before -eq 1) { 'it' } else { 'them' })" }
        if ($Open -and -not $Again) { & $say 'Not deleted' Note "$(Format-Count $Open message) of the plan $(if ($Open -eq 1) { 'was' } else { 'were' }) not deleted. After an erasing this plan deletes nothing any more: that needs a new search" }
    }
    $why = Get-EventLogReason
    if ($why) { & $say 'Windows Event Log' Note "not written: $why. The operator log and the journal of the incident are" }
    $result.Rows = @($rows)
    $result.Ok = $result.Messages -gt 0 -and @($rows | Where-Object { $_.State -eq 'Stop' }).Count -eq 0
    $result
}

# --- What the journal tells --------------------------------------------------

function Add-EraseStory {
    <#
    .SYNOPSIS
        Take one entry of the journal into the story of the erasing of a plan: Erase with Chosen (every
        message chosen so far, by number), Now (those of the last confirmation), Outcome, Fact (Join-EraseFact,
        as the operator was told) and Reason. Returns what is wrong with the entry.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [Parameter(Mandatory)]$Entry)
    $e = $Entry
    if (-not $Story.Delete -or $e.plan -ne $Story.Plan.plan) { return "entry $($e.n) of the journal erases messages of a plan that has deleted none" }
    $what = "$($e.type) $($e.action)".Trim()
    if ($e.type -ceq 'CONFIRMED') {
        if ($e.action -cne 'Erase') { return "entry $($e.n) of the journal goes on with a deletion after its messages were erased" }
        if ($e.run -ne $Story.Copy.Run + 1) { return "entry $($e.n) of the journal confirms the run $($e.run), and that is not the next one" }
        if (-not $Story.Erase) { $Story.Erase = @{ Chosen = @{}; Now = @{}; Outcome = @{}; Fact = (Join-EraseFact); Reason = ''; Run = 0 } }
        $r = $Story.Erase
        $Story.Copy.Run = $r.Run = [int]$e.run
        $r.Now = @{}
        foreach ($no in $e.items) { if ($null -ne $no) { $r.Now[[int]$no] = 'OK' } }
        foreach ($no in $e.found) { if ($null -ne $no) { $r.Now[[int]$no] = $script:OnlyFound } }
        foreach ($no in $r.Now.Keys) {
            $d = $Story.Delete.Outcome[$no]
            if ("$($d.outcome)" -cne 'OK' -or ($d.code -ceq $script:OnlyFound -and $r.Now[$no] -cne $script:OnlyFound)) { return "entry $($e.n) of the journal erases the message $no, and that was not deleted by this incident" }
            if ($Story.Restore -and -not (Test-EraseOpen -Outcome $Story.Restore.Outcome[$no])) { return "entry $($e.n) of the journal erases the message $no, and that was put back" }
            $r.Chosen[$no] = $r.Now[$no]
        }
        $r.Fact = Join-EraseFact -Former $r.Fact -Fact $e.facts
        $r.Reason = 'the program ended while it erased'
        return
    }
    $r = $Story.Erase
    if (-not $r) { return "entry $($e.n) of the journal belongs to an erasing that nobody has confirmed" }
    if ($what -ceq 'RESUMED') { return }
    if ($e.run -ne $r.Run -or $e.run -ne $Story.Copy.Run) { return "entry $($e.n) of the journal belongs to an erasing that nobody has confirmed" }
    $by = $r.Outcome
    switch -CaseSensitive ($what) {
        'INTENT Erase' {
            foreach ($no in $e.items) {
                if (-not $r.Now.ContainsKey([int]$no)) { return "entry $($e.n) of the journal erases the message $no, which nobody has chosen" }
                $by[[int]$no] = New-EraseOutcome -No $no -Outcome UNKNOWN -Code 'NoOutcome' -Reason 'the program ended before the outcome of the erasing was written' -Former ([PSCustomObject]@{ intent = $true })
            }
        }
        { $_ -cin 'RESULT Erase', 'RESULT Check' } {
            foreach ($i in $e.items) {
                if ($script:CopyOutcomes -cnotcontains $i.outcome -or -not $r.Chosen.ContainsKey([int]$i.no)) { return "entry $($e.n) of the journal has an outcome this version does not know: $($i.no) $($i.outcome)" }
                $o = New-EraseOutcome -No $i.no -Outcome $i.outcome -Code "$($i.code)" -Reason "$($i.reason)" -Former $by[[int]$i.no]
                if ($what -ceq 'RESULT Erase') { $o.intent = $o.outcome -cne 'FAILED' }
                $o.looked = $i.looked -eq $true; $o.read = $i.read -eq $true; $o.kept = [int]$i.kept; $o.twin = [int]$i.twin
                $o.at = if ($i.at -is [datetime]) { Format-UtcTime $i.at } else { "$($i.at)" }
                $by[[int]$i.no] = $o
            }
        }
        'STOPPED' { $r.Reason = "$($e.reason)" }
        'INTENT Check' { }
        default { return "entry $($e.n) of the journal goes on with a deletion after its messages were erased" }
    }
    # The last outcome is written: nothing was cut off
    if ($e.type -ceq 'RESULT' -and $r.Reason -ceq 'the program ended while it erased') {
        $c = Get-EraseCount -Control (New-EraseControl -Chosen $r.Chosen -Outcome $by) -Restored $(if ($Story.Restore) { New-RestoreControl -Chosen $Story.Restore.Chosen -Outcome $Story.Restore.Outcome })
        if (-not ($c.notStarted + $c.unknown + $c.notRead)) { $r.Reason = '' }
    }
}

# --- What the window says ----------------------------------------------------

function Get-EraseTail {
    # Of the messages chosen to be erased those that were not erased for sure, in words behind a number
    param([Parameter(Mandatory)]$Count)
    $c = $Count
    $rest = @(
        if ($c.notSaid) { "$($c.notSaid) gone without an answer of the server" }
        if ($c.purged) { "$($c.purged) purged by others before" }
        if ($c.seen) { "$($c.seen) seen in the mailbox again" }
        if ($c.twin) { "of $($c.twin) the same message lay there before the incident and users can recover it" }
        if ($c.back) { "$($c.back) put back by somebody" }
        if ($c.gone) { "$($c.gone) not found anywhere" }
        if ($c.failed) { "$($c.failed) not erased" }
    )
    if ($rest) { ", $($rest -join ', ')" }
}

function Get-EraseState {
    <#
    .SYNOPSIS
        State of an erasing with the texts of docs/design.md, section 3: State, Text, Level, CanStop,
        CanCheck, CanContinue with ContinueText, CanChoose.
    .DESCRIPTION
        Green only when the deletion before it is green, every deleted message was erased with a word of the
        server, and the reading after it has found nothing of any of them anywhere.
    .PARAMETER Count
        Get-EraseCount.
    .PARAMETER Phase
        Erasing, Looking (Check unknown) or Ended.
    .PARAMETER After
        Get-DeleteState of the deletion with its last check: what that has left keeps the incident open.
    .PARAMETER Before
        Messages that lay in Recoverable Items before the plan, and that users may recover.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [Parameter(Mandatory)]$After, [int]$Before, [ValidateSet('Erasing', 'Looking', 'Ended')][string]$Phase = 'Ended', [switch]$Stopping, [string]$Damage)
    $r = [PSCustomObject]@{ State = ''; Text = ''; Level = 'Warning'; CanStop = $false; CanCheck = $false; CanContinue = $false; ContinueText = 'Continue'; CanChoose = $false }
    $c = $Count
    $is = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    if ($Phase -ne 'Ended') {
        $r.State = 'Erasing'; $r.Level = 'Working'; $r.CanStop = -not $Stopping
        $r.Text = if ($Phase -eq 'Looking') { "Looking for $(Format-Count ($c.unknown + $c.notRead) message) in the mailboxes" } else { "$(if ($Stopping) { 'Stopping after the batch at hand. ' })Erased $($c.ok) of $($c.total)" }
        return $r
    }
    if ($Damage) { $r.State = 'Not known'; $r.Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged'; return $r }
    $r.CanCheck = $c.unknown + $c.notRead -gt 0
    $r.CanContinue = $c.failed + $c.notStarted -gt 0 -and $c.unlooked -eq 0
    $r.CanChoose = -not $c.unlooked
    $tail = Get-EraseTail -Count $c
    $more = @(
        if ($c.stay) { "$(Format-Count $c.stay 'other deleted message') $(& $is $c.stay 'was' 'were') not erased" }
        if ($c.restored) { "$(Format-Count $c.restored message) $(& $is $c.restored 'is' 'are') in the mailboxes again" }
        if ($c.lost) { "$(Format-Count $c.lost message) $(& $is $c.lost 'was' 'were') not found by the restore" }
    )
    $side = if ($more) { ". $($more -join '. ')" }
    # What the last check has left in the mailboxes is said in every state, not only at the end
    $open = if ($After.Level -in 'Warning', 'Error') { ". The deletion before it: $($After.Text)" }
    if ($After.Level -eq 'Error') { $r.Level = 'Error' }
    if ($c.unknown -or $c.notRead) {
        $r.State = 'Erasing not known'
        $r.Text = "Not known whether $(Format-Count ($c.unknown + $c.notRead) message) $(& $is ($c.unknown + $c.notRead) 'is' 'are') erased: $($c.sure) of $($c.total) erased$(if ($c.unknown) { ", $($c.unknown) unknown" })$(if ($c.notRead) { ", $($c.notRead) confirmed and not read again" })$(if ($c.notStarted) { ", $($c.notStarted) not started" })$tail$side$open"
        return $r
    }
    if ($c.notStarted) {
        $r.State = 'Erasing interrupted'
        $r.Text = "Erasing interrupted: $($c.sure) of $($c.total) erased, $($c.notStarted) not started$tail$side$open"
        return $r
    }
    if ($c.failed -or $c.back -or $c.gone -or $c.seen -or $c.twin) {
        $r.State = 'Partly erased'; $r.ContinueText = 'Retry failed'
        $r.Text = "Partly erased: $($c.sure) of $($c.total)$tail$side$open"
        return $r
    }
    $kept = if ($c.kept) { ". Copies of $($c.kept) stay for an administrator" }
    if ($Before) { $side += ". $(Format-Count $Before message) from before the incident $(& $is $Before 'lies' 'lie') in Recoverable Items" }
    $r.Text = "Erased for good: $($c.sure) of $($c.total)$tail$kept$side"
    if ($open -or $c.restoreOpen) {
        $r.State = 'Erased, still open'
        $r.Text += if ($open) { $open } else { '. The restore is not finished' }
        return $r
    }
    if ($c.kept) { $r.State = 'Erased, copies stay'; $r.Level = ''; return $r }
    $r.State = 'Erased'
    $r.Level = if ($After.Level -ceq 'Ok' -and -not $side -and -not $tail) { 'Ok' } else { '' }
    $r
}

function Get-EraseFate {
    # Lines about the messages chosen to be erased that were not erased for sure. Off: no step can be pressed
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [switch]$Off)
    $c = $Count
    $many = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    if ($c.notSaid) { "$(Format-Count $c.notSaid message) $(& $many $c.notSaid 'is' 'are') gone, but the server did not confirm that this program erased $(& $many $c.notSaid 'it' 'them')" }
    if ($c.twin) { "$(Format-Count $c.twin message) $(& $many $c.twin 'lies' 'lie') there a second time, deleted by the owner before the incident: this program does not erase that one, and users can recover it" }
    if ($c.seen) { "$(Format-Count $c.seen message) $(& $many $c.seen 'was' 'were') seen in the mailbox again after the erasing, the place is in the list. Search again for a new plan" }
    if ($c.back) { "$(Format-Count $c.back message) $(& $many $c.back 'was' 'were') put back into a folder by somebody and not erased. Search again for a new plan" }
    if ($c.gone) { "$(Format-Count $c.gone message) $(& $many $c.gone 'is' 'are') not in the mailbox any more: purged, or put back and moved to somebody else" }
    if ($c.failed) { "$(Format-Count $c.failed message) $(& $many $c.failed 'was' 'were') not erased, the reason is in the list" }
    if ($c.notRead) { "$(Format-Count $c.notRead message) $(& $many $c.notRead 'was' 'were') erased and the mailbox not read again yet$(if (-not $Off) { ': press Check unknown' })" }
    if ($c.unknown) { "What became of $(Format-Count $c.unknown message) is not known$(if (-not $Off) { ': press Check unknown' })" }
    if ($c.notStarted) { "$(Format-Count $c.notStarted message) $(& $many $c.notStarted 'was' 'were') chosen to be erased, and that was not begun" }
}

function Get-EraseDetail {
    <#
    .SYNOPSIS
        The lines below the state: what users and an administrator can still bring back, as far as the
        reading after the erasing has seen it, and where the copies are.
    .PARAMETER Fact
        Join-EraseFact: mailboxes on hold, with single item recovery and not known, as they were when it was confirmed.
        Off: the plan was changed, and no step can be pressed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, $Fact, [int]$Before, [switch]$Off, [Parameter(Mandatory)][string]$Quarantine, [Parameter(Mandatory)][string]$Folder)
    $c = $Count
    $many = { param($n, $One, $More) if ($n -eq 1) { $One } else { $More } }
    if ($c.cannot) { "Users can no longer recover $($c.cannot) of $(Format-Count $c.total message) from Recoverable Items of the mailbox $(& $many $c.cannot 'it was' 'they were') deleted from, by the reading after the erasing. Whether somebody has the message in another mailbox was not read for this" }
    if ($c.kept) { "Of $(Format-Count $c.kept message) a copy lies in the part of Recoverable Items that users do not see: an administrator can bring $(& $many $c.kept 'it' 'them') back" }
    if ($c.empty) { "Of $(Format-Count $c.empty message) the reading found nothing in any part of Recoverable Items either" }
    if ($Fact) {
        $Fact = Get-FactCount $Fact
        if ($Fact.hold -or $Fact.single) { "When it was confirmed, $(@(if ($Fact.hold) { "$(Format-Count $Fact.hold mailbox) $(& $many $Fact.hold 'was' 'were') on hold" }; if ($Fact.single) { "$(Format-Count $Fact.single mailbox) had single item recovery" }) -join ' and ')" }
        if ($Fact.notKnown) { "Whether $(Format-Count $Fact.notKnown mailbox) $(& $many $Fact.notKnown 'is' 'are') on hold or $(& $many $Fact.notKnown 'has' 'have') single item recovery is not known" }
    }
    'A hold of the whole organization, backups and copies outside of Exchange are not known to this program'
    Get-EraseFate -Count $c -Off:$Off
    if ($c.stay) { "$(Format-Count $c.stay 'deleted message') $(& $many $c.stay 'was' 'were') not chosen and not erased: users may still recover $(& $many $c.stay 'it' 'them')" }
    if ($c.restored) { "$(Format-Count $c.restored message) $(& $many $c.restored 'was' 'were') put back by this incident: users see $(& $many $c.restored 'it' 'them')" }
    if ($c.restoreUnknown) { "Whether $(Format-Count $c.restoreUnknown message) $(& $many $c.restoreUnknown 'was' 'were') put back by this incident is not known" }
    if ($Before) { "$(Format-Count $Before message) that lay in Recoverable Items before the plan $(& $many $Before 'was' 'were') not touched: users may still recover $(& $many $Before 'it' 'them')" }
    'This plan deletes nothing any more. To delete again press New search'
    "Erased messages cannot be restored. Their copies are in $Quarantine, folder $Folder. This program never cleans the quarantine"
}

function Get-EraseRow {
    # Rows of the table of an erasing, those to look at first. Rows and Total. Restored: outcomes of the restore
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [hashtable]$Restored, [int]$Most = 1000)
    $words = @{ 'OK' = 'erased'; 'FAILED' = 'not erased'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not there any more'; 'NOT STARTED' = 'not started' }
    $codes = @{ $script:EraseNotRead = 'erased, not read again'; $script:EraseNotSaid = 'gone, not confirmed'; $script:EraseSeen = 'erased, seen again'; $script:ErasePurged = 'purged by others'; $script:EraseBack = 'put back by others' }
    $by = Get-CopyOutcome -Control $Control
    $first = New-Object System.Collections.ArrayList; $rest = New-Object System.Collections.ArrayList
    foreach ($i in $Control.Rows) {
        $no = [int]$i.no
        if (-not $Control.Chosen.ContainsKey($no)) { continue }
        $o = $by[$no]
        if ($o -and ($o.outcome -cin $script:CopyOdd -or $o.code -or $o.kept -or $o.twin)) { $null = $first.Add($i) } else { $null = $rest.Add($i) }
    }
    $pick = @(@($first) + @($rest) | Select-Object -First $Most)
    $rows = foreach ($i in $pick) {
        $no = [int]$i.no
        $o = $by[$no]
        $what = if ($o) { $o.outcome } else { 'NOT STARTED' }
        $b = if ($Restored -and (Test-EraseOpen -Outcome $o)) { $Restored[$no] }
        $put = $b.outcome -ceq 'OK' -or $b.code -ceq $script:RestoreThere
        if ($put) { $what = 'NOT STARTED'; $o = [PSCustomObject]@{ outcome = 'NOT STARTED'; reason = 'the restore of this incident has put it back'; code = ''; read = $true } }
        [PSCustomObject]@{
            RowKey = "$no"; No = $no; Mailbox = "$($i.mailbox)"; From = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Outcome = $(if ($put) { 'restored' } elseif ($what -cin 'OK', 'MOVED OR GONE' -and $codes["$($o.code)"]) { $codes["$($o.code)"] } else { $words[$what] })
            Left = Get-EraseLeft -Outcome $o; Reason = "$($o.reason)"; Code = "$($o.code)"
            RowLevel = $(switch -CaseSensitive ($what) { 'FAILED' { 'Error' } 'NOT STARTED' { '' } 'OK' { if ($o.twin -or $o.code -cin $script:EraseNotRead, $script:EraseSeen) { 'Warning' } else { '' } } default { if ($o.code -ceq $script:ErasePurged -and -not $o.twin) { '' } else { 'Warning' } } })
        }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $first.Count + $rest.Count }
}

function Get-EraseLeft {
    # What the reading after the erasing has found of a message, in words
    param($Outcome)
    $o = $Outcome
    if (-not $o.read) { return 'not read' }
    if ($o.outcome -ceq 'FAILED' -or $o.outcome -ceq 'NOT STARTED' -or $o.code -cin $script:EraseSeen, $script:EraseBack) { return 'users reach it' }
    if ($o.twin) { return 'users reach one from before' }
    if ($o.kept) { 'administrator only' } else { 'nothing found' }
}

function Get-EraseNumber {
    # Rows of the table beside the erasing: Name, Value and RowLevel
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [Parameter(Mandatory)][int]$Deleted, $EraseFact, [Parameter(Mandatory)]$Fact, [Parameter(Mandatory)][string]$Sha256)
    $c = $Count
    $row = { param($Name, $Value, $Level) [PSCustomObject]@{ RowKey = $Name; Name = $Name; Value = "$Value"; RowLevel = "$Level" } }
    $warn = { param($n) if ($n) { 'Warning' } else { '' } }
    & $row 'Deleted by this incident' $Deleted
    & $row 'Chosen to be erased' $c.total
    & $row 'Erased' $c.sure
    if ($c.notSaid) { & $row 'Gone, not confirmed' $c.notSaid }
    if ($c.seen) { & $row 'Erased, seen again' $c.seen 'Warning' }
    & $row 'Users can no longer recover' "$($c.cannot) of $($c.total)" (& $warn ($c.total - $c.cannot))
    & $row 'A copy stays for an administrator' $c.kept
    & $row 'Purged by others before' $c.purged
    & $row 'Put back or gone' ($c.back + $c.gone) (& $warn ($c.back + $c.gone))
    & $row 'Not erased' $c.failed (& $warn $c.failed)
    & $row 'Not known' $c.unknown (& $warn $c.unknown)
    & $row 'Erased, not read again' $c.notRead (& $warn $c.notRead)
    & $row 'Not started' $c.notStarted (& $warn $c.notStarted)
    if ($c.stay) { & $row 'Not chosen' $c.stay }
    if ($c.restored) { & $row 'Put back by the restore' $c.restored }
    if ($EraseFact) {
        $EraseFact = Get-FactCount $EraseFact
        & $row 'Mailboxes on hold' $EraseFact.hold
        & $row 'With single item recovery' $EraseFact.single
        if ($EraseFact.notKnown) { & $row 'Hold or recovery not known' $EraseFact.notKnown 'Warning' }
    }
    & $row 'Quarantine' $Fact.quarantine
    & $row 'Folder of the copies' (Get-CopyFolderName -Incident $Fact.incident -Plan $Fact.plan -Sha256 $Sha256)
}

function ConvertTo-EraseExport {
    # Rows of a file: every message of the plan with its copy, its deletion, its restore and its erasing
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][hashtable]$Outcome, [Parameter(Mandatory)][hashtable]$Copy, [hashtable]$Restored = @{}, [hashtable]$RestoreChosen = @{}, [Parameter(Mandatory)][hashtable]$Erased, [Parameter(Mandatory)][hashtable]$Chosen, [string]$State)
    foreach ($row in ConvertTo-RestoreExport -PlanPath $PlanPath -Sha256 $Sha256 -Outcome $Outcome -Copy $Copy -Restored $Restored -Chosen $RestoreChosen -State $State) {
        $no = [int]$row.No
        $o = $Erased[$no]
        $row | Add-Member -NotePropertyMembers ([ordered]@{ Erased = $(if (-not $Chosen.ContainsKey($no)) { 'NOT CHOSEN' } elseif ($o.code -ceq $script:EraseNotSaid) { 'GONE, NOT CONFIRMED' } elseif ($o.code -ceq $script:EraseSeen) { 'SEEN AGAIN' } elseif ($o.outcome -ceq 'OK' -and $o.code -ceq $script:EraseNotRead) { 'NOT READ AGAIN' } elseif ($o) { $o.outcome } else { 'NOT STARTED' }); LeftAfterErasing = $(if ($Chosen.ContainsKey($no)) { Get-EraseLeft -Outcome $o } else { '' }); ErasedReason = "$($o.reason)"; ErasedCode = "$($o.code)" })
        $row
    }
}
