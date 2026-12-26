#Requires -Version 5.1
<#
.SYNOPSIS
    The report of an incident: one file for people and one CSV, both from the journal and the files
    in the folder of the incident.
.DESCRIPTION
    docs/design.md, section 9. Nothing comes from the window. A file whose SHA-256 is not that of the
    journal is named and not used, and what cannot be read is called not known. The numbers are
    counted by the functions the window uses, from the outcomes in the journal.
    Subjects, names and addresses were written by whoever has sent the mail: they get into the file as
    text and never as markup, and into the CSV never as a formula. No content of a message is in it.
#>

$script:ReportCopyWords = @{ 'OK' = 'copied and checked'; 'FAILED' = 'no proven copy'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not at its place'; 'NOT STARTED' = 'not started' }
$script:ReportDeleteWords = @{ 'OK' = 'deleted'; 'FAILED' = 'not deleted'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not at its place'; 'NOT STARTED' = 'not started' }
$script:ReportRestoreWords = @{ 'OK' = 'restored'; 'FAILED' = 'not restored'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not there any more'; 'NOT STARTED' = 'not started' }
$script:ReportEraseWords = @{ 'OK' = 'erased for good'; 'FAILED' = 'not erased'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not there any more'; 'NOT STARTED' = 'not started' }

# A text without these is itself, in the page and in the CSV. A call of a function takes Windows PowerShell
# 5.1 a quarter of a millisecond: for each of the 200000 cells of 5000 messages that is a minute
$script:ReportOdd = New-Object regex '[^ !#-%(-;=?-~]'
# What nobody sees. A text with these only needs ConvertTo-LiteralText
$script:ReportHidden = New-Object regex '[\x00-\x1F\x7F-\x9F\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]'

function ConvertTo-LiteralText {
    # What a sender can put into a subject and nobody sees: control characters, and those that turn the
    # direction of a line or have no width. They are written as their number
    [CmdletBinding()]
    param($Text)
    $script:ReportHidden.Replace("$Text", [System.Text.RegularExpressions.MatchEvaluator]{ param($m) '\u{0:X4}' -f [int][char]$m.Value })
}

function ConvertTo-ReportHtml {
    # Text for the inside of an element
    [CmdletBinding()]
    param($Text)
    [System.Net.WebUtility]::HtmlEncode((ConvertTo-LiteralText $Text))
}

function Get-ReportOutcome {
    # What became of one message, in words: Copy, Deleted, Restored, Erased and LeftAfterErasing
    [CmdletBinding()]
    param($Copy, $Delete, $Restore, $Erase, [switch]$Copied, [switch]$Deletion, [switch]$Restoring, [switch]$Chosen, [switch]$Erasing, [switch]$Picked)
    $r = @{ Copy = 'not begun'; Deleted = 'not begun'; Restored = ''; Erased = ''; Left = '' }
    if ($Copied) { $r.Copy = if ($Copy) { $script:ReportCopyWords["$($Copy.outcome)"] } else { 'not started' } }
    if ($Deletion) {
        $r.Deleted = if ("$($Copy.outcome)" -ceq 'MOVED OR GONE') { 'not deleted, it was not at its place' } elseif ("$($Copy.outcome)" -cne 'OK') { 'not deleted, no proven copy' } elseif (-not $Delete) { 'not started' } elseif ($Delete.outcome -ceq 'OK' -and $Delete.code -ceq $script:OnlyFound) { 'found in Recoverable Items, not confirmed' } else { $script:ReportDeleteWords["$($Delete.outcome)"] }
    }
    if ($Restoring) {
        $r.Restored = if (-not $Chosen) { 'not chosen' } elseif (-not $Restore) { 'not started' } elseif ($Restore.outcome -ceq 'OK' -and $Restore.code -ceq $script:RestoreNotRead) { 'moved, not read again' } elseif ($Restore.outcome -ceq 'OK' -and $Restore.code -ceq $script:RestoreFound) { 'found in its folder, not confirmed' } elseif ($Restore.code -ceq $script:RestoreThere) { 'there already, not moved' } else { $script:ReportRestoreWords["$($Restore.outcome)"] }
    }
    if ($Erasing) {
        $r.Erased = if (-not $Picked) { 'not chosen' } elseif (-not $Erase) { 'not started' } else {
            switch -CaseSensitive ("$($Erase.outcome) $($Erase.code)") {
                "OK $script:EraseNotRead" { 'erased, not read again' }
                "OK $script:EraseNotSaid" { 'gone, not confirmed' }
                "OK $script:EraseSeen" { 'erased, seen again' }
                "MOVED OR GONE $script:ErasePurged" { 'purged by others before' }
                "MOVED OR GONE $script:EraseBack" { 'put back by others, not erased' }
                default { $script:ReportEraseWords["$($Erase.outcome)"] }
            }
        }
        if ($Picked) { $r.Left = Get-EraseLeft -Outcome $Erase }
    }
    $r
}

function Get-ReportHistory {
    # The journal in words, one row for each step: Time, Who, What
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Entry)
    foreach ($e in $Entry) {
        $what = switch -CaseSensitive ("$($e.type) $($e.action)".Trim()) {
            'INCIDENT' { "Incident begun with version $($e.program)" }
            'INTENT Search' { "Search $(if ($e.again) { 'went on' } else { 'begun' }): $($e.text), $($e.where)" }
            'RESULT Search' { "Search ended: $($e.result)$(if ("$($e.reason)") { ", $($e.reason)" })" }
            'PLAN' { "Plan $($e.plan) made: $($e.counts.messages) messages in $($e.counts.mailboxes) mailboxes" }
            'EXPIRED' { "Plan $($e.plan) out of date: $($e.reason)" }
            'CONFIRMED' { if ($e.check) { "Run $($e.run): looked for the copies without a known outcome" } else { "Run $($e.run): copy of $($e.messages) messages to $($e.quarantine) confirmed" } }
            'COPIES' { "Run $($e.run): list of the copies written" }
            'CONFIRMED Delete' { if ($e.check) { "Run $($e.run): looked for the deleted messages without a known outcome" } else { "Run $($e.run): deletion of $($e.messages) messages confirmed, the number was typed" } }
            'CONFIRMED Restore' { if ($e.check) { "Run $($e.run): looked for the restored messages without a known outcome" } else { "Run $($e.run): restore of $($e.messages) messages confirmed, the number was typed$(if (@($e.found | Where-Object { $_ }).Count) { "; $(@($e.found | Where-Object { $_ }).Count) of them only found in Recoverable Items" })" } }
            'CONFIRMED Erase' { if ($e.check) { "Run $($e.run): looked for the erased messages without a known outcome" } else { "Run $($e.run): erasing of $($e.messages) messages for good confirmed, the number was typed$(if (@($e.found | Where-Object { $_ }).Count) { "; $(@($e.found | Where-Object { $_ }).Count) of them only found in Recoverable Items" })" } }
            'STOPPED' { "Run $($e.run) stopped: $($e.reason)" }
            'VERIFY' { "Mailboxes checked again: $($e.counts.read) of $($e.counts.scope) read, $($e.counts.left) messages left$(if ("$($e.reason)") { ", $($e.reason)" })" }
            'RESULT Verify' { "Mailboxes not checked again: $($e.reason)" }
            'CONCLUDED' { "Closed by the operator: $($e.reason)" }
            'ENDED' { 'Taken off the list of the incidents that are not finished' }
            'CUT' { 'A last line that was written in part was cut off the journal' }
        }
        if ($what) { [PSCustomObject]@{ Time = (Format-LocalTime $e.Time -Zone); Who = "$($e.operator)$(if ("$($e.computer)") { " on $($e.computer)" })"; What = "$what" } }
    }
}

function Get-IncidentReport {
    <#
    .SYNOPSIS
        What the report says, from the folder of an incident: Number, State, Text, Level, Notes, Facts
        (Name, Value), Numbers (Part, Name, Value), Messages, Kept, Mailboxes, Clean (a check came last
        and can be used), History and Files.
    .DESCRIPTION
        Numbers are $null where nothing is known, and the files say 'not known' then.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $journal = Read-IncidentJournal -Path $Path
    $story = Get-IncidentStory -Path $Path -Journal $journal
    if (-not $story.Search) { throw $(if ($story.Damage) { "$($story.Number): $($story.Damage)" } else { "$($story.Number) has no search in it" }) }
    $view = Get-StoryView -Story $story -Check
    $first = $journal.Entries[0]
    $last = $journal.Entries[-1]
    $s = $story.Search
    $done = if ($s.Outcome) { $s.Outcome } else { $s.Before }
    $dark = [bool]$story.Damage
    $r = [PSCustomObject]@{ Number = $story.Number; State = $view.State; Text = $view.Text; Level = $view.Level; Notes = @(); Facts = @(); Numbers = @(); Messages = @(); Kept = @(); Mailboxes = @(); Clean = $false; Doubt = $false; History = @(Get-ReportHistory -Entry $journal.Entries); Files = @() }
    $notes = New-Object System.Collections.ArrayList
    $files = New-Object System.Collections.ArrayList
    # A file of the folder with its SHA-256 from the journal. Its rows, or nothing and a note
    $take = {
        param($Name, $Sha, $Kind, $What)
        if (-not "$Name") { return }
        $leaf = Split-Path "$Name" -Leaf
        try { $f = Read-IncidentFile -Path (Join-Path $Path $leaf) -Kind $Kind -Sha256 "$Sha"; $ok = 'the same as in the journal' }
        catch { $f = $null; if ($Kind -cin 'plan', 'copies' -and $r.Level -cne 'Error') { $r.Level = 'Warning' }; $ok = "cannot be used: $_"; $null = $notes.Add("$What are not known: $leaf cannot be used. $_") }
        $null = $files.Add([PSCustomObject]@{ File = $leaf; What = $What; Sha256 = "$Sha"; State = $ok })
        $f
    }
    if ($dark) { $null = $notes.Add("The journal cannot be read to its end: $($story.Damage). What became of the messages is not known, and no number of the copy, the deletion, the restore or the erasing is given") }
    if ($story.Torn) { $null = $notes.Add('The last line of the journal was written only in part and is not in this report') }
    if ("$($view.Why)" -and -not $dark -and $view.State -ne 'Closed') { $null = $notes.Add("Reason: $($view.Why)") }

    $scope = & $take $s.Intent.scope $s.Intent.scopeSha256 'scope' 'The mailboxes that were to be searched'
    $found = & $take $done.file $done.sha256 'search' 'The results of the search'
    $plan = if ($story.Plan) { & $take $story.Plan.file $story.Plan.sha256 'plan' 'The messages of the plan' }
    $end = $story.Copy.End
    $null = if ($end) { & $take $end.file $end.sha256 'copies' 'The list of the copies' }
    $seen = if ($story.Verify) { & $take $story.Verify.file $story.Verify.sha256 'verify' 'The mailboxes of the last check' }

    # What the restore has done, in the words of its counts
    $back = if ($story.Restore) { Get-RestoreCount -Control (New-RestoreControl -Chosen $story.Restore.Chosen -Outcome $story.Restore.Outcome) }
    $after = if ($dark) { 'a restore was confirmed after that' } elseif ($back.ok) { 'messages were restored after that' } elseif ($back.unknown) { 'whether messages were restored after that is not known' } else { 'a restore after that has moved no message' }
    $wiped = Get-StoryEraseCount -Story $story
    if (-not $story.Restore -and $story.Erase) { $after = if ($dark) { 'an erasing was confirmed after that' } else { 'messages were erased or looked for after that' } }
    $fact = New-Object System.Collections.ArrayList
    $say = { param($Name, $Value) $null = $fact.Add([PSCustomObject]@{ Name = $Name; Value = "$Value" }) }
    & $say 'Incident' $story.Number
    & $say 'State' $view.Text
    & $say 'Last entry of the journal' (Format-LocalTime $last.Time -Zone)
    & $say 'Begun' (Format-LocalTime $first.Time -Zone)
    & $say 'Operator' $(if ("$($first.operator)") { "$($first.operator) on $($first.computer)" } else { 'not known' })
    & $say 'Searched for' $s.Intent.text
    & $say 'Scope' $(if ("$($s.Intent.condition.unit)") { "$($s.Intent.condition.unit), $($s.Intent.total) mailboxes" } else { "the whole organization, $($s.Intent.total) mailboxes" })
    if ("$($s.Intent.doubt)") { & $say 'Doubt about the scope' $s.Intent.doubt }
    & $say 'Exchange server' $s.Intent.server
    & $say 'EWS' $s.Intent.ews
    & $say 'Search begun' (Format-LocalTime $s.Intent.Time -Zone)
    & $say 'Search ended' $(if ($done) { "$(Format-LocalTime $done.Time -Zone), $($done.result)$(if ("$($done.reason)") { ", $($done.reason)" })" } else { 'not known: the program ended while it searched' })
    if ($story.Plan) {
        $quarantine = if ($story.Copy) { $story.Copy.Quarantine } else { "$($story.Plan.quarantine)" }
        & $say 'Plan' "$($story.Plan.plan), made $(Format-LocalTime $story.Plan.Time -Zone)"
        & $say 'SHA-256 of the plan' $story.Plan.sha256
        & $say 'Quarantine mailbox' $quarantine
        & $say 'Folder of the copies' (Get-CopyFolderName -Incident $story.Number -Plan $story.Plan.plan -Sha256 $story.Plan.sha256)
    }
    if ($story.Verify) { & $say 'Mailboxes checked again' "$(Format-LocalTime $story.Verify.Time -Zone)$(if ($story.Restore) { ', before the restore' })" }
    if ($story.Closed) {
        & $say 'Closed' "$(Format-LocalTime $story.Closed.Time -Zone) by $($story.Closed.operator) on $($story.Closed.computer)$(if (-not $story.ClosedNow) { ", and $after" })"
        & $say 'Reason of closing' $story.Closed.reason
        & $say 'Open when it was closed' (Get-CloseText -Open $story.Closed.open)
        & $say 'State when it was closed' $story.Closed.text
    }
    $r.Facts = @($fact)

    $number = New-Object System.Collections.ArrayList
    $count = { param($Part, $Name, $Value) $null = $number.Add([PSCustomObject]@{ Part = $Part; Name = $Name; Value = $Value }) }
    $o = $done.counts
    & $count 'Search' 'Mailboxes to be searched' ([int]$s.Intent.total)
    & $count 'Search' 'Mailboxes checked' $(if ($null -ne $o.checked) { [int]$o.checked })
    & $count 'Search' 'Mailboxes not checked' $(if ($null -ne $o.checked) { [int]$s.Intent.total - [int]$o.checked })
    & $count 'Search' 'Messages found' $(if ($null -ne $o.messages) { [int]$o.messages })
    if ($story.Plan) {
        $c = $story.Plan.counts
        foreach ($x in @('Messages', 'messages'), @('Mailboxes with them', 'mailboxes'), @('Mailboxes not read', 'notRead'), @('Mailboxes left out by the operator', 'leftOut'), @('Messages in those left out', 'leftOutMessages'), @('Messages held back', 'heldBack'), @('Calendar entries held back', 'calendarHeld'), @('Similar messages, not in the plan', 'similar'), @('Already in Recoverable Items, not in the plan', 'recoverable'), @('Copies of incidents, not in the plan', 'copies'), @('Not mail, not in the plan', 'notMail')) { & $count 'Plan' $x[0] $(if ($null -ne $c.($x[1])) { [int]$c.($x[1]) }) }
    }
    if ($story.Copy) {
        $c = Get-CopyCount -Control (New-CopyControl -Total ([int]$story.Plan.counts.messages) -Outcome $story.Copy.Outcome)
        foreach ($x in @('Copied and checked', 'ok'), @('No proven copy', 'failed'), @('Not known whether copied', 'unknown'), @('Moved or deleted before the copy', 'gone'), @('Not started', 'notStarted'), @('Copies that differ, they stay', 'bad')) { & $count 'Quarantine copy' $x[0] $(if (-not $dark) { [int]$c.($x[1]) }) }
    }
    if ($story.Delete) {
        $c = Get-DeleteCount -Control (New-DeleteControl -Messages ([int]$story.Plan.counts.messages) -Copy $story.Copy.Outcome -Outcome $story.Delete.Outcome)
        & $count 'Deletion' 'Deleted, confirmed by the server' $(if (-not $dark) { $c.ok - $c.onlyFound })
        & $count 'Deletion' 'Found in Recoverable Items, not confirmed' $(if (-not $dark) { $c.onlyFound })
        foreach ($x in @('Not deleted', 'failed'), @('Not known whether deleted', 'unknown'), @('Moved or deleted by others', 'gone'), @('Not started', 'notStarted'), @('Without a proven copy, not deleted', 'noCopy')) { & $count 'Deletion' $x[0] $(if (-not $dark) { [int]$c.($x[1]) }) }
        if ($story.Restore -and -not $dark) {
            $never = $c.failed + $c.notStarted + $c.noCopy + $c.gone + (Get-HeldCount -Counts $story.Plan.counts)
            if ($never) { $null = $notes.Add("$(Format-Count $never message) $(if ($never -eq 1) { 'was' } else { 'were' }) not deleted by this program") }
            if ([int]$story.Verify.counts.left) { $null = $notes.Add("The last check, before the restore, found $(Format-Count ([int]$story.Verify.counts.left) message) left in the mailboxes") }
            if ($c.unknown) { $null = $notes.Add("It is not known whether $(Format-Count $c.unknown message) of the plan $(if ($c.unknown -eq 1) { 'was' } else { 'were' }) deleted") }
        }
        $c = $story.Verify.counts
        foreach ($x in @('Mailboxes in the scope', 'scope'), @('Mailboxes checked', 'read'), @('Mailboxes not checked', 'notRead'), @('Mailboxes left out by the operator', 'leftOut'), @('Messages left', 'left'), @('Of them new since the plan', 'fresh'), @('Of them held back by the plan', 'heldBack'), @('Similar messages, not touched', 'similar'), @('Messages in Recoverable Items', 'recoverable'), @('Erased for good by this program', 'erased'), @('Deleted by this program and purged since', 'purged'), @('Deleted, not in Recoverable Items any more, where they are is not known', 'away'), @('Deleted, not in the mailbox any more, could not be looked for in others', 'notSought'), @('Not looked for in other mailboxes, the MessageId is too short', 'tooShort'), @('Not looked for in other mailboxes, too many', 'notAsked'), @('Mailboxes on hold, the hold copy stays', 'onHold'), @('Mailboxes whose hold is not known', 'holdNotKnown')) {
            # An earlier version has not counted all of them
            & $count 'Check after the deletion' $x[0] $(if ($seen -and -not $dark -and $null -ne $c.($x[1])) { [int]$c.($x[1]) })
        }
        if (-not $story.Verify) { $null = $notes.Add('The mailboxes were not checked again after the last deletion') }
    }
    if ($story.Restore) {
        $c = $back
        foreach ($x in @('Chosen to be restored', 'total'), @('Restored', 'ok'), @('Of them to the Inbox, their folder is gone', 'inbox'), @('Of them not read again yet', 'notRead'), @('Of them found in their folder, not confirmed', 'found'), @('Of them not where or not as often as expected', 'odd'), @('There already, not moved', 'there'), @('Not restored', 'failed'), @('Purged or gone', 'gone'), @('Not known whether restored', 'unknown'), @('Not started', 'notStarted')) { & $count 'Restore' $x[0] $(if (-not $dark) { [int]$c.($x[1]) }) }
        $null = $notes.Add("$(if ($dark) { 'A restore was confirmed' } elseif ($c.ok) { 'Messages were put back into mailboxes: users see them again' } elseif ($c.unknown) { 'Whether messages were put back into mailboxes is not known' } else { 'A restore was confirmed, and it has moved no message' }). What the check after the deletion has found is from before that")
    }
    if ($story.Erase) {
        $c = $wiped
        foreach ($x in @('Chosen to be erased', 'total'), @('Erased for good', 'sure'), @('Gone without an answer of the server', 'notSaid'), @('Confirmed, not read again yet', 'notRead'), @('Confirmed, seen again', 'seen'), @('Users can no longer recover, by the reading after it', 'cannot'), @('A copy stays for an administrator', 'kept'), @('Users can recover the same message from before the incident', 'twin'), @('Purged by others before', 'purged'), @('Put back by others, not erased', 'back'), @('Not found anywhere', 'gone'), @('Not erased', 'failed'), @('Not known whether erased', 'unknown'), @('Not started', 'notStarted'), @('Deleted and not chosen', 'stay'), @('Put back by the restore', 'restored')) { & $count 'Erasing' $x[0] $(if (-not $dark) { [int]$c.($x[1]) }) }
        foreach ($x in @('Mailboxes on hold, when it was confirmed', 'hold'), @('Mailboxes with single item recovery', 'single'), @('Mailboxes whose hold or recovery is not known', 'notKnown')) { & $count 'Erasing' $x[0] (Get-FactCount $story.Erase.Fact)[$x[1]] }
        $not = $c.total - $c.sure
        if (-not $dark -and $not) { $null = $notes.Add("Of $(Format-Count $c.total message) chosen to be erased $not $(if ($not -eq 1) { 'is' } else { 'are' }) not proven to be erased by this program$(Get-EraseTail -Count $c)$(if ($c.unknown) { ", $($c.unknown) not known" })$(if ($c.notRead) { ", $($c.notRead) confirmed and not read again" })$(if ($c.notStarted) { ", $($c.notStarted) not started" })") }
        if (-not $dark -and $c.sure) { $null = $notes.Add("$(Format-Count $c.sure message) $(if ($c.sure -eq 1) { 'was' } else { 'were' }) erased for good and cannot be restored. What stays on hold, with single item recovery or in backups is not erased. The copies are in $($story.Plan.quarantine)") }
        if ($dark) { $null = $notes.Add('An erasing was confirmed. What became of it is not known') }
        elseif ($plan -and -not $story.ClosedNow) {
            $held = Get-HeldText -Held (Get-EraseHeld -Story $story -Item $plan.Rows -Unread (Read-UnreadMailbox -Story $story))
            if ($held) { $null = $notes.Add($held) }
        }
    }
    $r.Numbers = @($number)

    if ($plan) {
        $state = @{ Copied = [bool]$story.Copy; Deletion = [bool]$story.Delete; Restoring = [bool]$story.Restore; Erasing = [bool]$story.Erase }
        $list = New-Object System.Collections.ArrayList
        $kept = New-Object System.Collections.ArrayList
        $said = @{}
        foreach ($i in $plan.Rows) {
            if ($i.t -ceq 'mailbox') { continue }
            $place = "$(if ($i.archive) { 'Archive ' })$($i.folder)"
            $about = [ordered]@{ No = $(if ($i.t -ceq 'item') { [int]$i.no } else { '' }); Mailbox = "$($i.mailbox)"; Folder = $place; Received = (Format-LocalTime (ConvertTo-UtcTime $i.received) -Zone); Sender = "$($i.sender)"; Subject = "$($i.subject)"; MessageId = "$($i.messageId)" }
            if ($i.t -cne 'item') {
                $about.Why = "$($i.skip)$(if ("$($i.why)") { ": $($i.why)" })"
                $null = $kept.Add([PSCustomObject]$about)
                continue
            }
            $no = [int]$i.no
            $k = if ($story.Copy) { $story.Copy.Outcome[$no] } else { $null }
            $d = if ($story.Delete) { $story.Delete.Outcome[$no] } else { $null }
            $b = if ($story.Restore) { $story.Restore.Outcome[$no] } else { $null }
            $chosen = $story.Restore -and $story.Restore.Chosen.ContainsKey($no)
            $z = if ($story.Erase) { $story.Erase.Outcome[$no] } else { $null }
            $picked = $story.Erase -and $story.Erase.Chosen.ContainsKey($no)
            $as = "$($k.outcome)|$($d.outcome)|$($d.code)|$($b.outcome)|$($b.code)|$chosen|$($z.outcome)|$($z.code)|$($z.read)|$($z.kept)|$($z.twin)|$picked"
            if (-not $said[$as]) { $said[$as] = Get-ReportOutcome -Copy $k -Delete $d -Restore $b -Erase $z @state -Chosen:$chosen -Picked:$picked }
            $w = $said[$as].Clone()
            if ($dark) { $w.Copy = $w.Deleted = 'not known'; $w.Restored = $(if ($story.Restore) { 'not known' } else { '' }); $w.Erased = $w.Left = $(if ($story.Erase) { 'not known' } else { '' }); $k = $d = $b = $z = $null }
            $about.Copy = $w.Copy; $about.CopyReason = "$($k.reason)"
            $about.Sha256 = "$($k.sha256)"; $about.CopySha256 = "$($k.copySha256)"
            $about.CopyPlace = $(if ("$($k.outcome)" -ceq 'OK') { "$(if ($plan.Fact.counts.messages -gt $script:CopyGroup) { "$(Get-CopyGroupName -No $no)\" })$(Get-CopyEntryName -No $no -Mailbox $i.mailbox)" } else { '' })
            $about.Deleted = $w.Deleted; $about.DeletedReason = "$($d.reason)"
            $about.Restored = $w.Restored; $about.RestoredTo = $(if ("$($b.outcome)" -ceq 'OK') { "$($b.folder)$(if ($b.inbox) { ', its folder is gone' })" } else { '' }); $about.RestoredReason = "$($b.reason)"
            $about.Erased = $w.Erased; $about.LeftAfterErasing = $w.Left; $about.ErasedReason = "$($z.reason)"
            $null = $list.Add([PSCustomObject]$about)
        }
        $r.Messages = @($list); $r.Kept = @($kept)
    }
    # What is not proven clean, by the last look at the mailboxes. The check is from before a restore
    $r.Doubt = [bool]($seen -and $plan -and -not $story.Restore -and $story.Verify.counts.doubt)
    $r.Clean = [bool]($seen -and $plan -and -not $story.Restore -and -not $dark -and -not $story.Verify.counts.doubt)
    $again = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    if ($story.Restore -and $plan) {
        foreach ($i in $plan.Rows) {
            if ($i.t -cne 'item' -or -not $story.Restore.Chosen.ContainsKey([int]$i.no)) { continue }
            if (-not $again.Contains("$($i.mailbox)")) { $again["$($i.mailbox)"] = @{ Chosen = 0; Back = 0; Unknown = 0 } }
            $x = $again["$($i.mailbox)"]; $b = $story.Restore.Outcome[[int]$i.no]
            $x.Chosen++
            if ($dark -or $b.outcome -ceq 'UNKNOWN') { $x.Unknown++ } elseif ($b.outcome -ceq 'OK' -or $b.code -ceq $script:RestoreThere) { $x.Back++ }
        }
    }
    $was = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($m in $seen.Rows) { if ($m -and ($m.state -cne 'clean' -or $m.notSought)) { $was["$($m.address)"] = [PSCustomObject]@{ Mailbox = "$($m.address)"; State = "$(if ($m.state -ceq 'left') { "$($m.left) left" } elseif ($m.state -ceq 'clean') { 'not looked for in others' } else { $m.state })"; Reason = "$($m.reason)" } } }
    $r.Mailboxes = @(
        foreach ($address in $again.Keys) {
            $x = $again[$address]
            $w = $was[$address]
            [PSCustomObject]@{
                Mailbox = $address; State = "$(if ($x.Back) { 'messages were put back' } elseif ($x.Unknown) { 'not known' } else { 'not checked again' })$(if ($w) { ", before that $($w.State)" })"
                Reason = "of $($x.Chosen) chosen to be restored $($x.Back) in the mailbox again$(if ($x.Unknown) { ", $($x.Unknown) not known" })$(if ($w) { "; the check before the restore: $($w.State)$(if ($w.Reason) { ", $($w.Reason)" })" })"
            }
        }
        if ($seen) { foreach ($address in $was.Keys) { if (-not $again.Contains($address)) { $was[$address] } } }
        elseif ($plan) {
            # Nobody has looked since the plan was made: what it has found may lie there still
            $with = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($i in $plan.Rows) { if ($i.t -ceq 'item' -or ($i.t -ceq 'skipped' -and $i.skip -cnotin 'in Recoverable Items', 'copy in a quarantine')) { $with["$($i.mailbox)"] = 1 + [int]$with["$($i.mailbox)"] } }
            foreach ($m in $plan.Rows) {
                if ($m.t -cne 'mailbox' -or $again.Contains("$($m.address)")) { continue }
                $n = [int]$with["$($m.address)"]
                if ($m.state -cne 'read') { [PSCustomObject]@{ Mailbox = "$($m.address)"; State = "$(if ($m.state -ceq 'left out') { 'left out' } else { 'not checked' })"; Reason = "$($m.reason)" } }
                elseif ($n) { [PSCustomObject]@{ Mailbox = "$($m.address)"; State = 'not checked again'; Reason = "$(Format-Count $n message) found in it before the plan was made" } }
            }
        }
        elseif ($found) { foreach ($m in $found.Rows) { if ($m.t -ceq 'mailbox' -and $m.state -cne 'Checked') { [PSCustomObject]@{ Mailbox = "$($m.address)"; State = 'not checked'; Reason = "$($m.reason)" } } } }
        elseif ($scope) { foreach ($m in $scope.Rows) { [PSCustomObject]@{ Mailbox = "$($m.address)"; State = 'not checked'; Reason = 'the search has no result' } } }
    )
    $r.Notes = @($notes)
    $r.Files = @($files)
    $r
}

# --- The file for people -----------------------------------------------------

# Where a long address, path or MessageId may go on in the next line, so that no word is broken in its middle
$script:ReportLong = New-Object regex '[^\s&;<>]{20,}'
$script:ReportBreak = New-Object regex '(?<=[@\\/_.=+-])(?=[^@\\/_.=+-])|(?<=\G.{24})(?=.)'
$script:ReportStyle = @'
body{font:14px/1.45 "Segoe UI",Arial,sans-serif;color:#1f2933;margin:24px;max-width:1500px}
h1{font-size:22px;margin:0 0 8px}h2{font-size:16px;margin:26px 0 6px}
.state{border-left:6px solid #8a94a0;background:#f1f3f5;padding:10px 14px;font-size:16px}
.Ok{border-color:#2e7d32;background:#e8f5e9}.Warning{border-color:#b26a00;background:#fff4e0}.Error{border-color:#c62828;background:#fdeaea}
table{border-collapse:collapse;margin:4px 0;width:100%}th,td{border:1px solid #cfd6dd;padding:4px 8px;text-align:left;vertical-align:top}
p,.state,.pair td:last-child{overflow-wrap:break-word}
th{background:#eef1f4;font-weight:600}table.pair{width:auto;min-width:50%}table.pair td:first-child{white-space:nowrap}
.hash{font-family:Consolas,monospace;font-size:12px;word-break:break-all;min-width:9em}.sub{color:#5b6670}.muted{color:#5b6670}
@page{size:A4 landscape;margin:10mm}
@media print{body{margin:0;font-size:11px}.hash{font-size:9px}th,td{padding:3px 5px}h2{break-after:avoid}tr{break-inside:avoid}}
'@

function ConvertTo-ReportPage {
    # The report as one page without scripts and without anything from outside
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Report, [Parameter(Mandatory)][string]$Made)
    $b = New-Object System.Text.StringBuilder
    $add = { param($Text) $null = $b.Append($Text).Append("`n") }
    $cell = {
        param([string]$t, $Whole)
        if ($script:ReportOdd.IsMatch($t)) { $t = if ($script:ReportHidden.IsMatch($t)) { ConvertTo-ReportHtml $t } else { [System.Net.WebUtility]::HtmlEncode($t) } }
        if (-not $Whole -and $t.Length -ge 20 -and $script:ReportLong.IsMatch($t)) { $t = $script:ReportLong.Replace($t, $soft) }
        $t
    }
    $soft = [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $script:ReportBreak.Replace($m.Value, '<wbr/>') }
    $table = {
        # A name of a column may be a list: the others stand below the first, each with a word before it or none
        param($Row, $Columns, $Class)
        & $add "<table$(if ($Class) { " class='$Class'" })><thead><tr>$(foreach ($c in $Columns) { "<th>$($c[1])</th>" })</tr></thead><tbody>"
        $cells = @(foreach ($c in $Columns) { [PSCustomObject]@{ Name = @($c[0])[0]; Under = @(@($c[0]) | Select-Object -Skip 1); Open = $(if ($c[2]) { "<td class=`"$($c[2])`">" } else { '<td>' }); Hash = $c[2] -ceq 'hash' } })
        foreach ($x in $Row) {
            $null = $b.Append('<tr>')
            foreach ($c in $cells) {
                $null = $b.Append($c.Open).Append((& $cell "$($x.($c.Name))" $c.Hash))
                foreach ($u in $c.Under) { if ("$($x.($u[0]))") { $null = $b.Append('<div class="sub">').Append($u[1]).Append((& $cell "$($x.($u[0]))")).Append('</div>') } }
                $null = $b.Append('</td>')
            }
            $null = $b.Append("</tr>`n")
        }
        & $add '</tbody></table>'
    }
    $title = ConvertTo-ReportHtml "Report of $($Report.Number)"
    & $add '<!DOCTYPE html>'
    & $add "<html lang=`"en`"><head><meta charset=`"utf-8`"><meta http-equiv=`"Content-Security-Policy`" content=`"default-src 'none'; style-src 'unsafe-inline'`"><title>$title</title><style>$script:ReportStyle</style></head><body>"
    & $add "<h1>$title</h1>"
    $level = if ($Report.Level -cin 'Ok', 'Warning', 'Error') { " $($Report.Level)" }
    & $add "<div class=`"state$level`">$(ConvertTo-ReportHtml $Report.Text)</div>"
    foreach ($n in $Report.Notes) { & $add "<p>$(ConvertTo-ReportHtml $n)</p>" }
    & $add "<p class=`"muted`">Made $(ConvertTo-ReportHtml $Made) from the journal and the files of the incident. It says what they say, not what is in the mailboxes now. It has no content of a message.</p>"
    & $add '<h2>Incident</h2>'
    & $table $Report.Facts @(@('Name', 'What'), @('Value', 'Value')) 'pair'
    & $add '<h2>Numbers</h2>'
    & $table @(foreach ($n in $Report.Numbers) { [PSCustomObject]@{ Part = $n.Part; Name = $n.Name; Value = $(if ($null -eq $n.Value) { 'not known' } else { $n.Value }) } }) @(@('Part', 'Step'), @('Name', 'What'), @('Value', 'Number')) 'pair'
    & $add "<h2>Mailboxes that are not proven clean ($($Report.Mailboxes.Count))</h2>"
    if ($Report.Mailboxes) { & $table $Report.Mailboxes @(@('Mailbox', 'Mailbox'), @('State', 'State'), @('Reason', 'Reason')) } else { & $add "<p>$(if ($Report.Clean) { 'None: the last check has read all of them.' } elseif ($Report.Doubt) { 'None of those that were checked. The list of the mailboxes may not have been complete, so there may be others.' } else { 'Not known: the files of the incident do not say that all mailboxes were checked after the last change.' })</p>" }
    & $add "<h2>Messages of the plan ($($Report.Messages.Count))</h2>"
    if ($Report.Messages) {
        # Few and wide columns, so that they fit on a sheet of paper: what belongs together stands in one cell
        $columns = @(@('No', 'No.'), @(@('Mailbox', @('Folder', '')), 'Mailbox and folder'), @(@('Subject', @('Sender', 'from '), @('Received', '')), 'Message'), @('Copy', 'Copy'), @(@('Deleted', @('DeletedReason', '')), 'Deletion'))
        if (@($Report.Messages | Where-Object { $_.Restored }).Count) { $columns += , @(@('Restored', @('RestoredTo', 'to '), @('RestoredReason', '')), 'Restore') }
        if (@($Report.Messages | Where-Object { $_.Erased }).Count) { $columns += , @(@('Erased', @('LeftAfterErasing', 'left after it: '), @('ErasedReason', '')), 'Erasing') }
        & $table $Report.Messages $columns
        & $add '<h2>Copies in the quarantine</h2>'
        & $table $Report.Messages @(@('No', 'No.'), @('Copy', 'Copy'), @('CopyReason', 'Reason'), @('CopyPlace', 'Folder below that of the copies'), @('Sha256', 'SHA-256 of the message', 'hash'), @('CopySha256', 'SHA-256 of the copy', 'hash'), @('MessageId', 'MessageId'))
    } else { & $add '<p>No message is known from a plan.</p>' }
    if ($Report.Kept) {
        & $add "<h2>Found and kept out of the plan ($($Report.Kept.Count))</h2>"
        & $table $Report.Kept @(@('Mailbox', 'Mailbox'), @('Folder', 'Folder'), @('Received', 'Received'), @('Sender', 'Sender'), @('Subject', 'Subject'), @('Why', 'Why'), @('MessageId', 'MessageId'))
    }
    & $add '<h2>History</h2>'
    & $table $Report.History @(@('Time', 'Time'), @('Who', 'Who'), @('What', 'What'))
    & $add '<h2>Files of the incident</h2>'
    & $table $Report.Files @(@('File', 'File'), @('What', 'What'), @('Sha256', 'SHA-256 in the journal', 'hash'), @('State', 'Now'))
    & $add '</body></html>'
    $b.ToString()
}

# --- The CSV -----------------------------------------------------------------

function ConvertTo-ReportRow {
    # The report as rows of one CSV: what Row says a row is. Every row has all columns
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Report, [Parameter(Mandatory)][string]$Made)
    $names = 'Row', 'Incident', 'Step', 'Name', 'Value', 'No', 'Mailbox', 'Folder', 'Received', 'Sender', 'Subject', 'MessageId', 'Copy', 'CopyReason', 'CopyPlace', 'Sha256', 'CopySha256', 'Deleted', 'DeletedReason', 'Restored', 'RestoredTo', 'RestoredReason', 'Erased', 'LeftAfterErasing', 'ErasedReason', 'State', 'Reason'
    $row = {
        param($Kind, $With, $Of)
        $x = [ordered]@{}
        foreach ($n in $names) { $x[$n] = '' }
        $x.Row = $Kind; $x.Incident = $Report.Number
        if ($Of) { foreach ($p in $Of.PSObject.Properties) { if ($x.Contains($p.Name)) { $v = $p.Value; $x[$p.Name] = if ($v -is [int]) { $v } elseif ($script:ReportHidden.IsMatch("$v")) { ConvertTo-LiteralText $v } else { "$v" } } } }
        if ($With) { foreach ($n in $With.Keys) { $x[$n] = $(if ($With[$n] -is [int]) { $With[$n] } else { ConvertTo-LiteralText $With[$n] }) } }
        [PSCustomObject]$x
    }
    & $row 'incident' @{ Name = 'Report made'; Value = $Made }
    foreach ($f in $Report.Facts) { & $row 'incident' $null $f }
    foreach ($n in $Report.Notes) { & $row 'note' @{ Value = $n } }
    foreach ($n in $Report.Numbers) { & $row 'number' @{ Step = $n.Part; Name = $n.Name; Value = $(if ($null -eq $n.Value) { 'not known' } else { $n.Value }) } }
    foreach ($m in $Report.Messages) { & $row 'message' $null $m }
    foreach ($m in $Report.Kept) { & $row 'not in the plan' @{ Reason = $m.Why } $m }
    foreach ($m in $Report.Mailboxes) { & $row 'mailbox' $null $m }
    foreach ($h in $Report.History) { & $row 'history' @{ Name = $h.Time; Value = $h.What; State = $h.Who } }
    foreach ($f in $Report.Files) { & $row 'file' @{ Name = $f.File; Value = $f.What; Sha256 = $f.Sha256; State = $f.State } }
}

# --- Both are written, or none -----------------------------------------------

function Get-ReportPath {
    # Html and Csv: the names both files get, taken literally. Throws when such a file cannot be made
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$File)
    if (-not [System.IO.Path]::IsPathRooted($File)) { throw 'The report needs a whole path' }
    $folder = [System.IO.Path]::GetDirectoryName($File)
    $leaf = $File.Substring($File.LastIndexOfAny([char[]]@('\', '/', [System.IO.Path]::DirectorySeparatorChar)) + 1)
    # A colon would write into a hidden stream of another file
    if (-not $folder -or -not $leaf.Trim() -or $leaf.IndexOfAny([char[]]':*?"<>|') -ge 0 -or $leaf -match '[\x00-\x1F]') { throw "This is not a name for a file: $leaf" }
    if (-not [System.IO.Directory]::Exists($folder)) { throw "There is no folder $folder" }
    $base = $leaf -replace '\.html?\z'
    if (-not $base.Trim(' ', '.')) { throw "This is not a name for a file: $leaf" }
    $root = [System.IO.Path]::GetFullPath((Get-IncidentRoot)).TrimEnd('\', '/')
    if ("$([System.IO.Path]::GetFullPath($folder).TrimEnd('\', '/'))$([System.IO.Path]::DirectorySeparatorChar)".StartsWith("$root$([System.IO.Path]::DirectorySeparatorChar)", [System.StringComparison]::OrdinalIgnoreCase)) { throw 'The folder of the incidents has the proof itself. Save the report somewhere else' }
    [PSCustomObject]@{ Html = "$folder$([System.IO.Path]::DirectorySeparatorChar)$base.html"; Csv = "$folder$([System.IO.Path]::DirectorySeparatorChar)$base.csv" }
}

function Save-IncidentReport {
    <#
    .SYNOPSIS
        Job: write the report of an incident as a page and as a CSV with the same name. Returns Html,
        Csv and Messages. Throws when one of them cannot be written, and then neither is there.
    .PARAMETER File
        Path of the page as the operator has chosen it. One that is there is replaced: the dialog has
        asked. It has not asked about the CSV, so one that is there is not touched.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$File)
    $to = Get-ReportPath -File $File
    if ([System.IO.File]::Exists($to.Csv)) { throw "$(Split-Path $to.Csv -Leaf) is there already. Choose another name" }
    $report = Get-IncidentReport -Path $Path
    $made = Format-LocalTime ([datetime]::UtcNow) -Zone
    $mark = [guid]::NewGuid().ToString('N')
    $html = "$($to.Html).$mark.tmp"; $csv = "$($to.Csv).$mark.tmp"
    $placed = $false
    try {
        [System.IO.File]::WriteAllText($html, (ConvertTo-ReportPage -Report $report -Made $made), (New-Object System.Text.UTF8Encoding $false))
        Export-CsvFile -Data @(ConvertTo-ReportRow -Report $report -Made $made) -Path $csv
        [System.IO.File]::Move($csv, $to.Csv)
        $placed = $true
        if ([System.IO.File]::Exists($to.Html)) { [System.IO.File]::Replace($html, $to.Html, [NullString]::Value) } else { [System.IO.File]::Move($html, $to.Html) }
    } catch {
        $why = Get-PlainError $_
        if ($placed) { try { [System.IO.File]::Delete($to.Csv) } catch { $why = "$why. $($to.Csv) is there without its page" } }
        throw "The report was not written: $why"
    } finally { foreach ($f in $html, $csv) { try { [System.IO.File]::Delete($f) } catch {} } }
    [PSCustomObject]@{ Html = $to.Html; Csv = $to.Csv; Messages = $report.Messages.Count }
}
