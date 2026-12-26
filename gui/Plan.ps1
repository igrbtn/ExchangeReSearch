<#
.SYNOPSIS
    The tab Incident and its folder: what is written of a search, the step Plan, and the
    incidents that were left unfinished.
.DESCRIPTION
    The entry in the journal of the incident comes before the action, docs/design.md, section 7.
    Opening an incident reads its folder and nothing else: it asks no server.
    Nothing here copies, deletes or moves a message: that is in gui/Copy.ps1, gui/Delete.ps1 and
    gui/Restore.ps1.
#>

# Mailboxes left out of a plan that the logs name. The plan itself has them all
$script:LeftOutNamed = 20

function New-IncidentRecord {
    # What the tab holds of the incident on the page
    [CmdletBinding()]
    param()
    @{
        # New-IncidentHandle, and what to say about the rights of its folder
        Folder = $null; Warning = ''
        # The search that is written now: Entry (its number in the journal), Number (of its files), Scope and ScopeSha
        Search = $null
        # Path, Sha256, Number, Fact, Table, Reason (why it is out of date), Stamp of the file, Changed (other ticks)
        Plan = $null; Making = $null
        # gui/Copy.ps1: the copies of the plan, and the checks and the question before them
        Copy = $null; Asking = $null
        # gui/Delete.ps1: the deletion of the plan and the check after it
        Delete = $null
        # gui/Restore.ps1: the restore, and the list with the ticks before it. gui/Report.ps1: the entry CONCLUDED
        Restore = $null; Choice = $null; Closed = $null
        # gui/Erase.ps1: the erasing. Turn: Restore or Erase, whichever was confirmed last
        # Held: Get-PageHeld, the mailboxes that nothing is erased from now
        Erase = $null; Turn = ''; Held = $null
        # Get-StoryFault: a file of it was changed, so nothing on the page is proven. Stamp: how the files
        # looked when that was found out (Update-PageFault)
        Fault = $null; Stamp = $null
        # Search or Plan
        View = 'Search'; NextLook = [datetime]::MinValue
        # The page says how old the results are: once a minute anew
        NextAge = [datetime]::MinValue
        # Tables of the search that are not filled yet while a plan is shown
        Behind = @()
    }
}

function Get-AgeText {
    # Of what time the results on the page are, and whether a plan can still be made of them
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search)
    if ($Search.Phase -ne 'Ended' -or -not $Search.Age) { return '' }
    $age = Get-SearchAge -Progress $Search.Progress -Parts $Search.Parts
    if ($age.Wrong) { return "How old these results are cannot be told: $($age.Wrong). A plan needs a new search" }
    $hours = [int](Get-AppSettings).SearchValidHours
    $old = $age.Seconds -ge $hours * 3600
    "$(if ($Search.Parts.Count -gt 1) { 'The oldest results are' } else { 'Results' }) of a search begun at $(Format-LocalTime $age.Began), $(Format-Age $age.Seconds) ago$(if ($old) { ". A plan needs one begun less than $(Format-Count $hours hour) ago (Settings): search again" })"
}

function Get-OpenPlan {
    [CmdletBinding()]
    param()
    $script:App.Incident.Record.Plan
}

# --- A search is written -----------------------------------------------------

function Start-IncidentRecord {
    <#
    .SYNOPSIS
        Write that a search begins: with the list of its mailboxes, none of them checked. Throws
        when that is not on the disk, and then the search does not begin.
    .PARAMETER Again
        The rest of the search on the page.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search, [switch]$Again)
    $r = $script:App.Incident.Record
    $s = $Search
    if ($r.Folder -and $r.Folder.Damage) {
        if ($Again) { throw "The incident $($r.Folder.Number) can only be looked at: $($r.Folder.Damage). Press Search for a new one" }
        Close-Incident -Incident $r.Folder
        $r = $script:App.Incident.Record = New-IncidentRecord
    }
    # What was copied belongs to its plan: another search is another incident
    if ($r.Copy) {
        if ($Again) { throw "Messages of $($r.Folder.Number) were copied already, and its search is over. Press Search for a new one" }
        Close-IncidentRecord -Reason 'a new search was started'
        $r = $script:App.Incident.Record
    }
    if (-not $r.Folder) {
        $r.Folder = New-Incident -With @{ operator = (Get-OperatorName); computer = [Environment]::MachineName; program = $script:ProgramVersion }
        $r.Warning = "$(Get-FolderWarning -Path $r.Folder.Path)"
    }
    $path = $r.Folder.Path
    $former = $r.Search
    # Before the first mailbox is read: the age of the results counts from here
    $began = [datetime]::UtcNow; $uptime = Get-UptimeSec
    try { $number = [math]::Max((Get-NextFileNumber -Path $path -Kind 'scope'), (Get-NextFileNumber -Path $path -Kind 'search')) } catch { throw "The folder of the incident cannot be read: $(Get-PlainError $_)" }
    $scope = if ($Again) { $r.Search }
    if (-not $scope) {
        $file = Get-IncidentFilePath -Path $path -Kind 'scope' -Number $number
        try { $sha = Write-IncidentFile -Path $file -Kind 'scope' -Fact ([ordered]@{ incident = $r.Folder.Number; mailboxes = @($s.Mailbox).Count }) -Line ([string[]]@(ConvertTo-ScopeText -Mailbox $s.Mailbox)) }
        catch { throw "The list of the mailboxes cannot be written: $(Get-PlainError $_)" }
        $scope = @{ Scope = (Split-Path $file -Leaf); ScopeSha = $sha }
    }
    if ($r.Plan) { Set-PlanExpired -Reason 'a new search was started' }
    $entry = Add-IncidentEntry -Incident $r.Folder -Type INTENT -With @{
        action = 'Search'; search = $number; again = [bool]$Again; before = $(if ($Again) { [int]$former.Outcome } else { 0 }); scope = $scope.Scope; scopeSha256 = $scope.ScopeSha; total = @($s.Mailbox).Count
        condition = (ConvertTo-ConditionFact -Condition $s.Condition -Unit "$($s.Unit)"); text = (Format-SearchCondition $s.Condition); server = $s.Server; ews = $s.Connection.Uri.Authority
        operator = (Get-OperatorName); target = $s.Target; where = $s.Where; doubt = $s.Doubt
    }
    # Outcome: the entry of the journal that says what was found. Until it is there nothing goes on from this
    $r.Search = @{ Entry = $entry; Number = $number; Scope = $scope.Scope; ScopeSha = $scope.ScopeSha; Outcome = 0; Former = $former; Began = $began; Uptime = $uptime }
    $r.Plan = $null
    $r.View = 'Search'
}

function Undo-IncidentRecord {
    # The search that was written down did not start
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reason)
    $r = $script:App.Incident.Record
    if (-not $r.Search -or -not $r.Search.Entry) { return }
    $entry = $r.Search.Entry
    # The page still shows the search before it
    $r.Search = $r.Search.Former
    $null = Add-IncidentEntry -Incident $r.Folder -Type RESULT -With @{ of = $entry; action = 'Search'; result = 'FAILED'; reason = $Reason }
}

function Complete-IncidentRecord {
    # Write what a search has found, in whatever way it ended. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Search, [Parameter(Mandatory)][string]$Result, [Parameter(Mandatory)][string]$Text)
    $r = $script:App.Incident.Record
    $s = $Search
    if (-not $r.Search -or -not $r.Search.Entry) { return }
    $entry = $r.Search.Entry
    $r.Search.Entry = 0
    $r.Search.Former = $null
    # When this part has read. The search before Continue has the same table
    $s.Parts = $s.Parts.Clone()
    $s.Parts["$($r.Search.Number)"] = [PSCustomObject][ordered]@{ search = $r.Search.Number; started = (Format-UtcTime $r.Search.Began); uptime = $r.Search.Uptime; ended = (Format-UtcTime ([datetime]::UtcNow)); computer = [Environment]::MachineName }
    $s.Age = Get-SearchAge -Progress $s.Progress -Parts $s.Parts
    $counts = [ordered]@{}
    foreach ($name in 'Checked', 'Messages', 'With', 'Similar', 'SimilarWith', 'Cut', 'Recoverable') { $counts[$name] = [int]$s.Control[$name] }
    $file = Get-IncidentFilePath -Path $r.Folder.Path -Kind 'search' -Number $r.Search.Number
    $sha = Write-IncidentFile -Path $file -Kind 'search' -Fact ([ordered]@{ incident = $r.Folder.Number; search = $r.Search.Number; counts = $counts; parts = @($s.Parts.Values) }) -Line (ConvertTo-SearchText -Progress $s.Progress)
    $r.Search.Outcome = Add-IncidentEntry -Incident $r.Folder -Type RESULT -With @{
        of = $entry; action = 'Search'; search = $r.Search.Number; result = $Result; file = (Split-Path $file -Leaf); sha256 = $sha; counts = $counts
        interrupted = [bool]$s.Interrupted; reason = "$($s.Reason)"; text = $Text; known = @($s.Control.Known | Where-Object { $_ })
    }
}

function Close-IncidentRecord {
    # The page lets go of its incident. What is not finished stays in the list
    [CmdletBinding()]
    param([string]$Reason = 'New search')
    $r = $script:App.Incident.Record
    Stop-IncidentPlan -Reason $Reason
    Stop-VerifyNow -Reason $Reason
    if ($r.Folder) {
        if ($r.Folder.Lock -and -not $r.Folder.Damage) { try { $null = Add-IncidentEntry -Incident $r.Folder -Type CLOSED -With @{ reason = $Reason } } catch { Write-AsyncLog ERROR "$_" } }
        Close-Incident -Incident $r.Folder
    }
    $script:App.Incident.Record = New-IncidentRecord
}

# --- The plan ----------------------------------------------------------------

function Get-SetQuarantine {
    # The quarantine mailbox as it stands in the settings. Looked at once a second while a plan is
    # open: the file is read again only when it has changed
    [CmdletBinding()]
    param()
    $stamp = Get-FileStamp -Path (Join-Path $script:AppDataPath 'settings.json')
    $kept = $script:App.Incident.Quarantine
    if (-not $kept -or $kept.Stamp -cne $stamp) {
        $value = "$((Get-AppSettings).QuarantineMailbox)".Trim()
        # The file is held by somebody: what was known stays
        if ($script:SettingsUnread) { if (-not $kept) { throw "The settings cannot be read: $script:SettingsUnread" } } else { $kept = $script:App.Incident.Quarantine = @{ Stamp = $stamp; Value = $value } }
    }
    $kept.Value
}

function Start-IncidentPlan {
    # Make plan and Make new plan. It reads what is missing and writes a file, no more
    [CmdletBinding()]
    param([AllowEmptyCollection()][string[]]$Exclude = @())
    $r = $script:App.Incident.Record
    $s = $script:App.Search.Incident
    if ($r.Making -or $s.Phase -ne 'Ended' -or $r.Copy -or $r.Asking) { return }
    $said = ''
    $entry = 0
    try {
        $connection = Get-SearchConnection
        if ($s.Server -ne $script:AppState.Server) { throw "This was found on $($s.Server), and the window is connected to $($script:AppState.Server). Search again" }
        if (-not $r.Folder) { throw 'The search is not in the folder of an incident. Search again' }
        if ($r.Folder.Damage) { throw "The incident $($r.Folder.Number) can only be looked at: $($r.Folder.Damage). Search again" }
        if (-not $r.Search -or -not $r.Search.Outcome) { throw 'What was found is not written in the folder of the incident, and a plan has to name it. Search again' }
        if ($r.Plan) { $why = Test-IncidentPlan -File; if ($why) { throw "The plan is out of date: $why. Search again" } }
        $number = Get-NextFileNumber -Path $r.Folder.Path -Kind 'plan'
        $path = Get-IncidentFilePath -Path $r.Folder.Path -Kind 'plan' -Number $number
        $target = "$($r.Folder.Number) plan $number"
        $set = Get-AppSettings
        $quarantine = Get-SetQuarantine
        $with = @{
            Path = $path; Mailbox = $s.Mailbox; Progress = $s.Progress; Control = $s.Control; Condition = $s.Condition; Connection = $connection; Exclude = $Exclude
            Minutes = [int]$set.PlanValidMinutes; Hours = [int]$set.SearchValidHours; Parts = $s.Parts; Quarantine = $(if ($quarantine -and $s.Map[$quarantine]) { "$($s.Map[$quarantine])" } else { $quarantine })
            With = [ordered]@{
                incident = $r.Folder.Number; plan = $number; search = $r.Search.Number; searchResult = $r.Search.Outcome; server = $s.Server; ews = $connection.Uri.Authority; quarantine = $quarantine
                condition = (ConvertTo-ConditionFact -Condition $s.Condition -Unit "$($s.Unit)"); text = (Format-SearchCondition $s.Condition); interrupted = [bool]$s.Interrupted; doubt = "$($s.Doubt)"
            }
        }
        $request = New-PlanRequest -Name $target -With $with
        Write-ShellLog -Action 'Plan' -Target $target -Result STARTED -Details "$(Format-SearchCondition $s.Condition)$(if ($Exclude) { "; left out $(Format-Count $Exclude.Count mailbox): $(@($Exclude | Select-Object -First $script:LeftOutNamed) -join ', ')$(if ($Exclude.Count -gt $script:LeftOutNamed) { ' and more, the plan has them all' })" }); nothing is copied or deleted"
        $said = $target
        $entry = Add-IncidentEntry -Incident $r.Folder -Type INTENT -With @{ action = 'Plan'; plan = $number; search = $r.Search.Number; searchResult = $r.Search.Outcome; leftOut = @($Exclude | Select-Object -First $script:LeftOutNamed); leftOutCount = $Exclude.Count }
        $making = @{ Entry = $entry; Number = $number; Path = $path; Target = $target; Job = $null }
        $making.Job = Start-Request -Request $request -State @{ Making = $making } -OnComplete {
            param($result, $state)
            Complete-IncidentPlan -Making $state.Making -Plan (@($result) | Select-Object -First 1)
        } -OnError {
            param($err, $state)
            Complete-IncidentPlan -Making $state.Making -Failure "$err"
        } -OnStale {
            param($reason, $state)
            Complete-IncidentPlan -Making $state.Making -Failure 'the connection has changed meanwhile'
        }
        $r.Making = $making
    } catch {
        $why = "$_"
        if ($entry) { try { $null = Add-IncidentEntry -Incident $r.Folder -Type RESULT -With @{ of = $entry; action = 'Plan'; result = 'FAILED'; reason = $why } } catch { $why = "$why $_" } }
        if ($said) { try { Write-ShellLog -Action 'Plan' -Target $said -Result FAILED -Details $why } catch { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "No plan was made. $why"
        Show-Incident
        return
    }
    Show-SearchHint -Tab 'Incident' -Text "Making the plan: the properties of the mailboxes with a message are read" -Level 'Working'
    Show-Incident
}

function Complete-IncidentPlan {
    # The job has ended. The plan counts only when it is in the journal
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Making, $Plan, [string]$Failure)
    $r = $script:App.Incident.Record
    # Given up already
    if (-not $r.Making -or $r.Making.Entry -ne $Making.Entry) { return }
    $r.Making = $null
    if (-not $Failure -and -not ($Plan -and $Plan.Sha256)) { $Failure = 'the job gave no plan' }
    if (-not $Failure) {
        $f = $Plan.Fact
        try {
            $null = Add-IncidentEntry -Incident $r.Folder -Type PLAN -With @{
                of = $Making.Entry; plan = $Making.Number; file = (Split-Path $Making.Path -Leaf); sha256 = $Plan.Sha256; made = $f.made; until = $f.until; uptime = $f.uptime
                computer = $f.computer; operator = $f.operator; server = $f.server; ews = $f.ews; searchResult = $f.searchResult; searched = $f.searched; doubt = $f.doubt; quarantine = $f.quarantine; condition = $f.condition; counts = $f.counts
            }
            $c = $f.counts
            Write-ShellLog -Action 'Plan' -Target $Making.Target -Result OK -Details "$((Get-PlanState -Fact $f).Text); on hold $($c.onHold); hold not known $($c.holdNotKnown); not read $($c.notRead); left out $($c.leftOut); calendar entries $($c.calendar), of other meetings $($c.calendarHeld); not mail $($c.notMail); similar $($c.similar); held back $($c.heldBack); in Recoverable Items $($c.recoverable); SHA-256 $($Plan.Sha256)"
            # Where the operator cannot change it. Without its source nothing is written: the page Delete says so
            $null = Write-WindowsEvent -Kind PLAN -Text "$($Making.Target). $((Get-PlanState -Fact $f).Text). Searched for: $($f.text). Operator $($f.operator). SHA-256 of the plan $($Plan.Sha256)."
        } catch { $Failure = "$_" }
    }
    if ($Failure) {
        $why = $Failure
        if (-not $r.Folder.Damage) { try { $null = Add-IncidentEntry -Incident $r.Folder -Type RESULT -With @{ of = $Making.Entry; action = 'Plan'; plan = $Making.Number; result = 'FAILED'; reason = $Failure } } catch { $why = "$why $_" } }
        try { Write-ShellLog -Action 'Plan' -Target $Making.Target -Result FAILED -Details $Failure } catch { if ("$_" -ne $Failure) { $why = "$why $_" } }
        Show-SearchHint -Tab 'Incident' -Text "No plan was made. $why"
        Show-IncidentTables
        return
    }
    Set-OpenPlan -Plan $Plan -Path $Making.Path
    $r.View = 'Plan'
    Show-SearchHint -Tab 'Incident'
    # Headers may have been compared: the numbers of the search are others now
    $script:App.Search.Incident.Drawn = -1
    Show-IncidentTables
    Set-ShellReadStatus -Text "Incident: $((Get-PlanState -Fact $Plan.Fact -Reason (Get-OpenPlan).Reason).Text)" -Tab 'Incident'
}

function Set-OpenPlan {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan, [Parameter(Mandatory)][string]$Path, [string]$Reason)
    $r = $script:App.Incident.Record
    $r.Plan = @{ Path = $Path; Sha256 = $Plan.Sha256; Number = [int]$Plan.Fact.plan; Fact = $Plan.Fact; Table = $Plan.Table; Items = $Plan.Items; Reason = $Reason; Stamp = (Get-FileStamp -Path $Path); Changed = $false; Drawn = $false }
    if ($Plan.Table) { $Plan.Table.add_ColumnChanged({ $p = Get-OpenPlan; if ($p) { $p.Changed = $true } }) }
}

function Get-FileStamp {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $f = New-Object System.IO.FileInfo $Path
    if ($f.Exists) { "$($f.Length) $($f.LastWriteTimeUtc.Ticks)" } else { 'gone' }
}

function Stop-IncidentPlan {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reason)
    $making = $script:App.Incident.Record.Making
    if (-not $making) { return }
    $null = Stop-AsyncJob -Job $making.Job
    Complete-IncidentPlan -Making $making -Failure "stopped: $Reason"
}

function Test-IncidentPlan {
    <#
    .SYNOPSIS
        Before each use of the plan on the page: why it is out of date, or nothing. Once out of
        date it stays so, and the journal says why.
    .PARAMETER File
        Compare the SHA-256 also when the file looks the same.
    .PARAMETER Condition
        Compare what is typed on the page too.
    #>
    [CmdletBinding()]
    param([switch]$File, [switch]$Condition)
    $p = Get-OpenPlan
    if (-not $p) { return 'there is no plan' }
    if ($p.Reason) { return $p.Reason }
    # Its copies have begun: it cannot run out any more, and what is wrong now may be right later
    $begun = [bool]$script:App.Incident.Record.Copy
    $why = ''
    $stamp = Get-FileStamp -Path $p.Path
    if ($File -or $stamp -cne $p.Stamp) { $why = Test-IncidentFile -Path $p.Path -Sha256 $p.Sha256; $p.Stamp = $stamp }
    if (-not $why) {
        $now = @{ Now = [datetime]::UtcNow; Uptime = (Get-UptimeSec); Computer = [Environment]::MachineName; Operator = (Get-OperatorName) }
        if ($script:AppState.Connected) { $now.Server = "$($script:AppState.Server)" }
        if ($script:App.Ews.Answer -and $script:App.Ews.Answer.Ok) { $now.Ews = ([uri]$script:App.Ews.Answer.Address).Authority }
        if ($Condition) { $now.Condition = try { Get-ConditionKey (ConvertTo-ConditionFact -Condition (Get-TabCondition -Tab 'Incident') -Unit "$($script:App.Ui.Incident.TxtUnit.Text)".Trim()) } catch { 'not valid' } }
        try { $now.Quarantine = Get-SetQuarantine } catch { Write-AsyncLog ERROR "$_" }
        $why = Get-PlanReason -Fact $p.Fact @now -Begun:$begun
    }
    if ($why -and -not $begun) { Set-PlanExpired -Reason $why }
    $why
}

function Set-PlanExpired {
    # From now on, also after the next start of the program
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Reason)
    $r = $script:App.Incident.Record
    if (-not $r.Plan -or $r.Plan.Reason) { return }
    $r.Plan.Reason = $Reason
    # It takes away the right to begin, and that was used
    if ($r.Copy) { return }
    # The line at the bottom still says until when it is valid
    Set-ShellReadStatus -Text "Incident: $((Get-PlanState -Fact $r.Plan.Fact -Reason $Reason).Text)" -Tab 'Incident'
    if ($r.Folder.Damage) { return }
    try { $null = Add-IncidentEntry -Incident $r.Folder -Type EXPIRED -With @{ plan = $r.Plan.Number; reason = $Reason } }
    catch { Show-SearchHint -Tab 'Incident' -Text "That the plan is out of date is not in its journal. $_" }
}

function Get-PlanLeftOut {
    # Addresses without a tick
    [CmdletBinding()]
    param()
    $p = Get-OpenPlan
    if ($p -and $p.Table) { foreach ($row in $p.Table.Select('Include = false')) { "$($row['Mailbox'])" } }
}

function Test-PlanChoice {
    # Whether the ticks are others than those of the plan
    [CmdletBinding()]
    param()
    $p = Get-OpenPlan
    if (-not $p -or -not $p.Table) { return $false }
    # Mailboxes whose messages are in the plan and those with a tick
    $on = @($p.Table.Select('Include = true')).Count
    $on -ne $p.Fact.counts.mailboxes -or @($p.Table.Select('Include = false AND Planned = true')).Count -gt 0
}

function Update-IncidentPlan {
    # Several times a second. The time, the server and the file are looked at once a second
    [CmdletBinding()]
    param()
    $r = $script:App.Incident.Record
    if (-not $r.Plan) { return }
    if ($r.Copy) { Update-PlanCopy; return }
    if ($r.Plan.Changed) { $r.Plan.Changed = $false; Show-Incident }
    # Whether the plan still holds goes before the tables below it
    if (-not $r.Plan.Reason -and [datetime]::UtcNow -ge $r.NextLook) {
        $r.NextLook = [datetime]::UtcNow.AddSeconds(1)
        if (Test-IncidentPlan) { Show-Incident }
        return
    }
    if ($r.Behind) { $next, $rest = $r.Behind; $r.Behind = @($rest | Where-Object { $_ }); & $next }
}

function Show-PlanView {
    # Back to the plan of this search. What is typed on the page has to be the same still
    [CmdletBinding()]
    param()
    if (-not (Get-OpenPlan)) { return }
    $null = Test-IncidentPlan -File -Condition
    $script:App.Incident.Record.View = 'Plan'
    Show-Incident
}

function Show-IncidentPlan {
    # The step Plan: the state, the buttons and both tables. The table is filled once: the ticks are in it
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $p = $r.Plan
    $view = Get-PlanState -Fact $p.Fact -Reason $p.Reason
    $other = -not $p.Reason -and (Test-PlanChoice)
    $ui.StateBar.Tag = $view.Level
    $ui.LblState.Text = $view.Text
    $c = $p.Fact.counts
    $more = @(
        "Searched for: $($p.Fact.text)$(if ("$($p.Fact.condition.unit)") { ", only in $($p.Fact.condition.unit)" })."
        if ($p.Fact.interrupted) { 'The search was stopped before its end' }
        if ($searched = ConvertTo-UtcTime $p.Fact.searched) { "Search begun at $(Format-LocalTime $searched), $(Format-Age ((ConvertTo-UtcTime $p.Fact.made) - $searched).TotalSeconds) before the plan" }
        if ($c.calendar) { "$(Format-Count $c.calendar 'calendar entry') of the invitation among them" }
        if ($c.notRead) { "$(Format-Count $c.notRead mailbox) could not be checked: the message may be there too" }
        if ($c.heldBack) { "$(Format-Count $c.heldBack message) held back: only the beginning of the MessageId is known" }
        if ($c.calendarHeld) { "$(Format-Count $c.calendarHeld 'calendar entry') held back: somebody else than the sender of the invitation has called the meeting. Export list names them" }
        if ($c.copies) { "$(Format-Count $c.copies message) not in the plan: in a mailbox that was a quarantine before, or in a folder of quarantine copies. Nothing is deleted there" }
        if ($c.notMail) { "$(Format-Count $c.notMail message) not in the plan: a contact, a task or the like, not mail" }
        if ($c.leftOut) { "$(Format-Count $c.leftOut mailbox) left out by you with $(Format-Count $c.leftOutMessages message)$(if ($c.leftOutNotRead) { ", $($c.leftOutNotRead) of them could not be checked" })" }
        if ($c.recoverable) { "$(Format-Count $c.recoverable message) in Recoverable Items not in the plan: this version leaves them there" }
        if ("$($p.Fact.doubt)") { "$($p.Fact.doubt)" }
        if ($r.Warning) { $r.Warning }
        if ($other) { 'The ticks are not those of this plan. A plan is never changed: press Make new plan' }
    )
    $ui.LblDetail.Text = $more -join "`n"
    $ui.LblDetail.Visibility = 'Visible'
    # A tick that is changed now would not be in the plan that is being made
    $ui.GridPlan.IsEnabled = -not $r.Making -and -not $r.Asking
    $ui.BtnCopy.Visibility = if (-not $p.Reason -and -not $other -and -not $r.Making -and -not $r.Folder.Damage -and $c.messages) { 'Visible' } else { 'Collapsed' }
    $ui.BtnCopy.IsEnabled = -not $r.Asking
    $ui.BtnNewPlan.Visibility = if ($other -and -not $r.Making -and -not $r.Asking) { 'Visible' } else { 'Collapsed' }
    $ui.BtnSearchAgain.Visibility = if ($p.Reason) { 'Visible' } else { 'Collapsed' }
    $ui.BtnBack.Visibility = 'Visible'
    $ui.LblPlan.Text = "Plan $($p.Number) of $($p.Fact.incident)"
    $ui.LblPlanInfo.Text = 'What would be deleted. Untick a mailbox to leave it out'
    if (-not $p.Drawn) {
        $p.Drawn = $true
        Set-GridTable -Grid $ui.GridPlan -Table $p.Table
        Set-GridTable -Grid $ui.GridNumbers -Table (ConvertTo-DataTable @(Get-PlanNumber -Fact $p.Fact))
    }
}

function Export-IncidentPlan {
    # The list of the plan, also of one that is out of date: only a file that was changed gives none
    [CmdletBinding()]
    param()
    $p = Get-OpenPlan
    if (-not $p) { return }
    if ((Get-PageStep) -ceq 'Erase') { Export-PlanErase; return }
    if ($script:App.Incident.Record.Restore) { Export-PlanRestore; return }
    if ($script:App.Incident.Record.Delete) { Export-PlanDeletion; return }
    if ($script:App.Incident.Record.Copy) { Export-PlanCopy; return }
    try {
        $path = Get-SavePath -DefaultName "$($p.Fact.incident)-plan-$($p.Number)"
        if (-not $path) { return }
        # The dialog may have been open for long
        $null = Test-IncidentPlan
        $null = Start-Request -Request (New-PlanExportRequest -PlanPath $p.Path -Sha256 $p.Sha256 -Path $path -Reason $p.Reason) -State @{ Path = $path } -OnComplete {
            param($result, $state)
            Set-ShellStatus "Exported $([int]@($result)[0]) rows to $($state.Path)"
        } -OnError {
            param($err)
            Set-ShellStatus "Export error: $err"
            $null = Test-IncidentPlan -File
            Show-Incident
        }
    } catch { Set-ShellStatus "Export error: $_" }
}

# --- Incidents that are not finished -----------------------------------------

function Update-UnfinishedList {
    [CmdletBinding()]
    param()
    try {
        $null = Start-Request -Request (New-IncidentListRequest -Root (Get-IncidentRoot) -All:([bool]$script:App.Ui.Incident.ChkFinished.IsChecked)) -OnComplete {
            param($result)
            Set-UnfinishedList -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err)
            Set-UnfinishedList -Answer ([PSCustomObject]@{ Rows = @(); Errors = @("The incidents that are not finished are not known: $err") })
        }
    } catch { Set-UnfinishedList -Answer ([PSCustomObject]@{ Rows = @(); Errors = @("The incidents that are not finished are not known: $_") }) }
}

function Set-UnfinishedList {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer)
    $script:App.Incident.Unfinished = $Answer
    Set-ShellProblem -Tab 'Incident' -Table 'Not finished' -AnyConnection -State @{ Problems = @(foreach ($e in $Answer.Errors) { New-Problem -Kind Warning -Server 'This computer' -Text $e }) }
    $ui = $script:App.Ui.Incident
    Set-GridTable -Grid $ui.GridUnfinished -Table (ConvertTo-DataTable @($Answer.Rows))
    $ui.LblUnfinished.Text = "$(if ($ui.ChkFinished.IsChecked) { 'All incidents' } else { 'Not finished' }) ($(@($Answer.Rows).Count))"
    $ui.ChkFinished.Visibility = if ($Answer.Finished) { 'Visible' } else { 'Collapsed' }
    $ui.ChkFinished.Content = "Also the finished ones ($([int]$Answer.Finished))"
    $ui.LblUnfinishedInfo.Text = if (@($Answer.Errors).Count) { "$($Answer.Errors[0])$(if ($Answer.Errors.Count -gt 1) { " (and $($Answer.Errors.Count - 1) more)" })" } else { "Opening one asks no server. The folders: $(Get-IncidentRoot)" }
    $ui.LblUnfinishedInfo.Tag = if (@($Answer.Errors).Count) { 'Warning' } else { '' }
    Show-IncidentArea
}

function Get-ChosenIncident {
    [CmdletBinding()]
    param()
    $row = $script:App.Ui.Incident.GridUnfinished.SelectedItem
    if ($row) { Join-Path (Get-IncidentRoot) "$($row['Incident'])" } else { Show-SearchHint -Tab 'Incident' -Text 'Choose an incident in the list first' }
}

function Open-ChosenIncident {
    # Take the lock, then let a job read the folder
    [CmdletBinding()]
    param()
    if ($script:App.Search.Incident.Phase -ne 'Draft' -or $script:App.Incident.Opening) { return }
    $path = Get-ChosenIncident
    if (-not $path) { return }
    $lock = $null
    try {
        $lock = Lock-Incident -Path $path -Tries 4
        $script:App.Incident.Opening = New-IncidentHandle -Path $path -Lock $lock
        # The job cuts off a line that a power cut has left without its end. No server is asked
        $null = Start-Request -Request (New-IncidentRequest -Path $path -Most $script:IncidentMostRows -MostCopies $script:CopyMostRows -Incident $script:App.Incident.Opening) -OnComplete {
            param($result)
            Complete-IncidentOpen -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err)
            Complete-IncidentOpen -Failure "$err"
        }
    } catch {
        if ($lock) { $lock.Dispose() }
        $script:App.Incident.Opening = $null
        Show-SearchHint -Tab 'Incident' -Text "$(Split-Path $path -Leaf) was not opened: $(Get-PlainError $_)"
    }
}

function Complete-IncidentOpen {
    [CmdletBinding()]
    param($Answer, [string]$Failure)
    $folder = $script:App.Incident.Opening
    $script:App.Incident.Opening = $null
    if (-not $folder) { return }
    if (-not $Failure -and -not $Answer) { $Failure = 'nothing was read' }
    # A search may have been started meanwhile
    if ($Failure -or $script:App.Search.Incident.Phase -ne 'Draft') {
        Close-Incident -Incident $folder
        if ($Failure) { Show-SearchHint -Tab 'Incident' -Text "$($folder.Number) was not opened: $Failure" }
        return
    }
    $story = $Answer.Story
    $intent = $story.Search.Intent
    $done = $story.Search.Outcome
    $before = if ($done) { $done } else { $story.Search.Before }
    $folder.Next = $story.Next
    $folder.Damage = $story.Damage
    $r = $script:App.Incident.Record = New-IncidentRecord
    $r.Folder = $folder
    $r.Warning = $Answer.Warning
    $r.Fault = $Answer.Fault
    $r.Search = @{ Entry = 0; Number = [int]$intent.search; Scope = "$($intent.scope)"; ScopeSha = "$($intent.scopeSha256)"; Outcome = $(if ($before) { [int]$before.n } else { 0 }); Former = $null }

    $s = New-TabSearch -Tab 'Incident'
    $s.Phase = 'Ended'; $s.Condition = $Answer.Condition; $s.Mailbox = $Answer.Mailbox; $s.Progress = $Answer.Progress; $s.Map = $Answer.Map
    $s.Connection = @{ Uri = [uri]"https://$($intent.ews)/" }
    $s.Unit = "$($intent.condition.unit)"; $s.Target = "$($intent.target)"; $s.Where = "$($intent.where)"; $s.Doubt = "$($intent.doubt)"; $s.Server = "$($intent.server)"
    $s.Control = $Answer.Control
    $s.Parts = $Answer.Parts
    $s.Age = $Answer.Age
    $s.Control.Stop = $true
    $s.Control.Told = $true
    $s.Interrupted = -not $done -or $done.interrupted -eq $true
    $s.Reason = if ($done) { "$($done.reason)" } else { 'the program ended while it searched' }
    $s.Note = @("Opened from $($folder.Number), searched at $(Format-LocalTime $(if ($before) { $before.Time } else { $intent.Time })). To whom it was delivered is not asked again by itself."; if ($folder.Damage) { "It can only be looked at: $($folder.Damage)." }) -join ' '
    $script:App.Search.Incident = $s

    $ui = $script:App.Ui.Incident
    $c = $s.Condition
    $ui.TxtMessageId.Text = if ($c.MessageId) { "<$($c.MessageId)>" } else { '' }
    $ui.TxtFrom.Text = $c.Sender; $ui.TxtSubject.Text = $c.Subject; $ui.TxtUnit.Text = $s.Unit
    $ui.DateFrom.SelectedDate = if ($c.From) { $c.From.ToLocalTime().Date } else { $null }
    $ui.DateTo.SelectedDate = if ($c.Before) { $c.Before.ToLocalTime().Date.AddDays(-1) } else { $null }
    if ($Answer.Copy) {
        $r.Copy = New-CopyRecord -Control $Answer.Copy -Run $story.Copy.Run
        $r.Copy.Ended = [bool]$story.Copy.End
        $r.Copy.Reason = $Answer.Copy.Reason
        $r.Copy.At = $story.Copy.At
        # It has been begun, so its time says nothing any more
        $story.Expired = ''
    }
    if ($Answer.Delete) {
        $r.Delete = New-DeleteRecord -Control $Answer.Delete -Run $story.Delete.Run
        $r.Delete.Reason = $Answer.Delete.Reason
        $r.Delete.Verify = $Answer.Verify
        if ($Answer.Verify) { $r.Delete.Show = 'Mailboxes' }
    }
    if ($Answer.Restore) {
        $r.Restore = New-RestoreRecord -Control $Answer.Restore -Run $story.Restore.Run
        $r.Restore.Reason = $Answer.Restore.Reason
    }
    if ($Answer.Erase) {
        $r.Erase = New-EraseRecord -Control $Answer.Erase -Run $story.Erase.Run -Fact $story.Erase.Fact
        $r.Erase.Reason = $Answer.Erase.Reason
    }
    $r.Turn = "$($story.Turn)"
    if ($story.ClosedNow -and -not $story.Damage) { $r.Closed = $story.Closed }
    if ($story.Plan) {
        $path = Join-Path $folder.Path (Split-Path "$($story.Plan.file)" -Leaf)
        if ($Answer.Plan) { Set-OpenPlan -Plan $Answer.Plan -Path $path -Reason $story.Expired }
        else {
            # The numbers are in the journal too, the messages only in the file
            $fact = $story.Plan | Select-Object -Property *
            $fact | Add-Member -NotePropertyMembers @{ incident = $folder.Number; text = "$($intent.text)" } -Force
            Set-OpenPlan -Plan ([PSCustomObject]@{ Sha256 = "$($story.Plan.sha256)"; Fact = $fact; Table = $null }) -Path $path -Reason $story.Expired
            Set-PlanExpired -Reason $Answer.PlanError
        }
        if ($folder.Damage -and -not $r.Plan.Reason) { $r.Plan.Reason = $folder.Damage }
        $null = Test-IncidentPlan -File
        $r.View = 'Plan'
    }
    $script:App.Incident.Tracking = New-IncidentTracking
    Show-SearchHint -Tab 'Incident'
    Show-IncidentTables
    Show-IncidentScope
}

function Remove-ChosenIncident {
    # Take off the list: one more entry in its journal, no file goes away
    [CmdletBinding()]
    param()
    $path = Get-ChosenIncident
    if (-not $path) { return }
    $number = Split-Path $path -Leaf
    $folder = $null
    try {
        $folder = New-IncidentHandle -Path $path -Lock (Lock-Incident -Path $path -Tries 4)
        $story = Repair-Incident -Incident $folder -PassThru
        if ($folder.Damage) { throw "$($folder.Damage). It stays in the list as long as its folder is there" }
        $bar = Get-TakeOffBar -Story $story
        if ($bar) { throw $bar }
        Write-ShellLog -Action 'Take off the list' -Target $number -Result STARTED -Details 'The folder stays'
        try { $null = Add-IncidentEntry -Incident $folder -Type ENDED -With @{ reason = 'taken off the list by the operator' } }
        catch { $why = "$_"; Write-ShellLog -Action 'Take off the list' -Target $number -Result FAILED -Details $why; throw $why }
        Write-ShellLog -Action 'Take off the list' -Target $number -Result OK
        Show-SearchHint -Tab 'Incident'
    } catch { Show-SearchHint -Tab 'Incident' -Text "$number was not taken off the list: $(Get-PlainError $_)" }
    finally { if ($folder) { Close-Incident -Incident $folder } }
    Update-UnfinishedList
}

function Show-IncidentArea {
    # Which of the three the page shows below the fields: the search, its plan, or what was left unfinished
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Incident
    $r = $script:App.Incident.Record
    $list = $script:App.Incident.Unfinished
    $plan = $r.View -eq 'Plan' -and $r.Plan
    $old = -not $plan -and $script:App.Search.Incident.Phase -eq 'Draft' -and $list -and (@($list.Rows).Count + @($list.Errors).Count + [int]$list.Finished) -gt 0
    $ui.GridPlan.Visibility = if ($r.Copy) { 'Collapsed' } else { 'Visible' }
    $ui.GridCopies.Visibility = if ($r.Copy -and -not $r.Delete) { 'Visible' } else { 'Collapsed' }
    $step = Get-PageStep
    if ($step -cne 'Delete') { foreach ($name in @('GridDeletions'; if ($step -cne 'Erase') { 'GridVerify', 'BtnSwitch' })) { $ui[$name].Visibility = 'Collapsed' } }
    $ui.GridChoice.Visibility = if ($r.Choice) { 'Visible' } else { 'Collapsed' }
    $ui.GridRestore.Visibility = if ($step -ceq 'Restore') { 'Visible' } else { 'Collapsed' }
    if ($step -cne 'Erase') { $ui.GridErase.Visibility = 'Collapsed' }
    # The numbers beside the list with the ticks are those of the step before it
    $ui.AreaPlan.Visibility = if ($plan) { 'Visible' } else { 'Collapsed' }
    $ui.AreaUnfinished.Visibility = if ($old) { 'Visible' } else { 'Collapsed' }
    $ui.AreaSearch.Visibility = if ($plan -or $old) { 'Collapsed' } else { 'Visible' }
    # The conditions of a plan are fixed, and stand below its state
    $ui.AreaFields.IsEnabled = -not $plan
    # They tell of the next search, and the table needs the room
    $ui.AreaFields.Visibility = $ui.AreaScope.Visibility = if ($plan) { 'Collapsed' } else { 'Visible' }
}
