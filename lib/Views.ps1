#Requires -Version 5.1
<#
.SYNOPSIS
    Views: data -> texts, table rows and level names for a window.
.DESCRIPTION
    No controls and no Exchange calls here: every function takes data and returns
    text, rows or a level (Error, Warning, Notice, Ok or empty). The window
    chooses the color of a level.
.NOTES
    Copied from ExchangeRetry 0.11.2 (lib/Views.ps1; ConvertTo-DataTable from lib/Monitoring.ps1)
    Changed: no transport views; the problems of all tabs are one list; a problem can also
    be something that was not written. The operator log at the end is new.
#>

# --- Problems ----------------------------------------------------------------
# What a read could not bring. The state of a read carries Problems and At; the window
# hands both to Set-ShellProblem, and nothing about them stands over a table.

function New-Problem {
    <#
    .SYNOPSIS
        One problem of a read, as a state view reports it.
    .PARAMETER Kind
        Failed: nothing was read. Incomplete: a part is missing. Limit: there may be more
        rows. Warning: the server answered and warned. NotWritten: a file was not saved.
    .PARAMETER Text
        As the read gave it, also 'server: reason; server: reason'. Set-AppProblem takes
        the names of the servers out of it.
    .PARAMETER Server
        Who the text is about when it names nobody; without it the connected server.
    .PARAMETER Part
        Part of the table or report, for example a section.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('Failed', 'Incomplete', 'Limit', 'Warning', 'NotWritten')][string]$Kind,
        [string]$Text, [string]$Server, [string]$Part, [string]$Detail
    )
    [PSCustomObject]@{ Kind = $Kind; Server = $Server; Part = $Part; Text = $(if ("$Text".Trim()) { $Text } else { 'no reason was given' }); Detail = $Detail }
}

function Split-ServerReason {
    <#
    .SYNOPSIS
        Server and Reason of every 'server: reason' in the text of a failure. A text that
        names no known server comes back whole, with Server empty.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [string[]]$Server = @())

    $t = ($Text -replace '\s+', ' ').Trim()
    if ($t -match '^\((.*)\)$') { $t = $Matches[1] }
    $t = $t -replace '^ERROR: ' -replace '^INCOMPLETE, (servers )?not read: '
    $names = @($Server | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_) })
    $names += 'local'
    $any = $names -join '|'
    $one = "(?<name>$any)(?: ERROR)?: "
    $scope = 'all but the connected server \('
    # A lost connection is one reason, whatever was being read: the table is named beside it
    if ($t -notmatch "^(?=$one|$scope)") { return [PSCustomObject]@{ Server = ''; Reason = $t -replace '^(?:Failed to|ERROR getting) [^:]+: (?=no connection to the server)' } }

    # Only where another name follows: a reason may have a semicolon of its own
    foreach ($part in [regex]::Split($t, "; (?=(?:$any)(?: ERROR)?: |$scope)", 'IgnoreCase')) {
        if ($part -match "^$one(?<why>.*)$") { [PSCustomObject]@{ Server = $(if ($Matches.name -eq 'local') { '' } else { $Matches.name }); Reason = $Matches.why.Trim() } }
        elseif ($part -match "^$scope(?<why>.*)\)$") { [PSCustomObject]@{ Server = 'All but the connected server'; Reason = $Matches.why } }
        else { [PSCustomObject]@{ Server = ''; Reason = $part } }
    }
}

function Merge-Problem {
    <#
    .SYNOPSIS
        Entries of the window with the problems: one per server and reason, with a line for
        every table it was seen in. A lost connection is one entry however it was noticed.
    .PARAMETER Problem
        Server, Reason, Kind, Table, Part, Detail, At and Lost (Set-AppProblem).
    #>
    [CmdletBinding()]
    param([array]$Problem = @())

    $entries = [ordered]@{}
    foreach ($p in $Problem) {
        if ($null -eq $p) { continue }
        $key = "$($p.Server)|$(if ($p.Lost) { 'lost' } else { "$($p.Reason)".TrimEnd('. ') })".ToLowerInvariant()
        if (-not $entries.Contains($key)) { $entries[$key] = [PSCustomObject]@{ Server = $p.Server; Reason = $p.Reason; Tables = [System.Collections.ArrayList]@() } }
        $what = switch ($p.Kind) { 'Failed' { 'not read' } 'Incomplete' { 'incomplete' } 'Limit' { 'limit reached' } 'NotWritten' { 'not written' } default { 'warning' } }
        $line = "$($p.Table)$(if ($p.Part) { ", $($p.Part)" }): $what at $($p.At.ToString('HH:mm:ss'))$(if ($p.Detail) { ", $($p.Detail)" })"
        if (-not $entries[$key].Tables.Contains($line)) { [void]$entries[$key].Tables.Add($line) }
    }
    # Servers one after the other, their reasons in the order they came
    $rank = @{}
    foreach ($e in $entries.Values) { if (-not $rank.ContainsKey($e.Server)) { $rank[$e.Server] = $rank.Count } }
    foreach ($name in @($rank.Keys | Sort-Object { $rank[$_] })) { $entries.Values | Where-Object { $_.Server -eq $name } }
}

function Get-ProblemsView {
    <#
    .SYNOPSIS
        The badge and the window with the problems, the same on every tab.
    .PARAMETER Entry
        Of Merge-Problem.
    .OUTPUTS
        Count, Badge (its text, '_' marks the access key), Name (for a screen reader and
        the tooltip), Title, Note, Entries, Text (for the clipboard).
    #>
    [CmdletBinding()]
    param([array]$Entry = @())

    $Entry = @($Entry | Where-Object { $_ })
    $name = "$($Entry.Count) problem$(if ($Entry.Count -ne 1) { 's' })"
    $clears = 'A problem goes away when the same thing succeeds. Those of an Exchange server stay until the next connection.'
    $blocks = foreach ($e in $Entry) { "$($e.Server)`r`n  $($e.Reason)`r`n$(@($e.Tables | ForEach-Object { "  - $_" }) -join "`r`n")" }
    [PSCustomObject]@{
        Count   = $Entry.Count
        Badge   = "_Problems: $($Entry.Count)"
        Name    = $name
        Title   = 'Problems'
        Note    = if ($Entry.Count -gt 0) { "$name. $clears" } else { 'No problems any more.' }
        Entries = [object[]]$Entry
        Text    = (@("ExchangeReSearch, $name") + @($blocks)) -join "`r`n`r`n"
    }
}

function Get-ProblemMarkName {
    # Name and tooltip of the icon in the head of a table. Empty: no problem, no icon
    [CmdletBinding()]
    param([string]$Table, [int]$Count)
    if ($Count -gt 0) { "${Table}: $Count problem$(if ($Count -ne 1) { 's' }), open the list" } else { '' }
}

function Format-ProblemCount {
    # End of a status line after a read: how many problems, not which
    [CmdletBinding()]
    param([int]$Count)
    if ($Count -gt 0) { ", $Count problem$(if ($Count -ne 1) { 's' })" } else { '' }
}

function Get-ProblemTableText {
    <#
    .SYNOPSIS
        What stands in the empty area of a table, so that a read that failed does not look
        like one that found nothing. Empty for a table with rows and for a good read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$State, $Total)
    $kinds = @($State.Problems | Where-Object { $_ } | ForEach-Object { $_.Kind })
    if ($kinds -contains 'Failed') { "Not read at $($State.At.ToString('HH:mm:ss')), see Problems" }
    elseif (($kinds -contains 'Incomplete' -or $kinds -contains 'Limit') -and $null -ne $Total -and [int]$Total -eq 0) { "Nothing found at $($State.At.ToString('HH:mm:ss')), but not everything was read, see Problems" }
    else { '' }
}

# --- Tables ------------------------------------------------------------------

function Get-TablePanelView {
    <#
    .SYNOPSIS
        Head of a panel with a table: Title and Info in one line with the buttons, and Empty
        for the area of the table. What was not read is in the window of Problems.
    .PARAMETER State
        Text and Level of a read (Get-QueueStateView, Get-ReadFailureView and others).
    .PARAMETER Total
        Rows that were read, or nothing when there is no answer.
    .PARAMETER Info
        Instead of the text of the state (counts of the events, what was asked).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, $Total, $Shown, [Parameter(Mandatory)]$State, [string]$Info)

    $count = if ($null -eq $Total) { '' } elseif ($null -ne $Shown -and $Shown -ne $Total) { " ($Shown of $Total)" } else { " ($Total)" }
    $wrong = @($State.Problems | Where-Object { $_ }).Count -gt 0
    [PSCustomObject]@{
        Title = "$Title$count"
        Info  = if ($Info) { $Info } elseif ($wrong) { "$($State.Info)" } else { $State.Text }
        Level = if ($wrong) { '' } else { $State.Level }
        Empty = Get-ProblemTableText -State $State -Total $Total
    }
}

function ConvertTo-DataTable {
    <#
    .SYNOPSIS
        DataTable for a DataGridView from objects. Columns whose values are all of
        one numeric/date/bool type get that type, so sorting is not lexicographic.
        Values are unwrapped from PSObject first: a wrapped int cannot be stored
        in an Int32 column, which left By Hour empty (N5).
        Reading .PSObject costs about 50 microseconds on Windows PowerShell 5.1, so
        only values that are wrapped are unwrapped: doing it for every value took
        25 s for 5000 tracking events.
    #>
    [CmdletBinding()]
    param([array]$Data)

    if (-not $Data -or $Data.Count -eq 0) { return $null }

    $names = [string[]]@($Data[0].PSObject.Properties | ForEach-Object { $_.Name })
    $width = $names.Count
    $sortableTypes = @([int],[long],[double],[decimal],[datetime],[bool],[int16],[byte],[uint32],[uint64],[single])
    $types = New-Object 'type[]' $width
    $asText = New-Object 'bool[]' $width
    $rows = New-Object 'System.Collections.Generic.List[object[]]' $Data.Count

    foreach ($item in $Data) {
        $values = New-Object 'object[]' $width
        for ($c = 0; $c -lt $width; $c++) {
            $v = $item.($names[$c])
            if ($null -eq $v -or $v -is [System.DBNull]) { continue }
            if ($v -is [psobject]) { $v = $v.PSObject.BaseObject }
            if ($v -is [System.Collections.IEnumerable] -and $v -isnot [string]) {
                # A list of one is its value, an empty list is no value
                $v = foreach ($part in $v) { ,$part }
                if ($null -eq $v) { continue }
                # Only a number, date or flag: an object would lose its text
                if ($v -is [psobject] -and $sortableTypes -contains $v.GetType()) { $v = $v.PSObject.BaseObject }
            }
            $values[$c] = $v
            if ($asText[$c]) { continue }
            $t = $v.GetType()
            if ($null -eq $types[$c]) {
                if ($sortableTypes -contains $t) { $types[$c] = $t } else { $asText[$c] = $true }
            }
            elseif ($types[$c] -ne $t) { $asText[$c] = $true }
        }
        $rows.Add($values)
    }

    $dt = New-Object System.Data.DataTable
    for ($c = 0; $c -lt $width; $c++) {
        if ($null -eq $types[$c]) { $asText[$c] = $true }
        if ($asText[$c]) { [void]$dt.Columns.Add($names[$c]) }
        else { [void]$dt.Columns.Add($names[$c], $types[$c]) }
    }
    $dt.BeginLoadData()
    foreach ($values in $rows) {
        for ($c = 0; $c -lt $width; $c++) {
            if ($asText[$c] -and $null -ne $values[$c]) { $values[$c] = "$($values[$c])" }
        }
        [void]$dt.Rows.Add($values)
    }
    $dt.EndLoadData()

    return ,$dt
}

# --- Operator log ------------------------------------------------------------

function ConvertTo-AuditTable {
    # Rows of Get-OperatorLog for the table
    [CmdletBinding()]
    param([array]$Row = @())
    ConvertTo-DataTable @(foreach ($r in $Row) {
        if ($null -eq $r) { continue }
        [PSCustomObject]@{
            RowKey = $r.RowKey; Time = $r.Time; Day = $r.Day; Operator = $r.Operator; Computer = $r.Computer
            Action = $r.Action; Target = $r.Target; Result = $r.Result; Details = $r.Details; Source = $r.Source
            RowLevel = switch ($r.Result) { 'OK' { 'Ok' } 'FAILED' { 'Error' } { $_ -in 'INCOMPLETE', 'STOPPED' } { 'Warning' } default { '' } }
        }
    })
}

function ConvertTo-AuditFilter {
    <#
    .SYNOPSIS
        RowFilter of a DataView for the fields over the operator log. Every text is taken
        literally; an empty field keeps every row.
    .PARAMETER From
        First and last day, both included. An entry whose time cannot be read has no day and
        is left out as soon as one of them is given.
    #>
    [CmdletBinding()]
    param([string]$Operator, [string]$Action, [string]$Result, [string]$Target, $From, $To)

    $quote = { param($Text) $Text -replace "'", "''" }
    $parts = @(
        if ($Operator) { "Operator = '$(& $quote $Operator)'" }
        if ($Action) { "Action = '$(& $quote $Action)'" }
        if ($Result) { "Result = '$(& $quote $Result)'" }
        if ($Target) { "Target LIKE '%$(& $quote ($Target -replace '([\[\]%*])', '[$1]'))%'" }
        if ($From) { "Day >= '$(([datetime]$From).ToString('yyyy-MM-dd'))'" }
        if ($To) { "Day <= '$(([datetime]$To).ToString('yyyy-MM-dd'))' AND Day <> ''" }
    )
    $parts -join ' AND '
}

function Get-AuditState {
    # State of a read of the operator log: Text, Level, At, Problems
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer, [datetime]$At = (Get-Date))
    $problems = @(
        foreach ($e in $Answer.Errors) { New-Problem -Kind Incomplete -Server 'This computer' -Text $e }
        if ($Answer.Total -gt @($Answer.Rows).Count) { New-Problem -Kind Limit -Server 'This computer' -Text "Only the newest $(@($Answer.Rows).Count) of $($Answer.Total) entries are shown, the files have all of them" }
    )
    [PSCustomObject]@{ Text = "Read at $($At.ToString('HH:mm:ss'))"; Info = "Read at $($At.ToString('HH:mm:ss'))"; Level = ''; At = $At; Problems = $problems }
}
