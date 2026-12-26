#Requires -Version 5.1
<#
.SYNOPSIS
    The folder of an incident: its journal, its searches and its plans.
.DESCRIPTION
    docs/design.md, section 7. The journal is a file of JSON lines that is only added to:
    first what is intended, then the action, then its outcome. An entry that cannot be written
    is an error, and the action does not begin.
    The other files are written beside their place and then renamed: there is a whole one or
    none. None of them is ever written again or removed by this program.
    What is damaged is named. Such an incident can be looked at, but nothing is added to it.
    One damage is repaired: a last line without its end, which a power cut leaves behind.
#>

# Of the journal and of every file. A higher number is refused: docs/design.md, section 7
$script:IncidentFormat = 1
$script:IncidentTypes = 'INCIDENT', 'INTENT', 'RESULT', 'PLAN', 'EXPIRED', 'CLOSED', 'ENDED', 'CUT', 'CONFIRMED', 'COPIES', 'RESUMED', 'STOPPED', 'VERIFY', 'CONCLUDED'
# Of INTENT and RESULT. What a later version has begun must not look like nothing to do
$script:IncidentActions = 'Search', 'Plan', 'Folder', 'Copy', 'Check', 'Delete', 'Verify', 'Restore', 'Erase'
# More entries than any journal has: such a number is damage
$script:IncidentMostEntries = 1000000000
$script:IncidentUtf8 = New-Object System.Text.UTF8Encoding $false

function Get-IncidentRoot {
    [CmdletBinding()]
    param()
    Join-Path $script:AppDataPath 'incidents'
}

function ConvertTo-UtcTime {
    # A time of a file. PowerShell 7 reads it as a date, Windows PowerShell 5.1 as a text
    [CmdletBinding()]
    param($Value)
    if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
    $time = [datetime]::MinValue
    if ([datetime]::TryParse("$Value", [cultureinfo]::InvariantCulture, 'AdjustToUniversal, AssumeUniversal', [ref]$time)) { $time }
}

function Format-UtcTime {
    [CmdletBinding()]
    param($Time)
    if ($null -ne $Time) { ([datetime]$Time).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", [cultureinfo]::InvariantCulture) } else { '' }
}

# --- Who can read the folder -------------------------------------------------

function Get-WiderRight {
    <#
    .SYNOPSIS
        Names of the accounts that have a right to the folder and should not: all but the
        operator, SYSTEM and the administrators of the computer.
    .PARAMETER Rule
        Rows with Sid, Name and Allow.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Rule, [Parameter(Mandatory)][string]$Operator)
    # The last two stand for the owner of a file
    $mine = $Operator, 'S-1-5-18', 'S-1-5-32-544', 'S-1-3-0', 'S-1-3-4'
    @($Rule | Where-Object { $_.Allow -and $mine -notcontains $_.Sid } | ForEach-Object { if ($_.Name) { $_.Name } else { $_.Sid } } | Select-Object -Unique)
}

function Get-FolderRule {
    # Who has rights to this folder and to its files. Only Windows can say it
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    foreach ($p in @($Path) + @([System.IO.Directory]::GetFiles($Path))) {
        foreach ($r in (Get-Acl -LiteralPath $p -ErrorAction Stop).GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier])) {
            $name = try { $r.IdentityReference.Translate([System.Security.Principal.NTAccount]).Value } catch { '' }
            [PSCustomObject]@{ Sid = $r.IdentityReference.Value; Name = $name; Allow = "$($r.AccessControlType)" -eq 'Allow' }
        }
    }
}

function Get-FolderWarning {
    # What to tell the operator about the rights of the folder, or nothing. It is not repaired:
    # somebody may have given them on purpose
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if ([Environment]::OSVersion.Platform -ne 'Win32NT') { return }
    try { $wide = @(Get-WiderRight -Rule @(Get-FolderRule -Path $Path) -Operator ([System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value)) }
    catch { return "The rights of the folder could not be checked: $(Get-PlainError $_)" }
    if ($wide.Count -gt 0) { "The folder has addresses and subjects in it and can be read by others than you, SYSTEM and the administrators: $($wide -join ', ')" }
}

function Add-PrivateFolder {
    # A folder for the operator, SYSTEM and the administrators only. One that is there stays as it is
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if ([System.IO.Directory]::Exists($Path)) { return }
    if ([Environment]::OSVersion.Platform -ne 'Win32NT' -or $PSVersionTable.PSVersion.Major -gt 5) { $null = [System.IO.Directory]::CreateDirectory($Path); return }
    $rights = New-Object System.Security.AccessControl.DirectorySecurity
    $rights.SetAccessRuleProtection($true, $false)
    foreach ($sid in [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value, 'S-1-5-18', 'S-1-5-32-544') {
        $rights.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule (New-Object System.Security.Principal.SecurityIdentifier $sid), 'FullControl', 'ContainerInherit, ObjectInherit', 'None', 'Allow'))
    }
    $null = [System.IO.Directory]::CreateDirectory($Path, $rights)
}

# --- Open and close ----------------------------------------------------------

function Lock-Incident {
    # Held as long as the window works with the incident. Windows lets go of it when the program
    # dies. A list that is being read elsewhere looks at it for a moment, so a few tries
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [int]$Tries = 10, [switch]$New)
    $file = Join-Path $Path 'incident.lock'
    for ($n = 1; ; $n++) {
        try { return [System.IO.File]::Open($file, $(if ($New) { 'CreateNew' } else { 'OpenOrCreate' }), 'ReadWrite', 'None') }
        catch {
            if ($New) { throw }
            $e = $_.Exception
            while ($e.InnerException) { $e = $e.InnerException }
            if ($e.GetType() -ne [System.IO.IOException]) { throw }
            if ($n -ge $Tries) { throw 'another window has this incident open' }
            Start-Sleep -Milliseconds 50
        }
    }
}

function New-IncidentHandle {
    # An incident the window works with. Next is the number of the next entry
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, $Lock, [int]$Next = 1, [string]$Damage)
    @{ Path = $Path; Number = (Split-Path $Path -Leaf); Lock = $Lock; Next = $Next; Damage = $Damage }
}

function New-Incident {
    <#
    .SYNOPSIS
        A folder with the next free number of the year and the first entry of its journal.
        Returns the handle, locked. Throws when it cannot be written.
    #>
    [CmdletBinding()]
    param([hashtable]$With = @{})
    $root = Get-IncidentRoot
    $lock = $null
    try {
        Add-PrivateFolder -Path $root
        $year = [datetime]::Now.Year
        $last = 0
        foreach ($d in [System.IO.Directory]::GetDirectories($root, "INC-$year-*")) { if ((Split-Path $d -Leaf) -match '^INC-\d{4}-(\d{1,9})(?!\d)' -and [int]$Matches[1] -gt $last) { $last = [int]$Matches[1] } }
        for ($n = $last + 1; ; $n++) {
            $path = Join-Path $root ('INC-{0}-{1:0000}' -f $year, $n)
            Add-PrivateFolder -Path $path
            # Two windows may come to the same number: the one that makes this file has it
            try { $lock = Lock-Incident -Path $path -New; break } catch { if (-not [System.IO.File]::Exists((Join-Path $path 'incident.lock')) -or $n -gt $last + 50) { throw } }
        }
        $incident = New-IncidentHandle -Path $path -Lock $lock
        $null = Add-IncidentEntry -Incident $incident -Type INCIDENT -With ($With + @{ incident = $incident.Number })
        $incident
    } catch {
        if ($lock) { $lock.Dispose() }
        throw "The folder of the incident cannot be written: $(Get-PlainError $_) Folder: $root"
    }
}

function Close-Incident {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Incident)
    if ($Incident.Lock) { $Incident.Lock.Dispose(); $Incident.Lock = $null }
}

# --- The journal -------------------------------------------------------------

function Save-StreamByte {
    # To the disk, not only to Windows: what comes next relies on it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Stream, [byte[]]$Bytes)
    $Stream.Write($Bytes, 0, $Bytes.Length)
    $Stream.Flush($true)
}

function Add-IncidentEntry {
    <#
    .SYNOPSIS
        Add one line to the journal and return its number. Throws when it is not on the disk:
        whoever asked for it must not go on. An incident that is closed takes no confirmation but that of a restore.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Incident, [Parameter(Mandatory)][string]$Type, [hashtable]$With = @{})
    if ($script:IncidentTypes -cnotcontains $Type) { throw "No entry of the journal is a $Type" }
    # The window and the job of a copy have the same handle
    [System.Threading.Monitor]::Enter($Incident.SyncRoot)
    try {
        if ($Incident.Damage) { throw $Incident.Damage }
        if (-not $Incident.Lock) { throw 'the incident is not open for writing' }
        if ($Type -ceq 'CONFIRMED' -and ($With.action -cne 'Restore' -or $With.check) -and (Test-IncidentClosed -Path $Incident.Path)) { throw 'the incident is closed' }
        $entry = [ordered]@{ v = $script:IncidentFormat; n = $Incident.Next; at = (Format-UtcTime ([datetime]::UtcNow)); type = $Type }
        foreach ($key in $With.Keys | Sort-Object) { $entry[$key] = $With[$key] }
        $bytes = $script:IncidentUtf8.GetBytes("$(ConvertTo-Json -InputObject $entry -Compress -Depth 6)`n")
        $stream = [System.IO.File]::Open((Join-Path $Incident.Path 'journal.jsonl'), 'OpenOrCreate', 'ReadWrite', 'Read')
        try {
            $end = $stream.Seek(0, 'End')
            try { Save-StreamByte -Stream $stream -Bytes $bytes }
            catch {
                $why = $_
                # A full disk may have taken half a line
                try { $stream.SetLength($end); $stream.Flush($true) } catch { $Incident.Damage = 'an entry was written only in part' }
                throw $why
            }
        } finally { $stream.Dispose() }
        $Incident.Next++
        $entry.n
    } catch { throw "The journal of the incident cannot be written: $(Get-PlainError $_)" }
    finally { [System.Threading.Monitor]::Exit($Incident.SyncRoot) }
}

function Test-IncidentClosed {
    # Whether the journal on the disk ends closed: nothing after CONCLUDED but a restore or a new plan opens it
    # again, and Check unknown of a restore is none. Get-IncidentStory says the same, but reads every line
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $file = Join-Path $Path 'journal.jsonl'
    if (-not [System.IO.File]::Exists($file)) { return $false }
    $text = Read-SharedText -Path $file
    if ($text.IndexOf('"type":"CONCLUDED"', [System.StringComparison]::Ordinal) -lt 0) { return $false }
    $lines = $text.Split("`n")
    for ($n = $lines.Count - 1; $n -ge 0; $n--) {
        if ($lines[$n] -cnotmatch '"type":"(CONCLUDED|PLAN|CONFIRMED)"') { continue }
        $e = try { ConvertFrom-Json -InputObject $lines[$n] -ErrorAction Stop } catch { $null }
        if ($e.type -ceq 'CONCLUDED') { return $true }
        if ($e.type -ceq 'PLAN' -or ($e.type -ceq 'CONFIRMED' -and $e.action -ceq 'Restore' -and $e.check -ne $true)) { return $false }
    }
    $false
}

function Get-CopiesFault {
    # Why nothing may be deleted by the list of the copies, read from the disk, or nothing. As in Get-StoryFault,
    # but not every line is read. A run of copies that has not ended has no list yet: nothing is deleted then
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $lines = (Read-SharedText -Path (Join-Path $Path 'journal.jsonl')).Split("`n")
    for ($n = $lines.Count - 1; $n -ge 0; $n--) {
        if ($lines[$n] -cnotmatch '"type":"(COPIES|PLAN|CONFIRMED)"') { continue }
        $e = try { ConvertFrom-Json -InputObject $lines[$n] -ErrorAction Stop } catch { $null }
        if ($e.type -ceq 'COPIES') {
            $why = Test-IncidentFile -Path (Join-Path $Path (Split-Path "$($e.file)" -Leaf)) -Sha256 $e.sha256
            if ($why) { return "the list of the copies cannot be used: $why" }
            return
        }
        # The confirmation of a copy is the one without an action
        if ($e.type -ceq 'PLAN' -or ($e.type -ceq 'CONFIRMED' -and "$($e.action)" -cin '', 'Copy')) { break }
    }
    'the journal has no list of the copies'
}

function Read-IncidentJournal {
    <#
    .SYNOPSIS
        Entries of the journal in a folder, and Damage: what is wrong with it, or nothing. A
        damaged line is named and left out, the rest is there. Never throws for what is in the file.
    .DESCRIPTION
        Torn is a last line without its end: Line, From (its first byte), Bytes, Text and Base64. It was
        never on the disk as a whole, so nobody has acted on it. It is no damage and no entry;
        Repair-IncidentJournal cuts it off.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $r = [PSCustomObject]@{ Entries = @(); Damage = ''; Next = 1; Torn = $null }
    $wrong = @()
    try {
        $stream = [System.IO.File]::Open((Join-Path $Path 'journal.jsonl'), 'Open', 'Read', 'ReadWrite')
        $all = New-Object System.IO.MemoryStream
        try { $stream.CopyTo($all) } finally { $stream.Dispose() }
        $bytes = $all.ToArray()
    } catch { $r.Damage = "the journal cannot be read: $(Get-PlainError $_)"; return $r }
    # Behind the end of the last line there is nothing, or a line that was not written to its end
    $end = [Array]::LastIndexOf($bytes, [byte]10) + 1
    $line = 0
    $entries = New-Object System.Collections.ArrayList
    $parts = @(if ($end -gt 0) { $script:IncidentUtf8.GetString($bytes, 0, $end - 1) -split "`n" })
    foreach ($part in $parts) {
        $line++
        $e = try { ConvertFrom-Json -InputObject $part -ErrorAction Stop } catch { $null }
        if ($null -eq $e -or $e -isnot [System.Management.Automation.PSCustomObject] -or $e.n -isnot [ValueType] -or -not $e.v) { $wrong += "line $line of the journal is damaged"; continue }
        if ($e.v -isnot [ValueType] -or $e.v -gt $script:IncidentFormat) { $wrong = @("it was written by a newer version of the program (format $($e.v), this version knows $script:IncidentFormat)"); break }
        # Before it is made a number of this program
        if ($e.n -lt 1 -or $e.n -gt $script:IncidentMostEntries) { $wrong += "line $line of the journal has the impossible number $($e.n)"; continue }
        if ($script:IncidentTypes -cnotcontains $e.type) { $wrong += "line $line of the journal is of a kind this version does not know: $($e.type)"; continue }
        if ($e.type -cin 'INTENT', 'RESULT' -and $script:IncidentActions -cnotcontains $e.action) { $wrong += "line $line of the journal is an action this version does not know: $($e.action)" }
        if ($e.n -ne $r.Next) { $wrong += "in line $line of the journal the entry $($r.Next) should be and $($e.n) is" }
        $r.Next = [int]$e.n + 1
        $e | Add-Member -NotePropertyName Time -NotePropertyValue (ConvertTo-UtcTime $e.at)
        $null = $entries.Add($e)
    }
    if ($end -lt $bytes.Length) {
        $r.Torn = [PSCustomObject]@{ Line = $line + 1; From = $end; Bytes = $bytes.Length - $end; Text = $script:IncidentUtf8.GetString($bytes, $end, $bytes.Length - $end); Base64 = [Convert]::ToBase64String($bytes, $end, $bytes.Length - $end) }
        if ($r.Torn.Text -match '^\{"v":(\d{1,9})' -and [int]$Matches[1] -gt $script:IncidentFormat) { $wrong = @("it was written by a newer version of the program (format $($Matches[1]), this version knows $script:IncidentFormat)") }
    }
    if ($wrong.Count -eq 0 -and ($entries.Count -eq 0 -or $entries[0].type -cne 'INCIDENT')) { $wrong += 'the journal has no beginning' }
    $r.Entries = @($entries)
    $r.Damage = "$($wrong[0])$(if ($wrong.Count -gt 1) { " (and $($wrong.Count - 1) more)" })"
    $r
}

function Repair-IncidentJournal {
    <#
    .SYNOPSIS
        Cut off the last line of a journal when it has no end, and write down what was cut.
        Nothing else is ever repaired. The caller holds the lock; the handle gets Next and Damage.
    .DESCRIPTION
        What is cut goes into a file of its own first: a crash after the cut would lose it. When
        the entry CUT is missing after such a crash, it is written now.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Incident, $Journal)
    if (-not $Incident.Lock) { throw 'the incident is not open for writing' }
    # Journal: read a moment ago by the caller that holds the lock
    $journal = if ($Journal) { $Journal } else { Read-IncidentJournal -Path $Incident.Path }
    $Incident.Next = $journal.Next
    $Incident.Damage = $journal.Damage
    $torn = $journal.Torn
    if ($journal.Damage) { return }
    try {
        if ($torn) {
            # The program may have ended between this file and the cut: then it is there already
            $kept = foreach ($name in @(Get-LooseCut -Path $Incident.Path -Entry $journal.Entries)) {
                $fact = try { (Read-IncidentFile -Path (Join-Path $Incident.Path $name) -Kind 'cut').Fact } catch { $null }
                if ($fact -and $fact.line -eq $torn.Line -and $fact.from -eq $torn.From -and $fact.base64 -ceq $torn.Base64) { $name }
            }
            $path = Get-IncidentFilePath -Path $Incident.Path -Kind 'cut' -Number (Get-NextFileNumber -Path $Incident.Path -Kind 'cut')
            # The bytes too: the cut may go through the middle of a letter
            if (-not $kept) { $null = Write-IncidentFile -Path $path -Kind 'cut' -Fact ([ordered]@{ incident = $Incident.Number; line = $torn.Line; from = $torn.From; bytes = $torn.Bytes; text = $torn.Text; base64 = $torn.Base64 }) }
            $stream = [System.IO.File]::Open((Join-Path $Incident.Path 'journal.jsonl'), 'Open', 'ReadWrite', 'Read')
            try {
                if ($stream.Length -ne $torn.From + $torn.Bytes) { throw 'it has changed meanwhile' }
                $stream.SetLength($torn.From)
                $stream.Flush($true)
            } finally { $stream.Dispose() }
        }
        foreach ($name in @(Get-LooseCut -Path $Incident.Path -Entry $journal.Entries)) {
            # One that cannot be read may have been anything
            $fact = try { (Read-IncidentFile -Path (Join-Path $Incident.Path $name) -Kind 'cut').Fact } catch { $null }
            $null = Add-IncidentEntry -Incident $Incident -Type CUT -With @{ line = $fact.line; bytes = $fact.bytes; entry = (Get-TornType -Text "$($fact.text)"); file = $name }
        }
    } catch { throw "The last line of the journal has no end and could not be cut off: $(Get-PlainError $_)" }
}

function Get-LooseCut {
    # Names of the files with a cut line that no entry CUT names: the program ended in between
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [AllowEmptyCollection()][array]$Entry = @())
    $named = @($Entry | Where-Object { $_.type -ceq 'CUT' } | ForEach-Object { "$($_.file)" })
    foreach ($f in [System.IO.Directory]::GetFiles($Path, 'cut-*.jsonl') | Sort-Object) { $name = Split-Path $f -Leaf; if ($name -match '\.jsonl\z' -and $named -notcontains $name) { $name } }
}

function Get-TornType {
    # What kind of entry a line without an end was to be, or nothing when that is not in it
    [CmdletBinding()]
    param([string]$Text)
    if ($Text -cmatch '"type":"([A-Z]+)"') { $Matches[1] } else { '' }
}

# --- The other files ---------------------------------------------------------

function Get-Sha256Text {
    # Bytes is not Mandatory: PowerShell would look at each of them, half a second for 5 MB
    [CmdletBinding()]
    param([byte[]]$Bytes, [int]$From = 0)
    # Not SHA256.Create(): .NET Framework refuses its class where Windows demands FIPS
    $h = New-Object System.Security.Cryptography.SHA256CryptoServiceProvider
    try { [BitConverter]::ToString($h.ComputeHash($Bytes, $From, $Bytes.Length - $From)).Replace('-', '').ToLowerInvariant() } finally { $h.Dispose() }
}

function Write-IncidentFile {
    <#
    .SYNOPSIS
        Write one file of an incident and return its SHA-256. A file that is there is an error.
    .DESCRIPTION
        Line 1 says what it is, with the number of lines after it and the SHA-256 of all bytes
        after it. Line 2 has the facts, every line after that is one mailbox or one message.
    .PARAMETER Line
        JSON texts, one for each line.
    .NOTES
        The file is read again before it counts: its bytes against the SHA-256, and its lines.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Kind, [Parameter(Mandatory)][System.Collections.IDictionary]$Fact, [AllowEmptyCollection()][string[]]$Line = @())
    $facts = [ordered]@{ kind = $Kind; version = $script:IncidentFormat }
    foreach ($key in $Fact.Keys) { $facts[$key] = $Fact[$key] }
    $body = $script:IncidentUtf8.GetBytes("$(@((ConvertTo-Json -InputObject $facts -Compress -Depth 6)) + $Line -join "`n")`n")
    $sha = Get-Sha256Text -Bytes $body
    $head = $script:IncidentUtf8.GetBytes("$(ConvertTo-Json -InputObject ([ordered]@{ format = 'ExchangeReSearch'; kind = $Kind; version = $script:IncidentFormat; lines = $Line.Count + 1; sha256 = $sha }) -Compress)`n")
    if ([System.IO.File]::Exists($Path)) { throw "$(Split-Path $Path -Leaf) is there already" }
    $stream = [System.IO.File]::Open("$Path.new", 'Create', 'Write', 'None')
    try { Save-StreamByte -Stream $stream -Bytes $head; Save-StreamByte -Stream $stream -Bytes $body } finally { $stream.Dispose() }
    # Before it gets its name: what cannot be read again is no file of an incident
    $back = @{}
    $why = Test-IncidentFile -Path "$Path.new" -Sha256 $sha -Content $back
    if (-not $why -and $back.Text.Length - $back.Text.Replace("`n", '').Length -ne $back.Lines) { $why = 'one of its lines has a line break in it' }
    if ($why) { throw "$(Split-Path $Path -Leaf) was not written as it should be: $why" }
    # Refuses a file that has come meanwhile
    [System.IO.File]::Move("$Path.new", $Path)
    $sha
}

function Test-IncidentFile {
    <#
    .SYNOPSIS
        Why a file must not be used, or nothing: gone, damaged, changed, or of a newer version.
    .PARAMETER Sha256
        From the journal: what the file had when it was written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [string]$Sha256, [hashtable]$Content = @{})
    $name = Split-Path $Path -Leaf
    try { $bytes = [System.IO.File]::ReadAllBytes($Path) }
    catch { return "$name cannot be read: $(Get-PlainError $_)" }
    $end = [Array]::IndexOf($bytes, [byte]10)
    $head = try { if ($end -gt 0) { ConvertFrom-Json -InputObject $script:IncidentUtf8.GetString($bytes, 0, $end) -ErrorAction Stop } } catch { $null }
    if ($null -eq $head -or $head.format -cne 'ExchangeReSearch' -or $head.version -isnot [ValueType]) { return "$name is damaged" }
    if ($head.version -gt $script:IncidentFormat) { return "$name was written by a newer version of the program (format $($head.version), this version knows $script:IncidentFormat)" }
    $now = Get-Sha256Text -Bytes $bytes -From ($end + 1)
    if ($now -cne "$($head.sha256)" -or ($Sha256 -and $now -cne $Sha256)) { return "$name was changed or damaged after it was written, its SHA-256 is another one" }
    $Content.Text = $script:IncidentUtf8.GetString($bytes, $end + 1, $bytes.Length - $end - 1)
    $Content.Kind = "$($head.kind)"
    $Content.Lines = [int]$head.lines
    $Content.Sha256 = $now
}

function Read-IncidentFile {
    # Fact, Rows and Text (the lines of the rows) of a file. Throws with the reason when it must not be used
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Kind, [string]$Sha256)
    $content = @{}
    $why = Test-IncidentFile -Path $Path -Sha256 $Sha256 -Content $content
    if ($why) { throw $why }
    # All of them in one call: thousands of calls take seconds
    # @() outside: one line alone would lose its list, and PowerShell 5.1 gives such an object no Count
    $rows = @(try { $content.Text.TrimEnd("`n") -split "`n" | ConvertFrom-Json -ErrorAction Stop | ForEach-Object { $_ } } catch { })
    if ($rows.Count -eq 0 -or $rows.Count -ne $content.Lines -or $content.Kind -cne $Kind -or $rows[0].kind -cne $Kind) { throw "$(Split-Path $Path -Leaf) is not a whole file of the kind $Kind" }
    if ($rows[0].version -isnot [ValueType] -or $rows[0].version -gt $script:IncidentFormat) { throw "$(Split-Path $Path -Leaf) was written by a newer version of the program (format $($rows[0].version), this version knows $script:IncidentFormat)" }
    [PSCustomObject]@{ Fact = $rows[0]; Rows = @($rows | Select-Object -Skip 1); Text = @($content.Text.TrimEnd("`n") -split "`n" | Select-Object -Skip 1); Sha256 = $content.Sha256 }
}

function Get-NextFileNumber {
    # The next number of a kind of file, also after one that has no entry in the journal
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Kind)
    $last = 0
    foreach ($f in [System.IO.Directory]::GetFiles($Path, "$Kind-*.jsonl*")) { if ((Split-Path $f -Leaf) -match "^$Kind-(\d{1,9})\.jsonl" -and [int]$Matches[1] -gt $last) { $last = [int]$Matches[1] } }
    $last + 1
}

function Get-IncidentFilePath {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Kind, [Parameter(Mandatory)][int]$Number)
    Join-Path $Path ('{0}-{1:000}.jsonl' -f $Kind, $Number)
}

# --- Quarantines of all incidents --------------------------------------------

function Read-SharedText {
    # The text of a file that another window may have open
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    $reader = New-Object System.IO.StreamReader $stream, $script:IncidentUtf8
    try { $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-FormerQuarantine {
    <#
    .SYNOPSIS
        Every mailbox that was the quarantine of an incident of this Windows account: its address, and
        'guid:' with its GUID when the journal has it (2.0.0-alpha6 did not write it). It has the
        copies, so nothing is ever deleted from it, whatever the settings say now. Throws when a
        journal cannot be read: then not all of them are known.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root)
    $all = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $folders = if ([System.IO.Directory]::Exists($Root)) { [System.IO.Directory]::GetDirectories($Root, 'INC-*') }
    foreach ($path in $folders) {
        $file = Join-Path $path 'journal.jsonl'
        # Never begun
        if (-not [System.IO.File]::Exists($file) -and [System.IO.Directory]::GetFiles($path, 'plan-*').Count -eq 0) { continue }
        try { $text = Read-SharedText -Path $file } catch { throw "Which mailboxes were a quarantine before is not known, because the journal of $(Split-Path $path -Leaf) cannot be read: $(Get-PlainError $_)" }
        # Not entry by entry: ten thousand of them take half a minute. A damaged journal gives its lines too
        foreach ($m in [regex]::Matches($text, '(?<!\\)"quarantine":("(?:[^"\\\r\n]|\\.)*")')) {
            $one = "$(ConvertFrom-Json -InputObject "[$($m.Groups[1].Value)]")".Trim()
            if ($one) { $null = $all.Add($one) }
        }
        foreach ($m in [regex]::Matches($text, '(?<!\\)"quarantineGuid":"([^"\\\r\n]+)"')) { $null = $all.Add("guid:$($m.Groups[1].Value)") }
    }
    Write-Output -InputObject $all -NoEnumerate
}

function Test-CopyPlace {
    # Whether a folder is one of the copies of a plan (Get-CopyFolderName), in whatever mailbox it lies
    [CmdletBinding()]
    param([string]$Folder)
    $Folder -cmatch '(\A|\\)INC-\d{4}-\d{4,9} plan \d{3,9}( |\\|\z)'
}
