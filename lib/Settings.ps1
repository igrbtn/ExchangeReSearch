#Requires -Version 5.1
<#
.SYNOPSIS
    Settings and the operator log, both in the profile of the operator.
.DESCRIPTION
    The folder keeps the name of version 1.4.0, and so does settings.json: what that
    version has saved there stays in the file.
.NOTES
    Copied from ExchangeRetry 0.11.2 (lib/Monitoring.ps1, settings and operator log)
    Changed: a save writes only the values it was given and keeps all others; it fails
    aloud. An entry of the operator log that cannot be written is an error, not a warning.
    The entry has the domain and the computer. No thresholds, statistics and cache.
#>

# GetFolderPath resolves to %APPDATA% on Windows and works on non-Windows test hosts
$script:AppDataPath = Join-Path ([System.Environment]::GetFolderPath('ApplicationData')) 'EXRESearcher'

# Why Get-AppSettings had to use a default, one text each
$script:SettingsNotes = @()
# Names of the values that were not possible, and why the file could not be read at all
$script:SettingsRejected = @()
$script:SettingsUnread = ''
$script:InSettingsLock = $false

# --- Settings ----------------------------------------------------------------

function Get-DefaultSettings {
    [CmdletBinding()]
    param()

    @{
        LastServer        = ''
        RecentServers     = @()
        # Size and place of the window, WPF units. Left and Top stay empty until it was closed once
        WpfWindow         = @{
            Left      = $null
            Top       = $null
            Width     = 1680
            Height    = 1000
            Maximized = $false
        }
        # SMTP address; docs/design.md, section 6
        QuarantineMailbox = ''
        # Section 4: how long a plan may be used
        PlanValidMinutes  = 15
        # Section 4: how old the oldest part of a search may be for a plan
        SearchValidHours  = 4
        # Section 5: more than 8 gains nothing
        MailboxesAtOnce   = 4
        # Section 7: a copy of the operator log
        SharedLogFolder   = ''
        # Empty: found after each Connect
        EwsAddress        = ''
        # 'server|SHA-256' of certificates that only the operator trusts, one for a server
        TrustedCertificates = @()
    }
}

function Get-SettingError {
    # Why the value is not possible for this setting, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, $Value)

    $text = "$Value".Trim()
    $number = 0
    $whole = $text -match '^\d+$' -and [int]::TryParse($text, [ref]$number)
    switch ($Name) {
        'QuarantineMailbox' { if ($text -and $text -notmatch '^[^@\s<>"]+@[^@\s<>"]+\z') { "Quarantine mailbox: '$text' is not an address such as quarantine@contoso.com" } }
        'PlanValidMinutes' { if (-not $whole -or $number -lt 1 -or $number -gt 240) { "Plan is valid for: '$text' is not a whole number from 1 to 240" } }
        'SearchValidHours' { if (-not $whole -or $number -lt 1 -or $number -gt 24) { "Search for a plan begun at most, hours ago: '$text' is not a whole number from 1 to 24" } }
        'MailboxesAtOnce' { if (-not $whole -or $number -lt 1 -or $number -gt 8) { "Mailboxes checked at once: '$text' is not a whole number from 1 to 8" } }
        # Only this path: the logon goes there
        'EwsAddress' {
            $uri = $null
            if ($text -and -not ([uri]::TryCreate($text, 'Absolute', [ref]$uri) -and $uri.Scheme -eq 'https' -and -not $uri.UserInfo -and $text -match '^https://[A-Za-z0-9._-]+(:\d+)?/EWS/Exchange\.asmx\z')) { "EWS address: '$text' is not an address such as https://mail.contoso.com/EWS/Exchange.asmx" }
        }
        'TrustedCertificates' { foreach ($one in @($Value)) { if ($one -and "$one" -notmatch '^[^|\s]+\|[0-9A-Fa-f]{64}\z') { "Trusted certificates: '$one' is not a server and a SHA-256"; break } } }
        'SharedLogFolder' { if ($text -and ($text -notmatch '^(\\\\[^\\/:*?"<>|]+\\[^\\/:*?"<>|]+|[A-Za-z]:\\)' -or $text.Substring(2) -match '[:*?"<>|]')) { "Shared log folder: '$text' is not a full path such as \\server\share\folder" } }
    }
}

function Invoke-SettingsLocked {
    # Two open windows share the files. One of them reading while the other writes gets half
    # a file. Without the lock (a hung window, no right to it) the code runs all the same.
    # Inside itself it neither locks nor waits again: a hung window costs its two seconds once.
    param([Parameter(Mandatory)][scriptblock]$Code)
    if ($script:InSettingsLock) { & $Code; return }
    $mutex = $null
    $mine = $false
    try {
        $mutex = New-Object System.Threading.Mutex $false, "Global\ExchangeReSearch.settings.$([Environment]::UserName)"
        $mine = $mutex.WaitOne(2000)
    }
    # A window died with the lock: it is ours now
    catch [System.Threading.AbandonedMutexException] { $mine = $true }
    catch { Write-Verbose "settings lock: $_" }
    $script:InSettingsLock = $true
    try { & $Code }
    finally {
        $script:InSettingsLock = $false
        if ($mine) { try { $mutex.ReleaseMutex() } catch {} }
        if ($mutex) { $mutex.Dispose() }
    }
}

function Get-PlainError {
    # A .NET call reports 'Exception calling "Open" with "4" argument(s): ...': only the reason
    param([Parameter(Mandatory)]$ErrorItem)
    $ex = $ErrorItem.Exception
    while ($ex -is [System.Management.Automation.MethodInvocationException] -and $ex.InnerException) { $ex = $ex.InnerException }
    $ex.Message
}

function Read-SettingsFile {
    # What settings.json has, or nothing without the file. A damaged one is a FormatException,
    # and then a copy of it is kept; without that copy it is another error, and nothing may be
    # written over the file
    [CmdletBinding()]
    param()
    $file = Join-Path $script:AppDataPath 'settings.json'
    if (-not (Test-Path -LiteralPath $file)) { return }
    $text = [System.IO.File]::ReadAllText($file)
    $why = ''
    try {
        $json = $text | ConvertFrom-Json -ErrorAction Stop
        if ($json -is [System.Management.Automation.PSCustomObject]) { return $json }
        $why = 'it has no settings in it'
    } catch { $why = "$_" }
    [System.IO.File]::Copy($file, "$file.bad", $true)
    throw (New-Object System.FormatException "settings.json is damaged and was not used, a copy is kept as settings.json.bad: $why")
}

function Get-AppSettings {
    <#
    .SYNOPSIS
        The settings of this version, with defaults for what is missing or not possible.
        $script:SettingsNotes says which defaults had to be used, and why.
    #>
    [CmdletBinding()]
    param()

    $script:SettingsNotes = @()
    $script:SettingsRejected = @()
    $script:SettingsUnread = ''
    $settings = Get-DefaultSettings
    try { $json = Invoke-SettingsLocked { Read-SettingsFile } }
    catch {
        $script:SettingsNotes = @("The defaults are used: $(Get-PlainError $_)")
        # Nothing of a damaged file is left; one that is only held has its values still
        if ($_.Exception -is [System.FormatException]) { $script:SettingsRejected = @($settings.Keys) }
        else { $script:SettingsUnread = Get-PlainError $_ }
        return $settings
    }
    if (-not $json) { return $settings }

    foreach ($key in @($settings.Keys)) {
        $found = $json.PSObject.Properties[$key]
        if (-not $found -or $null -eq $found.Value) { continue }
        $raw = $found.Value
        $wrong = Get-SettingError -Name $key -Value $raw
        if ($wrong) {
            $script:SettingsNotes += "$wrong. The default is used: '$($settings[$key])'"
            $script:SettingsRejected += $key
            continue
        }
        $settings[$key] = if ($raw -is [System.Management.Automation.PSCustomObject]) {
            $table = @{}
            foreach ($p in $raw.PSObject.Properties) { $table[$p.Name] = $p.Value }
            $table
        }
        elseif ($settings[$key] -is [array]) { , @($raw | Where-Object { $_ }) }
        elseif ($settings[$key] -is [int]) { [int]$raw }
        else { $raw }
    }
    $settings
}

function Get-UnusedSetting {
    # Names of the values in the file that this version does not use: those of 1.4.0
    [CmdletBinding()]
    param()
    $known = Get-DefaultSettings
    try { $json = Invoke-SettingsLocked { Read-SettingsFile } } catch { return }
    if ($json) { foreach ($p in $json.PSObject.Properties) { if (-not $known.ContainsKey($p.Name)) { $p.Name } } }
}

function Save-AppSettings {
    <#
    .SYNOPSIS
        Write these values into settings.json. Everything else in the file stays, also
        what another window has saved meanwhile. Throws when it is not written.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Settings)

    try {
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        Invoke-SettingsLocked {
            $file = Join-Path $script:AppDataPath 'settings.json'
            $all = [ordered]@{}
            # The copy of a damaged file is there already
            $json = try { Read-SettingsFile } catch [System.FormatException] { $null }
            if ($json) { foreach ($p in $json.PSObject.Properties) { $all[$p.Name] = $p.Value } }
            foreach ($key in $Settings.Keys) { $all[$key] = $Settings[$key] }
            # Beside it first: a full disk must not leave half a file
            $new = "$file.new"
            [System.IO.File]::WriteAllText($new, ($all | ConvertTo-Json -Depth 10), (New-Object System.Text.UTF8Encoding $true))
            if ([System.IO.File]::Exists($file)) { [System.IO.File]::Replace($new, $file, [NullString]::Value) } else { [System.IO.File]::Move($new, $file) }
        }
    }
    catch { throw "The settings were not saved: $(Get-PlainError $_)" }
}

function Update-RecentServers {
    # The server just connected to is the first of ten
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Server)
    # One lock for both: between them another window may add its server
    Invoke-SettingsLocked {
        $known = (Get-AppSettings).RecentServers
        if ($script:SettingsUnread) { throw "The settings were not saved: $script:SettingsUnread" }
        $list = @($Server) + @($known | Where-Object { $_ -and $_ -ne $Server })
        Save-AppSettings -Settings @{ RecentServers = @($list | Select-Object -First 10); LastServer = $Server }
    }
}

# --- Operator log ------------------------------------------------------------

# 1.4.0 has written other columns to operator-log.csv and may still run beside this version:
# it gets no rows of ours, and its file is only read
$script:OperatorLogName = 'operator-log-2.csv'
$script:OperatorLogColumns = @('Timestamp', 'Domain', 'Operator', 'Computer', 'Action', 'Target', 'Result', 'Details')

function Get-OperatorLogPath {
    [CmdletBinding()]
    param()
    Join-Path $script:AppDataPath $script:OperatorLogName
}

function Write-OperatorLog {
    <#
    .SYNOPSIS
        One entry of the operator log. Throws when it is not on the disk: whoever asked for
        it must not go on.
    .PARAMETER Result
        STARTED before the action, then OK or FAILED. A search can also be INCOMPLETE (some
        mailboxes could not be checked) or STOPPED.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Action,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Target,
        [Parameter(Mandatory)][ValidateSet('STARTED', 'OK', 'INCOMPLETE', 'STOPPED', 'FAILED')][string]$Result,
        [string]$Details = ''
    )

    $file = Get-OperatorLogPath
    try {
        $row = [ordered]@{
            Timestamp = Get-Date -Format 'o'
            # Of the logon, not of the environment, which anybody can set
            Domain    = [Environment]::UserDomainName
            Operator  = [Environment]::UserName
            Computer  = [Environment]::MachineName
            Action    = $Action
            Target    = $Target
            Result    = $Result
            Details   = $Details
        }
        # An error of Exchange has several lines, an entry has one
        foreach ($name in @($row.Keys)) { $row[$name] = ("$($row[$name])" -replace '\s*[\r\n]+\s*', ' ').Trim() }
        $lines = @(Protect-CsvText -Data ([PSCustomObject]$row) | ConvertTo-Csv -NoTypeInformation)
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        Invoke-SettingsLocked { Add-OperatorLogLine -Path $file -Header $lines[0] -Line $lines[1] }
    }
    catch { throw "The operator log cannot be written: $(Get-PlainError $_) File: $file" }
}

function Add-OperatorLogLine {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Header, [Parameter(Mandatory)][string]$Line)

    $utf8 = New-Object System.Text.UTF8Encoding $true
    $stream = [System.IO.File]::Open($Path, 'OpenOrCreate', 'ReadWrite', 'Read')
    try {
        $before = ''
        if ($stream.Length -eq 0) {
            $mark = $utf8.GetPreamble()
            $stream.Write($mark, 0, $mark.Length)
            $before = "$Header`r`n"
        } else {
            $reader = New-Object System.IO.StreamReader $stream, $utf8, $true, 1024, $true
            $first = $reader.ReadLine()
            $reader.Dispose()
            # A spreadsheet that saved the file may have changed them
            if ($first -cne $Header) { throw 'The file has other columns than this version writes. Rename it, and a new one is made.' }
            $null = $stream.Seek(-1, 'End')
            if ($stream.ReadByte() -ne 10) { $before = "`r`n" }
        }
        $null = $stream.Seek(0, 'End')
        $bytes = $utf8.GetBytes("$before$Line`r`n")
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush($true)
    }
    finally { $stream.Dispose() }
}

function Read-LogFile {
    # Rows of a CSV file, also while another program has it open for writing
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        $reader = New-Object System.IO.StreamReader $stream, ([System.Text.Encoding]::UTF8), $true
        $text = $reader.ReadToEnd()
    } finally { $stream.Dispose() }
    if ($text.Trim()) { ConvertFrom-Csv -InputObject $text }
}

function Get-OperatorLog {
    <#
    .SYNOPSIS
        Entries of the operator log for the window, the newest first, with those of 1.4.0.
    .PARAMETER Folder
        With the files. A job loads this file by itself and must read the folder of its window.
    .OUTPUTS
        Rows, Total (before -Last), Errors ('file: reason' for each file that was not read).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Folder, [int]$Last = 5000)

    $rows = New-Object System.Collections.ArrayList
    $errors = @()
    $files = @(
        @{ Name = $script:OperatorLogName; Source = '2.0'; Needs = $script:OperatorLogColumns }
        @{ Name = 'operator-log.csv'; Source = '1.4.0'; Needs = 'Timestamp', 'Operator', 'Action', 'Target', 'Details', 'Computer' }
        @{ Name = 'search-audit.csv'; Source = '1.4.0 searches'; Needs = 'Timestamp', 'Operator', 'Action', 'SearchQuery', 'Scope', 'Result', 'Details', 'Computer' }
    )
    foreach ($f in $files) {
        $path = Join-Path $Folder $f.Name
        if (-not (Test-Path -LiteralPath $path)) { continue }
        try {
            $n = 0
            foreach ($r in Read-LogFile -Path $path) {
                if ($n -eq 0) {
                    $missing = @($f.Needs | Where-Object { -not $r.PSObject.Properties[$_] })
                    if ($missing) { throw "no column $($missing -join ', ')" }
                }
                $n++
                $time = [datetime]::MinValue
                $known = [datetime]::TryParse("$($r.Timestamp)", [cultureinfo]::InvariantCulture, 'None', [ref]$time)
                [void]$rows.Add([PSCustomObject]@{
                    RowKey   = "$($f.Name)|$n"
                    Time     = if ($known) { $time.ToString('yyyy-MM-dd HH:mm:ss') } else { "$($r.Timestamp)" }
                    Day      = if ($known) { $time.ToString('yyyy-MM-dd') } else { '' }
                    Operator = if ($f.Source -eq '2.0') { "$($r.Domain)\$($r.Operator)" } else { "$($r.Operator)" }
                    Computer = "$($r.Computer)"
                    Action   = "$($r.Action)"
                    Target   = if ($f.Name -eq 'search-audit.csv') { "$($r.Scope)" } else { "$($r.Target)" }
                    # 1.4.0 has no OK and FAILED, its text stays a text
                    Result   = if ($f.Source -eq '2.0') { "$($r.Result)" } else { '' }
                    Details  = if ($f.Name -eq 'search-audit.csv') { @($r.SearchQuery, $r.Result, $r.Details | Where-Object { $_ }) -join '; ' } else { "$($r.Details)" }
                    Source   = $f.Source
                    Number   = $n
                })
            }
        }
        catch { $errors += "$($f.Name): $(Get-PlainError $_)" }
    }
    $newest = @($rows | Sort-Object -Property @{ Expression = 'Time'; Descending = $true }, @{ Expression = 'Number'; Descending = $true })
    [PSCustomObject]@{ Rows = @($newest | Select-Object -First $Last); Total = $rows.Count; Errors = $errors }
}
