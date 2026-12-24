#Requires -Version 5.1
<#
.SYNOPSIS
    CSV files that a spreadsheet does not take for formulas.
.NOTES
    Copied from ExchangeRetry 0.11.2 (lib/Core.ps1, the export)
#>

function Protect-CsvText {
    <#
    .SYNOPSIS
        Rows for a CSV file: a text that begins with = + - @, a tab or a carriage return gets
        an apostrophe before it, or Excel takes it for a formula, and the sender of a mail
        writes its subject. Numbers and dates stay, and so do the rows that were handed over.
    #>
    [CmdletBinding()]
    param($Data)

    $marks = "=+-@`t`r"
    # A look at each value of 50000 rows takes Windows PowerShell 5.1 over 10 seconds. The
    # text of a row, '@{name=value; name=value}', says at once which of them to look at
    $named = New-Object regex '(?:^@\{|; )([^=;]+)=[=+\-@\t\r]'
    $plain = $null
    foreach ($item in $Data) {
        if ($null -eq $item) { continue }
        # A CSV has the columns of the first row
        if ($null -eq $plain) { $plain = @($item.PSObject.Properties | Where-Object { $_.Name -match '[=;]' }).Count -eq 0 }
        $custom = $item -is [System.Management.Automation.PSCustomObject]
        # An object may have a text of its own
        $said = if ($plain -and $custom) { "$item" } else { '' }
        if ($said.StartsWith('@{')) {
            $m = $named.Match($said)
            if (-not $m.Success) { $item; continue }
            $names = while ($m.Success) { $m.Groups[1].Value; $m = $m.NextMatch() }
        }
        else { $names = foreach ($p in $item.PSObject.Properties) { $p.Name } }
        $row = $null
        foreach ($name in $names) {
            $v = $item.$name
            if ($null -eq $v -or ($v -is [ValueType] -and $v -isnot [char])) { continue }
            # As Export-Csv writes it: a list only when PowerShell has wrapped it
            $text = if ($v -is [psobject]) { "$v" } else { $v.ToString() }
            if (-not $text -or $marks.IndexOf($text[0]) -lt 0) { continue }
            if (-not $row) { $row = if ($custom) { $item.PSObject.Copy() } else { $item | Select-Object * } }
            $row.$name = "'$text"
        }
        if ($row) { $row } else { $item }
    }
}

function Export-CsvFile {
    # The only way to a CSV file but for the operator log (Write-OperatorLog)
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Data, [Parameter(Mandatory)][string]$Path)
    Protect-CsvText -Data $Data | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
}
