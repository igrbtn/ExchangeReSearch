#Requires -Version 5.1
<#
.SYNOPSIS
    CSV files that a spreadsheet does not take for formulas.
.NOTES
    Copied from ExchangeRetry 0.11.2 (lib/Core.ps1, the export)
    Changed: the full-width forms of the signs, a sign after a semicolon, a tab or a line break in the
    text, and one after a quote at the beginning
#>

function Protect-CsvText {
    <#
    .SYNOPSIS
        Rows for a CSV file: a text that begins with = + - @, a tab or a carriage return gets
        an apostrophe before it, or Excel takes it for a formula, and the sender of a mail
        writes its subject. Numbers and dates stay, and so do the rows that were handed over.
        Where the semicolon divides the cells, as in a Russian Windows, Excel cuts a text at each one it
        has: a sign right after it gets an apostrophe too. A smiley, ;-), is no formula and stays.
    #>
    [CmdletBinding()]
    param($Data)

    $marks = "=+-@`t`r$([char]0xFF1D)$([char]0xFF0B)$([char]0xFF0D)$([char]0xFF20)"
    $inside = New-Object regex '(?:\A"[ "]*|[;\t\r\n][ "]*)(?!-\))(?=[=+\-@\uFF1D\uFF0B\uFF0D\uFF20])'
    # A look at each value of 50000 rows takes Windows PowerShell 5.1 over 10 seconds. The
    # text of a row, '@{name=value; name=value}', says at once which of them to look at
    $named = New-Object regex '(?:^@\{|; )([^=;]+)=(?:"[ "]*)?[=+\-@\t\r\uFF1D\uFF0B\uFF0D\uFF20]'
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
            if ($inside.IsMatch($said)) { $names = foreach ($p in $item.PSObject.Properties) { $p.Name } }
            elseif (-not $m.Success) { $item; continue }
            else { $names = while ($m.Success) { $m.Groups[1].Value; $m = $m.NextMatch() } }
        }
        else { $names = foreach ($p in $item.PSObject.Properties) { $p.Name } }
        $row = $null
        foreach ($name in $names) {
            $v = $item.$name
            if ($null -eq $v -or ($v -is [ValueType] -and $v -isnot [char])) { continue }
            # As Export-Csv writes it: a list only when PowerShell has wrapped it
            $text = if ($v -is [psobject]) { "$v" } else { $v.ToString() }
            if (-not $text) { continue }
            $safe = $inside.Replace($text, "`$0'")
            if ($marks.IndexOf($text[0]) -ge 0) { $safe = "'$safe" }
            if ($safe -ceq $text) { continue }
            if (-not $row) { $row = if ($custom) { $item.PSObject.Copy() } else { $item | Select-Object * } }
            $row.$name = $safe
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
