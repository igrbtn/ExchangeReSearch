# Copied from ExchangeRetry 0.11.2 and cut to what this program has
# CSV files and formulas

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Csv', 'Views') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:T0 = [datetime]'2026-12-23T10:00:00'
}

Describe 'CSV files and formulas' {
    BeforeAll {
        $script:Rows = @(
            [PSCustomObject]@{ Subject = 'plain'; Number = 5; When = $script:T0; Span = [timespan]::FromSeconds(1); None = $null; Mid = 'a=b' }
            [PSCustomObject]@{ Subject = '=1+1'; Number = -5; When = $script:T0; Span = [timespan]::FromSeconds(-1); None = ''; Mid = "'=x" }
            [PSCustomObject]@{ Subject = '+1'; Number = -2.5; When = $script:T0; Span = $null; None = $null; Mid = ' =x' }
            [PSCustomObject]@{ Subject = '-1'; Number = [long]-7; When = $script:T0; Span = $null; None = $null; Mid = [char]'=' }
            [PSCustomObject]@{ Subject = '@SUM(A1)'; Number = [decimal]-1; When = $script:T0; Span = $null; None = $null; Mid = [uri]'-x' }
            [PSCustomObject]@{ Subject = "`tx"; Number = 0; When = $script:T0; Span = $null; None = $null; Mid = '' }
            [PSCustomObject]@{ Subject = "`rx"; Number = 0; When = $script:T0; Span = $null; None = $null; Mid = '' }
        )
        $script:Subjects = 'plain', "'=1+1", "'+1", "'-1", "'@SUM(A1)", "'`tx", "'`rx"
    }

    It 'the window: a text gets the apostrophe, a number, a date and the row itself stay' {
        $file = Join-Path $TestDrive 'w.csv'
        Export-CsvFile -Data $script:Rows -Path $file
        $back = @(Import-Csv $file)
        @($back.Subject) | Should -Be $script:Subjects
        # The comma is the decimal mark in some cultures
        @($back.Number -replace ',', '.') | Should -Be @('5', '-5', '-2.5', '-7', '-1', '0', '0')
        @($back.Mid) | Should -Be @('a=b', "'=x", ' =x', "'=", "'-x", '', '')
        $back[1].Span | Should -Be '-00:00:01'
        "$($back[1].None)$($back[0].None)" | Should -Be ''
        $script:Rows[1].Subject | Should -Be '=1+1'
        @($back[0].PSObject.Properties.Name) | Should -Be @($script:Rows[0].PSObject.Properties.Name)
    }

    It 'a name with brackets is this file and no pattern for another one' {
        $other = Join-Path $TestDrive 'log1.csv'
        [System.IO.File]::WriteAllText($other, 'precious')
        $folder = Join-Path $TestDrive 'x[1]'
        $null = [System.IO.Directory]::CreateDirectory($folder)
        foreach ($file in (Join-Path $TestDrive 'log[1].csv'), (Join-Path $folder 'n.csv')) {
            Export-CsvFile -Data ([PSCustomObject]@{ a = 'one' }) -Path $file
            [System.IO.File]::ReadAllText($file) | Should -Match 'one'
        }
        [System.IO.File]::ReadAllText($other) | Should -Be 'precious'
    }

    It 'every cell is protected as if each had been looked at, whatever stands in the others' {
        $values = '=', '=1; b==2', '; b=-', '@{b=-1}', "`t", 'x', '', $null, -1, [char]'-', "line`r`n=two", '; c', ('=a', 'b' | Write-Output -NoEnumerate)
        $rows = @(foreach ($a in $values) { foreach ($b in $values) { [PSCustomObject]@{ a = $a; b = $b; 'c-d e' = $a } } })
        $rows += [PSCustomObject]@{ 'c-d e' = '-'; b = '='; a = '+' }
        foreach ($data in $rows, @($rows | Select-Object @{ n = 'x=y; b'; e = { $_.a } }, b), @((ConvertTo-DataTable $rows).Rows | Select-Object a, b), @((ConvertTo-DataTable $rows).Rows)) {
            # Of the file as it was before: the cells that Excel would run
            $data | Export-Csv (Join-Path $TestDrive 'f.csv') -NoTypeInformation -Encoding UTF8
            Export-CsvFile -Data $data -Path (Join-Path $TestDrive 'e.csv')
            $before = @(Import-Csv (Join-Path $TestDrive 'f.csv')); $after = @(Import-Csv (Join-Path $TestDrive 'e.csv'))
            $wrong = @(for ($i = 0; $i -lt $data.Count; $i++) {
                foreach ($p in $before[$i].PSObject.Properties) {
                    $v = $data[$i].($p.Name)
                    $want = if ($p.Value -match '^[=+\-@\t\r]' -and ($v -isnot [ValueType] -or $v -is [char])) { "'$($p.Value)" } else { $p.Value -replace "`n=", "`n'=" }
                    if ($after[$i].($p.Name) -cne $want) { "row $i $($p.Name): '$($after[$i].($p.Name))' for '$want'" }
                }
            })
            $after.Count | Should -Be $data.Count
            $wrong -join "`n" | Should -BeNullOrEmpty
        }
    }

    It 'where the semicolon divides the cells: <Text> becomes <Is>' -TestCases @(
        @{ Text = 'Invoice;=1+1'; Is = "Invoice;'=1+1" }
        @{ Text = 'a;+1;-1;@x'; Is = "a;'+1;'-1;'@x" }
        @{ Text = "a`t=1"; Is = "a`t'=1" }
        @{ Text = 'a;"=1+1;'; Is = "a;`"'=1+1;" }
        @{ Text = "=1;=2"; Is = "'=1;'=2" }
        @{ Text = "$([char]0xFF1D)1"; Is = "'$([char]0xFF1D)1" }
        @{ Text = "$([char]0xFF0B)1"; Is = "'$([char]0xFF0B)1" }
        @{ Text = "$([char]0xFF0D)1"; Is = "'$([char]0xFF0D)1" }
        @{ Text = "$([char]0xFF20)x"; Is = "'$([char]0xFF20)x" }
        @{ Text = "a;$([char]0xFF1D)1"; Is = "a;'$([char]0xFF1D)1" }
        @{ Text = 'Meeting at 10; bring a=b - all, x@y.test'; Is = 'Meeting at 10; bring a=b - all, x@y.test' }
        @{ Text = 'Thanks ;-) see you'; Is = 'Thanks ;-) see you' }
        # A mark too many costs nothing
        @{ Text = 'Re: offer; =) more; -5%'; Is = "Re: offer; '=) more; '-5%" }
        @{ Text = 'a;  " =1'; Is = "a;  `" '=1" }
        @{ Text = '"=1'; Is = "`"'=1" }
        @{ Text = '" @x'; Is = "`" '@x" }
        @{ Text = '"quoted" = text'; Is = '"quoted" = text' }
        @{ Text = 'well; -) and'; Is = 'well; -) and' }
        @{ Text = "$([char]0x0421)$([char]0x0447)$([char]0x0435)$([char]0x0442); 5-6"; Is = "$([char]0x0421)$([char]0x0447)$([char]0x0435)$([char]0x0442); 5-6" }
    ) {
        $file = Join-Path $TestDrive 'semi.csv'
        # Beside a cell that needs nothing, in a row with a text of its own and in one without
        foreach ($row in [PSCustomObject]@{ a = 'x'; b = $Text }, [PSCustomObject]@{ 'x=y' = 'x'; b = $Text }) {
            Export-CsvFile -Data $row -Path $file
            (Import-Csv $file).b | Should -BeExactly $Is
        }
    }

    It 'a row with a text of its own is looked at as well' {
        $row = [PSCustomObject]@{ a = '=1'; b = 'x' } | Add-Member -MemberType ScriptMethod -Name ToString -Value { 'a row' } -Force -PassThru
        Export-CsvFile -Data $row -Path (Join-Path $TestDrive 'g.csv')
        (Import-Csv (Join-Path $TestDrive 'g.csv')).a | Should -Be "'=1"
    }

    It 'a file without such texts is the same as before, byte by byte' {
        $data = @($script:Rows[0], $script:Rows[0])
        Export-CsvFile -Data $data -Path (Join-Path $TestDrive 'a.csv')
        $data | Export-Csv (Join-Path $TestDrive 'b.csv') -NoTypeInformation -Encoding UTF8
        (Get-FileHash (Join-Path $TestDrive 'a.csv')).Hash | Should -Be (Get-FileHash (Join-Path $TestDrive 'b.csv')).Hash
    }

    It 'no other place writes a CSV file but the operator log' {
        $all = @(Get-ChildItem $script:RepoRoot -Filter *.ps1 -File) + @(foreach ($d in 'lib', 'gui') { Get-ChildItem (Join-Path $script:RepoRoot $d) -Filter *.ps1 -File -Recurse })
        $found = @($all | Select-String -Pattern 'Export-Csv\b|ConvertTo-Csv\b' | Where-Object { $_.Line -notmatch '^\s*#' } | ForEach-Object { $_.Filename })
        ($found | Group-Object | ForEach-Object { "$($_.Name) $($_.Count)" } | Sort-Object) -join ', ' | Should -Be 'Csv.ps1 1, Settings.ps1 1'
    }
}
