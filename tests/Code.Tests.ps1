# Copied from ExchangeRetry 0.11.2 and cut to what this program has
BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:AllScripts = @('ExchangeReSearch.ps1') + @(foreach ($d in 'lib', 'gui', 'scripts') {
        Get-ChildItem (Join-Path $script:RepoRoot $d) -Recurse -File -Filter '*.ps1' | ForEach-Object { $_.FullName.Substring($script:RepoRoot.Length + 1).Replace('\', '/') }
    })
}

Describe 'Script syntax' {
    It 'parses all scripts without errors' {
        foreach ($rel in $script:AllScripts) {
            $tokens = $null
            $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$tokens, [ref]$errors)
            $errors | Should -BeNullOrEmpty -Because "$rel must be syntactically valid"
        }
    }

    It 'stops no job with BeginStop in the thread of the window' {
        # It held the window for up to 2.5 s. Workers.ps1 runs inside a job, there it may wait
        $bad = foreach ($rel in $script:AllScripts | Where-Object { $_ -ne 'lib/Workers.ps1' }) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            foreach ($c in $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)) { if ("$($c.Member)" -eq 'BeginStop') { "${rel}:$($c.Extent.StartLineNumber)" } }
        }
        $bad | Should -BeNullOrEmpty
    }

    It 'counts only what Format-Count has a word for' {
        # The set is checked when the text is made: a rare state would break the page
        $set = @([regex]::Match([System.IO.File]::ReadAllText((Join-Path $script:RepoRoot 'lib/Incident.ps1')), "ValidateSet\(('mailbox'[^)]*)\)").Groups[1].Value -split ', ' | ForEach-Object { $_.Trim("'") })
        $n = 0
        $bad = foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            foreach ($c in $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Format-Count' }, $true)) {
                $of = $c.CommandElements[2]
                $n++
                if ($of -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $of.Value -cnotin $set) { "${rel}:$($of.Extent.StartLineNumber) $($of.Value)" }
            }
        }
        $n | Should -BeGreaterThan 100
        $bad | Should -BeNullOrEmpty
    }

    It 'has no value of a hashtable that is an if without else' {
        # PowerShell 7 parses it, Windows PowerShell 5.1 does not when another key follows
        $bad = foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            foreach ($hash in $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.HashtableAst] }, $true)) {
                foreach ($pair in $hash.KeyValuePairs) {
                    if ($pair.Item2 -is [System.Management.Automation.Language.IfStatementAst] -and -not $pair.Item2.ElseClause) { "${rel}:$($pair.Item1.Extent.StartLineNumber)" }
                }
            }
        }
        $bad | Should -BeNullOrEmpty
    }
}

Describe 'ASCII-only scripts' {
    # Windows PowerShell 5.1 reads a BOM-less UTF-8 file as ANSI: a multi-byte
    # character can turn into a quote and break parsing (baseline defect D1).
    BeforeAll {
        function script:Get-NonAsciiLines {
            param([Parameter(Mandatory)][string]$Path)
            $bytes = [System.IO.File]::ReadAllBytes($Path)
            $line = 1
            $hits = [System.Collections.Generic.List[int]]::new()
            foreach ($b in $bytes) {
                if ($b -eq 10) { $line++; continue }
                if ($b -gt 127 -and ($hits.Count -eq 0 -or $hits[$hits.Count - 1] -ne $line)) { $hits.Add($line) }
            }
            , $hits.ToArray()
        }
    }

    It 'detects a non-ASCII byte and reports its line' {
        $tmp = Join-Path ([System.IO.Path]::GetTempPath()) "ascii-check-$([guid]::NewGuid()).ps1"
        try {
            [System.IO.File]::WriteAllBytes($tmp, [byte[]](0x61, 0x0A, 0x62, 0xE2, 0x94, 0x80, 0x0A))
            Get-NonAsciiLines -Path $tmp | Should -Be @(2)
        } finally {
            Remove-Item $tmp -ErrorAction SilentlyContinue
        }
    }

    It 'every .ps1 in the repository is pure ASCII' {
        $files = @(Get-ChildItem -Path $script:RepoRoot -Recurse -File -Filter '*.ps1' |
            Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' })
        $files.Count | Should -BeGreaterThan 0
        $bad = foreach ($f in $files) {
            $lines = Get-NonAsciiLines -Path $f.FullName
            if ($lines.Count -gt 0) { "$($f.FullName) lines $($lines -join ',')" }
        }
        $bad | Should -BeNullOrEmpty
    }
}

Describe 'Function definitions' {

    It 'defines each function in exactly one file' {
        $seen = @{}
        foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $fns = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
            foreach ($fn in $fns) {
                if (-not $seen.ContainsKey($fn.Name)) { $seen[$fn.Name] = [System.Collections.Generic.List[string]]::new() }
                if ($seen[$fn.Name] -notcontains $rel) { $seen[$fn.Name].Add($rel) }
            }
        }
        $dupes = $seen.GetEnumerator() | Where-Object { $_.Value.Count -gt 1 } |
            ForEach-Object { "$($_.Key): $($_.Value -join ', ')" }
        $dupes | Should -BeNullOrEmpty
    }
}

Describe 'Call sites match lib function signatures' {
    # Guards against calling a lib function with a parameter name it does not declare
    # (e.g. -Identity vs -QueueIdentity), which fails only at runtime inside a runspace.
    It 'uses only declared parameter names when calling lib functions' {
        $defs = @{}
        foreach ($rel in ($script:AllScripts | Where-Object { $_ -match '^(lib|gui)/' })) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $fns = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)
            foreach ($fn in $fns) {
                $names = [System.Collections.Generic.List[string]]::new()
                if ($fn.Body.ParamBlock) {
                    foreach ($p in $fn.Body.ParamBlock.Parameters) {
                        $names.Add($p.Name.VariablePath.UserPath)
                        foreach ($attr in $p.Attributes) {
                            if ($attr -is [System.Management.Automation.Language.AttributeAst] -and
                                $attr.TypeName.Name -eq 'Alias') {
                                foreach ($arg in $attr.PositionalArguments) { $names.Add("$($arg.Value)") }
                            }
                        }
                    }
                }
                $defs[$fn.Name] = $names
            }
        }

        $common = @([System.Management.Automation.PSCmdlet]::CommonParameters) +
                  @([System.Management.Automation.PSCmdlet]::OptionalCommonParameters)

        $violations = [System.Collections.Generic.List[string]]::new()
        foreach ($rel in $script:AllScripts) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile(
                (Join-Path $script:RepoRoot $rel), [ref]$null, [ref]$null)
            $cmds = $ast.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true)
            foreach ($cmd in $cmds) {
                $name = $cmd.GetCommandName()
                if (-not $name -or -not $defs.ContainsKey($name)) { continue }
                $valid = @($defs[$name]) + $common
                foreach ($el in $cmd.CommandElements) {
                    if ($el -isnot [System.Management.Automation.Language.CommandParameterAst]) { continue }
                    $pn = $el.ParameterName
                    $exact  = @($valid | Where-Object { $_ -ieq $pn }).Count -gt 0
                    $prefix = @($valid | Where-Object { $_.StartsWith($pn, [System.StringComparison]::OrdinalIgnoreCase) })
                    if (-not $exact -and $prefix.Count -ne 1) {
                        $violations.Add("${rel}:$($el.Extent.StartLineNumber) $name -$pn")
                    }
                }
            }
        }
        $violations | Should -BeNullOrEmpty
    }
}
