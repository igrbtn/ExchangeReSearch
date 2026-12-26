# The window, the head of the script, the incidents and the documents name the same version

BeforeAll {
    $script:Root = Split-Path $PSScriptRoot
    $script:Find = { param([string]$File, [string]$Pattern) [regex]::Match([System.IO.File]::ReadAllText((Join-Path $script:Root $File)), $Pattern).Groups[1].Value }
}

Describe 'One version everywhere' {
    It '<File> has the version of the window' -TestCases @(
        @{ File = 'ExchangeReSearch.ps1'; Pattern = 'ExchangeReSearch v([\w.-]+)' }
        @{ File = 'ExchangeReSearch.ps1'; Pattern = '(?m)^\s*Version: ([\w.-]+?)\.?\s*$' }
        # It goes into every plan and report
        @{ File = 'lib/Plan.ps1'; Pattern = "ProgramVersion = '([^']+)'" }
        @{ File = 'README.md'; Pattern = 'Version (\d+\.\d+\.\d+[\w-]*)' }
        @{ File = 'README.ru.md'; Pattern = '\s(\d+\.\d+\.\d+[\w-]*)' }
        @{ File = 'docs/guide.md'; Pattern = '# ExchangeReSearch ([\w.-]+):' }
        @{ File = 'docs/guide.ru.md'; Pattern = '# ExchangeReSearch ([\w.-]+):' }
        @{ File = 'CHANGELOG.md'; Pattern = '(?m)^## ([\w.-]+)' }
    ) {
        $window = & $script:Find 'gui/xaml/MainWindow.xaml' 'Title="ExchangeReSearch v([^"]+)"'
        $window | Should -Match '^\d+\.\d+\.\d+'
        & $script:Find $File $Pattern | Should -Be $window
    }
}
