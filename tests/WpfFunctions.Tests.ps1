# Copied from ExchangeRetry 0.11.2 and cut to what this program has
# Functions of gui/ that the tests of the tabs replace, run for real. Off Windows the WPF
# and Windows Forms types they make are stand-ins; the dialog itself is one everywhere.

BeforeDiscovery {
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
}

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Shell') { . (Join-Path $script:RepoRoot "gui/$n.ps1") }
    $script:OnWindows = $PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows
    if ($script:OnWindows) { Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms }
    if (-not ('NotingDispatcher' -as [type])) {
        # The two overloads PowerShell has to choose from, as Dispatcher has them
        Add-Type -TypeDefinition @'
using System;
public class NotingDispatcher {
  public Delegate Code; public object[] Arguments;
  public object BeginInvoke(Delegate method, params object[] args) { Code = method; Arguments = args; return this; }
  public object BeginInvoke(Delegate method, DayOfWeek priority, params object[] args) { throw new Exception("not this one"); }
  public void Run() { Code.DynamicInvoke(Arguments); }
}
'@
    }
}

Describe 'Invoke-ShellLater' {
    BeforeEach {
        $script:Got = @()
        $script:App = @{ Window = [PSCustomObject]@{ Dispatcher = New-Object NotingDispatcher } }
        $script:Post = { param($Value) Invoke-ShellLater -Argument $Value -Code { param($x) $script:Got += , $x } }
    }

    It 'runs the code later, not at once' {
        & $script:Post 'a'
        $script:Got.Count | Should -Be 0
        $script:App.Window.Dispatcher.Run()
        $script:Got -join ',' | Should -Be 'a'
    }

    It 'the code gets the argument itself: <Kind>' -TestCases @(
        @{ Kind = 'a hashtable, as the question about the logging'; Value = @{ What = 'x' } }
        @{ Kind = 'a list of two'; Value = @(1, 2) }
        @{ Kind = 'a list of one'; Value = @(1) }
        @{ Kind = 'an empty list'; Value = @() }
    ) {
        & $script:Post $Value
        $script:App.Window.Dispatcher.Run()
        $script:Got.Count | Should -Be 1
        [object]::ReferenceEquals($script:Got[0], $Value) | Should -BeTrue
    }

    It 'no argument is nothing, not an error' {
        & $script:Post $null
        $script:App.Window.Dispatcher.Run()
        "$($script:Got.Count) $($null -eq $script:Got[0])" | Should -Be '1 True'
    }
}

Describe 'Set-GridTable' {
    BeforeAll {
        $script:NewTable = {
            param([string[]]$Key)
            $t = New-Object System.Data.DataTable
            foreach ($n in 'RowKey', 'Text') { [void]$t.Columns.Add($n) }
            foreach ($k in $Key) { [void]$t.Rows.Add($k, "text of $k") }
            , $t
        }
        # What the function uses of a DataGrid. A new ItemsSource drops selection and sorting
        $script:NewGrid = {
            param([string]$Mode)
            $items = Add-Member -InputObject ([System.Collections.ArrayList]@()) NoteProperty SortDescriptions ([System.Collections.ArrayList]@()) -PassThru
            $g = [PSCustomObject]@{ Name = 'Grid'; SelectionMode = $Mode; Items = $items; Source = $null; SelectedItem = $null; SelectedItems = @(); CurrentItem = $null; CurrentColumn = $null; Columns = @(); IsKeyboardFocusWithin = $false; Template = $null; All = 0 }
            $g | Add-Member ScriptProperty ItemsSource { , $this.Source } {
                param($v)
                $this.Source = $v; $this.SelectedItem = $null; $this.SelectedItems = @()
                $this.Items.Clear(); $this.Items.SortDescriptions.Clear()
                if ($null -ne $v) { foreach ($row in $v) { [void]$this.Items.Add($row) } }
            }
            $g | Add-Member ScriptMethod SelectAll { $this.All++; $this.SelectedItems = @($this.Items) }
            $g
        }
        $script:Select = { param($Grid, [int[]]$Index) $Grid.SelectedItems = @(foreach ($i in $Index) { $Grid.Items[$i] }); $Grid.SelectedItem = $Grid.SelectedItems[0] }
    }
    BeforeEach {
        $script:App = @{ FillingGrid = $false; GridSort = @{} }
        # Uses protected methods of WPF
        Mock Add-GridSelection { $Grid.SelectedItems = @($Row); $Grid.SelectedItem = $Row[0] }
    }

    It 'a single selected row is selected again by its key: <Mode>' -TestCases @(@{ Mode = 'Single' }, @{ Mode = 'Extended' }) {
        $grid = & $script:NewGrid $Mode
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b', 'c')
        & $script:Select $grid 1
        $new = & $script:NewTable 'new', 'a', 'B', 'c'
        Set-GridTable -Grid $grid -Table $new
        "$($grid.SelectedItem['RowKey']) $($script:App.FillingGrid)" | Should -Be 'B False'
        # The row of the new table, not the one that was selected
        [object]::ReferenceEquals($grid.SelectedItem.Row.Table, $new) | Should -BeTrue
    }

    It 'several rows stay selected, one that is gone does not, a new one is not selected' {
        $grid = & $script:NewGrid 'Extended'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b', 'c')
        & $script:Select $grid 0, 1, 2
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'new', 'a', 'c')
        @($grid.SelectedItems | ForEach-Object { $_['RowKey'] }) -join ',' | Should -Be 'a,c'
        $grid.All | Should -Be 0
    }

    It 'nothing selected: nothing is selected after it' {
        $grid = & $script:NewGrid 'Extended'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a')
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b')
        "$($null -eq $grid.SelectedItem) $(@($grid.SelectedItems).Count)" | Should -Be 'True 0'
    }

    It 'the sorting comes back after an empty table, and the filter counts' {
        $grid = & $script:NewGrid 'Single'
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a')
        [void]$grid.Items.SortDescriptions.Add([PSCustomObject]@{ PropertyName = 'Text'; Direction = 'Descending' })
        Set-GridTable -Grid $grid
        $grid.Items.Count | Should -Be 0
        Set-GridTable -Grid $grid -Table (& $script:NewTable 'a', 'b') -Filter "Text LIKE '%of b%'"
        "$($grid.Items.Count) $($grid.Items[0]['RowKey']) $($grid.Items.SortDescriptions[0].PropertyName)" | Should -Be '1 b Text'
    }
}
