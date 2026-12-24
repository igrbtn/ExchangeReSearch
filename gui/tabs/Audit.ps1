<#
.SYNOPSIS
    Audit tab: the operator log of this profile, with the entries of version 1.4.0.
.DESCRIPTION
    Read in a job each time the tab is opened and on Refresh. The filters work on what was
    read, without another read.
#>

function Initialize-AuditTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Audit.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Audit = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')

    $ui = $script:App.Ui.Audit
    $script:App.Audit = @{
        Table   = $null
        # Rows that were read, or nothing when there is no answer
        Total   = $null
        State   = [PSCustomObject]@{ Text = 'Not read yet'; Level = '' }
        # The code fills the lists of the filters: no filter was chosen
        Filling = $false
    }
    foreach ($name in 'CmbOperator', 'CmbAction', 'CmbResult') { $ui[$name].Add_SelectionChanged({ Show-AuditFiltered }) }
    foreach ($name in 'DateFrom', 'DateTo') { $ui[$name].Add_SelectedDateChanged({ Show-AuditFiltered }) }
    $ui.TxtTarget.Add_TextChanged({ Show-AuditFiltered })
    $ui.BtnRefresh.Add_Click({ Update-AuditTab })
    $ui.BtnExport.Add_Click({ Export-AuditTab })
    Add-ProblemMark -Button $ui.MarkAudit -Tab 'Audit' -Table 'Operator log'
    Set-AuditChoice
    Show-AuditTable

    Add-ShellTab -Title 'Audit' -Root $root -Actions @{
        Shown     = { Update-AuditTab }
        Connected = { Update-AuditTab }
        Refresh   = { Update-AuditTab }
        Export    = { Export-AuditTab }
        Find      = { [void]$script:App.Ui.Audit.TxtTarget.Focus() }
        Reset     = { Clear-AuditFilter }
    }
}

function Update-AuditTab {
    [CmdletBinding()]
    param()
    $old = @('operator-log.csv', 'search-audit.csv' | Where-Object { Test-Path -LiteralPath (Join-Path $script:AppDataPath $_) })
    $script:App.Ui.Audit.TxtSource.Text = "Source: $(Get-OperatorLogPath)$(if ($old) { ", and of version 1.4.0 $($old -join ', ')" })"
    $null = Start-Request -Request (New-AuditRequest -Folder $script:AppDataPath) -OnComplete {
        param($result)
        $answer = @($result)[0]
        Set-AuditAnswer -Table (ConvertTo-AuditTable -Row @($answer.Rows)) -Total @($answer.Rows).Count -State (Get-AuditState -Answer $answer)
    } -OnError {
        param($err)
        $state = [PSCustomObject]@{ Text = ''; Info = ''; Level = ''; At = Get-Date; Problems = @(New-Problem -Kind Failed -Server 'This computer' -Text "$err") }
        Set-AuditAnswer -State $state
    }
}

function Set-AuditAnswer {
    # What a read brought; without a table it has failed, and old rows would look like new ones
    [CmdletBinding()]
    param($Table, $Total, [Parameter(Mandatory)]$State)
    $a = $script:App.Audit
    $a.Table = $Table
    $a.Total = $Total
    $a.State = $State
    Set-AuditChoice
    Show-AuditTable
    Set-ShellProblem -Tab 'Audit' -Table 'Operator log' -State $State -AnyConnection
    Set-ShellReadStatus -Text "Operator log: $(if ($null -eq $Total) { 'not read' } else { "$Total entries" })" -Tab 'Audit' -Table 'Operator log'
}

function Set-AuditChoice {
    # The lists of the filters: what occurs in the log. The chosen value stays
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Audit
    $rows = if ($null -ne $script:App.Audit.Table) { $script:App.Audit.Table.Rows }
    $script:App.Audit.Filling = $true
    try {
        foreach ($name in 'Operator', 'Action', 'Result') {
            $box = $ui["Cmb$name"]
            $chosen = "$($box.SelectedItem)"
            $values = @(foreach ($r in $rows) { "$($r[$name])" }) + @(if ($chosen -and $chosen -ne '(All)') { $chosen })
            $box.Items.Clear()
            foreach ($v in @('(All)') + @($values | Where-Object { $_ } | Sort-Object -Unique)) { [void]$box.Items.Add($v) }
            $box.SelectedItem = if ($chosen) { $chosen } else { '(All)' }
        }
    } finally { $script:App.Audit.Filling = $false }
}

function Show-AuditFiltered {
    # A filter was changed by the operator
    [CmdletBinding()]
    param()
    if (-not $script:App.Audit.Filling) { Show-AuditTable }
}

function Show-AuditTable {
    [CmdletBinding()]
    param()
    $a = $script:App.Audit
    $ui = $script:App.Ui.Audit
    $of = @{ Target = "$($ui.TxtTarget.Text)".Trim(); From = $ui.DateFrom.SelectedDate; To = $ui.DateTo.SelectedDate }
    foreach ($name in 'Operator', 'Action', 'Result') { $v = "$($ui["Cmb$name"].SelectedItem)"; if ($v -ne '(All)') { $of[$name] = $v } }
    Set-GridTable -Grid $ui.GridAudit -Table $a.Table -Filter (ConvertTo-AuditFilter @of)
    $shown = if ($null -ne $a.Total) { @($ui.GridAudit.Items).Count }
    $view = Get-TablePanelView -Title 'Operator log' -Total $a.Total -Shown $shown -State $a.State
    $ui.HeadAudit.DataContext = $view
    $ui.LblNoRows.Text = if ($null -eq $a.Total -or $view.Empty -or $shown) { '' } elseif ($a.Total) { 'No entry matches the filters' } else { 'No entries yet' }
}

function Clear-AuditFilter {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Audit
    $script:App.Audit.Filling = $true
    try {
        foreach ($name in 'Operator', 'Action', 'Result') { $ui["Cmb$name"].SelectedItem = '(All)' }
        foreach ($name in 'DateFrom', 'DateTo') { $ui[$name].SelectedDate = $null }
        $ui.TxtTarget.Text = ''
    } finally { $script:App.Audit.Filling = $false }
    Show-AuditTable
}

function Export-AuditTab {
    # The rows the filters show
    [CmdletBinding()]
    param()
    Export-ShownData -Data @($script:App.Ui.Audit.GridAudit.Items) -DefaultName 'operator-log' -Columns 'Time', 'Operator', 'Computer', 'Action', 'Target', 'Result', 'Details', 'Source'
}
