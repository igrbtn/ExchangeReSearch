<#
.SYNOPSIS
    Message boxes of the window, the save dialog and the clipboard.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: only the dialogs that are used now, export as CSV only.
#>

function Show-Message {
    <#
    .SYNOPSIS
        A message box with OK. It is posted: the caller goes on at once, and jobs are
        still polled while the box is open. Opened straight from a callback it would
        hold up the polling until the operator closes it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Text,
        [Parameter(Mandatory)][string]$Title,
        [ValidateSet('Information', 'Warning', 'Error')][string]$Icon = 'Information'
    )

    $box = [System.Action[object]] {
        param($m)
        if ($script:App.Closing) { return }
        [void][System.Windows.MessageBox]::Show($script:App.Window, $m.Text, $m.Title, 'OK', $m.Icon)
    }
    [void]$script:App.Window.Dispatcher.BeginInvoke($box, [object[]]@(@{ Text = $Text; Title = $Title; Icon = $Icon }))
}

function Set-ClipboardText {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    # SetText fails while another program holds the clipboard, this one tries again
    [System.Windows.Clipboard]::SetDataObject($Text, $true)
}

function Get-SavePath {
    # CSV file the operator chose, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$DefaultName)
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Filter = 'CSV Files (*.csv)|*.csv'
    $dialog.FileName = "$DefaultName-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    if ($dialog.ShowDialog($script:App.Window)) { $dialog.FileName }
}

function Export-ShownData {
    # Ask for a file and write these columns, in this order
    [CmdletBinding()]
    param([array]$Data = @(), [Parameter(Mandatory)][string]$DefaultName, [Parameter(Mandatory)][string[]]$Columns)
    if ($Data.Count -eq 0) {
        Show-Message -Text 'No data to export.' -Title 'Export'
        return
    }
    try {
        $path = Get-SavePath -DefaultName $DefaultName
        if (-not $path) { return }
        Export-CsvFile -Data @($Data | Select-Object -Property $Columns) -Path $path
        Set-ShellStatus "Exported to $path"
    } catch { Set-ShellStatus "Export error: $_" }
}
