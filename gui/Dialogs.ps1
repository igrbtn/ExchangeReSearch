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
    # File the operator chose, or nothing. A CSV unless Filter says something else
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$DefaultName, [string]$Filter = 'CSV Files (*.csv)|*.csv')
    $dialog = New-Object Microsoft.Win32.SaveFileDialog
    $dialog.Filter = $Filter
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

function Test-AskedNumber {
    # Whether the question on the screen asks for no number, or has it typed: these digits and nothing else
    [CmdletBinding()]
    param()
    $want = $script:App.Asked.Number
    -not $want -or "$($script:App.Ui.Question.TxtNumber.Text)".Trim() -ceq $want
}

function Show-Question {
    <#
    .SYNOPSIS
        Ask the operator and wait for the answer: whether the button Yes was pressed. Not from the
        callback of a job, see Show-Message. Question: Title, Heading, Rows (Name, Text, Level),
        Note, Yes and No; without Yes there is nothing to agree to. With Number the operator has to
        type exactly that before Yes can be pressed, and Enter still means No. With Reason a text has
        to be typed (Test-CloseText), it is in $script:App.Answered afterwards, and Enter does nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Question)
    if ($script:App.Closing) { return $false }
    $path = Join-Path $script:App.XamlRoot 'Question.xaml'
    $window = Import-Xaml -Path $path
    foreach ($theme in $script:App.Window.Resources.MergedDictionaries) { $window.Resources.MergedDictionaries.Add($theme) }
    $window.Owner = $script:App.Window
    $ui = $script:App.Ui.Question = Get-XamlElement -Root $window -Path $path
    $ui.Page.DataContext = $Question
    # Enter and Escape are No, wherever the focus is
    [void]$ui.BtnNo.Focus()
    $ui.BtnYes.Visibility = if ($Question.Yes) { 'Visible' } else { 'Collapsed' }
    $script:App.Asked = @{ Window = $window; Yes = $false; Number = "$($Question.Number)" }
    $ui.AreaNumber.Visibility = if ($Question.Yes -and $Question.Number) { 'Visible' } else { 'Collapsed' }
    if ($Question.Number) {
        $ui.BtnYes.IsEnabled = $false
        $ui.TxtNumber.Add_TextChanged({ $script:App.Ui.Question.BtnYes.IsEnabled = Test-AskedNumber })
        [void]$ui.TxtNumber.Focus()
    }
    $ui.AreaReason.Visibility = if ($Question.Yes -and $Question.Reason) { 'Visible' } else { 'Collapsed' }
    $script:App.Answered = ''
    if ($Question.Reason) {
        $ui.BtnYes.IsEnabled = $false
        # Who types a reason and presses Enter has not said No
        $ui.BtnNo.IsDefault = $false
        $ui.LblReason.Text = Test-CloseText -Text ''
        $ui.TxtReason.Add_TextChanged({
            $q = $script:App.Ui.Question
            $script:App.Answered = $q.TxtReason.Text
            $why = Test-CloseText -Text $q.TxtReason.Text
            $q.LblReason.Text = "$why"
            $q.BtnYes.IsEnabled = -not $why
        })
        [void]$ui.TxtReason.Focus()
    }
    $ui.BtnYes.Add_Click({ if (Test-AskedNumber) { $script:App.Asked.Yes = $true; $script:App.Asked.Window.Close() } })
    try { [void]$window.ShowDialog(); [bool]$script:App.Asked.Yes } finally { $script:App.Asked = $null }
}
