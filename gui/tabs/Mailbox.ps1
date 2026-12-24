<#
.SYNOPSIS
    Mailbox tab: find messages in one mailbox and list them. Copying, moving and recovering
    belong to later versions and are switched off.
#>

function Initialize-MailboxTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Mailbox.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Mailbox = Get-XamlElement -Root $root -Path $path
    Add-CellTip -Style $root.FindResource('CellText')
    $ui = $script:App.Ui.Mailbox
    if (-not $script:App.Search) { $script:App.Search = @{} }
    $script:App.Search.Mailbox = New-TabSearch -Tab 'Mailbox'
    $ui.BtnSearch.Add_Click({ Start-MailboxTab })
    $ui.BtnStop.Add_Click({ Stop-MailboxTab })
    $ui.BtnContinue.Add_Click({ if (Resume-TabSearch -Tab 'Mailbox') { Show-MailboxTab } })
    $ui.BtnNew.Add_Click({ Clear-TabSearch -Tab 'Mailbox'; Show-MailboxTab })
    $ui.BtnExport.Add_Click({ Export-MailboxTab })
    Add-ProblemMark -Button $ui.MarkMessages -Tab 'Mailbox' -Table 'Mailboxes'
    $ui.LblZone.Text = Get-ZoneText
    Show-MailboxTab
    Add-ShellTab -Title 'Mailbox' -Root $root -Actions @{
        Clear   = { Set-TabSearchServer -Tab 'Mailbox'; Show-MailboxTab }
        Export  = { Export-MailboxTab }
        Find    = { [void]$script:App.Ui.Mailbox.TxtMailbox.Focus() }
        Tick    = { Update-MailboxProgress }
        Closing = { Stop-MailboxTab -Reason 'the window was closed' }
    }
}

function Start-MailboxTab {
    [CmdletBinding()]
    param()
    if ($script:App.Search.Mailbox.Phase -eq 'Running') { return }
    $name = "$($script:App.Ui.Mailbox.TxtMailbox.Text)".Trim()
    try {
        if (-not $name) { throw 'Enter the address of a mailbox' }
        if ($name -match '[\x00-\x1F*;]') { throw 'Enter one mailbox: its address, without * and ;' }
        $condition = Get-TabCondition -Tab 'Mailbox'
        $connection = Get-SearchConnection
        $runs = Start-TabSearch -Tab 'Mailbox' -Condition $condition -Connection $connection -Mailbox @([PSCustomObject]@{ Address = $name; HasArchive = $true }) -Target $name -Where "In $name, with its archive and Recoverable Items." -Identity $name
    } catch { Show-SearchHint -Tab 'Mailbox' -Text "$_"; return }
    if ($runs) { Show-MailboxTab }
}

function Stop-MailboxTab {
    [CmdletBinding()]
    param([string]$Reason = 'stopped by the operator')
    if ($script:App.Search.Mailbox.Phase -ne 'Running') { return }
    Stop-TabSearch -Tab 'Mailbox' -Reason $Reason
    Show-MailboxTab
}

function Update-MailboxProgress {
    [CmdletBinding()]
    param()
    if (Test-TabSearchDraw -Search $script:App.Search.Mailbox) { Show-MailboxTab }
}

function Show-MailboxTab {
    # The state and both tables
    [CmdletBinding()]
    param()
    Show-TabSearch -Tab 'Mailbox'
    $ui = $script:App.Ui.Mailbox
    $s = $script:App.Search.Mailbox
    $c = $s.Control
    $rows = @(if ($c) { $c.MessageRows | Where-Object { $_ } })
    $other = @(if ($c) { $c.OtherRows | Where-Object { $_ } })
    Set-GridTable -Grid $ui.GridMessages -Table (ConvertTo-DataTable $rows)
    # The panel beside the table shows the chosen one
    if ($rows.Count -and -not $ui.GridMessages.SelectedItem) { $ui.GridMessages.SelectedItem = $ui.GridMessages.Items[0] }
    Set-GridTable -Grid $ui.GridSimilar -Table (ConvertTo-DataTable $other)
    $title = { param($Text, $Shown, $Total) "$Text$(if ($c) { if ($Shown -lt $Total) { " ($Shown of $Total, the exported file has all)" } else { " ($Total)" } })" }
    $ui.LblMessages.Text = & $title 'Messages' $rows.Count $(if ($c) { $c.Messages } else { 0 })
    $ui.LblSimilar.Text = & $title 'Not the message: another MessageId that contains this one' $other.Count $(if ($c) { $c.Similar } else { 0 })
    $ui.PanelSimilar.Visibility = if ($other.Count) { 'Visible' } else { 'Collapsed' }
    $ui.LblNoMessages.Text = if ($rows.Count) { '' } elseif ($s.Phase -eq 'Draft') { 'Not searched yet' } elseif ($s.Phase -eq 'Running') { 'Reading the mailbox' } elseif ($c.Checked) { 'No message was found' } else { 'The mailbox was not checked, see above' }
    if ($s.Phase -ne 'Draft') { Set-TabSearchDrawn -Search $s -Changes $c.Changes -Ms 0 }
}

function Export-MailboxTab {
    # The messages and the similar ones: the column Match tells them apart
    [CmdletBinding()]
    param()
    Export-TabSearch -Tab 'Mailbox' -Show All -DefaultName 'mailbox-messages'
}
