<#
.SYNOPSIS
    Settings tab: the values of docs/design.md that a later version works with.
.DESCRIPTION
    Four values can be changed and are saved; under each stands that nothing uses it yet.
    What cannot act at all is switched off. A change is an action of the operator: without
    its entry in the operator log it is not saved.
#>

function Initialize-SettingsTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $path = Join-Path $XamlRoot 'Settings.xaml'
    $root = Import-Xaml -Path $path
    $script:App.Ui.Settings = Get-XamlElement -Root $root -Path $path
    $ui = $script:App.Ui.Settings
    # Text of each field as it was loaded, by the name of the setting
    $script:App.SettingsLoaded = @{}
    $ui.BtnSave.Add_Click({ Save-SettingsTab })
    $ui.BtnDiscard.Add_Click({ Show-SettingsTab; Show-SettingsResult -Text 'Changes discarded' })
    $ui.BtnOpenFolder.Add_Click({ Open-DataFolder })
    Show-SettingsTab
    Add-ShellTab -Title 'Settings' -Root $root -Actions @{
        # What the operator has typed stays
        Shown = { if (Test-SettingsChanged) { $script:App.Ui.Settings.TxtLastServer.Text = "$((Get-AppSettings).LastServer)" } else { Show-SettingsTab } }
    }
}

function Get-SettingsField {
    # Text box by the name of the setting
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Settings
    [ordered]@{ QuarantineMailbox = $ui.TxtQuarantine; MailboxesAtOnce = $ui.TxtAtOnce; PlanValidMinutes = $ui.TxtPlanValid; SharedLogFolder = $ui.TxtSharedLog }
}

function Show-SettingsResult {
    [CmdletBinding()]
    param([string]$Text, [string]$Level = '')
    $label = $script:App.Ui.Settings.LblResult
    $label.Text = $Text
    $label.Tag = $Level
}

function Show-SettingsTab {
    # What the file has now
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Settings
    $settings = Get-AppSettings
    $notes = @($script:SettingsNotes)
    $fields = Get-SettingsField
    foreach ($name in $fields.Keys) {
        $fields[$name].Text = "$($settings[$name])"
        $script:App.SettingsLoaded[$name] = "$($settings[$name])"
    }
    $ui.TxtLastServer.Text = "$($settings.LastServer)"
    $ui.TxtLogPath.Text = Get-OperatorLogPath
    $old = @(Get-UnusedSetting | Sort-Object)
    $ui.LblOldValues.Text = if ($old) { "Values of version 1.4.0 that this version does not use. They stay in settings.json: $($old -join ', ')." } else { '' }
    Show-SettingsResult
    Set-ShellProblem -Tab 'Settings' -Table 'Settings' -State @{ Problems = @(foreach ($n in $notes) { New-Problem -Kind Warning -Server 'This computer' -Text $n }) } -AnyConnection
}

function Test-SettingsChanged {
    [CmdletBinding()]
    param()
    $fields = Get-SettingsField
    foreach ($name in $fields.Keys) { if ("$($fields[$name].Text)".Trim() -cne $script:App.SettingsLoaded[$name]) { return $true } }
    $false
}

function Save-SettingsTab {
    [CmdletBinding()]
    param()
    $fields = Get-SettingsField
    $wrong = @(foreach ($name in $fields.Keys) { Get-SettingError -Name $name -Value $fields[$name].Text })
    if ($wrong) { Show-SettingsResult -Text "Not saved. $($wrong -join '. ')" -Level Error; return }

    $now = Get-AppSettings
    if ($script:SettingsUnread) { Show-SettingsResult -Text "Not saved. settings.json cannot be read: $script:SettingsUnread" -Level Error; return }
    $new = @{}
    $repair = $false
    $told = @(foreach ($name in $fields.Keys) {
        $value = "$($fields[$name].Text)".Trim()
        # What the operator has changed here. Another window may have saved the other fields
        $changed = $value -cne $script:App.SettingsLoaded[$name]
        # A value of the file that could not be used is replaced, although its field shows the default
        $bad = $name -in $script:SettingsRejected
        if ($bad) { $repair = $true }
        if ($changed -or $bad) { $new[$name] = if ($now[$name] -is [int]) { [int]$value } else { $value } }
        if ($changed) { "${name}: '$($now[$name])' -> '$value'" }
    })
    if ($new.Count -eq 0) { Show-SettingsTab; Show-SettingsResult -Text 'Nothing has changed'; return }
    if ($repair) { $told += 'values that could not be used are replaced' }
    $details = $told -join '; '

    try { Write-ShellLog -Action 'Settings' -Target 'settings.json' -Result STARTED -Details $details }
    catch { Show-SettingsResult -Text "Not saved. $_" -Level Error; return }
    try { Save-AppSettings -Settings $new }
    catch {
        $why = "$_"
        try { Write-ShellLog -Action 'Settings' -Target 'settings.json' -Result FAILED -Details $why } catch { $why = "$why $_" }
        Show-SettingsResult -Text $why -Level Error
        return
    }
    Show-SettingsTab
    try {
        Write-ShellLog -Action 'Settings' -Target 'settings.json' -Result OK -Details $details
        Show-SettingsResult -Text "Saved at $(Get-Date -Format 'HH:mm:ss')" -Level Ok
    } catch { Show-SettingsResult -Text "Saved, but the outcome is not in the operator log. $_" -Level Warning }
}

function Open-DataFolder {
    # Settings and logs in the Explorer
    [CmdletBinding()]
    param()
    try {
        $null = [System.IO.Directory]::CreateDirectory($script:AppDataPath)
        Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$script:AppDataPath`""
    } catch { Show-SettingsResult -Text "The folder was not opened: $_" -Level Error }
}
