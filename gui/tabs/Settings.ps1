<#
.SYNOPSIS
    Settings tab: the values of docs/design.md that a later version works with.
.DESCRIPTION
    What can be changed is saved; under a value that nothing uses yet stands that. What
    cannot act at all is switched off. A change is an action of the operator: without its
    entry in the operator log it is not saved.
    The EWS address and the rights are checked in jobs, which only read. The buttons of a
    running check stop it.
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
    # Last answer about the EWS address, and the jobs that run
    $script:App.Ews = @{ Answer = $null; Job = $null; RightsJob = $null; Field = '' }
    $ui.BtnEwsTest.Add_Click({ if ($script:App.Ews.Job) { Stop-EwsCheck } else { Update-EwsCheck } })
    $ui.BtnEwsTrust.Add_Click({ Set-CertificateTrust })
    $ui.TxtEws.Add_TextChanged({ Clear-EwsAnswer })
    $ui.BtnRights.Add_Click({ if ($script:App.Ews.RightsJob) { Stop-RightsCheck } else { Update-RightsCheck } })
    Show-EwsState -Text 'Not checked yet'
    Show-RightsState -Text 'Rights: not checked yet'
    Show-SettingsTab
    Add-ShellTab -Title 'Settings' -Root $root -Actions @{
        # What the operator has typed stays
        Connected = { if (-not $script:App.Ews.Job) { Update-EwsCheck } }
        # What was found out belongs to the earlier server
        Clear = {
            param($text)
            Stop-EwsCheck; Stop-RightsCheck
            Show-EwsState -Text "Not checked yet. $text"
            Show-RightsState -Text "Rights: not checked yet. $text"
        }
        Shown = { if (Test-SettingsChanged) { $script:App.Ui.Settings.TxtLastServer.Text = "$((Get-AppSettings).LastServer)" } else { Show-SettingsTab } }
    }
}

function Get-SettingsField {
    # Text box by the name of the setting
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Settings
    [ordered]@{ QuarantineMailbox = $ui.TxtQuarantine; EwsAddress = $ui.TxtEws; MailboxesAtOnce = $ui.TxtAtOnce; PlanValidMinutes = $ui.TxtPlanValid; SearchValidHours = $ui.TxtSearchValid; SharedLogFolder = $ui.TxtSharedLog }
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

# --- EWS address -------------------------------------------------------------

function Show-EwsState {
    [CmdletBinding()]
    param([string]$Text, [string]$Level = '', $Answer)
    $ui = $script:App.Ui.Settings
    $script:App.Ews.Answer = $Answer
    $ui.LblEws.Text = $Text
    $ui.LblEws.Tag = $Level
    $ui.BtnEwsTest.Content = if ($script:App.Ews.Job) { 'Stop' } else { 'Test' }
    $trust = $Answer -and ($Answer.ByPin -or ($Answer.Kind -eq 'Certificate' -and $Answer.Sha256))
    $ui.BtnEwsTrust.Content = if ($Answer -and $Answer.ByPin) { 'Stop trusting this certificate' } else { 'Trust this certificate' }
    $ui.BtnEwsTrust.Visibility = if ($trust) { 'Visible' } else { 'Collapsed' }
}

function Clear-EwsAnswer {
    # The field has another address than the one that was checked
    [CmdletBinding()]
    param()
    if (-not ($script:App.Ews.Answer -or $script:App.Ews.Job)) { return }
    if ("$($script:App.Ui.Settings.TxtEws.Text)".Trim() -ceq $script:App.Ews.Field) { return }
    Stop-EwsCheck
    Show-EwsState -Text 'Not checked yet: the address was changed'
}

function Update-EwsCheck {
    # The address in the field, also one that is not saved; without one it is looked for
    [CmdletBinding()]
    param()
    $address = "$($script:App.Ui.Settings.TxtEws.Text)".Trim()
    $wrong = Get-SettingError -Name 'EwsAddress' -Value $address
    if ($wrong) { Show-EwsState -Text $wrong -Level Error; return }
    if (-not $address -and -not $script:AppState.Connected) { Show-EwsState -Text 'Connect to a server to find the address, or type it here'; return }
    $request = New-EwsCheckRequest -Address $address -Server "$($script:AppState.Server)" -Trusted @((Get-AppSettings).TrustedCertificates)
    $script:App.Ews.Field = $address
    try {
        $script:App.Ews.Job = Start-Request -Request $request -OnComplete {
            param($result)
            $script:App.Ews.Job = $null
            Set-EwsAnswer -Answer (@($result) | Select-Object -First 1)
        } -OnError {
            param($err)
            $script:App.Ews.Job = $null
            Show-EwsState -Text "Not checked: $err" -Level Error
        }
        Show-EwsState -Text $(if ($address) { "Checking $address" } else { 'Looking for the address' }) -Level Busy
    } catch { Show-EwsState -Text "Not checked: $_" -Level Error }
}

function Set-EwsAnswer {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer)
    $others = @($Answer.Tried | Where-Object { $_ })
    if ($Answer.Ok) {
        $text = "Works: $($Answer.Address), $($Answer.Ms) ms, checked at $(Get-Date -Format 'HH:mm:ss')"
        $level = 'Ok'
        if ($Answer.ByPin) { $text += ". Windows does not trust the certificate of this server, you do. Thumbprint $($Answer.Thumbprint)"; $level = 'Warning' }
        if ($others) { $text += "`nTried before: $($others -join '; ')" }
        Show-EwsState -Text $text -Level $level -Answer $Answer
        return
    }
    $text = "Does not work: $($Answer.Address). $($Answer.Text)"
    if ($others.Count -gt 1) { $text += "`nAlso tried: $(($others | Select-Object -Skip 1) -join '; ')" }
    Show-EwsState -Text $text -Level Error -Answer $Answer
}

function Stop-EwsCheck {
    [CmdletBinding()]
    param()
    if (-not $script:App.Ews.Job) { return }
    $null = Stop-AsyncJob -Job $script:App.Ews.Job
    $script:App.Ews.Job = $null
    Show-EwsState -Text 'The check was stopped' -Level Warning
}

function Set-CertificateTrust {
    # Trust exactly the certificate that was refused, for this server, or take that back
    [CmdletBinding()]
    param()
    $answer = $script:App.Ews.Answer
    if (-not $answer -or -not $answer.Sha256) { return }
    $server = ([uri]$answer.Address).Authority
    $rest = @(foreach ($t in (Get-AppSettings).TrustedCertificates) { if ($t -and ("$t" -split '\|')[0] -ne $server) { $t } })
    if ($script:SettingsUnread) { Show-EwsState -Text "Not saved. settings.json cannot be read: $script:SettingsUnread" -Level Error -Answer $answer; return }
    $action = if ($answer.ByPin) { 'Stop trusting certificate' } else { 'Trust certificate' }
    $new = if ($answer.ByPin) { $rest } else { $rest + "$server|$($answer.Sha256)" }
    $details = "SHA-256 $($answer.Sha256), thumbprint $($answer.Thumbprint)"
    try { Write-ShellLog -Action $action -Target $server -Result STARTED -Details $details }
    catch { Show-EwsState -Text "Not saved. $_" -Level Error -Answer $answer; return }
    try { Save-AppSettings -Settings @{ TrustedCertificates = @($new) } }
    catch {
        $why = "$_"
        try { Write-ShellLog -Action $action -Target $server -Result FAILED -Details $why } catch { $why = "$why $_" }
        Show-EwsState -Text $why -Level Error -Answer $answer
        return
    }
    $note = ''
    try { Write-ShellLog -Action $action -Target $server -Result OK -Details $details } catch { $note = "$_" }
    Update-EwsCheck
    if ($note) { Show-SettingsResult -Text "Saved, but the outcome is not in the operator log. $note" -Level Warning }
}

# --- Rights ------------------------------------------------------------------

function Show-RightsState {
    [CmdletBinding()]
    param([string]$Text, [string]$Level = '', [array]$Line = @())
    $ui = $script:App.Ui.Settings
    $ui.LblRights.Text = $Text
    $ui.LblRights.Tag = $Level
    # Get-OperatorRight always gives five rows
    $i = 0
    foreach ($label in $ui.LblRight1, $ui.LblRight2, $ui.LblRight3, $ui.LblRight4, $ui.LblRight5) {
        $label.Text = if ($i -lt $Line.Count) { $Line[$i].Text } else { '' }
        $label.Tag = if ($i -lt $Line.Count) { $Line[$i].Level } else { '' }
        $label.Visibility = if ($i -lt $Line.Count) { 'Visible' } else { 'Collapsed' }
        $i++
    }
    $ui.BtnRights.Content = if ($script:App.Ews.RightsJob) { 'Stop' } else { 'Check rights' }
}

function Update-RightsCheck {
    [CmdletBinding()]
    param()
    $quarantine = "$($script:App.Ui.Settings.TxtQuarantine.Text)".Trim()
    $wrong = Get-SettingError -Name 'QuarantineMailbox' -Value $quarantine
    if ($wrong) { Show-RightsState -Text "Rights not checked. $wrong" -Level Error; return }
    if ($script:App.Ews.Job) { Show-RightsState -Text 'Rights not checked: the EWS address is still being checked' -Level Warning; return }
    $answer = $script:App.Ews.Answer
    $address = if ($answer -and $answer.Ok) { $answer.Address } else { '' }
    $request = New-RightsRequest -Connected $script:AppState.Connected -Quarantine $quarantine -EwsAddress $address -Trusted @((Get-AppSettings).TrustedCertificates)
    try {
        $script:App.Ews.RightsJob = Start-Request -Request $request -OnComplete {
            param($result)
            $script:App.Ews.RightsJob = $null
            $view = Get-RightsView -Row @($result)
            Show-RightsState -Text $view.Text -Line $view.Line
        } -OnError {
            param($err)
            $script:App.Ews.RightsJob = $null
            Show-RightsState -Text "Rights not checked: $err" -Level Error
        }
        Show-RightsState -Text 'Checking rights' -Level Busy
    } catch { Show-RightsState -Text "Rights not checked: $_" -Level Error }
}

function Stop-RightsCheck {
    [CmdletBinding()]
    param()
    if (-not $script:App.Ews.RightsJob) { return }
    $null = Stop-AsyncJob -Job $script:App.Ews.RightsJob
    $script:App.Ews.RightsJob = $null
    Show-RightsState -Text 'Rights: the check was stopped' -Level Warning
}
