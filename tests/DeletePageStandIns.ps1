# Stand-ins for the steps Delete, Verify and Restore of the page of an incident: three messages that are
# copied, the jobs run here, the answers of the operator. Dot-source it in BeforeAll after PlanStandIns.ps1.

$script:WithWindow = {
    $script:Put = New-Object System.Collections.ArrayList
    $script:Asked = @(); $script:Yes = $true; $script:Closes = 0
    $d = [PSCustomObject]@{}
    $d | Add-Member ScriptMethod BeginInvoke { param($Do, $With) $null = $script:Put.Add(@{ Do = $Do; With = $With }) }
    $script:App.Window | Add-Member NoteProperty Dispatcher $d -Force
    $script:App.Window | Add-Member ScriptMethod Close { $script:Closes++ } -Force
    Mock Show-Question { $script:Asked += $Question; if ($script:Yes -is [scriptblock]) { & $script:Yes } else { $script:Yes } }
    Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
    Mock Write-WindowsEvent { $script:Events += "$Kind $Text$(if ($Warning) { ' !' })" }
    $script:Events = @()
}
$script:Later = { $all = @($script:Put); $script:Put.Clear(); foreach ($p in $all) { if ($p.With) { $p.Do.Invoke($p.With[0]) } else { $p.Do.Invoke() } } }
$script:Job = { param([string]$Name) @($script:Started | Where-Object { $_.Request.Name -match "^($Name) " })[-1] }
$script:Runs = { param([string]$Name = 'Delete') @($script:Started | Where-Object { $_.Request.Name -match "^($Name) " }).Count }
# The job, here
$script:Do = {
    param([string]$Name, [string]$Function)
    $j = & $script:Job $Name
    $with = $j.Request.Parameters
    if ($Function -eq 'Invoke-PlanVerify') { $with = $with.With.Clone(); $with.AtOnce = 1 }
    try { & $Function @with } catch { & $j.OnError "$_" $j.State; return }
    & $j.OnComplete $null $j.State
}
$script:DoCopy = { & $script:Do 'Quarantine copy' 'Invoke-PlanCopy' }
$script:DoDelete = { & $script:Do 'Delete|Check deleted' 'Invoke-PlanDeletion' }
$script:DoVerify = { & $script:Do 'Check again' 'Invoke-PlanVerify' }
# Three messages in a and b, copied; NoCopy: the last one has none. Apart: the two in a are not copies of
# one message, so each can be told from the other
$script:Ready = {
    param([switch]$NoCopy, [switch]$Apart)
    $key = if ($Apart) { 'U0sy' } else { 'U0s=' }
    $two = & $script:Item 'I1'; $two.SearchKey = $key
    & $script:Window; & $script:Online
    Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
    $script:Tab.TxtMessageId.Text = '<a@x.test>'
    & $script:Click 'BtnSearch'
    & $script:Has 'a@x.test' @((& $script:Item 'i1'), $two)
    & $script:Has 'b@x.test' @(& $script:Item 'i2')
    & $script:Has 'c@x.test'
    & $script:Bring 'Search' $null
    & $script:App.Tabs[0].Tick
    & $script:Click 'BtnPlan'
    & $script:RunPlan
    & $script:NewCopyBox
    & $script:AddMail 'a@x.test' 'i1'; & $script:AddMail 'a@x.test' 'I1' @{ Key = $key }; & $script:AddMail 'b@x.test' 'i2'
    & $script:WithWindow
    & $script:Click 'BtnCopy'
    & $script:Bring 'CopyCheck' ([PSCustomObject]@{ Ok = $true; Messages = 3; Mailboxes = 2; Bytes = 1; Rows = @() })
    & $script:Later
    if ($NoCopy) { $script:Hook.ExportItems = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } } }
    & $script:DoCopy
    $script:Hook.Clear(); $script:Asked = @(); $script:Calls.Clear()
}
$script:Answer = { param([int]$Messages = 3, [int]$Mailboxes = 2, [bool]$Ok = $true) [PSCustomObject]@{ Ok = $Ok; Messages = $Messages; Mailboxes = $Mailboxes; Rows = @([PSCustomObject]@{ Name = 'Can be undone'; State = 'Ok'; Text = 'yes' }) } }
# From the button to the answer of the operator
$script:Ask = { param([string]$Button = 'BtnDelete', $Answer = (& $script:Answer)) & $script:Click $Button; & $script:Bring 'DeleteCheck' $Answer; & $script:Later }
# What is drawn a moment after the button stands there now
$script:Draw = { foreach ($x in $script:App.Incident.Record.Copy, $script:App.Incident.Record.Delete, $script:App.Incident.Record.Restore) { if ($x) { $x.NextDraw = [datetime]::MinValue } }; & $script:App.Tabs[0].Tick }
$script:Buttons = 'BtnCopy', 'BtnContinueCopy', 'BtnDelete', 'BtnStopDelete', 'BtnCheckDeleted', 'BtnContinueDelete', 'BtnVerify', 'BtnShowSimilar', 'BtnSwitch', 'BtnNewPlan', 'BtnBack', 'BtnNew'
$script:Look = {
    $b = @(foreach ($n in $script:Buttons) { if ($script:Tab[$n].Visibility -eq 'Visible') { "$($script:Tab[$n].Content)$(if ($script:Tab[$n].IsEnabled -eq $false) { ' (off)' })" } }) -join ','
    "$($script:Tab.LblState.Text)|$($script:Tab.StateBar.Tag)|$b"
}
$script:Sent = { @($script:Calls | Where-Object { $_ -like 'DeleteItem*' }).Count }
