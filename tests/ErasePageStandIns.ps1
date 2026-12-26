# Stand-ins for the step Erase for good of the page of an incident. Dot-source it in BeforeAll after
# DeletePageStandIns.ps1.

# Three messages in a (on hold) and b, deleted and checked. Hook: how the server answers the deletion
$script:Gone3 = {
    param([scriptblock]$Hook, [switch]$NoCheck)
    & $script:Ready -Apart
    & $script:Ask
    if ($Hook) { $script:Hook.DeleteItem = $Hook }
    & $script:DoDelete
    $script:Hook.Clear()
    if ($NoCheck) { if (& $script:Job 'Check again') { Stop-VerifyNow -Reason 'x' } } else { & $script:DoVerify }
    $script:Asked = @(); $script:Calls.Clear(); $script:Deleted.Clear(); $script:Order = @()
}
# The list with the ticks: its job, here
$script:Choose = {
    param([string]$Button = 'BtnErase', [int[]]$Not = @())
    & $script:Click $Button
    $kind = if ($Button -like '*Erase*') { 'Erase' } else { 'Restore' }
    $j = & $script:LastJob "${kind}Choice"
    $with = $j.Request.Parameters.With
    $rows = @(& "Get-${kind}Choice" @with)
    & $j.OnComplete ([PSCustomObject]@{ Total = $rows.Count; Table = (ConvertTo-DataTable $rows) }) $j.State
    foreach ($row in $script:App.Incident.Record.Choice.Table.Rows) { if ([int]$row['No'] -in $Not) { $row['Include'] = $false } }
    & $script:App.Tabs[0].Tick
}
$script:Do = {
    param([string]$Name, [string]$Function)
    $j = & $script:Job $Name
    $with = $j.Request.Parameters
    if ($Function -in 'Invoke-PlanVerify', 'Test-Restore', 'Test-Erase') { $with = $with.With.Clone() }
    if ($Function -eq 'Invoke-PlanVerify') { $with.AtOnce = 1 }
    try { $a = & $Function @with } catch { & $j.OnError "$_" $j.State; return }
    & $j.OnComplete $(if ($Function -like 'Test-*') { $a }) $j.State
}
# From the ticks to the answer of the operator. The check before it is the real one
$script:Agree = { & $script:Click 'BtnEraseChosen'; & $script:Do 'Look at the plan,' 'Test-Erase'; & $script:Later }
$script:DoErase = { & $script:Do 'Erase|Check erased' 'Invoke-PlanErase' }
$script:AgreeBack = { & $script:Click 'BtnRestoreChosen'; & $script:Do 'Look at the plan' 'Test-Restore'; & $script:Later }
$script:DoRestore = { & $script:Do 'Restore|Check restored' 'Invoke-PlanRestore' }
$script:Buttons = 'BtnDelete', 'BtnCheckDeleted', 'BtnContinueDelete', 'BtnVerify', 'BtnStopErase', 'BtnCheckErased', 'BtnContinueErase', 'BtnEraseChosen', 'BtnCheckRestored', 'BtnContinueRestore', 'BtnRestoreChosen', 'BtnTickAll', 'BtnRestoreCancel', 'BtnSwitch', 'BtnBack', 'BtnNew'
# How often the server was asked to erase
$script:Wipes = { @($script:Calls | Where-Object { $_ -like 'DeleteItem*' }).Count }
$script:Ends = { "$($script:Tab.BtnRestore.IsEnabled) $($script:Tab.BtnErase.IsEnabled) $($script:Tab.BtnReport.IsEnabled) $($script:Tab.BtnCloseIncident.IsEnabled)" }
# All of them erased
$script:Wiped = { & $script:Gone3; & $script:Choose; & $script:Agree; & $script:DoErase }
