# Stand-ins for the page of an incident: its window, a search with its outcome, the job of a plan,
# and the next start of the program. Dot-source it in BeforeAll after WpfStandIns.ps1.

# A window: with the folder of an earlier one it is the next start of the program
$script:Window = {
    param([string]$Data, [string]$Tab = 'Incident')
    if (-not $Data) { & $script:LetGo }
    & $script:Reset
    $script:AppDataPath = if ($Data) { $Data } else { Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8)) }
    $root = [PSCustomObject]@{}
    $root | Add-Member ScriptMethod FindResource { param($k) $k }
    Mock Import-Xaml { $root }
    Mock Get-XamlElement { & $script:XamlUi $Tab }
    Mock Add-CellTip {}
    Mock Set-GridTable $script:FillGrid
    Mock Add-ShellTab $script:AddTab
    Mock Stop-AsyncJob { $true }
    Mock Send-EwsBytes { throw 'a server was asked' }
    & "Initialize-${Tab}Tab" -XamlRoot 'x'
    $script:Tab = $script:App.Ui[$Tab]
}
$script:Online = {
    param([string]$Server = 'EX1')
    Set-AppConnected -Server $Server
    $script:AppState.Servers = @($Server); $script:AppState.ServersError = ''
    $script:App.Ews = @{ Answer = [PSCustomObject]@{ Ok = $true; Address = 'https://mail.x.test/EWS/Exchange.asmx'; Text = '' }; Job = $null }
    Update-MailboxList
    $map = @{}
    $rows = @(foreach ($a in 'a@x.test', 'b@x.test', 'c@x.test') { $map[$a] = $a; [PSCustomObject]@{ Address = $a; HasArchive = $false; Fact = [PSCustomObject]@{ Guid = "g-$a"; Type = 'UserMailbox'; Hold = $(if ($a -like 'a*') { 'yes' } else { 'no' }); HoldKind = $(if ($a -like 'a*') { 'litigation hold' } else { '' }); Archive = 'no'; Dn = "CN=$a"; Why = ''; Alias = @($a) } } })
    & $script:Bring 'MailboxList' ([PSCustomObject]@{ Rows = $rows; Map = $map; Warnings = @() })
}
$script:Item = { param([string]$Id = 'i1', [bool]$Exact = $true) [PSCustomObject]@{ Mailbox = ''; ItemId = $Id; FolderId = 'F1'; FolderPath = '\Inbox'; Type = 'Message'; Exact = $Exact; Cut = $false; InArchive = $false; InRecoverable = $false; Received = $null; SenderName = ''; SenderAddress = 's@x.test'; Subject = 'Pay'; Size = 1; HasAttachment = $false; MessageId = '<a@x.test>'; ItemClass = 'IPM.Note'; MeetingKey = ''; SearchKey = 'U0s=' } }
$script:Has = {
    param([string]$Address, [array]$Found = @(), [string]$Bad, [array]$NotExact = @())
    $s = $script:App.Search.Incident
    foreach ($i in @($Found) + @($NotExact)) { if ($i) { $i.Mailbox = $Address } }
    $r = New-MailboxResult -Address $Address; $r.Found = $Found; $r.NotExact = $NotExact
    if ($Bad) { $r.Kind = 'Refused'; $r.Reason = $Bad } else { $r.State = 'Checked'; $r.Kind = ''; $r.Reason = '' }
    Save-MailboxResult -Control $s.Control -Progress $s.Progress -Key $Address -Result $r
}
# Two messages in a, one in b, c refuses
$script:Searched = {
    param([switch]$Stop)
    & $script:Window; & $script:Online
    $script:Tab.TxtMessageId.Text = '<a@x.test>'
    & $script:Click 'BtnSearch'
    & $script:Has 'a@x.test' @((& $script:Item 'i1'), (& $script:Item 'I1'))
    & $script:Has 'b@x.test' @(& $script:Item 'i2') -NotExact @(& $script:Item 'i9' $false)
    if ($Stop) { & $script:Click 'BtnStop' } else { & $script:Has 'c@x.test' -Bad 'access is denied'; & $script:Bring 'Search' $null; & $script:App.Tabs[0].Tick }
}
# The job of Make plan, here
$script:RunPlan = {
    Mock Read-PlanMailbox { $h = [System.Collections.Hashtable]::new([StringComparer]::OrdinalIgnoreCase); foreach ($m in $Mailbox) { $h[$m.Address] = $m.Fact }; $h }
    $j = & $script:LastJob 'Plan'
    $with = $j.Request.Parameters.With
    try { $p = New-DeletionPlan @with } catch { & $j.OnError "$_" $j.State; return }
    & $j.OnComplete $p $j.State
}
$script:Planned = { & $script:Searched; & $script:Click 'BtnPlan'; & $script:RunPlan }
$script:State = { $bar = "$($script:Tab.LblState.Text -replace '\d\d:\d\d', 'T')|$($script:Tab.StateBar.Tag)"; "$bar|$(@(foreach ($b in 'BtnStop', 'BtnContinue', 'BtnPlan', 'BtnShowPlan', 'BtnNewPlan', 'BtnSearchAgain', 'BtnBack', 'BtnNew') { if ($script:Tab[$b].Visibility -eq 'Visible') { $script:Tab[$b].Content } }) -join ',')" }
$script:Areas = { @(foreach ($a in 'AreaSearch', 'AreaPlan', 'AreaUnfinished') { if ($script:Tab[$a].Visibility -eq 'Visible') { $a } }) -join ',' }
$script:Journal = { $f = $script:App.Incident.Record.Folder; @([System.IO.File]::ReadAllText((Join-Path $f.Path 'journal.jsonl')) -split "`n" | Where-Object { $_ } | ConvertFrom-Json) }
$script:Kinds = { (@(& $script:Journal | ForEach-Object { "$($_.type)$(if ($_.action) { " $($_.action)" })$(if ($_.result) { " $($_.result)" })" }) -join ', ') }
# The window closes, or dies, and the program starts again in the same folder
$script:Restart = {
    param([switch]$Killed)
    $data = $script:AppDataPath
    if ($Killed) { $script:App.Incident.Record.Folder.Lock.Dispose() } else { & $script:App.Tabs[0].Closing }
    & $script:Window $data
    & $script:ReadList
}
$script:ReadList = { & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot)) }
$script:Open = {
    $script:Tab.GridUnfinished.SelectedItem = $script:Tab.GridUnfinished.Items[0]
    & $script:Click 'BtnOpen'
    $j = & $script:LastJob 'IncidentOpen'
    $with = $j.Request.Parameters; try { $a = Read-Incident @with } catch { & $j.OnError "$_" $j.State; return }
    & $j.OnComplete $a $j.State
}
$script:LetGo = { foreach ($f in $script:App.Incident.Record.Folder, $script:App.Incident.Opening) { if ($f) { Close-Incident -Incident $f } } }
$script:PlanFile = { $script:App.Incident.Record.Plan.Path }
