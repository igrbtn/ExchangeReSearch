# Random histories of an incident on its page: deletions, checks, erasings, restores, restarts and killed programs,
# with answers that are lost and mailboxes that cannot be read. After each step the page, the list, the report,
# the file, both logs and the journal, counted here once more, have to say the same.
# The seeds of the normal run are those that have noticed most of the faults put in on purpose.
# Slow on Windows PowerShell 5.1: only five there, which together notice every fault the others were chosen for but one
# HISTORY_FROM: the first seed, HISTORY_COUNT: how many, HISTORY_OUT: a file for what was found
BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    $script:GuiRoot = Join-Path $script:RepoRoot 'gui'
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Rights', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report', 'AsyncRunner', 'AppState', 'Requests', 'Connection') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'XamlLoader', 'Dialogs', 'Tables', 'Problems', 'Shell', 'Search', 'Plan', 'Copy', 'Delete', 'Restore', 'Erase', 'Report', 'tabs/Incident', 'tabs/Mailbox') { . (Join-Path $script:GuiRoot "$n.ps1") }
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'WpfStandIns', 'PlanStandIns', 'DeletePageStandIns', 'ErasePageStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    $script:Path = { $script:App.Incident.Record.Folder.Path }
    # Ticks for these only
    $script:Only = { param([int[]]$No) foreach ($row in $script:App.Incident.Record.Choice.Table.Rows) { $row['Include'] = [int]$row['No'] -in $No }; & $script:App.Tabs[0].Tick }
    $script:Ready4 = {
        & $script:Window; & $script:Online
        Save-AppSettings @{ QuarantineMailbox = 'quar@x.test' }
        $script:Tab.TxtMessageId.Text = '<a@x.test>'
        & $script:Click 'BtnSearch'
        $two = & $script:Item 'I1'; $two.SearchKey = 'U0sy'; $four = & $script:Item 'i4'; $four.SearchKey = 'U0sy'
        & $script:Has 'a@x.test' @((& $script:Item 'i1'), $two)
        & $script:Has 'b@x.test' @((& $script:Item 'i2'), $four)
        & $script:Has 'c@x.test' @(& $script:Item 'i3')
        & $script:Bring 'Search' $null
        & $script:App.Tabs[0].Tick
        & $script:Click 'BtnPlan'; & $script:RunPlan
        & $script:NewCopyBox
        & $script:AddMail 'a@x.test' 'i1'; & $script:AddMail 'a@x.test' 'I1' @{ Key = 'U0sy' }; & $script:AddMail 'b@x.test' 'i2'; & $script:AddMail 'b@x.test' 'i4' @{ Key = 'U0sy' }; & $script:AddMail 'c@x.test' 'i3'
        & $script:WithWindow
        & $script:Click 'BtnCopy'
        & $script:Bring 'CopyCheck' ([PSCustomObject]@{ Ok = $true; Messages = 5; Mailboxes = 3; Bytes = 1; Rows = @() })
        & $script:Later
        & $script:DoCopy
        $script:Hook.Clear(); $script:Asked = @(); $script:Calls.Clear()
        $script:Key = @{}
        foreach ($i in ([System.IO.File]::ReadAllLines((& $script:PlanFile)) | Select-Object -Skip 1 | ConvertFrom-Json)) { if ($i.t -ceq 'item') { $script:Key[[int]$i.no] = "$($i.mailbox)|$($i.searchKey)" } }
    }
    $script:Vis = { param($B) $script:Tab[$B].Visibility -eq 'Visible' -and $script:Tab[$B].IsEnabled -ne $false }
    $script:Bad = { param([string]$What) $script:Faults.Add("seed $script:Seed step $($script:Trace.Count) [$($script:Trace -join ' > ')]: $What") }
    $script:R = $null
    $script:Pick = { param($Of) $Of = @($Of); $Of[$script:R.Next($Of.Count)] }
    $script:BoxHook = {
        # A hook for one mailbox
        param($Kinds)
        $kind = & $script:Pick $Kinds
        $script:HookOf = & $script:Pick 'a', 'b', 'c'; $script:HookWhat = $kind
        "$($script:HookOf):$kind"
    }
    $script:H = { param($Who) if ($script:HookWhat -and $Who -like "$($script:HookOf)*") { $script:HookWhat } }
    $script:Hang = { param([string[]]$Ops) foreach ($o in $Ops) { $script:Hook[$o] = $script:H } }
    $script:Subset = { param($All) $All = @($All); $n = 1 + $script:R.Next($All.Count); [int[]]@($All | Sort-Object { $script:R.Next() } | Select-Object -First $n) }
    $script:Again = {
        param([switch]$Killed)
        $mail = $script:Mail; $quar = $script:Quar; $places = $script:Places
        if (-not $Killed) { & $script:LetGo }
        & $script:Restart -Killed:$Killed
        & $script:Bring 'IncidentList' (Read-IncidentList -Root (Get-IncidentRoot) -All)
        & $script:Open
        & $script:Online; & $script:NewCopyBox; $script:Mail = $mail; $script:Quar = $quar; $script:Places = $places; & $script:WithWindow
        Show-Incident
    }
    $script:LastOf = { param([string]$Like) @($script:OpLog | Where-Object { $_ -like $Like })[-1] }
    $script:Compare = {
        $r = $script:App.Incident.Record
        if ($r.Erase) { $r.Erase.NextDraw = [datetime]::MinValue; $r.Erase.Drawn = '' }; Show-Incident
        $path = $r.Folder.Path
        $text = "$($script:Tab.LblState.Text)"; $level = "$($script:Tab.StateBar.Tag)"
        $story = Get-IncidentStory -Path $path
        if ($story.Damage) { & $script:Bad "DAMAGE $($story.Damage)"; return }
        $v = Get-StoryView -Story $story -Check
        if ("$($v.Text)|$($v.Level)" -cne "$text|$level") { & $script:Bad "PAGE<>LIST page [$text|$level] list [$($v.Text)|$($v.Level)]" }
        $rep = Get-IncidentReport -Path $path
        if ("$($rep.Text)|$($rep.Level)" -cne "$text|$level") { & $script:Bad "PAGE<>REPORT [$text|$level] [$($rep.Text)|$($rep.Level)]" }
        # The count once more, from the lines of the journal
        $lines = & $script:Journal
        $e = @{}; $chosen = @{}; $b = @{}; $bc = @{}; $turn = ''; $check = $false; $d = @{}
        foreach ($x in $lines) {
            $k = "$($x.type) $($x.action)".Trim()
            if ($k -eq 'CONFIRMED Delete') { $turn = 'D' }; if ($k -eq 'CONFIRMED Restore') { $turn = 'R'; foreach ($n in @($x.items) + @($x.found)) { if ($n) { $bc[[int]$n] = 1 } } }
            if ($k -eq 'CONFIRMED Erase') { $turn = 'E'; foreach ($n in @($x.items) + @($x.found)) { if ($n) { $chosen[[int]$n] = 1 } } }
            if ($k -eq 'INTENT Verify') { $check = $true } elseif ($x.type -in 'VERIFY', 'CONFIRMED' -or $k -eq 'RESULT Verify') { $check = $false }
            if ($k -in 'RESULT Erase', 'RESULT Restore', 'RESULT Delete', 'RESULT Check') { $to = if ($check) { $d } else { switch ($turn) { 'D' { $d } 'R' { $b } 'E' { $e } } }; foreach ($i in $x.items) { $to[[int]$i.no] = $i } }
        }
        $script:LastErase = $e
        if ($chosen.Count) {
            $cls = @{ sure = 0; notSaid = 0; notRead = 0; seen = 0; failed = 0; unknown = 0; purged = 0; back = 0; gone = 0; notStarted = 0 }
            $set = @{}
            foreach ($n in $chosen.Keys) {
                $o = $e[$n]; $z = $b[$n]
                $w = if (-not $o -or $o.outcome -eq 'NOT STARTED') { 'notStarted' } elseif ($o.outcome -eq 'FAILED') { 'failed' } elseif ($o.outcome -eq 'UNKNOWN') { 'unknown' } elseif ($o.outcome -eq 'OK') { switch ($o.code) { '' { 'sure' } $script:EraseNotSaid { 'notSaid' } $script:EraseNotRead { 'notRead' } $script:EraseSeen { 'seen' } default { "?$($o.code)" } } } else { switch ($o.code) { $script:ErasePurged { 'purged' } $script:EraseBack { 'back' } default { 'gone' } } }
                if ($w -in 'notStarted', 'failed' -and $z -and $z.outcome -in 'OK', 'UNKNOWN', 'MOVED OR GONE') { $w = 'restored' }
                $set[$n] = $w; $cls[$w]++
            }
            $num = @{}; foreach ($q in $rep.Numbers) { if ($q.Part -eq 'Erasing') { $num[$q.Name] = "$($q.Value)" } }
            foreach ($q in @('Erased for good', 'sure'), @('Gone without an answer of the server', 'notSaid'), @('Confirmed, not read again yet', 'notRead'), @('Confirmed, seen again', 'seen'), @('Not erased', 'failed'), @('Not known whether erased', 'unknown'), @('Purged by others before', 'purged'), @('Put back by others, not erased', 'back'), @('Not found anywhere', 'gone'), @('Not started', 'notStarted')) { if ([int]$num[$q[0]] -ne [int]$cls[$q[1]]) { & $script:Bad "REPORT NUMBER $($q[0]) $($num[$q[0]]) <> $($cls[$q[1]])" } }
            $now = Get-EraseNow
            foreach ($q in $cls.Keys) { if ($q -ne 'restored' -and [int]$now[$q] -ne $cls[$q]) { & $script:Bad "PAGE NUMBER $q $($now[$q]) <> $($cls[$q])" } }
            if ($r.Turn -ceq 'Erase' -and -not $r.Closed) {
                $grid = @{}; foreach ($y in $script:Tab.GridNumbers.Items) { $grid["$($y['Name'])"] = "$($y['Value'])" }
                foreach ($q in @('Erased', 'sure'), @('Not erased', 'failed'), @('Not known', 'unknown'), @('Erased, not read again', 'notRead')) { if ($null -ne $grid[$q[0]] -and [int]$grid[$q[0]] -ne $cls[$q[1]]) { & $script:Bad "GRID $($q[0]) $($grid[$q[0]]) <> $($cls[$q[1]])" } }
            }
            $want = "$($cls.sure) message$(if ($cls.sure -ne 1) { 's' }) erased for good"
            $ct = Get-CloseText -Open (Get-OpenNow)
            if ($cls.sure -and $ct -notlike "*$want*") { & $script:Bad "CLOSE [$ct] wants [$want]" }
            foreach ($q in @('notSaid', 'gone without an answer'), @('notRead', 'not read again'), @('seen', 'seen again'), @('failed', 'not erased'), @('unknown', 'erased is not known')) { if ($cls[$q[0]] -and $ct -notlike "*$($q[1])*") { & $script:Bad "CLOSE hides $($q[0]) [$ct]" } }
            $fo = @(Get-FormerText -Delete $r.Delete -Plan $r.Plan -Restore $r.Restore -Erase $r.Erase | Where-Object { $_ -like '*erased for good*' })[-1]
            $nots = 0; foreach ($q in $cls.Keys) { if ($q -notin 'sure', 'restored') { $nots += $cls[$q] } }
            $fw = "$($cls.sure) message$(if ($cls.sure -ne 1) { 's' }) $(if ($cls.sure -eq 1) { 'was' } else { 'were' }) erased for good$(if ($nots) { ", and of $nots chosen to be erased that is not proven" })"
            if ($fo -cne $fw) { & $script:Bad "FORMER [$fo] <> [$fw]" }
            # The CSV of the erasing
            $w = @{ PlanPath = $r.Plan.Path; Sha256 = $r.Plan.Sha256; Outcome = (Get-CopyOutcome -Control $r.Delete.Control); Copy = (Get-CopyOutcome -Control $r.Copy.Control); Erased = (Get-CopyOutcome -Control $r.Erase.Control); Chosen = $r.Erase.Control.Chosen.Clone(); State = (Get-EraseView).Text }
            if ($r.Restore) { $w.Restored = Get-CopyOutcome -Control $r.Restore.Control; $w.RestoreChosen = $r.Restore.Control.Chosen.Clone() }
            $csv = @(ConvertTo-EraseExport @w)
            $csure = @($csv | Where-Object { $_.Erased -ceq 'OK' })
            if ($csure.Count -ne $cls.sure) { & $script:Bad "CSV says OK for $($csure.Count), sure $($cls.sure): $(@($csure | ForEach-Object { "$($_.No):$($_.ErasedCode)" }) -join ',')" }
            foreach ($m in $rep.Messages) { if (($m.Erased -ceq 'erased for good') -ne ($set[[int]$m.No] -ceq 'sure')) { & $script:Bad "REPORT ROW $($m.No) [$($m.Erased)] <> $($set[[int]$m.No])" } }
            # What users see
            if ($script:Clean) { foreach ($n in $set.Keys) { if ($set[$n] -ceq 'sure') { foreach ($m in $script:Mail) { if ("$($m.Mailbox)|$($m.Key)" -ceq $script:Key[$n] -and $m.Folder -cin 'F1', 'R1') { & $script:Bad "TRUTH $n is sure and lies in $($m.Folder)" } } } } }
            $openE = $cls.failed + $cls.unknown + $cls.notRead + $cls.back + $cls.gone + $cls.seen + $cls.notStarted
            if ($openE -and $level -notin 'Warning', 'Error' -and -not $r.Closed) { & $script:Bad "CALM [$text|$level] open $openE" }
            if ($level -ceq 'Ok' -and ($cls.sure -ne $chosen.Count -or $b.Count)) { & $script:Bad "GREEN [$text]" }
            $held = Get-PageHeld
            $fresh = Get-HeldText -Held (Get-EraseHeld -Story (Get-PageStory) -Item $r.Plan.Items -Unread $r.Delete.Verify.Unread)
            if ("$(Get-HeldText -Held $held)" -cne "$fresh") { & $script:Bad "HELD on the page [$(Get-HeldText -Held $held)] is [$fresh]" }
            if ($fresh -and -not $r.Closed -and @($rep.Notes) -cnotcontains $fresh) { & $script:Bad "HELD not in the report [$fresh]" }
            if ($held.Count -and $level -notin 'Warning', 'Error' -and -not $r.Closed) { & $script:Bad "HELD and calm [$text|$level] $(Get-HeldText -Held $held)" }
            if ($held.Count -and -not $r.Closed) { foreach ($q in $held.Keys) { if ("$($script:Tab.LblDetail.Text) $($script:Tab.BtnErase.ToolTip)" -notlike "*$q*") { & $script:Bad "HELD $q not named on page turn $($r.Turn) [$text] tip [$($script:Tab.BtnErase.ToolTip)]" }; if ("$(@($rep.Notes) -join ' ') $(@($rep.Mailboxes | ForEach-Object { $_.Mailbox }) -join ' ')" -notlike "*$q*") { & $script:Bad "HELD $q not in the report [$text] $($held[$q].Text)" } } }
        }
        foreach ($q in @('BtnErase', 'Check unknown first', @('BtnCheckErased', 'BtnCheckDeleted', 'BtnCheckRestored')), @('BtnErase', 'Check again first', @('BtnVerify')), @('BtnRestore', 'Check unknown first', @('BtnCheckErased', 'BtnCheckDeleted', 'BtnCheckRestored')), @('BtnCloseIncident', 'Check unknown', @('BtnCheckErased', 'BtnCheckDeleted', 'BtnCheckRestored'))) {
            if ("$($script:Tab[$q[0]].ToolTip)" -like "*$($q[1])*" -and -not @($q[2] | Where-Object { & $script:Vis $_ }).Count) { & $script:Bad "ADVICE of $($q[0]) [$($script:Tab[$q[0]].ToolTip)] and no such button [$(& $script:Look)]" }
        }
        # What is folded is one of these and nothing else: written down here, not taken from the page
        if ($script:Tab.LblBrief.Visibility -eq 'Visible') {
            $seen = @("$($script:Tab.LblBrief.Text)" -split "`n|\.  " | ForEach-Object { $_.TrimEnd('.') })
            foreach ($l in "$($script:Tab.LblDetail.Text)" -split "`n") {
                if ($l.TrimEnd('.') -cin $seen -or $l.StartsWith('Search begun at ') -or $l.StartsWith('The copies are in ') -or $l.StartsWith('To bring messages back press Restore. The copies are in ')) { continue }
                if ($l.StartsWith('Erased messages cannot be restored. Their copies are in ') -or $l -ceq 'This plan deletes nothing any more. To delete again press New search') { continue }
                if ($l -cmatch '^\d+ cop(y|ies) of an invitation or an answer to one: Exchange has added a known header, all the rest is the same\z' -or $l -cmatch '^Of \d+ messages? the reading found nothing in any part of Recoverable Items either\z') { continue }
                & $script:Bad "HIDDEN $l"
            }
        }
        if ("$($script:Tab.LblDetail.Text)" -like '*press Check unknown*' -and -not @('BtnCheckErased', 'BtnCheckDeleted', 'BtnCheckRestored' | Where-Object { & $script:Vis $_ }).Count) { & $script:Bad "ADVICE detail, no button [$(& $script:Look)]" }
        # What is not known of the other step can still be found out from the page of this one
        if (-not $r.Closed -and -not $r.Fault.Plan -and -not $r.Choice -and $r.Turn -cin 'Restore', 'Erase') {
            foreach ($q in @('BtnCheckErased', $e), @('BtnCheckRestored', $b)) {
                $odd = @($q[1].Values | Where-Object { $_.outcome -ceq 'UNKNOWN' -or ($_.outcome -ceq 'OK' -and $_.code -ceq 'NotRead') }).Count
                if ([bool]$odd -ne [bool](& $script:Vis $q[0])) { & $script:Bad "BUTTON $($q[0]) with $odd not known, turn $($r.Turn) [$(& $script:Look)]" }
            }
        }
        # Stuck: not finished in words, nothing to press, and it cannot be closed
        if (-not $r.Closed -and $level -in 'Warning', 'Error') {
            $can = @('BtnCheckErased', 'BtnCheckDeleted', 'BtnCheckRestored', 'BtnVerify', 'BtnContinueErase', 'BtnContinueDelete', 'BtnContinueRestore', 'BtnErase', 'BtnRestore', 'BtnCloseIncident' | Where-Object { if ($_ -in 'BtnErase', 'BtnRestore', 'BtnCloseIncident') { $script:Tab[$_].IsEnabled } else { & $script:Vis $_ } })
            if (-not $can.Count) { & $script:Bad "STUCK [$text]" }
        }
    }
    $script:Step = {
        $r = $script:App.Incident.Record
        $can = New-Object System.Collections.ArrayList
        if (& $script:Vis 'BtnCheckDeleted') { $null = $can.AddRange(@('checkdeleted', 'checkdeleted')) }
        if (& $script:Vis 'BtnCheckErased') { $null = $can.AddRange(@('checkerased', 'checkerased')) }
        if (& $script:Vis 'BtnCheckRestored') { $null = $can.AddRange(@('checkrestored', 'checkrestored')) }
        if (& $script:Vis 'BtnVerify') { $null = $can.AddRange(@('verify', 'verify')) }
        if ($script:Tab.BtnErase.IsEnabled) { $null = $can.AddRange(@('erase', 'erase', 'erase')) }
        if ($script:Tab.BtnRestore.IsEnabled) { $null = $can.AddRange(@('restore')) }
        $null = $can.AddRange(@('restart', 'mess'))
        $op = & $script:Pick $can
        $script:Hook.Clear(); $script:HookWhat = ''
        $h = ''
        $read = 'FindFolder', 'FindItem', 'GetItem'
        $quiet = { if ($script:R.Next(3) -eq 0) { $script:HookOf = & $script:Pick 'a', 'b', 'c'; $script:HookWhat = 'ErrorMailboxStoreUnavailable'; & $script:Hang $read; "$($script:HookOf):unread" } }
        $kill = $script:R.Next(8) -eq 0
        switch ($op) {
            'checkdeleted' { $h = & $quiet; $script:Trace.Add("$op $h"); & $script:Click 'BtnCheckDeleted'; & $script:DoDelete; if ($script:App.Incident.Record.Delete.Phase -eq 'Running') { $script:Hook.Clear(); & $script:DoVerify } }
            'checkerased' { $h = & $quiet; $script:Trace.Add("$op $h"); & $script:Click 'BtnCheckErased'; & $script:DoErase }
            'checkrestored' { $h = & $quiet; $script:Trace.Add("$op $h"); & $script:Click 'BtnCheckRestored'; & $script:DoRestore }
            'verify' {
                $h = & $quiet; $script:Trace.Add("$op $h$(if ($kill) { ' killed' })"); & $script:Click 'BtnVerify'
                if ($kill) { $script:Hook.Clear(); & $script:Again -Killed } else { & $script:DoVerify }
            }
            { $_ -in 'erase', 'restore' } {
                try { & $script:Choose $(if ($op -eq 'erase') { 'BtnErase' } else { 'BtnRestore' }) } catch { if ($script:Tab.LblHint.Text -like '*Press Check unknown first' -or $script:Tab.LblSearchHint.Text -like '*Press Check unknown first') { break }; & $script:Bad "CHOOSE $op $_ hint [$($script:Tab.LblSearchHint.Text)$($script:Tab.LblHint.Text)] running $($script:App.Incident.Record.Delete.Phase)"; break }
                if (-not $script:App.Incident.Record.Choice) { if ((& $script:Look) -like '*Check unknown*') { break } & $script:Bad "NO CHOICE for $op [$($script:Tab.LblHint.Text)] tip [$($script:Tab.BtnErase.ToolTip)] [$(& $script:Look)]"; break }
                $rows = @($script:App.Incident.Record.Choice.Table.Rows | ForEach-Object { [int]$_['No'] })
                if ($op -eq 'erase') { foreach ($n in $rows) { $q = $script:LastErase[$n]; if ($q -and $q.outcome -eq 'OK') { & $script:Bad "ERASE offers $n again" } } }
                if ($op -eq 'restore') { foreach ($n in $rows) { $q = $script:LastErase[$n]; if ($q -and $q.outcome -in 'OK', 'UNKNOWN', 'MOVED OR GONE') { & $script:Bad "RESTORE offers erased $n $($q.outcome)" } } }
                $no = & $script:Subset $rows
                & $script:Only $no
                if ($op -eq 'erase') { & $script:Agree } else { & $script:AgreeBack }
                $kind = & $script:Pick '', '', '', 'lost', 'silent', 'ErrorAccessDenied', 'odd:ErrorAccessDenied', 'few', 'fault:ErrorServerBusy', 'unreadafter', 'odd:ErrorInternalServerError', 'seen'
                $script:HookOf = & $script:Pick 'a', 'b', 'c'
                $on = if ($op -eq 'erase') { 'DeleteItem' } else { 'MoveItem' }
                if ($kind -eq 'unreadafter') { $script:Hook[$on] = { param($Who) if ($Who -like "$($script:HookOf)*") { $script:HookWhat = 'ErrorMailboxStoreUnavailable'; foreach ($o in 'FindFolder', 'FindItem', 'GetItem') { $script:Hook[$o] = $script:H } }; '' } }
                elseif ($kind -eq 'seen') {
                    # The same message comes again while it is erased or moved. One of the answers is no fault
                    $script:Clean = $false
                    $script:Hook[$on] = { param($Who) if ($Who -like "$($script:HookOf)*") { $null = & $script:AddMail "$($script:HookOf)@x.test" "$(@{ a = 'i1'; b = 'i2'; c = 'i3' }[$script:HookOf])-$($script:Trace.Count)" }; '' }
                }
                elseif ($kind) { $script:HookWhat = $kind; & $script:Hang @($on) }
                $script:Trace.Add("$op $($no -join '+') $($script:HookOf):$kind$(if ($kill) { ' killed' })")
                if ($script:Asked[-1].Yes -eq '') { $script:Trace.Add('refused'); $script:Hook.Clear(); if ($script:App.Incident.Record.Choice) { & $script:Click 'BtnRestoreCancel' }; break }
                $was = @($script:OpLog).Count
                if ($kill) { $script:Hook.Clear(); & $script:Again -Killed; break }
                if ($op -eq 'erase') { & $script:DoErase } else { & $script:DoRestore }
            }
            'restart' {
                $was = & $script:Look
                $script:Trace.Add($op); & $script:Again
                $now = & $script:Look
                if (($was -replace 'Show (messages|mailboxes)') -cne ($now -replace 'Show (messages|mailboxes)')) { & $script:Bad "RESTART was [$was] now [$now]" }
            }
            'mess' {
                $script:Clean = $false
                $m = @($script:Mail | Where-Object { $_.Folder -cin 'F1', 'R1' })
                if ($m.Count) {
                    $x = & $script:Pick $m
                    if ($x.Folder -ceq 'F1') { $x.Folder = 'R1'; $x.Id = "$($x.Id)-u"; $script:Trace.Add("owner deletes $($x.Id)") }
                    elseif ($script:R.Next(2)) { $x.Folder = 'F1'; $x.Id = "$($x.Id)-u"; $script:Trace.Add("owner puts back $($x.Id)") }
                    else { $null = $script:Mail.Remove($x); $script:Trace.Add("owner purges $($x.Id)") }
                }
            }
        }
        $script:Hook.Clear(); $script:HookWhat = ''
        if ($op -in 'erase', 'checkerased' -and -not $kill -and "$($script:Trace[-1])" -ne 'refused') {
            $c = Get-EraseNow; $l = & $script:LastOf '*rase*|INC-*|*erased * of *'
            $w = "erased $($c.sure) of $($c.total), gone without an answer of the server $($c.notSaid), not read again $($c.notRead), seen again $($c.seen);"
            if ($l -notlike "*$w*") { & $script:Bad "OPLOG [$l] wants [$w]" }
            $ev = @($script:Events | Where-Object { $_ -like 'ERASED*' })[-1]
            if ($op -eq 'erase' -and $ev -and $ev -notlike "*Erased for good $($c.sure) of $($c.total),*") { & $script:Bad "EVENT [$ev] wants $($c.sure) of $($c.total)" }
        }
    }
}
AfterAll { Set-AsyncUi; Set-AsyncExchangeModule -Path $null }

Describe 'Random histories' {
    It 'the page, the list, the report, the file and the logs say the same after each step' {
        $seeds = if ($env:HISTORY_FROM) { $n = [int]$env:HISTORY_COUNT; [int]$env:HISTORY_FROM..([int]$env:HISTORY_FROM + $n - 1) } elseif ($PSVersionTable.PSVersion.Major -lt 6) { 10, 26, 79, 97, 231 } else { 1, 7, 10, 26, 58, 72, 79, 97, 141, 143, 147, 231, 388 }
        $steps = 0
        $script:Faults = New-Object 'System.Collections.Generic.List[string]'
        foreach ($s in $seeds) {
            $script:Seed = $s; $script:R = New-Object System.Random $s
            $script:Trace = New-Object 'System.Collections.Generic.List[string]'; $script:LastErase = @{}; $script:Clean = $true
            try {
                & $script:Ready4
                & $script:Ask 'BtnDelete' (& $script:Answer 5 3)
                $k = & $script:Pick '', '', '', 'lost', 'ErrorAccessDenied', 'odd:ErrorAccessDenied'
                $script:HookOf = & $script:Pick 'a', 'b', 'c'; $script:HookWhat = $k
                if ($k) { & $script:Hang 'DeleteItem' }
                & $script:DoDelete
                $script:Hook.Clear(); $script:HookWhat = ''
                $script:Trace.Add("delete $($script:HookOf):$k")
                $j = & $script:Job 'Check again'
                if ($j -and $script:App.Incident.Record.Delete.Phase -eq 'Running') { & $script:DoVerify }
                & $script:Compare
                foreach ($x in 1..(3 + $script:R.Next(8))) { & $script:Step; & $script:Compare; $steps++ }
                if ($script:Tab.BtnCloseIncident.IsEnabled) {
                    $script:Trace.Add('close'); $t = Get-CloseBar
                    if (-not $t) { Complete-IncidentClose -Reason 'enough of it'; & $script:Compare }
                }
            } catch { & $script:Bad "THROW $_ $($_.ScriptStackTrace -replace "`n", ' < ' -replace '(?s)Pester.psm1.*')" }
            try { & $script:LetGo } catch { }
        }
        if ($env:HISTORY_OUT) { [System.IO.File]::WriteAllLines($env:HISTORY_OUT, [string[]](@("steps $steps faults $($script:Faults.Count)") + $script:Faults.ToArray())) }
        $steps | Should -BeGreaterThan $seeds.Count
        $script:Faults -join "`n" | Should -BeNullOrEmpty
    }
}
