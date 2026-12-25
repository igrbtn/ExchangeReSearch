# Stand-ins for a deletion: an incident whose messages are copied already, and a run as the window
# starts it. Dot-source it in BeforeAll after EwsStandIns.ps1 and CopyStandIns.ps1, and mock
# Send-EwsBytes with $script:AnswerCopy.

$script:Https = { New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx' }
# Of: mailbox, id, what differs. More: what else lies in the mailboxes and is not in the plan. The
# copies are made by the code of the program. NoCopy: ids whose copy fails
$script:NewDeleteCase = {
    param([array]$Of = @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3')), [array]$More = @(), [array]$NoCopy = @(), [string[]]$Skip = @())
    $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
    Save-AppSettings -Settings @{ QuarantineMailbox = 'quar@x.test' }
    $script:EwsOwnFolders.Clear(); $script:EwsMayDelete.Clear()
    & $script:NewCopyBox
    $n = 0
    $boxes = [ordered]@{}
    $items = @(foreach ($o in $Of) {
        & $script:AddMail $o[0] $o[1] $(if ($o[2]) { $o[2] } else { @{} })
        $m = $script:Mail[-1]
        $boxes[$m.Mailbox] = 1 + [int]$boxes[$m.Mailbox]
        ConvertTo-Json -Compress ([ordered]@{ t = 'item'; no = ++$n; mailbox = $m.Mailbox; itemId = $m.Id; changeKey = $m.Change; folderId = $m.Folder; folder = "\$($script:Places[$m.Folder].Name)"; archive = $m.Folder -like 'A*'; type = $(if ($m.Meet) { 'Meeting' } else { 'Message' }); meetingKey = "$($m.Meet)"; messageId = $m.Mid; cut = $false; searchKey = $m.Key; class = $m.Class; size = $(if ($m.Size) { $m.Size } else { 100 }) })
    })
    foreach ($o in $More) { & $script:AddMail $o[0] $o[1] $(if ($o[2]) { $o[2] } else { @{} }) }
    $lines = @(foreach ($b in $boxes.Keys) { ConvertTo-Json -Compress ([ordered]@{ t = 'mailbox'; address = $b; guid = "g-$b"; type = 'UserMailbox'; hold = $(if ($b -like 'a*') { 'yes' } else { 'no' }); archive = $(if ($b -like 'b*') { 'yes' } else { 'no' }); state = 'read'; read = $true; messages = $boxes[$b] }) }) + $items + @($Skip | Where-Object { $_ })
    $i = New-Incident -With @{ operator = 'op' }
    $null = Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search'; search = 1; again = $false; before = 0; total = 3; server = 'EX1'; scopeSha256 = 's'; condition = @{ messageId = 'a@x.test' }; text = 'MessageId a@x.test' }
    $done = Add-IncidentEntry -Incident $i -Type RESULT -With @{ of = 2; action = 'Search'; result = 'OK'; file = 'search-001.jsonl'; counts = @{} }
    $path = Get-IncidentFilePath -Path $i.Path -Kind 'plan' -Number 1
    $counts = @{ messages = $n; mailboxes = $boxes.Count }
    $fact = [ordered]@{ incident = $i.Number; plan = 1; quarantine = 'quar@x.test'; counts = $counts; forDeletion = 1; condition = @{ messageId = 'a@x.test' }; text = 'MessageId a@x.test'; made = (Format-UtcTime ([datetime]::UtcNow)); searched = (Format-UtcTime ([datetime]::UtcNow.AddMinutes(-3))); uptime = (Get-UptimeSec) }
    $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact $fact -Line $lines
    $null = Add-IncidentEntry -Incident $i -Type PLAN -With @{ plan = 1; file = 'plan-001.jsonl'; sha256 = $sha; searchResult = $done; counts = $counts; quarantine = 'quar@x.test' }
    $script:Case = @{ Incident = $i; Path = $path; Sha = $sha; Total = $n; Run = 1; Copies = $null; Control = $null; Lines = $lines }
    $null = Add-IncidentEntry -Incident $i -Type CONFIRMED -With @{ plan = 1; run = 1; quarantine = 'quar@x.test' }
    $copy = New-CopyControl -Total $n
    $script:Bad = $NoCopy
    if ($NoCopy) { $script:Hook.ExportItems = { param($Who, $Ask) if (@(Get-EwsNode $Ask '//t:ItemId')[0].GetAttribute('Id') -cin $script:Bad) { 'ErrorAccessDenied' } } }
    Invoke-PlanCopy -Connection (& $script:Https) -Control $copy -With @{ Incident = $i; Plan = 1; Number = 1; PlanPath = $path; Sha256 = $sha; Quarantine = 'quar@x.test' }
    $script:Hook.Clear()
    $script:Case.Copies = $copy.Outcome
    $script:Calls.Clear()
}
# Confirmed first, as the window does it. Messages: the number that was typed
$script:Delete = {
    param([switch]$Check, [int]$Messages = -1, [hashtable]$With = @{})
    $c = $script:Case
    $c.Run++
    $c.Control = New-DeleteControl -Messages $c.Total -Copy $c.Copies -Outcome $(if ($c.Control) { $c.Control.Outcome.Clone() } else { @{} })
    if ($Messages -lt 0) { $Messages = @(1..$c.Total | Where-Object { $c.Copies[$_].outcome -ceq 'OK' -and "$($c.Control.Outcome[$_].outcome)" -cin '', 'FAILED', 'NOT STARTED' }).Count }
    $null = Add-IncidentEntry -Incident $c.Incident -Type CONFIRMED -With @{ action = 'Delete'; plan = 1; run = $c.Run; check = [bool]$Check; messages = $Messages; quarantine = 'quar@x.test' }
    $all = @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test'; Copies = $c.Copies; Messages = $Messages }
    foreach ($k in $With.Keys) { $all[$k] = $With[$k] }
    Invoke-PlanDeletion -Connection (& $script:Https) -Control $c.Control -Check:$Check -With $all
}
# The program died and starts again: what the journal knows, here by its bytes of that moment
$script:Reopen = {
    param([byte[]]$Journal)
    $c = $script:Case
    Close-Incident -Incident $c.Incident
    if ($Journal) { [System.IO.File]::WriteAllBytes((Join-Path $c.Incident.Path 'journal.jsonl'), $Journal) }
    $script:EwsOwnFolders.Clear(); $script:EwsMayDelete.Clear()
    $story = Get-IncidentStory -Path $c.Incident.Path
    $c.Incident = New-IncidentHandle -Path $c.Incident.Path -Lock (Lock-Incident -Path $c.Incident.Path) -Next $story.Next -Damage $story.Damage
    $c.Copies = $story.Copy.Outcome
    $c.Control = New-DeleteControl -Messages $c.Total -Copy $c.Copies -Outcome $story.Delete.Outcome
    $c.Run = $story.Copy.Run
    $story
}
$script:Fate = { (@(foreach ($n in 1..$script:Case.Total) { $o = $script:Case.Control.Outcome[$n]; if ($o) { "$($o.outcome)$(if ($o.code) { ":$($o.code)" })" } else { '-' } }) -join ' ') }
$script:Why = { param([int]$No = 1) $script:Case.Control.Outcome[$No].reason }
# Where every message lies: mailbox:id@folder
$script:Lies = { (@($script:Mail | ForEach-Object { "$($_.Mailbox -replace '@.*'):$($_.Id)@$($_.Folder)" }) -join ' ') }
$script:Entries = { $f = [System.IO.File]::Open((Join-Path $script:Case.Incident.Path 'journal.jsonl'), 'Open', 'Read', 'ReadWrite'); $r = New-Object System.IO.StreamReader $f; try { @($r.ReadToEnd() -split "`n" | Where-Object { $_ } | ConvertFrom-Json) } finally { $r.Dispose() } }
$script:Said = {
    (@(foreach ($e in & $script:Entries) {
        if ([int]$e.run -lt 2) { continue }
        $items = @($e.items | Where-Object { $_ } | ForEach-Object { if ($_.no) { "$($_.no)=$($_.outcome)" } else { $_ } }) -join '/'
        "$($e.type) $($e.action) $items".Trim()
    }) -join ', ')
}
$script:Requests = { @($script:Calls | Where-Object { $_ -like 'DeleteItem*' }).Count }
