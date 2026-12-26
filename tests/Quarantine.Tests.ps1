# The copies in the quarantine: what is looked at before, what proves a copy, what is written
# before what, and that neither a lost answer nor a dead program makes a second copy or leaves one out

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    . (Join-Path $PSScriptRoot 'EwsStandIns.ps1')
    . (Join-Path $PSScriptRoot 'CopyStandIns.ps1')

    # An incident with a plan of these messages: mailbox, id, what differs. Its messages are in the mailboxes
    $script:NewCase = {
        param([array]$Of = @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3')))
        $script:AppDataPath = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        Save-AppSettings -Settings @{ QuarantineMailbox = 'quar@x.test' }
        $script:EwsOwnFolders.Clear()
        & $script:NewCopyBox
        $n = 0
        $lines = @(foreach ($o in $Of) {
            & $script:AddMail $o[0] $o[1] $(if ($o[2]) { $o[2] } else { @{} })
            $m = $script:Mail[-1]
            ConvertTo-Json -Compress ([ordered]@{ t = 'item'; no = ++$n; mailbox = $m.Mailbox; itemId = $m.Id; changeKey = $m.Change; folderId = $m.Folder; folder = '\Inbox'; archive = $false; messageId = $m.Mid; cut = $false; searchKey = $m.Key; class = $m.Class; size = 100 })
        })
        $i = New-Incident -With @{ operator = 'op' }
        $null = Add-IncidentEntry -Incident $i -Type INTENT -With @{ action = 'Search'; search = 1; again = $false; before = 0; total = 3; server = 'EX1'; scopeSha256 = 's'; condition = @{ messageId = 'a@x.test' }; text = 'MessageId a@x.test' }
        $done = Add-IncidentEntry -Incident $i -Type RESULT -With @{ of = 2; action = 'Search'; result = 'OK'; file = 'search-001.jsonl'; counts = @{} }
        $path = Get-IncidentFilePath -Path $i.Path -Kind 'plan' -Number 1
        $counts = @{ messages = $n; mailboxes = $n }
        $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact ([ordered]@{ incident = $i.Number; plan = 1; quarantine = 'quar@x.test'; counts = $counts }) -Line $lines
        $null = Add-IncidentEntry -Incident $i -Type PLAN -With @{ plan = 1; file = 'plan-001.jsonl'; sha256 = $sha; searchResult = $done; counts = $counts; quarantine = 'quar@x.test' }
        $script:Case = @{ Incident = $i; Path = $path; Sha = $sha; Total = $n; Run = 0; Control = $null; Lines = $lines }
    }
    $script:Mark = "X-MS-Exchange-MessageSentRepresentingType: 1`r`n"
    # A run as the window starts it: confirmed first
    $script:Run = {
        param([hashtable]$Outcome, [switch]$Check, [switch]$Stopped)
        $c = $script:Case
        $c.Run++
        $null = Add-IncidentEntry -Incident $c.Incident -Type CONFIRMED -With @{ plan = 1; run = $c.Run; quarantine = 'quar@x.test' }
        if (-not $Outcome) { $Outcome = if ($c.Control) { $c.Control.Outcome } else { @{} } }
        $c.Control = New-CopyControl -Total $c.Total -Outcome $Outcome
        $c.Control.Stop = [bool]$Stopped
        Invoke-PlanCopy -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Control $c.Control -Check:$Check -With @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test' }
    }
    # The program died and starts again: what the journal knows, here by its bytes of that moment
    $script:Restart = {
        param([byte[]]$Journal)
        $c = $script:Case
        Close-Incident -Incident $c.Incident
        if ($Journal) {
            [System.IO.File]::WriteAllBytes((Join-Path $c.Incident.Path 'journal.jsonl'), $Journal)
            foreach ($f in [System.IO.Directory]::GetFiles($c.Incident.Path, 'copies-*')) { [System.IO.File]::Delete($f) }
        }
        $script:EwsOwnFolders.Clear()
        $story = Get-IncidentStory -Path $c.Incident.Path
        $c.Incident = New-IncidentHandle -Path $c.Incident.Path -Lock (Lock-Incident -Path $c.Incident.Path) -Next $story.Next -Damage $story.Damage
        $c.Control = New-CopyControl -Total $c.Total -Outcome $story.Copy.Outcome
        $story
    }
    # Copies in the folders with such a name are never read back
    $script:Poison = {
        param([string]$Like)
        $script:PoisonLike = $Like
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'quar*') { $id = @(Get-EwsNode $Ask '//t:ItemId')[0].GetAttribute('Id'); $it = @($script:Quar.Items | Where-Object Id -ceq $id)[0]; if ($script:Quar.Folders[$it.Folder].Name -like $script:PoisonLike) { 'silent' } } }
    }
    $script:Outcomes = { (@(foreach ($n in 1..$script:Case.Total) { $o = $script:Case.Control.Outcome[$n]; if ($o) { "$($o.outcome)$(if ($o.code) { ":$($o.code)" })" } else { '-' } }) -join ' ') }
    $script:Journal = { @([System.IO.File]::ReadAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl')) -split "`n" | Where-Object { $_ } | ConvertFrom-Json | Select-Object -Skip 4) }
    $script:Kinds = { (@(& $script:Journal | ForEach-Object { "$($_.type)$(if ($_.action) { " $($_.action)" })$(if ($_.result) { " $($_.result)" })" }) -join ', ') }
    $script:Count = { (Get-CopyCount -Control $script:Case.Control).GetEnumerator() | Where-Object { $_.Value } | ForEach-Object { "$($_.Key)=$($_.Value)" } }
    $script:Uploads = { @($script:Calls | Where-Object { $_ -like 'UploadItems*' }).Count }
}

AfterAll { if ($script:Case) { Close-Incident -Incident $script:Case.Incident } }

Describe 'What proves a copy' {
    BeforeAll { $script:Proof = { param([hashtable]$With = @{}) $p = @{ MessageId = '<a@x.test>'; SearchKey = 'U0s='; Length = 10; Sha256 = 'AB'; Class = 'IPM.Note' }; foreach ($k in $With.Keys) { $p[$k] = $With[$k] }; [PSCustomObject]$p } }

    It 'all four the same' { Compare-EwsProof -Source (& $script:Proof) -Copy (& $script:Proof) | Should -BeNullOrEmpty }

    It 'one that differs or is missing proves nothing: <Name>' -TestCases @(
        @{ Name = 'MessageId'; Source = @{}; Copy = @{ MessageId = '<A@x.test>' }; Say = 'its MessageId is another one' }
        @{ Name = 'SearchKey'; Source = @{}; Copy = @{ SearchKey = 'u0s=' }; Say = 'its SearchKey is another one' }
        @{ Name = 'length'; Source = @{}; Copy = @{ Length = 11 }; Say = 'its content has 11 bytes instead of 10' }
        @{ Name = 'SHA-256'; Source = @{}; Copy = @{ Sha256 = 'AC' }; Say = 'the SHA-256 of its content is another one' }
        @{ Name = 'no MessageId'; Source = @{ MessageId = '' }; Copy = @{ MessageId = '' }; Say = 'the server gave no MessageId' }
        @{ Name = 'no SearchKey'; Source = @{ SearchKey = '' }; Copy = @{ SearchKey = '' }; Say = 'the server gave no SearchKey' }
        @{ Name = 'no content'; Source = @{ Length = 0; Sha256 = '' }; Copy = @{ Length = 0; Sha256 = '' }; Say = 'the server gave no content' }
    ) { Compare-EwsProof -Source (& $script:Proof $Source) -Copy (& $script:Proof $Copy) | Should -Be $Say }

    It 'a calendar entry has no MessageId, the other three count' {
        $e = & $script:Proof @{ MessageId = ''; Class = 'IPM.Appointment' }
        Compare-EwsProof -Source $e -Copy $e | Should -BeNullOrEmpty
        Compare-EwsProof -Source $e -Copy (& $script:Proof @{ MessageId = ''; Class = 'IPM.Appointment'; Sha256 = 'X' }) | Should -Be 'the SHA-256 of its content is another one'
    }
}

Describe 'The one known difference of an invitation' {
    BeforeAll {
        $script:Mime = "Message-ID: <a@x.test>`r`nSubject: Meet`r`n`r`ntext`r`n"
        # As Read-EwsProof has it
        $script:ProofOf = {
            param([string]$Text, [string]$Class = 'IPM.Schedule.Meeting.Request')
            $b = [System.Text.Encoding]::GetEncoding(28591).GetBytes($Text)
            $r = Get-InvitationRest -Bytes $b
            [PSCustomObject]@{ MessageId = '<a@x.test>'; SearchKey = 'U0s='; Length = $b.Length; Sha256 = (Get-Sha256Text -Bytes $b); Class = $Class; Named = $r.Named; RestLength = $r.Length; RestSha256 = $r.Sha256 }
        }
        $script:Into = { param([string]$Line, [string]$After = "<a@x.test>`r`n") $script:Mime.Replace($After, "$After$Line") }
    }

    It 'is accepted: <Name>' -TestCases @(
        @{ Name = 'a request'; Class = 'IPM.Schedule.Meeting.Request'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'a cancelled one'; Class = 'IPM.Schedule.Meeting.Canceled'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'an answer'; Class = 'IPM.Schedule.Meeting.Resp.Pos'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'as the first header'; Class = 'IPM.Schedule.Meeting.Request'; Copy = { "$($script:Mark)$($script:Mime)" } }
        @{ Name = 'as the last header'; Class = 'IPM.Schedule.Meeting.Request'; Copy = { & $script:Into $script:Mark "Subject: Meet`r`n" } }
    ) {
        $copy = & $script:ProofOf (& $Copy) $Class
        Compare-EwsProof -Source (& $script:ProofOf $script:Mime $Class) -Copy $copy | Should -BeNullOrEmpty
        # Without anything added it is the usual proof
        Compare-EwsProof -Source (& $script:ProofOf $script:Mime $Class) -Copy (& $script:ProofOf $script:Mime $Class) | Should -BeNullOrEmpty
    }

    It 'is not proven: <Name>' -TestCases @(
        @{ Name = 'another class'; Class = 'IPM.Note'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'a class that only begins like it'; Class = 'IPM.Schedule.MeetingX'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'the copy has another class'; CopyClass = 'IPM.Schedule.Meeting.Canceled'; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'another value'; Copy = { & $script:Into $script:Mark.Replace(': 1', ': 2') } }
        @{ Name = 'a longer value'; Copy = { & $script:Into $script:Mark.Replace(': 1', ': 10') } }
        @{ Name = 'other upper and lower case'; Copy = { & $script:Into $script:Mark.ToLowerInvariant() } }
        @{ Name = 'another space'; Copy = { & $script:Into $script:Mark.Replace(': 1', ':  1') } }
        @{ Name = 'a space at the end'; Copy = { & $script:Into $script:Mark.Replace("1`r`n", "1 `r`n") } }
        @{ Name = 'an end of the line without CR'; Copy = { & $script:Into $script:Mark.Replace("`r`n", "`n") } }
        @{ Name = 'it goes on in the next line'; Copy = { & $script:Into "$($script:Mark) more`r`n" } }
        @{ Name = 'it goes on in the next line with a tab'; Copy = { & $script:Into "$($script:Mark)`tmore`r`n" } }
        @{ Name = 'twice'; Copy = { & $script:Into "$($script:Mark)$($script:Mark)" } }
        @{ Name = 'a second one with another value'; Copy = { & $script:Into "$($script:Mark)$($script:Mark.Replace(': 1', ': 2'))" } }
        @{ Name = 'a second one in other letters'; Copy = { & $script:Into "$($script:Mark)$($script:Mark.ToUpperInvariant())" } }
        @{ Name = 'in the text'; Copy = { $script:Mime.Replace("text`r`n", "$($script:Mark)text`r`n") } }
        @{ Name = 'in a part'; Copy = { $script:Mime.Replace("text`r`n", "--b`r`n$($script:Mark)`r`ntext`r`n") } }
        @{ Name = 'after an empty line without CR'; Source = { & $script:Into "`n" }; Copy = { & $script:Into "`n$($script:Mark)" } }
        @{ Name = 'after an empty line at the beginning'; Source = { "`r`n$($script:Mime)" }; Copy = { "`r`n$($script:Mark)$($script:Mime)" } }
        @{ Name = 'what followed the line before follows this one now'; Source = { & $script:Into "`tmore`r`n" }; Copy = { & $script:Into "$($script:Mark)`tmore`r`n" } }
        @{ Name = 'the source has it in other letters'; Source = { & $script:Into $script:Mark.ToUpperInvariant() }; Copy = { & $script:Into "$($script:Mark)$($script:Mark.ToUpperInvariant())" } }
        @{ Name = 'the source has it in its text'; Source = { $script:Mime.Replace("text`r`n", "$($script:Mark)text`r`n") }; Copy = { $script:Mime.Replace("text`r`n", "$($script:Mark)$($script:Mark)text`r`n") } }
        @{ Name = 'one byte more is different'; Copy = { (& $script:Into $script:Mark).Replace('Meet', 'Meat') } }
        @{ Name = 'another line is missing'; Copy = { (& $script:Into $script:Mark).Replace("Subject: Meet`r`n", '') } }
        @{ Name = 'the source has it too'; Source = { & $script:Into $script:Mark }; Copy = { & $script:Into "$($script:Mark)$($script:Mark)" } }
        @{ Name = 'the source has one with another value'; Source = { & $script:Into $script:Mark.Replace(': 1', ': 2') }; Copy = { & $script:Into $script:Mark } }
        @{ Name = 'only the source has it'; Source = { & $script:Into $script:Mark }; Copy = { $script:Mime } }
        @{ Name = 'there is no end of the headers'; Source = { 'Subject: x' }; Copy = { "$($script:Mark)Subject: x" } }
    ) {
        if (-not $Class) { $Class = 'IPM.Schedule.Meeting.Request' }
        $from = & $script:ProofOf $(if ($Source) { & $Source } else { $script:Mime }) $Class
        $to = & $script:ProofOf (& $Copy) $(if ($CopyClass) { $CopyClass } else { $Class })
        Compare-EwsProof -Source $from -Copy $to | Should -Match 'its content'
    }

    It 'the rest of the proof counts as always: <Name>' -TestCases @(@{ Name = 'MessageId'; Say = 'its MessageId is another one' }, @{ Name = 'SearchKey'; Say = 'its SearchKey is another one' }) {
        $to = & $script:ProofOf (& $script:Into $script:Mark)
        $to.$Name = 'other'
        Compare-EwsProof -Source (& $script:ProofOf $script:Mime) -Copy $to | Should -Be $Say
    }

    It 'a source of which nothing is known about that header does not count as one without it' {
        $from = & $script:ProofOf $script:Mime
        $from.Named = -1
        Compare-EwsProof -Source $from -Copy (& $script:ProofOf (& $script:Into $script:Mark)) | Should -BeLike 'its content has*'
        (New-CopyOutcome -No 1).named | Should -Be -1
    }
}

Describe 'Before the start' {
    BeforeEach {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
        & $script:NewCase
        $script:Box = @{ ExchangeGuid = 'g-quar'; UseDatabaseQuotaDefaults = $true; ProhibitSendReceiveQuota = 'Unlimited' }
        $script:Stat = @{ TotalItemSize = '1 KB (1,000 bytes)'; DatabaseProhibitSendReceiveQuota = '2 KB (2,000 bytes)' }
        function global:Get-Mailbox { [CmdletBinding()] param($Identity) if (-not $script:Box) { throw 'not there' }; [PSCustomObject]$script:Box }
        function global:Get-MailboxStatistics { [CmdletBinding()] param($Identity) if ($script:Stat -is [string]) { throw $script:Stat }; if ($script:Stat) { [PSCustomObject]$script:Stat } }
        $script:Look = { param([hashtable]$More = @{}) $w = @{ Connection = (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'); PlanPath = $script:Case.Path; Sha256 = $script:Case.Sha; Quarantine = 'quar@x.test' }; foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; Test-Quarantine @w }
        $script:States = { param($r) (@($r.Rows | ForEach-Object { "$($_.Name)=$($_.State)" }) -join ', ') }
    }
    AfterEach { foreach ($n in 'Get-Mailbox', 'Get-MailboxStatistics') { Remove-Item "function:$n" -ErrorAction SilentlyContinue }; Close-Incident -Incident $script:Case.Incident }

    It 'everything is there: numbers, size, and what is not known is said' {
        $r = & $script:Look
        & $script:States $r | Should -Be 'Plan=Ok, Quarantine mailbox=Ok, Not a mailbox of the plan=Ok, Can be written to=Ok, Quota of the quarantine=Ok, Size of one message=Ok, Copies of earlier plans=Ok, Disk of its database=Unknown'
        "$($r.Ok) $($r.Messages) $($r.Mailboxes) $($r.Bytes)" | Should -Be 'True 3 3 300'
        # It only asked
        $script:Calls -join ',' | Should -Be 'GetFolder quar,FindFolder quar'
    }

    It 'only what is left is counted' {
        $r = & $script:Look @{ Left = [int[]]@(2) }
        "$($r.Messages) $($r.Bytes)" | Should -Be '1 100'
        (& $script:Look @{ Left = [int[]]@() }).Ok | Should -BeFalse
    }

    It 'stops with its reason: <Name>' -TestCases @(
        @{ Name = 'a plan that was edited'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; Row = 'Plan'; Say = '*changed or damaged*' }
        @{ Name = 'no quarantine is set'; Do = { $script:Q = '' }; Row = 'Quarantine mailbox'; Say = 'none is set*' }
        @{ Name = 'it is not found'; Do = { $script:Box = $null }; Row = 'Quarantine mailbox'; Say = 'quar@x.test was not found: not there' }
        @{ Name = 'it was searched'; Do = { & $script:Listed 'quar@x.test' 'g-x' }; Row = 'Not a mailbox of the plan'; Say = 'quar@x.test is the quarantine and was searched*' }
        @{ Name = 'it was searched under another address'; Do = { & $script:Listed 'other@x.test' 'g-quar' }; Row = 'Not a mailbox of the plan'; Say = 'other@x.test is the quarantine*' }
        @{ Name = 'no right to write'; Do = { $script:Quar.Contents = 'false' }; Row = 'Can be written to'; Say = '*create no messages*' }
        @{ Name = 'it cannot be opened'; Do = { $script:Hook.GetFolder = { 'silent' } }; Row = 'Can be written to'; Say = '*cannot be opened*' }
        @{ Name = 'the messages do not fit'; Do = { $script:Stat.TotalItemSize = '2 KB (1,700 bytes)' }; Row = 'Quota of the quarantine'; Say = '1 KB free, and the messages have 1 KB' }
        @{ Name = 'its own quota counts'; Do = { $script:Box.UseDatabaseQuotaDefaults = $false; $script:Box.ProhibitSendReceiveQuota = '1 KB (1,100 bytes)' }; Row = 'Quota of the quarantine'; Say = '1 KB free*' }
    ) {
        $script:Q = 'quar@x.test'
        # A plan with this mailbox in its list
        $script:Listed = {
            param($Address, $Guid)
            $path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 2
            $script:Case.Sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact @{ quarantine = 'quar@x.test' } -Line ($script:Case.Lines + (ConvertTo-Json -Compress @{ t = 'mailbox'; address = $Address; guid = $Guid }))
            $script:Case.Path = $path
        }
        & $Do
        $r = & $script:Look @{ Quarantine = $script:Q }
        $r.Ok | Should -BeFalse
        $row = @($r.Rows | Where-Object Name -EQ $Row)[0]
        $row.State | Should -Be 'Stop'
        $row.Text | Should -BeLike $Say
    }

    It 'the free space is never guessed: <Name>' -TestCases @(
        @{ Name = 'no right to the command'; Do = { Remove-Item function:Get-MailboxStatistics }; State = 'Unknown'; Say = 'not known whether 1 KB fit: this account has no right*' }
        @{ Name = 'the command fails'; Do = { $script:Stat = 'no answer' }; State = 'Unknown'; Say = '*no answer' }
        @{ Name = 'no quota in the answer'; Do = { $script:Stat.DatabaseProhibitSendReceiveQuota = '' }; State = 'Unknown'; Say = '*did not give the quota*' }
        @{ Name = 'no size in the answer'; Do = { $script:Stat.TotalItemSize = 'x' }; State = 'Unknown'; Say = '*did not give the size*' }
        @{ Name = 'nobody has opened it yet'; Do = { $script:Stat = $null }; State = 'Unknown'; Say = '*did not give the quota*' }
        @{ Name = 'no quota at all'; Do = { $script:Stat.DatabaseProhibitSendReceiveQuota = 'Unlimited' }; State = 'Ok'; Say = 'it has none' }
    ) {
        & $Do
        $r = & $script:Look
        $row = @($r.Rows | Where-Object Name -EQ 'Quota of the quarantine')[0]
        $row.State | Should -Be $State
        $row.Text | Should -BeLike $Say
        $r.Ok | Should -BeTrue
    }

    It 'the largest message is held against the limit of the quarantine: <Name>' -TestCases @(
        @{ Name = 'it fits'; Do = { $script:Box.MaxReceiveSize = '1 KB (1,024 bytes)' }; State = 'Ok'; Say = 'the largest has 1 KB' }
        @{ Name = 'too large to receive'; Do = { $script:Box.MaxReceiveSize = '0.1 KB (99 bytes)'; $script:Box.MaxSendSize = 'Unlimited' }; State = 'Unknown'; Say = '*takes 1 KB (MaxReceiveSize, MaxSendSize)*without a copy' }
        @{ Name = 'too large to send'; Do = { $script:Box.MaxReceiveSize = '1 KB (1,024 bytes)'; $script:Box.MaxSendSize = '0.1 KB (99 bytes)' }; State = 'Unknown'; Say = '*without a copy' }
        @{ Name = 'a large one and no limit of its own'; Do = { $script:CopyUsualSize = 99; $script:Box.MaxReceiveSize = 'Unlimited' }; State = 'Unknown'; Say = '*that of the organization counts*does not show it' }
    ) {
        try {
            & $Do
            $r = & $script:Look
            $row = @($r.Rows | Where-Object Name -EQ 'Size of one message')[0]
            $row.State | Should -Be $State
            $row.Text | Should -BeLike $Say
            $r.Ok | Should -BeTrue
        } finally { $script:CopyUsualSize = 10MB }
    }

    It 'a mailbox of the plan whose GUID is not known may be the quarantine: said, not taken as enough' {
        $guid = [guid]::NewGuid().ToString()
        $path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 2
        $lines = { param($Guid) $script:Case.Lines + (ConvertTo-Json -Compress @{ t = 'mailbox'; address = 'alias@x.test'; guid = $Guid }) }
        $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact @{ quarantine = 'quar@x.test' } -Line (& $lines 'not known')
        $r = & $script:Look @{ PlanPath = $path; Sha256 = $sha }
        $row = @($r.Rows | Where-Object Name -EQ 'Not a mailbox of the plan')[0]
        "$($row.State) $($r.Ok)" | Should -Be 'Unknown True'
        $row.Text | Should -Be 'none of them has its address, but the GUID of 1 mailbox is not known: one of them may be the quarantine under another address'
        $path = Get-IncidentFilePath -Path $script:Case.Incident.Path -Kind 'plan' -Number 3
        $sha = Write-IncidentFile -Path $path -Kind 'plan' -Fact @{ quarantine = 'quar@x.test' } -Line (& $lines $guid)
        @((& $script:Look @{ PlanPath = $path; Sha256 = $sha }).Rows | Where-Object Name -EQ 'Not a mailbox of the plan')[0].State | Should -Be 'Ok'
    }

    It 'says how many copies earlier plans have left, those of the plan itself do not count' {
        & $script:Run
        $own = Get-CopyFolderName -Incident $script:Case.Incident.Number -Plan 1 -Sha256 $script:Case.Sha
        $script:Say = { param($More) $r = & $script:Look $More; $x = @($r.Rows | Where-Object Name -EQ 'Copies of earlier plans')[0]; "$($x.State)|$($x.Text)|$($r.Ok)" }
        & $script:Say @{ Except = $own } | Should -Be 'Ok|none of these messages|True'
        # The same folder for another plan. A second copy of the first message, and one that is another message
        $null = $script:Quar.Items.Add($script:Quar.Items[0].Clone()); $script:Quar.Items[-1].Id = 'X1'
        $script:Quar.Items[1].Key = 'u0s='
        & $script:Say @{} | Should -Be "Note|3 copies of 2 of these messages are in the quarantine already, from $($script:Case.Incident.Number) plan 001. They stay there, and new ones are made beside them|True"
        & $script:Say @{ Left = [int[]]@(2) } | Should -Be 'Ok|none of these messages|True'
        $script:Hook.FindItem = { 'silent' }
        & $script:Say @{} | Should -BeLike 'Unknown|not known whether some of these messages were copied before*|True'
    }

    It 'a size of Exchange is read by its bytes: <Text>' -TestCases @(@{ Text = '1.5 GB (1,610,612,736 bytes)'; Bytes = 1610612736 }, @{ Text = '1,5 GB (1.610.612.736 bytes)'; Bytes = 1610612736 }, @{ Text = 'Unlimited'; Bytes = -1 }, @{ Text = '1.5 GB'; Bytes = $null }, @{ Text = ''; Bytes = $null }) { ConvertFrom-SizeText $Text | Should -Be $Bytes }
}

Describe 'A copy of each message' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes } }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the same message from three mailboxes: three proven copies, each in the folder of its number' {
        & $script:NewCase
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $top = @($script:Quar.Folders.Values)[0]
        "$($top.Name)|$($top.Above)" | Should -Be "$($script:Case.Incident.Number) plan 001 $($script:Case.Sha.Substring(0, 12))|msgfolderroot"
        (@($script:Quar.Items | ForEach-Object { "$($script:Quar.Folders[$_.Folder].Name): $(($_.Mime -split "`n")[-1])" }) -join ', ') | Should -Be '00001 a@x.test: text of a@x.test, 00002 b@x.test: text of b@x.test, 00003 c@x.test: text of c@x.test'
        # Nothing in the copy itself tells to which it belongs
        @($script:Quar.Items | ForEach-Object { "$($_.Mid) $($_.Key)" } | Select-Object -Unique).Count | Should -Be 1
    }

    It 'a source mailbox is asked for two things only, and nothing in it changes' {
        & $script:NewCase
        $before = ConvertTo-Json $script:Mail
        & $script:Run
        @($script:Calls | Where-Object { $_ -notlike '* quar' } | Select-Object -Unique | Sort-Object) -join ',' | Should -Be 'ExportItems a,ExportItems b,ExportItems c,GetItem a,GetItem b,GetItem c'
        ConvertTo-Json $script:Mail | Should -BeExactly $before
    }

    It 'what is going to be done is on the disk before it is asked for, with the hash of the source' {
        & $script:NewCase @(, @('a@x.test', 'i1'))
        $script:Seen = @()
        foreach ($op in 'CreateFolder', 'UploadItems') { $script:Hook[$op] = { $e = @(& $script:Journal)[-1]; $script:Seen += "$($e.type) $($e.action) $($e.source.length)" } }
        & $script:Run
        $script:Seen -join ',' | Should -Be 'INTENT Folder 0,INTENT Folder 0,INTENT Copy 42'
        & $script:Kinds | Should -Be 'CONFIRMED, INTENT Folder, RESULT Folder OK, INTENT Copy, RESULT Copy, COPIES OK'
        $e = @(& $script:Journal)
        "$($e[3].items -join ',')|$($e[3].source.sha256 -ceq $e[4].items[0].copySha256)|$($e[4].of -eq $e[3].n)|$($e[4].items[0].copyId)" | Should -Be '1|True|True|C3'
    }

    It 'without the entry nothing is put into the quarantine' {
        & $script:NewCase
        $script:Hook.ExportItems = { $script:Case.Incident.Lock.Dispose(); $script:Case.Incident.Lock = $null }
        { & $script:Run } | Should -Throw 'The journal of the incident cannot be written*'
        & $script:Uploads | Should -Be 0
        & $script:NewCase
    }

    It 'the list has every message with its proof and the numbers of both sides, and no content' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'))
        $script:Mail.RemoveAt(1)
        & $script:Run
        $c = $script:Case.Control
        "$($c.File) $($c.InFolder) $($c.InList)" | Should -Be 'copies-001.jsonl 1 1'
        $list = Read-IncidentFile -Path (Join-Path $script:Case.Incident.Path $c.File) -Kind 'copies' -Sha256 $c.Sha256
        (@($list.Rows | ForEach-Object { "$($_.no) $($_.mailbox) $($_.folder) $($_.messageId) $($_.searchKey) $($_.outcome) $($_.length) $($_.sha256 -ceq $_.copySha256 -and $_.sha256.Length -eq 64) $($_.copyId)" }) -join ', ') | Should -Be '1 a@x.test \Inbox <a@x.test> U0s= OK 42 True C4, 2 b@x.test \Inbox <a@x.test> U0s= MOVED OR GONE 0 False '
        foreach ($f in [System.IO.Directory]::GetFiles($script:Case.Incident.Path)) { if ($f -notlike '*.lock') { [System.IO.File]::ReadAllText($f) | Should -Not -Match 'text of' -Because $f } }
        $rows = @(ConvertTo-CopyExport -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Outcome $c.Outcome -State 'S')
        "$($rows.Count) $($rows[0].CopyItemId) $($rows[0].QuarantineFolder) $($rows[1].Outcome)" | Should -Be "2 C4 $($script:Case.Incident.Number) plan 001 $($script:Case.Sha.Substring(0, 12))\00001 a@x.test MOVED OR GONE"
    }

    It 'in a large plan the folders lie in folders of a thousand' {
        $script:CopyGroup = 2
        try {
            & $script:NewCase
            & $script:Run
            & $script:Outcomes | Should -Be 'OK OK OK'
            (@($script:Quar.Folders.Values | ForEach-Object { "$($script:Quar.Folders[$_.Above].Name)>$($_.Name)" } | Select-Object -Skip 1) -join ', ') -replace '[^,]*plan[^>]*', 'plan' | Should -Be 'plan>00001-00002,plan>00003-00004, 00001-00002>00001 a@x.test, 00001-00002>00002 b@x.test, 00003-00004>00003 c@x.test'
        } finally { $script:CopyGroup = 1000 }
    }

    It 'a run that does not fit its plan copies nothing: <Name>' -TestCases @(
        @{ Name = 'another quarantine than the plan names'; Do = { Save-AppSettings -Settings @{ QuarantineMailbox = 'new@x.test' }; $script:Quar.Address = 'new@x.test' }; Quarantine = 'new@x.test'; Total = 3; Say = 'The plan names the quarantine quar@x.test, not new@x.test' }
        @{ Name = 'another number of messages'; Do = {}; Quarantine = 'quar@x.test'; Total = 2; Say = '*another number of messages than was confirmed' }
    ) {
        & $script:NewCase
        & $Do
        { Invoke-PlanCopy -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Control (New-CopyControl -Total $Total) -With @{ Incident = $script:Case.Incident; Plan = 1; Number = 1; PlanPath = $script:Case.Path; Sha256 = $script:Case.Sha; Quarantine = $Quarantine } } | Should -Throw $Say
        $script:Calls.Count | Should -Be 0
    }

    It 'a large message has more time' {
        $c = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'
        "$((Get-CopyConnection -Connection $c -Bytes 1).TimeoutSec) $((Get-CopyConnection -Connection $c -Bytes 25MB).TimeoutSec) $($c.TimeoutSec)" | Should -Be '100 202 100'
    }

    It 'a plan of another hash or another quarantine copies nothing: <Name>' -TestCases @(@{ Name = 'hash'; Do = { [System.IO.File]::AppendAllText($script:Case.Path, ' ') }; Say = '*SHA-256 is another one' }, @{ Name = 'a whole other plan in its place'; Do = { [System.IO.File]::Delete($script:Case.Path); $null = Write-IncidentFile -Path $script:Case.Path -Kind 'plan' -Fact ([ordered]@{ incident = $script:Case.Incident.Number; plan = 1; quarantine = 'quar@x.test'; counts = @{ messages = 3 } }) -Line $script:Case.Lines }; Say = '*SHA-256 is another one' }, @{ Name = 'settings'; Do = { Save-AppSettings -Settings @{ QuarantineMailbox = 'new@x.test' } }; Say = '*only the quarantine mailbox new@x.test is written to*' }) {
        & $script:NewCase
        & $Do
        { & $script:Run } | Should -Throw $Say
        $script:Quar.Folders.Count + $script:Quar.Items.Count | Should -Be 0
    }
}

Describe 'What is not proven or not there' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'a copy with one other byte is caught, named, and stays; its message has no proven copy' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 1) { "mime:Message-ID: <a@x.test>`r`n`r`ntext of B@x.test" } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK FAILED:NotProven OK'
        $o = $script:Case.Control.Outcome[2]
        "$($o.bad -join ',')|$($o.length -eq $o.copyLength)|$($o.sha256 -cne $o.copySha256)|$($o.reason)" | Should -Be "$($script:Quar.Items[1].Id)|True|True|the copy is not proven: the SHA-256 of its content is another one. It stays in the quarantine"
        $script:Quar.Items.Count | Should -Be 3
        "$($script:Case.Control.InFolder) $($script:Case.Control.InList)" | Should -Be '3 3'
        # Once more: the bad one stays, a good one comes beside it
        $script:Hook.Clear()
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        "$($script:Quar.Items.Count) $($script:Case.Control.Bad) $($script:Case.Control.InFolder) $($script:Case.Control.InList)" | Should -Be '4 1 4 4'
    }

    It 'a kind Exchange writes anew is not copied again and again' {
        $script:Hook.UploadItems = { 'mime:made anew' }
        foreach ($i in 1..4) { & $script:Run }
        & $script:Outcomes | Should -Be 'FAILED:NotProven FAILED:NotProven FAILED:NotProven'
        $script:Quar.Items.Count | Should -Be 6
        $script:Case.Control.Outcome[1].reason | Should -BeLike '2 copies were made and none is the same*'
    }

    It 'an invitation with the one header that Exchange adds is proven, and that is said everywhere' {
        $script:Mail[0].Class = 'IPM.Schedule.Meeting.Request'
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { "mime:$($script:Mark)$($script:Mail[0].Mime)" } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $c = $script:Case.Control
        $o = $c.Outcome[1]
        "$($o.proof)|$($o.length)|$($o.copyLength)|$($o.copyRestLength)|$($o.sha256 -cne $o.copySha256)|$($o.sha256 -ceq $o.copyRestSha256)|$($o.reason)" | Should -Be 'one header more|42|88|42|True|True|proven but for one header that Exchange adds to the copy of an invitation'
        "$($c.Outcome[2].proof) $($c.Marked) $($c.Bad)" | Should -Be 'exact 1 0'
        # The journal, the list, the file and the table
        $j = @(& $script:Journal | Where-Object { $_.type -eq 'RESULT' -and $_.action -eq 'Copy' })[0].items[0]
        $l = @((Read-IncidentFile -Path (Join-Path $script:Case.Incident.Path $c.File) -Kind 'copies' -Sha256 $c.Sha256).Rows)[0]
        foreach ($x in $j, $l) { "$($x.proof)|$($x.length)|$($x.sha256)|$($x.copyLength)|$($x.copySha256)|$($x.copyRestLength)|$($x.copyRestSha256)" | Should -Be "one header more|42|$($o.sha256)|88|$($o.copySha256)|42|$($o.sha256)" }
        $e = @(ConvertTo-CopyExport -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Outcome $c.Outcome)[0]
        "$($e.Proof)|$($e.CopyLengthWithoutHeader)|$($e.CopySha256WithoutHeader)" | Should -Be "one header more|42|$($o.sha256)"
        @((Get-CopyRow -Control $c).Rows | Where-Object No -EQ 1)[0].Outcome | Should -Be 'copied and checked, one header more'
        (& $script:Journal)[-1].counts.oneHeaderMore | Should -Be 1
        # The next start knows it, and a retry takes it out of the number
        $null = & $script:Restart
        $script:Case.Control.Marked | Should -Be 1
        Set-CopyOutcome -Control $script:Case.Control -Outcome (New-CopyOutcome -No 1)
        $script:Case.Control.Marked | Should -Be 0
    }

    It 'an invitation whose outcome was lost is proven in the same way after the next start' {
        $script:Mail[0].Class = 'IPM.Schedule.Meeting.Canceled'
        $script:Hook.UploadItems = { if (-not $script:Dead) { 'dead' } }
        & $script:Run
        while ($script:Quar.Items.Count -gt 1) { $script:Quar.Items.RemoveAt(1) }
        $script:Quar.Items[0].Mime = "$($script:Mark)$($script:Quar.Items[0].Mime)"
        $script:Hook.Clear()
        $null = & $script:Restart $script:Dead
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'OK - -'
        $script:Case.Control.Outcome[1].reason | Should -Be 'proven but for one header that Exchange adds to the copy of an invitation; found in the quarantine after its outcome was lost'
    }

    It 'before the copy the source is compared with the plan: <Name>' -TestCases @(
        @{ Name = 'gone'; Do = { $script:Mail.RemoveAt(0) }; Is = 'MOVED OR GONE:ErrorItemNotFound' }
        @{ Name = 'in another folder'; Do = { $script:Mail[0].Folder = 'f1' }; Is = 'MOVED OR GONE:Moved' }
        @{ Name = 'another MessageId'; Do = { $script:Mail[0].Mid = '<b@x.test>' }; Is = 'FAILED:OtherMessage' }
        @{ Name = 'a longer MessageId'; Do = { $script:Mail[0].Mid = '<a@x.test>x' }; Is = 'FAILED:OtherMessage' }
        @{ Name = 'another SearchKey'; Do = { $script:Mail[0].Key = 'u0s=' }; Is = 'FAILED:OtherMessage' }
        @{ Name = 'a mailbox that refuses'; Do = { $script:Hook.GetItem = { param($Who) if ($Who -like 'a@*') { 'ErrorAccessDenied' } } }; Is = 'FAILED:ErrorAccessDenied' }
    ) {
        & $Do
        & $script:Run
        & $script:Outcomes | Should -Be "$Is OK OK"
        # Neither exported nor put there
        "$(@($script:Calls | Where-Object { $_ -eq 'ExportItems a' }).Count) $($script:Quar.Items.Count)" | Should -Be '0 2'
        & $script:Kinds | Should -BeLike '*INTENT Check, RESULT Check, INTENT Copy*'
    }

    It 'a message that was only marked as read is copied, and that is named' {
        $script:Mail[0].Change = 'other'
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        "$($script:Case.Control.Outcome[1].changed) $($script:Case.Control.Outcome[2].changed)" | Should -Be 'True False'
        $script:Case.Control.Outcome[1].reason | Should -BeLike 'it was changed since the search*'
    }

    It 'a size that is refused has its own words: <Code>' -TestCases @(
        @{ Code = 'ErrorMessageSizeExceeded'; Bytes = 1; Say = '*too large for a limit of Exchange*' }
        @{ Code = 'HTTP 413'; Bytes = 30MB; Say = '*the server took no request of this size. The message has 30.0 MB*maxAllowedContentLength*' }
        @{ Code = 'HTTP 404'; Bytes = 30MB; Say = '*maxAllowedContentLength*' }
        @{ Code = 'HTTP 404'; Bytes = 1; Say = 'S: why' }
    ) { Get-CopyErrorText -Failure ([PSCustomObject]@{ Code = $Code; Text = 'why' }) -Step 'S' -Bytes $Bytes | Should -BeLike $Say }

    It 'a full quarantine ends the run: the next one would fare the same' {
        $script:Hook.UploadItems = { 'ErrorQuotaExceeded' }
        & $script:Run
        & $script:Outcomes | Should -Be 'FAILED:ErrorQuotaExceeded - -'
        $script:Case.Control.Lost | Should -BeLike 'the quarantine does not take a copy*ErrorQuotaExceeded*'
        & $script:Kinds | Should -BeLike '*COPIES STOPPED'
    }

    It 'another quarantine in the settings ends the run' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { Save-AppSettings -Settings @{ QuarantineMailbox = 'new@x.test' } } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK FAILED:NotAllowed -'
        $script:Quar.Items.Count | Should -Be 1
    }

    It 'a proven copy that somebody has taken away is not proven any more' {
        & $script:Run
        $script:Quar.Items.RemoveAt(0)
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'FAILED:CopyGone OK OK'
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
    }

    It 'also when one that differs is left in its folder, or another message has taken its place, or the whole folder is gone: <Name>' -TestCases @(
        @{ Name = 'a bad one is left'; Do = { $script:Quar.Items.RemoveAt(3) }; Is = 'FAILED:CopyGone OK OK'; Numbers = '3 3'; Bad = 'C5'; Extra = '' }
        @{ Name = 'another message'; Do = { $script:Quar.Items[3].Id = 'other' }; Is = 'FAILED:CopyGone OK OK'; Numbers = '4 3'; Bad = 'C5'; Extra = 'other' }
        @{ Name = 'an id that differs only in case'; Do = { $script:Quar.Items[3].Id = 'c8' }; Is = 'FAILED:CopyGone OK OK'; Numbers = '4 3'; Bad = 'C5'; Extra = 'c8' }
        @{ Name = 'no folder at all'; Do = { $script:Quar.Folders.Clear() }; Is = 'FAILED:CopyGone FAILED:CopyGone FAILED:CopyGone'; Numbers = '0 0'; Bad = ''; Extra = '' }
    ) {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { 'mime:spoilt' } }
        & $script:Run
        $script:Hook.Clear()
        & $script:Run
        $o = $script:Case.Control.Outcome[1]
        "$($o.outcome) $($o.copyId) $($o.bad)" | Should -Be 'OK C8 C5'
        & $Do
        & $script:Run -Check
        & $script:Outcomes | Should -Be $Is
        $c = $script:Case.Control
        "$($c.InFolder) $($c.InList)" | Should -Be $Numbers
        "$($c.Outcome[1].bad -join ',')|$($c.Outcome[1].extra -join ',')" | Should -Be "$Bad|$Extra"
        (Get-CopyState -Count (Get-CopyCount -Control $c) -Ended -InFolder $c.InFolder -InList $c.InList).State | Should -Be 'Copy incomplete'
    }

    It 'what else lies in the folder of a message is named everywhere, and forgotten when it is gone' {
        & $script:Run
        $more = $script:Quar.Items[1].Clone(); $more.Id = 'X1'; $null = $script:Quar.Items.Add($more)
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'OK OK OK'
        $c = $script:Case.Control
        "$($c.InFolder) $($c.InList) $($c.Outcome[2].extra)|$($c.Outcome[2].reason)" | Should -Be '4 3 X1|in its folder is 1 more message, see the exported list'
        $l = @((Read-IncidentFile -Path (Join-Path $script:Case.Incident.Path $c.File) -Kind 'copies' -Sha256 $c.Sha256).Rows)[1]
        "$($l.extra)|$(@(ConvertTo-CopyExport -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Outcome $c.Outcome)[1].OtherItems)" | Should -Be 'X1|X1'
        $row = (Get-CopyRow -Control $c).Rows[0]
        "$($row.No) $($row.RowLevel)" | Should -Be '2 Warning'
        (& $script:Journal)[-1].result | Should -Be 'INCOMPLETE'
        # The next start knows it too
        $null = & $script:Restart
        "$($script:Case.Control.Outcome[2].extra) $(@($script:Case.Control.Odd.Keys))" | Should -Be 'X1 2'
        $null = $script:Quar.Items.Remove($more)
        & $script:Run -Check
        "$($script:Case.Control.Outcome[2].extra)|$($script:Case.Control.Outcome[2].reason)|$($script:Case.Control.InFolder)" | Should -Be '||3'
        # And nothing is written for what has not changed
        & $script:Run -Check
        & $script:Kinds | Should -BeLike '*COPIES OK, CONFIRMED, COPIES OK'
    }

    It 'copies that cannot be read in the end are not counted, and nothing is said of them' {
        & $script:Run
        $script:Hook.FindItem = { 'ErrorAccessDenied' }
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'OK OK OK'
        $null -eq $script:Case.Control.InFolder | Should -BeTrue
        & $script:Kinds | Should -BeLike '*COPIES INCOMPLETE'
    }

    It 'a copy counts only where it belongs: <Name>' -TestCases @(
        @{ Name = 'in another folder'; Id = 'X1'; Folder = 'ELSEWHERE'; Say = 'the copy is not proven: it does not lie in the folder of its message. It stays*' }
        @{ Name = 'the message itself'; Id = 'i1'; Folder = ''; Say = 'the copy is not proven: the server named the message itself as its copy. It stays*' }
    ) {
        & $script:NewCase @(, @('a@x.test', 'i1'))
        $script:Put = @{ Id = $Id; Folder = $Folder }
        Mock Import-EwsItem { $m = $script:Mail[0]; $null = $script:Quar.Items.Add(@{ Id = $script:Put.Id; Folder = $(if ($script:Put.Folder) { $script:Put.Folder } else { $FolderId }); Mid = $m.Mid; Key = $m.Key; Class = $m.Class; Mime = $m.Mime; Change = 'c' }); $script:Put.Id }
        Mock Complete-PlanCopy {}
        & $script:Run
        & $script:Outcomes | Should -Be 'FAILED:NotProven'
        $script:Case.Control.Outcome[1].reason | Should -BeLike $Say
    }

    It 'two copies of one request are both seen: <Name>' -TestCases @(@{ Name = 'with an answer'; Answer = '' }, @{ Name = 'the answer lost'; Answer = 'lost' }) {
        $script:Answer = $Answer
        $script:Hook.UploadItems = { param($Who, $Ask) $script:Hook.Clear(); $null = & $script:AnswerCopy ([System.Text.Encoding]::UTF8.GetBytes($Ask.OuterXml)); $script:Answer }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $c = $script:Case.Control
        "$($c.InFolder) $($c.InList) $(@($c.Outcome[1].extra).Count) $($c.Outcome[1].extra -ceq $c.Outcome[1].copyId)" | Should -Be '4 3 1 '
        $c.Outcome[1].reason | Should -BeLike 'there are 2 copies of it, all the same*'
        # Known at once, not only at the end
        @(& $script:Journal | Where-Object { $_.type -eq 'RESULT' -and $_.action -eq 'Copy' })[0].items[0].extra.Count | Should -Be 1
        & $script:Kinds | Should -BeLike '*COPIES INCOMPLETE'
    }

    It 'a message too large for IIS ends as no copy with that reason, not as unknown: <Name>' -TestCases @(
        @{ Name = 'large'; Usual = 10; Made = $false; Is = 'FAILED:HTTP 404'; Say = '*maxAllowedContentLength*' }
        @{ Name = 'small'; Usual = 10MB; Made = $false; Is = 'UNKNOWN:NotFound'; Say = 'whether the copy was made is not known*' }
        @{ Name = 'large, and the copy is there'; Usual = 10; Made = $true; Is = 'OK'; Say = '*the copy was found' }
    ) {
        & $script:NewCase @(, @('a@x.test', 'i1'))
        $script:Made = $Made
        Mock Import-EwsItem { if ($script:Made) { $m = $script:Mail[0]; $null = $script:Quar.Items.Add(@{ Id = 'X1'; Folder = $FolderId; Mid = $m.Mid; Key = $m.Key; Class = $m.Class; Mime = $m.Mime; Change = 'c' }) }; throw (New-EwsFailure -Kind NotEws -Code 'HTTP 404' -Text 'HTTP 404 and no reason') }
        $script:CopyUsualSize = $Usual
        try { & $script:Run } finally { $script:CopyUsualSize = 10MB }
        & $script:Outcomes | Should -Be $Is
        $script:Case.Control.Outcome[1].reason | Should -BeLike $Say
    }

    It 'a time-out that Exchange reports itself says nothing about the copy: <Code>' -TestCases @(@{ Code = 'ErrorTimeoutExpired' }, @{ Code = 'ErrorInternalServerError' }) {
        $script:Hook.UploadItems = [scriptblock]::Create("'$Code'")
        & $script:Run
        & $script:Outcomes | Should -Be 'UNKNOWN:NotFound UNKNOWN:NotFound UNKNOWN:NotFound'
    }

    It 'an answer about another message proves nothing' {
        Mock Send-EwsBytes { $r = & $script:AnswerCopy $Bytes; $t = [System.Text.Encoding]::UTF8.GetString($r.Body); if ($t -match 'GetItemResponse') { $r.Body = [System.Text.Encoding]::UTF8.GetBytes(($t -creplace 'Id="C\d+"', 'Id="other"')) }; $r }
        & $script:Run
        & $script:Outcomes | Should -Be 'UNKNOWN:Partial UNKNOWN:Partial UNKNOWN:Partial'
        $script:Case.Control.Outcome[1].reason | Should -BeLike '*answered with another message; in its folder is 1 more message, see the exported list'
    }

    It 'a known bad copy is not taken for the one that was lost' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { 'mime:spoilt' } }
        & $script:Run
        $script:Hook.UploadItems = { 'silent' }
        & $script:Run
        & $script:Outcomes | Should -Be 'UNKNOWN:NotFound OK OK'
        $script:Hook.Clear()
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'UNKNOWN:NotFound OK OK'
        "$($script:Case.Control.Outcome[1].bad)|$($script:Case.Control.Bad)" | Should -Be 'C5|1'
    }

    It 'a quarantine that cannot be looked into is told as such, not as the mailbox of the message: <Name>' -TestCases @(
        @{ Name = 'silent'; How = 'silent'; Is = 'NOT STARTED:TimedOut NOT STARTED:Moved OK'; Lost = 'the quarantine did not answer*' }
        @{ Name = 'refused'; How = 'ErrorAccessDenied'; Is = 'FAILED:ErrorAccessDenied OK OK'; Lost = '' }
    ) {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { 'mime:spoilt' } }
        & $script:Run
        $script:Calls.Clear(); $script:Hook.Clear()
        $null = Set-CopyOutcome -Control $script:Case.Control -Outcome (New-CopyOutcome -No 2 -Code 'Moved')
        $script:Quar.Items.RemoveAt(1)
        $script:How = $How; $script:Once = 0
        $script:Hook.FindItem = { if ($script:Once++ -eq 0) { $script:How } }
        $script:Hook.GetFolder = { 'silent' }
        & $script:Run
        & $script:Outcomes | Should -Be $Is
        $script:Case.Control.Outcome[1].reason | Should -BeLike 'its folder in the quarantine could not be looked into*'
        $script:Case.Control.Lost | Should -BeLike $Lost
        @($script:Calls | Where-Object { $_ -eq 'ExportItems a' }).Count | Should -Be 0
    }
}

Describe 'What a server may answer' {
    It 'one answer without an error is one: <Name>' -TestCases @(
        @{ Name = 'one'; Body = '<m:R ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode></m:R>'; Say = '' }
        @{ Name = 'two'; Body = '<m:R ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode></m:R><m:R ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode></m:R>'; Say = 'The server gave 2 answers to one question' }
        @{ Name = 'none'; Body = ''; Say = 'The server gave 0 answers to one question' }
        @{ Name = 'an error by its class only'; Body = '<m:R ResponseClass="Error"><m:MessageText>x</m:MessageText><m:ResponseCode>NoError</m:ResponseCode></m:R>'; Say = 'NoError: x' }
        @{ Name = 'a warning'; Body = '<m:R ResponseClass="Warning"><m:MessageText>x</m:MessageText><m:ResponseCode>NoError</m:ResponseCode></m:R>'; Say = 'NoError: x' }
    ) {
        $doc = [xml](& $script:Envelope "<m:ResponseMessages>$Body</m:ResponseMessages>")
        $why = ''
        try { $null = Get-EwsOnly -Document $doc } catch { $why = "$_" }
        $why | Should -Be $Say
    }

    It 'two folders for one message are an error, not a choice' {
        Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }
        & $script:NewCopyBox
        $script:Quar.Folders['Q1'] = @{ Name = 'top'; Above = 'msgfolderroot' }
        foreach ($n in 2, 3) { $script:Quar.Folders["Q$n"] = @{ Name = "00001 $n@x.test"; Above = 'Q1' } }
        { Read-CopyFolder -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Mailbox 'quar@x.test' -FolderId 'Q1' } | Should -Throw '*two folders for the message 1'
    }

    It 'headers longer than 1 MB prove nothing' {
        $text = { param($n) [System.Text.Encoding]::ASCII.GetBytes("X: $('a' * $n)`r`n$($script:Mark)`r`ntext") }
        "$((Get-InvitationRest -Bytes (& $text 100)).Named) $((Get-InvitationRest -Bytes (& $text 1MB)).Named)" | Should -Be '1 -1'
    }
}

Describe 'An answer that is lost, and a program that dies' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the copy was made and the answer lost: found in its folder, no second one' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 1) { 'lost' } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $script:Case.Control.Outcome[2].reason | Should -Match 'the answer was lost, the copy was found'
        "$($script:Quar.Items.Count) $(& $script:Uploads)" | Should -Be '3 3'
    }

    It 'the answer lost and no copy there: not known, and not copied again before five minutes' {
        $script:Hook.UploadItems = { if ((& $script:Uploads) -eq 2) { 'silent' } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:NotFound OK'
        $script:Hook.Clear()
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:NotFound OK'
        $script:Case.Control.Outcome[2].reason | Should -BeLike 'no copy is in the quarantine yet*check again after*'
        & $script:Uploads | Should -Be 3
        # The time counts from the first look, also over a restart
        $first = $script:Case.Control.Outcome[2].at
        $null = & $script:Restart
        $script:Case.Control.Outcome[2].at | Should -Be $first
        $script:Case.Control.Outcome[2].at = Format-UtcTime ([datetime]::UtcNow.AddSeconds(-301))
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'OK NOT STARTED:NotThere OK'
        & $script:Uploads | Should -Be 3
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $script:Quar.Items.Count | Should -Be 3
    }

    It 'the server does the lost request late: found, and still no second one' {
        $script:Hook.UploadItems = { param($Who, $Ask) if ((& $script:Uploads) -eq 2) { $script:Late = $Ask; 'silent' } }
        & $script:Run
        $script:Hook.Clear()
        $null = & $script:AnswerCopy ([System.Text.Encoding]::UTF8.GetBytes($script:Late.OuterXml))
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        $script:Quar.Items.Count | Should -Be 3
    }

    It 'the program dies <Name>: Interrupted, and Continue makes no second copy and leaves none out' -TestCases @(
        @{ Name = 'after the second copy was made'; Op = 'UploadItems'; How = 'dead'; Is = 'OK UNKNOWN:NoOutcome -'; Say = 'Interrupted: 1 copied, 1 not started, 1 unknown'; Then = 'OK OK OK' }
        @{ Name = 'while it exports the second message'; Op = 'ExportItems'; How = 'dead'; Is = 'OK - -'; Say = 'Interrupted: 1 copied, 2 not started, 0 unknown'; Then = 'OK OK OK' }
        @{ Name = 'while it makes the folders'; Op = 'CreateFolder'; How = 'dead'; Is = '- - -'; Say = 'Interrupted: 0 copied, 3 not started, 0 unknown'; Then = 'OK OK OK' }
    ) {
        $script:How = $How; $script:Op = $Op
        $script:Hook[$Op] = { param($Who) if (-not $script:Dead -and ($script:Op -eq 'CreateFolder' -or $script:Quar.Items.Count -eq 1)) { $script:How } }
        try { & $script:Run } catch {}
        # What was done after that moment has not happened
        $keep = if ($Op -eq 'UploadItems') { 2 } elseif ($Op -eq 'ExportItems') { 1 } else { 0 }
        while ($script:Quar.Items.Count -gt $keep) { $script:Quar.Items.RemoveAt($script:Quar.Items.Count - 1) }
        $script:Hook.Clear()
        $story = & $script:Restart $script:Dead
        & $script:Outcomes | Should -Be $Is
        $v = Get-StoryView -Story $story
        "$($v.State)|$($v.Text)|$($v.Level)|$($v.Why)|$($v.Open)" | Should -Be "Interrupted|$Say|Warning|the program ended while it copied|True"
        & $script:Run
        & $script:Outcomes | Should -Be $Then
        (@($script:Quar.Items | ForEach-Object { $script:Quar.Folders[$_.Folder].Name } | Sort-Object) -join ',') | Should -Be '00001 a@x.test,00002 b@x.test,00003 c@x.test'
    }

    It 'a copy found after a restart is compared with the hash of before, also when its message has gone' {
        $script:Hook.UploadItems = { if (-not $script:Dead) { 'dead' } }
        & $script:Run -ErrorAction SilentlyContinue
        $script:Hook.Clear()
        while ($script:Quar.Items.Count -gt 1) { $script:Quar.Items.RemoveAt(1) }
        $null = & $script:Restart $script:Dead
        $script:Mail.RemoveAt(0)
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'OK - -'
        $script:Quar.Items[0].Mime = 'other'
        $null = & $script:Restart $script:Dead
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'FAILED:NotProven - -'
    }

    It 'an outcome that is not on the disk is not known, and the run ends' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 1) { $script:Case.Incident.Damage = 'disk full' } }
        { & $script:Run } | Should -Throw '*disk full'
        & $script:Outcomes | Should -Be 'OK UNKNOWN:NotWritten -'
        & $script:Uploads | Should -Be 2
        $script:Case.Incident.Damage = ''
    }

    It 'Stop finishes the message at hand and begins no other' {
        $script:Hook.ExportItems = { $script:Case.Control.Stop = $true; $script:Case.Control.Reason = 'stopped by the operator' }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK - -'
        & $script:Kinds | Should -BeLike '*RESULT Copy, COPIES STOPPED'
        $script:Hook.Clear()
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        & $script:Uploads | Should -Be 3
    }

    It 'three mailboxes in a row without an answer end the run, a refusal between them does not count' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('b@x.test', 'i3'), @('c@x.test', 'i4'), @('d@x.test', 'i5'), @('e@x.test', 'i6'), @('f@x.test', 'i7'), @('g@x.test', 'i8'))
        $script:Hook.GetItem = { param($Who) if ($Who -like 'c@*') { 'ErrorAccessDenied' } elseif ($Who -notlike 'quar*') { 'silent' } }
        & $script:Run
        # The rest of a silent mailbox is not asked, and g is not reached
        & $script:Outcomes | Should -Be 'NOT STARTED:TimedOut - NOT STARTED:TimedOut FAILED:ErrorAccessDenied NOT STARTED:TimedOut NOT STARTED:TimedOut NOT STARTED:TimedOut -'
        $script:Case.Control.Lost | Should -BeLike 'the server did not answer for three mailboxes in a row*'
        @($script:Calls | Where-Object { $_ -eq 'GetItem a' }).Count | Should -Be 1
    }

    It 'no mailbox has answered, though there are fewer than three: the run ends as lost' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'))
        $script:Hook.GetItem = { 'silent' }
        & $script:Run
        $script:Case.Control.Lost | Should -Be 'the server did not answer'
        & $script:Kinds | Should -BeLike '*COPIES STOPPED'
    }

    It 'a quarantine that does not answer ends the run at once: <Name>' -TestCases @(@{ Name = 'while it copies'; Op = 'GetItem'; Check = $false }, @{ Name = 'while it looks for a lost copy'; Op = 'FindItem'; Check = $true }) {
        if ($Check) { $script:Hook.UploadItems = { 'silent' }; & $script:Run; $script:Hook.Clear() }
        $script:Hook[$Op] = { param($Who) if ($Who -like 'quar*') { 'silent' } }
        $script:Hook.GetFolder = { 'silent' }
        $script:Calls.Clear()
        & $script:Run -Check:$Check
        $script:Case.Control.Lost | Should -BeLike 'the quarantine did not answer*'
        @($script:Calls | Where-Object { $_ -eq "$Op quar" }).Count | Should -Be 1
    }

    It 'one copy that never can be read back does not keep the others from being copied' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        & $script:Poison '00002*'
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:TimedOut OK OK'
        $script:Case.Control.Lost | Should -Be ''
        @($script:Calls | Where-Object { $_ -eq 'GetFolder quar' }).Count | Should -Be 1
        # Not a second copy of it, however often it is continued
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:TimedOut OK OK'
        & $script:Uploads | Should -Be 4
        $script:Hook.Clear()
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK OK'
        & $script:Uploads | Should -Be 4
    }

    It 'a quarantine that refuses the question for its folder has answered: the others go on' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        & $script:Poison '00002*'
        $script:Hook.GetFolder = { 'ErrorAccessDenied' }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:TimedOut OK OK'
        $script:Case.Control.Lost | Should -Be ''
        @($script:Calls | Where-Object { $_ -eq 'GetFolder quar' }).Count | Should -Be 1
    }

    It 'the question whether the quarantine is silent waits 30 s at most: <Has>' -TestCases @(@{ Has = 100; Is = 30 }, @{ Has = 202; Is = 30 }, @{ Has = 10; Is = 10 }) {
        $script:Waits = @()
        Mock Invoke-EwsRequest { $script:Waits += $Connection.TimeoutSec; throw (New-EwsFailure -Kind TimedOut -Text 'no answer') }
        $run = @{ Connection = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx' -TimeoutSec $Has; Quarantine = 'quar@x.test'; FolderId = 'Q1' }
        Test-QuarantineSilent -Run $run | Should -Be 'no answer'
        "$($script:Waits -join ',') $($run.Connection.TimeoutSec)" | Should -Be "$Is $Has"
    }

    It 'Continue takes the messages that were not started before those that are not known' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'), @('c@x.test', 'i3'), @('d@x.test', 'i4'))
        & $script:Poison '00002*'
        $script:Hook.GetFolder = { 'silent' }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:TimedOut - -'
        $script:Case.Control.Lost | Should -BeLike 'the quarantine did not answer*'
        & $script:Run
        & $script:Outcomes | Should -Be 'OK UNKNOWN:TimedOut OK OK'
        $script:Case.Control.Lost | Should -BeLike 'the quarantine did not answer*'
    }

    It 'a look for lost copies goes on after one that cannot be read' {
        & $script:NewCase @(@('a@x.test', 'i1'), @('b@x.test', 'i2'))
        & $script:Poison '*'
        & $script:Run
        & $script:Outcomes | Should -Be 'UNKNOWN:TimedOut UNKNOWN:TimedOut'
        & $script:Poison '00001*'
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'UNKNOWN:TimedOut OK'
        $script:Case.Control.Lost | Should -Be ''
    }

    It 'a bad copy that cannot be read when its message is copied again does not end the run' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { 'mime:spoilt' } }
        & $script:Run
        $null = Set-CopyOutcome -Control $script:Case.Control -Outcome (New-CopyOutcome -No 3 -Code 'Moved')
        $script:Hook.Clear(); & $script:Poison '00001*'
        & $script:Run
        & $script:Outcomes | Should -Be 'NOT STARTED:TimedOut OK OK'
        $script:Case.Control.Lost | Should -Be ''
    }

    It 'three copies in a row that cannot be read back end the run, one that can counts from the start' {
        & $script:NewCase @(foreach ($n in 1..8) { , @("m$n@x.test", "i$n") })
        & $script:Poison '0000[1245678]*'
        & $script:Run
        & $script:Outcomes | Should -Be 'UNKNOWN:TimedOut UNKNOWN:TimedOut OK UNKNOWN:TimedOut UNKNOWN:TimedOut UNKNOWN:TimedOut - -'
        $script:Case.Control.Lost | Should -BeLike '3 copies in a row could not be read back*'
    }

    It 'a copy that is gone has no proof any more, and its id is told as the former one' {
        & $script:Run
        $id = $script:Case.Control.Outcome[1].copyId
        $script:Quar.Items.RemoveAt(0)
        & $script:Run -Check
        $e = @(ConvertTo-CopyExport -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Outcome $script:Case.Control.Outcome)
        "$($e[0].Outcome)|$($e[0].Proof)|$($e[0].CopyItemId -ceq $id)|$($e[1].Proof)" | Should -Be 'FAILED||True|exact'
        $e[0].Reason | Should -BeLike '*the ItemId is that of the former copy*'
        $j = @((Read-IncidentJournal -Path $script:Case.Incident.Path).Entries | Where-Object { $_.type -ceq 'RESULT' -and $_.action -ceq 'Check' })[-1]
        "$($j.items[0].outcome)|$($j.items[0].proof)" | Should -Be 'FAILED|'
    }

    It 'the look at the end was not answered: after a restart it can be repeated, and says what is there' {
        $script:Hook.FindFolder = { if ($script:Quar.Items.Count -eq 3) { 'silent' } }
        & $script:Run
        $script:Hook.Clear()
        $view = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)
        "$($view.Text)|$($view.Open)" | Should -BeLike '3 messages copied and checked, but the quarantine folder could not be counted*|True'
        & $script:Run -Check
        "$($script:Case.Control.InFolder) $($script:Case.Control.InList)" | Should -Be '3 3'
        & $script:Kinds | Should -BeLike '*COPIES OK'
    }

    It 'what a large message leaves in memory is cleared after each request, small ones are not worth it' {
        $script:CopyUsualSize = 10MB
        $n = [GC]::CollectionCount(2); & $script:Run; $small = [GC]::CollectionCount(2) - $n
        & $script:NewCase
        $script:CopyUsualSize = 1
        try { $n = [GC]::CollectionCount(2); & $script:Run; $large = [GC]::CollectionCount(2) - $n } finally { $script:CopyUsualSize = 10MB }
        & $script:Outcomes | Should -Be 'OK OK OK'
        # Four times for each of three messages
        $large - $small | Should -BeGreaterOrEqual 10
    }

    It 'a bad copy that is known is known after a restart too, when the program died with the next one' {
        $script:Hook.UploadItems = { if ($script:Quar.Items.Count -eq 0) { 'mime:spoilt' } }
        & $script:Run
        $script:Hook.UploadItems = { if (-not $script:Dead) { 'dead' } }
        & $script:Run
        $script:Hook.Clear()
        # It was not made after all
        $script:Quar.Items.RemoveAt(3)
        $null = & $script:Restart $script:Dead
        "$($script:Case.Control.Outcome[1].outcome) $($script:Case.Control.Outcome[1].bad)" | Should -Be 'UNKNOWN C5'
        & $script:Run -Check
        & $script:Outcomes | Should -Be 'UNKNOWN:NotFound OK OK'
    }

    It 'Stop during the last message changes nothing about a run that has done all' {
        $script:Hook.ExportItems = { param($Who) if ($Who -like 'c@*') { $script:Case.Control.Stop = $true; $script:Case.Control.Reason = 'stopped by the operator' } }
        & $script:Run
        & $script:Outcomes | Should -Be 'OK OK OK'
        & $script:Kinds | Should -BeLike '*RESULT Copy, COPIES OK'
    }
}

Describe 'What the journal tells of copies' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'an incident with all copies is still one to finish, in blue, and its plan does not run out' {
        & $script:Run
        $story = & $script:Restart
        $v = Get-StoryView -Story $story
        "$($v.State)|$($v.Text)|$($v.Level)|$($v.Open)|$($story.Damage)" | Should -Be 'Copied|3 messages copied and checked. Nothing is deleted: they are still in the mailboxes|Working|True|'
    }

    It 'can be looked at only when an entry does not fit: <Name>' -TestCases @(
        @{ Name = 'another plan'; Type = 'CONFIRMED'; With = @{ plan = 2; run = 1 }; Say = '*another plan*' }
        @{ Name = 'a run that is not the next'; Type = 'CONFIRMED'; With = @{ plan = 1; run = 3 }; Say = '*confirms the run 3*' }
        @{ Name = 'nobody has confirmed'; Type = 'INTENT'; With = @{ action = 'Copy'; plan = 1; run = 1; items = @(1) }; Say = '*nobody has confirmed' }
        @{ Name = 'an unknown outcome'; First = $true; Type = 'RESULT'; With = @{ of = 1; action = 'Copy'; plan = 1; run = 1; items = @(@{ no = 1; outcome = 'DELETED' }) }; Say = '*does not know: 1 DELETED' }
        @{ Name = 'a number that is not in the plan'; First = $true; Type = 'RESULT'; With = @{ of = 1; action = 'Check'; plan = 1; run = 1; items = @(@{ no = 4; outcome = 'OK' }) }; Say = '*does not know: 4 OK' }
    ) {
        if ($First) { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type CONFIRMED -With @{ plan = 1; run = 1 } }
        $null = Add-IncidentEntry -Incident $script:Case.Incident -Type $Type -With $With
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeLike $Say
    }

    It 'entries of a later version, which may have restored: nothing is said about the messages: <Name>' -TestCases @(
        @{ Name = 'confirmed and begun'; Lines = '{"type":"CONFIRMED","plan":1,"run":2}', '{"type":"INTENT","action":"Restore","plan":1,"run":2,"items":[1,2,3]}', '{"type":"RESULT","action":"Restore","plan":1,"run":2,"items":[{"no":1,"outcome":"OK"}]}' }
        @{ Name = 'an entry of a new kind'; Lines = '{"type":"INTENT","action":"Restore","plan":1,"run":2,"items":[1,2,3]}', '{"type":"RESTORED","left":0}' }
    ) {
        & $script:Run
        $n = $script:Case.Incident.Next
        $text = foreach ($l in $Lines) { "{`"v`":1,`"n`":$n,`"at`":`"2026-12-24T10:00:00Z`",$($l.Substring(1))`n"; $n++ }
        [System.IO.File]::AppendAllText((Join-Path $script:Case.Incident.Path 'journal.jsonl'), $text -join '')
        $v = Get-StoryView -Story (Get-IncidentStory -Path $script:Case.Incident.Path)
        "$($v.State)|$($v.Text)|$($v.Level)|$($v.Open)" | Should -Be 'Not known|Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged|Warning|True'
        $v.Why | Should -Not -BeNullOrEmpty
    }

    It 'two threads write whole lines with numbers in a row' {
        $jobs = foreach ($t in 1..4) {
            $ps = [powershell]::Create()
            $null = $ps.AddScript({
                param($Lib, $Incident, $Data)
                foreach ($n in 'Settings', 'Journal') { . (Join-Path $Lib "$n.ps1") }
                $script:AppDataPath = $Data
                foreach ($i in 1..25) { $null = Add-IncidentEntry -Incident $Incident -Type CLOSED -With @{ reason = 'x' } }
            }).AddArgument((Join-Path $script:RepoRoot 'lib')).AddArgument($script:Case.Incident).AddArgument($TestDrive)
            @{ Ps = $ps; Handle = $ps.BeginInvoke() }
        }
        foreach ($j in $jobs) { $null = $j.Ps.EndInvoke($j.Handle); "$($j.Ps.Streams.Error)" | Should -BeNullOrEmpty; $j.Ps.Dispose() }
        $read = Read-IncidentJournal -Path $script:Case.Incident.Path
        "$($read.Damage)|$($read.Entries.Count)" | Should -Be '|104'
    }
}

Describe 'What the thread of the window does for 5000 messages' {
    It 'the control of the next run has all that the last one has left, and is one of its own' {
        $old = New-CopyControl -Total 6 -Outcome @{}
        $n = 0
        foreach ($what in 'OK', 'FAILED', 'UNKNOWN', 'MOVED OR GONE', 'OK') { $n++; $o = New-CopyOutcome -No $n -Outcome $what; if ($n -eq 5) { $o.proof = 'one header more' }; if ($n -eq 2) { $o.bad = @('x') }; Set-CopyOutcome -Control $old -Outcome $o }
        $new = Copy-CopyControl -Control $old
        $old.File = 'copies-001.jsonl'
        # The way it is counted when an incident is opened
        $count = New-CopyControl -Total 6 -Outcome $old.Outcome
        foreach ($c in $new, $count) {
            (Get-CopyCount -Control $c | ConvertTo-Json -Compress) | Should -Be (Get-CopyCount -Control $old | ConvertTo-Json -Compress)
            (@($c.Odd.Keys | Sort-Object) -join ',') | Should -Be '2,3,4'
        }
        Set-CopyOutcome -Control $new -Outcome (New-CopyOutcome -No 2 -Outcome OK)
        "$($old.Failed)|$($old.Outcome[2].outcome)|$($old.Odd.ContainsKey(2))|$($new.Failed)|$($new.File)" | Should -Be '1|FAILED|True|0|'
    }

    It 'none of it takes long' {
        $c = New-CopyControl -Total 5000
        $c.Rows = @(foreach ($i in 1..5000) { [PSCustomObject]@{ no = $i; mailbox = "u$i@x.test"; folder = 'Inbox'; archive = $false } })
        foreach ($i in 1..5000) { $c.Outcome[$i] = New-CopyOutcome -No $i -Outcome FAILED; $c.Odd[$i] = $true }
        $null = Copy-CopyControl -Control $c; $null = Get-CopyRow -Control $c -Most 2
        # The least of five: another program may take the processor meanwhile
        $least = { param($Do) (1..5 | ForEach-Object { (Measure-Command $Do).TotalMilliseconds } | Measure-Object -Minimum).Minimum }
        & $least { Copy-CopyControl -Control $c } | Should -BeLessThan 40
        # A quarter of a second for 5000 numbers on Windows PowerShell 5.1
        Mock Sort-Object { throw 'too slow here' }
        @((Get-CopyRow -Control $c -Most 2).Rows | ForEach-Object No) -join ',' | Should -Be '1,2'
    }
}

Describe 'States of the copies' {
    BeforeAll {
        $script:State = {
            param([hashtable]$Count, [hashtable]$More = @{})
            $c = @{ total = 11; ok = 0; failed = 0; unknown = 0; gone = 0; notStarted = 0; bad = 0 }
            foreach ($k in $Count.Keys) { $c[$k] = $Count[$k] }
            $s = Get-CopyState -Count $c @More
            "$($s.State)|$($s.Text)|$($s.Level)|$(@(if ($s.CanStop) { 'Stop' }; if ($s.CanCheck) { $s.CheckText }; if ($s.CanContinue) { $s.ContinueText }) -join ',')"
        }
    }

    It 'Copying' { & $script:State @{ ok = 5; notStarted = 6 } @{ Running = $true } | Should -Be 'Copying|Copied and checked 5 of 11|Working|Stop' }
    It 'Copying, a look at copies that are all known' { & $script:State @{ ok = 11 } @{ Running = $true; Checking = $true } | Should -Be 'Copying|Looking at the copies in the quarantine|Working|Stop' }
    It 'Copying, Stop was pressed' { & $script:State @{ ok = 5; notStarted = 6 } @{ Running = $true; Stopping = $true } | Should -Be 'Copying|Stopping after the message at hand. Copied and checked 5 of 11|Working|' }
    It 'Copy incomplete' { & $script:State @{ ok = 9; failed = 2 } @{ Ended = $true; InFolder = 9; InList = 9 } | Should -Be 'Copy incomplete|2 messages have no proven copy and will not be deleted|Error|Retry copy' }
    It 'Interrupted' { & $script:State @{ ok = 4; notStarted = 5; unknown = 2 } @{ Ended = $true } | Should -Be 'Interrupted|Interrupted: 4 copied, 5 not started, 2 unknown|Warning|Check unknown,Continue' }
    It 'Interrupted, also when all were copied and the end is missing' { & $script:State @{ ok = 11 } | Should -Be 'Interrupted|Interrupted: 11 copied, 0 not started, 0 unknown|Warning|Continue' }
    It 'Copied: not green, and it says where the messages are' { & $script:State @{ ok = 11 } @{ Ended = $true; InFolder = 11; InList = 11 } | Should -Be 'Copied|11 messages copied and checked. Nothing is deleted: they are still in the mailboxes|Working|' }
    It 'Copied, some were moved' { & $script:State @{ ok = 10; gone = 1 } @{ Ended = $true; InFolder = 10; InList = 10 } | Should -Be 'Copied|10 messages copied and checked, 1 not at their place any more. Nothing is deleted: they are still in the mailboxes|Warning|Retry copy' }
    It 'Copied, the folder has another number than the list' { & $script:State @{ ok = 11 } @{ Ended = $true; InFolder = 12; InList = 11 } | Should -Be 'Copied|11 messages copied and checked, but the quarantine folder has 12 and the list 11. Nothing is deleted: they are still in the mailboxes|Warning|Check copies' }
    It 'Copied, the folder was not counted' { & $script:State @{ ok = 1 } @{ Ended = $true } | Should -Be 'Copied|1 message copied and checked, but the quarantine folder could not be counted. Nothing is deleted: it is still in the mailboxes|Warning|Check copies' }
}
