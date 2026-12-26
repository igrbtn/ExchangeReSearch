# A run that erases, step by step: what stops it, what each outcome is called, and what the operator is told
# before it when only a part can be erased

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Ews', 'MailboxSearch', 'Views', 'Incident', 'Workers', 'Tracking', 'Journal', 'Plan', 'Quarantine', 'EventLog', 'Deletion', 'Verify', 'Restore', 'Erase', 'Closing', 'Report') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    . (Join-Path $script:RepoRoot 'lib/Settings.ps1')
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    foreach ($n in 'EwsStandIns', 'CopyStandIns', 'DeleteStandIns', 'RestoreStandIns', 'EraseStandIns') { . (Join-Path $PSScriptRoot "$n.ps1") }
    $script:Again = { param([hashtable]$With = @{}) Close-Incident -Incident $script:Case.Incident; & $script:NewEraseCase @With }
    # Two messages of one mailbox that can be told apart
    $script:Pair = @{ Of = @(@('b@x.test', 'i1'), @('b@x.test', 'i2', @{ Key = 'U0sy' })) }
    # Requests for the content of a message in this mailbox
    $script:Contents = { param($Who, $Ask) $Who -notlike 'quar*' -and @(Get-EwsNode $Ask '//t:IncludeMimeContent').Count -gt 0 }
    $script:Lines = { param([string]$Type) @([System.IO.File]::ReadAllLines((Join-Path $script:Case.Incident.Path 'journal.jsonl')) | ForEach-Object { $_ | ConvertFrom-Json } | Where-Object { $_.type -ceq $Type }).Count }
    $script:Rows = { param($Answer) $by = @{}; foreach ($x in $Answer.Rows) { $by[$x.Name] = $x.Text }; $by }
    $script:Test1 = { param([hashtable]$With = @{}) $w = @{ No = 1, 2, 3 }; foreach ($k in $With.Keys) { $w[$k] = $With[$k] }; Test-Erase -Connection (& $script:Https) -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -Quarantine 'quar@x.test' -Hours 4 @w }
}

Describe 'Why nothing is erased now' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'in words: <Name>' -TestCases @(
        @{ Name = 'no deletion'; Do = { param($S) $S.Delete = $null }; Say = 'nothing was deleted by this plan' }
        @{ Name = 'a deletion nobody knows'; Do = { param($S) $S.Delete.Outcome[2].outcome = 'UNKNOWN' }; Say = 'what became of 1 message of the deletion is not known. Press Check unknown first' }
        @{ Name = 'a restore nobody knows'; Do = { param($S) $S.Restore = @{ Outcome = @{ 1 = [PSCustomObject]@{ outcome = 'UNKNOWN'; code = '' } } } }; Say = 'whether 1 message was restored is not known. Press Check unknown first' }
        @{ Name = 'a restore not read again'; Do = { param($S) $S.Restore = @{ Outcome = @{ 1 = [PSCustomObject]@{ outcome = 'OK'; code = $script:RestoreNotRead }; 2 = [PSCustomObject]@{ outcome = 'OK'; code = '' } } } }; Say = 'whether 1 message was restored is not known. Press Check unknown first' }
        @{ Name = 'no check, and Check again is there'; Do = { param($S) $S.Verify = $null }; Say = 'the mailboxes were not checked after the deletion. Press Check again first' }
        @{ Name = 'no check, and none is possible after a restore'; Do = { param($S) $S.Verify = $null; $S.Restore = @{ Outcome = @{} } }; Say = 'the mailboxes were not checked after the deletion. After a restore this plan cannot be checked again*' }
        @{ Name = 'nothing against it'; Do = { }; Say = '' }
    ) {
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        & $Do $story
        "$(Get-EraseStop -Story $story -Hours 4)" | Should -BeLike $Say
    }

    It 'and the client does not put back what was erased, or may have been: <Outcome>' -TestCases @(@{ Outcome = 'OK' }, @{ Outcome = 'UNKNOWN' }) {
        & $script:Confirm -No 1
        $story = Get-IncidentStory -Path $script:Case.Incident.Path
        $story.Erase = @{ Outcome = @{ 1 = (New-EraseOutcome -No 1 -Outcome $Outcome) } }
        Mock Get-IncidentStory { $story }
        { Register-EwsRestore -PlanPath $script:Case.Path -Sha256 $script:Case.Sha -No 1 -Refused @{} -Barred @{} } | Should -Throw '*message 1 was erased for good, or nobody knows it yet*'
    }
}

Describe 'The steps of a run' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'the last look has no answer: not started. It is refused: not erased' {
        Mock Register-EwsEraseNow { throw (New-EwsFailure -Kind TimedOut -Text 'no answer in time') }
        & $script:Erase -No 1
        "$(& $script:Fell)|$($script:Case.Wipe.Lost)" | Should -Be 'NOT STARTED:TimedOut - -|the server did not answer'
        Mock Register-EwsEraseNow { throw (New-EwsFailure -Kind Refused -Code 'ErrorAccessDenied' -Text 'no right') }
        & $script:Erase -No 1
        "$(& $script:Fell)|$($script:Case.Wipe.Lost)" | Should -Be 'FAILED:ErrorAccessDenied - -|'
        & $script:Wipes | Should -Be 0
    }

    It 'the message cannot be read again in the last look: not erased, with the code of the server' {
        $script:Hook.GetItem = { param($Who, $Ask) if ($Who -like 'a*' -and -not (& $script:Contents $Who $Ask)) { 'ErrorAccessDenied' } }
        & $script:Erase -No 1
        & $script:Fell | Should -Be 'FAILED:ErrorAccessDenied - -'
        & $script:WhyWipe | Should -BeLike 'it could not be read again: ErrorAccessDenied*'
        & $script:Wipes | Should -Be 0
    }

    It 'the client refuses the request itself: nothing more is begun' {
        Mock Send-Erasing { throw (New-EwsFailure -Kind NotAllowed -Text 'the HardDelete was not sent: a test') }
        & $script:Erase
        & $script:Fell | Should -Be 'FAILED:NotAllowed - -'
        $script:Case.Wipe.Lost | Should -BeLike '*was not sent*'
        $script:Case.Wipe.Outcome[1].intent | Should -BeFalse
    }

    It 'two messages of a mailbox: <Name>' -TestCases @(
        @{ Name = 'a full batch goes before the next one is read'; Most = 1; Hook = @{}; Is = 'OK OK'; Asked = 2; Read = 2 }
        @{ Name = 'both in one request'; Most = 100; Hook = @{}; Is = 'OK OK'; Asked = 1; Read = 2 }
        @{ Name = 'a first batch without an answer is the last'; Most = 1; Hook = @{ GetItem = { param($Who, $Ask) if ($Who -like 'b*' -and -not (& $script:Contents $Who $Ask)) { 'silent' } } }; Is = 'NOT STARTED:TimedOut -'; Asked = 0; Read = 1 }
        @{ Name = 'Stop while the first one is read'; Most = 100; Hook = @{ GetItem = { param($Who, $Ask) if (& $script:Contents $Who $Ask) { $script:Case.Wipe.Stop = $true } } }; Is = '- -'; Asked = 0; Read = 1 }
        @{ Name = 'the content of one is refused'; Most = 100; Hook = @{ GetItem = { param($Who, $Ask) if (& $script:Contents $Who $Ask) { 'ErrorAccessDenied' } } }; Is = 'FAILED:ErrorAccessDenied FAILED:ErrorAccessDenied'; Asked = 0; Read = 2 }
        @{ Name = 'they are gone when the content is read'; Most = 100; Hook = @{ GetItem = { param($Who, $Ask) if (& $script:Contents $Who $Ask) { 'ErrorItemNotFound' } } }; Is = 'NOT STARTED:ErrorItemNotFound NOT STARTED:ErrorItemNotFound'; Asked = 0; Read = 2 }
        @{ Name = 'no answer to the content, and none after it'; Most = 100; Hook = @{ GetFolder = { param($Who) if ($Who -like 'b*') { 'silent' } }; GetItem = { param($Who, $Ask) if (& $script:Contents $Who $Ask) { 'silent' } } }; Is = 'NOT STARTED:TimedOut -'; Asked = 0; Read = 1 }
    ) {
        & $script:Again $script:Pair
        $script:Reads = 0; $script:Inner = $Hook.GetItem
        $script:Hook = $Hook.Clone()
        $script:Hook.GetItem = { param($Who, $Ask) if (& $script:Contents $Who $Ask) { $script:Reads++ }; if ($script:Inner) { & $script:Inner $Who $Ask } }
        $was = $script:EwsMostDeletes; $script:EwsMostDeletes = $Most
        try { & $script:Erase } finally { $script:EwsMostDeletes = $was }
        "$(& $script:Fell)|$(& $script:Wipes)|$script:Reads" | Should -Be "$Is|$Asked|$Read"
    }

    It 'no answer when the mailbox is looked into: not started, and the run says so' {
        $script:Hook.FindFolder = { param($Who) if ($Who -like 'a*') { 'silent' } }
        & $script:Erase -No 1
        "$(& $script:Fell)|$($script:Case.Wipe.Lost)" | Should -Be 'NOT STARTED:TimedOut - -|the server did not answer'
    }

    It 'nothing starts: <Name>' -TestCases @(
        @{ Name = 'the plan names another quarantine'; Do = { param($W) $W.Quarantine = 'other@x.test' }; Say = 'The plan names the quarantine quar@x.test, not other@x.test' }
        @{ Name = 'a message that was not deleted'; Do = { param($W) $W.Deleted[1].outcome = 'FAILED' }; Say = 'Message 1 was not deleted by this incident' }
    ) {
        & $script:Pick -No 1
        $c = $script:Case
        $with = @{ Incident = $c.Incident; Plan = 1; Number = $c.Run; PlanPath = $c.Path; Sha256 = $c.Sha; Quarantine = 'quar@x.test'; Copies = $c.Copies; Deleted = $c.Control.Outcome; No = @(1); Messages = 1 }
        & $Do $with
        { Invoke-PlanErase -Connection (& $script:Https) -Control $c.Wipe -With $with } | Should -Throw $Say
        & $script:Wipes | Should -Be 0
    }

    It 'a mailbox of another owner, and messages that cannot be told apart, are named and never asked for' {
        $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'another'; Guid = 'another' }
        & $script:Erase
        & $script:Fell | Should -Be 'NOT STARTED:Addresses OK OK'
        & $script:WhyWipe | Should -BeLike 'nothing was erased from this mailbox: *another mailbox*'
        @($script:Calls | Where-Object { $_ -like '* a' }).Count | Should -Be 0
        & $script:Again @{ Of = @(@('a@x.test', 'i1'), @('a@x.test', 'i2'), @('c@x.test', 'i3')) }
        & $script:Erase
        & $script:Fell | Should -Be 'FAILED:Several FAILED:Several OK'
        @($script:Calls | Where-Object { $_ -like '* a' }).Count | Should -Be 0
    }

    It 'STOPPED stands in the journal only when something is open' {
        & $script:Erase -No 1 -Before { param($c) $c.Stop = $true; $c.Reason = 'the operator' }
        & $script:Lines 'STOPPED' | Should -Be 1
        $script:Hook.DeleteItem = { $script:Case.Wipe.Stop = $true; $null }
        & $script:Erase -No 1
        & $script:Fell | Should -Be 'OK - -'
        & $script:Lines 'STOPPED' | Should -Be 1 -Because 'everything that was chosen is erased and read again'
    }

    It 'the Windows Event Log gets a line for each mailbox, and a warning when users may still reach something' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Erase -No 1, 2
        Should -Invoke Write-WindowsEvent -Times 1 -Exactly -ParameterFilter { $Kind -ceq 'ERASED' -and $Warning -and ($Line -join '|') -ceq 'a@x.test: OK 1|b@x.test: FAILED 1' }
        & $script:Erase -No 3 -Before { param($c) $c.Stop = $true }
        Should -Invoke Write-WindowsEvent -Times 1 -Exactly -ParameterFilter { ($Line -join '|') -ceq 'c@x.test: NOT STARTED 1' }
        & $script:Again
        & $script:Erase
        Should -Invoke Write-WindowsEvent -Times 1 -Exactly -ParameterFilter { $Kind -ceq 'ERASED' -and -not $Warning }
    }

    It 'an answer without a code, or one that contradicts itself, is no word of the server: <Class> <Code>' -TestCases @(
        @{ Class = 'Success'; Code = ''; Is = 'ErrorInternalServerError' }
        @{ Class = 'Error'; Code = 'NoError'; Is = 'ErrorInternalServerError' }
        @{ Class = 'Success'; Code = 'ErrorAccessDenied'; Is = 'ErrorInternalServerError' }
        @{ Class = 'Success'; Code = 'NoError'; Is = 'NoError' }
        @{ Class = 'Error'; Code = 'ErrorAccessDenied'; Is = 'ErrorAccessDenied' }
    ) {
        $script:Reply = [xml](& $script:Envelope "<m:DeleteItemResponse><m:ResponseMessages><m:DeleteItemResponseMessage ResponseClass=`"$Class`"><m:MessageText>text</m:MessageText><m:ResponseCode>$Code</m:ResponseCode></m:DeleteItemResponseMessage></m:ResponseMessages></m:DeleteItemResponse>")
        Mock Invoke-EwsRequest { $script:Reply }
        (Send-Erasing -Run @{ Connection = @{} } -Mailbox 'a@x.test' -ItemId 'i').Code | Should -Be $Is
    }

    It 'two errors: each message keeps its own' {
        & $script:Again $script:Pair
        Mock Send-Erasing { [PSCustomObject]@{ Code = 'ErrorAccessDenied'; Text = 'one' }; [PSCustomObject]@{ Code = 'ErrorCannotDeleteObject'; Text = 'two' } }
        & $script:Erase
        & $script:Fell | Should -Be 'FAILED:ErrorAccessDenied FAILED:ErrorCannotDeleteObject'
    }

    It 'Check unknown cannot look into the mailbox: as before, with the reason' {
        $script:Hook.DeleteItem = { 'lost' }
        & $script:Erase -No 1
        $n = Get-EraseCount -Control $script:Case.Wipe
        "$($n.unknown) $($n.unlooked)" | Should -Be '1 1'
        $script:Hook = @{ FindFolder = { param($Who) if ($Who -like 'a*') { 'ErrorAccessDenied' } } }
        & $script:Erase -Check
        "$(& $script:Fell)|$($script:Case.Wipe.Lost)" | Should -Be 'UNKNOWN:NoAnswer - -|'
        & $script:WhyWipe | Should -BeLike 'the mailbox could not be looked into: *'
        $n = Get-EraseCount -Control $script:Case.Wipe
        "$($n.unknown) $($n.unlooked)" | Should -Be '1 0'
        $script:Hook = @{ FindFolder = { param($Who) if ($Who -like 'a*') { 'silent' } } }
        & $script:Erase -Check
        $script:Case.Wipe.Lost | Should -Be 'the server did not answer'
    }

    It 'the mailbox cannot be read after the erasing: erased and not read again, and the reason says both' {
        $script:Hook.DeleteItem = { $script:Hook.FindFolder = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }; $null }
        & $script:Erase -No 2
        & $script:Fell | Should -Be '- OK:NotRead -'
        & $script:WhyWipe 2 | Should -BeLike 'erased, but the mailbox could not be looked into: *'
    }

    It 'the numbers: each outcome has its own' {
        $o = { param($No, $Outcome, $Code = '') $x = New-EraseOutcome -No $No -Outcome $Outcome -Code $Code; $x.read = $true; $x }
        $chosen = @{}; foreach ($n in 1..8) { $chosen[$n] = 'OK' }
        $c = New-EraseControl -Chosen $chosen -Outcome @{ 1 = (& $o 1 'OK'); 2 = (& $o 2 'NOT STARTED'); 3 = (& $o 3 'MOVED OR GONE' $script:ErasePurged); 4 = (& $o 4 'MOVED OR GONE' $script:EraseBack); 5 = (& $o 5 'MOVED OR GONE' 'Nowhere'); 6 = (& $o 6 'UNKNOWN'); 7 = (& $o 7 'FAILED' 'x') }
        $n = Get-EraseCount -Control $c
        "$($n.total) $($n.ok) $($n.purged) $($n.back) $($n.gone) $($n.unknown) $($n.failed) $($n.notStarted) $($n.cannot)" | Should -Be '8 1 1 1 1 1 1 2 2'
    }
}

Describe 'The question when only a part can be erased' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }

    It 'nothing is left to erase: <Name>' -TestCases @(
        @{ Name = 'the journal is damaged'; Do = { $null = Add-IncidentEntry -Incident $script:Case.Incident -Type RESULT -With @{ of = 999; action = 'Erase'; plan = 1; run = 9; items = @() } }; Row = 'Last check' }
        @{ Name = 'every message belongs to a later incident'; Do = { $null = & $script:OtherDeletion }; Row = 'Not erased' }
        @{ Name = 'no mailbox is the one of the plan'; Do = { $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'another'; Guid = 'another' } }; Row = 'Mailboxes' }
    ) {
        & $Do
        $a = & $script:Test1 @{ No = @(1) }
        $a.Ok | Should -BeFalse
        ($a.Rows | Where-Object State -EQ 'Stop').Name | Should -Contain $Row
    }

    It 'starts for the rest, and names the mailbox of another owner, the dark incident and the lost quarantine' {
        $script:Boxes['a@x.test'] = @{ ExchangeGuid = 'another'; Guid = 'another' }
        $o = New-Incident -With @{ operator = 'op' }
        $null = Add-IncidentEntry -Incident $o -Type PLAN -With @{ plan = 1; file = 'plan-001.jsonl'; sha256 = '0' * 64; quarantine = 'dead@x.test' }
        $null = Add-IncidentEntry -Incident $o -Type INTENT -With @{ action = 'Delete'; plan = 1; run = 1; items = @(1) }
        Close-Incident -Incident $o
        $script:Gone = @('dead@x.test')
        $a = & $script:Test1
        $a.Ok | Should -BeTrue
        $by = & $script:Rows $a
        $by['Mailboxes'] | Should -BeLike 'nothing is erased from 1 mailbox. a@x.test: *'
        $by['Other incidents'] | Should -BeLike "$(Split-Path $o.Path -Leaf): a plan is missing*"
        $by['Former quarantine'] | Should -BeLike 'dead@x.test: *'
        $by['Without a hold'] | Should -BeLike '*An invitation or an entry of a calendar may still leave a copy*'
    }
}

Describe 'What the journal says of an erasing, entry by entry' {
    BeforeEach { Mock Send-EwsBytes { & $script:AnswerCopy $Bytes }; Mock Write-WindowsEvent {}; & $script:NewEraseCase }
    AfterEach { Close-Incident -Incident $script:Case.Incident }
    BeforeAll {
        $script:Put = { param([string]$Type, [string]$Action, [hashtable]$With = @{}) $w = @{ action = $Action; plan = 1; run = $script:Case.Run; items = @(1) }; foreach ($k in $With.Keys) { $w[$k] = $With[$k] }; Add-IncidentEntry -Incident $script:Case.Incident -Type $Type -With $w }
    }

    It 'damage: <Name>' -TestCases @(
        @{ Name = 'an erasing of another plan'; Do = { $script:Case.Run++; & $script:Put 'CONFIRMED' 'Erase' @{ plan = 7 } }; Say = '*erases messages of a plan that has deleted none' }
        @{ Name = 'a deletion confirmed after it'; Do = { & $script:Pick -No 1; $script:Case.Run++; & $script:Put 'CONFIRMED' 'Delete' }; Say = '*goes on with a deletion after its messages were erased' }
        @{ Name = 'a message that was not deleted'; Do = { & $script:Pick -No 9 }; Say = '*erases the message 9, and that was not deleted by this incident' }
        @{ Name = 'an intent of another run'; Do = { & $script:Pick -No 1; & $script:Put 'INTENT' 'Erase' @{ run = 77 } }; Say = '*belongs to an erasing that nobody has confirmed' }
        @{ Name = 'an intent for a message nobody has chosen'; Do = { & $script:Pick -No 1; & $script:Put 'INTENT' 'Erase' @{ items = @(2) } }; Say = '*erases the message 2, which nobody has chosen' }
    ) {
        $null = & $Do
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeLike $Say
    }

    It 'a message that was only found, but was confirmed as deleted, is damage' {
        & $script:Again @{ Unsure = @(1) }
        & $script:Pick -Found 1
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeNullOrEmpty
        & $script:Pick -No 1
        (Get-IncidentStory -Path $script:Case.Incident.Path).Damage | Should -BeLike '*was not deleted by this incident'
    }

    It 'after a restart: whether it was asked for, and when, as it was written' {
        $script:Hook.DeleteItem = { param($Who) if ($Who -like 'b*') { 'ErrorAccessDenied' } }
        & $script:Erase -No 1, 2
        $now = (Get-IncidentStory -Path $script:Case.Incident.Path).Erase.Outcome
        "$($now[1].intent) $($now[2].intent)" | Should -Be 'True False'
        $script:Hook = @{ DeleteItem = { 'silent' } }
        & $script:Erase -No 3
        $script:Hook = @{}
        & $script:Erase -Check
        $at = (Get-IncidentStory -Path $script:Case.Incident.Path).Erase.Outcome[3].at
        $at | Should -Match '\A\d{4}-\d\d-\d\dT[\d:.]+Z\z'
        $at | Should -BeExactly $script:Case.Wipe.Outcome[3].at -Because 'the second look waits five minutes from here'
    }

    It 'the question says how many lay there before the plan, and why Windows gets no entry' {
        & $script:Again @{ Skip = @('{"t":"skipped","mailbox":"a@x.test","itemId":"old","messageId":"<a@x.test>","searchKey":"U0s=","skip":"in Recoverable Items"}') }
        Mock Get-EventLogReason { 'a test' }
        $by = & $script:Rows (& $script:Test1)
        $by['Not of this incident'] | Should -BeLike '1 message that lay in Recoverable Items before the plan is not erased*'
        $by['Windows Event Log'] | Should -BeLike 'not written: a test*'
    }
}

Describe 'What the page says below the state' {
    BeforeAll {
        $script:Zero = { param([hashtable]$With = @{}) $n = [ordered]@{ total = 9; ok = 0; notSaid = 0; notRead = 0; seen = 0; purged = 0; back = 0; gone = 0; failed = 0; unknown = 0; unlooked = 0; notStarted = 0; kept = 0; twin = 0; cannot = 0 }; foreach ($k in $With.Keys) { $n[$k] = $With[$k] }; $n }
        $script:Below = { param([hashtable]$Count = @{}, [hashtable]$With = @{}) $w = @{ Deleted = 9; Quarantine = 'quar@x.test'; Folder = 'F' }; foreach ($k in $With.Keys) { $w[$k] = $With[$k] }; @(Get-EraseDetail -Count (& $script:Zero $Count) @w) }
    }

    It 'a line of its own for <Name>' -TestCases @(
        @{ Name = 'gone without an answer'; Of = @{ notSaid = 1 }; Say = '1 message is gone, but the server did not confirm that this program erased it' }
        @{ Name = 'one from before the incident'; Of = @{ twin = 2 }; Say = '2 messages lie there a second time, deleted by the owner before the incident*users can recover it' }
        @{ Name = 'seen again'; Of = @{ seen = 1 }; Say = '1 message was seen in the mailbox again after the erasing*' }
        @{ Name = 'put back'; Of = @{ back = 2 }; Say = '2 messages were put back into a folder by somebody and not erased*' }
        @{ Name = 'nowhere'; Of = @{ gone = 1 }; Say = '1 message is not in the mailbox any more: purged, or put back and moved to somebody else' }
        @{ Name = 'not erased'; Of = @{ failed = 1 }; Say = '1 message was not erased, the reason is in the list' }
        @{ Name = 'unknown'; Of = @{ unknown = 1 }; Say = 'What became of 1 message is not known: press Check unknown' }
        @{ Name = 'not chosen'; Of = @{ total = 7 }; Say = '2 deleted messages were not chosen and not erased: users may still recover them' }
        @{ Name = 'from before the plan'; With = @{ Before = 1 }; Say = '1 message that lay in Recoverable Items before the plan was not touched: users may still recover it' }
    ) {
        @(& $script:Below | Where-Object { $_ -like $Say }).Count | Should -Be 0
        @(& $script:Below $(if ($Of) { $Of } else { @{} }) $(if ($With) { $With } else { @{} }) | Where-Object { $_ -like $Say }).Count | Should -Be 1
    }

    It 'the state names one that is nowhere' {
        (Get-EraseState -Count (& $script:Zero @{ total = 3; ok = 2; gone = 1; cannot = 2 }) -After ([PSCustomObject]@{ Level = 'Ok'; Text = 'x' }) -Deleted 3).Text | Should -Be 'Partly erased: 2 of 3, 1 not found anywhere'
    }

    It 'the numbers beside it: the rows for what is odd only when it is there' {
        $fact = [PSCustomObject]@{ counts = [PSCustomObject]@{ messages = 9 }; quarantine = 'quar@x.test'; incident = 'INC-2026-0001'; plan = 1 }
        $names = { param([hashtable]$Of = @{}, [hashtable]$With = @{}) @(Get-EraseNumber -Count (& $script:Zero $Of) -Deleted 9 -Fact $fact -Sha256 ('0' * 64) @With) }
        $extra = 'Gone, not confirmed', 'Put back into the mailboxes', 'Mailboxes on hold', 'With single item recovery', 'Hold not known'
        $all = & $names @{ failed = 1 }
        @($all | Where-Object { $_.Name -cin $extra }).Count | Should -Be 0
        "$(($all | Where-Object Name -CEQ 'Not erased').RowLevel)|$(($all | Where-Object Name -CEQ 'Not known').RowLevel)" | Should -Be 'Warning|'
        $all = & $names @{ notSaid = 1; ok = 2 } @{ EraseFact = [PSCustomObject]@{ hold = 1; single = 2; notKnown = 3 }; Restored = [PSCustomObject]@{ ok = 1; there = 1 } }
        $all.Name | Should -Contain 'Gone, not confirmed'
        $all.Name | Should -Contain 'Mailboxes on hold'
        @($all | Where-Object { "$($_.Name)" -like '*not known*' -and $_.Value -eq '3' }).Count | Should -Be 1
        $all.Count | Should -Be ((& $names).Count + 5)
    }

    It 'the list: the odd ones first, an archive is named, and the colour says which to look at' {
        $o = { param($No, $Outcome, $Code, $Kept = 0, $Twin = 0) New-EraseOutcome -No $No -Outcome $Outcome -Code $Code -Place ([PSCustomObject]@{ Error = ''; Kept = $Kept; Twin = $Twin }) }
        $chosen = @{}; foreach ($n in 1..5) { $chosen[$n] = 'OK' }
        $c = New-EraseControl -Chosen $chosen -Outcome @{ 1 = (& $o 1 'OK' ''); 2 = (& $o 2 'OK' '' 1); 3 = (& $o 3 'OK' '' 0 1); 4 = (& $o 4 'OK' $script:EraseNotRead); 5 = (& $o 5 'MOVED OR GONE' $script:ErasePurged) }
        $c.Rows = @(1..5 | ForEach-Object { [PSCustomObject]@{ no = $_; mailbox = 'a@x.test'; folder = '\Inbox'; archive = $_ -eq 1 } })
        $rows = (Get-EraseRow -Control $c).Rows
        "$($rows.No)" | Should -Be '2 3 4 5 1'
        ($rows | ForEach-Object { "$($_.From):$($_.RowLevel)" }) -join '|' | Should -Be '\Inbox:|\Inbox:Warning|\Inbox:Warning|\Inbox:|Archive \Inbox:'
    }
}
