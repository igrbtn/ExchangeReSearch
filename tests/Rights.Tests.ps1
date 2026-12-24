# What Check rights says, and the script that creates the role group

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Settings', 'Ews', 'MailboxSearch', 'Rights') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    $script:GroupScript = Join-Path $script:RepoRoot 'scripts/New-OperatorRoleGroup.ps1'
}

Describe 'Check rights' {
    BeforeEach {
        # The commands a session gives; a test takes one away
        function global:Get-Mailbox { [CmdletBinding()] param($Identity, $ResultSize) if ($script:BoxFails) { throw $script:BoxFails }; foreach ($i in 1..$(if ($Identity) { 1 } else { $script:BoxCount })) { [PSCustomObject]@{ PrimarySmtpAddress = 'q@x.test'; ArchiveGuid = [guid]::Empty } } }
        function global:Get-MessageTrackingLog {}
        function global:Get-ExchangeServer {}
        $script:BoxCount = 2; $script:BoxFails = ''
        $script:Read = @{ Ok = $true; Kind = ''; Code = ''; Text = '' }
        Mock Test-EwsAddress { [PSCustomObject]$script:Read }
        $script:Ask = { param([hashtable]$More = @{}) $w = @{ Connected = $true; Quarantine = 'q@x.test'; EwsAddress = 'https://a/EWS/Exchange.asmx' }; foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; @(Get-OperatorRight @w) }
        $script:Levels = { param($Rows) @((Get-RightsView -Row $Rows).Line | ForEach-Object { $_.Level }) -join ',' }
        $script:States = { param($Rows) @($Rows | ForEach-Object { $_.State }) -join ',' }
    }
    AfterEach { foreach ($n in 'Get-Mailbox', 'Get-MessageTrackingLog', 'Get-ExchangeServer') { Remove-Item "function:$n" -ErrorAction SilentlyContinue } }

    It 'everything there: four times OK, and the quarantine mailbox was really read' {
        $r = & $script:Ask
        & $script:States $r | Should -Be 'Ok,Ok,Ok,Ok'
        Should -Invoke Test-EwsAddress -Times 1 -Exactly -ParameterFilter { $Mailbox -eq 'q@x.test' }
        & $script:Levels $r | Should -Be 'Ok,Ok,Ok,Ok'
        # Two mailboxes prove no more than this, and the address may be another one by now
        $r[0].Text | Should -Match 'Whether it shows all of them is not checked'
        $r[3].Text | Should -BeLike '*q@x.test was opened through https://a/EWS/Exchange.asmx.*'
    }

    It 'without <Command>: missing, with what does not work and the role' -TestCases @(
        @{ Command = 'Get-Mailbox'; At = 0; Text = 'nothing can be searched in the whole organization. The role View-Only Recipients' }
        @{ Command = 'Get-MessageTrackingLog'; At = 1; Text = 'Delivered to does not work. The role View-Only Recipients' }
        @{ Command = 'Get-ExchangeServer'; At = 2; Text = 'can ask only the connected one. The role View-Only Configuration' }
    ) {
        Remove-Item "function:$Command"
        $r = (& $script:Ask)[$At]
        "$($r.State) $($r.Text)" | Should -BeLike "Missing no $Command. *$Text*"
        # Only its own line is red
        $want = @('Ok', 'Ok', 'Ok', 'Ok'); $want[$At] = 'Error'
        & $script:Levels (& $script:Ask) | Should -Be ($want -join ',')
    }

    It 'Get-Mailbox that shows only the own mailbox is no right: every account has that' {
        $script:BoxCount = 1
        "$((& $script:Ask)[0].State) $((& $script:Ask)[0].Text)" | Should -BeLike 'Missing Get-Mailbox shows no mailbox but the own one*'
    }

    It 'a command that fails is not checked, neither there nor missing' {
        $script:BoxFails = 'the server is busy'
        "$((& $script:Ask)[0].State) $((& $script:Ask)[0].Text)" | Should -BeLike 'Unknown Get-Mailbox failed: the server is busy'
    }

    It 'the quarantine mailbox: <Code> <Kind> is <State>' -TestCases @(
        @{ Code = 'ErrorImpersonateUserDenied'; Kind = 'Refused'; State = 'Missing'; Text = '*The role ApplicationImpersonation gives it, and the quarantine mailbox must be in its scope.' }
        @{ Code = 'ErrorNonExistentMailbox'; Kind = 'NoMailbox'; State = 'Unknown'; Text = 'https://a/EWS/Exchange.asmx has no mailbox q@x.test*' }
        @{ Code = ''; Kind = 'TimedOut'; State = 'Unknown'; Text = 'https://a/EWS/Exchange.asmx: did not answer' }
    ) {
        $script:Read = @{ Ok = $false; Kind = $Kind; Code = $Code; Text = 'did not answer' }
        $r = (& $script:Ask)[3]
        $r.State | Should -Be $State
        $r.Text | Should -BeLike $Text
    }

    It 'what cannot be tried says why, and nothing is called good' {
        & $script:States (& $script:Ask @{ Connected = $false }) | Should -Be 'Unknown,Unknown,Unknown,Ok'
        (& $script:Ask @{ Quarantine = '' })[3].Text | Should -BeLike 'no quarantine mailbox is entered*'
        (& $script:Ask @{ EwsAddress = '' })[3].Text | Should -BeLike 'there is no EWS address that works*'
        Should -Invoke Test-EwsAddress -Times 1 -Exactly
        & $script:Levels (& $script:Ask @{ Quarantine = '' }) | Should -Be 'Ok,Ok,Ok,Warning'
    }
}

Describe 'The script that creates the role group' {
    BeforeEach {
        # An Exchange organization with nothing in it. Every call that changes something is noted
        $global:Org = @{ Wider = $false; Groups = @(); Scopes = @(); Given = @(); Members = @(); Did = @() }
        function global:Get-RoleGroup { [CmdletBinding()] param() $global:Org.Groups }
        function global:Get-ManagementScope { [CmdletBinding()] param() $global:Org.Scopes }
        function global:Get-ManagementRoleAssignment { [CmdletBinding()] param($RoleAssignee) $global:Org.Given }
        function global:Get-RoleGroupMember { [CmdletBinding()] param($Identity, $ResultSize) $global:Org.Members }
        function global:Get-OrganizationalUnit { [CmdletBinding()] param($Identity) [PSCustomObject]@{ CanonicalName = 'x.test/Staff' } }
        function global:Get-Mailbox { [CmdletBinding()] param($ResultSize, $OrganizationalUnit, $Filter) foreach ($a in @('q@x.test') + @(if ($global:Org.Wider -and $Filter -like '(*') { 'boss@x.test', 'hr@x.test' })) { [PSCustomObject]@{ PrimarySmtpAddress = $a } } }
        function global:New-ManagementScope { [CmdletBinding()] param($Name, $RecipientRoot, $RecipientRestrictionFilter)
            # Like a command of a remote session: it does not see the preference of the script
            if (-not $PSBoundParameters.ContainsKey('ErrorAction')) { $ErrorActionPreference = 'Continue' }
            if ($global:Org.ScopeFails) { Write-Error 'no right to do that'; return }
            $global:Org.Did += "scope $Name $RecipientRoot $RecipientRestrictionFilter"; $global:Org.Scopes += [PSCustomObject]@{ Name = $Name; RecipientRoot = $RecipientRoot; RecipientFilter = "($RecipientRestrictionFilter)" } }
        function global:New-RoleGroup {
            [CmdletBinding()] param($Name, $Roles, $CustomRecipientWriteScope, $Members, $Description)
            $global:Org.Did += "group $Name $($Roles -join '+') '$CustomRecipientWriteScope' $($Members -join '+')"
            $global:Org.Groups += [PSCustomObject]@{ Name = $Name }
            foreach ($r in $Roles) { $global:Org.Given += [PSCustomObject]@{ RoleAssigneeName = $Name; Role = $r; CustomRecipientWriteScope = $(if ($r -notlike 'View-Only*') { $CustomRecipientWriteScope }); RecipientOrganizationalUnitScope = ''; Enabled = $true } }
            foreach ($m in $Members) { $global:Org.Members += [PSCustomObject]@{ SamAccountName = ($m -split '\\')[-1]; Name = 'n' } }
        }
        function global:New-ManagementRoleAssignment { [CmdletBinding()] param($Role, $SecurityGroup)
            if (-not $PSBoundParameters.ContainsKey('ErrorAction')) { $ErrorActionPreference = 'Continue' }
            if ($global:Org.RoleFails) { Write-Error 'no right to do that'; return }
            $global:Org.Did += "role $Role to $SecurityGroup"; $global:Org.Given += [PSCustomObject]@{ RoleAssigneeName = $SecurityGroup; Role = $Role; CustomRecipientWriteScope = ''; RecipientOrganizationalUnitScope = ''; Enabled = $true } }
        # The group as the first version of the script made it
        $script:Former = { $null = & $script:Go @{ Apply = $true }; $global:Org.Given = @($global:Org.Given | Where-Object { $_.Role -ne 'View-Only Configuration' }); $global:Org.Did = @() }
        $script:Use = @{ OrganizationalUnit = 'Staff'; QuarantineMailbox = 'q@x.test'; Member = 'X\anna' }
        $script:Go = { param([hashtable]$More = @{}) $w = $script:Use.Clone(); foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; (& $script:GroupScript @w) -join "`n" }
        # What it writes before it throws is needed too
        $script:Refused = { param([hashtable]$More = @{}) $w = $script:Use.Clone(); foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; $o = New-Object System.Collections.ArrayList; try { & $script:GroupScript @w | ForEach-Object { $null = $o.Add("$_") } } catch { $null = $o.Add("THROWN $_") }; $o -join "`n" }
    }
    AfterAll {
        foreach ($n in 'Get-RoleGroup', 'Get-ManagementScope', 'Get-ManagementRoleAssignment', 'Get-RoleGroupMember', 'Get-OrganizationalUnit', 'Get-Mailbox', 'New-ManagementScope', 'New-RoleGroup', 'New-ManagementRoleAssignment') { Remove-Item "function:$n" -ErrorAction SilentlyContinue }
        Remove-Variable Org -Scope Global -ErrorAction SilentlyContinue
    }

    It 'without -Apply it shows the plan with the warning and changes nothing' {
        $t = & $script:Go
        $t | Should -Match 'ApplicationImpersonation opens the FULL CONTENT of EVERY mailbox in the scope'
        $t | Should -Match 'also with other programs'
        $t | Should -Match 'View-Only Configuration the settings of Exchange, both in the whole\s+organization: the scope does not limit them\. The second one also contains Retry-Queue, Resume-Queue and Set-ServerMonitor'
        $t | Should -Match 'Nothing was changed\. Run it again with -Apply'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'with -Apply: the scope and the group with exactly three roles; the second run changes nothing and says so' {
        $null = & $script:Go @{ Apply = $true }
        $global:Org.Did | Should -Be @("scope ExchangeReSearch Operators Scope x.test/Staff RecipientType -eq 'UserMailbox'", "group ExchangeReSearch Operators ApplicationImpersonation+View-Only Recipients+View-Only Configuration 'ExchangeReSearch Operators Scope' X\anna")
        & $script:Go @{ Apply = $true } | Should -Match 'The group exists with these roles and this scope\. Nothing was changed\.'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'the whole organization only when it is said, and no scope at all is refused' {
        { & $script:GroupScript -Apply } | Should -Throw 'Say which mailboxes*'
        { & $script:GroupScript -WholeOrganization -OrganizationalUnit 'x' -Apply } | Should -Throw 'Use either*'
        $t = (& $script:GroupScript -WholeOrganization -Apply) -join "`n"
        $t | Should -Match 'THE WHOLE ORGANIZATION'
        $global:Org.Did | Should -Be "group ExchangeReSearch Operators ApplicationImpersonation+View-Only Recipients+View-Only Configuration '' "
    }

    It 'what exists and is different is reported and left alone: <Name>' -TestCases @(
        @{ Name = 'one role more'; Do = { $global:Org.Given += [PSCustomObject]@{ RoleAssigneeName = 'ExchangeReSearch Operators'; Role = 'Mailbox Import Export'; CustomRecipientWriteScope = ''; Enabled = $true } }; Say = "also has the role 'Mailbox Import Export'" }
        @{ Name = 'one role less'; Do = { $global:Org.Given = @($global:Org.Given[0, 2]) }; Say = "does not have the role 'View-Only Recipients'" }
        @{ Name = 'a role for all mailboxes'; Do = { $global:Org.Given[0].CustomRecipientWriteScope = '' }; Say = "role 'ApplicationImpersonation' of the group is for the whole organization, not for scope" }
        @{ Name = 'a role for another OU'; Do = { $global:Org.Given[0].CustomRecipientWriteScope = ''; $global:Org.Given[0].RecipientOrganizationalUnitScope = 'x.test/All' }; Say = "is for the OU 'x.test/All', not for scope" }
        @{ Name = 'another OU in the scope'; Do = { $global:Org.Scopes[0].RecipientRoot = 'x.test' }; Say = "has the OU 'x.test', not 'x.test/Staff'" }
        @{ Name = 'another filter in the scope'; Do = { $global:Org.Scopes[0].RecipientFilter = 'Name -like "*"' }; Say = 'has the filter' }
        @{ Name = 'the same words in other brackets'; Filter = "Department -eq 'IT' -or (Department -eq 'HR' -and Company -eq 'X')"; Do = { $global:Org.Scopes[0].RecipientFilter = "(Department -eq 'IT' -or Department -eq 'HR') -and Company -eq 'X'" }; Say = 'has the filter' }
        @{ Name = 'a -not that is gone'; Filter = "-not (CustomAttribute1 -eq 'VIP')"; Do = { $global:Org.Scopes[0].RecipientFilter = "CustomAttribute1 -eq 'VIP'" }; Say = 'has the filter' }
        @{ Name = 'a space inside a value'; Filter = "CustomAttribute1 -ne 'VIP 1'"; Do = { $global:Org.Scopes[0].RecipientFilter = "CustomAttribute1 -ne 'VIP1'" }; Say = 'has the filter' }
        @{ Name = 'other mailboxes by the same filter'; Do = { $global:Org.Wider = $true }; Say = "opens 3 mailboxes, not 1: 2 more (boss@x.test, hr@x.test), 0 missing" }
        @{ Name = 'the right to give a role to others'; Do = { $a = $global:Org.Given[0].PSObject.Copy(); $a | Add-Member -NotePropertyName RoleAssignmentDelegationType -NotePropertyValue 'DelegatingOrgWide'; $global:Org.Given += $a }; Say = "may give the role 'ApplicationImpersonation' to others (DelegatingOrgWide)" }
        @{ Name = 'a role that is only there to give it to others'; Do = { $global:Org.Given[1] | Add-Member -NotePropertyName RoleAssignmentDelegationType -NotePropertyValue 'Delegating' }; Say = "does not have the role 'View-Only Recipients'" }
        @{ Name = 'a role that is switched off'; Do = { $global:Org.Given[1].Enabled = $false }; Say = 'is switched off' }
    ) {
        $more = @{ Apply = $true }
        if ($Filter) { $more.RecipientFilter = $Filter }
        $null = & $script:Go $more
        & $Do
        $t = & $script:Refused $more
        $t | Should -Match ([regex]::Escape($Say))
        $t | Should -Match 'THROWN Nothing was changed'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'a group with the two former roles: the missing one is named, and only -Apply adds it, and only it' {
        & $script:Former
        $before = $global:Org.Given | ConvertTo-Json
        $t = & $script:Go
        $t | Should -Match "does not have the role 'View-Only Configuration'"
        $t | Should -Match 'Nothing was changed\. Run it again with -Apply'
        $global:Org.Did.Count | Should -Be 0
        & $script:Go @{ Apply = $true } | Should -Match "Added: role 'View-Only Configuration'"
        $global:Org.Did | Should -Be 'role View-Only Configuration to ExchangeReSearch Operators'
        $global:Org.Given[0, 1] | ConvertTo-Json | Should -Be $before
        & $script:Go @{ Apply = $true } | Should -Match 'The group exists with these roles and this scope\. Nothing was changed\.'
        $global:Org.Did.Count | Should -Be 1
    }

    It 'a group with the two former roles and another difference: both are named, nothing is added' {
        & $script:Former
        $global:Org.Given[0].CustomRecipientWriteScope = ''
        $t = & $script:Refused @{ Apply = $true }
        $t | Should -Match 'is for the whole organization, not for scope'
        $t | Should -Match "does not have the role 'View-Only Configuration'"
        $t | Should -Match 'THROWN Nothing was changed'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'a role that was not added is not called added' {
        & $script:Former
        $global:Org.RoleFails = $true
        $t = & $script:Refused @{ Apply = $true } 2>&1
        "$t" | Should -Match 'THROWN .*no right to do that'
        "$t" | Should -Not -Match 'Added'
    }

    It 'a filter that Exchange has written in its own way is the same one: <In>' -TestCases @(
        # As Exchange 2019 of the lab gives them back
        @{ In = "Department -eq 'IT' -and Company -eq 'X' -and City -eq 'T'"; Out = "((((Department -eq 'IT') -and (Company -eq 'X'))) -and (City -eq 'T'))" }
        @{ In = "(Department -eq 'IT' -or Department -eq 'HR') -and Company -eq 'X'"; Out = "((((Department -eq 'IT') -or (Department -eq 'HR'))) -and (Company -eq 'X'))" }
        @{ In = "Department -eq 'IT' -or Department -eq 'HR' -and Company -eq 'X'"; Out = "((Department -eq 'IT') -or (((Department -eq 'HR') -and (Company -eq 'X'))))" }
        @{ In = "-not (CustomAttribute1 -eq `"VIP`")  -and company -like 'O''Neil (*'"; Out = "((-not(CustomAttribute1 -eq 'VIP')) -and (Company -like 'O''Neil (*'))" }
    ) {
        $w = @{ Apply = $true; RecipientFilter = $In }
        $null = & $script:Go $w
        $global:Org.Scopes[0].RecipientFilter = $Out
        & $script:Go $w | Should -Match 'Nothing was changed\.'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'spaces alone are no scope' {
        { & $script:GroupScript -RecipientFilter ' ' -Apply } | Should -Throw 'Say which mailboxes*'
        { & $script:GroupScript -OrganizationalUnit ' ' -Apply } | Should -Throw 'Say which mailboxes*'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'who is in the group is listed, and who was not named stands out' {
        $null = & $script:Go @{ Apply = $true }
        & $script:Go | Should -Not -Match 'NOT NAMED'
        $global:Org.Members += [PSCustomObject]@{ SamAccountName = 'mallory'; Name = 'Mallory' }
        $t = & $script:Go
        $t | Should -Match 'Members of the group now: n, Mallory'
        $t | Should -Match 'NOT NAMED WITH -Member, but in the group: Mallory\. They can open every mailbox of the scope'
        $t | Should -Match 'The group exists with these roles and this scope, but with other members\. Nothing was changed'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'members of an existing group are named, not added' {
        $null = & $script:Go @{ Apply = $true }
        & $script:Go @{ Apply = $true; Member = 'X\anna,X\boris' } | Should -Match 'Not in the group: X\\boris\. This script does not change the members'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'a scope that was not created is no scope: no group without it' {
        $global:Org.ScopeFails = $true
        $t = & $script:Refused @{ Apply = $true } 2>&1
        "$t" | Should -Match 'THROWN .*no right to do that'
        "$t" | Should -Not -Match 'Created'
        $global:Org.Groups.Count | Should -Be 0
    }

    It 'a quarantine mailbox outside the scope stops it before anything is created' {
        & $script:Refused @{ Apply = $true; QuarantineMailbox = 'other@x.test' } | Should -Match 'THROWN The quarantine mailbox other@x.test is not in the scope'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'without the commands of an administrator it says what to do' {
        Remove-Item function:New-RoleGroup
        & $script:Refused | Should -Match 'THROWN These commands are missing: New-RoleGroup'
    }
}
