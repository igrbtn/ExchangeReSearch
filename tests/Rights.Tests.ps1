# What Check rights says, and the script that creates the role group

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Settings', 'Ews', 'MailboxSearch', 'Rights', 'Journal', 'Quarantine') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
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
        $script:May = @{ Hierarchy = $true; Contents = $true }
        Mock Read-FolderRight { if ($script:May -is [string]) { throw (New-EwsFailure -Kind Refused -Code $script:May -Text "$script:May text") }; [PSCustomObject]$script:May }
        $script:Ask = { param([hashtable]$More = @{}) $w = @{ Connected = $true; Quarantine = 'q@x.test'; EwsAddress = 'https://a/EWS/Exchange.asmx' }; foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; @(Get-OperatorRight @w) }
        $script:Levels = { param($Rows) @((Get-RightsView -Row $Rows).Line | ForEach-Object { $_.Level }) -join ',' }
        $script:States = { param($Rows) @($Rows | ForEach-Object { $_.State }) -join ',' }
    }
    AfterEach { foreach ($n in 'Get-Mailbox', 'Get-MessageTrackingLog', 'Get-ExchangeServer') { Remove-Item "function:$n" -ErrorAction SilentlyContinue } }

    It 'everything there: five times OK, and the quarantine mailbox was really read' {
        $r = & $script:Ask
        & $script:States $r | Should -Be 'Ok,Ok,Ok,Ok,Ok'
        Should -Invoke Test-EwsAddress -Times 1 -Exactly -ParameterFilter { $Mailbox -eq 'q@x.test' }
        & $script:Levels $r | Should -Be 'Ok,Ok,Ok,Ok,Ok'
        # Two mailboxes prove no more than this, and the address may be another one by now
        $r[0].Text | Should -Match 'Whether it shows all of them is not checked'
        $r[3].Text | Should -BeLike '*q@x.test was opened through https://a/EWS/Exchange.asmx'
    }

    It 'without <Command>: missing, with what does not work and the role' -TestCases @(
        @{ Command = 'Get-Mailbox'; At = 0; Text = 'nothing can be searched in the whole organization. The role View-Only Recipients' }
        @{ Command = 'Get-MessageTrackingLog'; At = 1; Text = 'Delivered to does not work. The role View-Only Recipients' }
        @{ Command = 'Get-ExchangeServer'; At = 2; Text = 'can ask only the connected one. The role ExchangeReSearch Server List' }
    ) {
        Remove-Item "function:$Command"
        $r = (& $script:Ask)[$At]
        "$($r.State) $($r.Text)" | Should -BeLike "Missing no $Command. *$Text*"
        # Only its own line is red
        $want = @('Ok', 'Ok', 'Ok', 'Ok', 'Ok'); $want[$At] = 'Error'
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
        & $script:States (& $script:Ask @{ Connected = $false }) | Should -Be 'Unknown,Unknown,Unknown,Ok,Ok'
        (& $script:Ask @{ Quarantine = '' })[3].Text | Should -BeLike 'no quarantine mailbox is entered*'
        (& $script:Ask @{ EwsAddress = '' })[3].Text | Should -BeLike 'there is no EWS address that works*'
        Should -Invoke Test-EwsAddress -Times 1 -Exactly
        & $script:Levels (& $script:Ask @{ Quarantine = '' }) | Should -Be 'Ok,Ok,Ok,Warning,Warning'
    }
}

Describe 'Writing to the quarantine' {
    BeforeEach { Mock Test-EwsAddress { [PSCustomObject]@{ Ok = $script:Opens; Kind = ''; Code = ''; Text = '' } }; $script:Opens = $true }

    It 'is asked, not tried: <Name>' -TestCases @(
        @{ Name = 'both rights'; May = @{ Hierarchy = $true; Contents = $true }; State = 'Ok'; Text = '*may create folders and messages in q@x.test. Nothing was written*' }
        @{ Name = 'no folders'; May = @{ Hierarchy = $false; Contents = $true }; State = 'Missing'; Text = '*create no folders*nothing can be copied*' }
        @{ Name = 'no messages'; May = @{ Hierarchy = $true; Contents = $false }; State = 'Missing'; Text = '*create no messages*' }
        @{ Name = 'no word about it'; May = @{ Hierarchy = $null; Contents = $true }; State = 'Unknown'; Text = '*did not say*' }
        @{ Name = 'refused'; May = 'ErrorAccessDenied'; State = 'Missing'; Text = 'q@x.test cannot be opened*' }
    ) {
        $script:May = $May
        Mock Read-FolderRight { if ($script:May -is [string]) { throw (New-EwsFailure -Kind Refused -Code $script:May -Text 'no') }; [PSCustomObject]$script:May }
        $r = @(Get-OperatorRight -Connected $false -Quarantine 'q@x.test' -EwsAddress 'https://a/EWS/Exchange.asmx')[4]
        "$($r.Name)|$($r.State)" | Should -Be "Writing to the quarantine|$State"
        $r.Text | Should -BeLike $Text
    }

    It 'a mailbox that does not open is not asked' {
        $script:Opens = $false
        Mock Read-FolderRight { throw 'asked' }
        @(Get-OperatorRight -Connected $false -Quarantine 'q@x.test' -EwsAddress 'https://a/EWS/Exchange.asmx')[4].State | Should -Be 'Unknown'
        Should -Invoke Read-FolderRight -Times 0 -Exactly
    }
}

Describe 'The script that creates the role group' {
    BeforeEach {
        # An Exchange organization with nothing in it. Every call that changes something is noted
        $global:Org = @{ Wider = $false; Groups = @(); Scopes = @(); Roles = @(); Entries = @(); Given = @(); Members = @(); Did = @() }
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
            foreach ($r in $Roles) { $global:Org.Given += [PSCustomObject]@{ RoleAssigneeName = $Name; Role = $r; CustomRecipientWriteScope = $(if ($r -eq 'ApplicationImpersonation') { $CustomRecipientWriteScope }); RecipientOrganizationalUnitScope = ''; Enabled = $true } }
            foreach ($m in $Members) { $global:Org.Members += [PSCustomObject]@{ SamAccountName = ($m -split '\\')[-1]; Name = 'n' } }
        }
        function global:New-ManagementRoleAssignment { [CmdletBinding()] param($Role, $SecurityGroup)
            if (-not $PSBoundParameters.ContainsKey('ErrorAction')) { $ErrorActionPreference = 'Continue' }
            if ($global:Org.Fails -eq 'Assign') { Write-Error 'no right to do that'; return }
            $global:Org.Did += "assign $Role to $SecurityGroup"; $global:Org.Given += [PSCustomObject]@{ RoleAssigneeName = $SecurityGroup; Role = $Role; CustomRecipientWriteScope = ''; RecipientOrganizationalUnitScope = ''; Enabled = $true } }
        function global:Get-ManagementRole { [CmdletBinding()] param() $global:Org.Roles }
        function global:Get-ManagementRoleEntry { [CmdletBinding()] param($Identity)
            if ($Identity -like 'View-Only Configuration\*') { return [PSCustomObject]@{ Name = 'Get-ExchangeServer'; Parameters = @('Domain', 'Identity', 'Status') } }
            $global:Org.Entries | ForEach-Object { [PSCustomObject]$_ } }
        function global:New-ManagementRole { [CmdletBinding()] param($Name, $Parent, $EnabledCmdlets, $Description)
            if (-not $PSBoundParameters.ContainsKey('ErrorAction')) { $ErrorActionPreference = 'Continue' }
            if ($global:Org.Fails -eq 'Create') { Write-Error 'no right to do that'; return }
            $global:Org.Did += "role $Name from $Parent with $($EnabledCmdlets -join '+')"; $global:Org.Roles += [PSCustomObject]@{ Name = $Name; Parent = $Parent }
            $global:Org.Entries = @(foreach ($c in $EnabledCmdlets) { @{ Name = $c; Parameters = @('Domain', 'Identity', 'Status') } }) }
        function global:Remove-ManagementRoleAssignment { [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')] param($Identity)
            if (-not $PSBoundParameters.ContainsKey('ErrorAction')) { $ErrorActionPreference = 'Continue' }
            if ("$($PSBoundParameters.Confirm)" -ne 'False') { throw 'it would ask' }
            if ($global:Org.Fails -eq 'Take') { Write-Error 'no right to do that'; return }
            $global:Org.Did += "take $Identity"; $global:Org.Given = @($global:Org.Given | Where-Object { "$($_.Name)" -ne $Identity }) }
        $script:Small = 'role ExchangeReSearch Server List from View-Only Configuration with Get-ExchangeServer'
        $script:WholeRole = { [PSCustomObject]@{ Name = 'View-Only Configuration-ExchangeReSearch Operators'; RoleAssigneeName = 'ExchangeReSearch Operators'; Role = 'View-Only Configuration'; CustomRecipientWriteScope = ''; RecipientOrganizationalUnitScope = ''; Enabled = $true } }
        # The group as an earlier version of the script made it: two roles, later with the whole third one
        $script:Former = { param([switch]$Whole) $null = & $script:Go @{ Apply = $true }; $global:Org.Roles = @(); $global:Org.Entries = @(); $global:Org.Given = @($global:Org.Given | Where-Object { $_.Role -ne 'ExchangeReSearch Server List' }) + @(if ($Whole) { & $script:WholeRole }); $global:Org.Did = @() }
        $script:Use = @{ OrganizationalUnit = 'Staff'; QuarantineMailbox = 'q@x.test'; Member = 'X\anna' }
        $script:Go = { param([hashtable]$More = @{}) $w = $script:Use.Clone(); foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; (& $script:GroupScript @w) -join "`n" }
        # What it writes before it throws is needed too
        $script:Refused = { param([hashtable]$More = @{}) $w = $script:Use.Clone(); foreach ($k in $More.Keys) { $w[$k] = $More[$k] }; $o = New-Object System.Collections.ArrayList; try { & $script:GroupScript @w | ForEach-Object { $null = $o.Add("$_") } } catch { $null = $o.Add("THROWN $_") }; $o -join "`n" }
    }
    AfterAll {
        foreach ($n in 'Get-RoleGroup', 'Get-ManagementScope', 'Get-ManagementRoleAssignment', 'Get-RoleGroupMember', 'Get-OrganizationalUnit', 'Get-Mailbox', 'New-ManagementScope', 'New-RoleGroup', 'New-ManagementRoleAssignment', 'Remove-ManagementRoleAssignment', 'Get-ManagementRole', 'Get-ManagementRoleEntry', 'New-ManagementRole') { Remove-Item "function:$n" -ErrorAction SilentlyContinue }
        Remove-Variable Org -Scope Global -ErrorAction SilentlyContinue
    }

    It 'without -Apply it shows the plan with the warning and changes nothing' {
        $t = & $script:Go
        $t | Should -Match 'ApplicationImpersonation opens the FULL CONTENT of EVERY mailbox in the scope'
        $t | Should -Match 'also with other programs'
        $t | Should -Match 'ExchangeReSearch Server List the list of Exchange servers, both in the whole\s+organization: the scope does not limit them\.'
        $t | Should -Match "- create the role 'ExchangeReSearch Server List' from 'View-Only Configuration', with Get-ExchangeServer only"
        $t | Should -Match 'Nothing was changed\. Run it again with -Apply'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'with -Apply: the scope and the group with exactly three roles; the second run changes nothing and says so' {
        $null = & $script:Go @{ Apply = $true }
        $global:Org.Did | Should -Be @($script:Small, "scope ExchangeReSearch Operators Scope x.test/Staff RecipientType -eq 'UserMailbox'", "group ExchangeReSearch Operators ApplicationImpersonation+View-Only Recipients+ExchangeReSearch Server List 'ExchangeReSearch Operators Scope' X\anna")
        & $script:Go @{ Apply = $true } | Should -Match 'The group exists with these roles and this scope\. Nothing was changed\.'
        $global:Org.Did.Count | Should -Be 3
    }

    It 'the whole organization only when it is said, and no scope at all is refused' {
        { & $script:GroupScript -Apply } | Should -Throw 'Say which mailboxes*'
        { & $script:GroupScript -WholeOrganization -OrganizationalUnit 'x' -Apply } | Should -Throw 'Use either*'
        $t = (& $script:GroupScript -WholeOrganization -Apply) -join "`n"
        $t | Should -Match 'THE WHOLE ORGANIZATION'
        $global:Org.Did | Should -Be @($script:Small, "group ExchangeReSearch Operators ApplicationImpersonation+View-Only Recipients+ExchangeReSearch Server List '' ")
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
        $global:Org.Did.Count | Should -Be 3
    }

    It 'a group of an earlier version, <Name>: named, and only -Apply changes it, the small role first' -TestCases @(
        @{ Name = 'two roles'; Whole = $false }
        @{ Name = 'with the whole role'; Whole = $true }
    ) {
        & $script:Former -Whole:$Whole
        $kept = $global:Org.Given[0, 1] | ConvertTo-Json
        $t = & $script:Go
        $t | Should -Match "does not have the role 'ExchangeReSearch Server List'"
        $t | Should -Match "- create the role 'ExchangeReSearch Server List' from 'View-Only Configuration', with Get-ExchangeServer only"
        if ($Whole) { $t | Should -Match "THE GROUP HAS THE WHOLE ROLE 'View-Only Configuration'"; $t | Should -Match '- then take the role' }
        else { $t | Should -Not -Match 'WHOLE ROLE|then take' }
        $t | Should -Match 'Nothing was changed\. Run it again with -Apply'
        $global:Org.Did.Count | Should -Be 0
        $t = & $script:Go @{ Apply = $true }
        $t | Should -Match "Added: role 'ExchangeReSearch Server List'"
        $global:Org.Did | Should -Be @(@($script:Small, 'assign ExchangeReSearch Server List to ExchangeReSearch Operators') + @(if ($Whole) { 'take View-Only Configuration-ExchangeReSearch Operators' }))
        $global:Org.Given[0, 1] | ConvertTo-Json | Should -Be $kept
        @($global:Org.Given | ForEach-Object { $_.Role }) | Should -Be @('ApplicationImpersonation', 'View-Only Recipients', 'ExchangeReSearch Server List')
        $n = $global:Org.Did.Count
        & $script:Go @{ Apply = $true } | Should -Match 'The group exists with these roles and this scope\. Nothing was changed\.'
        $global:Org.Did.Count | Should -Be $n
    }

    It 'a group that has both roles, because a step failed: only the whole one is taken away' {
        $null = & $script:Go @{ Apply = $true }
        $global:Org.Given += & $script:WholeRole
        $global:Org.Did = @()
        & $script:Go | Should -Not -Match 'does not have the role|- add the role|- create the role'
        & $script:Go @{ Apply = $true } | Should -Match "Taken from the group: role 'View-Only Configuration'"
        $global:Org.Did | Should -Be 'take View-Only Configuration-ExchangeReSearch Operators'
    }

    It 'a group of an earlier version and another difference: all are named, nothing is changed' {
        & $script:Former -Whole
        $global:Org.Given[0].CustomRecipientWriteScope = ''
        $t = & $script:Refused @{ Apply = $true }
        $t | Should -Match 'is for the whole organization, not for scope'
        $t | Should -Match "does not have the role 'ExchangeReSearch Server List'"
        $t | Should -Match "has the whole role 'View-Only Configuration'"
        $t | Should -Match 'THROWN Nothing was changed'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'a role of this name that is different is reported and not rewritten: <Name>' -TestCases @(
        @{ Name = 'more commands'; Do = { $global:Org.Entries += @{ Name = 'Retry-Queue'; Parameters = @('Identity') } }; Say = "role 'ExchangeReSearch Server List' also has Retry-Queue" }
        @{ Name = 'without the command'; Do = { $global:Org.Entries = @() }; Say = "role 'ExchangeReSearch Server List' does not have Get-ExchangeServer" }
        @{ Name = 'fewer parameters'; Do = { $global:Org.Entries[0].Parameters = @('Identity') }; Say = "lacks the parameters Domain, Status" }
        @{ Name = 'made from another role'; Do = { $global:Org.Roles[0].Parent = 'Organization Configuration' }; Say = "is made from 'Organization Configuration', not from 'View-Only Configuration'" }
    ) {
        & $script:Former -Whole
        $null = New-ManagementRole -Name 'ExchangeReSearch Server List' -Parent 'View-Only Configuration' -EnabledCmdlets 'Get-ExchangeServer' -ErrorAction Stop
        $global:Org.Did = @()
        & $Do
        $t = & $script:Refused @{ Apply = $true }
        $t | Should -Match ([regex]::Escape($Say))
        $t | Should -Match 'THROWN Nothing was changed'
        $global:Org.Did.Count | Should -Be 0
        # No group yet: it would get the wrong role
        $global:Org.Groups = @(); $global:Org.Given = @()
        & $script:Refused @{ Apply = $true } | Should -Match 'THROWN Nothing was changed'
        $global:Org.Did.Count | Should -Be 0
    }

    It 'the right role that is there is used and not created again' {
        $null = New-ManagementRole -Name 'ExchangeReSearch Server List' -Parent 'View-Only Configuration' -EnabledCmdlets 'Get-ExchangeServer' -ErrorAction Stop
        $global:Org.Did = @()
        & $script:Go | Should -Not -Match 'create the role ''ExchangeReSearch'
        $null = & $script:Go @{ Apply = $true }
        $global:Org.Did -join '|' | Should -Not -Match 'role ExchangeReSearch Server List from'
        $global:Org.Did.Count | Should -Be 2
    }

    It 'a step that fails is not called done, and the whole role stays: <Step>' -TestCases @(@{ Step = 'Create' }, @{ Step = 'Assign' }) {
        & $script:Former -Whole
        $global:Org.Fails = $Step
        $t = & $script:Refused @{ Apply = $true } 2>&1
        "$t" | Should -Match 'THROWN .*no right to do that'
        "$t" | Should -Not -Match 'Added|Taken'
        "$($global:Org.Did)" | Should -Not -Match 'take'
        @($global:Org.Given | ForEach-Object { $_.Role }) | Should -Contain 'View-Only Configuration'
    }

    It 'a whole role that could not be taken away is not called taken' {
        & $script:Former -Whole
        $global:Org.Fails = 'Take'
        $t = & $script:Refused @{ Apply = $true } 2>&1
        "$t" | Should -Match 'THROWN .*no right to do that'
        "$t" | Should -Not -Match 'Taken'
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
        $global:Org.Did.Count | Should -Be 3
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
        $global:Org.Did.Count | Should -Be 3
    }

    It 'members of an existing group are named, not added' {
        $null = & $script:Go @{ Apply = $true }
        & $script:Go @{ Apply = $true; Member = 'X\anna,X\boris' } | Should -Match 'Not in the group: X\\boris\. This script does not change the members'
        $global:Org.Did.Count | Should -Be 3
    }

    It 'a scope that was not created is no scope: no group without it' {
        $global:Org.ScopeFails = $true
        $t = & $script:Refused @{ Apply = $true } 2>&1
        "$t" | Should -Match 'THROWN .*no right to do that'
        "$t" | Should -Not -Match 'Created: (management scope|role group)'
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
