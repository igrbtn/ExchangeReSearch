#Requires -Version 5.1
<#
.SYNOPSIS
    Create the role group of the operators of ExchangeReSearch. Without -Apply it only shows
    what it would do.
.DESCRIPTION
    The group gets three roles, ApplicationImpersonation, View-Only Recipients and
    ExchangeReSearch Server List, and a management scope: the mailboxes the operators may
    open. The third role is created by this script. It is made from View-Only Configuration
    and has one command, Get-ExchangeServer.

    READ THIS FIRST. ApplicationImpersonation lets every member open the full content of
    every mailbox in the scope and change it, not only with ExchangeReSearch but with any
    program that speaks EWS, and the owner of the mailbox does not notice. Keep the scope
    and the list of members as small as the work allows. View-Only Recipients reads the
    properties of all mailboxes of the organization, ExchangeReSearch Server List the list
    of Exchange servers; the scope limits neither.

    A group of an earlier version has the whole role View-Only Configuration, which also
    contains Retry-Queue, Resume-Queue and Set-ServerMonitor, or no such role at all. The
    script names it, and with -Apply gives the group the small role and then takes the whole
    one away. Nothing else that exists is changed: a role, a group or a scope of this name
    that is different is reported and the script stops. A second run with the same values
    changes nothing.

    Run it with an account that may manage roles (Organization Management), in the Exchange
    Management Shell or with -Server from any computer of the domain.
.PARAMETER OrganizationalUnit
    The scope is every mailbox in this OU and below it. Can be used with -RecipientFilter.
.PARAMETER RecipientFilter
    The scope is every mailbox this filter matches, for example "CustomAttribute1 -ne 'VIP'".
.PARAMETER WholeOrganization
    The scope is every mailbox there is. Has to be said, it is never assumed.
.PARAMETER QuarantineMailbox
    Address of the quarantine mailbox, to check that it is in the scope: it has to be.
.PARAMETER Member
    Accounts to put into a new group. The members of an existing group are not changed.
.PARAMETER Server
    Exchange server to connect to. Without it the commands of the current session are used.
.PARAMETER Apply
    Do it.
.EXAMPLE
    .\New-OperatorRoleGroup.ps1 -Server ex01.contoso.com -OrganizationalUnit contoso.com/Staff -QuarantineMailbox quarantine@contoso.com -Member CONTOSO\anna
    Shows what would be created.
.EXAMPLE
    .\New-OperatorRoleGroup.ps1 -Server ex01.contoso.com -WholeOrganization -Member CONTOSO\anna -Apply
#>
[CmdletBinding()]
param(
    [string]$Server,
    [string]$OrganizationalUnit,
    [string]$RecipientFilter,
    [switch]$WholeOrganization,
    [string]$QuarantineMailbox,
    [string[]]$Member = @(),
    [ValidateNotNullOrEmpty()][string]$GroupName = 'ExchangeReSearch Operators',
    [ValidateNotNullOrEmpty()][string]$ScopeName = 'ExchangeReSearch Operators Scope',
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'
# The commands of a remote session do not see the preference above: each is told
$stop = @{ ErrorAction = 'Stop' }
# The only role that is added to a group that exists: earlier versions gave it the whole one or none
$laterRole = 'ExchangeReSearch Server List'
$wholeRole = 'View-Only Configuration'
$laterCommand = 'Get-ExchangeServer'
$roles = @('ApplicationImpersonation', 'View-Only Recipients', $laterRole)
$commands = @('Get-RoleGroup', 'New-RoleGroup', 'Get-RoleGroupMember', 'Get-ManagementRoleAssignment', 'New-ManagementRoleAssignment', 'Remove-ManagementRoleAssignment', 'Get-ManagementRole', 'New-ManagementRole', 'Get-ManagementRoleEntry', 'Get-ManagementScope', 'New-ManagementScope', 'Get-OrganizationalUnit', 'Get-Mailbox')
$Member = @($Member | ForEach-Object { "$_" -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# Exchange gives a filter back with brackets around every part. To compare two of them they are
# taken apart: -not before -and before -or, as Exchange does it. Which part stands in which
# bracket decides who is in the scope, so nothing else about them is ignored.
function Read-FilterPart {
    param([hashtable]$At, [string]$Joint)
    if ($Joint) {
        # Parts joined by -or, each of them parts joined by -and
        $parts = @(Read-FilterPart $At $(if ($Joint -eq '-or') { '-and' } else { '' }))
        while ($At.Tokens[$At.I] -eq $Joint) { $At.I++; $parts += Read-FilterPart $At $(if ($Joint -eq '-or') { '-and' } else { '' }) }
        if ($parts.Count -eq 1) { return $parts[0] }
        # (A and B) and C is A and B and C
        $flat = foreach ($p in $parts) { if ($p.Joint -eq $Joint) { $p.Parts } else { $p.Text } }
        return @{ Joint = $Joint; Parts = @($flat); Text = "[$($flat -join " $Joint ")]" }
    }
    $token = $At.Tokens[$At.I]
    if ($token -eq '(') {
        $At.I++
        $in = Read-FilterPart $At '-or'
        if ($At.Tokens[$At.I] -ne ')') { throw 'bracket' }
        $At.I++
        return $in
    }
    if ($token -eq '-not' -and $At.Tokens[$At.I + 1] -eq '(') { $At.I++; return @{ Joint = ''; Text = "not[$((Read-FilterPart $At '').Text)]" } }
    $words = @(while ($At.I -lt $At.Tokens.Count -and $At.Tokens[$At.I] -notin '(', ')', '-and', '-or') { $At.Tokens[$At.I]; $At.I++ })
    if (-not $words) { throw 'nothing' }
    @{ Joint = ''; Text = $words -join ' ' }
}

function Get-FilterText {
    # One text for all ways to write the same filter. One that cannot be taken apart stays as it is
    param([string]$Text)
    $form = "'(?:[^']|'')*'|`"(?:[^`"]|`"`")*`"|[()]|[^\s()'`"]+"
    if (($Text -replace $form).Trim()) { return $Text }
    $tokens = @(foreach ($m in [regex]::Matches($Text, $form)) {
        $t = $m.Value
        # A value keeps its case and its spaces
        if ($t[0] -eq [char]39) { $t } elseif ($t -match '^"([^''"$`]*)"$') { "'$($Matches[1])'" } elseif ($t[0] -eq [char]34) { $t } else { $t.ToLowerInvariant() }
    })
    $at = @{ Tokens = $tokens; I = 0 }
    try { $all = Read-FilterPart $at '-or' } catch { return $Text }
    if ($at.I -lt $tokens.Count) { return $Text }
    $all.Text
}

function New-ServerListRole {
    # In one call: taking commands out of a whole copy afterwards could stop half way
    $null = New-ManagementRole -Name $laterRole -Parent $wholeRole -EnabledCmdlets $laterCommand -Description 'Operators of ExchangeReSearch: the list of Exchange servers and nothing else.' @stop
    "Created: role '$laterRole' with $laterCommand"
}

$OrganizationalUnit = "$OrganizationalUnit".Trim()
$RecipientFilter = "$RecipientFilter".Trim()
if ($WholeOrganization -and ($OrganizationalUnit -or $RecipientFilter)) { throw 'Use either -WholeOrganization or -OrganizationalUnit and -RecipientFilter.' }
if (-not ($WholeOrganization -or $OrganizationalUnit -or $RecipientFilter)) { throw 'Say which mailboxes the operators may open: -OrganizationalUnit, -RecipientFilter or -WholeOrganization.' }

$session = $null
$module = $null
try {
    if ($Server) {
        if ($Server -notmatch '\A[A-Za-z0-9_.-]+\z') { throw "'$Server' is not a server name." }
        $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$Server/PowerShell/" -Authentication Kerberos
        $module = Import-PSSession -Session $session -CommandName $commands -DisableNameChecking -AllowClobber
    }
    $lacking = @($commands | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) })
    if ($lacking) { throw "These commands are missing: $($lacking -join ', '). Run this in the Exchange Management Shell or with -Server, with an account that may manage roles." }

    'WARNING. The role ApplicationImpersonation opens the FULL CONTENT of EVERY mailbox in the scope to every member of this group,'
    'for reading and for changing, also with other programs than ExchangeReSearch, and the owner of the mailbox does not notice.'
    "View-Only Recipients reads the properties of all mailboxes and $laterRole the list of Exchange servers, both in the whole"
    'organization: the scope does not limit them.'
    ''

    # --- What is wanted ---
    $root = ''
    $filter = ''
    $find = @{ ResultSize = 'Unlimited' }
    if (-not $WholeOrganization) {
        $filter = if ($RecipientFilter) { $RecipientFilter } else { "RecipientType -eq 'UserMailbox'" }
        if ($OrganizationalUnit) {
            $unit = @(Get-OrganizationalUnit -Identity $OrganizationalUnit @stop)
            if ($unit.Count -ne 1) { throw "'$OrganizationalUnit' is the name of $($unit.Count) OUs. Give the full name, such as contoso.com/Staff." }
            $root = "$($unit[0].CanonicalName)"
            $find.OrganizationalUnit = $root
        }
        $find.Filter = $filter
    }
    $inside = @(Get-Mailbox @find @stop -WarningAction SilentlyContinue | ForEach-Object { "$($_.PrimarySmtpAddress)" })
    "Group:   $GroupName"
    "Roles:   $($roles -join ', ')"
    if ($WholeOrganization) { 'Scope:   THE WHOLE ORGANIZATION' }
    else { "Scope:   $ScopeName - $(if ($root) { "OU $root, " })filter $filter" }
    "         $($inside.Count) mailboxes now"
    "Members: $(if ($Member) { $Member -join ', ' } else { 'none' })"
    if (-not $QuarantineMailbox) { 'Quarantine mailbox: not given, so it was not checked. It has to be in the scope.' }
    elseif ($inside -contains $QuarantineMailbox) { "Quarantine mailbox: $QuarantineMailbox is in the scope" }
    else { throw "The quarantine mailbox $QuarantineMailbox is not in the scope: nothing could be copied to it. Nothing was changed." }
    ''

    # --- What is there ---
    $different = @()
    $scope = if (-not $WholeOrganization) { @(Get-ManagementScope @stop | Where-Object { "$($_.Name)" -eq $ScopeName })[0] }
    if ($scope) {
        if ("$($scope.RecipientRoot)" -ne $root) { $different += "scope '$ScopeName' has the OU '$($scope.RecipientRoot)', not '$root'" }
        if ((Get-FilterText $scope.RecipientFilter) -cne (Get-FilterText $filter)) { $different += "scope '$ScopeName' has the filter '$($scope.RecipientFilter)', not '$filter'" }
        # What counts in the end: the mailboxes that the scope that is there lets in
        $of = @{ ResultSize = 'Unlimited' }
        if ("$($scope.RecipientRoot)") { $of.OrganizationalUnit = "$($scope.RecipientRoot)" }
        if ("$($scope.RecipientFilter)") { $of.Filter = "$($scope.RecipientFilter)" }
        $open = @(Get-Mailbox @of @stop -WarningAction SilentlyContinue | ForEach-Object { "$($_.PrimarySmtpAddress)" })
        $more = @($open | Where-Object { $_ -notin $inside }); $less = @($inside | Where-Object { $_ -notin $open })
        if ($more -or $less) { $different += "scope '$ScopeName' opens $($open.Count) mailboxes, not $($inside.Count): $($more.Count) more$(if ($more) { " ($(@($more | Select-Object -First 5) -join ', ')$(if ($more.Count -gt 5) { ', ...' }))" }), $($less.Count) missing" }
    }
    $group = @(Get-RoleGroup @stop | Where-Object { "$($_.Name)" -eq $GroupName })[0]
    # The small role: exactly one command, with all its parameters, or it is not this role
    $role = @(Get-ManagementRole @stop | Where-Object { "$($_.Name)" -eq $laterRole })[0]
    if ($role) {
        if ((("$($role.Parent)" -split '[\\/]')[-1]) -ne $wholeRole) { $different += "role '$laterRole' is made from '$($role.Parent)', not from '$wholeRole'" }
        $entries = @(Get-ManagementRoleEntry -Identity "$laterRole\*" @stop)
        $others = @($entries | Where-Object { "$($_.Name)" -ne $laterCommand } | ForEach-Object { "$($_.Name)" })
        if ($others) { $different += "role '$laterRole' also has $(@($others | Select-Object -First 5) -join ', ')$(if ($others.Count -gt 5) { " and $($others.Count - 5) more" })" }
        $entry = @($entries | Where-Object { "$($_.Name)" -eq $laterCommand })[0]
        if (-not $entry) { $different += "role '$laterRole' does not have $laterCommand" }
        else {
            $whole = @(Get-ManagementRoleEntry -Identity "$wholeRole\$laterCommand" @stop)[0]
            $lost = @($whole.Parameters | Where-Object { $_ -notin @($entry.Parameters) })
            if ($lost) { $different += "$laterCommand of the role '$laterRole' lacks the parameters $($lost -join ', ')" }
        }
    }
    $newMember = @()
    $now = @()
    $extra = @()
    $add = $false
    $wide = @()
    if ($group) {
        $given = @(Get-ManagementRoleAssignment -RoleAssignee $GroupName @stop | Where-Object { "$($_.RoleAssigneeName)" -eq $GroupName })
        # A delegating assignment lets the members give the role to others, not use it
        foreach ($a in $given) { if ("$($a.RoleAssignmentDelegationType)" -notin '', 'Regular') { $different += "group '$GroupName' may give the role '$($a.Role)' to others ($($a.RoleAssignmentDelegationType))" } }
        $given = @($given | Where-Object { "$($_.RoleAssignmentDelegationType)" -in '', 'Regular' })
        $names = @($given | ForEach-Object { "$($_.Role)" } | Select-Object -Unique)
        $wide = @($given | Where-Object { "$($_.Role)" -eq $wholeRole })
        foreach ($r in $names) { if ($r -notin $roles -and $r -ne $wholeRole) { $different += "group '$GroupName' also has the role '$r'" } }
        $add = $laterRole -notin $names
        foreach ($r in $roles) { if ($r -notin $names -and $r -ne $laterRole) { $different += "group '$GroupName' does not have the role '$r'" } }
        foreach ($a in $given) {
            $has = if ("$($a.CustomRecipientWriteScope)") { "scope '$($a.CustomRecipientWriteScope)'" }
                elseif ("$($a.RecipientOrganizationalUnitScope)") { "the OU '$($a.RecipientOrganizationalUnitScope)'" }
                else { 'the whole organization' }
            $want = if ($WholeOrganization) { 'the whole organization' } else { "scope '$ScopeName'" }
            # A role that only reads takes no scope: Exchange leaves it out
            if ("$($a.Role)" -eq 'ApplicationImpersonation' -and $has -ne $want) { $different += "role '$($a.Role)' of the group is for $has, not for $want" }
            if ("$($a.Enabled)" -eq 'False') { $different += "role '$($a.Role)' of the group is switched off" }
        }
        # By any of the names an account has
        $named = @($Member | ForEach-Object { $_; ($_ -split '\\')[-1]; ($_ -split '@')[0] })
        $there = @()
        foreach ($m in Get-RoleGroupMember -Identity $GroupName -ResultSize Unlimited @stop) {
            $of = @("$($m.SamAccountName)", "$($m.Alias)", "$($m.Name)", "$($m.PrimarySmtpAddress)", "$($m.DistinguishedName)" | Where-Object { $_ })
            $there += $of
            $now += "$($m.Name)"
            if (-not @($of | Where-Object { $_ -in $named }).Count) { $extra += "$($m.Name)" }
        }
        $newMember = @($Member | Where-Object { $_ -notin $there -and ($_ -split '\\')[-1] -notin $there -and ($_ -split '@')[0] -notin $there })
        "Members of the group now: $(if ($now) { $now -join ', ' } else { 'none' })"
        if ($extra) { "NOT NAMED WITH -Member, but in the group: $($extra -join ', '). They can open every mailbox of the scope. Use: Remove-RoleGroupMember '$GroupName' -Member <account>" }
        ''
    }
    if ($different) {
        'What exists is different:'
        foreach ($d in $different) { "- $d" }
        if ($add) { "- group '$GroupName' does not have the role '$laterRole'" }
        if ($wide) { "- group '$GroupName' has the whole role '$wholeRole'" }
        throw 'Nothing was changed. Correct it by hand, or use another -GroupName and -ScopeName.'
    }

    # --- Do it ---
    if ($group) {
        if ($newMember) { "Not in the group: $($newMember -join ', '). This script does not change the members of an existing group. Use: Add-RoleGroupMember '$GroupName' -Member <account>" }
        if (-not $add -and -not $wide) { "The group exists with these roles and this scope$(if ($extra) { ', but with other members' }). Nothing was changed."; return }
        if ($add) { "The group exists with this scope, but does not have the role '$laterRole'." }
        if ($wide) { "THE GROUP HAS THE WHOLE ROLE '$wholeRole', which also contains Retry-Queue, Resume-Queue and Set-ServerMonitor." }
        if (-not $Apply) {
            'With -Apply it would:'
            if (-not $role) { "- create the role '$laterRole' from '$wholeRole', with $laterCommand only" }
            if ($add) { "- add the role '$laterRole' to the group" }
            if ($wide) { "- then take the role '$wholeRole' from the group" }
            'Nothing was changed. Run it again with -Apply to do it; the other roles, the scope and the members stay as they are.'
            return
        }
        if (-not $role) { New-ServerListRole }
        # First the new one: when a step fails, the operators have too much for a while and not too little
        if ($add) {
            $null = New-ManagementRoleAssignment -Role $laterRole -SecurityGroup $GroupName @stop
            "Added: role '$laterRole'"
        }
        foreach ($a in $wide) {
            $null = Remove-ManagementRoleAssignment -Identity "$($a.Name)" -Confirm:$false @stop
            "Taken from the group: role '$wholeRole'"
        }
        'The other roles, the scope and the members stay as they were.'
        'This works in new sessions; Exchange can take some minutes to notice it.'
        return
    }
    $steps = @(if (-not $role) { "create the role '$laterRole' from '$wholeRole', with $laterCommand only" }; if (-not $WholeOrganization -and -not $scope) { "create the management scope '$ScopeName'" }; "create the role group '$GroupName' with the three roles$(if ($Member) { " and $($Member.Count) member(s)" })")
    if (-not $Apply) {
        'It would:'
        foreach ($s in $steps) { "- $s" }
        'Nothing was changed. Run it again with -Apply to do it.'
        return
    }
    if (-not $role) { New-ServerListRole }
    if (-not $WholeOrganization -and -not $scope) {
        $new = @{ Name = $ScopeName; RecipientRestrictionFilter = $filter }
        if ($root) { $new.RecipientRoot = $root }
        $null = New-ManagementScope @new @stop
        "Created: management scope '$ScopeName'"
    }
    $new = @{ Name = $GroupName; Roles = $roles; Description = 'Operators of ExchangeReSearch. ApplicationImpersonation opens the full content of every mailbox in the scope.' }
    if (-not $WholeOrganization) { $new.CustomRecipientWriteScope = $ScopeName }
    if ($Member) { $new.Members = $Member }
    $null = New-RoleGroup @new @stop
    "Created: role group '$GroupName'"
    'The roles work in new sessions; Exchange can take some minutes to notice them.'
}
finally {
    if ($module) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue }
    if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
}
