#Requires -Version 5.1
<#
.SYNOPSIS
    Create the role group of the operators of ExchangeReSearch. Without -Apply it only shows
    what it would do.
.DESCRIPTION
    The group gets three roles, ApplicationImpersonation, View-Only Recipients and
    View-Only Configuration, and a management scope: the mailboxes the operators may open.

    READ THIS FIRST. ApplicationImpersonation lets every member open the full content of
    every mailbox in the scope and change it, not only with ExchangeReSearch but with any
    program that speaks EWS, and the owner of the mailbox does not notice. Keep the scope
    and the list of members as small as the work allows. View-Only Recipients reads the
    properties of all mailboxes of the organization, View-Only Configuration the settings of
    Exchange in the whole organization, with the list of servers; the scope limits neither.
    Its name says more than is true: Exchange also puts Retry-Queue, Resume-Queue and
    Set-ServerMonitor into it.

    A group of an earlier version has no View-Only Configuration. The script names it, and
    with -Apply adds this one role. Nothing else that exists is changed: a group or a scope
    of this name that is different is reported and the script stops. A second run with the
    same values changes nothing.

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
$roles = @('ApplicationImpersonation', 'View-Only Recipients', 'View-Only Configuration')
# The only one that is added to a group that exists: the first version did not have it
$laterRole = 'View-Only Configuration'
$commands = @('Get-RoleGroup', 'New-RoleGroup', 'Get-RoleGroupMember', 'Get-ManagementRoleAssignment', 'New-ManagementRoleAssignment', 'Get-ManagementScope', 'New-ManagementScope', 'Get-OrganizationalUnit', 'Get-Mailbox')
$Member = @($Member | ForEach-Object { "$_" -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

function Get-FilterText {
    # Exchange gives a filter back with other brackets and spaces
    param([string]$Text)
    ($Text -replace '[()\s]').ToLowerInvariant()
}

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
    'View-Only Recipients reads the properties of all mailboxes and View-Only Configuration the settings of Exchange, both in the whole'
    'organization: the scope does not limit them. The second one also contains Retry-Queue, Resume-Queue and Set-ServerMonitor.'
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
        if ((Get-FilterText $scope.RecipientFilter) -ne (Get-FilterText $filter)) { $different += "scope '$ScopeName' has the filter '$($scope.RecipientFilter)', not '$filter'" }
    }
    $group = @(Get-RoleGroup @stop | Where-Object { "$($_.Name)" -eq $GroupName })[0]
    $newMember = @()
    $add = $false
    if ($group) {
        $given = @(Get-ManagementRoleAssignment -RoleAssignee $GroupName @stop | Where-Object { "$($_.RoleAssigneeName)" -eq $GroupName })
        $names = @($given | ForEach-Object { "$($_.Role)" } | Select-Object -Unique)
        foreach ($r in $names) { if ($r -notin $roles) { $different += "group '$GroupName' also has the role '$r'" } }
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
        $there = @(Get-RoleGroupMember -Identity $GroupName -ResultSize Unlimited @stop | ForEach-Object { "$($_.SamAccountName)"; "$($_.Alias)"; "$($_.Name)"; "$($_.PrimarySmtpAddress)"; "$($_.DistinguishedName)" } | Where-Object { $_ })
        $newMember = @($Member | Where-Object { $_ -notin $there -and ($_ -split '\\')[-1] -notin $there -and ($_ -split '@')[0] -notin $there })
    }
    if ($different) {
        'What exists is different:'
        foreach ($d in $different) { "- $d" }
        if ($add) { "- group '$GroupName' does not have the role '$laterRole'" }
        throw 'Nothing was changed. Correct it by hand, or use another -GroupName and -ScopeName.'
    }

    # --- Do it ---
    if ($group) {
        if ($newMember) { "Not in the group: $($newMember -join ', '). This script does not change the members of an existing group. Use: Add-RoleGroupMember '$GroupName' -Member <account>" }
        if (-not $add) { 'The group exists with these roles and this scope. Nothing was changed.'; return }
        "The group exists with this scope, but does not have the role '$laterRole'."
        if (-not $Apply) { "Nothing was changed. Run it again with -Apply to add this role; the other roles and the scope stay as they are."; return }
        $null = New-ManagementRoleAssignment -Role $laterRole -SecurityGroup $GroupName @stop
        "Added: role '$laterRole'. The other roles, the scope and the members stay as they were."
        'The role works in new sessions; Exchange can take some minutes to notice it.'
        return
    }
    $steps = @(if (-not $WholeOrganization -and -not $scope) { "create the management scope '$ScopeName'" }; "create the role group '$GroupName' with the three roles$(if ($Member) { " and $($Member.Count) member(s)" })")
    if (-not $Apply) {
        'It would:'
        foreach ($s in $steps) { "- $s" }
        'Nothing was changed. Run it again with -Apply to do it.'
        return
    }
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
