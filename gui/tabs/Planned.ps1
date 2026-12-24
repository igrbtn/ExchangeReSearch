<#
.SYNOPSIS
    The tabs whose functions come with later versions: Incident, Mailbox, Export, Cleanup
    and eDiscovery.
.DESCRIPTION
    Each page is its XAML file and nothing else: a bar with what is missing, and under it
    the page of the later version, switched off as a whole. No code belongs to it, so no
    button can pretend a result.
#>

function Initialize-PlannedTab {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot, [Parameter(Mandatory)][string]$Title)
    Add-ShellTab -Title $Title -Root (Import-Xaml -Path (Join-Path $XamlRoot "$Title.xaml"))
}
