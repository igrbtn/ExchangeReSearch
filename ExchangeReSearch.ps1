<#
.SYNOPSIS
    ExchangeReSearch v2.0.0 - find a message in the mailboxes of an Exchange
    organization and remove it. This version finds it, in all mailboxes (Incident) or in one
    (Mailbox), shows to whom it was delivered, makes a plan of what would be deleted, copies
    the messages of the plan to the quarantine mailbox, moves those with a proven copy to
    Recoverable Items, checks the mailboxes again, puts them back or erases them for good,
    writes a report and closes the incident.
.DESCRIPTION
    Starts from any folder, with -File, and by a right click, Run with PowerShell. Takes no
    parameters; the environment variable EXCHANGE_SERVER fills in the server name. Works
    only through a remote session, so that the roles of the operator apply. The window
    needs WPF, so it does not open on Server Core.
    The window itself is in gui/, the shared code in lib/.
.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\ExchangeReSearch.ps1
.NOTES
    Version: 2.0.0
    Start checks copied from ExchangeRetry 0.11.2
#>

#Requires -Version 5.1

$scriptRoot = $PSScriptRoot

# Files downloaded as a ZIP carry the Mark-of-the-Web, which blocks dot-sourcing
# under RemoteSigned. Remove it so the files load here and in the job runspaces.
try {
    Get-ChildItem -LiteralPath $scriptRoot -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
        Unblock-File -ErrorAction SilentlyContinue
} catch {}

$copyHint = 'Copy the whole folder, with lib and gui. If the files were downloaded from the internet, unblock them: ' +
    "Get-ChildItem -LiteralPath '$([System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent("$scriptRoot"))' -Recurse -Filter *.ps1 | Unblock-File"

function Show-StartFailure {
    param([string]$Reason, [string]$Hint, [string]$Lead = 'ExchangeReSearch cannot start.')
    $text = "$Lead $Reason`n`n$Hint"
    Write-Host $text -ForegroundColor Red
    # The console of Run with PowerShell closes at once and takes the text with it
    try {
        if ([Environment]::UserInteractive) {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
            [void][System.Windows.Forms.MessageBox]::Show($text, 'ExchangeReSearch', 'OK', 'Error')
        }
    } catch {}
}

if ($args.Count -gt 0) {
    # Not what they are: any of them may be a password
    Write-Host "ExchangeReSearch.ps1 takes no parameters, ignored: $($args.Count). To fill in the server name set `$env:EXCHANGE_SERVER first." -ForegroundColor Yellow
}

try { Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase -ErrorAction Stop }
catch {
    Show-StartFailure -Reason "The window needs WPF, and it does not load here: $_" -Hint 'WPF is a part of .NET Framework and needs Windows with a desktop. Server Core has none: work from another computer.'
    exit 1
}
if ("$([System.Threading.Thread]::CurrentThread.GetApartmentState())" -ne 'STA') {
    Show-StartFailure -Reason 'This PowerShell runs without STA (it was started with -MTA), and a window needs STA.' -Hint "Start it with: powershell.exe -ExecutionPolicy Bypass -STA -File `"$PSCommandPath`""
    exit 1
}

$part = ''
try {
    foreach ($part in 'lib/Remote.ps1', 'lib/Csv.ps1', 'lib/Settings.ps1', 'lib/Ews.ps1', 'lib/MailboxSearch.ps1', 'lib/Rights.ps1', 'lib/Views.ps1', 'lib/Incident.ps1', 'lib/Workers.ps1', 'lib/Tracking.ps1', 'lib/Journal.ps1', 'lib/Plan.ps1', 'lib/Quarantine.ps1', 'lib/EventLog.ps1', 'lib/Deletion.ps1', 'lib/Verify.ps1', 'lib/Restore.ps1', 'lib/Erase.ps1', 'lib/Closing.ps1', 'lib/Report.ps1', 'lib/AsyncRunner.ps1', 'lib/AppState.ps1',
        'lib/Requests.ps1', 'lib/Connection.ps1', 'gui/XamlLoader.ps1', 'gui/Dialogs.ps1', 'gui/Tables.ps1', 'gui/Problems.ps1',
        'gui/Shell.ps1', 'gui/Search.ps1', 'gui/Plan.ps1', 'gui/Copy.ps1', 'gui/Delete.ps1', 'gui/Restore.ps1', 'gui/Erase.ps1', 'gui/Report.ps1', 'gui/tabs/Incident.ps1', 'gui/tabs/Mailbox.ps1', 'gui/tabs/Planned.ps1', 'gui/tabs/Audit.ps1', 'gui/tabs/Settings.ps1') {
        . (Join-Path $scriptRoot $part)
    }
} catch {
    Show-StartFailure -Reason "${part}: $_" -Hint $copyHint
    exit 1
}

function Show-ExchangeReSearchWindow {
    Initialize-Shell -Settings (Get-AppSettings)
    $xamlRoot = Join-Path $scriptRoot 'gui/xaml'
    New-ShellWindow -XamlRoot $xamlRoot
    Initialize-IncidentTab -XamlRoot $xamlRoot
    Initialize-MailboxTab -XamlRoot $xamlRoot
    foreach ($title in 'Export', 'Cleanup', 'eDiscovery') { Initialize-PlannedTab -XamlRoot $xamlRoot -Title $title }
    Initialize-AuditTab -XamlRoot $xamlRoot
    Initialize-SettingsTab -XamlRoot $xamlRoot
    Show-ShellWindow
}

if ($MyInvocation.InvocationName -ne '.') {
    try { Show-ExchangeReSearchWindow }
    catch {
        if ($script:App.Opened) { Show-StartFailure -Lead 'ExchangeReSearch has stopped.' -Reason "$_" -Hint 'An action may be unfinished: see the operator log, then start ExchangeReSearch again.' }
        else { Show-StartFailure -Reason "$_" -Hint $copyHint }
        exit 1
    }
}
