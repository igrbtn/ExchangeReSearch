<#
.SYNOPSIS
    The WPF window around the tabs: header, status line, Jobs panel, polling, keys.
.DESCRIPTION
    Event handlers run after the function that added them has returned, so they read
    only $script:App and call functions: a local variable would be empty there.
    Jobs are polled by work that a background thread posts to the window. Its own timers
    fell silent while the mouse rested over a table, so none is used here.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: a tab can follow its job (Tick); no scope, no auto-refresh, no log paths and accepted domains, no connection
    of its own inside the Exchange Management Shell; the badge counts the problems of all
    tabs; a tab is told when it is opened; an action that cannot be logged is refused.
#>

function Initialize-Shell {
    # State of the window before it exists
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Settings)

    $script:App = @{
        Window          = $null
        # Folder of the XAML files, for windows that open later
        XamlRoot        = $null
        # Named elements by XAML file
        Ui              = @{ Shell = @{} }
        # Actions of the tabs in the order of the tab control (Add-ShellTab)
        Tabs            = [System.Collections.Generic.List[hashtable]]::new()
        Settings        = $Settings
        # Set when the window closes: work posted before that must not run any more
        Closing         = $false
        # Set when the window opens: before that no action can have begun
        Opened          = $false
        Poller          = $null
        # Icons in the heads of the tables (Add-ProblemMark)
        ProblemMarks    = [System.Collections.Generic.List[hashtable]]::new()
        # Set-GridTable is at work; last sorting by the name of the table
        FillingGrid     = $false
        GridSort        = @{}
        # Last error of a tab that follows its job
        TickError       = ''
    }
}

# --- Tabs --------------------------------------------------------------------

function Add-ShellTab {
    <#
    .SYNOPSIS
        Put a page into the window.
    .PARAMETER Actions
        Scriptblocks by name, each of them optional:
        Clear     param($text): the server has changed, drop its data and show the text
        Connected first read after a Connect
        Refresh   F5
        Export    Ctrl+E
        Find      Ctrl+F: focus the filter
        Reset     Escape: empty the filter
        Shown     the tab was opened
        Tick      several times a second: show how far a job is. Has to be quick
        Closing   the window closes: end what runs, before its jobs are cut off
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)]$Root, [hashtable]$Actions = @{})

    $ui = $script:App.Ui.Shell
    $item = New-Object System.Windows.Controls.TabItem
    $item.Header = $Title
    $item.Content = $Root
    [void]$ui.Tabs.Items.Add($item)
    $script:App.Tabs.Add($Actions)
    $ui.LblNoTabs.Visibility = 'Collapsed'
    $ui.Tabs.Visibility = 'Visible'
    if ($ui.Tabs.SelectedIndex -lt 0) { $ui.Tabs.SelectedIndex = 0 }
}

function Invoke-ShellLater {
    # Run the code when the event that is being handled is over
    [CmdletBinding()]
    param([Parameter(Mandatory)][scriptblock]$Code, $Argument)
    [void]$script:App.Window.Dispatcher.BeginInvoke([System.Action[object]]$Code, [object[]]@(, $Argument))
}

function Invoke-ShellTabShown {
    # The operator has opened a tab
    [CmdletBinding()]
    param()
    $index = $script:App.Ui.Shell.Tabs.SelectedIndex
    if ($index -lt 0 -or $index -ge $script:App.Tabs.Count) { return }
    $code = $script:App.Tabs[$index]['Shown']
    if ($code) { $null = & $code }
}

function Invoke-ShellTab {
    # Run one action on every tab that has it. A tab that fails must not keep the
    # others from theirs (one of them would go on showing the earlier server), so its
    # error is thrown after the last one.
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Action, $Argument)
    $failed = @()
    foreach ($tab in $script:App.Tabs) {
        if (-not $tab[$Action]) { continue }
        try { $null = & $tab[$Action] $Argument } catch { $failed += "$_" }
    }
    if ($failed) { throw ($failed -join '; ') }
}

# --- Status line and Jobs ----------------------------------------------------

function ConvertTo-ShellLine {
    # Exchange errors have several lines; the bars of the window have room for one
    param([string]$Text)
    ($Text -replace '\s*[\r\n]+\s*', ' ').Trim()
}

function Set-ShellStatus {
    [CmdletBinding()]
    param([string]$Text)
    $script:App.Ui.Shell.LblStatus.Text = ConvertTo-ShellLine $Text
    $script:App.Ui.Shell.LblStatusTime.Text = "Last: $(Get-Date -Format 'HH:mm:ss')"
}

# --- Problems ----------------------------------------------------------------

function Set-ShellReadStatus {
    # After a read: how it went and how many problems are stored now. The reasons would not
    # fit into the line
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][string]$Tab, [string]$Table)
    $of = @{ Tab = $Tab }
    if ($Table) { $of.Table = $Table }
    $found = @(Get-AppProblem @of)
    Set-ShellStatus "$Text$(Format-ProblemCount -Count $found.Count)"
}

function Set-ShellProblem {
    <#
    .SYNOPSIS
        A tab tells how the last read of one table went. The only way of a tab to report a
        problem, and to take it back: every state goes through here, good ones too.
    .PARAMETER State
        View of a read: Problems (New-Problem) and At, both missing for a plain text.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Tab, [Parameter(Mandatory)][string]$Table, [Parameter(Mandatory)]$State, [switch]$AnyConnection)
    $at = if ($State.At) { $State.At } else { Get-Date }
    Set-AppProblem -Tab $Tab -Table $Table -Problem @($State.Problems) -At $at -AnyConnection:$AnyConnection
    Show-ShellProblems
}

function Add-ProblemMark {
    <#
    .SYNOPSIS
        Tie the icon in the head of a table to the problems of that table. A tab does this
        once; whether the icon is there, Show-ShellProblems decides alone.
    .PARAMETER Table
        As in Set-ShellProblem. A head that several tables share gives a scriptblock that
        returns the one it shows now, and the tab calls Show-ShellProblems when that changes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Button, [Parameter(Mandatory)][string]$Tab, [Parameter(Mandatory)]$Table)
    $script:App.ProblemMarks.Add(@{ Button = $Button; Tab = $Tab; Table = $Table })
    $Button.Add_Click({ Show-ProblemsWindow })
}

function Show-ShellProblems {
    # The badge and the open window show the entries of all tabs, and every table that has
    # some has an icon in its head
    [CmdletBinding()]
    param()
    foreach ($mark in $script:App.ProblemMarks) {
        $table = if ($mark.Table -is [scriptblock]) { "$(& $mark.Table)" } else { $mark.Table }
        $name = Get-ProblemMarkName -Table $table -Count @(Get-AppProblem -Tab $mark.Tab -Table $table).Count
        # Read out and shown as the tooltip
        $mark.Button.Tag = $name
        # Hidden keeps the place: the buttons beside it do not move
        $mark.Button.Visibility = if ($name) { 'Visible' } else { 'Hidden' }
    }
    $badge = $script:App.Ui.Shell.BtnProblems
    $view = Get-ProblemsView -Entry @(Get-AppProblem)
    $badge.Content = $view.Badge
    # Read out and shown as the tooltip
    $badge.Tag = $view.Name
    $badge.Visibility = if ($view.Count -gt 0) { 'Visible' } else { 'Collapsed' }
    if ($script:App.Ui.Problems) { Show-ProblemsView -View $view }
}

function Connect-ShellJobs {
    # The job runner writes its log and the number of running jobs into this window
    [CmdletBinding()]
    param()
    Set-AsyncUi -WriteLog {
        param([string]$Line)
        $script:App.Ui.Shell.TxtJobs.AppendText("$Line`r`n")
        $script:App.Ui.Shell.TxtJobs.ScrollToEnd()
    } -ShowRunning {
        param([int]$Count)
        $script:App.Ui.Shell.LblRunning.Text = if ($Count -gt 0) { "Running: $Count job(s)" } else { '' }
    } -JobEnded {
        param($Job, $Link)
        Update-ShellLink -Job $Job -Link $Link
    }
}

# --- Connection --------------------------------------------------------------

function Show-ShellConnection {
    # Draw a view of Get-ConnectionView; the theme has the colour of each level
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$View)

    $ui = $script:App.Ui.Shell
    $ui.LblConn.Text = ConvertTo-ShellLine $View.Text
    $ui.LblConn.Tag = $View.Level
    $ui.BtnConnect.IsEnabled = $View.CanConnect
    $ui.BtnDisconnect.Visibility = if ($View.CanDisconnect) { 'Visible' } else { 'Collapsed' }
    if ($View.Server) { $ui.CmbServer.Text = $View.Server }
    Set-ShellStatus $View.Status
}

function Update-ShellLink {
    # The mark follows whether the server answers. Drawn only when that changes, and not
    # over a Connect that runs: its own outcome is drawn next and knows of the loss
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Job, $Link)
    $step = Set-AppLink -Job $Job -Link $Link
    if ($step -and $script:App.Ui.Shell.BtnConnect.IsEnabled) { Show-ShellConnection -View (Get-ConnectionView -Step $step -Reason "$($Link.Reason)") }
}

function Write-ShellLog {
    # An entry of the operator log. Throws when it cannot be written, and the badge tells it
    # until the next entry is written
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Action, [Parameter(Mandatory)][string]$Target, [Parameter(Mandatory)][string]$Result, [string]$Details)
    $told = @()
    try { Write-OperatorLog -Action $Action -Target $Target -Result $Result -Details $Details }
    catch {
        $told = @(New-Problem -Kind NotWritten -Server 'This computer' -Text "$_")
        throw
    } finally { Set-ShellProblem -Tab 'Audit' -Table 'Operator log, new entry' -State @{ Problems = $told } -AnyConnection }
}

function Connect-Shell {
    [CmdletBinding()]
    param()
    $server = "$($script:App.Ui.Shell.CmbServer.Text)".Trim()
    if (-not $server) {
        Show-Message -Text 'Enter an Exchange server name.' -Title 'Connect' -Icon Warning
        return
    }
    # Before the log: something else pasted here, a password too, must not stay in a file
    try { Assert-ExchangeServerName -Server $server }
    catch { Show-Message -Text "$_" -Title 'Connect' -Icon Warning; return }
    Start-Connect -Server $server -Log {
        param($to, $result, $details)
        Write-ShellLog -Action 'Connect' -Target $to -Result $result -Details $details
    } -Show {
        param($view)
        Show-ShellConnection -View $view
    } -OnConnected {
        Complete-ShellConnect
    } -OnRefused {
        param($text)
        Show-Message -Text $text -Title 'Connection Error' -Icon Error
    }
}

function Complete-ShellConnect {
    # Show the connection that Set-AppConnected has just registered, and read
    [CmdletBinding()]
    param()

    $server = $script:AppState.Server
    # A tab that cannot be emptied is reported at the end: the other tabs must belong to
    # the new server all the same
    $failed = @()
    try { Clear-ShellServer -Text "No data from $server yet" } catch { $failed += "$_" }
    Show-ShellConnection -View (Get-ConnectionView -Step Connected)
    # Each of them starts a job, and that takes the window up to half a second: one in a turn of the clock
    $script:App.Due = New-Object System.Collections.Queue
    Add-ShellDue -State @{ Server = $server } -Do { param($state) try { Update-RecentServers -Server $state.Server } catch { throw "server name not saved: $_" } }
    foreach ($tab in $script:App.Tabs) { if ($tab['Connected']) { Add-ShellDue -State @{ Tab = $tab } -Do { param($state) & $state.Tab['Connected'] } } }
    if ($failed) { throw ($failed -join '; ') }
}

function Add-ShellDue {
    # A part of Connect for a turn of the clock of its own, dropped when the connection is another one by then
    [CmdletBinding()]
    param([Parameter(Mandatory)][scriptblock]$Do, [hashtable]$State = @{})
    $script:App.Due.Enqueue(@{ Do = $Do; State = $State; Generation = $script:AppState.Generation })
}

function Invoke-ShellDue {
    # The next of Add-ShellDue, such as the first read of a tab after Connect. Returns whether there was one
    [CmdletBinding()]
    param()
    if (-not $script:App.Due -or -not $script:App.Due.Count) { return $false }
    # Another Connect is on its way: a read that fails now would draw the old connection over it
    if (-not $script:App.Ui.Shell.BtnConnect.IsEnabled) { return $false }
    $next = $script:App.Due.Dequeue()
    # Another server meanwhile, or none
    if ($next.Generation -ne $script:AppState.Generation) { return $true }
    try { $null = & $next.Do $next.State }
    catch {
        $why = @("$($script:AppState.SetupError)", "$_" | Where-Object { $_ }) -join '; '
        $script:AppState.SetupError = $why
        Show-ShellConnection -View (Get-ConnectionView -Step SetupFailed -Server $script:AppState.Server -Reason $why)
    }
    $true
}

function Clear-ShellServer {
    # Rows of the earlier server under the name of the new one would be taken for its own
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Text)
    # The store is empty already: also of a tab that cannot be cleared
    Show-ShellProblems
    Invoke-ShellTab -Action Clear -Argument $Text
}

function Disconnect-Shell {
    [CmdletBinding()]
    param()
    Stop-Connection
    Show-ShellConnection -View (Get-ConnectionView -Step Disconnected)
    Clear-ShellServer -Text 'Disconnected'
}

# --- Polling -----------------------------------------------------------------

function Invoke-ShellTick {
    # Posted by the poller every 200 ms
    [CmdletBinding()]
    param()
    if ($script:App.Closing) { return }
    $script:AsyncAnswered = $false
    Invoke-AsyncPoll
    # The answer of a job has had this turn: both together would hold the window too long
    if ($script:AsyncAnswered -or (Invoke-ShellDue)) { return }
    try { Invoke-ShellTab -Action Tick; $script:App.TickError = '' }
    catch { if ("$_" -ne $script:App.TickError) { $script:App.TickError = "$_"; Write-AsyncLog ERROR "progress: $_" } }
}

# Runs in a runspace of its own. The next tick is posted only when the last one has
# been worked off, so a busy window does not collect a backlog of them.
$script:PollerScript = @'
param($Dispatcher, $Tick, $Stop, $IntervalMs)
$last = $null
while (-not $Stop.WaitOne($IntervalMs)) {
    try {
        if ($Dispatcher.HasShutdownStarted) { return }
        if ($last -and "$($last.Status)" -in 'Pending', 'Executing') { continue }
        $last = $Dispatcher.BeginInvoke($Tick)
    } catch {}
}
'@

function Start-ShellPoller {
    [CmdletBinding()]
    param([int]$IntervalMs = 200)

    $stop = New-Object System.Threading.ManualResetEvent $false
    # Made here, so it runs with the functions and variables of the window
    $tick = [System.Action] { Invoke-ShellTick }
    $ps = [powershell]::Create()
    [void]$ps.AddScript($script:PollerScript).AddArgument($script:App.Window.Dispatcher).AddArgument($tick).AddArgument($stop).AddArgument($IntervalMs)
    $script:App.Poller = @{ PowerShell = $ps; Stop = $stop; Handle = $ps.BeginInvoke() }
}

function Stop-ShellPoller {
    [CmdletBinding()]
    param()
    $p = $script:App.Poller
    if (-not $p) { return }
    $script:App.Poller = $null
    [void]$p.Stop.Set()
    try { [void]$p.PowerShell.EndInvoke($p.Handle) } catch {}
    $p.PowerShell.Dispose()
    $p.Stop.Dispose()
}

# --- Keys --------------------------------------------------------------------

function Invoke-ShellKey {
    <#
    .SYNOPSIS
        F5, Ctrl+E, Ctrl+F and Escape for the open tab. Returns whether the key was
        used up; Escape is not, it also closes an open drop-down list.
    .PARAMETER Repeat
        The key is being held down: F5 and Ctrl+E would start a job per repetition.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Key, [bool]$Ctrl, [bool]$Repeat)

    $action = if ($Ctrl) { switch ($Key) { 'E' { 'Export' } 'F' { 'Find' } } } else { switch ($Key) { 'F5' { 'Refresh' } 'Escape' { 'Reset' } } }
    if (-not $action) { return $false }
    if ($Repeat -and $action -in 'Refresh', 'Export') { return $true }

    $index = $script:App.Ui.Shell.Tabs.SelectedIndex
    $code = if ($index -ge 0) { $script:App.Tabs[$index][$action] }
    if ($code) { $null = & $code }
    elseif ($action -eq 'Refresh') { Set-ShellStatus 'F5: No refresh action for this tab' }
    elseif ($action -eq 'Export') { Set-ShellStatus 'Ctrl+E: No export for this tab' }
    $action -ne 'Reset'
}

# --- Size and position -------------------------------------------------------

function Get-WindowPlacement {
    <#
    .SYNOPSIS
        Size, minimum and position of the window. All values are WPF units (1/96 inch).
    .DESCRIPTION
        1680x1000 at first, never below 1280x720, and both never larger than the work
        area. A window that does not fit opens maximized. A saved
        position whose title bar is on no screen (other monitor, other RDP session) is
        dropped: Left and Top are $null then, the window opens in the middle of the main
        screen. Otherwise the screen under the title bar counts, not the main one.
    .PARAMETER Saved
        WpfWindow of the settings.
    .PARAMETER Screens
        Left, Top, Width, Height of the work area of each screen, the main one first.
    #>
    [CmdletBinding()]
    param($Saved, [Parameter(Mandatory)][hashtable[]]$Screens)

    # The file may have been edited by hand: a value that is no number is not there
    if ($Saved -isnot [hashtable]) { $Saved = @{} }
    $number = { param($Name) $n = $Saved[$Name] -as [double]; if ($null -ne $Saved[$Name] -and $null -ne $n) { $n } }
    $width = & $number 'Width'
    $height = & $number 'Height'
    if (-not ($width -gt 0 -and $height -gt 0)) { $width = 1680.0; $height = 1000.0 }
    $left = & $number 'Left'
    $top = & $number 'Top'
    # The title bar must be within reach on one of the screens; the one with most of it counts
    $work = $null
    $most = 100.0
    if ($null -ne $left -and $null -ne $top) {
        foreach ($s in $Screens) {
            $part = [math]::Min($left + $width, [double]($s.Left + $s.Width)) - [math]::Max($left, [double]$s.Left)
            if ($part -gt $most -and $top -ge $s.Top - 10 -and $top -lt $s.Top + $s.Height - 60) { $work = $s; $most = $part }
        }
    }
    $reachable = $null -ne $work
    if (-not $reachable) { $work = $Screens[0] }
    # Doubles throughout: with a whole number among them Min and Max may round
    $workWidth = [double]$work.Width
    $workHeight = [double]$work.Height
    $minWidth = [math]::Min(1280.0, $workWidth)
    $minHeight = [math]::Min(720.0, $workHeight)
    # A window snapped to a side is a little larger than the work area: invisible borders
    $slack = if ($reachable) { 20 } else { 0 }

    @{
        MinWidth  = $minWidth
        MinHeight = $minHeight
        Width     = [math]::Max($minWidth, [math]::Min($width, $workWidth))
        Height    = [math]::Max($minHeight, [math]::Min($height, $workHeight))
        Left      = if ($reachable) { $left } else { $null }
        Top       = if ($reachable) { $top } else { $null }
        Maximized = $Saved.Maximized -eq $true -or $width -gt $workWidth + $slack -or $height -gt $workHeight + $slack
    }
}

function Get-ShellScreen {
    # Work areas of the screens in WPF units, the main one first. WPF itself knows
    # only the main screen; Windows Forms counts in pixels.
    [CmdletBinding()]
    param()
    Add-Type -AssemblyName System.Windows.Forms
    $all = [System.Windows.Forms.Screen]::AllScreens
    $main = [System.Windows.Forms.Screen]::PrimaryScreen
    $scale = $main.Bounds.Width / [System.Windows.SystemParameters]::PrimaryScreenWidth
    foreach ($s in @($main) + @($all | Where-Object { -not $_.Primary })) {
        $a = $s.WorkingArea
        @{ Left = $a.Left / $scale; Top = $a.Top / $scale; Width = $a.Width / $scale; Height = $a.Height / $scale }
    }
}

function Set-ShellPlacement {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Placement)
    $w = $script:App.Window
    foreach ($name in 'MinWidth', 'MinHeight', 'Width', 'Height') { $w.$name = $Placement[$name] }
    if ($null -ne $Placement.Left) {
        $w.WindowStartupLocation = 'Manual'
        $w.Left = $Placement.Left
        $w.Top = $Placement.Top
    } else {
        $w.WindowStartupLocation = 'CenterScreen'
    }
    if ($Placement.Maximized) { $w.WindowState = 'Maximized' }
}

function Save-ShellSettings {
    # Only what the shell itself keeps: the rest of the file stays as it is
    [CmdletBinding()]
    param()
    $w = $script:App.Window
    $settings = @{}
    $server = "$($script:App.Ui.Shell.CmbServer.Text)".Trim()
    # Not whatever was typed or pasted
    try { if ($server) { Assert-ExchangeServerName -Server $server }; $settings.LastServer = $server } catch {}
    # Of a maximized or minimized window: the size it goes back to
    $b = if ("$($w.WindowState)" -eq 'Normal') { $w } else { $w.RestoreBounds }
    # A window that was never shown has no bounds; Infinity would spoil the JSON file
    if ($b.Width -gt 0 -and $b.Width -lt 100000 -and [math]::Abs($b.Left) -lt 100000) {
        $settings.WpfWindow = @{ Left = $b.Left; Top = $b.Top; Width = $b.Width; Height = $b.Height; Maximized = "$($w.WindowState)" -eq 'Maximized' }
    }
    Save-AppSettings -Settings $settings
}

# --- The window --------------------------------------------------------------

function New-ShellWindow {
    # Load the XAML, find the named elements, fill the header
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$XamlRoot)

    $script:App.XamlRoot = $XamlRoot
    $path = Join-Path $XamlRoot 'MainWindow.xaml'
    $script:App.Window = Import-Xaml -Path $path
    $script:App.Window.Resources.MergedDictionaries.Add((Import-Xaml -Path (Join-Path $XamlRoot 'Theme.xaml')))
    $script:App.Ui.Shell = Get-XamlElement -Root $script:App.Window -Path $path

    foreach ($name in @($script:App.Settings.RecentServers)) { if ($name) { [void]$script:App.Ui.Shell.CmbServer.Items.Add("$name") } }
    try { $script:App.Ui.Shell.CmbServer.Text = Get-InitialServer -LastServer "$($script:App.Settings.LastServer)" } catch {}
}

function Initialize-ShellHandlers {
    [CmdletBinding()]
    param()
    $ui = $script:App.Ui.Shell
    $ui.BtnConnect.Add_Click({ Connect-Shell })
    $ui.BtnDisconnect.Add_Click({ Disconnect-Shell })
    $ui.BtnProblems.Add_Click({ Show-ProblemsWindow })
    # A row picked in a table comes here too
    $ui.Tabs.Add_SelectionChanged({ param($s, $e) if (-not $e -or [object]::ReferenceEquals($e.OriginalSource, $s)) { Invoke-ShellTabShown } })
    $ui.BtnJobsClear.Add_Click({
        $script:App.Ui.Shell.TxtJobs.Clear()
        Clear-CompletedJobs
    })
    # Lines written while the panel was closed did not scroll it
    $ui.TxtJobs.Add_IsVisibleChanged({
        $script:App.Ui.Shell.TxtJobs.UpdateLayout()
        $script:App.Ui.Shell.TxtJobs.ScrollToEnd()
    })
    $w = $script:App.Window
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if (Invoke-ShellKey -Key "$($e.Key)" -Ctrl ("$($e.KeyboardDevice.Modifiers)" -eq 'Control') -Repeat ([bool]$e.IsRepeat)) { $e.Handled = $true }
    })
    $w.Add_Closing({
        param($s, $e)
        # A tab may have something to finish. It closes the window itself after that
        if (-not $script:App.Closing -and $script:App.HoldClose -and (& $script:App.HoldClose)) { $e.Cancel = $true; return }
        Close-Shell
    })
}

function Close-Shell {
    # Save, then stop everything that still runs. The second call does nothing.
    [CmdletBinding()]
    param()
    if ($script:App.Closing) { return }
    # First of all: no answer may reach a window that is going away
    $script:App.Closing = $true
    try { Stop-ShellPoller } catch {}
    try { Save-ShellSettings } catch {}
    try { Invoke-ShellTab -Action Closing } catch {}
    Stop-AppJobs
}

function Show-ShellWindow {
    # Open the window and wait until it is closed
    [CmdletBinding()]
    param()

    Set-ShellPlacement -Placement (Get-WindowPlacement -Saved $script:App.Settings.WpfWindow -Screens @(Get-ShellScreen))
    Connect-ShellJobs
    Initialize-ShellHandlers
    Clear-LeftoverModule

    # An error in a handler must not close the window
    $onError = [System.Windows.Threading.DispatcherUnhandledExceptionEventHandler] {
        param($s, $e)
        $e.Handled = $true
        Write-AsyncLog ERROR "window: $($e.Exception.Message)"
        Set-ShellStatus "Error: $($e.Exception.Message)"
    }
    $dispatcher = $script:App.Window.Dispatcher
    $dispatcher.add_UnhandledException($onError)
    try {
        Start-ShellPoller
        $script:App.Opened = $true
        [void]$script:App.Window.ShowDialog()
    } finally {
        Close-Shell
        # After Ctrl+C in the console the window is still on the screen, but nothing
        # answers in it any more
        try { $script:App.Window.Close() } catch {}
        # The dispatcher belongs to the thread: a second start in this console gets the same one
        $dispatcher.remove_UnhandledException($onError)
        Wait-AppJobs
    }
}
