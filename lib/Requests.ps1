#Requires -Version 5.1
<#
.SYNOPSIS
    Requests of the GUI: what a job runs.
.DESCRIPTION
    No controls here. A New-...Request function turns the values read from the
    fields of a tab into the job name, its scriptblock and the parameters of that
    scriptblock. The window passes the result to Start-Request with its callbacks.
    The scriptblocks run in a job runspace: they see lib/*.ps1 and Exchange
    cmdlets, nothing of the window.
    Slot names the place on the screen that shows the answer; a later request of
    the same slot replaces an earlier one (AppState.ps1). A request without Slot is
    an action: it changes something on the server, so its outcome always reaches
    the callbacks, and it runs only on the connection it was confirmed for.
.NOTES
    Copied from ExchangeRetry 0.11.2
    Changed: only Start-Request is copied. Actions on mail, and what is written about them,
    come with the first of them.
#>

function Start-Request {
    <#
    .SYNOPSIS
        Run a request in a job. The callbacks of a request with a slot run only when
        its answer is still current, those of an action always.
    .PARAMETER State
        Values the callbacks need from the caller, their second argument. Stamp is
        added to them.
    .PARAMETER Stamp
        For an action: New-RequestStamp from the moment of the click. Throws when the
        connection has changed since.
    .PARAMETER OnStale
        Runs instead of the other callbacks when the answer is not current any more.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Request,
        [scriptblock]$OnComplete,
        [scriptblock]$OnError,
        [scriptblock]$OnStale,
        [hashtable]$State = @{},
        [hashtable]$Stamp
    )

    $job = @{ Name = $Request.Name; ScriptBlock = $Request.ScriptBlock; Parameters = $Request.Parameters; OnComplete = $OnComplete; OnError = $OnError }
    if ($Request.Slot) {
        $Stamp = New-RequestStamp -Slot $Request.Slot -AnyConnection:([bool]$Request.AnyConnection)
        $job['StaleReason'] = { param($state) Get-StaleReason -Stamp $state.Stamp }
        $job['OnStale'] = $OnStale
    } else {
        if (-not $Stamp) { throw "$($Request.Name): an action needs the stamp of its click" }
        $reason = Get-StaleReason -Stamp $Stamp
        if ($reason) { throw "$($Request.Name) not done: $reason" }
    }
    if ($Request.Quiet) { $job['Quiet'] = $true }
    if ($Request.NoExchange) { $job['NoExchange'] = $true }
    $job['State'] = $State + @{ Stamp = $Stamp }
    try {
        # Each of them holds memory until the silent server is given up. A Connect must stay possible
        if (-not $Request.AnyConnection -and (Get-AsyncCleanupCount) -ge $script:AsyncCleanupLimit) {
            throw "$script:AsyncCleanupLimit finished jobs still close their connection to a server that does not answer; try again in a minute"
        }
        Start-AsyncJob @job
    }
    catch {
        # No job, no answer: the earlier request of the slot is still the current one
        if ($Request.Slot) { Undo-RequestStamp -Stamp $Stamp }
        throw
    }
}

function New-ConnectRequest {
    # Connect to a server. Throws with the reason, so nothing is marked connected when it did not work
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server)

    @{
        Name          = "Connect $Server"
        Slot          = 'Connect'
        AnyConnection = $true
        ScriptBlock   = {
            param($Server)
            Open-ExchangeRemoteModule -Server $Server
        }
        Parameters    = @{ Server = $Server }
    }
}

function New-AuditRequest {
    # Read the operator logs. The folder goes along: the job loads lib by itself
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Folder, [int]$Last = 5000)

    @{
        Name          = 'Read the operator log'
        Slot          = 'Audit'
        AnyConnection = $true
        ScriptBlock   = {
            param($Folder, $Last)
            Get-OperatorLog -Folder $Folder -Last $Last
        }
        Parameters    = @{ Folder = $Folder; Last = $Last }
    }
}

function New-EwsCheckRequest {
    # Check this address, or without one find it from the connected server. Answers with
    # Test-EwsAddress and Tried
    [CmdletBinding()]
    param([string]$Address, [string]$Server, [string[]]$Trusted = @())

    @{
        Name          = if ($Address) { "Check $Address" } else { 'Find the EWS address' }
        Slot          = 'EwsCheck'
        # A found address belongs to the server it was found from
        AnyConnection = [bool]$Address
        ScriptBlock   = {
            param($Address, $Server, $Trusted)
            if ($Address) { Test-EwsAddress -Address $Address -Trusted $Trusted | Add-Member -NotePropertyName Tried -NotePropertyValue @() -PassThru }
            else { Find-EwsAddress -Server $Server -Trusted $Trusted }
        }
        Parameters    = @{ Address = $Address; Server = $Server; Trusted = $Trusted }
    }
}

function New-RightsRequest {
    # What this account can do. Answers with the rows of Get-OperatorRight
    [CmdletBinding()]
    param([bool]$Connected, [string]$Quarantine, [string]$EwsAddress, [string[]]$Trusted = @())

    @{
        Name        = 'Check rights'
        Slot        = 'Rights'
        ScriptBlock = {
            param($Connected, $Quarantine, $EwsAddress, $Trusted)
            Get-OperatorRight -Connected $Connected -Quarantine $Quarantine -EwsAddress $EwsAddress -Trusted $Trusted
        }
        Parameters  = @{ Connected = $Connected; Quarantine = $Quarantine; EwsAddress = $EwsAddress; Trusted = $Trusted }
    }
}

function New-WorkerInit {
    # For the threads of a job (Invoke-Worker): the same start as that of a job
    [CmdletBinding()]
    param([switch]$Exchange)
    New-AsyncInitScript -ScriptRoot $PSScriptRoot -WorkingDirectory $PWD.Path -RemoteModule $(if ($Exchange) { "$(Get-AsyncExchangeModule)" } else { '' })
}

function New-MailboxListRequest {
    # The mailboxes of the organization or of one unit. Answers with Read-MailboxList
    [CmdletBinding()]
    param([string]$Unit)

    @{
        Name        = 'Read the list of mailboxes'
        Slot        = 'MailboxList'
        ScriptBlock = {
            param($Unit)
            Read-MailboxList -Unit $Unit -Link $ExchangeReSearchLink
        }
        Parameters  = @{ Unit = $Unit }
    }
}

function New-MailboxSearchRequest {
    # Look for messages in the mailboxes of the control. Progress (New-SearchProgress) has the
    # answer, also when the job is stopped: then the rest is still NotChecked
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Condition,
        [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [int]$AtOnce = 1
    )

    @{
        Name        = "Search $($Control.Queue.Count) of $(Format-Count $Mailbox.Count mailbox)"
        Slot        = 'Search'
        # Reads through EWS only
        NoExchange  = $true
        ScriptBlock = {
            param($Connection, $Mailbox, $Condition, $Progress, $Control, $AtOnce, $Init)
            Search-EwsMailboxList -Connection $Connection -Mailbox $Mailbox -Condition $Condition -Progress $Progress -Control $Control -AtOnce $AtOnce -Init $Init
        }
        Parameters  = @{ Connection = $Connection; Mailbox = $Mailbox; Condition = $Condition; Progress = $Progress; Control = $Control; AtOnce = $AtOnce; Init = (New-WorkerInit) }
    }
}

function New-OneMailboxRequest {
    # Look for messages in one mailbox, by any name that Exchange knows of it
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Identity, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control)

    @{
        Name        = "Search $Identity"
        Slot        = 'OneMailbox'
        ScriptBlock = {
            param($Connection, $Identity, $Condition, $Progress, $Control)
            Search-OneMailbox -Connection $Connection -Identity $Identity -Condition $Condition -Progress $Progress -Control $Control
        }
        Parameters  = @{ Connection = $Connection; Identity = $Identity; Condition = $Condition; Progress = $Progress; Control = $Control }
    }
}

function New-TrackingRequest {
    # To whom the message was delivered, from every server of the control (New-TrackingControl)
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Ask)

    @{
        Name        = "Message tracking on $($Control.Queue.Count) server(s)"
        Slot        = 'Tracking'
        # The threads have the sessions, this one only waits for them
        NoExchange  = $true
        ScriptBlock = {
            param($Control, $Ask, $Init)
            Read-TrackingServer -Control $Control -Ask $Ask -Init $Init -Link $ExchangeReSearchLink
        }
        Parameters  = @{ Control = $Control; Ask = $Ask; Init = (New-WorkerInit -Exchange) }
    }
}

function New-SearchExportRequest {
    # Write the result of a search into a file: one row per message
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][string]$Show, [Parameter(Mandatory)][string]$Path)

    @{
        Name          = 'Export the list'
        Slot          = 'SearchExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($Progress, $Condition, $Show, $Path)
            $rows = @(ConvertTo-SearchExport -Progress $Progress -Condition $Condition -Show $Show)
            if ($rows.Count -gt 0) { Export-CsvFile -Data $rows -Path $Path }
            $rows.Count
        }
        Parameters    = @{ Progress = $Progress; Condition = $Condition; Show = $Show; Path = $Path }
    }
}

function New-IncidentListRequest {
    # The incidents in the folder of the operator that are not finished, with All every one that has a
    # search. Answers with Read-IncidentList
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Root, [switch]$All)

    @{
        Name          = 'Read the incidents that are not finished'
        Slot          = 'IncidentList'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($Root, $All)
            Read-IncidentList -Root $Root -All:$All
        }
        Parameters    = @{ Root = $Root; All = [bool]$All }
    }
}

function New-IncidentRequest {
    # One incident from its folder. Answers with Read-Incident; asks no server. Most, MostCopies: rows
    # the page shows. Incident: the open handle, to cut off a line without its end
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [int]$Most = 1000, [int]$MostCopies = 300, [hashtable]$Incident)

    @{
        Name          = "Open $(Split-Path $Path -Leaf)"
        Slot          = 'IncidentOpen'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($Path, $Most, $MostCopies, $Incident)
            Read-Incident -Path $Path -Most $Most -MostCopies $MostCopies -Incident $Incident
        }
        Parameters    = @{ Path = $Path; Most = $Most; MostCopies = $MostCopies; Incident = $Incident }
    }
}

function New-PlanRequest {
    # Make a plan. With: parameters of New-DeletionPlan
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = "Make $Name"
        Slot        = 'Plan'
        ScriptBlock = {
            param($With)
            New-DeletionPlan @With
        }
        Parameters  = @{ With = $With }
    }
}

function New-PlanExportRequest {
    # Write the list of a plan into a file, read from the plan itself after its SHA-256 was compared
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][string]$Path, [string]$Reason)

    @{
        Name          = 'Export the plan'
        Slot          = 'PlanExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($PlanPath, $Sha256, $Path, $Reason)
            $rows = @(ConvertTo-PlanExport -Path $PlanPath -Sha256 $Sha256 -Reason $Reason)
            Export-CsvFile -Data $rows -Path $Path
            $rows.Count
        }
        Parameters    = @{ PlanPath = $PlanPath; Sha256 = $Sha256; Path = $Path; Reason = $Reason }
    }
}

function New-CopyCheckRequest {
    # Before a copy is confirmed. With: parameters of Test-Quarantine
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = 'Look at the quarantine'
        Slot        = 'CopyCheck'
        ScriptBlock = {
            param($With)
            Test-Quarantine @With
        }
        Parameters  = @{ With = $With }
    }
}

function New-CopyRequest {
    # Copy the messages of a plan, or with Check look for those without a known outcome. No slot:
    # what came of it always reaches the window. The control has the outcomes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$With, [switch]$Check)

    @{
        Name        = $Name
        # Reads and writes through EWS only
        NoExchange  = $true
        ScriptBlock = {
            param($Connection, $With, $Control, $Check)
            Invoke-PlanCopy -Connection $Connection -With $With -Control $Control -Check:$Check
        }
        Parameters  = @{ Connection = $Connection; With = $With; Control = $Control; Check = [bool]$Check }
    }
}

function New-CopyExportRequest {
    # Write the list of the copies into a file
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][hashtable]$Outcome, [string]$State, [Parameter(Mandatory)][string]$Path)

    @{
        Name          = 'Export the list of the copies'
        Slot          = 'CopyExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($PlanPath, $Sha256, $Outcome, $State, $Path)
            $rows = @(ConvertTo-CopyExport -PlanPath $PlanPath -Sha256 $Sha256 -Outcome $Outcome -State $State)
            Export-CsvFile -Data $rows -Path $Path
            $rows.Count
        }
        Parameters    = @{ PlanPath = $PlanPath; Sha256 = $Sha256; Outcome = $Outcome; State = $State; Path = $Path }
    }
}

function New-DeleteCheckRequest {
    # Before a deletion is confirmed. With: parameters of Test-Deletion
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = 'Look at the plan and its copies'
        Slot        = 'DeleteCheck'
        ScriptBlock = {
            param($With)
            Test-Deletion @With
        }
        Parameters  = @{ With = $With }
    }
}

function New-DeleteRequest {
    # Delete the messages of a plan, or with Check look for those without a known outcome. No slot:
    # what came of it always reaches the window. The control has the outcomes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$With, [switch]$Check)

    @{
        Name        = $Name
        # Deletes through EWS only. Exchange is asked whether a mailbox has an archive by now
        ScriptBlock = {
            param($Connection, $With, $Control, $Check)
            Invoke-PlanDeletion -Connection $Connection -With $With -Control $Control -Check:$Check
        }
        Parameters  = @{ Connection = $Connection; With = $With; Control = $Control; Check = [bool]$Check }
    }
}

function New-VerifyRequest {
    # Search all mailboxes again after a deletion. With: parameters of Invoke-PlanVerify
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = $Name
        ScriptBlock = {
            param($With, $Init)
            Invoke-PlanVerify @With -Init $Init -Link $ExchangeReSearchLink
        }
        Parameters  = @{ With = $With; Init = (New-WorkerInit) }
    }
}

function New-RestoreChoiceRequest {
    # The messages that can still be put back, as a table with ticks. With: parameters of Get-RestoreChoice
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name          = 'Read which messages can be restored'
        Slot          = 'RestoreChoice'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($With)
            $rows = @(Get-RestoreChoice @With)
            [PSCustomObject]@{ Total = $rows.Count; Table = (ConvertTo-DataTable $rows) }
        }
        Parameters    = @{ With = $With }
    }
}

function New-RestoreCheckRequest {
    # Before a restore is confirmed. With: parameters of Test-Restore
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = 'Look at the plan and its mailboxes'
        Slot        = 'RestoreCheck'
        ScriptBlock = {
            param($With)
            Test-Restore @With
        }
        Parameters  = @{ With = $With }
    }
}

function New-RestoreRequest {
    # Put messages back, or with Check look for those without a known outcome. No slot: what came of it
    # always reaches the window. The control has the outcomes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$With, [switch]$Check)

    @{
        Name        = $Name
        ScriptBlock = {
            param($Connection, $With, $Control, $Check)
            Invoke-PlanRestore -Connection $Connection -With $With -Control $Control -Check:$Check
        }
        Parameters  = @{ Connection = $Connection; With = $With; Control = $Control; Check = [bool]$Check }
    }
}

function New-RestoreExportRequest {
    # Write what became of every message into a file. With: parameters of ConvertTo-RestoreExport
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][string]$Path)

    @{
        Name          = 'Export the list of the restore'
        Slot          = 'RestoreExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($With, $Path)
            $rows = @(ConvertTo-RestoreExport @With)
            Export-CsvFile -Data $rows -Path $Path
            $rows.Count
        }
        Parameters    = @{ With = $With; Path = $Path }
    }
}

function New-EraseChoiceRequest {
    # The messages that can still be erased, as a table with ticks. With: parameters of Get-EraseChoice
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name          = 'Read which messages can be erased'
        Slot          = 'EraseChoice'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($With)
            $rows = @(Get-EraseChoice @With)
            [PSCustomObject]@{ Total = $rows.Count; Table = (ConvertTo-DataTable $rows) }
        }
        Parameters    = @{ With = $With }
    }
}

function New-EraseCheckRequest {
    # Before an erasing is confirmed. With: parameters of Test-Erase
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With)

    @{
        Name        = 'Look at the plan, the copies and the mailboxes'
        Slot        = 'EraseCheck'
        ScriptBlock = {
            param($With)
            Test-Erase @With
        }
        Parameters  = @{ With = $With }
    }
}

function New-EraseRequest {
    # Erase messages for good, or with Check look for those without a known outcome. No slot: what came of
    # it always reaches the window. The control has the outcomes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$With, [switch]$Check)

    @{
        Name        = $Name
        ScriptBlock = {
            param($Connection, $With, $Control, $Check)
            Invoke-PlanErase -Connection $Connection -With $With -Control $Control -Check:$Check
        }
        Parameters  = @{ Connection = $Connection; With = $With; Control = $Control; Check = [bool]$Check }
    }
}

function New-EraseExportRequest {
    # Write what became of every message into a file. With: parameters of ConvertTo-EraseExport
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][string]$Path)

    @{
        Name          = 'Export the list of the erasing'
        Slot          = 'EraseExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($With, $Path)
            $rows = @(ConvertTo-EraseExport @With)
            Export-CsvFile -Data $rows -Path $Path
            $rows.Count
        }
        Parameters    = @{ With = $With; Path = $Path }
    }
}

function New-ReportRequest {
    # The report of an incident, from its folder. File: the page the operator has chosen
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$File)

    @{
        Name          = "Report of $(Split-Path $Path -Leaf)"
        Slot          = 'Report'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($Path, $File)
            Save-IncidentReport -Path $Path -File $File
        }
        Parameters    = @{ Path = $Path; File = $File }
    }
}

function New-DeleteExportRequest {
    # Write what became of every message, or with Verify the last check of every mailbox, into a file
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$With, [switch]$Verify, [Parameter(Mandatory)][string]$Path)

    @{
        Name          = 'Export the list of the deletion'
        Slot          = 'DeleteExport'
        AnyConnection = $true
        NoExchange    = $true
        ScriptBlock   = {
            param($With, $Verify, $Path)
            $rows = @(if ($Verify) { ConvertTo-VerifyExport @With } else { ConvertTo-DeleteExport @With })
            Export-CsvFile -Data $rows -Path $Path
            $rows.Count
        }
        Parameters    = @{ With = $With; Verify = [bool]$Verify; Path = $Path }
    }
}
