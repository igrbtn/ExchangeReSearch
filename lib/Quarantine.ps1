#Requires -Version 5.1
<#
.SYNOPSIS
    Copies of the messages of a plan in the quarantine mailbox, each of them proven. Nothing here
    changes the mailboxes they come from or deletes anything: that is lib/Deletion.ps1.
.DESCRIPTION
    docs/design.md, sections 6 to 8. A copy is made with ExportItems and UploadItems and read
    again. It counts only when MessageId, SearchKey, length and SHA-256 of the content are those
    of its source. One that differs is named and stays where it is.
    Which copy belongs to which message of the plan is told by its folder and by nothing in the
    copy itself: one folder for the plan, in it one for each message. Such a folder is there
    before anything is put into it, so after a lost answer a look into it says whether the copy
    was made.
    In the journal stands first what is going to be put into the quarantine, then what came of it.
    The content of a message is only in memory, of one message at a time. It is never shown,
    opened or written to a file.
#>

# Folders below one folder: Exchange slows down with many thousands
$script:CopyGroup = 1000
# Folders made with one request
$script:CopyFolders = 100
# A request without an answer may still be carried out. Not before this is a copy made once more
$script:CopyAgainSec = 300
# Copies that differ are left in the quarantine. More of them prove nothing more
$script:CopyMostBad = 2
# A copy that cannot be read says nothing of the next one, this many in a row do
$script:CopyMostMute = 3
# Limits below that are rare: the usual one of Exchange for a message, and half of a request without a reason
$script:CopyUsualSize = 10MB
# docs/decisions.md, D18: the one line Exchange adds to the copy of an invitation, of a cancelled
# meeting or of an answer to one. Nothing else may differ, and of no other class
$script:InvitationClass = 'IPM.Schedule.Meeting.*'
$script:InvitationHeader = 'X-MS-Exchange-MessageSentRepresentingType: 1'
# To be looked at: first in the table
$script:CopyOdd = 'FAILED', 'UNKNOWN', 'MOVED OR GONE'
# Code of a deletion that is OK although the server never confirmed it: the message lies in Recoverable Items
$script:OnlyFound = 'OnlyFound'
$script:CopyOutcomes = 'OK', 'FAILED', 'UNKNOWN', 'MOVED OR GONE', 'NOT STARTED'

# --- Before the start --------------------------------------------------------

function ConvertFrom-SizeText {
    # Bytes of '1.5 GB (1,610,612,736 bytes)', as a remote session gives them. -1 without a limit,
    # nothing when it is not known
    [CmdletBinding()]
    param($Value)
    if ("$Value" -match '^\s*Unlimited\s*\z') { return -1L }
    $n = 0L
    if ("$Value" -match '\(([\d\s.,'']+)bytes\)' -and [long]::TryParse(($Matches[1] -replace '\D'), [ref]$n)) { $n }
}

function Format-Size {
    [CmdletBinding()]
    param([Parameter(Mandatory)][long]$Bytes)
    $c = [cultureinfo]::InvariantCulture
    if ($Bytes -lt 1MB) { "$([math]::Max(1, [math]::Ceiling($Bytes / 1KB)).ToString($c)) KB" } elseif ($Bytes -lt 1GB) { "$(($Bytes / 1MB).ToString('0.0', $c)) MB" } else { "$(($Bytes / 1GB).ToString('0.0', $c)) GB" }
}

function Get-QuarantineSpace {
    <#
    .SYNOPSIS
        How much the quota of the mailbox leaves free: Free in bytes (-1 without a quota, nothing
        when it is not known) and Why.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Mailbox)
    $r = [PSCustomObject]@{ Free = $null; Why = '' }
    if (-not (Get-Command Get-MailboxStatistics -ErrorAction SilentlyContinue)) { $r.Why = 'this account has no right to Get-MailboxStatistics'; return $r }
    try { $s = @(Get-MailboxStatistics -Identity "$($Mailbox.ExchangeGuid)" -ErrorAction Stop -WarningAction SilentlyContinue)[0] } catch { $r.Why = "Get-MailboxStatistics failed: $_"; return $r }
    # Nobody has opened it yet: no answer, but no error
    $used = if ($s) { ConvertFrom-SizeText $s.TotalItemSize } else { 0L }
    $limit = if ("$($Mailbox.UseDatabaseQuotaDefaults)" -eq 'False') { ConvertFrom-SizeText $Mailbox.ProhibitSendReceiveQuota } elseif ($s) { ConvertFrom-SizeText $s.DatabaseProhibitSendReceiveQuota }
    if ($null -eq $limit) { $r.Why = 'Exchange did not give the quota of the mailbox' }
    elseif ($limit -lt 0) { $r.Free = -1L }
    elseif ($null -eq $used) { $r.Why = 'Exchange did not give the size of the mailbox' }
    else { $r.Free = [math]::Max(0L, $limit - $used) }
    $r
}

function Read-FolderRight {
    # What this account may do at the top of a mailbox, without doing it: Hierarchy and Contents
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox)
    $request = New-EwsRequest -Name 'GetFolder' -Mailbox $Mailbox
    $shape = Add-EwsNode $request.Operation 'm:FolderShape'
    $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
    $null = Add-EwsNode (Add-EwsNode $shape 't:AdditionalProperties') 't:FieldURI' @{ FieldURI = 'folder:EffectiveRights' }
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderIds') 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' }
    $doc = Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox
    $null = Get-EwsOnly -Document $doc
    $say = { param($Name) $t = Get-EwsText $doc "//t:EffectiveRights/t:$Name"; if ($t) { $t -ceq 'true' } }
    [PSCustomObject]@{ Hierarchy = (& $say 'CreateHierarchy'); Contents = (& $say 'CreateContents') }
}

function Get-WriteRight {
    # Row for the quarantine: may something be put into it. State: Ok, Missing or Unknown
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox)
    try {
        $r = Read-FolderRight -Connection $Connection -Mailbox $Mailbox
        if ($r.Hierarchy -eq $true -and $r.Contents -eq $true) { return [PSCustomObject]@{ State = 'Ok'; Text = "Exchange says that this account may create folders and messages in $Mailbox. Nothing was written to find out"; Failure = $null } }
        if ($r.Hierarchy -eq $false -or $r.Contents -eq $false) { return [PSCustomObject]@{ State = 'Missing'; Text = "This account may read $Mailbox, but create no $(if ($r.Hierarchy -eq $false) { 'folders' } else { 'messages' }) in it. Without it nothing can be copied to the quarantine"; Failure = $null } }
        [PSCustomObject]@{ State = 'Unknown'; Text = "Exchange did not say whether this account may write to $Mailbox"; Failure = $null }
    } catch {
        $f = Get-EwsFailure $_
        [PSCustomObject]@{ State = $(if ($f.Kind -eq 'Refused') { 'Missing' } else { 'Unknown' }); Text = "$Mailbox cannot be opened: $($f.Text)"; Failure = $f }
    }
}

function Test-Quarantine {
    <#
    .SYNOPSIS
        Job before a copy is confirmed: everything that has to be so, each with its reason. Reads
        only. Returns Rows (Name, State: Ok, Stop, Unknown or Note, Text), Messages, Bytes and Ok.
    .DESCRIPTION
        Unknown does not stop the copy and is never taken for enough: the operator reads it
        before he confirms.
    .PARAMETER Left
        Numbers of the messages that are still to be copied; without it all of the plan.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [string]$Quarantine, [int[]]$Left, [string]$Except)
    $rows = New-Object System.Collections.ArrayList
    $say = { param($Name, $State, $Text) $null = $rows.Add([PSCustomObject]@{ Name = $Name; State = $State; Text = $Text }) }
    $result = [PSCustomObject]@{ Rows = @(); Messages = 0; Mailboxes = 0; Bytes = 0L; Ok = $false; Guid = '' }
    $plan = $null
    try { $plan = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256; & $say 'Plan' Ok 'its SHA-256 is that of the journal' } catch { & $say 'Plan' Stop "$_" }
    if ($plan) {
        $want = @($plan.Rows | Where-Object { $_.t -ceq 'item' -and ($null -eq $Left -or $Left -contains $_.no) })
        $result.Messages = $want.Count
        $boxes = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($i in $want) { $result.Bytes += [long]$i.size; $null = $boxes.Add("$($i.mailbox)") }
        $result.Mailboxes = $boxes.Count
    }
    if (-not $Quarantine) { & $say 'Quarantine mailbox' Stop 'none is set. Enter it in Settings, then search again: a plan names its quarantine' }
    else {
        $box = $null
        try {
            $found = @(Get-Mailbox -Identity $Quarantine -ErrorAction Stop -WarningAction SilentlyContinue)
            if ($found.Count -ne 1) { throw "Exchange answered with $($found.Count) mailboxes" }
            $box = $found[0]
            # Its address can be taken away later, and it still has the copies
            $result.Guid = "$($box.ExchangeGuid)"
            & $say 'Quarantine mailbox' Ok "$Quarantine was found"
        } catch { & $say 'Quarantine mailbox' Stop "$Quarantine was not found: $_" }
        if ($plan) {
            # By its GUID too: the list may have it under another address
            $in = @($plan.Rows | Where-Object { $_.t -ceq 'mailbox' -and ("$($_.address)" -eq $Quarantine -or ($box -and "$($_.guid)" -eq "$($box.ExchangeGuid)")) })
            $dark = @($plan.Rows | Where-Object { $_.t -ceq 'mailbox' -and "$($_.guid)" -notmatch '^[0-9A-Fa-f-]{36}\z' }).Count
            if ($in) { & $say 'Not a mailbox of the plan' Stop "$($in[0].address) is the quarantine and was searched as a usual mailbox. Search again" }
            elseif ($dark -or -not $box) { & $say 'Not a mailbox of the plan' Unknown "none of them has its address, but $(if ($box) { "the GUID of $(Format-Count $dark mailbox) is not known" } else { 'its GUID is not known' }): one of them may be the quarantine under another address" }
            else { & $say 'Not a mailbox of the plan' Ok 'the quarantine was not searched' }
        }
        $right = Get-WriteRight -Connection $Connection -Mailbox $Quarantine
        & $say 'Can be written to' $(switch ($right.State) { 'Ok' { 'Ok' } default { 'Stop' } }) $right.Text
        if ($box) {
            $space = Get-QuarantineSpace -Mailbox $box
            $need = Format-Size $result.Bytes
            if ($null -eq $space.Free) { & $say 'Quota of the quarantine' Unknown "not known whether $need fit: $($space.Why)" }
            elseif ($space.Free -lt 0) { & $say 'Quota of the quarantine' Ok 'it has none' }
            elseif ($space.Free -le $result.Bytes) { & $say 'Quota of the quarantine' Stop "$(Format-Size $space.Free) free, and the messages have $need" }
            else { & $say 'Quota of the quarantine' Ok "$(Format-Size $space.Free) free, the messages have $need" }
            if ($plan) {
                # One message above the limit is refused by itself, the others are copied
                $most = [long]($want | Measure-Object -Property size -Maximum).Maximum
                $limit = @('MaxReceiveSize', 'MaxSendSize' | ForEach-Object { ConvertFrom-SizeText $box.$_ } | Where-Object { $_ -gt 0 } | Sort-Object)[0]
                if ($limit -and $most -gt $limit) { & $say 'Size of one message' Unknown "the largest has $(Format-Size $most), and the quarantine mailbox takes $(Format-Size $limit) (MaxReceiveSize, MaxSendSize). What is larger may be left without a copy" }
                elseif (-not $limit -and $most -gt $script:CopyUsualSize) { & $say 'Size of one message' Unknown "the largest has $(Format-Size $most). The quarantine mailbox has no limit of its own, so that of the organization counts, and the role of an operator does not show it" }
                else { & $say 'Size of one message' Ok "the largest has $(Format-Size $most)" }
            }
            if ($plan -and $right.State -eq 'Ok') {
                try {
                    $old = Find-EarlierCopy -Connection $Connection -Mailbox $Quarantine -Item $want -Except $Except
                    if ($old.Copies) { & $say 'Copies of earlier plans' Note "$(Format-Count $old.Copies copy) of $($old.Messages) of these messages $(if ($old.Copies -eq 1) { 'is' } else { 'are' }) in the quarantine already, from $($old.From -join ', '). They stay there, and new ones are made beside them" }
                    else { & $say 'Copies of earlier plans' Ok 'none of these messages' }
                } catch { & $say 'Copies of earlier plans' Unknown "not known whether some of these messages were copied before: $_" }
            }
            & $say 'Disk of its database' Unknown 'not known whether there is room: the role of an operator does not show it'
        }
    }
    $result.Rows = @($rows)
    $result.Ok = $result.Messages -gt 0 -and @($rows | Where-Object { $_.State -eq 'Stop' }).Count -eq 0
    $result
}

# --- One message -------------------------------------------------------------

function Get-EwsOnly {
    # The only answer in it. Throws with the code of Exchange when that is an error
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document)
    $answers = @(Get-EwsNode $Document '//m:ResponseMessages/*')
    if ($answers.Count -ne 1) { throw (New-EwsFailure -Kind Partial -Text "The server gave $($answers.Count) answers to one question") }
    $code = Get-EwsText $answers[0] './m:ResponseCode'
    if ($code -cne 'NoError' -or $answers[0].GetAttribute('ResponseClass') -cne 'Success') { throw (New-EwsFailure -Kind (Get-EwsCodeKind $code) -Code $code -Text "${code}: $(Get-EwsText $answers[0] './m:MessageText')") }
    Write-Output -InputObject $answers[0] -NoEnumerate
}

function Get-InvitationRest {
    <#
    .SYNOPSIS
        The MIME of a message of a meeting without the one line that Exchange adds when it puts a
        copy into a mailbox: Named (how often that header is there), Length and Sha256 of the rest.
        Without Sha256 there is no such line, or it is not exactly that one.
    .DESCRIPTION
        docs/decisions.md, D18. Looked for in the headers of the message itself, to the first empty
        line: never in its text, in an attachment or in a message inside it. Byte for byte with
        its CRLF, the only one of its name, and not continued on the next line.
    #>
    [CmdletBinding()]
    param([byte[]]$Bytes)
    $r = [PSCustomObject]@{ Named = -1; Length = 0L; Sha256 = '' }
    # One character for each byte. Headers that go on for longer than that prove nothing
    $latin = [System.Text.Encoding]::GetEncoding(28591)
    $text = $latin.GetString($Bytes, 0, [math]::Min($Bytes.Length, 1MB))
    $end = [regex]::Match($text, '\A\r?\n|\n\r?\n')
    if (-not $end.Success) { return $r }
    $head = $text.Substring(0, $end.Index + $end.Length)
    $r.Named = [regex]::Matches($head, "(?:\A|[\r\n])$($script:InvitationHeader.Split(':')[0])[ \t]*:", 'IgnoreCase, CultureInvariant').Count
    if ($r.Named -ne 1) { return $r }
    $line = [regex]::Match($head, "(?:\A|(?<=\r\n))$([regex]::Escape($script:InvitationHeader))\r\n(?![ \t])")
    if (-not $line.Success) { return $r }
    $rest = New-Object byte[] ($Bytes.Length - $line.Length)
    [Array]::Copy($Bytes, 0, $rest, 0, $line.Index)
    [Array]::Copy($Bytes, $line.Index + $line.Length, $rest, $line.Index, $rest.Length - $line.Index)
    $r.Length = [long]$rest.Length
    $r.Sha256 = Get-Sha256Text -Bytes $rest
    $r
}

function Read-EwsProof {
    <#
    .SYNOPSIS
        Read one message with its content: MessageId, SearchKey, Length and Sha256 of the MIME,
        ChangeKey, FolderId, Class. Of a message of a meeting also Named, RestLength and RestSha256
        (Get-InvitationRest). The content itself is not kept. Reading marks nothing as read.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$ItemId)
    $request = New-EwsRequest -Name 'GetItem' -Mailbox $Mailbox
    $shape = Add-EwsNode $request.Operation 'm:ItemShape'
    $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
    $null = Add-EwsNode $shape 't:IncludeMimeContent' -Text 'true'
    $more = Add-EwsNode $shape 't:AdditionalProperties'
    foreach ($f in $script:EwsItemFields) { $null = Add-EwsNode $more 't:FieldURI' @{ FieldURI = $f } }
    $null = Add-EwsNode $more 't:ExtendedFieldURI' @{ PropertyTag = '0x300B'; PropertyType = 'Binary' }
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ItemIds') 't:ItemId' @{ Id = $ItemId }
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox)
    $id = @(Get-EwsNode $answer './m:Items/*/t:ItemId')
    if ($id.Count -ne 1 -or $id[0].GetAttribute('Id') -cne $ItemId) { throw (New-EwsFailure -Kind Partial -Text 'The server answered with another message') }
    $folder = @(Get-EwsNode $answer './m:Items/*/t:ParentFolderId')
    $bytes = [Convert]::FromBase64String((Get-EwsText $answer './m:Items/*/t:MimeContent'))
    $class = Get-EwsText $answer './m:Items/*/t:ItemClass'
    $rest = if ($class -clike $script:InvitationClass -and $bytes.Length) { Get-InvitationRest -Bytes $bytes }
    [PSCustomObject]@{
        MessageId = Get-EwsText $answer './m:Items/*/t:InternetMessageId'; SearchKey = Get-EwsText $answer './m:Items/*/t:ExtendedProperty/t:Value'
        Length = [long]$bytes.Length; Sha256 = $(if ($bytes.Length) { Get-Sha256Text -Bytes $bytes } else { '' })
        ChangeKey = $id[0].GetAttribute('ChangeKey'); FolderId = $(if ($folder) { $folder[0].GetAttribute('Id') } else { '' }); Class = $class
        Named = $(if ($rest) { $rest.Named } else { -1 }); RestLength = $(if ($rest) { $rest.Length } else { 0L }); RestSha256 = "$($rest.Sha256)"
    }
}

function Compare-EwsProof {
    <#
    .SYNOPSIS
        What keeps a copy from being proven, or nothing. All four have to be the same, and what
        the server did not give proves nothing. The content of a message of a meeting may have
        one known line more: Test-InvitationCopy.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Source, [Parameter(Mandatory)]$Copy)
    $wrong = @(
        if ("$($Source.MessageId)" -cne "$($Copy.MessageId)") { 'its MessageId is another one' }
        # A calendar entry has none
        elseif (-not "$($Source.MessageId)" -and "$($Source.Class)" -notlike 'IPM.Appointment*') { 'the server gave no MessageId' }
        if ("$($Source.SearchKey)" -cne "$($Copy.SearchKey)") { 'its SearchKey is another one' } elseif (-not "$($Source.SearchKey)") { 'the server gave no SearchKey' }
        if (Test-InvitationCopy -Source $Source -Copy $Copy) { }
        elseif ([long]$Source.Length -ne [long]$Copy.Length) { "its content has $($Copy.Length) bytes instead of $($Source.Length)" }
        elseif ("$($Source.Sha256)" -cne "$($Copy.Sha256)") { 'the SHA-256 of its content is another one' } elseif (-not "$($Source.Sha256)") { 'the server gave no content' }
    )
    $wrong -join ', '
}

function Test-InvitationCopy {
    <#
    .SYNOPSIS
        Whether the content of a copy is that of its message, but for the one line that Exchange
        adds to the header of a message of a meeting (docs/decisions.md, D18). MessageId and
        SearchKey are not looked at here.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Source, [Parameter(Mandatory)]$Copy)
    "$($Source.Class)" -clike $script:InvitationClass -and "$($Source.Class)" -ceq "$($Copy.Class)" -and
    # The source has no such header at all, not even another one of that name
    $Source.Named -eq 0 -and $Copy.Named -eq 1 -and
    "$($Source.Sha256)" -and [long]$Copy.RestLength -eq [long]$Source.Length -and "$($Copy.RestSha256)" -ceq "$($Source.Sha256)"
}

function Export-EwsItem {
    # A message as Exchange packs it for another mailbox: text to hand on as it is
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$ItemId)
    $request = New-EwsRequest -Name 'ExportItems' -Mailbox $Mailbox
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ItemIds') 't:ItemId' @{ Id = $ItemId }
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox)
    $data = Get-EwsText $answer './m:Data'
    if (-not $data) { throw (New-EwsFailure -Kind Partial -Text 'The server gave no data of the message') }
    $data
}

function Import-EwsItem {
    # Put such a text into a folder of the quarantine as a new message. Returns its ItemId
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$FolderId, [Parameter(Mandatory)][string]$Data)
    $request = New-EwsRequest -Name 'UploadItems' -Mailbox $Mailbox
    $item = Add-EwsNode (Add-EwsNode $request.Operation 'm:Items') 't:Item' @{ CreateAction = 'CreateNew' }
    $null = Add-EwsNode $item 't:ParentFolderId' @{ Id = $FolderId }
    $null = Add-EwsNode $item 't:Data' -Text $Data
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox)
    $id = @(Get-EwsNode $answer './m:ItemId')
    if ($id.Count -ne 1) { throw (New-EwsFailure -Kind Partial -Text 'The server did not say which message it has made') }
    $id[0].GetAttribute('Id')
}

function Get-CopyConnection {
    # A large message needs longer than a small one: a second more for each 250 KB
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [long]$Bytes)
    $c = $Connection.Clone()
    $c.TimeoutSec = $Connection.TimeoutSec + [int][math]::Min(3600, $Bytes / 250KB)
    $c
}

# --- Folders in the quarantine -----------------------------------------------

function Get-CopyFolderName {
    <#
    .SYNOPSIS
        Name of the folder of a plan. Its numbers alone are not enough: every operator counts his
        incidents by himself, so the beginning of the SHA-256 of the plan is in it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Incident, [Parameter(Mandatory)][int]$Plan, [Parameter(Mandatory)][string]$Sha256)
    '{0} plan {1:000} {2}' -f $Incident, $Plan, $Sha256.Substring(0, 12)
}

function Get-CopyEntryName {
    # Folder of one message: its number in the plan. The address is only for who looks into it
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Mailbox)
    $name = '{0:00000} {1}' -f $No, ($Mailbox -replace '[\\/]', '_')
    $name.Substring(0, [math]::Min(200, $name.Length)).Trim()
}

function Get-CopyGroupName {
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No)
    $first = [math]::Floor(($No - 1) / $script:CopyGroup) * $script:CopyGroup + 1
    '{0:00000}-{1:00000}' -f $first, ($first + $script:CopyGroup - 1)
}

function Find-CopyFolder {
    # Id of the folder of a plan at the top of the quarantine, or nothing
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$Name)
    $request = New-EwsRequest -Name 'FindFolder' -With @{ Traversal = 'Shallow' } -Mailbox $Mailbox
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderShape') 't:BaseShape' -Text 'IdOnly'
    $same = Add-EwsNode (Add-EwsNode $request.Operation 'm:Restriction') 't:IsEqualTo'
    $null = Add-EwsNode $same 't:FieldURI' @{ FieldURI = 'folder:DisplayName' }
    $null = Add-EwsNode (Add-EwsNode $same 't:FieldURIOrConstant') 't:Constant' @{ Value = $Name }
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ParentFolderIds') 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' }
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox)
    $found = @(Get-EwsNode $answer './m:RootFolder/t:Folders/*/t:FolderId')
    if ($found.Count -gt 1) { throw (New-EwsFailure -Kind Partial -Text "The quarantine has $($found.Count) folders named $Name") }
    if ($found) { $found[0].GetAttribute('Id') }
}

function Read-CopyFolder {
    <#
    .SYNOPSIS
        What is in the folder of a plan: Entry (by the number of the message: Id and Count),
        Group (ids by name) and Total, the messages in all of it, wherever they lie.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$FolderId)
    $r = @{ Entry = @{}; Group = @{}; Total = 0 }
    $list = @(Read-EwsList -Connection $Connection -Ask @{ Name = 'FindFolder'; Mailbox = $Mailbox; Count = $true } -Parent $FolderId)[0]
    if ($list.Error) { throw (New-EwsFailure -Kind $list.Kind -Text "The folder of the plan in the quarantine cannot be read: $($list.Error)") }
    foreach ($id in $list.Nodes.Keys) {
        $name = Get-EwsText $list.Nodes[$id] './t:DisplayName'
        $count = 0
        if (-not [int]::TryParse((Get-EwsText $list.Nodes[$id] './t:TotalCount'), [ref]$count)) { throw (New-EwsFailure -Kind Partial -Text "How many messages are in $name of the quarantine is not known") }
        $r.Total += $count
        if ($name -match '^\d{5}-\d{5}\z') { $r.Group[$name] = $id }
        elseif ($name -match '^(\d{5,9})( |\z)') {
            $no = [int]$Matches[1]
            if ($r.Entry[$no]) { throw (New-EwsFailure -Kind Partial -Text "The quarantine has two folders for the message $no") }
            $r.Entry[$no] = @{ Id = $id; Count = $count }
        }
    }
    $r
}

function Find-EarlierCopy {
    <#
    .SYNOPSIS
        Copies of these messages that other plans have left in the quarantine, whoever made
        them: Copies, Messages (how many of these have one) and From, the names of the plans.
    .DESCRIPTION
        A copy belongs to a message when it lies in a folder of the same mailbox and has the same
        MessageId and SearchKey. Its content is not compared here: this is a number to know
        before more copies are made, and proves nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Item, [string]$Except)
    $result = [PSCustomObject]@{ Copies = 0; Messages = 0; From = @() }
    $keyOf = { param($Box, $Mid, $Key) "$("$Box".ToLowerInvariant())`n$Mid`n$Key" }
    $wanted = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $boxes = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($i in $Item) { $box = (Get-CopyEntryName -No 1 -Mailbox $i.mailbox).Substring(6); $null = $boxes.Add($box); $wanted[(& $keyOf $box $i.messageId $i.searchKey)] = $false }
    $list = @(Read-EwsList -Connection $Connection -Ask @{ Name = 'FindFolder'; Mailbox = $Mailbox; Count = $true } -Parent 'msgfolderroot')[0]
    if ($list.Error) { throw $list.Error }
    $folder = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($id in $list.Nodes.Keys) { $n = $list.Nodes[$id]; $folder[$id] = @{ Name = (Get-EwsText $n './t:DisplayName'); Above = @(Get-EwsNode $n './t:ParentFolderId')[0].GetAttribute('Id'); Count = (Get-EwsText $n './t:TotalCount') } }
    $look = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($id in $folder.Keys) {
        $f = $folder[$id]
        if ($f.Count -eq '0' -or $f.Name -notmatch '^\d{5,9} (.+)\z' -or -not $boxes.Contains($Matches[1])) { continue }
        $box = $Matches[1]
        $top = $folder[$f.Above]
        if ($top -and $top.Name -match '^\d{5}-\d{5}\z') { $top = $folder[$top.Above] }
        if ($top -and $top.Name -ne $Except -and $top.Name -match '^(INC-\d+-\d+ plan \d+) [0-9A-Fa-f]{12}\z') { $look[$id] = @{ Box = $box; Plan = $Matches[1] } }
    }
    if ($look.Count -eq 0) { return $result }
    $from = New-Object 'System.Collections.Generic.SortedSet[string]'
    foreach ($r in Read-EwsList -Connection $Connection -Ask @{ Name = 'FindItem'; Mailbox = $Mailbox } -Parent @($look.Keys)) {
        if ($r.Error) { throw $r.Error }
        foreach ($n in $r.Nodes.Values) {
            $key = & $keyOf $look[$r.Parent].Box (Get-EwsText $n './t:InternetMessageId') (ConvertFrom-EwsItem -Node $n -Address $Mailbox -Place @{} -Paths @{}).SearchKey
            if (-not $wanted.ContainsKey($key)) { continue }
            $wanted[$key] = $true
            $result.Copies++
            $null = $from.Add($look[$r.Parent].Plan)
        }
    }
    $result.Messages = @($wanted.Values | Where-Object { $_ }).Count
    $result.From = @($from)
    $result
}

function New-CopyFolder {
    # Folders with these names in one of the quarantine, or at its top. One that is there already is none of its errors
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [string]$ParentId, [Parameter(Mandatory)][string[]]$Name)
    $request = New-EwsRequest -Name 'CreateFolder' -Mailbox $Mailbox
    $parent = Add-EwsNode $request.Operation 'm:ParentFolderId'
    if ($ParentId) { $null = Add-EwsNode $parent 't:FolderId' @{ Id = $ParentId } } else { $null = Add-EwsNode $parent 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' } }
    $folders = Add-EwsNode $request.Operation 'm:Folders'
    foreach ($n in $Name) {
        $f = Add-EwsNode $folders 't:Folder'
        $null = Add-EwsNode $f 't:FolderClass' -Text 'IPF.Note'
        $null = Add-EwsNode $f 't:DisplayName' -Text $n
    }
    $doc = Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox
    foreach ($a in Get-EwsNode $doc '//m:ResponseMessages/*') {
        $code = Get-EwsText $a './m:ResponseCode'
        if ($code -cnotin 'NoError', 'ErrorFolderExists') { throw (New-EwsFailure -Kind (Get-EwsCodeKind $code) -Code $code -Text "A folder in the quarantine could not be created. ${code}: $(Get-EwsText $a './m:MessageText')") }
    }
}

function Initialize-CopyFolder {
    <#
    .SYNOPSIS
        Create the folders that are missing for these messages and read them again. Fills Folder
        and FolderId of the run. Folders that were made before are found by their names.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Item)
    $to = @{ Connection = $Run.Connection; Mailbox = $Run.Quarantine }
    $Run.FolderId = Find-CopyFolder @to -Name $Run.Name
    $Run.Folder = if ($Run.FolderId) { Read-CopyFolder @to -FolderId $Run.FolderId } else { @{ Entry = @{}; Group = @{}; Total = 0 } }
    $missing = @($Item | Where-Object { -not $Run.Folder.Entry[[int]$_.no] })
    if ($missing.Count -eq 0) { return }
    $entry = Add-IncidentEntry -Incident $Run.Incident -Type INTENT -With @{ action = 'Folder'; plan = $Run.Plan; run = $Run.Number; mailbox = $Run.Quarantine; folder = $Run.Name; count = $missing.Count }
    try {
        if (-not $Run.FolderId) {
            New-CopyFolder @to -Name $Run.Name
            $Run.FolderId = Find-CopyFolder @to -Name $Run.Name
            if (-not $Run.FolderId) { throw (New-EwsFailure -Kind Partial -Text 'The folder of the plan was created in the quarantine and is not there') }
        }
        # In one plan of many the numbers lie in folders of a thousand
        $parts = [ordered]@{}
        if ($Run.Total -gt $script:CopyGroup) {
            foreach ($i in $missing) { $g = Get-CopyGroupName -No $i.no; if (-not $parts.Contains($g)) { $parts[$g] = New-Object System.Collections.ArrayList }; $null = $parts[$g].Add($i) }
            $new = @($parts.Keys | Where-Object { -not $Run.Folder.Group[$_] })
            if ($new) { New-CopyFolder @to -ParentId $Run.FolderId -Name $new; $Run.Folder = Read-CopyFolder @to -FolderId $Run.FolderId }
        } else { $parts[''] = $missing }
        foreach ($g in @($parts.Keys)) {
            $parent = if ($g) { $Run.Folder.Group[$g] } else { $Run.FolderId }
            $names = @($parts[$g] | ForEach-Object { Get-CopyEntryName -No $_.no -Mailbox $_.mailbox })
            for ($k = 0; $k -lt $names.Count; $k += $script:CopyFolders) {
                if ($Run.Control.Stop) { break }
                New-CopyFolder @to -ParentId $parent -Name @($names[$k..([math]::Min($k + $script:CopyFolders, $names.Count) - 1)])
            }
        }
        $Run.Folder = Read-CopyFolder @to -FolderId $Run.FolderId
        if (-not $Run.Control.Stop) { foreach ($i in $missing) { if (-not $Run.Folder.Entry[[int]$i.no]) { throw (New-EwsFailure -Kind Partial -Text "The folder for the message $($i.no) was created in the quarantine and is not there") } } }
        $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $entry; action = 'Folder'; plan = $Run.Plan; run = $Run.Number; result = 'OK'; folderId = $Run.FolderId }
    } catch {
        $why = $_
        # Folders alone are no copies: the next run finds those that were made
        if (-not $Run.Incident.Damage) { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $entry; action = 'Folder'; plan = $Run.Plan; run = $Run.Number; result = 'FAILED'; reason = "$why" } }
        throw $why
    }
}

function Read-CopyId {
    # ItemIds of the messages in the folder of one message
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][int]$No)
    $folder = $Run.Folder.Entry[$No]
    if (-not $folder) { return }
    $request = New-EwsRequest -Name 'FindItem' -With @{ Traversal = 'Shallow' } -Mailbox $Run.Quarantine
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ItemShape') 't:BaseShape' -Text 'IdOnly'
    $null = Add-EwsNode $request.Operation 'm:IndexedPageItemView' @{ MaxEntriesReturned = 100; Offset = 0; BasePoint = 'Beginning' }
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:ParentFolderIds') 't:FolderId' @{ Id = $folder.Id }
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Run.Connection -Request $request -Mailbox $Run.Quarantine)
    $ids = @(Get-EwsNode $answer './m:RootFolder/t:Items/*/t:ItemId' | ForEach-Object { $_.GetAttribute('Id') })
    $folder.Count = $ids.Count
    $ids
}

# --- Outcomes ----------------------------------------------------------------

function New-CopyOutcome {
    <#
    .SYNOPSIS
        What is known of one message of the plan and its copy, as the journal has it.
    .DESCRIPTION
        length and sha256 are those of the source when it was read, copyLength and copySha256
        those of the copy. named: how often the source has the header of D18, -1 for not known.
        proof: exact, or one header more, and then copyRestLength and copyRestSha256 are those of
        the copy without it. changeKey: of the source when it was copied, empty from an earlier version. bad: ItemIds of copies that are not the same. extra: what else lies in the
        folder of the message. at: when a lost copy was looked for the first time. looked: Check unknown
        has asked for it, whatever came of that.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, [string]$Outcome = 'NOT STARTED', [string]$Code, [string]$Reason, $Source, $Former)
    $r = [PSCustomObject][ordered]@{ no = $No; outcome = $Outcome; code = $Code; reason = $Reason; messageId = ''; searchKey = ''; class = ''; length = 0L; sha256 = ''; named = -1; changeKey = ''; changed = $false; copyId = ''; copyLength = 0L; copySha256 = ''; copyRestLength = 0L; copyRestSha256 = ''; proof = ''; bad = @($Former.bad | Where-Object { $_ }); extra = @(); at = ''; looked = $false }
    if ($Source) { $r.messageId = "$($Source.MessageId)"; $r.searchKey = "$($Source.SearchKey)"; $r.class = "$($Source.Class)"; $r.length = [long]$Source.Length; $r.sha256 = "$($Source.Sha256)"; $r.named = [int]$Source.Named; $r.changeKey = "$($Source.ChangeKey)" }
    $r
}

function New-CopyControl {
    # What the job shares with the window: the messages, their outcomes and the numbers of both
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Total, [hashtable]$Outcome = @{})
    $c = [hashtable]::Synchronized(@{ Total = $Total; Rows = @(); Outcome = @{}; Stop = $false; Reason = ''; Lost = ''; Now = ''; Changes = 0; Bytes = 0L; InFolder = $null; InList = 0; File = ''; Sha256 = ''; Ok = 0; Failed = 0; Unknown = 0; Gone = 0; NotStarted = $Total; Bad = 0; Marked = 0; OnlyFound = 0; Odd = @{}; Ready = $null })
    # Not one by one with Set-CopyOutcome: with thousands of them the window would wait
    $of = @{ Ok = 0; Failed = 0; Unknown = 0; Gone = 0; NotStarted = 0 }
    foreach ($o in $Outcome.Values) {
        $c.Outcome[[int]$o.no] = $o
        $of[(Get-OutcomeCount "$($o.outcome)")]++
        if ($script:CopyOdd -ccontains $o.outcome -or $o.extra) { $c.Odd[[int]$o.no] = $true }
        if ($o.bad) { $c.Bad += @($o.bad).Count }
        if ($o.outcome -ceq 'OK' -and $o.proof -ceq 'one header more') { $c.Marked++ }
        if ($o.outcome -ceq 'OK' -and $o.code -ceq $script:OnlyFound) { $c.OnlyFound++ }
    }
    $of.NotStarted += $Total - $Outcome.Count
    foreach ($name in $of.Keys) { $c[$name] = $of[$name] }
    $c
}

function Copy-CopyControl {
    # A control of its own for the next run, with what the last one has left. Nothing is counted
    # again: this runs in the thread of the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    $c = New-CopyControl -Total $Control.Total
    Invoke-SearchLocked $Control {
        foreach ($name in 'Ok', 'Failed', 'Unknown', 'Gone', 'NotStarted', 'Bad', 'Marked', 'OnlyFound') { $c[$name] = $Control[$name] }
        $c.Outcome = $Control.Outcome.Clone(); $c.Odd = $Control.Odd.Clone()
    }
    $c
}

function Get-OutcomeCount {
    # Name of the number an outcome is counted in
    param([string]$Outcome)
    switch -CaseSensitive ($Outcome) { 'OK' { 'Ok' } 'FAILED' { 'Failed' } 'UNKNOWN' { 'Unknown' } 'MOVED OR GONE' { 'Gone' } default { 'NotStarted' } }
}

function Set-CopyOutcome {
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)]$Outcome)
    Invoke-SearchLocked $Control {
        $old = $Control.Outcome[[int]$Outcome.no]
        $Control[(Get-OutcomeCount "$($old.outcome)")]--
        $Control[(Get-OutcomeCount "$($Outcome.outcome)")]++
        $Control.Bad += @($Outcome.bad).Count - $(if ($old) { @($old.bad).Count } else { 0 })
        foreach ($x in @($old, -1), @($Outcome, 1)) {
            if ($x[0].outcome -ceq 'OK' -and $x[0].proof -ceq 'one header more') { $Control.Marked += $x[1] }
            if ($x[0].outcome -ceq 'OK' -and $x[0].code -ceq $script:OnlyFound) { $Control.OnlyFound += $x[1] }
        }
        $Control.Outcome[[int]$Outcome.no] = $Outcome
        if ($script:CopyOdd -ccontains $Outcome.outcome -or $Outcome.extra) { $Control.Odd[[int]$Outcome.no] = $true } else { $Control.Odd.Remove([int]$Outcome.no) }
        $Control.Changes++
    }
}

function Get-CopyOutcome {
    # All of them as they are now, by number
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    Invoke-SearchLocked $Control { $Control.Outcome.Clone() }
}

function Save-CopyOutcome {
    # The outcome of an entry INTENT: on the disk first, then for the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][int]$Entry, [Parameter(Mandatory)][string]$Action, [Parameter(Mandatory)]$Outcome)
    # Only a proven copy that is there has a proof, whatever it was made of
    if ($Outcome.outcome -cne 'OK') { $Outcome.proof = '' }
    try { $null = Add-IncidentEntry -Incident $Run.Incident -Type RESULT -With @{ of = $Entry; action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; items = @($Outcome) } }
    catch {
        if ($Action -ceq 'Copy') {
            # The next start will not know it either
            $Outcome.outcome = 'UNKNOWN'; $Outcome.code = 'NotWritten'; $Outcome.reason = "its outcome is not in the journal: $_"
            Set-CopyOutcome -Control $Run.Control -Outcome $Outcome
        }
        throw
    }
    Set-CopyOutcome -Control $Run.Control -Outcome $Outcome
}

function Add-CopyIntent {
    # What is going to be put into the quarantine, or only looked for. Throws when that is not on the disk
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Item, [Parameter(Mandatory)][ValidateSet('Copy', 'Check')][string]$Action, $Outcome)
    $Run.Batch++
    $with = @{ action = $Action; plan = $Run.Plan; run = $Run.Number; batch = $Run.Batch; mailbox = "$($Item.mailbox)"; items = @([int]$Item.no) }
    # With it a copy can be compared after a restart, also when the message itself has gone meanwhile
    if ($Outcome) { $with.source = $Outcome }
    Add-IncidentEntry -Incident $Run.Incident -Type INTENT -With $with
}

function Test-SizeRefusal {
    # IIS and EWS do not say that a request was too large, only that they do not take it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Failure, [long]$Bytes)
    $Failure.Code -cin 'HTTP 400', 'HTTP 404', 'HTTP 413' -and $Bytes -gt $script:CopyUsualSize
}

function Get-CopyErrorText {
    # The reason of a failure. Size has its own words: the limits belong to different places
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Failure, [Parameter(Mandatory)][string]$Step, [long]$Bytes)
    if ($Failure.Code -cin 'ErrorMessageSizeExceeded', 'ErrorDataSizeLimitExceeded', 'ErrorAttachmentSizeLimitExceeded') { return "$Step`: too large for a limit of Exchange on the size of a message, it has $(Format-Size $Bytes). An administrator raises MaxReceiveSize and MaxSendSize of the quarantine mailbox. $($Failure.Text)" }
    if (Test-SizeRefusal -Failure $Failure -Bytes $Bytes) { return "$Step`: the server took no request of this size. The message has $(Format-Size $Bytes), and EWS and IIS limit the size of a request (maxReceivedMessageSize, maxAllowedContentLength). $($Failure.Text)" }
    "$Step`: $($Failure.Text)"
}

# --- The copy ----------------------------------------------------------------

function Find-ProvenCopy {
    <#
    .SYNOPSIS
        Look at the copies in the folder of a message. Returns the outcome when one of them is the
        same as the source, FAILED with their ids when none is, and nothing when there is no copy.
    .PARAMETER Outcome
        New-CopyOutcome with what is known of the source.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Outcome, [AllowEmptyCollection()][string[]]$Id, [string]$SourceId)
    if (-not $Id) { return }
    $bad = @(); $why = ''
    $source = [PSCustomObject]@{ MessageId = $Outcome.messageId; SearchKey = $Outcome.searchKey; Length = $Outcome.length; Sha256 = $Outcome.sha256; Class = $Outcome.class; Named = $Outcome.named }
    $to = Get-CopyConnection -Connection $Run.Connection -Bytes (2 * $Outcome.length)
    $good = @()
    foreach ($one in $Id) {
        $copy = Read-EwsProof -Connection $to -Mailbox $Run.Quarantine -ItemId $one
        $wrong = @(
            if ($one -ceq $SourceId) { 'the server named the message itself as its copy' }
            elseif ($copy.FolderId -cne $Run.Folder.Entry[[int]$Outcome.no].Id) { 'it does not lie in the folder of its message' }
            Compare-EwsProof -Source $source -Copy $copy
        ).Where({ $_ }) -join ', '
        if ($wrong) { $bad += $one; $why = $wrong; $last = $copy } else { $good += $one; $proof = $copy }
    }
    $r = $Outcome.PSObject.Copy()
    $r.bad = @($bad)
    $r.extra = @()
    if ($good) {
        $r.extra = @($good | Select-Object -SkipLast 1)
        $r.outcome = 'OK'; $r.code = ''; $r.copyId = $good[-1]; $r.copyLength = $proof.Length; $r.copySha256 = $proof.Sha256
        $r.proof = if ($proof.Length -eq $source.Length -and $proof.Sha256 -ceq $source.Sha256) { 'exact' } else { 'one header more' }
        if ($r.proof -cne 'exact') { $r.copyRestLength = $proof.RestLength; $r.copyRestSha256 = $proof.RestSha256 }
        $r.reason = @(
            if ($r.proof -cne 'exact') { 'proven but for one header that Exchange adds to the copy of an invitation' }
            if ($good.Count -gt 1) { "there are $($good.Count) copies of it, all the same" }
        ) -join '; '
    } else {
        $r.outcome = 'FAILED'; $r.code = 'NotProven'; $r.copyId = $bad[-1]; $r.copyLength = $last.Length; $r.copySha256 = $last.Sha256
        $r.reason = "the copy is not proven: $why. It stays in the quarantine"
    }
    $r
}

function Test-QuarantineSilent {
    <#
    .SYNOPSIS
        After a request to the quarantine without an answer: is it the whole mailbox, or only that
        one message? Asks for the folder of the plan. Returns why it is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run)
    Test-MailboxSilent -Connection $Run.Connection -Mailbox $Run.Quarantine -FolderId $Run.FolderId
}

function Test-MailboxSilent {
    # The same for any mailbox and a folder of it
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$FolderId)
    $quick = $Connection.Clone()
    $quick.TimeoutSec = [math]::Min($quick.TimeoutSec, 30)
    $request = New-EwsRequest -Name 'GetFolder' -Mailbox $Mailbox
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderShape') 't:BaseShape' -Text 'IdOnly'
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderIds') 't:FolderId' @{ Id = $FolderId }
    try { $null = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $quick -Request $request -Mailbox $Mailbox) }
    catch { $f = Get-EwsFailure $_; if ($f.Kind -in $script:SilentKinds) { $f.Text } }
}

function Resolve-UnknownCopy {
    <#
    .SYNOPSIS
        Whether a copy without an outcome was made after all: a look into its folder. Reads only.
        Not there means NOT STARTED only at the second look, five minutes after the first: a
        server may carry out a lost request late. A quarantine that does not answer ends the run,
        one copy that cannot be read does not.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Item, [Parameter(Mandatory)]$Former)
    $new = $Former.PSObject.Copy()
    $entry = Add-CopyIntent -Run $Run -Item $Item -Action Check
    try {
        $known = @($Former.bad | Where-Object { $_ })
        $ids = @(Read-CopyId -Run $Run -No $Item.no | Where-Object { $known -cnotcontains $_ })
        $found = Find-ProvenCopy -Run $Run -Outcome $new -Id $ids -SourceId $Item.itemId
        if ($found) { $new = $found; $new.bad = @($known + @($found.bad)); if ($new.outcome -ceq 'OK') { $new.reason = @($new.reason, 'found in the quarantine after its outcome was lost' | Where-Object { $_ }) -join '; ' } }
        else {
            $first = ConvertTo-UtcTime $Former.at
            $now = [datetime]::UtcNow
            if ($first -and ($now - $first).TotalSeconds -ge $script:CopyAgainSec) { $new = New-CopyOutcome -No $Item.no -Code 'NotThere' -Reason 'looked for twice, no copy was made' -Former $Former }
            else {
                if (-not $first) { $first = $now; $new.at = Format-UtcTime $now }
                $new.looked = $true
                $new.code = 'NotFound'
                $new.reason = "no copy is in the quarantine yet. The server may still be working on it: check again after $($first.AddSeconds($script:CopyAgainSec).ToLocalTime().ToString('HH:mm:ss', [cultureinfo]::InvariantCulture))"
            }
        }
        $silent = ''
    } catch {
        $f = Get-EwsFailure $_
        $silent = if ($f.Kind -in $script:SilentKinds) { Test-QuarantineSilent -Run $Run }
        $new = $Former.PSObject.Copy()
        $new.looked = $true
        $new.reason = "the quarantine could not be looked into: $($f.Text)"
    }
    Save-CopyOutcome -Run $Run -Entry $entry -Action Check -Outcome $new
    # It is the same one for every message
    if ($silent) { $Run.Control.Lost = "the quarantine did not answer: $silent" }
}

function Clear-CopyMemory {
    # A large message leaves hundreds of MB behind with each request. .NET would keep them until the next ones are there too
    [CmdletBinding()]
    param([long]$Bytes)
    if ($Bytes -gt $script:CopyUsualSize) { [System.GC]::Collect() }
}

function Copy-PlanItem {
    <#
    .SYNOPSIS
        One message of the plan: compare it with the plan, copy it, prove the copy. Writes the
        outcome. Returns why the server is silent, or nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$Item)
    $no = [int]$Item.no
    $former = $Run.Control.Outcome[$no]
    $source = $null
    $silent = ''
    # Before anything was sent to the quarantine: what came of it is an entry of its own
    $tell = {
        param($Outcome, $Code, $Reason)
        Save-CopyOutcome -Run $Run -Entry (Add-CopyIntent -Run $Run -Item $Item -Action Check) -Action Check -Outcome (New-CopyOutcome -No $no -Outcome $Outcome -Code $Code -Reason $Reason -Source $source -Former $former)
    }
    $from = Get-CopyConnection -Connection $Run.Connection -Bytes (2 * [long]$Item.size)
    try { $source = Read-EwsProof -Connection $from -Mailbox $Item.mailbox -ItemId $Item.itemId }
    catch {
        $f = Get-EwsFailure $_
        if ($f.Code -ceq 'ErrorItemNotFound') { & $tell 'MOVED OR GONE' $f.Code 'it is not at its place any more: moved or deleted since the search'; return }
        if ($f.Kind -in $script:SilentKinds) { & $tell 'NOT STARTED' $f.Kind "not read: $($f.Text)"; return $f.Text }
        & $tell 'FAILED' $(if ($f.Code) { $f.Code } else { $f.Kind }) (Get-CopyErrorText -Failure $f -Step 'the message could not be read' -Bytes $Item.size); return
    }
    Clear-CopyMemory -Bytes $source.Length
    if ($source.FolderId -cne "$($Item.folderId)") { & $tell 'MOVED OR GONE' 'Moved' 'it lies in another folder than in the plan'; return }
    # Of a calendar entry only the beginning may be in the plan
    $same = if ($Item.cut -eq $false) { $source.MessageId -ceq "$($Item.messageId)" } else { $source.MessageId.StartsWith("$($Item.messageId)", [System.StringComparison]::Ordinal) }
    if (-not $same -or $source.SearchKey -cne "$($Item.searchKey)") { & $tell 'FAILED' 'OtherMessage' 'under its id there is another message than in the plan now, it was not copied'; return }
    $new = New-CopyOutcome -No $no -Source $source -Former $former
    # Marked as read, for example. What it is has just been compared
    $new.changed = "$($Item.changeKey)" -and $source.ChangeKey -cne "$($Item.changeKey)"
    $note = if ($new.changed) { 'it was changed since the search (a mark as read is enough), its MessageId and SearchKey are the same' } else { '' }
    try {
        # A copy that is there is not made again. One that differs may be made once more
        $there = @(if ($Run.Folder.Entry[$no].Count -gt 0) { Read-CopyId -Run $Run -No $no })
        $found = Find-ProvenCopy -Run $Run -Outcome $new -Id $there -SourceId $Item.itemId
        if ($found -and ($found.outcome -ceq 'OK' -or $there.Count -ge $script:CopyMostBad)) {
            if ($found.outcome -cne 'OK') { $found.reason = "$($there.Count) copies were made and none is the same: $($found.reason)" }
            Save-CopyOutcome -Run $Run -Entry (Add-CopyIntent -Run $Run -Item $Item -Action Check) -Action Check -Outcome $found
            return
        }
        $new.bad = @($there)
    } catch {
        if ($Run.Incident.Damage -or "$_" -like 'The journal of the incident*') { throw }
        # Not the mailbox of the message: the quarantine, and that is the same one for all
        $f = Get-EwsFailure $_
        $quiet = $f.Kind -in $script:SilentKinds
        $all = if ($quiet) { Test-QuarantineSilent -Run $Run }
        & $tell $(if ($quiet) { 'NOT STARTED' } else { 'FAILED' }) $(if ($f.Code) { $f.Code } else { $f.Kind }) "its folder in the quarantine could not be looked into: $($f.Text)"
        if ($all) { $Run.Control.Lost = "the quarantine did not answer: $all" }
        return
    }
    try { $data = Export-EwsItem -Connection $from -Mailbox $Item.mailbox -ItemId $Item.itemId }
    catch {
        $f = Get-EwsFailure $_
        if ($f.Kind -in $script:SilentKinds) { & $tell 'NOT STARTED' $f.Kind "not copied: $($f.Text)"; return $f.Text }
        & $tell 'FAILED' $(if ($f.Code) { $f.Code } else { $f.Kind }) (Get-CopyErrorText -Failure $f -Step 'the message could not be exported' -Bytes $Item.size); return
    }
    Clear-CopyMemory -Bytes $source.Length
    $entry = Add-CopyIntent -Run $Run -Item $Item -Action Copy -Outcome $new
    $made = ''
    $f = $null
    try { $made = Import-EwsItem -Connection $from -Mailbox $Run.Quarantine -FolderId $Run.Folder.Entry[$no].Id -Data $data }
    catch { $f = Get-EwsFailure $_ }
    $data = $null
    Clear-CopyMemory -Bytes $source.Length
    $before = @($new.bad)
    try {
        # Whatever was answered, the folder says what is there: nothing, one, or two of one request
        if ($f.Kind -cne 'NotAllowed') {
            $there = @(Read-CopyId -Run $Run -No $no | Where-Object { $before -cnotcontains $_ })
            $made = @(if ($made -and $there -cnotcontains $made) { $made }) + $there
        }
        if ($made) {
            $new = Find-ProvenCopy -Run $Run -Outcome $new -Id @($made) -SourceId $Item.itemId
            $new.bad = @($before + @($new.bad))
            if ($new.outcome -ceq 'OK') { $new.reason = @($new.reason, $note, $(if ($f) { 'the answer was lost, the copy was found' }) | Where-Object { $_ }) -join '; ' }
        }
        # Exchange itself has said no, and there is nothing
        elseif ($f.Kind -ceq 'NotAllowed' -or (Test-SizeRefusal -Failure $f -Bytes $new.length) -or ($f.Code -cmatch '^Error' -and $f.Code -cnotmatch 'Timeout|InternalServer')) {
            $new.outcome = 'FAILED'; $new.code = $(if ($f.Code) { $f.Code } else { $f.Kind }); $new.reason = Get-CopyErrorText -Failure $f -Step 'the copy was not made' -Bytes $new.length
        }
        else { $new.outcome = 'UNKNOWN'; $new.code = 'NotFound'; $new.at = Format-UtcTime ([datetime]::UtcNow); $new.reason = Get-CopyErrorText -Failure $f -Step 'whether the copy was made is not known' -Bytes $new.length }
    } catch {
        $g = Get-EwsFailure $_
        $new.outcome = 'UNKNOWN'; $new.code = $g.Kind; $new.copyId = "$(@($made)[0])"
        $new.reason = "$(if ($f) { "$($f.Text). " })The copy could not be looked at: $($g.Text)"
        if ($g.Kind -in $script:SilentKinds) {
            $Run.Mute++
            $all = Test-QuarantineSilent -Run $Run
            if ($all) { $Run.Control.Lost = "the quarantine did not answer: $all" }
            # Each of them is a new message there that nobody can prove
            elseif ($Run.Mute -ge $script:CopyMostMute) { $Run.Control.Lost = "$($Run.Mute) copies in a row could not be read back: $($g.Text)" }
        }
    }
    if ($new.outcome -ceq 'OK') { $Run.Mute = 0 }
    Clear-CopyMemory -Bytes $source.Length
    # The next one would fare the same
    if ($f -and $new.outcome -cne 'OK' -and ($f.Kind -cin 'NotAllowed', 'Refused', 'NoMailbox' -or $f.Code -cmatch 'Quota|MailboxFull|StoreUnavailable')) { $Run.Control.Lost = "the quarantine does not take a copy: $($f.Text)" }
    if ($f -and $f.Kind -in $script:SilentKinds -and $new.outcome -cne 'OK') { $silent = $f.Text }
    Save-CopyOutcome -Run $Run -Entry $entry -Action Copy -Outcome $new
    if ($new.outcome -ceq 'OK') { $Run.Control.Bytes += $new.length }
    $silent
}

function Invoke-PlanCopy {
    <#
    .SYNOPSIS
        Job: copy the messages of a plan that have no proven copy yet, one after the other, then
        write the list of the copies. The control has the outcomes, also when it throws.
    .DESCRIPTION
        Stop is looked at between two messages, never within one. A mailbox the server does not
        answer for is left, after three of them in a row nothing more is begun.
    .PARAMETER With
        Incident (the open handle), Plan and Number (of the run), PlanPath, Sha256, Quarantine.
    .PARAMETER Check
        Look only for the copies whose outcome is not known, make none.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$With, [Parameter(Mandatory)][hashtable]$Control, [switch]$Check)
    $to = $Connection.Clone()
    $to.Quarantine = $With.Quarantine
    $file = Read-IncidentFile -Path $With.PlanPath -Kind 'plan' -Sha256 $With.Sha256
    if ("$($file.Fact.quarantine)" -ne $With.Quarantine) { throw "The plan names the quarantine $($file.Fact.quarantine), not $($With.Quarantine)" }
    $items = @($file.Rows | Where-Object { $_.t -ceq 'item' })
    if ($items.Count -ne $Control.Total) { throw 'The plan has another number of messages than was confirmed' }
    # The window has put its own there, without what it does not show
    if (-not $Control.Rows) { $Control.Rows = $items }
    $run = @{
        Connection = $to; Incident = $With.Incident; Control = $Control; Quarantine = $With.Quarantine; Plan = $With.Plan; Number = $With.Number; Batch = 0; Mute = 0
        Total = $items.Count; Name = (Get-CopyFolderName -Incident $file.Fact.incident -Plan $With.Plan -Sha256 $With.Sha256); FolderId = ''; Folder = $null
    }
    $open = @($items | Where-Object { $o = $Control.Outcome[[int]$_.no]; if ($Check) { $o.outcome -ceq 'UNKNOWN' } else { $o.outcome -cne 'OK' } })
    # First what can go on: a copy that cannot be read must not keep the others waiting each time
    $open = @($open.Where({ $Control.Outcome[[int]$_.no].outcome -cne 'UNKNOWN' })) + @($open.Where({ $Control.Outcome[[int]$_.no].outcome -ceq 'UNKNOWN' }))
    $Control.Now = 'the folders in the quarantine'
    Initialize-CopyFolder -Run $run -Item @(if (-not $Check) { $open })
    $silent = 0; $asked = 0; $skip = ''; $last = ''
    foreach ($i in $open) {
        if ($Control.Stop -or $Control.Lost) { break }
        if ("$($i.mailbox)" -eq $skip) { continue }
        if ("$($i.mailbox)" -ne $last) { $last = "$($i.mailbox)"; $asked++ }
        $Control.Now = "$($i.mailbox)"
        $why = ''
        if ($Control.Outcome[[int]$i.no].outcome -ceq 'UNKNOWN') { $why = Resolve-UnknownCopy -Run $run -Item $i -Former $Control.Outcome[[int]$i.no] }
        if (-not $Check -and -not $why -and "$($Control.Outcome[[int]$i.no].outcome)" -cnotin 'OK', 'UNKNOWN') { $why = Copy-PlanItem -Run $run -Item $i }
        if ($why) {
            # The rest of this mailbox would wait as long
            $skip = "$($i.mailbox)"; $silent++
            if ($silent -ge 3) { $Control.Lost = "the server did not answer for three mailboxes in a row: $why" }
        } else { $silent = 0 }
    }
    if (-not $Control.Lost -and $asked -and $silent -eq $asked) { $Control.Lost = 'the server did not answer' }
    $Control.Now = 'the number of the copies'
    Complete-PlanCopy -Run $run -File $file -Check:$Check
}

function Read-CopyIdList {
    # ItemIds in all these folders, by the number of their message
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)][hashtable]$Entry)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($no in $Entry.Keys) { if ($Entry[$no].Count -gt 0) { $of[$Entry[$no].Id] = $no } }
    $r = @{}
    if ($of.Count -eq 0) { return $r }
    foreach ($a in Read-EwsList -Connection $Run.Connection -Ask @{ Name = 'FindItem'; Mailbox = $Run.Quarantine } -Parent @($of.Keys)) {
        if ($a.Error) { throw (New-EwsFailure -Kind $a.Kind -Text "The copies in the quarantine cannot be read: $($a.Error)") }
        $r[$of[$a.Parent]] = @($a.Nodes.Keys)
    }
    $r
}

function Get-CopyFound {
    <#
    .SYNOPSIS
        The outcome of a message after a look at the ItemIds in its folder, or nothing when it stays
        as it is. A proven copy that is not there is not proven any more.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$No, $Outcome, [AllowEmptyCollection()][array]$Id)
    $ids = @($Id | Where-Object { $_ })
    $old = if ($Outcome) { $Outcome } else { New-CopyOutcome -No $No }
    $ok = $old.outcome -ceq 'OK'
    $gone = $ok -and $ids -cnotcontains $old.copyId
    $was = @($old.bad | Where-Object { $_ })
    $bad = @($was | Where-Object { $ids -ccontains $_ })
    $extra = @($ids | Where-Object { $bad -cnotcontains $_ -and -not ($ok -and $_ -ceq $old.copyId) })
    if (-not $gone -and $bad.Count -eq $was.Count -and ($extra -join ' ') -ceq (@($old.extra | Where-Object { $_ }) -join ' ')) { return }
    $new = $old.PSObject.Copy()
    $new.bad = $bad; $new.extra = $extra
    # What was said of others in the folder before is said anew
    $new.reason = "$($new.reason)" -replace '(\A|; )in its folder (is|are) \d+ more messages?, see the exported list\z'
    if ($gone) { $new.outcome = 'FAILED'; $new.code = 'CopyGone'; $new.reason = 'its copy was proven and is not in its folder any more, the ItemId is that of the former copy' }
    elseif (-not $ok -and $bad.Count -lt $was.Count) { $new.reason = "$($new.reason); not all of the copies that differ are there any more" }
    if ($extra) { $new.reason = @($new.reason, "in its folder $(if ($extra.Count -eq 1) { 'is 1 more message' } else { "are $($extra.Count) more messages" }), see the exported list" | Where-Object { $_ }) -join '; ' }
    $new
}

function Complete-PlanCopy {
    # The end of a run: count what is in the quarantine, write the list and its entry
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Run, [Parameter(Mandatory)]$File, [switch]$Check)
    $c = $Run.Control
    $c.InFolder = $null
    try {
        # Without its folder nothing is there, whatever was proven before
        $now = if ($Run.FolderId) { Read-CopyFolder -Connection $Run.Connection -Mailbox $Run.Quarantine -FolderId $Run.FolderId } else { @{ Entry = @{}; Total = 0 } }
        # Not only how many: the copy that was proven has to be there, and what else is there is named
        $there = Read-CopyIdList -Run $Run -Entry $now.Entry
        foreach ($i in $c.Rows) {
            $new = Get-CopyFound -No $i.no -Outcome $c.Outcome[[int]$i.no] -Id @($there[[int]$i.no])
            if ($new) { Save-CopyOutcome -Run $Run -Entry (Add-CopyIntent -Run $Run -Item $i -Action Check) -Action Check -Outcome $new }
        }
        $c.InFolder = $now.Total
    } catch { if ($Run.Incident.Damage -or "$_" -like 'The journal of the incident*') { throw } }
    $c.InList = $c.Ok + $c.Bad
    $number = Get-NextFileNumber -Path $Run.Incident.Path -Kind 'copies'
    $path = Get-IncidentFilePath -Path $Run.Incident.Path -Kind 'copies' -Number $number
    $counts = Get-CopyCount -Control $c
    # From the plan itself: the rows of the window are without MessageId and SearchKey
    $c.Sha256 = Write-IncidentFile -Path $path -Kind 'copies' -Fact ([ordered]@{ incident = $File.Fact.incident; plan = $Run.Plan; run = $Run.Number; planSha256 = $File.Sha256; quarantine = $Run.Quarantine; folder = $Run.Name; counts = $counts; inFolder = $c.InFolder; inList = $c.InList }) -Line ([string[]]@(foreach ($i in $File.Rows) { if ($i.t -ceq 'item') { ConvertTo-CopyText -Item $i -Outcome $c.Outcome[[int]$i.no] } }))
    $c.File = Split-Path $path -Leaf
    $result = if (($c.Stop -or $c.Lost) -and $c.Ok -ne $c.Total) { 'STOPPED' } elseif ($c.Ok -eq $c.Total -and $c.InFolder -eq $c.InList) { 'OK' } else { 'INCOMPLETE' }
    $null = Add-IncidentEntry -Incident $Run.Incident -Type COPIES -With @{ plan = $Run.Plan; run = $Run.Number; check = [bool]$Check; result = $result; reason = $(if ($c.Lost) { $c.Lost } elseif ($c.Stop) { $c.Reason } else { '' }); file = $c.File; sha256 = $c.Sha256; counts = $counts; inFolder = $c.InFolder; inList = $c.InList }
}

function Get-CopyCount {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Control)
    [ordered]@{ total = [int]$Control.Total; ok = [int]$Control.Ok; failed = [int]$Control.Failed; unknown = [int]$Control.Unknown; gone = [int]$Control.Gone; notStarted = [int]$Control.NotStarted; bad = [int]$Control.Bad; oneHeaderMore = [int]$Control.Marked }
}

function ConvertTo-CopyText {
    # A line of the list of the copies: no content, only what proves it
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Item, $Outcome)
    if (-not $Outcome) { $Outcome = New-CopyOutcome -No $Item.no }
    ConvertTo-Json -Compress -InputObject ([ordered]@{
        t = 'copy'; no = [int]$Item.no; mailbox = "$($Item.mailbox)"; folder = "$($Item.folder)"; archive = [bool]$Item.archive; messageId = $(if ($Outcome.messageId) { $Outcome.messageId } else { "$($Item.messageId)" }); searchKey = $(if ($Outcome.searchKey) { $Outcome.searchKey } else { "$($Item.searchKey)" })
        outcome = $Outcome.outcome; code = $Outcome.code; reason = $Outcome.reason; length = $Outcome.length; sha256 = $Outcome.sha256; changeKey = "$($Outcome.changeKey)"; changed = [bool]$Outcome.changed; copyId = $Outcome.copyId; copyLength = $Outcome.copyLength; copySha256 = $Outcome.copySha256; copyRestLength = $Outcome.copyRestLength; copyRestSha256 = $Outcome.copyRestSha256; proof = $Outcome.proof; bad = @($Outcome.bad); extra = @($Outcome.extra)
    })
}

# --- What the journal tells --------------------------------------------------

function Add-CopyStory {
    <#
    .SYNOPSIS
        Take one entry of the journal into the story of the copies of its plan: Copy with Plan, Run,
        Outcome (by number) and End (the entry COPIES of the last run). Returns what is wrong with it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Story, [Parameter(Mandatory)]$Entry)
    $e = $Entry
    if (-not $Story.Plan -or $e.plan -ne $Story.Plan.plan) { return "entry $($e.n) of the journal copies messages of another plan than the one before it" }
    if ($Story.Delete) { return "entry $($e.n) of the journal copies messages after a deletion of their plan was begun" }
    if ($e.type -ceq 'CONFIRMED') {
        if ($e.run -ne $(if ($Story.Copy) { $Story.Copy.Run + 1 } else { 1 })) { return "entry $($e.n) of the journal confirms the run $($e.run), and that is not the next one" }
        if (-not $Story.Copy) { $Story.Copy = @{ Plan = [int]$e.plan; Run = 0; Outcome = @{}; End = $null; Quarantine = "$($e.quarantine)"; At = $e.Time } }
        $Story.Copy.Run = [int]$e.run
        $Story.Copy.End = $null
        return
    }
    $copy = $Story.Copy
    if (-not $copy -or $e.run -ne $copy.Run) { return "entry $($e.n) of the journal belongs to a copy that nobody has confirmed" }
    switch -CaseSensitive ("$($e.type) $($e.action)".Trim()) {
        'INTENT Copy' {
            $copy.End = $null
            foreach ($no in $e.items) {
                # Until its outcome is there
                $o = New-CopyOutcome -No $no -Outcome UNKNOWN -Code 'NoOutcome' -Reason 'the program ended before the outcome of the copy was written'
                foreach ($name in 'messageId', 'searchKey', 'class', 'length', 'sha256', 'named', 'changeKey', 'changed', 'bad') { if ($null -ne $e.source.$name) { $o.$name = $e.source.$name } }
                $copy.Outcome[[int]$no] = $o
            }
        }
        { $_ -cin 'RESULT Copy', 'RESULT Check' } {
            foreach ($i in $e.items) {
                if ($script:CopyOutcomes -cnotcontains $i.outcome -or $i.no -lt 1 -or $i.no -gt $Story.Plan.counts.messages) { return "entry $($e.n) of the journal has an outcome this version does not know: $($i.no) $($i.outcome)" }
                $o = New-CopyOutcome -No $i.no
                foreach ($p in $i.PSObject.Properties) { if ($o.PSObject.Properties[$p.Name]) { $o.($p.Name) = $p.Value } }
                $o.bad = @($i.bad | Where-Object { $_ })
                $o.extra = @($i.extra | Where-Object { $_ })
                if ($o.at -is [datetime]) { $o.at = Format-UtcTime $o.at }
                $copy.Outcome[[int]$i.no] = $o
            }
        }
        'COPIES' { $copy.End = $e }
    }
}

# --- What the window says ----------------------------------------------------

function Get-CopyState {
    <#
    .SYNOPSIS
        State of the copies of a plan with the texts of docs/design.md, section 3: State, Text,
        Level, CanStop, CanCheck with CheckText, CanContinue with ContinueText, CanDelete with
        DeleteText. None of them is green: the messages are
        still in the mailboxes.
    .PARAMETER Count
        Get-CopyCount.
    .PARAMETER Ended
        The last run has come to its end and has written the list.
    .PARAMETER InFolder
        Messages in the folder of the quarantine, nothing when they were not counted.
    .PARAMETER Damage
        Why the journal cannot be read to its end: then nothing is said about the messages.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Count, [switch]$Running, [switch]$Stopping, [switch]$Checking, [switch]$Ended, $InFolder, [int]$InList, [string]$Damage)
    $r = [PSCustomObject]@{ State = ''; Text = ''; Level = 'Warning'; CanStop = $false; CanCheck = $false; CanContinue = $false; ContinueText = 'Continue'; CheckText = 'Check unknown'; CanDelete = $false; DeleteText = '' }
    $c = $Count
    if ($Running) {
        $r.State = 'Copying'; $r.Level = 'Working'; $r.CanStop = -not $Stopping
        $r.Text = if ($Checking -and -not $c.unknown) { 'Looking at the copies in the quarantine' } elseif ($Checking) { "Looking for $(Format-Count $c.unknown message) without a known outcome in the quarantine" } elseif ($Stopping) { "Stopping after the message at hand. Copied and checked $($c.ok) of $($c.total)" } else { "Copied and checked $($c.ok) of $($c.total)" }
        return $r
    }
    if ($Damage) {
        # A newer version may have gone on with it, and deleted
        $r.State = 'Not known'; $r.Text = 'Not known what happened to these messages: the journal goes on with entries of a newer version, or it is damaged'
        return $r
    }
    if ($c.unknown -or $c.notStarted -or -not $Ended) {
        $r.State = 'Interrupted'; $r.CanCheck = $c.unknown -gt 0; $r.CanContinue = $true
        $r.Text = "Interrupted: $($c.ok) copied, $($c.notStarted) not started, $($c.unknown) unknown$(if ($c.failed) { ", $($c.failed) without a proven copy" })$(if ($c.gone) { ", $($c.gone) not at their place" })"
        return $r
    }
    $r.CanDelete = $c.ok -gt 0
    $r.DeleteText = "Delete $(if ($c.failed) { "the other $($c.ok)" } else { Format-Count $c.ok message })..."
    if ($c.failed) {
        $r.State = 'Copy incomplete'; $r.Level = 'Error'; $r.CanContinue = $true; $r.ContinueText = 'Retry copy'
        $r.Text = "$(Format-Count $c.failed message) $(if ($c.failed -eq 1) { 'has' } else { 'have' }) no proven copy and will not be deleted"
        return $r
    }
    $still = "Nothing is deleted: $(if ($c.ok -eq 1) { 'it is' } else { 'they are' }) still in the mailboxes"
    $r.State = 'Copied'
    if ($c.gone) {
        $r.CanContinue = $true; $r.ContinueText = 'Retry copy'
        $r.Text = "$(if ($c.ok) { "$(Format-Count $c.ok message) copied and checked, $($c.gone) not at their place any more. $still" } else { "Nothing was copied: $(Format-Count $c.gone message) not at their place any more" })"
    }
    elseif ($null -eq $InFolder -or $InFolder -ne $InList) {
        $r.CanCheck = $true; $r.CheckText = 'Check copies'
        $r.Text = "$(Format-Count $c.ok message) copied and checked, but the quarantine folder $(if ($null -eq $InFolder) { 'could not be counted' } else { "has $InFolder and the list $InList" }). $still"
    }
    else { $r.Level = 'Working'; $r.Text = "$(Format-Count $c.ok message) copied and checked. $still" }
    $r
}

function Get-CopyRow {
    <#
    .SYNOPSIS
        Rows of the table of the copies, those to look at first. Rows and Total.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [int]$Most = 1000)
    $words = @{ 'OK' = 'copied and checked'; 'FAILED' = 'no proven copy'; 'UNKNOWN' = 'not known'; 'MOVED OR GONE' = 'not at its place'; 'NOT STARTED' = 'not started' }
    $all = @($Control.Rows)
    $by = Get-CopyOutcome -Control $Control
    # Not through all of them: this runs in the thread of the window
    $odd = Invoke-SearchLocked $Control { $Control.Odd.Clone() }
    # Sort-Object takes a quarter of a second for 5000 numbers
    $first = New-Object 'int[]' $odd.Count
    $odd.Keys.CopyTo($first, 0)
    [Array]::Sort($first)
    $pick = New-Object System.Collections.ArrayList
    # The number of a message is its place in the plan
    foreach ($no in $first) { if ($pick.Count -ge $Most) { break }; if ($no -le $all.Count) { $null = $pick.Add($all[$no - 1]) } }
    foreach ($i in $all) { if ($pick.Count -ge $Most) { break }; if (-not $odd.ContainsKey([int]$i.no)) { $null = $pick.Add($i) } }
    $rows = foreach ($i in $pick) {
        $o = $by[[int]$i.no]
        $what = if ($o) { $o.outcome } else { 'NOT STARTED' }
        [PSCustomObject]@{
            RowKey = "$($i.no)"; No = [int]$i.no; Mailbox = "$($i.mailbox)"; Folder = "$(if ($i.archive) { 'Archive ' })$($i.folder)"; Outcome = $(if ($what -ceq 'OK' -and $o.proof -ceq 'one header more') { 'copied and checked, one header more' } else { $words[$what] }); Bytes = $(if ($o.length) { "$($o.length)" } else { '' })
            Sha256 = "$($o.sha256)"; CopySha256 = "$($o.copySha256)"; Reason = "$($o.reason)"; RowLevel = $(switch -CaseSensitive ($what) { 'OK' { if ($o.extra) { 'Warning' } else { '' } } 'NOT STARTED' { '' } 'FAILED' { 'Error' } default { 'Warning' } })
        }
    }
    [PSCustomObject]@{ Rows = @($rows); Total = $all.Count }
}

function ConvertTo-CopyExport {
    # Rows of a file: every message of the plan with its copy, from the plan itself and the outcomes
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][string]$Sha256, [Parameter(Mandatory)][hashtable]$Outcome, [string]$State)
    $file = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256
    foreach ($i in $file.Rows) {
        if ($i.t -cne 'item') { continue }
        $o = if ($Outcome[[int]$i.no]) { $Outcome[[int]$i.no] } else { New-CopyOutcome -No $i.no }
        [PSCustomObject]@{
            Plan = "$($file.Fact.incident) plan $($file.Fact.plan)"; State = $State; No = [int]$i.no; Mailbox = $i.mailbox; Place = $(if ($i.archive) { 'Archive' } else { 'Mailbox' }); Folder = $i.folder
            MessageId = $(if ($o.messageId) { $o.messageId } else { $i.messageId }); SearchKey = $(if ($o.searchKey) { $o.searchKey } else { $i.searchKey }); Outcome = $o.outcome; Reason = $o.reason; Code = $o.code
            Length = $o.length; Sha256 = $o.sha256; CopyLength = $o.copyLength; CopySha256 = $o.copySha256; Proof = $o.proof; CopyLengthWithoutHeader = $(if ($o.copyRestSha256) { $o.copyRestLength } else { '' }); CopySha256WithoutHeader = $o.copyRestSha256; ChangedSinceSearch = [bool]$o.changed; CopyItemId = $o.copyId; NotProvenCopies = @($o.bad) -join ' '; OtherItems = @($o.extra) -join ' '
            Quarantine = $file.Fact.quarantine; QuarantineFolder = "$(Get-CopyFolderName -Incident $file.Fact.incident -Plan $file.Fact.plan -Sha256 $Sha256)\$(if ($file.Fact.counts.messages -gt $script:CopyGroup) { "$(Get-CopyGroupName -No $i.no)\" })$(Get-CopyEntryName -No $i.no -Mailbox $i.mailbox)"
            Exported = Format-LocalTime ([datetime]::UtcNow) -Zone
        }
    }
}
