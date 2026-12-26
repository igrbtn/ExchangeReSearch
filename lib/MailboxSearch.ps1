#Requires -Version 5.1
<#
.SYNOPSIS
    Find messages in mailboxes through EWS, and say honestly which mailboxes were not read.
.DESCRIPTION
    A mailbox ends in one of two states, docs/design.md, section 3: Checked, when every folder
    of the mailbox, of its archive and of Recoverable Items of both has answered to the last
    page twice in a row with the same folders and messages, and NotChecked with a kind and a
    reason in every other case, also when something was found in it. Only Checked with nothing
    in Found and in NotExact means that the message is not there.
    Everything here reads. Texts of messages are data: they are never run or built into a
    command.
#>

# --- What to look for --------------------------------------------------------

function New-SearchCondition {
    <#
    .SYNOPSIS
        Check and tidy the conditions of a search. Throws with the reason when they cannot be
        used. All that are given must be met.
    .PARAMETER MessageId
        With <> or without. The sender decides about this header: it can have no brackets or
        two pairs. A mailbox keeps it as it came, the SMTP answer of the server adds a pair.
        So the text inside is looked for, and Test-MessageId tells the exact ones from the rest.
        What is pasted together with an id is refused: searched for as a part of it, it would
        be found nowhere.
    .PARAMETER Sender
        Part of the name or of the address in From or Sender, not both as in 'Name <address>'.
    .PARAMETER Subject
        Part of the subject. Case does not matter.
    .PARAMETER ReceivedFrom
        Received at this time or later, and earlier than ReceivedBefore. In the time of this
        computer, unless the value says that it is UTC.
    .PARAMETER MeetingKey
        Keys of invitations (MeetingKey of a found message): finds the calendar entries they
        have left, also where the invitation is gone already.
    #>
    [CmdletBinding()]
    param([string]$MessageId, [string]$Sender, [string]$Subject, $ReceivedFrom, $ReceivedBefore, $HasAttachment, [string[]]$MeetingKey = @())

    $id = "$MessageId".Trim()
    if ($id) {
        foreach ($c in $id.ToCharArray()) { if ([int]$c -lt 32 -or [int]$c -gt 126) { throw "The MessageId has a character in it that does not belong there: U+$(([int]$c).ToString('X4')). Copy it again, or type it" } }
        # In its own <> everything belongs to it; what stands around them, or beside a bare id, was pasted along
        $whole = $id -match '^<[^<>]+>$'
        if ($id -match '^(mailto|In-Reply-To|References|[\w-]*Message[ _-]?ID)\s*:' -or $id -match '^[A-Za-z][\w -]*:(?=\s|<)') { throw "Leave out '$($Matches[0])' and enter only the MessageId, such as <name@contoso.com>" }
        if ($id -match '&(lt|gt|amp|quot|#\w+);') { throw "The MessageId has '$($Matches[0])' in it: it was copied from the source of a web page. Copy it from the header of the message" }
        if ($id -match '[,;|.:]$') { throw "Leave out the '$($Matches[0])' at the end of the MessageId" }
        if ($id -match '["''`]$' -or $id -match '^"[^"]*$') { throw 'Leave out the quotes around the MessageId' }
        if ($id -match '@[^\s,;|]*[\s,;|].*@') { throw 'This is more than one MessageId. Enter one of them' }
        if ($id -match '^[\(\[{]' -and ($id -match '[)\]}]$' -or $id -notmatch '[)\]}]')) { throw "Leave out the '$($id[0])' around the MessageId" }
        if ($id -match '[>\s]\s*(\([^()]*\)|\[[^\[\]]*\])$') { throw "Leave out '$($Matches[1])' after the MessageId" }
        if (-not $whole) {
            if ($id -match '[)\]}]$' -and $id -notmatch '[\(\[{]') { throw "Leave out the '$($Matches[0])' at the end of the MessageId" }
            if ($id -match '@[^|]*\|') { throw "There is a '|' behind the MessageId. Enter only the MessageId, such as <name@contoso.com>" }
            if (($id -replace '"[^"]*"') -match '[^<\s]\s+[^>\s]') { throw 'There is a space in it. Enter only the MessageId; when the space belongs to it, with its < and >' }
        }
        $id = $id.TrimStart('<').TrimEnd('>').Trim()
        if (-not $id -or $id -match '[<>]') { throw "'$MessageId' is not one MessageId such as <name@contoso.com>" }
    }
    $who = "$Sender".Trim()
    $what = "$Subject".Trim()
    $keys = @($MeetingKey | Where-Object { $_ } | Select-Object -Unique)
    # Dates or an attachment alone would match half of a mailbox
    if (-not ($id -or $who -or $what -or $keys)) { throw 'Enter a MessageId, a sender or a subject' }
    if ($who -match '[<>]') { throw 'Enter the name or the address of the sender, not both: no < and >' }
    foreach ($text in $who, $what) {
        foreach ($c in $text.ToCharArray()) { if ([int]$c -lt 32) { throw 'The text has a control character in it, such as a line break or a tab' } }
    }
    foreach ($key in $keys) { try { $null = [Convert]::FromBase64String($key) } catch { throw 'A key of a meeting is not valid' } }
    $from = if ($null -ne $ReceivedFrom) { ([datetime]$ReceivedFrom).ToUniversalTime() }
    $before = if ($null -ne $ReceivedBefore) { ([datetime]$ReceivedBefore).ToUniversalTime() }
    # Whole seconds are sent: the end is rounded up, or the mail of its last second would be missed
    if ($before -and $before.Ticks % [timespan]::TicksPerSecond) { $before = $before.AddTicks([timespan]::TicksPerSecond - $before.Ticks % [timespan]::TicksPerSecond) }
    if ($from -and $before -and $from -ge $before) { throw 'The end of the time is not after its start' }
    @{ MessageId = $id; Sender = $who; Subject = $what; From = $from; Before = $before; HasAttachment = $(if ($null -ne $HasAttachment) { [bool]$HasAttachment }); MeetingKey = $keys }
}

function Test-FullMessageId {
    # Whether this header, which is known to its end, is exactly the id. The server looks for a
    # part of the text: a@x.test is also in <data@x.test> and in <urn:a@x.test>, which are other messages
    [CmdletBinding()]
    param([string]$Text, [Parameter(Mandatory)][string]$Id)
    # Character by character: -eq leaves out some of them, such as U+00AD, U+200D and U+0000
    $same = [System.StringComparison]::OrdinalIgnoreCase
    if ([string]::Equals($Text.Trim('<', '>', ' ', "`t"), $Id, $same)) { return $true }
    # Which of several is the id of the message nobody can say: the header is a damaged or a made up one
    $one = [regex]::Matches($Text, '<[^<>]*>').Count -le 1 -and [regex]::Matches($Text, '<[^<>]+').Count -le 1
    if ($one) { foreach ($m in [regex]::Matches($Text, '<([^<>]*)>')) { if ([string]::Equals($m.Groups[1].Value.Trim(), $Id, $same)) { return $true } } }
    $false
}

function Test-MessageId {
    # The same for a header as FindItem gives it, which may be only its beginning
    [CmdletBinding()]
    param([string]$Text, [Parameter(Mandatory)][string]$Id)
    if (Test-FullMessageId -Text $Text -Id $Id) { return $true }
    # All that can be seen of a cut header has to be the start of the id. That proves nothing about
    # the rest: Test-MessageIdCut marks the item
    $bare = $Text.Trim('<', '>', ' ', "`t")
    (Test-MessageIdCut -Text $Text) -and $Id.Length -gt $bare.Length -and $Id.StartsWith($bare, [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-MessageIdCut {
    # FindItem cuts texts after 255 characters, without a word. A match of such a header is not proven
    [CmdletBinding()]
    param([string]$Text)
    $Text.Length -ge 255
}

function Test-MessageIdShort {
    # A search for a few characters fits half of a mailbox: such a MessageId is not looked for
    [CmdletBinding()]
    param([string]$Text)
    $Text.Trim().Length -lt 5
}

# Where a sender can be: the field From, then the name and the address of From and of Sender
$script:SenderProperties = @('0x0042', '0x5D02', '0x0C1A', '0x5D01')
# Key that an invitation and its calendar entry have in common
$script:MeetingKeyField = @{ DistinguishedPropertySetId = 'Meeting'; PropertyId = '35'; PropertyType = 'Binary' }
# Address of whom it is from. A calendar entry has its organizer there, and no From
$script:OrganizerField = @{ PropertyTag = '0x5D02'; PropertyType = 'String' }

function Add-EwsCondition {
    # Element m:Restriction for a condition of New-SearchCondition, for keys of meetings, or for any of these MessageIds or SearchKeys
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Parent, [hashtable]$Condition, [string[]]$Key, [string[]]$AnyId, [string[]]$AnySearchKey)

    $group = {
        param($In, $Name, [int]$Count)
        # And, Or need two conditions at least
        if ($Count -gt 1) { Add-EwsNode $In $Name } else { Write-Output -InputObject $In -NoEnumerate }
    }
    $compare = {
        param($In, $Name, $Value, [string]$Field, [hashtable]$Extended)
        $n = Add-EwsNode $In $Name
        if ($Field) { $null = Add-EwsNode $n 't:FieldURI' @{ FieldURI = $Field } } else { $null = Add-EwsNode $n 't:ExtendedFieldURI' $Extended }
        $null = Add-EwsNode (Add-EwsNode $n 't:FieldURIOrConstant') 't:Constant' @{ Value = $Value }
    }
    $contains = {
        param($In, $Value, [string]$Field, [string]$Tag)
        $n = Add-EwsNode $In 't:Contains' @{ ContainmentMode = 'Substring'; ContainmentComparison = 'IgnoreCase' }
        if ($Field) { $null = Add-EwsNode $n 't:FieldURI' @{ FieldURI = $Field } } else { $null = Add-EwsNode $n 't:ExtendedFieldURI' @{ PropertyTag = $Tag; PropertyType = 'String' } }
        $null = Add-EwsNode $n 't:Constant' @{ Value = $Value }
    }
    $restriction = Add-EwsNode $Parent 'm:Restriction'
    if ($Key) {
        $any = & $group $restriction 't:Or' $Key.Count
        foreach ($k in $Key) { & $compare $any 't:IsEqualTo' $k '' $script:MeetingKeyField }
        return
    }
    if ($AnyId) {
        $any = & $group $restriction 't:Or' $AnyId.Count
        foreach ($id in $AnyId) { & $contains $any $id 'message:InternetMessageId' }
        return
    }
    if ($AnySearchKey) {
        $any = & $group $restriction 't:Or' $AnySearchKey.Count
        foreach ($k in $AnySearchKey) { & $compare $any 't:IsEqualTo' $k '' @{ PropertyTag = '0x300B'; PropertyType = 'Binary' } }
        return
    }
    $utc = { param($Time) $Time.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [cultureinfo]::InvariantCulture) }
    $c = $Condition
    $count = @($c.MessageId, $c.Sender, $c.Subject, $c.From, $c.Before | Where-Object { $_ }).Count + [int]($null -ne $c.HasAttachment)
    $all = & $group $restriction 't:And' $count
    if ($c.MessageId) { & $contains $all $c.MessageId 'message:InternetMessageId' }
    if ($c.Subject) { & $contains $all $c.Subject 'item:Subject' }
    if ($c.Sender) {
        $any = Add-EwsNode $all 't:Or'
        & $contains $any $c.Sender 'message:From'
        foreach ($tag in $script:SenderProperties) { & $contains $any $c.Sender '' $tag }
    }
    if ($c.From) { & $compare $all 't:IsGreaterThanOrEqualTo' (& $utc $c.From) 'item:DateTimeReceived' }
    if ($c.Before) { & $compare $all 't:IsLessThan' (& $utc $c.Before) 'item:DateTimeReceived' }
    if ($null -ne $c.HasAttachment) { & $compare $all 't:IsEqualTo' "$($c.HasAttachment)".ToLowerInvariant() 'item:HasAttachments' }
}

# --- Lists, page by page -----------------------------------------------------

$script:EwsPageSize = 1000
# Folders asked in one request
$script:EwsParents = 100

function New-EwsFindRequest {
    # FindFolder below a folder, or FindItem in these folders. A name such as msgfolderroot is one of Exchange, the rest are ids.
    # Count: how many messages are in each folder too
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('FindFolder', 'FindItem')][string]$Name, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string[]]$Parent, [int]$Offset, [hashtable]$Condition, [string[]]$Key, [string[]]$AnyId, [string[]]$AnySearchKey, [switch]$Count)

    $request = New-EwsRequest -Name $Name -With @{ Traversal = $(if ($Name -eq 'FindFolder') { 'Deep' } else { 'Shallow' }) } -Mailbox $Mailbox
    $op = $request.Operation
    $page = @{ MaxEntriesReturned = $script:EwsPageSize; Offset = $Offset; BasePoint = 'Beginning' }
    if ($Name -eq 'FindFolder') {
        $shape = Add-EwsNode $op 'm:FolderShape'
        $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
        $more = Add-EwsNode $shape 't:AdditionalProperties'
        foreach ($f in @('folder:DisplayName', 'folder:ParentFolderId') + @(if ($Count) { 'folder:TotalCount' })) { $null = Add-EwsNode $more 't:FieldURI' @{ FieldURI = $f } }
        $null = Add-EwsNode $op 'm:IndexedPageFolderView' $page
    } else {
        $shape = Add-EwsNode $op 'm:ItemShape'
        $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
        $more = Add-EwsNode $shape 't:AdditionalProperties'
        foreach ($f in 'item:ParentFolderId', 'item:ItemClass', 'item:Subject', 'item:DateTimeReceived', 'item:Size', 'item:HasAttachments', 'message:From', 'message:InternetMessageId') { $null = Add-EwsNode $more 't:FieldURI' @{ FieldURI = $f } }
        # PR_SEARCH_KEY: a copy keeps it, docs/design.md, section 6
        $null = Add-EwsNode $more 't:ExtendedFieldURI' @{ PropertyTag = '0x300B'; PropertyType = 'Binary' }
        $null = Add-EwsNode $more 't:ExtendedFieldURI' $script:MeetingKeyField
        $null = Add-EwsNode $more 't:ExtendedFieldURI' $script:OrganizerField
        $null = Add-EwsNode $op 'm:IndexedPageItemView' $page
        Add-EwsCondition -Parent $op -Condition $Condition -Key $Key -AnyId $AnyId -AnySearchKey $AnySearchKey
    }
    $parents = Add-EwsNode $op 'm:ParentFolderIds'
    foreach ($p in $Parent) { $null = Add-EwsNode $parents $(if ($p -cmatch '^[a-z]+$') { 't:DistinguishedFolderId' } else { 't:FolderId' }) @{ Id = $p } }
    $request
}

function Read-EwsPage {
    # One request for the next page of these reads (Read-EwsList), all at the same offset. Each
    # page starts with the last entry of the one before: a folder that has changed between them
    # is noticed, also when the number of its entries is the same
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Ask, [Parameter(Mandatory)][array]$Read)

    $request = New-EwsFindRequest @Ask -Parent @($Read | ForEach-Object { $_.Parent }) -Offset $Read[0].Offset
    $doc = Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Ask.Mailbox
    $answers = @(Get-EwsNode $doc '//m:ResponseMessages/*')
    if ($answers.Count -ne $Read.Count) { throw (New-EwsFailure -Kind Partial -Text "The server answered for $($answers.Count) of $($Read.Count) folders") }
    $again = {
        # Something came or went between two pages: from the beginning, a few times
        param($R)
        $R.Tries++
        if ($R.Tries -gt 3) { $R.Error = 'the folder kept changing while it was read'; $R.Kind = 'Partial'; return }
        $R.Nodes.Clear(); $R.Offset = $R.Next = 0; $R.Total = -1; $R.Last = ''
    }
    for ($i = 0; $i -lt $Read.Count; $i++) {
        $r = $Read[$i]
        $code = Get-EwsText $answers[$i] './m:ResponseCode'
        if ($code -cne 'NoError' -or $answers[$i].GetAttribute('ResponseClass') -cne 'Success') {
            $r.Error = "${code}: $(Get-EwsText $answers[$i] './m:MessageText')"
            $kind = Get-EwsCodeKind $code
            $r.Kind = if ($kind -eq 'Failed') { 'Partial' } else { $kind }
            continue
        }
        $list = @(Get-EwsNode $answers[$i] './m:RootFolder')
        $total = 0
        if ($list.Count -ne 1 -or -not [int]::TryParse($list[0].GetAttribute('TotalItemsInView'), [ref]$total)) { $r.Error = 'the answer has no list in it'; $r.Kind = 'Partial'; continue }
        if ($r.Total -ge 0 -and $r.Total -ne $total) { & $again $r; continue }
        $r.Total = $total
        $first = $true
        $moved = $false
        foreach ($node in Get-EwsNode $list[0] './t:Folders/* | ./t:Items/*') {
            $id = Get-EwsNode $node './t:FolderId | ./t:ItemId'
            if (-not $id) { continue }
            $id = $id.GetAttribute('Id')
            if ($first -and $r.Last -and $id -cne $r.Last) { $moved = $true; break }
            $first = $false
            $r.Nodes[$id] = $node
            $last = $id
        }
        if ($moved) { & $again $r; continue }
        if (-not $first) { $r.Last = $last }
        if ($list[0].GetAttribute('IncludesLastItemInRange') -ceq 'true') {
            if ($r.Nodes.Count -eq $total) { $r.Done = $true } else { & $again $r }
            continue
        }
        $next = 0
        $go = [int]::TryParse($list[0].GetAttribute('IndexedPagingOffset'), [ref]$next)
        # The server shares its limit among the folders of a request: the last ones may have got nothing yet
        if (-not $go -or $next -lt $r.Next -or ($next -eq $r.Next -and $Read.Count -eq 1)) { $r.Error = 'the server did not give the next page'; $r.Kind = 'Partial'; continue }
        $r.Next = $next
        $r.Offset = [math]::Max(0, $next - 1)
    }
}

function Read-EwsList {
    <#
    .SYNOPSIS
        Everything below or in these folders. Returns one table per folder: Parent, Nodes (by
        id), and Error and Kind when it was not read to its end.
    .PARAMETER Ask
        Name, Mailbox, Condition, Key, AnyId or AnySearchKey of New-EwsFindRequest.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Ask, [Parameter(Mandatory)][string[]]$Parent)

    # Ids differ in upper and lower case only: the tables of PowerShell would mix them up
    $reads = @(foreach ($p in $Parent) { @{ Parent = $p; Nodes = (New-Object System.Collections.Specialized.OrderedDictionary); Offset = 0; Next = 0; Last = ''; Total = -1; Tries = 0; Done = $false; Error = ''; Kind = '' } })
    for ($i = 0; $i -lt $reads.Count; $i += $script:EwsParents) {
        Read-EwsPage -Connection $Connection -Ask $Ask -Read @($reads[$i..([math]::Min($i + $script:EwsParents, $reads.Count) - 1)])
    }
    foreach ($r in $reads) { while (-not $r.Done -and -not $r.Error) { Read-EwsPage -Connection $Connection -Ask $Ask -Read @($r) } }
    $reads
}

function Read-EwsMessageId {
    <#
    .SYNOPSIS
        The whole header Message-ID of these messages, by ItemId: Text and Error. Nothing else of
        a message is read, and reading it changes nothing. Never throws for what a server does.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string[]]$ItemId)
    $all = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    for ($i = 0; $i -lt $ItemId.Count; $i += $script:EwsParents) {
        $some = @($ItemId[$i..([math]::Min($i + $script:EwsParents, $ItemId.Count) - 1)])
        try {
            $request = New-EwsRequest -Name 'GetItem' -Mailbox $Mailbox
            $shape = Add-EwsNode $request.Operation 'm:ItemShape'
            $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
            $null = Add-EwsNode (Add-EwsNode $shape 't:AdditionalProperties') 't:FieldURI' @{ FieldURI = $script:EwsHeaderField }
            $ids = Add-EwsNode $request.Operation 'm:ItemIds'
            foreach ($id in $some) { $null = Add-EwsNode $ids 't:ItemId' @{ Id = $id } }
            $doc = Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox
            $answers = @(Get-EwsNode $doc '//m:ResponseMessages/*')
            if ($answers.Count -ne $some.Count) { throw (New-EwsFailure -Kind Partial -Text "The server answered for $($answers.Count) of $($some.Count) messages") }
            for ($n = 0; $n -lt $some.Count; $n++) {
                $code = Get-EwsText $answers[$n] './m:ResponseCode'
                $node = @(Get-EwsNode $answers[$n] './m:Items/*/t:ItemId')
                $text = Get-EwsText $answers[$n] './m:Items/*/t:InternetMessageId'
                $why = if ($code -cne 'NoError') { "${code}: $(Get-EwsText $answers[$n] './m:MessageText')" }
                elseif ($node.Count -ne 1 -or $node[0].GetAttribute('Id') -cne $some[$n]) { 'the server answered with another message' }
                elseif (-not $text) { 'the server gave no MessageId' } else { '' }
                $all[$some[$n]] = [PSCustomObject]@{ Text = $text; Error = $why }
            }
        } catch {
            $why = (Get-EwsFailure $_).Text
            foreach ($id in $some) { $all[$id] = [PSCustomObject]@{ Text = ''; Error = $why } }
        }
    }
    Write-Output -InputObject $all -NoEnumerate
}

# --- One mailbox -------------------------------------------------------------

function Get-MailboxFact {
    <#
    .SYNOPSIS
        What Exchange knows of a mailbox: Address and HasArchive. Throws when it is not found.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Identity)
    $m = @(Get-Mailbox -Identity $Identity -ErrorAction Stop)
    if ($m.Count -ne 1) { throw "'$Identity' is the name of $($m.Count) mailboxes" }
    # Without this value the archive counts as there: then it has to be read
    [PSCustomObject]@{ Address = "$($m[0].PrimarySmtpAddress)"; HasArchive = "$($m[0].ArchiveGuid)" -ne [guid]::Empty.ToString() }
}

function New-MailboxResult {
    # A mailbox nobody has read yet. Found is what was searched for. NotExact is what the server
    # gave for the MessageId although it has another one: to be shown, never to be acted on
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Address, [string]$Kind = 'Waiting', [string]$Reason = 'not read yet')
    [PSCustomObject]@{ Address = $Address; State = 'NotChecked'; Kind = $Kind; Reason = $Reason; Found = @(); NotExact = @(); Rows = @(); SimilarRows = @(); NextKind = ''; NextReason = ''; Late = 0; Part = 0; At = $null; WithArchive = $false }
}

function ConvertFrom-EwsItem {
    # One found message. Every value is text or a number
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Node, [Parameter(Mandatory)][string]$Address, [Parameter(Mandatory)][hashtable]$Place, [Parameter(Mandatory)]$Paths)
    $extended = @{}
    foreach ($p in Get-EwsNode $Node './t:ExtendedProperty') {
        $tag = (Get-EwsNode $p './t:ExtendedFieldURI').GetAttribute('PropertyTag')
        $name = if ($tag -eq $script:OrganizerField.PropertyTag) { 'Organizer' } elseif ($tag) { 'SearchKey' } else { 'MeetingKey' }
        $extended[$name] = Get-EwsText $p './t:Value'
    }
    $folder = @(Get-EwsNode $Node './t:ParentFolderId')
    $folderId = if ($folder.Count -gt 0) { $folder[0].GetAttribute('Id') } else { '' }
    $time = [datetime]::MinValue
    $known = [datetime]::TryParse((Get-EwsText $Node './t:DateTimeReceived'), [cultureinfo]::InvariantCulture, 'AdjustToUniversal, AssumeUniversal', [ref]$time)
    $class = Get-EwsText $Node './t:ItemClass'
    $size = 0L
    $null = [long]::TryParse((Get-EwsText $Node './t:Size'), [ref]$size)
    $id = Get-EwsText $Node './t:InternetMessageId'
    [PSCustomObject]@{
        Mailbox       = $Address
        # Message, Meeting (the calendar entry of an invitation) or Other: a contact, a task, an entry of the user
        Type          = if ($class -match '^(IPM\.Note|IPM\.Schedule|REPORT)(\.|$)') { 'Message' } else { 'Other' }
        InArchive     = $Place.Archive
        InRecoverable = $Place.Recoverable
        FolderPath    = if ($Paths.ContainsKey($folderId)) { $Paths[$folderId] } else { '\' }
        FolderId      = $folderId
        ItemId        = (Get-EwsNode $Node './t:ItemId').GetAttribute('Id')
        # Another one after every change, a mark as read too
        ChangeKey     = (Get-EwsNode $Node './t:ItemId').GetAttribute('ChangeKey')
        ItemClass     = $class
        # False in NotExact
        Exact         = $true
        MessageId     = $id
        # Only the beginning of the MessageId is known: no copy and no deletion before the whole
        # header was compared, docs/design.md, section 5
        Cut           = Test-MessageIdCut -Text $id
        SearchKey     = "$($extended.SearchKey)"
        MeetingKey    = "$($extended.MeetingKey)"
        # SMTP address: of an invitation whom it is from, of a calendar entry who has called the meeting
        Organizer     = "$($extended.Organizer)"
        Subject       = Get-EwsText $Node './t:Subject'
        SenderName    = Get-EwsText $Node './t:From/t:Mailbox/t:Name'
        SenderAddress = Get-EwsText $Node './t:From/t:Mailbox/t:EmailAddress'
        # UTC
        Received      = if ($known) { $time } else { $null }
        HasAttachment = (Get-EwsText $Node './t:HasAttachments') -eq 'true'
        # Bytes
        Size          = $size
    }
}

function Get-EwsFolderPath {
    # Paths of the folders of FindFolder by id, such as \Inbox\2026
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Nodes)
    $names = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($id in $Nodes.Keys) {
        $above = @(Get-EwsNode $Nodes[$id] './t:ParentFolderId')
        $names[$id] = @{ Name = (Get-EwsText $Nodes[$id] './t:DisplayName'); Above = $(if ($above.Count -gt 0) { $above[0].GetAttribute('Id') } else { '' }) }
    }
    $paths = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    foreach ($id in $Nodes.Keys) {
        $path = ''
        $at = $id
        for ($depth = 0; $at -and $names.ContainsKey($at) -and $depth -lt 300; $depth++) { $path = "\$($names[$at].Name)$path"; $at = $names[$at].Above }
        $paths[$id] = $path
    }
    Write-Output -InputObject $paths -NoEnumerate
}

# Passes over a mailbox until two in a row are the same
$script:EwsPasses = 5

function Read-EwsMailbox {
    <#
    .SYNOPSIS
        One pass over all folders of a mailbox. Fills Pass: Found and NotExact (by id), Missing
        (what was not read) and Seen (ids of the folders and of both).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Address, [Parameter(Mandatory)][bool]$HasArchive, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Pass)

    $places = @(
        @{ Root = 'msgfolderroot'; Name = 'mailbox'; Archive = $false; Recoverable = $false }
        @{ Root = 'recoverableitemsroot'; Name = 'Recoverable Items'; Archive = $false; Recoverable = $true }
        if ($HasArchive) {
            @{ Root = 'archivemsgfolderroot'; Name = 'archive'; Archive = $true; Recoverable = $false }
            @{ Root = 'archiverecoverableitemsroot'; Name = 'Recoverable Items of the archive'; Archive = $true; Recoverable = $true }
        }
    )
    $found = $Pass.Found
    $other = $Pass.NotExact
    $missing = $Pass.Missing
    $miss = { param($Place, $Kind, $Text) $null = $missing.Add([PSCustomObject]@{ Kind = $(if ($Place.Archive) { 'Archive' } else { $Kind }); Text = "$($Place.Name): $Text" }) }
    $take = {
        param($Place, [hashtable]$Ask)
        foreach ($r in Read-EwsList -Connection $Connection -Ask ($Ask + @{ Name = 'FindItem'; Mailbox = $Address }) -Parent $Place.Parents) {
            if ($r.Error) { & $miss $Place $r.Kind "$(if ($Place.Paths.ContainsKey($r.Parent)) { $Place.Paths[$r.Parent] } else { '\' }): $($r.Error)" }
            foreach ($id in $r.Nodes.Keys) {
                if ($found.Contains($id)) { continue }
                $item = ConvertFrom-EwsItem -Node $r.Nodes[$id] -Address $Address -Place $Place -Paths $Place.Paths
                if ($Ask.Condition -and $Ask.Condition.MessageId -and -not (Test-MessageId -Text $item.MessageId -Id $Ask.Condition.MessageId)) { $item.Exact = $false; $other[$id] = $item; continue }
                $found[$id] = $item
            }
        }
    }
    $folders = @()
    $plain = $Condition.MessageId -or $Condition.Sender -or $Condition.Subject
    foreach ($place in $places) {
        $list = Read-EwsList -Connection $Connection -Ask @{ Name = 'FindFolder'; Mailbox = $Address } -Parent $place.Root
        if ($list.Error) { & $miss $place $list.Kind $list.Error }
        $place.Paths = Get-EwsFolderPath -Nodes $list.Nodes
        $folders += @($list.Nodes.Keys)
        # FindFolder does not return the folder it starts from
        $place.Parents = @($place.Root) + @($list.Nodes.Keys)
        if ($plain) { & $take $place @{ Condition = $Condition } }
        # Messages that are known already, wherever they lie now (Find-PlannedItem)
        $any = @($Condition.AnyId | Where-Object { $_ })
        for ($i = 0; $i -lt $any.Count; $i += 20) { & $take $place @{ AnyId = @($any[$i..([math]::Min($i + 20, $any.Count) - 1)]) } }
        $any = @($Condition.AnySearchKey | Where-Object { $_ })
        for ($i = 0; $i -lt $any.Count; $i += 20) { & $take $place @{ AnySearchKey = @($any[$i..([math]::Min($i + 20, $any.Count) - 1)]) } }
    }
    # An invitation leaves an entry in the calendar that has no MessageId
    $keys = @(@($Condition.MeetingKey) + @($found.Values | Where-Object { $_.ItemClass -like 'IPM.Schedule.Meeting*' } | ForEach-Object { $_.MeetingKey }) | Where-Object { $_ } | Select-Object -Unique)
    for ($i = 0; $i -lt $keys.Count; $i += 20) {
        $some = @($keys[$i..([math]::Min($i + 20, $keys.Count) - 1)])
        $before = @($found.Keys)
        foreach ($place in $places) { & $take $place @{ Key = $some } }
        # Another mail about the same meeting was not asked for
        foreach ($id in @($found.Keys)) { if ($found[$id].ItemClass -notlike 'IPM.Appointment*' -and $before -cnotcontains $id) { $found.Remove($id) } }
    }
    foreach ($item in $found.Values) { if ($item.ItemClass -like 'IPM.Appointment*' -and $keys -ccontains $item.MeetingKey) { $item.Type = 'Meeting' } }
    # The calendar entry of an exact invitation is found by its key, whatever its MessageId is
    foreach ($id in @($other.Keys)) { if ($found.Contains($id)) { $other.Remove($id) } }
    $all = [string[]]@(@($folders) + '/' + @(@($found.Values) + @($other.Values) | ForEach-Object { "$($_.FolderId)/$($_.ItemId)/$($_.Exact)" }))
    [array]::Sort($all, [System.StringComparer]::Ordinal)
    $Pass.Seen = $all -join "`n"
}

function Search-EwsMailbox {
    <#
    .SYNOPSIS
        Look for messages in every folder of one mailbox. Returns Address, State (Checked or
        NotChecked), Kind and Reason of what was not read, Found and NotExact. Never throws:
        whatever goes wrong makes the mailbox NotChecked. A Checked mailbox with something in
        NotExact has the Kind NotExact and says so in Reason: it is not clean.
    .DESCRIPTION
        The mailbox is in use meanwhile: a message can move from a folder that was not read yet
        into one that was. So all of it is read again until two passes in a row are the same.
    .PARAMETER HasArchive
        From the properties of the mailbox (Get-MailboxFact). An archive that is there and
        cannot be read makes the mailbox NotChecked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Address, [Parameter(Mandatory)][bool]$HasArchive, [Parameter(Mandatory)][hashtable]$Condition)

    $result = New-MailboxResult -Address $Address
    # When this reading began, and whether it covers an archive
    $result.At = [datetime]::UtcNow
    $result.WithArchive = $HasArchive
    $seen = $null
    for ($n = 1; ; $n++) {
        $pass = @{ Found = (New-Object System.Collections.Specialized.OrderedDictionary); NotExact = (New-Object System.Collections.Specialized.OrderedDictionary); Missing = (New-Object System.Collections.ArrayList); Seen = '' }
        try { Read-EwsMailbox -Connection $Connection -Address $Address -HasArchive $HasArchive -Condition $Condition -Pass $pass }
        catch {
            $f = Get-EwsFailure $_
            $null = $pass.Missing.Add([PSCustomObject]@{ Kind = $f.Kind; Text = $f.Text })
        }
        $same = $pass.Seen -ceq $seen
        $seen = $pass.Seen
        $missing = @($pass.Missing)
        if ($missing.Count -eq 0 -and -not $same -and $n -ge $script:EwsPasses) {
            $missing = @([PSCustomObject]@{ Kind = 'Partial'; Text = "the mailbox kept changing while it was read, $n times" })
        }
        if ($missing.Count -gt 0) {
            # What an earlier pass has found is not hidden by one that broke off
            if ($pass.Found.Count -ge @($result.Found).Count) { $result.Found = @($pass.Found.Values) }
            if ($pass.NotExact.Count -ge @($result.NotExact).Count) { $result.NotExact = @($pass.NotExact.Values) }
            $result.Kind = $missing[0].Kind
            $result.Reason = "$($missing[0].Text)$(if ($missing.Count -gt 1) { " (and $($missing.Count - 1) more)" })"
            return $result
        }
        $result.Found = @($pass.Found.Values)
        $result.NotExact = @($pass.NotExact.Values)
        if ($same) {
            $result.State = 'Checked'
            $result.Kind = $result.Reason = ''
            if ($result.NotExact.Count -gt 0) {
                $result.Kind = 'NotExact'
                $result.Reason = "$($result.NotExact.Count) message(s) with another MessageId that contains the one searched for. Look at them: they are not the same message and are never deleted"
            }
            return $result
        }
    }
}

# --- Many mailboxes ----------------------------------------------------------

function New-SearchProgress {
    <#
    .SYNOPSIS
        Results of a search by address, shared with the job that fills it. Every mailbox is in
        it from the start as NotChecked, so none is lost when the job is stopped.
    .PARAMETER Mailbox
        Rows with Address and HasArchive. The same address twice is an error: the number of
        results would be smaller than the number of mailboxes that were asked for.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][array]$Mailbox)
    $progress = [hashtable]::Synchronized(@{})
    # A copy for each: calling the function 5000 times takes a second in the thread of the window
    $new = New-MailboxResult -Address 'x'
    foreach ($m in $Mailbox) {
        if ($progress.ContainsKey("$($m.Address)")) { throw "The mailbox $($m.Address) is in the list twice" }
        $r = $new.PSObject.Copy()
        $r.Address = "$($m.Address)"
        $progress[$r.Address] = $r
    }
    $progress
}

# The server cannot be reached, or not in time
$script:SilentKinds = 'NoAnswer', 'Cut', 'TimedOut', 'Certificate'
# More are not collected: nobody reads such a list, and it fills the memory
$script:SearchMostMessages = 50000

function New-SearchControl {
    <#
    .SYNOPSIS
        What the threads of one search share with each other and with the window: the
        mailboxes that are still to be read, the counts, and why it has ended early (Lost).
    .PARAMETER Mailbox
        Rows with Address and HasArchive, those that are to be read now.
    .PARAMETER Progress
        Of New-SearchProgress, also with results of an earlier part of the same search.
    .PARAMETER MeetingKey
        Keys that are looked for already.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Progress, [string[]]$MeetingKey = @())
    $control = [hashtable]::Synchronized(@{
        Rows = (New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)); Queue = (New-Object System.Collections.Queue); First = (New-Object System.Collections.Queue)
        # Condition is what is asked now, Asked what the operator has asked for
        Condition = $null; Asked = $null; Hits = (New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)); Failed = (New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase))
        Known = @($MeetingKey | Where-Object { $_ }); Again = $false; Told = $false
        # Could not be read before: tracking does not put them first again
        Late = (New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase))
        Silent = 0; Lost = ''; Stop = $false; Changes = 0
        # Number of the search in the folder of its incident: how old a result is
        Part = 0
        Checked = 0; Messages = 0; With = 0; Similar = 0; SimilarWith = 0; Cut = 0; Recoverable = 0
    })
    foreach ($m in $Mailbox) {
        $address = "$($m.Address)"
        $control.Rows[$address] = $m
        $control.Queue.Enqueue($address)
        if ($Progress[$address].Late) { $control.Late[$address] = $true }
    }
    Add-SearchCount -Control $control -Result @($Progress.Values) -Sign 1
    $control
}

function Add-SearchCount {
    # Counted as they come: going through 5000 results several times a second is too slow. One
    # call for many of them: a call for each would hold the window
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][AllowEmptyCollection()][array]$Result, [Parameter(Mandatory)][int]$Sign)
    $sum = @{ Checked = 0; Messages = 0; With = 0; Similar = 0; SimilarWith = 0; Cut = 0; Recoverable = 0 }
    foreach ($r in $Result) {
        $found = @($r.Found).Count
        $similar = @($r.NotExact).Count
        if ($r.State -eq 'Checked') { $sum.Checked++ }
        # Addresses of the mailboxes that have rows to show
        elseif ($r.Kind -ne 'Waiting') { if ($Sign -gt 0) { $Control.Failed[$r.Address] = $true } else { $Control.Failed.Remove($r.Address) } }
        if ($found + $similar -eq 0) { continue }
        if ($Sign -gt 0) { $Control.Hits[$r.Address] = $true } else { $Control.Hits.Remove($r.Address) }
        if ($found) { $sum.With++; $sum.Messages += $found }
        if ($similar) { $sum.SimilarWith++; $sum.Similar += $similar }
        foreach ($i in $r.Found) { if ($i.Cut) { $sum.Cut++ }; if ($i.InRecoverable) { $sum.Recoverable++ } }
    }
    foreach ($name in @($sum.Keys)) { $Control[$name] += $Sign * $sum[$name] }
}

function Invoke-SearchLocked {
    # One thread at a time
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][scriptblock]$Code)
    [System.Threading.Monitor]::Enter($Control.SyncRoot)
    try { & $Code } finally { [System.Threading.Monitor]::Exit($Control.SyncRoot) }
}

function Stop-SearchControl {
    <#
    .SYNOPSIS
        No thread writes a result any more after this, so the numbers are the last ones.
    .PARAMETER Progress
        Of a search that has ended, in whatever way: a mailbox that was not read for the calendar
        entry of an invitation that was found is not checked. Only the first call counts: when the
        job comes to its own, Continue may work on the same mailboxes already.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [hashtable]$Progress)
    Invoke-SearchLocked $Control {
        $Control.Stop = $true
        if (-not $Progress -or $Control.Told) { return }
        $open = @(Get-InvitationKey -Result @($Progress.Values) | Where-Object { $Control.Known -cnotcontains $_ })
        if ($open.Count -gt 0) {
            $null = Reset-CalendarCheck -Control $Control -Progress $Progress -Key $open
            $Control.Known = @($Control.Known) + $open
        }
        # Last: the window may stop the job in the middle of this, and then does it itself
        $Control.Told = $true
    }
}

function Get-ControlAddress {
    # The mailboxes with a message (Hits) or those that could not be read (Failed), while threads add to them
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][ValidateSet('Hits', 'Failed')][string]$List)
    Invoke-SearchLocked $Control { @($Control[$List].Keys) }
}

function Get-NextMailbox {
    # The next mailbox to read, or nothing. Those that message tracking has named go first
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control)
    Invoke-SearchLocked $Control {
        # Of: the search this one belongs to, whose Stop is the one the window knows
        if ($Control.Stop -or $Control.Lost -or $Control.Of.Stop) { return }
        foreach ($queue in $Control.First, $Control.Queue) {
            while ($queue.Count -gt 0) {
                $address = "$($queue.Dequeue())"
                $row = $Control.Rows[$address]
                if (-not $row) { continue }
                $Control.Rows.Remove($address)
                return $row
            }
        }
    }
}

function Set-SearchFirst {
    # Read these mailboxes before the others
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [string[]]$Address = @())
    Invoke-SearchLocked $Control { foreach ($a in $Address) { if ($a -and -not $Control.Late[$a]) { $Control.First.Enqueue($a) } } }
}

function Save-MailboxResult {
    <#
    .SYNOPSIS
        Put the result of one mailbox into the table and count it. After Stop nothing is
        written any more: the window has said by then how many are not checked.
    .DESCRIPTION
        A mailbox that was read before keeps what was found in it when it could not be read to
        its end now, and when only the calendar entries were looked for.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)]$Result)
    Invoke-SearchLocked $Control {
        if ($Control.Stop) { return }
        $old = $Progress[$Key]
        if ($Control.Again -or $Result.State -ne 'Checked') {
            foreach ($list in 'Found', 'NotExact') {
                $have = @($Result.$list | ForEach-Object { $_.ItemId })
                $Result.$list = @($old.$list | Where-Object { $_ -and $have -cnotcontains $_.ItemId }) + @($Result.$list)
            }
            if ($Result.State -eq 'Checked' -and -not $Result.Kind) { $Result.Kind = "$($old.NextKind)"; $Result.Reason = "$($old.NextReason)" }
        }
        $Result.Late = $old.Late
        # Only the calendar entries were read now
        if ($Control.Again -and $old.At) { $Result.At = $old.At }
        # What stays from an earlier part of the search keeps the age of that part
        $Result.Part = if ($old.Part -and ($Control.Again -or ($Result.State -ne 'Checked' -and @($old.Found).Count + @($old.NotExact).Count -gt 0))) { $old.Part } else { $Control.Part }
        Set-ResultRow -Result $Result -Condition $(if ($Control.Asked) { $Control.Asked } else { @{} })
        Add-SearchCount -Control $Control -Result $old -Sign -1
        Add-SearchCount -Control $Control -Result $Result -Sign 1
        $Progress[$Key] = $Result
        $Control.Changes++
        $Control.Silent = if ($Result.State -ne 'Checked' -and $Result.Kind -in $script:SilentKinds) { $Control.Silent + 1 } else { 0 }
        if ($Control.Lost) { return }
        if ($Control.Silent -ge 3) { $Control.Lost = 'the server did not answer for three mailboxes in a row' }
        elseif ($Control.Messages + $Control.Similar -gt $script:SearchMostMessages) { $Control.Lost = "more than $script:SearchMostMessages messages were found. Enter more exact conditions" }
    }
}

function Step-MailboxSearch {
    # Read one mailbox after the other until none is left. Several threads run this at once
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Progress)
    while ($m = Get-NextMailbox -Control $Control) {
        # Smtp: the address it has now, when that is another one than the one it was found under
        $r = Search-EwsMailbox -Connection $Connection -Address $(if ($m.Smtp) { $m.Smtp } else { $m.Address }) -HasArchive $m.HasArchive -Condition $Control.Condition
        $r.Address = $m.Address
        # Before the lock: the window waits for that one
        Add-ItemText -Result $r
        Save-MailboxResult -Control $Control -Progress $Progress -Key $m.Address -Result $r
    }
}

function Get-InvitationKey {
    # Keys of the invitations among the found messages of these results
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Result)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($r in $Result) { foreach ($i in $r.Found) { if ($i.ItemClass -like 'IPM.Schedule.Meeting*' -and $i.MeetingKey -and $seen.Add("$($i.MeetingKey)")) { "$($i.MeetingKey)" } } }
}

function Search-EwsMailboxList {
    <#
    .SYNOPSIS
        Search the mailboxes of the control, several at once. Fills Progress; a mailbox that was
        not read stays NotChecked in it.
    .DESCRIPTION
        After three in a row that the server did not answer for, the rest stay unread:
        docs/design.md, section 8.
        An invitation leaves a calendar entry without a MessageId, also where the invitation
        itself is gone. So when one was found, the other mailboxes are read once more for its key.
        Until then they are not checked.
    .PARAMETER AtOnce
        Threads. One works in this runspace.
    .PARAMETER Init
        New-AsyncInitScript for the runspaces of the threads.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [hashtable]$Control, [int]$AtOnce = 1, $Init)
    if (-not $Control) { $Control = New-SearchControl -Mailbox $Mailbox -Progress $Progress -MeetingKey $Condition.MeetingKey }
    $Control.Condition = $Control.Asked = $Condition
    $with = @{ Connection = $Connection; Control = $Control; Progress = $Progress }
    try {
        while ($true) {
            if ($AtOnce -gt 1 -and $Control.Queue.Count -gt 1) { Invoke-Worker -Count ([math]::Min($AtOnce, $Control.Queue.Count)) -Command 'Step-MailboxSearch' -Parameters $with -Init $Init }
            else { Step-MailboxSearch @with }
            if ($Control.Stop -or $Control.Lost) { break }
            $keys = @(Get-InvitationKey -Result @($Progress.Values) | Where-Object { $Control.Known -cnotcontains $_ })
            if ($keys.Count -eq 0) { break }
            $Control.Condition = New-SearchCondition -MeetingKey $keys
            Invoke-SearchLocked $Control {
                # Whoever has stopped it has told the numbers already
                if ($Control.Stop) { return }
                $Control.Again = $true
                $again = @{}
                foreach ($address in Reset-CalendarCheck -Control $Control -Progress $Progress -Key $keys) { $again[$address] = $true }
                foreach ($m in $Mailbox) { if ($again["$($m.Address)"]) { $Control.Rows["$($m.Address)"] = $m; $Control.Queue.Enqueue("$($m.Address)") } }
                # Known only now: broken off before, they are still open
                $Control.Known = @($Control.Known) + $keys
            }
        }
    } catch {
        Stop-SearchControl -Control $Control -Progress $Progress
        throw
    }
    $all = @($Progress.Values)
    # Too few for three in a row
    if (-not $Control.Lost -and @($all | Where-Object { $_.State -eq 'Checked' -or $_.Kind -notin $script:SilentKinds }).Count -eq 0) { $Control.Lost = 'the server did not answer' }
    if ($Control.Lost) {
        foreach ($r in $all) { if ($r.Kind -eq 'Waiting') { $r.Reason = "not read: $($Control.Lost)" } }
        Stop-SearchControl -Control $Control -Progress $Progress
    }
}

function Reset-CalendarCheck {
    # Mailboxes that were read, but not for the entries of these invitations, are not checked yet.
    # Returns their addresses. The caller holds the lock, and the window may wait for it: no call
    # for each of thousands
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Control, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][string[]]$Key)
    $note = 'not all of the mailbox was read'
    foreach ($address in @($Progress.Keys)) {
        $r = $Progress[$address]
        if ($r.State -ne 'Checked') { continue }
        $own = $null
        foreach ($i in $r.Found) {
            if ($i.MeetingKey -and $i.ItemClass -like 'IPM.Schedule.Meeting*') {
                if (-not $own) { $own = New-Object 'System.Collections.Generic.HashSet[string]' }
                $null = $own.Add("$($i.MeetingKey)")
            }
        }
        if ($own) {
            $open = $false
            foreach ($k in $Key) { if (-not $own.Contains($k)) { $open = $true; break } }
            if (-not $open) { continue }
        }
        if ($r.Kind -ne 'Waiting') { $r.NextKind = $r.Kind; $r.NextReason = $r.Reason }
        $r.Kind = 'Waiting'
        $r.Reason = 'the calendar was not checked yet for the entry of an invitation that was found'
        $r.State = 'NotChecked'
        foreach ($list in $r.Rows, $r.SimilarRows) { foreach ($row in $list) { $row.State = if ($row.State) { "$($row.State); $note" } else { $note }; $row.RowLevel = 'Warning' } }
        $address
    }
    # Counted anew: a job that was stopped in the middle of this has not counted its part
    $n = 0
    foreach ($r in $Progress.Values) { if ($r.State -eq 'Checked') { $n++ } }
    $Control.Checked = $n
    $Control.Changes++
}

function Reset-UncheckedMailbox {
    <#
    .SYNOPSIS
        Continue and Retry unchecked: put the mailboxes that are not checked back to waiting, with
        what was found in them. Returns their rows by how often they were tried without success,
        those never tried first: or the same few without an answer would end the search each time.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][array]$Mailbox, [Parameter(Mandatory)][hashtable]$Progress)
    $late = @{}
    foreach ($m in $Mailbox) {
        $old = $Progress["$($m.Address)"]
        if ($old.State -eq 'Checked') { continue }
        if ($old.Kind -ne 'Waiting') { $old.Late++ }
        $old.Kind = 'Waiting'
        $old.Reason = 'not read yet'
        if (-not $old.Late) { $m; continue }
        if (-not $late.ContainsKey($old.Late)) { $late[$old.Late] = New-Object System.Collections.ArrayList }
        $null = $late[$old.Late].Add($m)
    }
    foreach ($times in @($late.Keys | Sort-Object)) { $late[$times] }
}

function Search-OneMailbox {
    <#
    .SYNOPSIS
        The Mailbox tab: find out what Exchange knows of the mailbox, then read it. A mailbox
        that Exchange does not know is not checked, with the reason.
    .PARAMETER Identity
        As it was typed; also the key in Progress.
    .PARAMETER Most
        Rows for the tables at most (MessageRows and OtherRows of the control).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Identity, [Parameter(Mandatory)][hashtable]$Condition, [Parameter(Mandatory)][hashtable]$Progress, [Parameter(Mandatory)][hashtable]$Control, [int]$Most = 2000)
    $Control.Asked = $Condition
    try { $fact = Get-MailboxFact -Identity $Identity }
    catch {
        $lost = "$_" -like 'no connection to the server*' -or (Test-ConnectionCut $_)
        Save-MailboxResult -Control $Control -Progress $Progress -Key $Identity -Result (New-MailboxResult -Address $Identity -Kind $(if ($lost) { 'NoAnswer' } else { 'NoMailbox' }) -Reason "$_")
        if ($lost) { $Control.Lost = 'the connection to the Exchange server was lost' }
        return
    }
    $r = Search-EwsMailbox -Connection $Connection -Address $fact.Address -HasArchive $fact.HasArchive -Condition $Condition
    Save-MailboxResult -Control $Control -Progress $Progress -Key $Identity -Result $r
    $Control.MessageRows = @(ConvertTo-MessageRow -Item @($r.Found | Select-Object -First $Most) -Condition $Condition)
    $Control.OtherRows = @(ConvertTo-MessageRow -Item @($r.NotExact | Select-Object -First $Most) -Condition $Condition)
    if ($r.State -ne 'Checked' -and $r.Kind -in $script:SilentKinds) { $Control.Lost = 'the server did not answer' }
}

function Get-SearchSummary {
    <#
    .SYNOPSIS
        Counts of a search: Mailboxes, Checked, NotChecked, Messages, NotExact, and Clean, which
        needs every mailbox read, nothing found and nothing in NotExact.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Progress)
    # The job writes into the table at the same time
    [System.Threading.Monitor]::Enter($Progress.SyncRoot)
    try { $all = @($Progress.Values) } finally { [System.Threading.Monitor]::Exit($Progress.SyncRoot) }
    $read = @($all | Where-Object { $_.State -eq 'Checked' }).Count
    $items = @($all | ForEach-Object { $_.Found } | Where-Object { $_ }).Count
    $other = @($all | ForEach-Object { $_.NotExact } | Where-Object { $_ }).Count
    [PSCustomObject]@{ Mailboxes = $all.Count; Checked = $read; NotChecked = $all.Count - $read; Messages = $items; NotExact = $other; Clean = $all.Count -gt 0 -and $read -eq $all.Count -and $items -eq 0 -and $other -eq 0 }
}
