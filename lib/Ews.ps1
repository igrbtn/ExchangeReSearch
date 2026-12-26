#Requires -Version 5.1
<#
.SYNOPSIS
    The EWS client: one way to send a request. It reads mailboxes, adds copies to the quarantine
    mailbox and to no other, moves messages of a checked plan to Recoverable Items, puts those that
    were deleted that way back into a folder of the same mailbox, or erases them from there for good.
.DESCRIPTION
    Every request goes through Invoke-EwsRequest, which refuses each operation that is not
    in $script:EwsOperations, $script:EwsWrites, $script:EwsDeletes or $script:EwsMoves. Those of the second list go
    to the quarantine mailbox only: Assert-EwsWrite looks into the settings itself and believes no
    caller. The third one is the only one that deletes: Assert-EwsDelete lets through what
    Register-EwsDeletion has read from the file of a plan, each message once, and nothing else.
    HardDelete is another matter: Assert-EwsErase lets through what Register-EwsErase has read from the
    plan and the journal and Register-EwsEraseNow has seen in Recoverable Items a moment ago.
    The fourth one only brings back: Assert-EwsMove lets through what Register-EwsRestore has read
    from the plan and the journal and Register-EwsMove has seen in Recoverable Items a moment ago.
    Requests are built and answers are read with the XML classes; a document type or an external
    entity in an answer is an error.
    A certificate that Windows does not trust is refused. The operator can trust one exact
    certificate for one server; the check belongs to the single request, nothing is switched
    off for the process.
    What goes wrong is thrown with a kind (Get-EwsFailure), so that a mailbox that was not
    read can never look like one without the message.
    Waiting is done in short steps: a job that is stopped ends within a moment.
#>

# What the client may ask any mailbox for. All of it only reads; a test holds this list
$script:EwsOperations = @('GetFolder', 'FindFolder', 'FindItem', 'GetItem', 'ExportItems')
# What adds something. The quarantine mailbox only, and never sent twice by itself
$script:EwsWrites = @('CreateFolder', 'UploadItems')
# What takes something away: into Recoverable Items, or for good from there and from nowhere else. Only what a
# plan names, and never sent twice
$script:EwsDeletes = @('DeleteItem')
# Messages in one of them, and its only form. A receipt would tell the sender that his mail was deleted unread
$script:EwsMostDeletes = 100
$script:EwsDeleteForm = [ordered]@{ DeleteType = 'SoftDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' }
# Mailbox of each message that may be deleted, by its ItemId (Register-EwsDeletion)
$script:EwsMayDelete = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
# What erases for good: the same operation in another form, and only for what lies in Recoverable Items
$script:EwsEraseForm = [ordered]@{ DeleteType = 'HardDelete'; SendMeetingCancellations = 'SendToNone'; SuppressReadReceipts = 'true' }
# Messages the operator has confirmed, by their number in the plan (Register-EwsErase)
$script:EwsMayErase = @{}
# Of them those that were just seen in Recoverable Items, by the ItemId they have there (Register-EwsEraseNow)
$script:EwsMayEraseNow = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
# What was found before the plan was made and is not in it: never, whatever it looks like
$script:EwsNeverErase = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
# The quarantine they were compared with, by all its addresses
$script:EwsDeleteBeside = ''
# What puts something back. Only from Recoverable Items, only what the journal says was deleted, and never sent twice
$script:EwsMoves = @('MoveItem')
# Messages the operator has confirmed, by their number in the plan (Register-EwsRestore)
$script:EwsMayRestore = @{}
# The folder of the incident they belong to
$script:EwsRestoreIn = ''
# Of them those that were just seen in Recoverable Items, by the ItemId they have there (Register-EwsMove)
$script:EwsMayMove = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
# The header Message-ID. FindItem cuts it after 255 characters
$script:EwsHeaderField = 'message:InternetMessageId'
# All that GetItem may ask for beside the content (MIME)
$script:EwsItemFields = @($script:EwsHeaderField, 'item:ItemClass', 'item:ParentFolderId')
# Folders of the quarantine mailbox, by its address and their id, as the server has given them
$script:EwsOwnFolders = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)

$script:EwsNamespaces = @{
    s = 'http://schemas.xmlsoap.org/soap/envelope/'
    t = 'http://schemas.microsoft.com/exchange/services/2006/types'
    m = 'http://schemas.microsoft.com/exchange/services/2006/messages'
}

# --- Failures ----------------------------------------------------------------

function New-EwsFailure {
    <#
    .SYNOPSIS
        An error to throw. Kind: Refused, NoMailbox, Busy, TimedOut, NoAnswer, Cut,
        Certificate, NotEws, Partial, NotAllowed (by this program) or Failed.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Kind, [Parameter(Mandatory)][string]$Text, [string]$Code, [int]$WaitMs = -1)
    $e = New-Object System.InvalidOperationException $Text
    $e.Data['EwsKind'] = $Kind
    $e.Data['EwsCode'] = $Code
    $e.Data['EwsWaitMs'] = $WaitMs
    $e
}

function Get-EwsFailure {
    # Kind, Code and Text of an error record; an error that is not of this file is Failed
    [CmdletBinding()]
    param([Parameter(Mandatory)]$ErrorItem)
    $e = $ErrorItem.Exception
    $kind = "$($e.Data['EwsKind'])"
    [PSCustomObject]@{ Kind = $(if ($kind) { $kind } else { 'Failed' }); Code = "$($e.Data['EwsCode'])"; Text = $e.Message }
}

function Get-EwsCodeKind {
    # Kind of a response code of Exchange
    [CmdletBinding()]
    param([string]$Code)
    switch -Regex ($Code) {
        '^Error(ImpersonateUserDenied|ImpersonationDenied|ImpersonationFailed|AccessDenied)$' { return 'Refused' }
        '^Error(NonExistentMailbox|MissingEmailAddress|InvalidSmtpAddress|MailboxMoveInProgress|MailboxStoreUnavailable|MailboxFailover)$' { return 'NoMailbox' }
        '^Error(ServerBusy|TooManyObjectsOpened|ExceededConnectionCount|ExceededSubscriptionCount)$' { return 'Busy' }
        '^ErrorTimeoutExpired$' { return 'TimedOut' }
    }
    'Failed'
}

# --- Certificate -------------------------------------------------------------

function Initialize-EwsType {
    # The check runs on a thread of .NET that has no runspace: a scriptblock would fail there
    [CmdletBinding()]
    param()
    if ('ExchangeReSearchCertificateCheck' -as [type]) { return }
    try {
        Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Net.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
public sealed class ExchangeReSearchCertificateCheck {
    private readonly string pin;
    public string Refused = "";
    public bool ByPin;
    public string Sha256 = "";
    public string Thumbprint = "";
    public string Subject = "";
    public ExchangeReSearchCertificateCheck(string pin) { this.pin = pin ?? ""; }
    public RemoteCertificateValidationCallback Callback { get { return Check; } }
    private bool Check(object sender, X509Certificate certificate, X509Chain chain, SslPolicyErrors errors) {
        if (certificate == null) { Refused = "NoCertificate"; return false; }
        X509Certificate2 c = new X509Certificate2(certificate);
        Subject = c.Subject;
        Thumbprint = c.Thumbprint;
        using (SHA256 h = SHA256.Create()) { Sha256 = BitConverter.ToString(h.ComputeHash(c.RawData)).Replace("-", ""); }
        if (errors == SslPolicyErrors.None) { return true; }
        if (pin.Length > 0 && String.Equals(pin, Sha256, StringComparison.OrdinalIgnoreCase)) { ByPin = true; return true; }
        string why = "";
        if ((errors & SslPolicyErrors.RemoteCertificateNameMismatch) != 0) { why = "NameMismatch"; }
        if ((errors & SslPolicyErrors.RemoteCertificateChainErrors) != 0 && chain != null) {
            foreach (X509ChainStatus s in chain.ChainStatus) { why += (why.Length > 0 ? "," : "") + s.Status.ToString(); }
        }
        Refused = why.Length > 0 ? why : errors.ToString();
        return false;
    }
}
'@
    }
    # Two jobs may compile it at the same time
    catch { if (-not ('ExchangeReSearchCertificateCheck' -as [type])) { throw } }
}

function Get-CertificateReason {
    # Plain words for what ExchangeReSearchCertificateCheck found
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Refused)
    $words = foreach ($r in @($Refused -split '\s*,\s*' | Select-Object -Unique)) {
        switch -Regex ($r) {
            '^NameMismatch$' { 'it was issued for another name' }
            '^(UntrustedRoot|PartialChain)$' { 'this computer does not trust its issuer' }
            '^NotTimeValid$' { 'it has expired or is not valid yet' }
            '^Revoked$' { 'it was revoked' }
            '^(RevocationStatusUnknown|OfflineRevocation)$' { 'whether it was revoked could not be checked' }
            '^NoCertificate$' { 'the server sent none' }
            default { $r }
        }
    }
    @($words | Select-Object -Unique) -join ', '
}

# --- Connection --------------------------------------------------------------

function New-EwsConnection {
    <#
    .SYNOPSIS
        Where to send requests and how long to wait. A table, so it can go into a job.
    .PARAMETER Trusted
        Certificates the operator trusts, as in the settings: 'server|SHA-256'. Only the
        entry of this very server counts.
    .PARAMETER BusyRetries
        How often a request is repeated after the server has said that it is busy.
    .PARAMETER BusyMaxSec
        A server that asks for a longer pause than this is given up at once.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Address, [string[]]$Trusted = @(),
        [int]$TimeoutSec = 100, [int]$BusyRetries = 3, [int]$BusyMaxSec = 600
    )
    $wrong = Get-SettingError -Name 'EwsAddress' -Value $Address
    if ($wrong -or -not $Address.Trim()) { throw (New-EwsFailure -Kind Failed -Text $(if ($wrong) { $wrong } else { 'There is no EWS address' })) }
    $uri = [uri]$Address.Trim()
    $pin = ''
    foreach ($t in $Trusted) { $server, $hash = "$t" -split '\|'; if ($hash -and $server -eq $uri.Authority) { $pin = $hash } }
    @{ Uri = $uri; Pin = $pin; TimeoutSec = $TimeoutSec; BusyRetries = $BusyRetries; BusyMaxSec = $BusyMaxSec }
}

function Wait-EwsTask {
    # Result of a .NET task. In short steps, so that the job can be stopped meanwhile
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Task, [Parameter(Mandatory)][datetime]$Until, [Parameter(Mandatory)][string]$Late)
    while (-not $Task.IsCompleted) {
        if ([datetime]::UtcNow -ge $Until) { throw (New-EwsFailure -Kind TimedOut -Text $Late) }
        $null = [System.Threading.Tasks.Task]::WaitAny([System.Threading.Tasks.Task[]]@($Task), 100)
    }
    if ($Task.IsFaulted) { throw $Task.Exception.GetBaseException() }
    if ($Task.IsCanceled) { throw (New-EwsFailure -Kind Cut -Text 'The request was cancelled') }
    if ($Task.GetType().IsGenericType) { $Task.Result }
}

function Wait-EwsPause {
    # The pause a busy server has asked for
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Ms)
    $until = [datetime]::UtcNow.AddMilliseconds($Ms)
    while (($left = ($until - [datetime]::UtcNow).TotalMilliseconds) -gt 0) { Start-Sleep -Milliseconds ([int][math]::Min(200, [math]::Ceiling($left))) }
}

function New-EwsGroupName {
    # Never the same twice: requests of several threads run at the same time, and the first to end closes its group
    "ExchangeReSearch $([guid]::NewGuid())"
}

function Send-EwsBytes {
    <#
    .SYNOPSIS
        One POST with the logon of the operator. Returns Status, Type, Body and Certificate
        of whatever the server answered; throws when there is no whole answer.
    .NOTES
        Bytes is not Mandatory: PowerShell 5.1 would look at each of them, seconds for 20 MB.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [byte[]]$Bytes, [string]$Mailbox)

    Initialize-EwsType
    $name = $Connection.Uri.Authority
    $late = "$name did not answer within $($Connection.TimeoutSec) s"
    $until = [datetime]::UtcNow.AddSeconds($Connection.TimeoutSec)
    # Windows PowerShell on an older .NET offers only TLS 1.0 by itself; 0 lets Windows choose
    if ([int][System.Net.ServicePointManager]::SecurityProtocol -ne 0) {
        [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    }
    $check = New-Object ExchangeReSearchCertificateCheck $Connection.Pin
    $request = [System.Net.HttpWebRequest][System.Net.WebRequest]::Create($Connection.Uri)
    $response = $null
    $group = ''
    $whole = $false
    try {
        $request.Method = 'POST'
        $request.ContentType = 'text/xml; charset=utf-8'
        $request.Accept = 'text/xml'
        $request.UserAgent = 'ExchangeReSearch'
        $request.UseDefaultCredentials = $true
        # The logon goes to this server and to nobody else
        $request.AllowAutoRedirect = $false
        $request.Proxy = $null
        $request.ServerCertificateValidationCallback = $check.Callback
        # A connection of its own, closed in the end. The logon is bound to it anyway, so .NET opens a new
        # one each time and leaves the old ones open. And a request that writes is not sent again by
        # .NET, as it does when the server has closed a connection that was kept
        $group = New-EwsGroupName
        $request.ConnectionGroupName = $group
        $request.ServicePoint.ConnectionLimit = 16
        $request.ServicePoint.Expect100Continue = $false
        # Exchange finds the server of the mailbox by it
        if ($Mailbox) { $request.Headers.Add('X-AnchorMailbox', $Mailbox) }
        $request.ContentLength = $Bytes.Length
        $out = Wait-EwsTask -Task $request.GetRequestStreamAsync() -Until $until -Late $late
        # On .NET Framework this task has a result, an empty one. Let out it would make a list of the
        # answer, and PowerShell would take the body of a list apart, byte by byte: 2 GB for 30 MB
        try { $null = Wait-EwsTask -Task $out.WriteAsync($Bytes, 0, $Bytes.Length) -Until $until -Late $late } finally { $out.Dispose() }
        try { $response = Wait-EwsTask -Task $request.GetResponseAsync() -Until $until -Late $late }
        catch [System.Net.WebException] {
            # A status of 400 and more: SOAP faults come this way
            if (-not $_.Exception.Response) { throw }
            $response = $_.Exception.Response
        }
        $body = New-Object System.IO.MemoryStream
        $stream = $response.GetResponseStream()
        # In one go: a loop here goes round for every few KB
        $null = Wait-EwsTask -Task $stream.CopyToAsync($body) -Until $until -Late $late
        $whole = $true
        [PSCustomObject]@{ Status = [int]$response.StatusCode; Type = "$($response.ContentType)"; Body = $body.ToArray(); Certificate = $check }
    }
    catch {
        $e = $_.Exception
        while ($e -is [System.Management.Automation.MethodInvocationException] -and $e.InnerException) { $e = $e.InnerException }
        if ($e.Data['EwsKind']) { throw }
        if ($check.Refused) {
            $new = New-EwsFailure -Kind Certificate -Code $check.Refused -Text "The certificate of $name is not trusted: $(Get-CertificateReason -Refused $check.Refused). Subject $($check.Subject), thumbprint $($check.Thumbprint)"
            $new.Data['Thumbprint'] = $check.Thumbprint
            $new.Data['Sha256'] = $check.Sha256
            throw $new
        }
        $first = $e
        while ($first.InnerException) { $first = $first.InnerException }
        $none = $e -is [System.Net.WebException] -and "$($e.Status)" -in 'NameResolutionFailure', 'ConnectFailure'
        if ($first -is [System.Net.Sockets.SocketException] -and "$($first.SocketErrorCode)" -in 'ConnectionRefused', 'HostNotFound', 'NoData', 'TryAgain', 'HostUnreachable', 'NetworkUnreachable') { $none = $true }
        if ($none) { throw (New-EwsFailure -Kind NoAnswer -Text "No connection to ${name}: $($first.Message)") }
        throw (New-EwsFailure -Kind Cut -Text "The connection to $name broke: $($first.Message)")
    }
    finally {
        # Closing alone would read the rest of the answer first
        if (-not $whole) { $request.Abort() }
        if ($response) { $response.Dispose() }
        if ($group) { $null = $request.ServicePoint.CloseConnectionGroup($group) }
    }
}

# --- XML ---------------------------------------------------------------------

function Add-EwsNode {
    <#
    .SYNOPSIS
        Append an element such as 't:FieldURI' and return it. Text and attributes are escaped
        by the XML classes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Parent, [Parameter(Mandatory)][string]$Name, [hashtable]$With = @{}, [string]$Text)
    $doc = if ($Parent -is [System.Xml.XmlDocument]) { $Parent } else { $Parent.OwnerDocument }
    $prefix, $local = $Name -split ':'
    $node = $doc.CreateElement($prefix, $local, $script:EwsNamespaces[$prefix])
    foreach ($key in $With.Keys) { $node.SetAttribute($key, "$($With[$key])") }
    if ($Text) { $null = $node.AppendChild($doc.CreateTextNode($Text)) }
    $null = $Parent.AppendChild($node)
    # An element is a list of its children to the pipeline
    Write-Output -InputObject $node -NoEnumerate
}

function New-EwsRequest {
    <#
    .SYNOPSIS
        An envelope for one operation. Returns Document and Operation, the element to fill.
    .PARAMETER Mailbox
        The mailbox to open with impersonation; without it the one of the operator.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name, [hashtable]$With = @{}, [string]$Mailbox)
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $envelope = Add-EwsNode $doc 's:Envelope'
    $header = Add-EwsNode $envelope 's:Header'
    $null = Add-EwsNode $header 't:RequestServerVersion' @{ Version = 'Exchange2016' }
    if ($Mailbox) {
        $sid = Add-EwsNode (Add-EwsNode $header 't:ExchangeImpersonation') 't:ConnectingSID'
        $null = Add-EwsNode $sid 't:SmtpAddress' -Text $Mailbox
    }
    $operation = Add-EwsNode (Add-EwsNode $envelope 's:Body') "m:$Name" $With
    @{ Document = $doc; Operation = $operation }
}

function Get-EwsNode {
    # Elements by XPath with the prefixes s, t and m
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Node, [Parameter(Mandatory)][string]$Path)
    $doc = if ($Node -is [System.Xml.XmlDocument]) { $Node } else { $Node.OwnerDocument }
    $names = New-Object System.Xml.XmlNamespaceManager $doc.NameTable
    foreach ($prefix in $script:EwsNamespaces.Keys) { $names.AddNamespace($prefix, $script:EwsNamespaces[$prefix]) }
    foreach ($n in $Node.SelectNodes($Path, $names)) { Write-Output -InputObject $n -NoEnumerate }
}

function Get-EwsText {
    # Text of the first element of the path, or an empty string
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Node, [Parameter(Mandatory)][string]$Path)
    $found = @(Get-EwsNode $Node $Path)
    if ($found.Count -gt 0) { $found[0].InnerText } else { '' }
}

function Assert-EwsRequest {
    # The last look at a request before it is sent: one operation, and one that is allowed
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document, [string]$Mailbox)
    $found = @(Get-EwsNode $Document '/s:Envelope/s:Body/*')
    $names = @($found | ForEach-Object { $_.LocalName })
    if ($found.Count -ne 1 -or $found[0].NamespaceURI -cne $script:EwsNamespaces.m -or ($script:EwsOperations + $script:EwsWrites + $script:EwsDeletes + $script:EwsMoves) -cnotcontains $names[0]) {
        throw (New-EwsFailure -Kind Failed -Text "This program does not do that, the request was not sent: $($names -join ', ')")
    }
    if ($script:EwsWrites -ccontains $names[0]) { Assert-EwsWrite -Document $Document -Operation $found[0] -Mailbox $Mailbox; return }
    # Everything that does not say exactly the one word goes the old way, and that one lets only SoftDelete through
    if ($script:EwsDeletes -ccontains $names[0] -and $found[0].GetAttribute('DeleteType') -ceq $script:EwsEraseForm.DeleteType) { Assert-EwsErase -Document $Document -Operation $found[0] -Mailbox $Mailbox; return }
    if ($script:EwsDeletes -ccontains $names[0]) { Assert-EwsDelete -Document $Document -Operation $found[0] -Mailbox $Mailbox; return }
    if ($script:EwsMoves -ccontains $names[0]) { Assert-EwsMove -Document $Document -Operation $found[0] -Mailbox $Mailbox; return }
    if ($names[0] -cne 'GetItem') { return }
    $content = $false
    foreach ($n in Get-EwsNode $found[0] './/*') {
        $ok = switch -CaseSensitive ($n.LocalName) {
            { $_ -cin 'ItemShape', 'AdditionalProperties', 'ItemIds', 'ItemId' } { $true }
            'BaseShape' { $n.InnerText -ceq 'IdOnly' }
            'IncludeMimeContent' { $content = $n.InnerText -cne 'false'; $true }
            'FieldURI' { $script:EwsItemFields -ccontains $n.GetAttribute('FieldURI') }
            # PR_SEARCH_KEY
            'ExtendedFieldURI' { $n.Attributes.Count -eq 2 -and $n.GetAttribute('PropertyTag') -ceq '0x300B' }
            default { $false }
        }
        if (-not $ok) { throw (New-EwsFailure -Kind Failed -Text "Of a message this program does not read that, the request was not sent: $($n.LocalName) $($n.GetAttribute('FieldURI'))") }
    }
    # Several of them would be in memory at the same time
    if ($content -and @(Get-EwsNode $found[0] './/t:ItemId').Count -ne 1) { throw (New-EwsFailure -Kind Failed -Text 'The content is read of one message at a time, the request was not sent') }
}

function Assert-EwsWrite {
    <#
    .SYNOPSIS
        Refuse every request that adds something, unless all of it goes to the quarantine
        mailbox that stands in the settings now. Whoever calls, and whatever he says.
    .DESCRIPTION
        The mailbox that is opened has to be the quarantine. And the folder has to be one the
        server has given for it, or the top of it: an id or a name of a folder in another
        mailbox could be opened too, where the quarantine account has a right to it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document, [Parameter(Mandatory)][System.Xml.XmlNode]$Operation, [string]$Mailbox)
    $no = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing was written, the request was not sent: $Why") }
    $set = "$((Get-AppSettings).QuarantineMailbox)".Trim()
    if ($script:SettingsUnread) { & $no "the settings cannot be read, so the quarantine mailbox is not known: $script:SettingsUnread" }
    if (-not $set) { & $no 'no quarantine mailbox is set' }
    $who = @(Get-EwsNode $Document '/s:Envelope/s:Header//t:ConnectingSID/*')
    if ($who.Count -ne 1 -or $who[0].LocalName -cne 'SmtpAddress' -or $who[0].InnerText -ne $set -or $Mailbox -ne $set) { & $no "only the quarantine mailbox $set is written to, and this was for $(if ($who.Count) { $who[0].InnerText } else { 'the mailbox of the operator' })" }
    $folders = 0
    $other = ''
    foreach ($n in Get-EwsNode $Operation './/*') {
        $ok = switch -CaseSensitive ("$($Operation.LocalName) $($n.LocalName)") {
            { $_ -cin 'CreateFolder ParentFolderId', 'CreateFolder Folders', 'CreateFolder Folder', 'CreateFolder FolderClass', 'CreateFolder DisplayName', 'UploadItems Items', 'UploadItems Data' } { $true }
            { $_ -cin 'CreateFolder FolderId', 'UploadItems ParentFolderId' } { if ($_ -ceq 'UploadItems ParentFolderId' -or $n.HasAttribute('Id')) { $folders++ }; $script:EwsOwnFolders.Contains("$($set.ToLowerInvariant())|$($n.GetAttribute('Id'))") }
            'CreateFolder DistinguishedFolderId' { $folders++; $n.GetAttribute('Id') -ceq 'msgfolderroot' -and -not $n.HasChildNodes }
            # A new one, and a usual one: nothing that is there is written over
            'UploadItems Item' { $n.Attributes.Count -eq 1 -and $n.GetAttribute('CreateAction') -ceq 'CreateNew' }
            default { $false }
        }
        if (-not $ok) { $other = $n.LocalName; break }
    }
    if ($other) { & $no "$other is not one of a folder in the quarantine mailbox $set" }
    if ($folders -eq 0) { & $no 'it does not say into which folder' }
}

function Get-EwsDeletion {
    <#
    .SYNOPSIS
        What of a plan may be deleted: Mailbox (of each message, by its ItemId), Refused (why, by the
        mailbox), Fact (by the mailbox), Quarantine and Lost (former quarantines that no mailbox has any
        more). Throws when nothing of it may be.
    .DESCRIPTION
        The client reads the file itself and compares its SHA-256: it takes no list from a caller.
        A plan that names the quarantine as one of its mailboxes, or another quarantine than the
        settings, or a message in a mailbox that was a quarantine before, allows nothing. A mailbox has
        several addresses, so Exchange is asked for all of them, now: a mailbox of the plan whose
        addresses it does not give is refused.
    .PARAMETER No
        Numbers of the messages in the plan that this is about.
    .PARAMETER Word
        deleted, restored or erased: the same mailboxes are out of reach for all of them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Sha256, [Parameter(Mandatory)][AllowEmptyCollection()][int[]]$No, [ValidateSet('deleted', 'restored', 'erased')][string]$Word = 'deleted')
    $deny = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing of this plan may be ${Word}: $Why") }
    try { $file = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256 } catch { & $deny "$_" }
    $set = "$((Get-AppSettings).QuarantineMailbox)".Trim()
    if ($script:SettingsUnread) { & $deny "the settings cannot be read, so the quarantine mailbox is not known: $script:SettingsUnread" }
    if (-not $set -or $set -ne "$($file.Fact.quarantine)") { & $deny "it names the quarantine '$($file.Fact.quarantine)', and the settings have '$set'" }
    if ($file.Fact.forDeletion -ne 1) { & $deny 'it was made by a version that could not delete, and that did not look for former quarantine mailboxes. Search again for a new plan' }
    # The copies of earlier incidents lie there, whatever the settings say now
    try { $former = Get-FormerQuarantine -Root (Split-Path (Split-Path $PlanPath)) } catch { & $deny "$_" }
    $wanted = New-Object 'System.Collections.Generic.HashSet[int]' (, $No)
    $of = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $guids = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $boxes = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($r in $file.Rows) {
        if ($r.t -ceq 'mailbox') { $guids["$($r.address)"] = "$($r.guid)" }
        if ($r.t -ceq 'mailbox' -and "$($r.address)" -eq $set) { & $deny 'the quarantine is one of its mailboxes' }
        if ($r.t -cne 'item') { continue }
        $id = "$($r.itemId)"; $box = "$($r.mailbox)"
        if (-not $id -or -not $box -or $box -eq $set) { & $deny "message $($r.no) has no id, no mailbox, or lies in the quarantine" }
        if ($former.Contains($box)) { & $deny "message $($r.no) lies in $box, and that was the quarantine of an incident before" }
        if (Test-CopyPlace "$($r.folder)") { & $deny "message $($r.no) lies in a folder of quarantine copies" }
        if (-not $seen.Add($id)) { & $deny "message $($r.no) is in it twice" }
        $null = $boxes.Add($box)
        if ($wanted.Contains([int]$r.no)) { $of[$id] = $box }
    }
    # Every address of each quarantine, the present one and the former ones
    $old = @(@($set) + @($former | Where-Object { $_ -notlike 'guid:*' }) | Select-Object -Unique)
    $now = Read-MailboxByAddress -Address ([string[]]$old)
    # Which quarantine has this address or GUID
    $names = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($q in $old) { $names[$q] = $q }
    # Also when it has another address now, or is known by its GUID alone
    foreach ($q in $former) { if ($q -like 'guid:*') { $names[$q] = "a former quarantine with the GUID $($q.Substring(5))" } }
    $lost = @()
    foreach ($q in $old) {
        $n = $now[$q]
        if ($n.Why) { & $deny "the addresses of the quarantine mailbox $q could not be read: $($n.Why)" }
        if (-not $n.Fact) { if ($q -eq $set) { & $deny "Exchange has no mailbox with the address of the quarantine, $q" }; $lost += $q; continue }
        foreach ($a in @("guid:$($n.Fact.Guid)") + @($n.Fact.Alias)) { if ($a -ne 'guid:not known') { $names[$a] = $q } }
    }
    $refused = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $facts = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    $now = Read-MailboxByAddress -Address ([string[]]@($boxes))
    foreach ($box in $boxes) {
        $f = $now[$box].Fact
        foreach ($a in @($box, "guid:$($f.Guid)") + @($f.Alias)) { if ($a -and $names.ContainsKey($a)) { & $deny "$box is the mailbox of $($names[$a]), and that is the quarantine, or was the quarantine of an incident before" } }
        if (-not $f) { $refused[$box] = if ($now[$box].Why) { "its addresses could not be read: $($now[$box].Why)" } else { 'no mailbox has this address any more' }; continue }
        $facts[$box] = $f
        if ($guids[$box] -in '', $null, 'not known') { $refused[$box] = 'the search did not get the GUID of this mailbox, so whether it is still the same one cannot be told. Search again' }
        elseif ($f.Guid -ne $guids[$box]) { $refused[$box] = 'its address belongs to another mailbox than the one that was searched. Search again' }
    }
    [PSCustomObject]@{ Mailbox = $of; Refused = $refused; Fact = $facts; Quarantine = $set; Lost = $lost }
}

function Register-EwsDeletion {
    <#
    .SYNOPSIS
        Allow the client to delete the messages of this plan that Get-EwsDeletion finds, each of them once
        and only from its own mailbox. What was allowed before is not any more. Returns how many there are.
    .PARAMETER Refused
        Filled with the mailboxes that nothing is deleted from, and why.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Sha256, [Parameter(Mandatory)][int[]]$No, [hashtable]$Refused = @{})
    $script:EwsMayDelete.Clear()
    $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No
    # Closed after it was confirmed: read from the disk, whatever the caller knows
    if (Test-IncidentClosed -Path (Split-Path $PlanPath)) { throw (New-EwsFailure -Kind NotAllowed -Text 'Nothing of this plan may be deleted: the incident is closed') }
    $why = Get-CopiesFault -Path (Split-Path $PlanPath)
    if ($why) { throw (New-EwsFailure -Kind NotAllowed -Text "Nothing of this plan may be deleted: $why") }
    foreach ($box in $may.Refused.Keys) { $Refused[$box] = $may.Refused[$box] }
    foreach ($id in $may.Mailbox.Keys) { $box = $may.Mailbox[$id]; if (-not $may.Refused.ContainsKey($box)) { $script:EwsMayDelete[$id] = $box.ToLowerInvariant() } }
    $script:EwsDeleteBeside = $may.Quarantine
    $script:EwsMayDelete.Count
}

function Assert-EwsDelete {
    <#
    .SYNOPSIS
        Refuse every deletion but the one form this program has: messages of a registered plan, into
        Recoverable Items, from the mailbox the plan has them in. Whoever calls, and whatever he says.
    .DESCRIPTION
        A message that passes is struck off: whatever comes of the request, the same one is not sent
        again before the operator has confirmed anew and the plan was registered again.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document, [Parameter(Mandatory)][System.Xml.XmlNode]$Operation, [string]$Mailbox)
    $no = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing was deleted, the request was not sent: $Why") }
    $form = @($Operation.Attributes | Where-Object { $_.Prefix -cne 'xmlns' })
    foreach ($a in $form) { if (@($script:EwsDeleteForm.Keys) -cnotcontains $a.Name -or $script:EwsDeleteForm[$a.Name] -cne $a.Value) { & $no "$($a.Name) $($a.Value) is not what this program does" } }
    if ($form.Count -ne $script:EwsDeleteForm.Count) { & $no "it has to say $($script:EwsDeleteForm.Keys -join ', ')" }
    $set = "$((Get-AppSettings).QuarantineMailbox)".Trim()
    if ($script:SettingsUnread) { & $no "the settings cannot be read, so the quarantine mailbox is not known: $script:SettingsUnread" }
    $who = @(Get-EwsNode $Document '/s:Envelope/s:Header//t:ConnectingSID/*')
    if ($who.Count -ne 1 -or $who[0].LocalName -cne 'SmtpAddress' -or -not $Mailbox -or $who[0].InnerText -ne $Mailbox) { & $no 'it does not name one mailbox' }
    if (-not $set -or $Mailbox -eq $set) { & $no 'nothing is ever deleted from the quarantine mailbox, and one has to be set' }
    if ($set -ne $script:EwsDeleteBeside) { & $no "the plan was checked with another quarantine than $set" }
    $box = $Mailbox.ToLowerInvariant()
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $lists = 0
    foreach ($n in Get-EwsNode $Operation './/*') {
        if ($n.LocalName -ceq 'ItemIds' -and [object]::ReferenceEquals($n.ParentNode, $Operation)) { $lists++; continue }
        $id = $n.GetAttribute('Id')
        if ($n.LocalName -cne 'ItemId' -or $n.Attributes.Count -ne 1 -or -not $id -or $n.HasChildNodes) { & $no "$($n.LocalName) is not one message by its ItemId" }
        if (-not $ids.Add($id)) { & $no 'it names a message twice' }
        if (-not $script:EwsMayDelete.ContainsKey($id)) { & $no 'it names a message that is not in the checked plan, or was sent already' }
        if ($script:EwsMayDelete[$id] -cne $box) { & $no "it names a message of another mailbox than $Mailbox" }
    }
    if ($lists -ne 1 -or $ids.Count -lt 1 -or $ids.Count -gt $script:EwsMostDeletes) { & $no "it names $($ids.Count) messages, and one request has 1 to $script:EwsMostDeletes" }
    foreach ($id in $ids) { $script:EwsMayDelete.Remove($id) }
}

function Register-EwsRestore {
    <#
    .SYNOPSIS
        Allow the client to put these messages of a plan back, each of them once. What was allowed before
        is not any more. Returns how many there are.
    .DESCRIPTION
        The client reads the plan and the journal of its incident itself. The journal has to say that this
        incident has deleted the message, that the operator has confirmed its restore, and that it was not
        put back already. One that was only found in Recoverable Items needs a confirmation that names it
        as such. Quarantine mailboxes, the present one and former ones, are out of reach as for a deletion.
    .PARAMETER Refused
        Filled with the mailboxes that nothing is put back into, and why.
    .PARAMETER Barred
        Filled with the messages that are not allowed, by number (Get-RestoreBar).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Sha256, [Parameter(Mandatory)][int[]]$No, [hashtable]$Refused = @{}, [hashtable]$Barred = @{})
    $script:EwsMayRestore = @{}
    $script:EwsMayMove.Clear()
    $deny = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing of this plan may be restored: $Why") }
    $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No -Word restored
    $story = Get-IncidentStory -Path (Split-Path $PlanPath)
    if ($story.Damage) { & $deny $story.Damage }
    if ("$($story.Plan.sha256)" -cne $Sha256) { & $deny 'the journal of the incident goes on with another plan' }
    if (-not $story.Delete -or -not $story.Restore) { & $deny 'the journal has no confirmed restore of its messages' }
    # A restore that is confirmed after that opens it again
    if ($story.ClosedNow) { & $deny 'the incident is closed' }
    $rows = @{}
    $file = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256
    try { $bar = Get-RestoreBar -PlanPath $PlanPath -File $file } catch { & $deny "$_" }
    foreach ($r in $file.Rows) { if ($r.t -ceq 'item') { $rows[[int]$r.no] = $r } }
    $new = @{}
    foreach ($n in $No) {
        $r = $rows[$n]
        $was = $story.Delete.Outcome[$n]
        $c = $story.Copy.Outcome[$n]
        if (-not $r -or "$($was.outcome)" -cne 'OK' -or $was.intent -ne $true) { & $deny "message $n was not deleted by this incident" }
        $asked = "$($story.Restore.Now[$n])"
        if (-not $asked -or ($was.code -ceq $script:OnlyFound -and $asked -cne $script:OnlyFound)) { & $deny "nobody has confirmed that message $n is put back$(if ($asked) { ', although the server did not confirm its deletion' })" }
        if ("$($story.Restore.Outcome[$n].outcome)" -cin 'OK', 'UNKNOWN') { & $deny "message $n was put back already, or nobody knows it yet" }
        if ($story.Erase -and "$($story.Erase.Outcome[$n].outcome)" -cin 'OK', 'UNKNOWN') { & $deny "message $n was erased for good, or nobody knows it yet" }
        if ("$($c.outcome)" -cne 'OK' -or -not $c.searchKey -or $c.searchKey -cne "$($r.searchKey)") { & $deny "message $n has no proven copy to compare it with" }
        if ($bar[$n]) { $Barred[$n] = $bar[$n]; continue }
        $box = "$($r.mailbox)"
        if (-not $may.Refused.ContainsKey($box)) { $new[$n] = @{ Mailbox = $box.ToLowerInvariant(); FolderId = "$($r.folderId)"; Archive = [bool]$r.archive; SearchKey = $c.searchKey; MessageId = "$($c.messageId)" } }
    }
    foreach ($box in $may.Refused.Keys) { $Refused[$box] = $may.Refused[$box] }
    $script:EwsDeleteBeside = $may.Quarantine
    $script:EwsRestoreIn = Split-Path $PlanPath
    $script:EwsMayRestore = $new
    $new.Count
}

function Read-EwsTree {
    # Folders below these roots of a mailbox: path by id (Get-EwsFolderPath). Throws when they were not all read
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][string]$Root)
    $list = @(Read-EwsList -Connection $Connection -Ask @{ Name = 'FindFolder'; Mailbox = $Mailbox } -Parent $Root)[0]
    if ($list.Error) { throw (New-EwsFailure -Kind $list.Kind -Text "The folders of the mailbox cannot be read: $($list.Error)") }
    Write-Output -InputObject (Get-EwsFolderPath -Nodes $list.Nodes) -NoEnumerate
}

function Read-EwsInbox {
    # Id of the Inbox of a mailbox
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox)
    $request = New-EwsRequest -Name 'GetFolder' -Mailbox $Mailbox
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderShape') 't:BaseShape' -Text 'IdOnly'
    $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderIds') 't:DistinguishedFolderId' @{ Id = 'inbox' }
    $answer = Get-EwsOnly -Document (Invoke-EwsRequest -Connection $Connection -Request $request -Mailbox $Mailbox)
    $id = @(Get-EwsNode $answer './m:Folders/*/t:FolderId')
    if ($id.Count -ne 1 -or -not $id[0].GetAttribute('Id')) { throw (New-EwsFailure -Kind Partial -Text 'The server did not say which folder is the Inbox') }
    $id[0].GetAttribute('Id')
}

function Register-EwsMove {
    <#
    .SYNOPSIS
        Directly before the entry in the journal: the client looks itself where these messages and their
        folders are now, and allows to move those that are as they have to be. Returns by number Code and
        Text of all others.
    .DESCRIPTION
        A message has to lie in the folder Deletions of Recoverable Items of its own mailbox, with the
        SearchKey and the MessageId of its proven copy and unchanged since its content was compared. It
        goes to the folder of the plan. Only when that one is not among the folders of the mailbox any
        more, the Inbox of the same mailbox is allowed.
    .PARAMETER Item
        no, itemId, changeKey, and folderId, the target.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $script:EwsMayMove.Clear()
    # The journal on the disk, before each batch
    if ($script:EwsMayRestore.Count -and (Test-IncidentClosed -Path $script:EwsRestoreIn)) { throw (New-EwsFailure -Kind NotAllowed -Text 'Nothing more of this plan may be restored: the incident is closed') }
    $box = $Mailbox.ToLowerInvariant()
    $wrong = @{}
    $say = { param($No, $Code, $Text) $wrong[[int]$No] = [PSCustomObject]@{ Code = $Code; Text = $Text } }
    $trees = @{}
    $tree = { param($Root) if (-not $trees[$Root]) { $trees[$Root] = Read-EwsTree -Connection $Connection -Mailbox $Mailbox -Root $Root }; Write-Output -InputObject $trees[$Root] -NoEnumerate }
    $inbox = ''
    $go = @(foreach ($i in $Item) {
        $row = $script:EwsMayRestore[[int]$i.no]
        if (-not $row -or $row.Mailbox -cne $box) { & $say $i.no 'NotAllowed' "it is not a message of $Mailbox whose restore was confirmed, or it was sent already"; continue }
        $i
    })
    if (-not $go) { return $wrong }
    # The folders first: what can change until the request is sent is the message
    $targets = @{}
    foreach ($i in $go) {
        $row = $script:EwsMayRestore[[int]$i.no]
        $live = & $tree $(if ($row.Archive) { 'archivemsgfolderroot' } else { 'msgfolderroot' })
        if ($live.ContainsKey($row.FolderId)) { $targets[[int]$i.no] = $row.FolderId; continue }
        if (-not $inbox) { $inbox = Read-EwsInbox -Connection $Connection -Mailbox $Mailbox }
        $targets[[int]$i.no] = $inbox
    }
    $bins = @{}
    foreach ($archive in @($go | ForEach-Object { $script:EwsMayRestore[[int]$_.no].Archive } | Select-Object -Unique)) { $bins[$archive] = & $tree $(if ($archive) { 'archiverecoverableitemsroot' } else { 'recoverableitemsroot' }) }
    $now = Read-PlannedItem -Run @{ Connection = $Connection } -Mailbox $Mailbox -Item $go
    foreach ($i in $go) {
        $no = [int]$i.no
        $row = $script:EwsMayRestore[$no]
        $n = $now[$no]
        if ($n.Code -ceq 'ErrorItemNotFound') { & $say $no 'Touched' 'it went from Recoverable Items while it was looked at'; continue }
        if ($n.Code -cne 'NoError') { & $say $no $n.Code "it could not be read again: $($n.Code): $($n.Text)"; continue }
        if ("$($bins[$row.Archive][$n.FolderId])" -notmatch $script:UserBin) { & $say $no 'NotAllowed' 'it does not lie in Recoverable Items of its mailbox'; continue }
        if (-not $n.SearchKey -or $n.SearchKey -cne $row.SearchKey -or $n.MessageId -cne $row.MessageId) { & $say $no 'NotAllowed' 'it is another message than the one that was deleted'; continue }
        if (-not $n.ChangeKey -or $n.ChangeKey -cne "$($i.changeKey)") { & $say $no 'Touched' 'it was changed while it was looked at'; continue }
        if ("$($i.folderId)" -cne $targets[$no]) { & $say $no 'Touched' 'its folder came or went while it was looked at'; continue }
        $script:EwsMayMove["$($i.itemId)"] = @{ No = $no; Mailbox = $box; FolderId = $targets[$no] }
    }
    $wrong
}

function Assert-EwsMove {
    <#
    .SYNOPSIS
        Refuse every move but the one this program has: messages that Register-EwsMove has just seen, out of
        Recoverable Items, into the one folder of the same mailbox that was found for them. Whoever calls,
        and whatever he says.
    .DESCRIPTION
        A message that passes is struck off, with its number: whatever comes of the request, it is not
        sent again before the operator has confirmed anew.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document, [Parameter(Mandatory)][System.Xml.XmlNode]$Operation, [string]$Mailbox)
    $no = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing was moved, the request was not sent: $Why") }
    if (@($Operation.Attributes | Where-Object { $_.Prefix -cne 'xmlns' }).Count) { & $no 'it says more than this program does' }
    $set = "$((Get-AppSettings).QuarantineMailbox)".Trim()
    if ($script:SettingsUnread) { & $no "the settings cannot be read, so the quarantine mailbox is not known: $script:SettingsUnread" }
    $who = @(Get-EwsNode $Document '/s:Envelope/s:Header//t:ConnectingSID/*')
    if ($who.Count -ne 1 -or $who[0].LocalName -cne 'SmtpAddress' -or -not $Mailbox -or $who[0].InnerText -ne $Mailbox) { & $no 'it does not name one mailbox' }
    if (-not $set -or $Mailbox -eq $set) { & $no 'nothing is ever moved in the quarantine mailbox, and one has to be set' }
    if ($set -ne $script:EwsDeleteBeside) { & $no "the plan was checked with another quarantine than $set" }
    $box = $Mailbox.ToLowerInvariant()
    $parts = @(Get-EwsNode $Operation './*')
    if (($parts.LocalName -join ' ') -cne 'ToFolderId ItemIds ReturnNewItemIds' -or $parts[2].InnerText -cne 'true') { & $no 'it is not one move of messages into one folder' }
    $to = @(Get-EwsNode $parts[0] './*')
    # By its id only: a name of Exchange could be opened in another mailbox
    if ($to.Count -ne 1 -or $to[0].LocalName -cne 'FolderId' -or $to[0].Attributes.Count -ne 1 -or -not $to[0].GetAttribute('Id') -or $to[0].HasChildNodes) { & $no 'it does not name one folder by its id' }
    $folder = $to[0].GetAttribute('Id')
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($n in Get-EwsNode $parts[1] './/*') {
        $id = $n.GetAttribute('Id')
        if ($n.LocalName -cne 'ItemId' -or $n.Attributes.Count -ne 1 -or -not $id -or $n.HasChildNodes) { & $no "$($n.LocalName) is not one message by its ItemId" }
        if (-not $ids.Add($id)) { & $no 'it names a message twice' }
        $may = $script:EwsMayMove[$id]
        if (-not $may) { & $no 'it names a message that was not checked, or was sent already' }
        if ($may.Mailbox -cne $box) { & $no "it names a message of another mailbox than $Mailbox" }
        if ($may.FolderId -cne $folder) { & $no 'it names another folder than the one of this message' }
    }
    if ($ids.Count -lt 1 -or $ids.Count -gt $script:EwsMostDeletes) { & $no "it names $($ids.Count) messages, and one request has 1 to $script:EwsMostDeletes" }
    foreach ($id in $ids) { $script:EwsMayRestore.Remove($script:EwsMayMove[$id].No); $script:EwsMayMove.Remove($id) }
}

function Register-EwsErase {
    <#
    .SYNOPSIS
        Allow the client to erase these messages of a plan for good, each of them once. What was allowed
        before is not any more. Returns how many there are.
    .DESCRIPTION
        The client reads the plan and the journal of its incident itself. The journal has to say that this
        incident has deleted the message, that all mailboxes were checked after that and not long ago, that
        the operator has confirmed the erasing last of all, and that the message was neither put back nor
        erased. One that was only found in Recoverable Items needs a confirmation that names it as such.
        Quarantine mailboxes, the present one and former ones, are out of reach as for a deletion.
    .PARAMETER Refused
        Filled with the mailboxes that nothing is erased from, and why.
    .PARAMETER Barred
        Filled with the messages that are not allowed, by number (Get-RestoreBar, Get-EraseHeld).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$PlanPath, [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Sha256, [Parameter(Mandatory)][int[]]$No, [hashtable]$Refused = @{}, [hashtable]$Barred = @{})
    $script:EwsMayErase = @{}
    $script:EwsMayEraseNow.Clear()
    $script:EwsNeverErase.Clear()
    $deny = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing of this plan may be erased: $Why") }
    $may = Get-EwsDeletion -PlanPath $PlanPath -Sha256 $Sha256 -No $No -Word erased
    $story = Get-IncidentStory -Path (Split-Path $PlanPath)
    if ($story.Damage) { & $deny $story.Damage }
    if ("$($story.Plan.sha256)" -cne $Sha256) { & $deny 'the journal of the incident goes on with another plan' }
    if (-not $story.Delete -or -not $story.Erase -or $story.Turn -cne 'Erase') { & $deny 'the journal has no confirmed erasing of its messages' }
    $unread = Read-UnreadMailbox -Story $story
    $why = Get-EraseStop -Story $story -Unread $unread
    if ($why) { & $deny $why }
    $file = Read-IncidentFile -Path $PlanPath -Kind 'plan' -Sha256 $Sha256
    $held = Get-EraseHeld -Story $story -Item $file.Rows -Unread $unread
    try { $bar = Get-RestoreBar -PlanPath $PlanPath -File $file -Erase } catch { & $deny "$_" }
    $rows = @{}
    $never = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    foreach ($r in $file.Rows) { if ($r.t -ceq 'item') { $rows[[int]$r.no] = $r } elseif ($r.t -ceq 'skipped') { $null = $never.Add("$($r.itemId)") } }
    $new = @{}
    foreach ($n in $No) {
        $r = $rows[$n]
        $was = $story.Delete.Outcome[$n]
        $c = $story.Copy.Outcome[$n]
        if (-not $r -or "$($was.outcome)" -cne 'OK' -or $was.intent -ne $true) { & $deny "message $n was not deleted by this incident" }
        $asked = "$($story.Erase.Now[$n])"
        if (-not $asked -or ($was.code -ceq $script:OnlyFound -and $asked -cne $script:OnlyFound)) { & $deny "nobody has confirmed that message $n is erased$(if ($asked) { ', although the server did not confirm its deletion' })" }
        if ("$($story.Erase.Outcome[$n].outcome)" -cnotin '', 'NOT STARTED', 'FAILED') { & $deny "message $n was erased already, or nobody knows it yet" }
        if ($story.Restore -and "$($story.Restore.Outcome[$n].outcome)" -cnotin '', 'NOT STARTED', 'FAILED') { & $deny "message $n was put back, or nobody knows it yet" }
        if ("$($c.outcome)" -cne 'OK' -or -not $c.searchKey -or $c.searchKey -cne "$($r.searchKey)") { & $deny "message $n has no proven copy" }
        if ($bar[$n]) { $Barred[$n] = $bar[$n]; continue }
        $box = "$($r.mailbox)"
        if ($held[$box]) { $Barred[$n] = [PSCustomObject]@{ Code = 'NotChecked'; Text = "nothing is erased from this mailbox now: $($held[$box].Text)" }; continue }
        if (-not $may.Refused.ContainsKey($box)) { $new[$n] = @{ Mailbox = $box.ToLowerInvariant(); Archive = [bool]$r.archive; SearchKey = $c.searchKey; MessageId = "$($c.messageId)" } }
    }
    foreach ($box in $may.Refused.Keys) { $Refused[$box] = $may.Refused[$box] }
    $script:EwsDeleteBeside = $may.Quarantine
    $script:EwsNeverErase = $never
    $script:EwsMayErase = $new
    $new.Count
}

function Register-EwsEraseNow {
    <#
    .SYNOPSIS
        Directly before the entry in the journal: the client looks itself where these messages are now, and
        allows to erase those that are as they have to be. Returns by number Code and Text of all others.
    .DESCRIPTION
        A message has to lie in the folder Deletions of Recoverable Items of its own mailbox or archive,
        with the SearchKey and the MessageId of its proven copy and unchanged since its content was
        compared. One that the search had found and left out of the plan is never allowed.
    .PARAMETER Item
        no, itemId and changeKey.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][array]$Item)
    $script:EwsMayEraseNow.Clear()
    $box = $Mailbox.ToLowerInvariant()
    $wrong = @{}
    $say = { param($No, $Code, $Text) $wrong[[int]$No] = [PSCustomObject]@{ Code = $Code; Text = $Text } }
    $go = @(foreach ($i in $Item) {
        $row = $script:EwsMayErase[[int]$i.no]
        if (-not $row -or $row.Mailbox -cne $box) { & $say $i.no 'NotAllowed' "it is not a message of $Mailbox whose erasing was confirmed, or it was sent already"; continue }
        if ($script:EwsNeverErase.Contains("$($i.itemId)")) { & $say $i.no 'NotAllowed' 'it was there before the plan was made and is not in it'; continue }
        $i
    })
    if (-not $go) { return $wrong }
    $bins = @{}
    foreach ($archive in @($go | ForEach-Object { $script:EwsMayErase[[int]$_.no].Archive } | Select-Object -Unique)) { $bins[$archive] = Read-EwsTree -Connection $Connection -Mailbox $Mailbox -Root $(if ($archive) { 'archiverecoverableitemsroot' } else { 'recoverableitemsroot' }) }
    $now = Read-PlannedItem -Run @{ Connection = $Connection } -Mailbox $Mailbox -Item $go
    foreach ($i in $go) {
        $no = [int]$i.no
        $row = $script:EwsMayErase[$no]
        $n = $now[$no]
        if ($n.Code -ceq 'ErrorItemNotFound') { & $say $no 'Touched' 'it went from Recoverable Items while it was looked at'; continue }
        if ($n.Code -cne 'NoError') { & $say $no $n.Code "it could not be read again: $($n.Code): $($n.Text)"; continue }
        if (-not $n.FolderId -or "$($bins[$row.Archive][$n.FolderId])" -notmatch $script:UserBin) { & $say $no 'NotAllowed' 'it does not lie in Recoverable Items of its mailbox'; continue }
        if (-not $n.SearchKey -or $n.SearchKey -cne $row.SearchKey -or $n.MessageId -cne $row.MessageId) { & $say $no 'NotAllowed' 'it is another message than the one that was deleted'; continue }
        if (-not $n.ChangeKey -or $n.ChangeKey -cne "$($i.changeKey)") { & $say $no 'Touched' 'it was changed while it was looked at'; continue }
        $script:EwsMayEraseNow["$($i.itemId)"] = @{ No = $no; Mailbox = $box }
    }
    $wrong
}

function Assert-EwsErase {
    <#
    .SYNOPSIS
        Refuse every erasing but the one this program has: messages that Register-EwsEraseNow has just seen
        in Recoverable Items of their own mailbox. Whoever calls, and whatever he says.
    .DESCRIPTION
        A message that passes is struck off, with its number: whatever comes of the request, it is not
        sent again before the operator has confirmed anew.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document, [Parameter(Mandatory)][System.Xml.XmlNode]$Operation, [string]$Mailbox)
    $no = { param($Why) throw (New-EwsFailure -Kind NotAllowed -Text "Nothing was erased, the HardDelete was not sent: $Why") }
    $form = @($Operation.Attributes | Where-Object { $_.Prefix -cne 'xmlns' })
    foreach ($a in $form) { if (@($script:EwsEraseForm.Keys) -cnotcontains $a.Name -or $script:EwsEraseForm[$a.Name] -cne $a.Value) { & $no "$($a.Name) $($a.Value) is not what this program does" } }
    if ($form.Count -ne $script:EwsEraseForm.Count) { & $no "it has to say $($script:EwsEraseForm.Keys -join ', ')" }
    $set = "$((Get-AppSettings).QuarantineMailbox)".Trim()
    if ($script:SettingsUnread) { & $no "the settings cannot be read, so the quarantine mailbox is not known: $script:SettingsUnread" }
    $who = @(Get-EwsNode $Document '/s:Envelope/s:Header//t:ConnectingSID/*')
    if ($who.Count -ne 1 -or $who[0].LocalName -cne 'SmtpAddress' -or -not $Mailbox -or $who[0].InnerText -ne $Mailbox) { & $no 'it does not name one mailbox' }
    if (-not $set -or $Mailbox -eq $set) { & $no 'nothing is ever erased from the quarantine mailbox, and one has to be set' }
    if ($set -ne $script:EwsDeleteBeside) { & $no "the plan was checked with another quarantine than $set" }
    $box = $Mailbox.ToLowerInvariant()
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $lists = 0
    foreach ($n in Get-EwsNode $Operation './/*') {
        if ($n.LocalName -ceq 'ItemIds' -and [object]::ReferenceEquals($n.ParentNode, $Operation)) { $lists++; continue }
        $id = $n.GetAttribute('Id')
        if ($n.LocalName -cne 'ItemId' -or $n.Attributes.Count -ne 1 -or -not $id -or $n.HasChildNodes) { & $no "$($n.LocalName) is not one message by its ItemId" }
        if (-not $ids.Add($id)) { & $no 'it names a message twice' }
        $may = $script:EwsMayEraseNow[$id]
        if (-not $may) { & $no 'it names a message that was not checked, or was sent already' }
        if ($may.Mailbox -cne $box) { & $no "it names a message of another mailbox than $Mailbox" }
    }
    if ($lists -ne 1 -or $ids.Count -lt 1 -or $ids.Count -gt $script:EwsMostDeletes) { & $no "it names $($ids.Count) messages, and one request has 1 to $script:EwsMostDeletes" }
    foreach ($id in $ids) { $script:EwsMayErase.Remove($script:EwsMayEraseNow[$id].No); $script:EwsMayEraseNow.Remove($id) }
}

function Add-EwsOwnFolder {
    # Remember the folders of an answer for Assert-EwsWrite. They are those of the quarantine only
    # when the question began at the top of it, or in a folder that is known already
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Operation, [Parameter(Mandatory)][System.Xml.XmlDocument]$Answer, [Parameter(Mandatory)][string]$Mailbox)
    $key = $Mailbox.ToLowerInvariant()
    foreach ($n in Get-EwsNode $Operation './/t:FolderId | .//t:DistinguishedFolderId') {
        if ($n.LocalName -ceq 'FolderId') { if (-not $script:EwsOwnFolders.Contains("$key|$($n.GetAttribute('Id'))")) { return } }
        elseif ($n.HasChildNodes) { return }
    }
    foreach ($n in Get-EwsNode $Answer '//m:ResponseMessages//t:Folders/*/t:FolderId') { $null = $script:EwsOwnFolders.Add("$key|$($n.GetAttribute('Id'))") }
}

function ConvertFrom-EwsBody {
    # Bytes of an answer as an XmlDocument. No document type, nothing is fetched from outside
    [CmdletBinding()]
    param([byte[]]$Body)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = 'Prohibit'
    $settings.XmlResolver = $null
    # Exchange sends control characters of a subject as they are, for example &#x1;
    $settings.CheckCharacters = $false
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.PreserveWhitespace = $true
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.MemoryStream (, $Body)), $settings)
    try { $doc.Load($reader) } finally { $reader.Dispose() }
    Write-Output -InputObject $doc -NoEnumerate
}

function Read-EwsAnswer {
    <#
    .SYNOPSIS
        The answer to an operation as an XmlDocument. Throws for a fault, for anything that
        is no answer to it, and when the server is busy.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Answer, [Parameter(Mandatory)][string]$Operation, [Parameter(Mandatory)][string]$Server)

    if ($Answer.Status -in 401, 403) { throw (New-EwsFailure -Kind Refused -Code "HTTP $($Answer.Status)" -Text "$Server does not let this account in (HTTP $($Answer.Status))") }
    if ($Answer.Status -ge 300 -and $Answer.Status -lt 400) { throw (New-EwsFailure -Kind NotEws -Code "HTTP $($Answer.Status)" -Text "$Server sends on to another address (HTTP $($Answer.Status)); that is not followed") }
    $doc = $null
    try { $doc = ConvertFrom-EwsBody -Body $Answer.Body }
    catch {
        if ($Answer.Status -eq 503) { throw (New-EwsFailure -Kind Busy -Code 'HTTP 503' -Text "$Server is not available now (HTTP 503)") }
        if ($Answer.Status -ne 200) { throw (New-EwsFailure -Kind $(if ($Answer.Status -eq 404) { 'NotEws' } else { 'Failed' }) -Code "HTTP $($Answer.Status)" -Text "$Server answered with HTTP $($Answer.Status) and no reason") }
        if ($Answer.Type -match 'xml') { throw (New-EwsFailure -Kind Cut -Text "The answer of $Server is damaged or not complete") }
        throw (New-EwsFailure -Kind NotEws -Text "$Server answered, but not as Exchange does")
    }
    $fault = @(Get-EwsNode $doc '/s:Envelope/s:Body/s:Fault')
    if ($fault.Count -gt 0) {
        $code = Get-EwsText $fault[0] ".//*[local-name()='ResponseCode']"
        $text = Get-EwsText $fault[0] './faultstring'
        throw (New-EwsFailure -Kind (Get-EwsCodeKind $code) -Code $code -Text $(if ($code -or $text) { @($code, $text | Where-Object { $_ }) -join ': ' } else { "$Server reported an error without a reason" }) -WaitMs (Get-EwsBackOff $fault[0]))
    }
    if (@(Get-EwsNode $doc "/s:Envelope/s:Body/m:${Operation}Response/m:ResponseMessages").Count -ne 1) { throw (New-EwsFailure -Kind NotEws -Text "$Server answered, but not to what was asked (HTTP $($Answer.Status))") }
    # Part of a deletion or of a move may be done although another part was too much for the server: the caller reads each answer
    if (($script:EwsDeletes + $script:EwsMoves) -ccontains $Operation) { Write-Output -InputObject $doc -NoEnumerate; return }
    foreach ($node in Get-EwsNode $doc '//m:ResponseMessages/*') {
        $code = Get-EwsText $node './m:ResponseCode'
        if ((Get-EwsCodeKind $code) -eq 'Busy') { throw (New-EwsFailure -Kind Busy -Code $code -Text "${code}: $(Get-EwsText $node './m:MessageText')" -WaitMs (Get-EwsBackOff $node)) }
    }
    Write-Output -InputObject $doc -NoEnumerate
}

function Get-EwsBackOff {
    # Milliseconds the server asks to wait, -1 when it does not say
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlNode]$Node)
    $ms = 0
    if ([int]::TryParse((Get-EwsText $Node ".//t:Value[@Name='BackOffMilliseconds']"), [ref]$ms) -and $ms -ge 0) { $ms } else { -1 }
}

function Invoke-EwsRequest {
    <#
    .SYNOPSIS
        Send a request of New-EwsRequest and return the answer as an XmlDocument. The only
        way to a server. While that is busy the request waits as long as it asks for, and is
        sent again, a limited number of times: reading may be repeated. What adds, deletes or moves
        something is sent once, whatever comes back.
    .PARAMETER About
        Filled with what else is known of the answer: Certificate, Ms.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Request, [string]$Mailbox, [hashtable]$About = @{})

    Assert-EwsRequest -Document $Request.Document -Mailbox $Mailbox
    $operation = $Request.Operation.LocalName
    $once = ($script:EwsWrites + $script:EwsDeletes + $script:EwsMoves) -ccontains $operation
    $memory = New-Object System.IO.MemoryStream
    $writer = [System.Xml.XmlWriter]::Create($memory, (New-Object System.Xml.XmlWriterSettings -Property @{ Encoding = (New-Object System.Text.UTF8Encoding $false) }))
    try { $Request.Document.Save($writer) } finally { $writer.Dispose() }
    $server = $Connection.Uri.Authority
    $bytes = $memory.ToArray()
    $memory = $null
    for ($try = 0; ; $try++) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $answer = Send-EwsBytes -Connection $Connection -Bytes $bytes -Mailbox $Mailbox
            $About.Certificate = $answer.Certificate
            $About.Ms = $watch.ElapsedMilliseconds
            $doc = Read-EwsAnswer -Answer $answer -Operation $operation -Server $server
            if ($Mailbox -and $Mailbox -eq "$($Connection.Quarantine)" -and $operation -clike '*Folder') { Add-EwsOwnFolder -Operation $Request.Operation -Answer $doc -Mailbox $Mailbox }
            Write-Output -InputObject $doc -NoEnumerate
            return
        }
        catch {
            $e = $_.Exception
            if ($e.Data['EwsKind'] -ne 'Busy' -or $once) { throw }
            $wait = [int]$e.Data['EwsWaitMs']
            if ($wait -lt 0) { $wait = 10000 * ($try + 1) }
            if ($wait -gt 1000 * $Connection.BusyMaxSec) { throw (New-EwsFailure -Kind Busy -Code $e.Data['EwsCode'] -Text "$server is busy and asks to wait $([int]($wait / 1000)) s, too long") }
            if ($try -ge $Connection.BusyRetries) { throw (New-EwsFailure -Kind Busy -Code $e.Data['EwsCode'] -Text "$server is busy, given up after $($try + 1) tries: $($e.Message)") }
        }
        Wait-EwsPause -Ms $wait
    }
}

# --- The address -------------------------------------------------------------

function Test-EwsAddress {
    <#
    .SYNOPSIS
        Ask the address for one folder. Returns Address, Ok, Kind, Code, Text, Ms, ByPin,
        Thumbprint and Sha256 of the certificate. Never throws for what a server does.
    .DESCRIPTION
        Without -Mailbox any answer of Exchange proves the address, also that this account has
        no mailbox. With it the folder must really be read, with impersonation.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Address, [string[]]$Trusted = @(), [string]$Mailbox, [int]$TimeoutSec = 30)
    $r = [PSCustomObject]@{ Address = $Address.Trim(); Ok = $false; Kind = ''; Code = ''; Text = ''; Ms = 0; ByPin = $false; Thumbprint = ''; Sha256 = '' }
    $about = @{}
    try {
        $connection = New-EwsConnection -Address $Address -Trusted $Trusted -TimeoutSec $TimeoutSec -BusyRetries 1 -BusyMaxSec 60
        $request = New-EwsRequest -Name 'GetFolder' -Mailbox $Mailbox
        $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderShape') 't:BaseShape' -Text 'IdOnly'
        $null = Add-EwsNode (Add-EwsNode $request.Operation 'm:FolderIds') 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' }
        $doc = Invoke-EwsRequest -Connection $connection -Request $request -Mailbox $Mailbox -About $about
        $code = Get-EwsText $doc '//m:ResponseMessages/*/m:ResponseCode'
        if ($code -cne 'NoError') { throw (New-EwsFailure -Kind (Get-EwsCodeKind $code) -Code $code -Text "${code}: $(Get-EwsText $doc '//m:ResponseMessages/*/m:MessageText')") }
        $r.Ok = $true
    } catch {
        $f = Get-EwsFailure $_
        # An error code of Exchange itself: it was reached and it knows the account
        if (-not $Mailbox -and $f.Code -match '^Error' -and $f.Kind -in 'NoMailbox', 'Refused') { $r.Ok = $true }
        else {
            $r.Kind = $f.Kind; $r.Code = $f.Code; $r.Text = $f.Text
            $r.Thumbprint = "$($_.Exception.Data['Thumbprint'])"; $r.Sha256 = "$($_.Exception.Data['Sha256'])"
        }
    }
    if ($about.Certificate) { $r.ByPin = $about.Certificate.ByPin; $r.Thumbprint = $about.Certificate.Thumbprint; $r.Sha256 = $about.Certificate.Sha256; $r.Ms = [int]$about.Ms }
    $r
}

function Get-AutodiscoverHost {
    # Names under which the organization publishes Exchange to its own computers: Outlook
    # finds them in the directory the same way. Those of the site of this computer first
    [CmdletBinding()]
    param()
    $root = New-Object System.DirectoryServices.DirectoryEntry 'LDAP://RootDSE'
    $where = New-Object System.DirectoryServices.DirectoryEntry "LDAP://$($root.Properties['configurationNamingContext'][0])"
    $search = New-Object System.DirectoryServices.DirectorySearcher $where, '(&(objectClass=serviceConnectionPoint)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596))', ([string[]]@('serviceBindingInformation', 'keywords'))
    $search.ClientTimeout = [timespan]::FromSeconds(15)
    $site = try { [System.DirectoryServices.ActiveDirectory.ActiveDirectorySite]::GetComputerSite().Name } catch { '' }
    $near = @(); $far = @()
    $all = $search.FindAll()
    try {
        foreach ($one in $all) {
            foreach ($text in $one.Properties['servicebindinginformation']) {
                $uri = $null
                if (-not [uri]::TryCreate("$text", 'Absolute', [ref]$uri) -or $uri.Scheme -ne 'https') { continue }
                if ($site -and @($one.Properties['keywords']) -contains "Site=$site") { $near += $uri.Authority } else { $far += $uri.Authority }
            }
        }
    } finally { $all.Dispose(); $search.Dispose() }
    $near + $far | Select-Object -Unique
}

function Find-EwsAddress {
    <#
    .SYNOPSIS
        The address of EWS: of the connected server, or else under the names the directory
        gives. Returns the first Test-EwsAddress that is Ok, otherwise the one of the
        connected server, with Tried: 'name: reason' of every address that was not usable.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Server, [string[]]$Trusted = @(), [int]$TimeoutSec = 30)
    $tried = @()
    # A certificate has the full name
    $full = try { [System.Net.Dns]::GetHostEntry($Server).HostName } catch { '' }
    $names = @($(if ("$full" -like "$Server.*") { $full } else { $Server }))
    $first = $null
    $asked = $false
    for ($i = 0; $i -lt $names.Count -and $i -lt 6; $i++) {
        $r = Test-EwsAddress -Address "https://$($names[$i])/EWS/Exchange.asmx" -Trusted $Trusted -TimeoutSec $TimeoutSec
        if (-not $first) { $first = $r }
        if ($r.Ok) { $first = $r; break }
        $tried += "$($names[$i]): $($r.Text)"
        if (-not $asked) {
            $asked = $true
            try { $names += @(Get-AutodiscoverHost | Where-Object { $_ -ne $names[0] }) } catch { $tried += "names in the directory not read: $(Get-PlainError $_)" }
        }
    }
    $first | Add-Member -NotePropertyName Tried -NotePropertyValue $tried -PassThru
}
