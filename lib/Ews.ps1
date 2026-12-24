#Requires -Version 5.1
<#
.SYNOPSIS
    The EWS client: one way to send a request, and it can only read.
.DESCRIPTION
    Every request goes through Invoke-EwsRequest, which refuses each operation that is not
    in $script:EwsOperations. Requests are built and answers are read with the XML classes;
    a document type or an external entity in an answer is an error.
    A certificate that Windows does not trust is refused. The operator can trust one exact
    certificate for one server; the check belongs to the single request, nothing is switched
    off for the process.
    What goes wrong is thrown with a kind (Get-EwsFailure), so that a mailbox that was not
    read can never look like one without the message.
    Waiting is done in short steps: a job that is stopped ends within a moment.
#>

# What the client may ask a server for. All of it only reads; a test holds this list
$script:EwsOperations = @('GetFolder', 'FindFolder', 'FindItem', 'GetItem')
# All that GetItem may ask for: the header Message-ID. FindItem cuts it after 255 characters
$script:EwsHeaderField = 'message:InternetMessageId'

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
        Certificate, NotEws, Partial or Failed.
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

function Send-EwsBytes {
    <#
    .SYNOPSIS
        One POST with the logon of the operator. Returns Status, Type, Body and Certificate
        of whatever the server answered; throws when there is no whole answer.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][byte[]]$Bytes, [string]$Mailbox)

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
        # An open connection is not checked again: one that a pin has let in serves only that pin
        $request.ConnectionGroupName = "ExchangeReSearch $($Connection.Pin)"
        $request.ServicePoint.ConnectionLimit = 16
        $request.ServicePoint.Expect100Continue = $false
        # Exchange finds the server of the mailbox by it
        if ($Mailbox) { $request.Headers.Add('X-AnchorMailbox', $Mailbox) }
        $request.ContentLength = $Bytes.Length
        $out = Wait-EwsTask -Task $request.GetRequestStreamAsync() -Until $until -Late $late
        try { Wait-EwsTask -Task $out.WriteAsync($Bytes, 0, $Bytes.Length) -Until $until -Late $late } finally { $out.Dispose() }
        try { $response = Wait-EwsTask -Task $request.GetResponseAsync() -Until $until -Late $late }
        catch [System.Net.WebException] {
            # A status of 400 and more: SOAP faults come this way
            if (-not $_.Exception.Response) { throw }
            $response = $_.Exception.Response
        }
        $body = New-Object System.IO.MemoryStream
        $stream = $response.GetResponseStream()
        $buffer = New-Object byte[] 65536
        while (($n = Wait-EwsTask -Task $stream.ReadAsync($buffer, 0, $buffer.Length) -Until $until -Late $late) -gt 0) { $body.Write($buffer, 0, $n) }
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

function Assert-EwsReadOnly {
    # The last look at a request before it is sent: one operation, and one that only reads
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Xml.XmlDocument]$Document)
    $found = @(Get-EwsNode $Document '/s:Envelope/s:Body/*')
    $names = @($found | ForEach-Object { $_.LocalName })
    if ($found.Count -ne 1 -or $found[0].NamespaceURI -cne $script:EwsNamespaces.m -or $script:EwsOperations -cnotcontains $names[0]) {
        throw (New-EwsFailure -Kind Failed -Text "This program only reads, the request was not sent: $($names -join ', ')")
    }
    if ($names[0] -cne 'GetItem') { return }
    foreach ($n in Get-EwsNode $found[0] './/*') {
        $ok = switch -CaseSensitive ($n.LocalName) {
            { $_ -cin 'ItemShape', 'AdditionalProperties', 'ItemIds', 'ItemId' } { $true }
            'BaseShape' { $n.InnerText -ceq 'IdOnly' }
            'FieldURI' { $n.GetAttribute('FieldURI') -ceq $script:EwsHeaderField }
            default { $false }
        }
        if (-not $ok) { throw (New-EwsFailure -Kind Failed -Text "Of a message this program reads only the header Message-ID this way, the request was not sent: $($n.LocalName) $($n.GetAttribute('FieldURI'))") }
    }
}

function ConvertFrom-EwsBody {
    # Bytes of an answer as an XmlDocument. No document type, nothing is fetched from outside
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Body)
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
        sent again, a limited number of times: reading may be repeated.
    .PARAMETER About
        Filled with what else is known of the answer: Certificate, Ms.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Connection, [Parameter(Mandatory)][hashtable]$Request, [string]$Mailbox, [hashtable]$About = @{})

    Assert-EwsReadOnly -Document $Request.Document
    $memory = New-Object System.IO.MemoryStream
    $writer = [System.Xml.XmlWriter]::Create($memory, (New-Object System.Xml.XmlWriterSettings -Property @{ Encoding = (New-Object System.Text.UTF8Encoding $false) }))
    try { $Request.Document.Save($writer) } finally { $writer.Dispose() }
    $server = $Connection.Uri.Authority
    for ($try = 0; ; $try++) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $answer = Send-EwsBytes -Connection $Connection -Bytes $memory.ToArray() -Mailbox $Mailbox
            $About.Certificate = $answer.Certificate
            $About.Ms = $watch.ElapsedMilliseconds
            $doc = Read-EwsAnswer -Answer $answer -Operation $Request.Operation.LocalName -Server $server
            Write-Output -InputObject $doc -NoEnumerate
            return
        }
        catch {
            $e = $_.Exception
            if ($e.Data['EwsKind'] -ne 'Busy') { throw }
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
