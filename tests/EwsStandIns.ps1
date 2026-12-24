# Stand-ins for Exchange: a TLS server on this computer that does what a test tells it, and a
# mailbox that answers FindFolder and FindItem. Dot-source it in BeforeAll after lib/.

if (-not ('EwsStandInServer' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
using System.Security.Authentication;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
public class EwsStandInReply {
    public int Status = 200;
    public string Type = "text/xml; charset=utf-8";
    public string Body = "";
    // "" a whole answer, "hang" none, "cut" half of it, "drop" the connection ends at once
    public string Mode = "";
    public string Header = "";
}
public class EwsStandInServer {
    private readonly TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
    private readonly X509Certificate2 certificate;
    public ConcurrentQueue<EwsStandInReply> Replies = new ConcurrentQueue<EwsStandInReply>();
    public ConcurrentQueue<string> Requests = new ConcurrentQueue<string>();
    // Silent requests that the client has given up
    public int Left;
    public ConcurrentQueue<string> Heads = new ConcurrentQueue<string>();
    public int Port { get { return ((IPEndPoint)listener.LocalEndpoint).Port; } }
    public EwsStandInServer(X509Certificate2 certificate) {
        this.certificate = certificate;
        listener.Start();
        Thread t = new Thread(Accept); t.IsBackground = true; t.Start();
    }
    public void Stop() { listener.Stop(); }
    private void Accept() {
        while (true) {
            TcpClient c;
            try { c = listener.AcceptTcpClient(); } catch { return; }
            Thread t = new Thread(delegate() { try { Serve(c); } catch { } finally { c.Close(); } }); t.IsBackground = true; t.Start();
        }
    }
    private void Serve(TcpClient c) {
        SslStream s = new SslStream(c.GetStream());
        s.AuthenticateAsServer(certificate, false, SslProtocols.Tls12, false);
        while (true) {
            List<byte> head = new List<byte>();
            while (true) {
                int b = s.ReadByte();
                if (b < 0) { return; }
                head.Add((byte)b);
                int n = head.Count;
                if (n > 3 && head[n - 1] == 10 && head[n - 2] == 13 && head[n - 3] == 10) { break; }
            }
            string text = Encoding.ASCII.GetString(head.ToArray());
            int length = 0;
            foreach (string line in text.Split('\n')) { if (line.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase)) { length = int.Parse(line.Substring(15).Trim()); } }
            byte[] body = new byte[length];
            for (int got = 0; got < length;) { int n = s.Read(body, got, length - got); if (n <= 0) { return; } got += n; }
            Heads.Enqueue(text);
            Requests.Enqueue(Encoding.UTF8.GetString(body));
            EwsStandInReply r;
            if (!Replies.TryDequeue(out r)) { r = new EwsStandInReply(); r.Status = 500; r.Type = "text/plain"; r.Body = "no reply left"; }
            if (r.Mode == "hang") {
                // Until the other side has gone, whichever way
                try { s.ReadByte(); } catch { }
                Interlocked.Increment(ref Left); return;
            }
            if (r.Mode == "drop") { return; }
            byte[] answer = Encoding.UTF8.GetBytes(r.Body);
            byte[] first = Encoding.ASCII.GetBytes("HTTP/1.1 " + r.Status + " X\r\nContent-Type: " + r.Type + "\r\nContent-Length: " + answer.Length + "\r\n" + r.Header + "\r\n");
            s.Write(first, 0, first.Length);
            s.Write(answer, 0, r.Mode == "cut" ? answer.Length / 2 : answer.Length);
            s.Flush();
            if (r.Mode == "cut") { return; }
        }
    }
}
'@
}

$script:NewCertificate = {
    param([string]$Name = 'localhost', [int]$Days = 5)
    $rsa = [System.Security.Cryptography.RSA]::Create(2048)
    $ask = New-Object System.Security.Cryptography.X509Certificates.CertificateRequest "CN=$Name", $rsa, ([System.Security.Cryptography.HashAlgorithmName]::SHA256), ([System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $names = New-Object System.Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder
    $names.AddDnsName($Name)
    $ask.CertificateExtensions.Add($names.Build())
    $made = $ask.CreateSelfSigned([DateTimeOffset]::UtcNow.AddDays(-9), [DateTimeOffset]::UtcNow.AddDays($Days))
    # A key that lives only in memory does not work for a server on Windows
    [System.Security.Cryptography.X509Certificates.X509Certificate2]::new([byte[]]$made.Export('Pfx', 'x'), 'x', [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
}
$script:Sha256 = { param($Certificate) $h = [System.Security.Cryptography.SHA256]::Create(); [BitConverter]::ToString($h.ComputeHash($Certificate.RawData)).Replace('-', '') }
$script:Reply = { param([hashtable]$With = @{}) New-Object EwsStandInReply -Property $With }

# Texts of an Exchange server
$script:Envelope = { param([string]$Body) "<?xml version=`"1.0`" encoding=`"utf-8`"?><s:Envelope xmlns:s=`"http://schemas.xmlsoap.org/soap/envelope/`" xmlns:m=`"http://schemas.microsoft.com/exchange/services/2006/messages`" xmlns:t=`"http://schemas.microsoft.com/exchange/services/2006/types`"><s:Body>$Body</s:Body></s:Envelope>" }
$script:Fault = {
    param([string]$Code, [int]$WaitMs = -1)
    $more = if ($WaitMs -ge 0) { "<t:MessageXml><t:Value Name=`"BackOffMilliseconds`">$WaitMs</t:Value></t:MessageXml>" } else { '' }
    & $script:Envelope "<s:Fault><faultcode>s:Client</faultcode><faultstring>text of $Code</faultstring><detail><e:ResponseCode xmlns:e=`"http://schemas.microsoft.com/exchange/services/2006/errors`">$Code</e:ResponseCode>$more</detail></s:Fault>"
}
$script:FolderOk = & $script:Envelope '<m:GetFolderResponse><m:ResponseMessages><m:GetFolderResponseMessage ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode></m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse>'

# A mailbox. Folders: id -> Root, Name, Above. Items: Id, Folder, Mid, Key, Class, Subject.
# Fail: "Operation root-or-folder" -> response code, or a scriptblock that is run before the answer
$script:NewBox = {
    param([switch]$Archive)
    $script:Box = @{
        # Ids that differ only in case are two folders
        Folders = New-Object System.Collections.Specialized.OrderedDictionary
        Items = @(); Fail = @{}; Asked = @(); Mailbox = @(); Limit = 1000; Tamper = $null
    }
    $script:Box.Folders['F1'] = @{ Root = 'msgfolderroot'; Name = 'Inbox'; Above = 'ROOT' }
    $script:Box.Folders['F2'] = @{ Root = 'msgfolderroot'; Name = '2026'; Above = 'F1' }
    $script:Box.Folders['f2'] = @{ Root = 'msgfolderroot'; Name = 'Calendar'; Above = 'ROOT' }
    $script:Box.Folders['R1'] = @{ Root = 'recoverableitemsroot'; Name = 'Deletions'; Above = 'RROOT' }
    if ($Archive) { $script:Box.Folders['A1'] =@{ Root = 'archivemsgfolderroot'; Name = 'Old'; Above = 'AROOT' } }
}
$script:NewItem = { param([string]$Id, [string]$Folder, [string]$Mid = '<a@x.test>', [string]$Key = '', [string]$Class = 'IPM.Note', [string]$Subject = 'S') @{ Id = $Id; Folder = $Folder; Mid = $Mid; Key = $Key; Class = $Class; Subject = $Subject } }
$script:AnswerBox = {
    param([byte[]]$Bytes)
    $ask = [xml][System.Text.Encoding]::UTF8.GetString($Bytes)
    $op = @(Get-EwsNode $ask '/s:Envelope/s:Body/*')[0]
    if ($op.LocalName -eq 'GetItem') {
        # Whole headers: Head of an item, or its Mid
        $script:Box.Asked += "GetItem $(@(Get-EwsNode $op 'm:ItemIds/*').Count)"
        $script:Box.Mailbox += Get-EwsText $ask '//t:SmtpAddress'
        $answers = foreach ($p in Get-EwsNode $op 'm:ItemIds/*') {
            $i = @($script:Box.Items | Where-Object { $_.Id -ceq $p.Id })[0]
            if (-not $i -or $i.Head -eq 'gone') { '<m:GetItemResponseMessage ResponseClass="Error"><m:MessageText>text</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode><m:Items/></m:GetItemResponseMessage>'; continue }
            "<m:GetItemResponseMessage ResponseClass=`"Success`"><m:ResponseCode>NoError</m:ResponseCode><m:Items><t:Message><t:ItemId Id=`"$($i.Id)`"/><t:InternetMessageId>$([System.Security.SecurityElement]::Escape($(if ($i.Head) { $i.Head } else { $i.Mid })))</t:InternetMessageId></t:Message></m:Items></m:GetItemResponseMessage>"
        }
        $text = & $script:Envelope "<m:GetItemResponse><m:ResponseMessages>$($answers -join '')</m:ResponseMessages></m:GetItemResponse>"
        if ($script:Box.Tamper) { $text = & $script:Box.Tamper $text }
        return [PSCustomObject]@{ Status = 200; Type = 'text/xml'; Body = [System.Text.Encoding]::UTF8.GetBytes($text); Certificate = $null }
    }
    $view = @(Get-EwsNode $op 'm:IndexedPageFolderView | m:IndexedPageItemView')[0]
    $offset = [int]$view.Offset
    $size = [math]::Min([int]$view.MaxEntriesReturned, $script:Box.Limit)
    $script:Box.Mailbox += Get-EwsText $ask '//t:SmtpAddress'
    $x = { param($s) [System.Security.SecurityElement]::Escape($s) }
    $answers = foreach ($p in Get-EwsNode $op 'm:ParentFolderIds/*') {
        $script:Box.Asked += "$($op.LocalName) $($p.Id) $offset"
        $fail = $script:Box.Fail["$($op.LocalName) $($p.Id)"]
        if ($fail -is [scriptblock]) { $fail = & $fail $offset }
        if ($fail) { "<m:$($op.LocalName)ResponseMessage ResponseClass=`"Error`"><m:MessageText>text</m:MessageText><m:ResponseCode>$fail</m:ResponseCode></m:$($op.LocalName)ResponseMessage>"; continue }
        $all = if ($op.LocalName -eq 'FindFolder') {
            foreach ($id in $script:Box.Folders.Keys) { $f = $script:Box.Folders[$id]; if ($f.Root -ceq $p.Id) { "<t:Folder><t:FolderId Id=`"$id`"/><t:ParentFolderId Id=`"$($f.Above)`"/><t:DisplayName>$(& $x $f.Name)</t:DisplayName></t:Folder>" } }
        } else {
            $mid = @(Get-EwsNode $op ".//t:Contains[t:FieldURI/@FieldURI='message:InternetMessageId']/t:Constant" | ForEach-Object { $_.Value })
            $keys = @(Get-EwsNode $op ".//t:IsEqualTo[t:ExtendedFieldURI/@PropertyId='35']//t:Constant" | ForEach-Object { $_.Value })
            foreach ($i in $script:Box.Items) {
                if ($i.Folder -cne $p.Id -or ($mid -and $i.Mid.IndexOf($mid[0], [StringComparison]::OrdinalIgnoreCase) -lt 0) -or ($keys -and $i.Key -cnotin $keys)) { continue }
                $kind = if ($i.Class -like 'IPM.Appointment*') { 'CalendarItem' } else { 'Message' }
                $key = if ($i.Key) { "<t:ExtendedProperty><t:ExtendedFieldURI PropertySetId=`"x`" PropertyId=`"35`"/><t:Value>$($i.Key)</t:Value></t:ExtendedProperty>" } else { '' }
                if ($i.Organizer -and @(Get-EwsNode $op "m:ItemShape//t:ExtendedFieldURI[@PropertyTag='0x5D02']").Count) { $key += "<t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x5d02`"/><t:Value>$($i.Organizer)</t:Value></t:ExtendedProperty>" }
                "<t:$kind><t:ItemId Id=`"$($i.Id)`"/><t:ParentFolderId Id=`"$($i.Folder)`"/><t:ItemClass>$($i.Class)</t:ItemClass><t:Subject>$(& $x $i.Subject)</t:Subject><t:DateTimeReceived>2026-12-24T01:02:03Z</t:DateTimeReceived><t:Size>2049</t:Size><t:HasAttachments>false</t:HasAttachments>$key<t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x300b`"/><t:Value>U0s=</t:Value></t:ExtendedProperty><t:From><t:Mailbox><t:Name>$(& $x '=N')</t:Name><t:EmailAddress>s@x.test</t:EmailAddress></t:Mailbox></t:From><t:InternetMessageId>$(& $x $i.Mid)</t:InternetMessageId></t:$kind>"
            }
        }
        $all = @($all)
        $page = @($all | Select-Object -Skip $offset -First $size)
        $next = $offset + $page.Count
        $list = if ($op.LocalName -eq 'FindFolder') { 'Folders' } else { 'Items' }
        $last = "$($next -ge $all.Count)".ToLowerInvariant()
        "<m:$($op.LocalName)ResponseMessage ResponseClass=`"Success`"><m:ResponseCode>NoError</m:ResponseCode><m:RootFolder IndexedPagingOffset=`"$next`" TotalItemsInView=`"$($all.Count)`" IncludesLastItemInRange=`"$last`"><t:$list>$($page -join '')</t:$list></m:RootFolder></m:$($op.LocalName)ResponseMessage>"
    }
    $text = & $script:Envelope "<m:$($op.LocalName)Response><m:ResponseMessages>$($answers -join '')</m:ResponseMessages></m:$($op.LocalName)Response>"
    if ($script:Box.Tamper) { $text = & $script:Box.Tamper $text }
    [PSCustomObject]@{ Status = 200; Type = 'text/xml'; Body = [System.Text.Encoding]::UTF8.GetBytes($text); Certificate = $null }
}
