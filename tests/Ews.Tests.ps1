# The EWS client against a TLS server on this computer: addresses, certificates, busy, silent
# and broken servers, and that nothing is written but into the quarantine

BeforeAll {
    $script:RepoRoot = Split-Path $PSScriptRoot -Parent
    foreach ($n in 'Remote', 'Csv', 'Settings', 'Ews', 'MailboxSearch', 'Incident', 'AsyncRunner', 'AppState', 'Requests') { . (Join-Path $script:RepoRoot "lib/$n.ps1") }
    $script:AppDataPath = Join-Path $TestDrive 'appdata'
    . (Join-Path $PSScriptRoot 'EwsStandIns.ps1')
    $script:Cert = & $script:NewCertificate
    $script:Pin = & $script:Sha256 $script:Cert
    $script:Servers = @()
    $script:Open = {
        param($Certificate = $script:Cert)
        $s = New-Object EwsStandInServer $Certificate
        $script:Servers += $s
        $script:Server = $s
        $script:Address = "https://localhost:$($s.Port)/EWS/Exchange.asmx"
        $script:Trust = @("localhost:$($s.Port)|$(& $script:Sha256 $Certificate)")
    }
    $script:Say = { param([hashtable[]]$Replies) foreach ($r in $Replies) { $script:Server.Replies.Enqueue((& $script:Reply $r)) } }
    $script:Test = { param([hashtable]$More = @{}) Test-EwsAddress -Address $script:Address -Trusted $script:Trust @More }
    $script:One = @([PSCustomObject]@{ Address = 'a@x.test'; HasArchive = $false })
    $script:Search = {
        param([hashtable]$More = @{})
        $c = New-EwsConnection -Address $script:Address -Trusted $script:Trust @More
        Search-EwsMailbox -Connection $c -Address 'a@x.test' -HasArchive $false -Condition (New-SearchCondition -MessageId '<a@x.test>')
    }
}

AfterAll { foreach ($s in $script:Servers) { $s.Stop() } }

Describe 'What may be sent' {
    It 'only these operations: each new one is a decision' {
        $script:EwsOperations | Should -Be @('GetFolder', 'FindFolder', 'FindItem', 'GetItem', 'ExportItems')
        $script:EwsWrites | Should -Be @('CreateFolder', 'UploadItems')
        $script:EwsDeletes | Should -Be @('DeleteItem')
        $script:EwsMoves | Should -Be @('MoveItem')
    }

    It '<Name> does not leave this computer, not for the quarantine either' -TestCases @('CopyItem', 'CreateItem', 'UpdateItem', 'SendItem', 'EmptyFolder', 'DeleteFolder', 'MoveFolder', 'UpdateFolder', 'MarkAllItemsAsRead', 'getitem', 'finditem', 'uploaditems' | ForEach-Object { @{ Name = $_ } }) {
        Mock Send-EwsBytes { throw 'sent' }
        Mock Get-AppSettings { @{ QuarantineMailbox = 'quar@x.test' } }
        $c = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'
        { Invoke-EwsRequest -Connection $c -Request (New-EwsRequest -Name $Name -Mailbox 'quar@x.test') -Mailbox 'quar@x.test' } | Should -Throw "This program does not do that, the request was not sent: $Name"
    }

    It 'GetItem may ask for what proves a copy and for nothing else: <Name>' -TestCases @(
        @{ Name = 'the header'; Say = 'sent'; Change = {} }
        @{ Name = 'class, folder and search key'; Say = 'sent'; Change = { param($op) $m = @(Get-EwsNode $op './/t:AdditionalProperties')[0]; $null = Add-EwsNode $m 't:FieldURI' @{ FieldURI = 'item:ItemClass' }; $null = Add-EwsNode $m 't:FieldURI' @{ FieldURI = 'item:ParentFolderId' }; $null = Add-EwsNode $m 't:ExtendedFieldURI' @{ PropertyTag = '0x300B'; PropertyType = 'Binary' } } }
        @{ Name = 'the content of one message'; Say = 'sent'; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op 'm:ItemShape')[0] 't:IncludeMimeContent' -Text 'true' } }
        @{ Name = 'the content of two messages'; Say = 'The content is read of one message at a time*'; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op 'm:ItemShape')[0] 't:IncludeMimeContent' -Text 'true'; $null = Add-EwsNode @(Get-EwsNode $op 'm:ItemIds')[0] 't:ItemId' @{ Id = 'i2' } } }
        @{ Name = 'a larger form'; Say = 'Of a message*BaseShape*'; Change = { param($op) @(Get-EwsNode $op './/t:BaseShape')[0].InnerText = 'AllProperties' } }
        @{ Name = 'the text'; Say = 'Of a message*item:Body'; Change = { param($op) @(Get-EwsNode $op './/t:FieldURI')[0].SetAttribute('FieldURI', 'item:Body') } }
        @{ Name = 'one field more'; Say = 'Of a message*item:Attachments'; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op './/t:AdditionalProperties')[0] 't:FieldURI' @{ FieldURI = 'item:Attachments' } } }
        @{ Name = 'a property by its number'; Say = 'Of a message*ExtendedFieldURI*'; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op './/t:AdditionalProperties')[0] 't:ExtendedFieldURI' @{ PropertyTag = '0x1000'; PropertyType = 'String' } } }
    ) {
        Mock Send-EwsBytes { throw 'sent' }
        $r = New-EwsRequest -Name 'GetItem'
        $shape = Add-EwsNode $r.Operation 'm:ItemShape'
        $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
        $null = Add-EwsNode (Add-EwsNode $shape 't:AdditionalProperties') 't:FieldURI' @{ FieldURI = 'message:InternetMessageId' }
        $null = Add-EwsNode (Add-EwsNode $r.Operation 'm:ItemIds') 't:ItemId' @{ Id = 'i1' }
        & $Change $r.Operation
        { Invoke-EwsRequest -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Request $r } | Should -Throw $Say
    }

    It 'a second operation behind an allowed one is refused as well' {
        Mock Send-EwsBytes { throw 'sent' }
        $r = New-EwsRequest -Name 'GetFolder'
        $null = Add-EwsNode $r.Operation.ParentNode 'm:DeleteItem'
        { Invoke-EwsRequest -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Request $r } | Should -Throw '*GetFolder, DeleteItem'
    }

    It 'a value cannot become a part of the request' {
        $evil = 'x"/><t:Constant Value="y&<!--'
        $r = New-EwsFindRequest -Name FindItem -Mailbox 'a@x.test</t:SmtpAddress>' -Parent 'F1' -Condition (New-SearchCondition -Subject $evil)
        $again = [xml]$r.Document.OuterXml
        @(Get-EwsNode $again '//t:Constant').Count | Should -Be 1
        (Get-EwsNode $again '//t:Constant').Value | Should -BeExactly $evil
        Get-EwsText $again '//t:SmtpAddress' | Should -BeExactly 'a@x.test</t:SmtpAddress>'
    }
}

Describe 'Nothing is written but into the quarantine' {
    BeforeEach {
        $script:Set = 'quar@x.test'
        $script:Unread = ''
        Mock Get-AppSettings { $script:SettingsUnread = $script:Unread; @{ QuarantineMailbox = $script:Set } }
        $script:EwsOwnFolders.Clear()
        $null = $script:EwsOwnFolders.Add('quar@x.test|Q1')
        $script:Sent = 0
        Mock Send-EwsBytes { $script:Sent++; throw 'sent' }
        $script:To = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'
        $script:Upload = {
            param([string]$Mailbox = 'quar@x.test', [string]$Folder = 'Q1', [string]$Action = 'CreateNew')
            $r = New-EwsRequest -Name 'UploadItems' -Mailbox $Mailbox
            $i = Add-EwsNode (Add-EwsNode $r.Operation 'm:Items') 't:Item' @{ CreateAction = $Action }
            if ($Folder) { $null = Add-EwsNode $i 't:ParentFolderId' @{ Id = $Folder } }
            $null = Add-EwsNode $i 't:Data' -Text 'AA=='
            $r
        }
        $script:Create = {
            param([string]$Mailbox = 'quar@x.test', [string]$Folder)
            $r = New-EwsRequest -Name 'CreateFolder' -Mailbox $Mailbox
            $p = Add-EwsNode $r.Operation 'm:ParentFolderId'
            if ($Folder) { $null = Add-EwsNode $p 't:FolderId' @{ Id = $Folder } } else { $null = Add-EwsNode $p 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' } }
            $null = Add-EwsNode (Add-EwsNode (Add-EwsNode $r.Operation 'm:Folders') 't:Folder') 't:DisplayName' -Text 'x'
            $r
        }
        $script:Answer = { param([string]$Text) [PSCustomObject]@{ Status = 200; Type = 'text/xml'; Body = [System.Text.Encoding]::UTF8.GetBytes((& $script:Envelope $Text)); Certificate = $null } }
    }
    AfterAll { $script:SettingsUnread = '' }

    It 'into the quarantine it is sent: <Name>' -TestCases @(@{ Name = 'a copy'; Do = { & $script:Upload } }, @{ Name = 'a folder at the top'; Do = { & $script:Create } }, @{ Name = 'a folder below'; Do = { & $script:Create -Folder 'Q1' } }) {
        { Invoke-EwsRequest -Connection $script:To -Request (& $Do) -Mailbox 'QUAR@x.test' } | Should -Throw 'sent'
        $script:Sent | Should -Be 1
    }

    It 'the client itself refuses, whoever asks: <Name>' -TestCases @(
        @{ Name = 'a copy into another mailbox'; Do = { & $script:Upload -Mailbox 'a@x.test' }; For = 'a@x.test'; Say = '*only the quarantine mailbox quar@x.test is written to, and this was for a@x.test' }
        @{ Name = 'a folder in another mailbox'; Do = { & $script:Create -Mailbox 'a@x.test' }; For = 'a@x.test'; Say = '*and this was for a@x.test' }
        @{ Name = 'the caller names the quarantine, the request another one'; Do = { & $script:Upload -Mailbox 'a@x.test' }; For = 'quar@x.test'; Say = '*and this was for a@x.test' }
        @{ Name = 'the request names the quarantine, the caller another one'; Do = { & $script:Upload }; For = 'a@x.test'; Say = '*only the quarantine*' }
        @{ Name = 'a request with two mailboxes'; Do = { $r = & $script:Upload; $sid = @(Get-EwsNode $r.Document '//t:ConnectingSID')[0]; $null = Add-EwsNode $sid 't:SmtpAddress' -Text 'a@x.test'; $r }; For = 'quar@x.test'; Say = '*only the quarantine*' }
        @{ Name = 'the mailbox of the operator'; Do = { & $script:Upload -Mailbox '' }; For = 'quar@x.test'; Say = '*for the mailbox of the operator' }
        @{ Name = 'a folder of an unknown mailbox'; Do = { & $script:Upload -Folder 'F1' }; For = 'quar@x.test'; Say = '*ParentFolderId is not one of a folder in the quarantine*' }
        @{ Name = 'an id that differs only in case'; Do = { & $script:Upload -Folder 'q1' }; For = 'quar@x.test'; Say = '*ParentFolderId is not one of*' }
        @{ Name = 'no folder at all'; Do = { & $script:Upload -Folder '' }; For = 'quar@x.test'; Say = '*does not say into which folder' }
        @{ Name = 'a folder below one of an unknown mailbox'; Do = { & $script:Create -Folder 'F1' }; For = 'quar@x.test'; Say = '*FolderId is not one of*' }
        @{ Name = 'the top of a mailbox that is named inside'; Do = { $r = & $script:Create; $null = Add-EwsNode (Add-EwsNode @(Get-EwsNode $r.Operation './/t:DistinguishedFolderId')[0] 't:Mailbox') 't:EmailAddress' -Text 'a@x.test'; $r }; For = 'quar@x.test'; Say = '*DistinguishedFolderId is not one of*' }
        @{ Name = 'the inbox'; Do = { $r = & $script:Create; @(Get-EwsNode $r.Operation './/t:DistinguishedFolderId')[0].SetAttribute('Id', 'inbox'); $r }; For = 'quar@x.test'; Say = '*DistinguishedFolderId is not one of*' }
        @{ Name = 'writing over a message'; Do = { & $script:Upload -Action 'Update' }; For = 'quar@x.test'; Say = '*Item is not one of*' }
        @{ Name = 'writing over a message by its id'; Do = { $r = & $script:Upload; $null = Add-EwsNode @(Get-EwsNode $r.Operation './/t:Item')[0] 't:ItemId' @{ Id = 'i1' }; $r }; For = 'quar@x.test'; Say = '*ItemId is not one of*' }
    ) {
        $why = $null
        try { $null = Invoke-EwsRequest -Connection $script:To -Request (& $Do) -Mailbox $For } catch { $why = $_ }
        "$why" | Should -BeLike $Say
        (Get-EwsFailure $why).Kind | Should -Be 'NotAllowed'
        $script:Sent | Should -Be 0
    }

    It 'without a quarantine in the settings nothing is written: <Name>' -TestCases @(@{ Name = 'none'; Set = ''; Unread = '' }, @{ Name = 'another one meanwhile'; Set = 'new@x.test'; Unread = '' }, @{ Name = 'settings that cannot be read'; Set = 'quar@x.test'; Unread = 'damaged' }) {
        $script:Set = $Set; $script:Unread = $Unread
        { Invoke-EwsRequest -Connection $script:To -Request (& $script:Upload) -Mailbox 'quar@x.test' } | Should -Throw 'Nothing was written*'
        $script:Sent | Should -Be 0
    }

    It 'what writes is sent once, also when the server is busy, and what reads again' {
        Mock Send-EwsBytes {
            $script:Sent++
            $name = if ([System.Text.Encoding]::UTF8.GetString($Bytes) -match 'UploadItems') { 'UploadItems' } else { 'ExportItems' }
            & $script:Answer "<m:${name}Response><m:ResponseMessages><m:${name}ResponseMessage ResponseClass=`"Error`"><m:MessageText>x</m:MessageText><m:ResponseCode>ErrorServerBusy</m:ResponseCode></m:${name}ResponseMessage></m:ResponseMessages></m:${name}Response>"
        }
        Mock Start-Sleep {}
        { Invoke-EwsRequest -Connection $script:To -Request (& $script:Upload) -Mailbox 'quar@x.test' } | Should -Throw '*ErrorServerBusy*'
        $script:Sent | Should -Be 1
        $script:Sent = 0
        $r = New-EwsRequest -Name 'ExportItems' -Mailbox 'a@x.test'
        $null = Add-EwsNode (Add-EwsNode $r.Operation 'm:ItemIds') 't:ItemId' @{ Id = 'i1' }
        { Invoke-EwsRequest -Connection $script:To -Request $r -Mailbox 'a@x.test' } | Should -Throw '*ErrorServerBusy*'
        $script:Sent | Should -BeGreaterThan 1
    }

    It 'one message was too much for a busy server, the other one was done: each answer of <Name> goes to the caller' -TestCases @(@{ Name = 'DeleteItem' }, @{ Name = 'MoveItem' }) {
        $body = & $script:Answer "<m:${Name}Response><m:ResponseMessages><m:${Name}ResponseMessage ResponseClass=`"Error`"><m:ResponseCode>ErrorServerBusy</m:ResponseCode></m:${Name}ResponseMessage><m:${Name}ResponseMessage ResponseClass=`"Success`"><m:ResponseCode>NoError</m:ResponseCode></m:${Name}ResponseMessage></m:ResponseMessages></m:${Name}Response>"
        $doc = Read-EwsAnswer -Answer $body -Operation $Name -Server 'here'
        @(Get-EwsNode $doc '//m:ResponseCode' | ForEach-Object { $_.InnerText }) -join ' ' | Should -Be 'ErrorServerBusy NoError'
    }

    It 'folders are known from answers for the quarantine only' {
        $script:EwsOwnFolders.Clear()
        Mock Send-EwsBytes {
            $script:Sent++
            & $script:Answer "<m:FindFolderResponse><m:ResponseMessages><m:FindFolderResponseMessage ResponseClass=`"Success`"><m:ResponseCode>NoError</m:ResponseCode><m:RootFolder><t:Folders><t:Folder><t:FolderId Id=`"N$($script:Sent)`"/></t:Folder></t:Folders></m:RootFolder></m:FindFolderResponseMessage></m:ResponseMessages></m:FindFolderResponse>"
        }
        $script:To.Quarantine = 'quar@x.test'
        $find = {
            param($Mailbox, $Id)
            $r = New-EwsRequest -Name 'FindFolder' -Mailbox $Mailbox
            $p = Add-EwsNode $r.Operation 'm:ParentFolderIds'
            if ($Id) { $null = Add-EwsNode $p 't:FolderId' @{ Id = $Id } } else { $null = Add-EwsNode $p 't:DistinguishedFolderId' @{ Id = 'msgfolderroot' } }
            $null = Invoke-EwsRequest -Connection $script:To -Request $r -Mailbox $Mailbox
        }
        & $find 'a@x.test'
        & $find 'quar@x.test' 'F1'
        $script:EwsOwnFolders.Count | Should -Be 0
        & $find 'quar@x.test'
        & $find 'quar@x.test' 'N3'
        @($script:EwsOwnFolders | Sort-Object) -join ' ' | Should -BeExactly 'quar@x.test|N3 quar@x.test|N4'
    }
}

Describe 'The certificate' {
    BeforeEach { & $script:Open }

    It 'one that Windows does not trust is refused with the reason, and nothing is sent' {
        $r = Test-EwsAddress -Address $script:Address
        "$($r.Ok) $($r.Kind)" | Should -Be 'False Certificate'
        $r.Text | Should -BeLike "The certificate of localhost:* is not trusted: this computer does not trust its issuer*Subject CN=localhost, thumbprint $($script:Cert.Thumbprint)"
        $r.Sha256 | Should -Be $script:Pin
        $script:Server.Requests.Count | Should -Be 0
    }

    It 'the one the operator trusts is let in, and said to be so' {
        & $script:Say @{ Body = $script:FolderOk }
        $r = & $script:Test
        "$($r.Ok) $($r.ByPin) $($r.Text)" | Should -Be 'True True '
    }

    # .NET checks the certificate for every request here, .NET Framework 4.8 too: it opens a new connection each time
    It 'the second test of the same server says it too' {
        & $script:Say @{ Body = $script:FolderOk }, @{ Body = $script:FolderOk }
        $null = & $script:Test
        $r = & $script:Test
        "$($r.Ok) $($r.ByPin) $($r.Thumbprint) $($r.Sha256)" | Should -Be "True True $($script:Cert.Thumbprint) $script:Pin"
    }

    It 'trust is for one certificate of one server: <Name>' -TestCases @(
        @{ Name = 'another certificate'; Entry = { "localhost:$($script:Server.Port)|$('0' * 64)" } }
        @{ Name = 'another server'; Entry = { "other.x.test|$script:Pin" } }
        @{ Name = 'another port'; Entry = { "localhost:1|$script:Pin" } }
    ) {
        (Test-EwsAddress -Address $script:Address -Trusted @(& $Entry)).Kind | Should -Be 'Certificate'
        $script:Server.Requests.Count | Should -Be 0
    }

    It 'the answer is one object, whatever is sent' {
        & $script:Say @{ Body = $script:FolderOk }
        $r = @(Send-EwsBytes -Connection (New-EwsConnection -Address $script:Address -Trusted $script:Trust) -Bytes ([byte[]](1, 2, 3)))
        "$($r.Count) $($r[0].Status) $($r[0].Body.GetType().Name) $($r[0].Body.Length)" | Should -Be "1 200 Byte[] $([System.Text.Encoding]::UTF8.GetByteCount($script:FolderOk))"
    }

    It 'a request is sent once, also when the server ends the connection after it' {
        & $script:Say @{ Body = $script:FolderOk }, @{ Mode = 'drop' }, @{ Body = $script:FolderOk }
        $c = New-EwsConnection -Address $script:Address -Trusted $script:Trust
        $null = Send-EwsBytes -Connection $c -Bytes ([byte[]](1))
        { Send-EwsBytes -Connection $c -Bytes ([byte[]](1)) } | Should -Throw
        $script:Server.Requests.Count | Should -Be 2
    }

    # Only .NET Framework tells how many there are
    It 'no connection stays open after its request' -Skip:($PSVersionTable.PSEdition -eq 'Core') {
        $c = New-EwsConnection -Address $script:Address -Trusted $script:Trust
        foreach ($i in 1..5) { & $script:Say @{ Body = $script:FolderOk }; $null = Send-EwsBytes -Connection $c -Bytes ([byte[]](1)) }
        [System.Net.ServicePointManager]::FindServicePoint([uri]$script:Address).CurrentConnections | Should -Be 0
    }

    It 'each request has a group of connections of its own' {
        $names = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($i in 1..50) { $null = $names.Add((New-EwsGroupName)) }
        $names.Count | Should -Be 50
        Mock New-EwsGroupName { 'x' }
        $c = New-EwsConnection -Address $script:Address -Trusted $script:Trust
        foreach ($i in 1..2) { & $script:Say @{ Body = $script:FolderOk }; $null = Send-EwsBytes -Connection $c -Bytes ([byte[]](1)) }
        Should -Invoke New-EwsGroupName -Times 2 -Exactly
    }

    # Guards the result. That each request has a connection of its own is enough for it
    It 'a connection that the trust has opened does not serve a request without it' {
        & $script:Say @{ Body = $script:FolderOk }, @{ Body = $script:FolderOk }
        (& $script:Test).Ok | Should -BeTrue
        (Test-EwsAddress -Address $script:Address).Kind | Should -Be 'Certificate'
        $script:Server.Requests.Count | Should -Be 1
    }

    It 'another name and an old date are told' {
        & $script:Open (& $script:NewCertificate 'mail.x.test' -2)
        $r = Test-EwsAddress -Address $script:Address
        $r.Kind | Should -Be 'Certificate'
        $r.Text | Should -Match 'issued for another name'
        $r.Text | Should -Match 'expired'
    }

    It 'the check of the process stays as it was' {
        & $script:Say @{ Body = $script:FolderOk }
        $null = & $script:Test
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback | Should -BeNullOrEmpty
    }

    It 'a wrong entry in the settings is not taken, a right one is' {
        Get-SettingError -Name TrustedCertificates -Value @('x') | Should -Not -BeNullOrEmpty
        Get-SettingError -Name TrustedCertificates -Value $script:Trust | Should -BeNullOrEmpty
    }
}

Describe 'What a server answers' {
    BeforeEach { & $script:Open }

    It '<Name>: <Kind>' -TestCases @(
        @{ Name = 'refused by the web server'; Reply = @{ Status = 401 }; Kind = 'Refused'; Text = '*does not let this account in (HTTP 401)' }
        @{ Name = 'another program'; Reply = @{ Type = 'text/html'; Body = '<html><p>hello' }; Kind = 'NotEws'; Text = '*not as Exchange does' }
        @{ Name = 'no such page'; Reply = @{ Status = 404; Type = 'text/html'; Body = '<p>' }; Kind = 'NotEws'; Text = '*HTTP 404*' }
        @{ Name = 'an XML of something else'; Reply = @{ Body = '<a/>' }; Kind = 'NotEws'; Text = '*not to what was asked*' }
        @{ Name = 'an XML that ends too early'; Reply = @{ Body = '<a><b>' }; Kind = 'Cut'; Text = '*damaged or not complete' }
        @{ Name = 'half of the answer'; Reply = @{ Body = ('x' * 5000); Mode = 'cut' }; Kind = 'Cut'; Text = 'The connection to * broke: *' }
        @{ Name = 'the end of the connection'; Reply = @{ Mode = 'drop' }; Kind = 'Cut'; Text = '*' }
    ) {
        & $script:Say $Reply
        $r = & $script:Test
        "$($r.Ok) $($r.Kind)" | Should -Be "False $Kind"
        $r.Text | Should -BeLike $Text
    }

    It 'another address is not followed: the logon stays here' {
        $first = $script:Server
        $to = "Location: https://localhost:$($first.Port)/other`r`n"
        & $script:Say @{ Status = 302; Header = $to }, @{ Body = $script:FolderOk }
        (& $script:Test).Text | Should -BeLike '*sends on to another address (HTTP 302)*'
        $first.Requests.Count | Should -Be 1
    }

    It 'a document type is refused, no entity is filled in or fetched' {
        $file = Join-Path $TestDrive 'secret.txt'
        [System.IO.File]::WriteAllText($file, 'SECRET')
        foreach ($d in "<!DOCTYPE a [<!ENTITY e SYSTEM `"$(([uri]$file).AbsoluteUri)`">]><a>&e;</a>", '<!DOCTYPE a [<!ENTITY e "SECRET">]><a>&e;</a>') {
            { ConvertFrom-EwsBody -Body ([System.Text.Encoding]::UTF8.GetBytes($d)) } | Should -Throw '*DTD*'
        }
        & $script:Say @{ Body = '<!DOCTYPE a [<!ENTITY e "SECRET">]>' + $script:FolderOk.Substring($script:FolderOk.IndexOf('<s:')) }
        "$((& $script:Test).Kind)" | Should -Be 'Cut'
    }

    It 'without a mailbox of its own the account has still reached Exchange; with impersonation the same code is a refusal' {
        & $script:Say @{ Status = 500; Body = (& $script:Fault 'ErrorNonExistentMailbox') }, @{ Status = 500; Body = (& $script:Fault 'ErrorImpersonateUserDenied') }
        (& $script:Test).Ok | Should -BeTrue
        $r = & $script:Test @{ Mailbox = 'q@x.test' }
        "$($r.Ok) $($r.Kind) $($r.Code)" | Should -Be 'False Refused ErrorImpersonateUserDenied'
        $script:Server.Heads.ToArray()[1] | Should -Match '(?m)^X-AnchorMailbox: q@x\.test'
        Get-EwsText ([xml]$script:Server.Requests.ToArray()[1]) '//t:ExchangeImpersonation//t:SmtpAddress' | Should -Be 'q@x.test'
    }

    It 'nobody there: said as such' {
        $script:Server.Stop()
        (& $script:Test).Kind | Should -Be 'NoAnswer'
        (Test-EwsAddress -Address 'https://no-such.invalid/EWS/Exchange.asmx').Kind | Should -Be 'NoAnswer'
    }
}

Describe 'A busy server' {
    BeforeEach { & $script:Open }

    It 'is waited for as long as it asks, then asked again' {
        & $script:Say @{ Status = 500; Body = (& $script:Fault 'ErrorServerBusy' 1500) }, @{ Body = $script:FolderOk }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        (& $script:Test).Ok | Should -BeTrue
        $sw.Elapsed.TotalSeconds | Should -BeGreaterOrEqual 1.5
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 8
        $script:Server.Requests.Count | Should -Be 2
    }

    It 'is given up after so many tries: the mailbox was not read' {
        & $script:Say @(1..9 | ForEach-Object { @{ Status = 500; Body = (& $script:Fault 'ErrorServerBusy' 10) } })
        $r = & $script:Search @{ BusyRetries = 2 }
        "$($r.State) $($r.Kind) $($script:Server.Requests.Count)" | Should -Be 'NotChecked Busy 3'
        $r.Reason | Should -BeLike '*given up after 3 tries*'
    }

    It 'that asks for too long a pause is given up at once' {
        & $script:Say @{ Status = 500; Body = (& $script:Fault 'ErrorServerBusy' 90000) }
        $r = & $script:Search @{ BusyMaxSec = 60 }
        "$($r.State) $($r.Kind) $($script:Server.Requests.Count)" | Should -Be 'NotChecked Busy 1'
        $r.Reason | Should -BeLike '*asks to wait 90 s, too long'
    }

    It 'that says so with HTTP 503 or inside an answer is the same' {
        Mock Wait-EwsPause { $script:Pauses += $Ms }
        $script:Pauses = @()
        $inside = & $script:Envelope '<m:GetFolderResponse><m:ResponseMessages><m:GetFolderResponseMessage ResponseClass="Error"><m:MessageText>x</m:MessageText><m:ResponseCode>ErrorServerBusy</m:ResponseCode></m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse>'
        & $script:Say @{ Status = 503; Type = 'text/html'; Body = '<p>' }, @{ Body = $script:FolderOk }, @{ Body = $inside }, @{ Body = $script:FolderOk }
        "$((& $script:Test).Ok) $((& $script:Test).Ok) $($script:Pauses -join ',')" | Should -Be 'True True 10000,10000'
    }
}

Describe 'A mailbox over the wire' {
    BeforeEach { & $script:Open }

    It 'a server that is silent: TimedOut after the time that is set' {
        & $script:Say @{ Mode = 'hang' }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        # Long enough for Windows to find out that localhost does not answer over IPv6
        $r = & $script:Search @{ TimeoutSec = 6 }
        "$($r.State) $($r.Kind)" | Should -Be 'NotChecked TimedOut'
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 12
        # The request is given up, not left behind on an open connection
        while ($script:Server.Left -eq 0 -and $sw.Elapsed.TotalSeconds -lt 16) { Start-Sleep -Milliseconds 50 }
        $script:Server.Left | Should -Be 1
    }

    It 'an answer cut in the middle, and a refusal' {
        & $script:Say @{ Body = ('x' * 9000); Mode = 'cut' }
        $r = & $script:Search
        "$($r.State) $($r.Kind)" | Should -Be 'NotChecked Cut'
        & $script:Say @{ Status = 500; Body = (& $script:Fault 'ErrorImpersonateUserDenied') }
        $r = & $script:Search
        "$($r.State) $($r.Kind)" | Should -Be 'NotChecked Refused'
        $r.Reason | Should -BeLike 'ErrorImpersonateUserDenied*'
    }

    It 'a job in the middle of a silent call stops at once; what was not read is not clean' {
        & $script:Say @{ Mode = 'hang' }
        Reset-AppState
        $progress = New-SearchProgress -Mailbox $script:One
        $request = New-MailboxSearchRequest -Connection (New-EwsConnection -Address $script:Address -Trusted $script:Trust) -Mailbox $script:One -Condition (New-SearchCondition -MessageId '<a@x.test>') -Progress $progress -Control (New-SearchControl -Mailbox $script:One -Progress $progress)
        $job = Start-Request -Request $request -OnComplete { $script:Called = $true } -OnError { $script:Called = $true }
        $script:Called = $false
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($script:Server.Requests.Count -eq 0 -and $sw.Elapsed.TotalSeconds -lt 20) { Start-Sleep -Milliseconds 50 }
        $script:Server.Requests.Count | Should -Be 1
        $sw.Restart()
        Stop-AsyncJob -Job $job | Should -BeTrue
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 1
        while ((Get-AsyncCleanupCount) -gt 0 -and $sw.Elapsed.TotalSeconds -lt 20) { Start-Sleep -Milliseconds 50 }
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 5
        Update-AsyncJobs
        "$($script:Called) $($progress['a@x.test'].State) $((Get-SearchSummary -Progress $progress).Clean) $(Stop-AsyncJob -Job $job)" | Should -Be 'False NotChecked False False'
        Close-AsyncCleaner
    }
}

Describe 'Finding the address' {
    BeforeAll {
        $script:Good = { param($A, $Ok, $Text) [PSCustomObject]@{ Address = $A; Ok = $Ok; Kind = ''; Text = $Text } }
        Mock Get-AutodiscoverHost { 'ex1.x.test', 'mail.x.test' }
    }

    It 'the connected server first, then the names of the directory' {
        Mock Test-EwsAddress { & $script:Good $Address ($Address -like '*mail*') 'no' }
        $r = Find-EwsAddress -Server 'ex1.x.test'
        "$($r.Address) $($r.Ok) $($r.Tried -join ',')" | Should -Be 'https://mail.x.test/EWS/Exchange.asmx True ex1.x.test: no'
        Should -Invoke Test-EwsAddress -Times 2 -Exactly
    }

    It 'when none works: the answer of the connected server, and all that was tried' {
        Mock Test-EwsAddress { & $script:Good $Address $false 'no' }
        $r = Find-EwsAddress -Server 'ex1.x.test'
        "$($r.Address) $($r.Ok) $(@($r.Tried).Count)" | Should -Be 'https://ex1.x.test/EWS/Exchange.asmx False 2'
    }

    It 'a directory that cannot be read is told, not thrown' {
        Mock Test-EwsAddress { & $script:Good $Address $false 'no' }
        Mock Get-AutodiscoverHost { throw 'no domain' }
        (Find-EwsAddress -Server 'ex1.x.test').Tried[-1] | Should -Be 'names in the directory not read: no domain'
    }

    It '<Address> can be typed: <Good>' -TestCases @(
        @{ Address = 'https://mail.x.test/EWS/Exchange.asmx'; Good = $true }, @{ Address = 'https://mail.x.test:444/ews/exchange.asmx'; Good = $true }, @{ Address = ''; Good = $true }
        @{ Address = 'http://mail.x.test/EWS/Exchange.asmx'; Good = $false }, @{ Address = 'https://a:b@mail.x.test/EWS/Exchange.asmx'; Good = $false }, @{ Address = 'https://mail.x.test/other'; Good = $false }, @{ Address = 'mail.x.test'; Good = $false }
    ) {
        -not (Get-SettingError -Name EwsAddress -Value $Address) | Should -Be $Good
    }
}
