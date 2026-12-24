# The EWS client against a TLS server on this computer: addresses, certificates, busy, silent
# and broken servers, and that nothing but reading can be sent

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
    It 'only these operations, and all of them read: each new one is a decision' {
        $script:EwsOperations | Should -Be @('GetFolder', 'FindFolder', 'FindItem', 'GetItem')
    }

    It '<Name> does not leave this computer' -TestCases @('DeleteItem', 'MoveItem', 'CopyItem', 'CreateItem', 'UpdateItem', 'SendItem', 'EmptyFolder', 'ExportItems', 'UploadItems', 'MarkAllItemsAsRead', 'getitem', 'finditem' | ForEach-Object { @{ Name = $_ } }) {
        Mock Send-EwsBytes { throw 'sent' }
        $c = New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx'
        { Invoke-EwsRequest -Connection $c -Request (New-EwsRequest -Name $Name) } | Should -Throw "This program only reads, the request was not sent: $Name"
    }

    It 'GetItem may ask for the header Message-ID and for nothing else: <Name>' -TestCases @(
        @{ Name = 'the header'; Ok = $true; Change = {} }
        @{ Name = 'a larger form'; Ok = $false; Change = { param($op) @(Get-EwsNode $op './/t:BaseShape')[0].InnerText = 'AllProperties' } }
        @{ Name = 'the text'; Ok = $false; Change = { param($op) @(Get-EwsNode $op './/t:FieldURI')[0].SetAttribute('FieldURI', 'item:Body') } }
        @{ Name = 'one field more'; Ok = $false; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op './/t:AdditionalProperties')[0] 't:FieldURI' @{ FieldURI = 'item:Attachments' } } }
        @{ Name = 'a property by its number'; Ok = $false; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op './/t:AdditionalProperties')[0] 't:ExtendedFieldURI' @{ PropertyTag = '0x1000'; PropertyType = 'String' } } }
        @{ Name = 'the whole message'; Ok = $false; Change = { param($op) $null = Add-EwsNode @(Get-EwsNode $op 'm:ItemShape')[0] 't:IncludeMimeContent' -Text 'true' } }
    ) {
        Mock Send-EwsBytes { throw 'sent' }
        $r = New-EwsRequest -Name 'GetItem'
        $shape = Add-EwsNode $r.Operation 'm:ItemShape'
        $null = Add-EwsNode $shape 't:BaseShape' -Text 'IdOnly'
        $null = Add-EwsNode (Add-EwsNode $shape 't:AdditionalProperties') 't:FieldURI' @{ FieldURI = 'message:InternetMessageId' }
        $null = Add-EwsNode (Add-EwsNode $r.Operation 'm:ItemIds') 't:ItemId' @{ Id = 'i1' }
        & $Change $r.Operation
        { Invoke-EwsRequest -Connection (New-EwsConnection -Address 'https://localhost/EWS/Exchange.asmx') -Request $r } | Should -Throw $(if ($Ok) { 'sent' } else { 'Of a message this program reads only the header*' })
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

    # Guards the result. That .NET opens a new connection for each request would be enough for it
    # today; ConnectionGroupName in Send-EwsBytes says the same in case it does not some day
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
