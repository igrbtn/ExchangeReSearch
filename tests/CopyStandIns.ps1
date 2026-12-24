# Stand-ins for a copy: mailboxes whose messages can be read and exported, and a quarantine that
# takes folders and messages. Dot-source it in BeforeAll after lib/ and EwsStandIns.ps1, then
# mock Send-EwsBytes with $script:AnswerCopy.

# Mail: Id, Mailbox, Folder, Mid, Key, Class, Mime, Change. Quar: Folders (id -> Name, Above) and
# Items of the quarantine. Hook: operation -> scriptblock, run with the request; what it returns
# is done: 'lost' (carried out, no answer), 'silent' (nothing done, no answer), 'dead' (carried
# out, and the program is gone at that moment), a response code, or a changed Mime with 'mime:'
$script:NewCopyBox = {
    $script:Mail = New-Object System.Collections.ArrayList
    $script:Quar = @{ Address = 'quar@x.test'; Folders = [ordered]@{}; Items = New-Object System.Collections.ArrayList; Next = 0; Hierarchy = 'true'; Contents = 'true' }
    $script:Hook = @{}
    $script:Calls = New-Object System.Collections.ArrayList
    $script:Dead = $null
}
$script:AddMail = {
    param([string]$Mailbox, [string]$Id, [hashtable]$With = @{})
    $m = @{ Id = $Id; Mailbox = $Mailbox; Folder = 'F1'; Mid = '<a@x.test>'; Key = 'U0s='; Class = 'IPM.Note'; Mime = "Message-ID: <a@x.test>`r`n`r`ntext of $Mailbox"; Change = "CK-$Id" }
    foreach ($k in $With.Keys) { $m[$k] = $With[$k] }
    $null = $script:Mail.Add($m)
}
$script:AnswerCopy = {
    param([byte[]]$Bytes)
    $ask = [xml][System.Text.Encoding]::UTF8.GetString($Bytes)
    $op = @(Get-EwsNode $ask '/s:Envelope/s:Body/*')[0]
    $name = $op.LocalName
    $who = Get-EwsText $ask '//t:SmtpAddress'
    $quar = $who -eq $script:Quar.Address
    $null = $script:Calls.Add("$name $($who -replace '@.*')")
    $what = if ($script:Hook[$name]) { & $script:Hook[$name] $who $ask }
    if ($what -ceq 'silent') { throw (New-EwsFailure -Kind TimedOut -Text 'the server did not answer in time') }
    $x = { param($s) [System.Security.SecurityElement]::Escape($s) }
    $one = { param($Inner, $Code = 'NoError') "<m:${name}ResponseMessage ResponseClass=`"$(if ($Code -ceq 'NoError') { 'Success' } else { 'Error' })`"><m:MessageText>text of it</m:MessageText><m:ResponseCode>$Code</m:ResponseCode>$Inner</m:${name}ResponseMessage>" }
    $mime = if ("$what" -clike 'mime:*') { "$what".Substring(5) }
    $item = {
        $id = @(Get-EwsNode $op './/t:ItemId')[0].GetAttribute('Id')
        foreach ($m in $(if ($quar) { $script:Quar.Items } else { $script:Mail })) { if ($m.Id -ceq $id -and ($quar -or $m.Mailbox -eq $who)) { return $m } }
    }
    $answers = if ("$what" -clike 'Error*') { & $one '' $what }
    else {
        switch -CaseSensitive ($name) {
            'GetFolder' { & $one "<m:Folders><t:Folder><t:FolderId Id=`"TOP`"/><t:EffectiveRights><t:CreateContents>$($script:Quar.Contents)</t:CreateContents><t:CreateHierarchy>$($script:Quar.Hierarchy)</t:CreateHierarchy></t:EffectiveRights></t:Folder></m:Folders>" }
            'GetItem' {
                $m = & $item
                if (-not $m) { & $one '<m:Items/>' 'ErrorItemNotFound' }
                else {
                    $text = if ($mime) { $mime } else { $m.Mime }
                    & $one "<m:Items><t:Message><t:MimeContent CharacterSet=`"UTF-8`">$([Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($text)))</t:MimeContent><t:ItemId Id=`"$($m.Id)`" ChangeKey=`"$($m.Change)`"/><t:ParentFolderId Id=`"$($m.Folder)`"/><t:ItemClass>$($m.Class)</t:ItemClass><t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x300b`"/><t:Value>$($m.Key)</t:Value></t:ExtendedProperty>$(if ($m.Mid) { "<t:InternetMessageId>$(& $x $m.Mid)</t:InternetMessageId>" })</t:Message></m:Items>"
                }
            }
            'ExportItems' {
                $m = & $item
                if (-not $m) { & $one '' 'ErrorItemNotFound' }
                else { & $one "<m:ItemId Id=`"$($m.Id)`"/><m:Data>$([Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -Compress @{ Mid = $m.Mid; Key = $m.Key; Class = $m.Class; Mime = $m.Mime }))))</m:Data>" }
            }
            'UploadItems' {
                $d = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String((Get-EwsText $op './/t:Data'))) | ConvertFrom-Json
                $id = "C$((++$script:Quar.Next))"
                $null = $script:Quar.Items.Add(@{ Id = $id; Folder = @(Get-EwsNode $op './/t:ParentFolderId')[0].GetAttribute('Id'); Mid = $d.Mid; Key = $d.Key; Class = $d.Class; Mime = $(if ($mime) { $mime } else { $d.Mime }); Change = 'c' })
                & $one "<m:ItemId Id=`"$id`"/>"
            }
            'CreateFolder' {
                $above = @(Get-EwsNode $op 'm:ParentFolderId/*')[0].GetAttribute('Id')
                foreach ($n in Get-EwsNode $op './/t:DisplayName') {
                    if (@($script:Quar.Folders.Values | Where-Object { $_.Name -eq $n.InnerText -and $_.Above -ceq $above }).Count) { & $one '<m:Folders/>' 'ErrorFolderExists'; continue }
                    $id = "Q$((++$script:Quar.Next))"
                    $script:Quar.Folders[$id] = @{ Name = $n.InnerText; Above = $above }
                    & $one "<m:Folders><t:Folder><t:FolderId Id=`"$id`"/></t:Folder></m:Folders>"
                }
            }
            'FindFolder' {
                $root = @(Get-EwsNode $op 'm:ParentFolderIds/*')[0].GetAttribute('Id')
                $wanted = @(Get-EwsNode $op './/t:Constant' | ForEach-Object { $_.Value })
                $deep = $op.GetAttribute('Traversal') -ceq 'Deep'
                $all = @(foreach ($id in @($script:Quar.Folders.Keys)) {
                    $f = $script:Quar.Folders[$id]
                    $up = $f.Above; while ($deep -and $up -cne $root -and $script:Quar.Folders[$up]) { $up = $script:Quar.Folders[$up].Above }
                    $below = $up -ceq $root
                    if (-not $below -or ($wanted -and $f.Name -ne $wanted[0])) { continue }
                    "<t:Folder><t:FolderId Id=`"$id`"/><t:ParentFolderId Id=`"$($f.Above)`"/><t:DisplayName>$(& $x $f.Name)</t:DisplayName><t:TotalCount>$(@($script:Quar.Items | Where-Object { $_.Folder -ceq $id }).Count)</t:TotalCount></t:Folder>"
                })
                & $one "<m:RootFolder IndexedPagingOffset=`"$($all.Count)`" TotalItemsInView=`"$($all.Count)`" IncludesLastItemInRange=`"true`"><t:Folders>$($all -join '')</t:Folders></m:RootFolder>"
            }
            'FindItem' {
                foreach ($root in Get-EwsNode $op 'm:ParentFolderIds/*') {
                    $all = @(foreach ($m in $script:Quar.Items) { if ($m.Folder -ceq $root.GetAttribute('Id')) { "<t:Message><t:ItemId Id=`"$($m.Id)`"/><t:ItemClass>$($m.Class)</t:ItemClass><t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x300b`"/><t:Value>$($m.Key)</t:Value></t:ExtendedProperty><t:InternetMessageId>$(& $x $m.Mid)</t:InternetMessageId></t:Message>" } })
                    & $one "<m:RootFolder IndexedPagingOffset=`"$($all.Count)`" TotalItemsInView=`"$($all.Count)`" IncludesLastItemInRange=`"true`"><t:Items>$($all -join '')</t:Items></m:RootFolder>"
                }
            }
        }
    }
    if ($what -ceq 'dead') { $script:Dead = [System.IO.File]::ReadAllBytes((Join-Path $script:Case.Incident.Path 'journal.jsonl')) }
    if ($what -cin 'lost', 'dead') { throw (New-EwsFailure -Kind NoAnswer -Text 'the connection was lost') }
    [PSCustomObject]@{ Status = 200; Type = 'text/xml'; Body = [System.Text.Encoding]::UTF8.GetBytes((& $script:Envelope "<m:${name}Response><m:ResponseMessages>$(@($answers) -join '')</m:ResponseMessages></m:${name}Response>")); Certificate = $null }
}
