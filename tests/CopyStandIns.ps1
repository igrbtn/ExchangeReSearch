# Stand-ins for a copy: mailboxes whose messages can be read and exported, and a quarantine that
# takes folders and messages. Dot-source it in BeforeAll after lib/ and EwsStandIns.ps1, then
# mock Send-EwsBytes with $script:AnswerCopy.

# Mail: Id, Mailbox, Folder, Mid, Key, Class, Mime, Change. Quar: Folders (id -> Name, Above) and
# Items of the quarantine. Hook: operation -> scriptblock, run with the request; what it returns
# is done: 'lost' (carried out, no answer), 'silent' (nothing done, no answer), 'dead' (carried
# out, and the program is gone at that moment), a response code, or a changed Mime with 'mime:'.
# For DeleteItem also 'few' (carried out, one answer less), 'odd:Error...' (every second message is
# refused) and 'fault:Error...'. A deleted message has a new id and lies in Recoverable Items; one that is
# erased from there is gone, or in Purges when its mailbox is on hold (a* is) or keeps single items
# MoveItem takes the same hooks and gives a new id too; Moved has what was asked
# Get-Mailbox of the session. Boxes: address -> what differs. A mailbox is there when it is named in
# Boxes, has mail, or is the quarantine; GUID g-<address>. Gone: addresses no mailbox has. AskFails:
# what Exchange answers instead
$script:Boxes = @{}; $script:Gone = @(); $script:AskFails = ''
function Get-Mailbox {
    [CmdletBinding()]
    param($Identity, $ResultSize, [switch]$IgnoreDefaultScope, $OrganizationalUnit, $Filter)
    if ($script:AskFails) { throw $script:AskFails }
    $all = @(@($script:Boxes.Keys) + @($script:Mail | ForEach-Object { $_.Mailbox }) + 'quar@x.test' | Where-Object { $_ -and $_ -notin $script:Gone } | Sort-Object -Unique)
    foreach ($a in $all) {
        $p = [ordered]@{ PrimarySmtpAddress = $a; ExchangeGuid = "g-$a"; Guid = "g-$a"; ArchiveGuid = [guid]::Empty; RecipientTypeDetails = 'UserMailbox'; DistinguishedName = "CN=$a"
            LitigationHoldEnabled = $a -like 'a*'; SingleItemRecoveryEnabled = $false; ComplianceTagHoldApplied = $false; DelayHoldApplied = $false; InPlaceHolds = @(); EmailAddresses = @("SMTP:$a"); UseDatabaseRetentionDefaults = $true; RetainDeletedItemsFor = '14.00:00:00' }
        if ($a -like 'b*') { $p.ArchiveGuid = [guid]'11111111-1111-1111-1111-111111111111' }
        foreach ($k in @($script:Boxes[$a].Keys)) { if ($k) { $p[$k] = $script:Boxes[$a][$k] } }
        if ($Filter -and "$Filter" -match "smtp:(.+)'\z" -and "smtp:$($Matches[1])" -notin $p.EmailAddresses) { continue }
        if ($Identity -and $Identity -notin $a, "CN=$a") { continue }
        [PSCustomObject]$p
    }
}
$script:NewCopyBox = {
    $script:Boxes = @{ 'a@x.test' = @{}; 'b@x.test' = @{}; 'c@x.test' = @{} }; $script:Gone = @(); $script:AskFails = ''
    $script:Mail = New-Object System.Collections.ArrayList
    $script:Quar = @{ Address = 'quar@x.test'; Folders = [ordered]@{}; Items = New-Object System.Collections.ArrayList; Next = 0; Hierarchy = 'true'; Contents = 'true' }
    $script:Hook = @{}
    $script:Calls = New-Object System.Collections.ArrayList
    $script:Dead = $null
    $script:Deleted = New-Object System.Collections.ArrayList
    $script:Moved = New-Object System.Collections.ArrayList
    # Folders of every other mailbox: id -> Root, Name
    $script:Places = [ordered]@{
        F1 = @{ Root = 'msgfolderroot'; Name = 'Inbox' }; F2 = @{ Root = 'msgfolderroot'; Name = '2026' }; FC = @{ Root = 'msgfolderroot'; Name = 'INC-2026-0007 plan 001 0123456789AB' }
        R1 = @{ Root = 'recoverableitemsroot'; Name = 'Deletions' }; RV = @{ Root = 'recoverableitemsroot'; Name = 'Versions' }
        A1 = @{ Root = 'archivemsgfolderroot'; Name = 'Old' }; AR = @{ Root = 'archiverecoverableitemsroot'; Name = 'Deletions' }
    }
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
    if ($name -cin 'DeleteItem', 'MoveItem' -and $quar) { throw "the quarantine was asked for $name" }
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
    if ("$what" -clike 'fault:*') { return [PSCustomObject]@{ Status = 500; Type = 'text/xml'; Body = [System.Text.Encoding]::UTF8.GetBytes((& $script:Fault "$what".Substring(6))); Certificate = $null } }
    $page = { param($List, $All) & $one "<m:RootFolder IndexedPagingOffset=`"$(@($All).Count)`" TotalItemsInView=`"$(@($All).Count)`" IncludesLastItemInRange=`"true`"><t:$List>$(@($All) -join '')</t:$List></m:RootFolder>" }
    $answers = if ($name -ceq 'DeleteItem') {
        $k = 0
        foreach ($n in Get-EwsNode $op './/t:ItemId') {
            $k++
            $m = @($script:Mail | Where-Object { $_.Id -ceq $n.GetAttribute('Id') -and $_.Mailbox -eq $who })[0]
            $null = $script:Deleted.Add("$($who -replace '@.*') $($n.GetAttribute('Id'))")
            if (-not $m) { & $one '' 'ErrorItemNotFound'; continue }
            if ("$what" -clike 'Error*') { & $one '' $what; continue }
            if ("$what" -clike 'odd:*' -and $k % 2) { & $one '' "$what".Substring(4); continue }
            if ($op.GetAttribute('DeleteType') -ceq 'HardDelete') {
                # As Exchange does it (docs/lab-facts.md): out of Deletions, into Purges with a new id when the mailbox
                # is on hold or keeps single items. A folder of users is never the place of such a request
                if ($m.Folder -cin 'RP', 'ARP') { & $one '' 'ErrorCannotDeleteObject'; continue }
                if ($m.Folder -cnotin 'R1', 'AR') { throw "a HardDelete of $($m.Id) in $($m.Folder)" }
                $f = Get-Mailbox -Identity $who
                if ($f.LitigationHoldEnabled -or $f.SingleItemRecoveryEnabled) {
                    $deep = if ($m.Folder -ceq 'AR') { 'ARP' } else { 'RP' }
                    if (-not $script:Places.Contains($deep)) { $script:Places[$deep] = @{ Root = $script:Places[$m.Folder].Root; Name = 'Purges' } }
                    $m.Id = "$($m.Id)-e"; $m.Folder = $deep; $m.Change = "$($m.Change)-e"
                } else { $script:Mail.Remove($m) }
                if ($what -cne 'few' -or $k -gt 1) { & $one '' }
                continue
            }
            $m.Id = "$($m.Id)-r"; $m.Folder = $(if ($m.Folder -like 'A*') { 'AR' } else { 'R1' }); $m.Change = "$($m.Change)-r"
            if ($what -cne 'few' -or $k -gt 1) { & $one '' }
        }
    }
    elseif ($name -ceq 'MoveItem') {
        $to = @(Get-EwsNode $op 'm:ToFolderId/*')[0].GetAttribute('Id')
        $k = 0
        foreach ($n in Get-EwsNode $op 'm:ItemIds/t:ItemId') {
            $k++
            $m = @($script:Mail | Where-Object { $_.Id -ceq $n.GetAttribute('Id') -and $_.Mailbox -eq $who })[0]
            $null = $script:Moved.Add("$($who -replace '@.*') $($n.GetAttribute('Id'))>$to")
            if (-not $m) { & $one '' 'ErrorItemNotFound'; continue }
            if ("$what" -clike 'Error*') { & $one '' $what; continue }
            if ("$what" -clike 'odd:*' -and $k % 2) { & $one '' "$what".Substring(4); continue }
            if (-not $script:Places.Contains($to)) { & $one '' 'ErrorToFolderNotFound'; continue }
            $m.Id = "$($m.Id)-m"; $m.Folder = $to; $m.Change = "$($m.Change)-m"
            if ($what -cne 'few' -or $k -gt 1) { & $one "<m:Items><t:Message><t:ItemId Id=`"$($m.Id)`"/></t:Message></m:Items>" }
        }
    }
    elseif ("$what" -clike 'Error*') { & $one '' $what }
    elseif (-not $quar -and $name -ceq 'GetFolder' -and @(Get-EwsNode $op './/t:DistinguishedFolderId[@Id="inbox"]').Count) { & $one '<m:Folders><t:Folder><t:FolderId Id="F1"/></t:Folder></m:Folders>' }
    elseif (-not $quar -and $name -ceq 'FindFolder') {
        $root = @(Get-EwsNode $op 'm:ParentFolderIds/*')[0].GetAttribute('Id')
        & $page 'Folders' @(foreach ($id in $script:Places.Keys) { $f = $script:Places[$id]; if ($f.Root -ceq $root) { "<t:Folder><t:FolderId Id=`"$id`"/><t:ParentFolderId Id=`"TOP`"/><t:DisplayName>$(& $x $f.Name)</t:DisplayName></t:Folder>" } })
    }
    elseif (-not $quar -and $name -ceq 'FindItem') {
        $mids = @(Get-EwsNode $op ".//t:Contains[t:FieldURI/@FieldURI='message:InternetMessageId']/t:Constant" | ForEach-Object { $_.Value })
        $keys = @(Get-EwsNode $op ".//t:IsEqualTo[t:ExtendedFieldURI/@PropertyId='35']//t:Constant" | ForEach-Object { $_.Value })
        $bare = @(Get-EwsNode $op ".//t:IsEqualTo[t:ExtendedFieldURI/@PropertyTag='0x300B']//t:Constant" | ForEach-Object { $_.Value })
        foreach ($root in Get-EwsNode $op 'm:ParentFolderIds/*') {
            & $page 'Items' @(foreach ($m in $script:Mail) {
                if ($m.Mailbox -ne $who -or $m.Folder -cne $root.GetAttribute('Id')) { continue }
                if ($mids -and -not @($mids | Where-Object { "$($m.Mid)".IndexOf($_, [StringComparison]::OrdinalIgnoreCase) -ge 0 }).Count) { continue }
                # As Exchange does it: a subject that was changed does not fit any more
                $said = @(Get-EwsNode $op ".//t:Contains[t:FieldURI/@FieldURI='item:Subject']/t:Constant" | ForEach-Object { $_.Value })
                if ($said -and "$(if ($m.Subject) { $m.Subject } else { 'Pay' })".IndexOf($said[0], [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                if ($keys -and "$($m.Meet)" -cnotin $keys) { continue }
                if ($bare -and $m.Key -cnotin $bare) { continue }
                $kind = if ($m.Class -like 'IPM.Appointment*') { 'CalendarItem' } else { 'Message' }
                $meet = if ($m.Meet) { "<t:ExtendedProperty><t:ExtendedFieldURI PropertySetId=`"x`" PropertyId=`"35`"/><t:Value>$($m.Meet)</t:Value></t:ExtendedProperty>" }
                "<t:$kind><t:ItemId Id=`"$($m.Id)`" ChangeKey=`"$($m.Change)`"/><t:ParentFolderId Id=`"$($m.Folder)`"/><t:ItemClass>$($m.Class)</t:ItemClass>$meet<t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x300b`"/><t:Value>$($m.Key)</t:Value></t:ExtendedProperty><t:InternetMessageId>$(& $x $m.Mid)</t:InternetMessageId></t:$kind>"
            })
        }
    }
    elseif (-not $quar -and $name -ceq 'GetItem' -and @(Get-EwsNode $op './/t:IncludeMimeContent').Count -eq 0) {
        foreach ($n in Get-EwsNode $op './/t:ItemId') {
            $m = @($script:Mail | Where-Object { $_.Id -ceq $n.GetAttribute('Id') -and $_.Mailbox -eq $who })[0]
            if (-not $m) { & $one '<m:Items/>' 'ErrorItemNotFound'; continue }
            $mid = if ($m.Mid) { "<t:InternetMessageId>$(& $x $m.Mid)</t:InternetMessageId>" }
            & $one "<m:Items><t:Message><t:ItemId Id=`"$($m.Id)`" ChangeKey=`"$($m.Change)`"/><t:ParentFolderId Id=`"$($m.Folder)`"/><t:ItemClass>$($m.Class)</t:ItemClass><t:ExtendedProperty><t:ExtendedFieldURI PropertyTag=`"0x300b`"/><t:Value>$($m.Key)</t:Value></t:ExtendedProperty>$mid</t:Message></m:Items>"
        }
    }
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
