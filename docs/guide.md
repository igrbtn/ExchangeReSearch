# ExchangeReSearch 2.0.0: guide

English | [Русский](guide.ru.md)

ExchangeReSearch finds a phishing message in the mailboxes of an Exchange organization, copies it to a quarantine mailbox, deletes it and checks that it is gone. This guide is all you need to prepare it, to work with it and to remove it.

**Names in this guide are placeholders.** Replace them with your own:

| Placeholder | Is |
|---|---|
| `ex01.contoso.com` | one of your Exchange servers |
| `contoso.com/Staff` | the organizational unit (OU) whose mailboxes the operators may open |
| `quarantine`, `quarantine@contoso.com` | alias and address of the quarantine mailbox, both still free |
| `DB01` | the mailbox database for it |
| `C:\Temp\ExchangeReSearch.zip` | where you have saved the ZIP |
| `CONTOSO\anna` | an operator |

> [!WARNING]
> The program was tested in a lab on Exchange 2019 and Exchange SE with up to 200 mailboxes, never in production. Try all of this in a test organization first.

Contents:

1. [Preparing, by the administrator](#1-preparing-by-the-administrator)
2. [One incident, from the message to the report](#2-one-incident-from-the-message-to-the-report)
3. [When it stops](#3-when-it-stops)
4. [Taking it back, and erasing for good](#4-taking-it-back-and-erasing-for-good)
5. [Files, logs, updating and removing](#5-files-logs-updating-and-removing)
6. [What is not known or not done](#6-what-is-not-known-or-not-done)

## 1. Preparing, by the administrator

This is done once. You need an account that manages Exchange (Organization Management) for 1.2 and 1.3, and a local administrator of the computer for 1.1 and 1.4.

What has to be there:

- A computer with Windows, a desktop and Windows PowerShell 5.1, in the domain. Server Core cannot open the window.
- Exchange Server 2019 or SE. The computer reaches it over HTTP (port 80, remote PowerShell) and HTTPS (port 443, EWS), in the same Active Directory forest or a trusted one: the PowerShell session uses Kerberos.

### 1.1 Put the program in its place

Put it into a folder that operators can read but not change, so that nobody can give them another program. Download the ZIP of version 2.0.0 from the page of this project on GitHub (**Releases**, version 2.0.0, **Source code (zip)**), then start Windows PowerShell **as administrator**. The folder `C:\Program Files\ExchangeReSearch` must not exist yet; for an update see 5.4.

```powershell
$zip = 'C:\Temp\ExchangeReSearch.zip'
Unblock-File $zip
Expand-Archive $zip 'C:\Program Files\ExchangeReSearch-new'
$inside = Get-ChildItem 'C:\Program Files\ExchangeReSearch-new' -Filter ExchangeReSearch.ps1 -Recurse | Select-Object -First 1
Move-Item $inside.DirectoryName 'C:\Program Files\ExchangeReSearch'
Remove-Item 'C:\Program Files\ExchangeReSearch-new' -Recurse -ErrorAction SilentlyContinue
Get-ChildItem 'C:\Program Files\ExchangeReSearch'
```

Expected: the list shows `ExchangeReSearch.ps1` and the folders `docs`, `gui`, `lib`, `scripts` and `tests`. The program needs `lib` and `gui` beside `ExchangeReSearch.ps1`.

### 1.2 Create the quarantine mailbox

Copies of the phishing messages are kept here. It has to be inside the OU that the operators may open. In the **Exchange Management Shell** first see that the alias and the address are free:

```powershell
Get-Recipient quarantine
Get-Recipient quarantine@contoso.com
```

Expected: both say that the object could not be found. **If one of them shows a recipient, stop and choose another alias and address.** Otherwise the commands below would change or, in 5.5, delete a mailbox of somebody else.

Run the next commands one by one. When `New-Mailbox` reports an error, do not go on.

```powershell
New-Mailbox -Shared -Name 'Phishing quarantine' -Alias quarantine -PrimarySmtpAddress quarantine@contoso.com -OrganizationalUnit contoso.com/Staff -Database DB01
Set-Mailbox quarantine@contoso.com -MaxReceiveSize 150MB -MaxSendSize 150MB -HiddenFromAddressListsEnabled $true
Set-Mailbox quarantine@contoso.com -UseDatabaseQuotaDefaults $false -IssueWarningQuota 45GB -ProhibitSendQuota 48GB -ProhibitSendReceiveQuota 50GB
Get-Mailbox quarantine@contoso.com | Format-List PrimarySmtpAddress, OrganizationalUnit, MaxReceiveSize, MaxSendSize, ProhibitSendReceiveQuota
```

Expected: the address, the OU, twice 150 MB and 50 GB.

- **Size limits.** While they are `Unlimited`, the limit of the organization counts, and in the lab messages of about 29 MB and more could not be copied. A message without a copy is not deleted. Set both limits to more than your largest message.
- **Quota.** Every message of every mailbox gets a copy of its own. Give it room, and see that the disk of the database has room too: the program does not see that disk.
- **Who may open it.** It holds real malicious messages. Give nobody rights to it who does not need them, and check who has some:

```powershell
Get-MailboxPermission quarantine@contoso.com | Where-Object { -not $_.IsInherited } | Format-Table User, AccessRights
```

Expected: only `NT AUTHORITY\SELF`. The operators do not appear here, and yet they can open it: their role does that, see 1.3.

Use this mailbox for nothing else. The program never searches it and never deletes anything from it.

### 1.3 Create the role group of the operators

> [!WARNING]
> **The role `ApplicationImpersonation` opens the full content of every mailbox in the scope to every member of the group**, for reading and for changing, with any program that speaks EWS and not only with this one. The owner of the mailbox does not notice. Keep the OU and the list of members as small as the work allows.

First look what the script would do. In Windows PowerShell, with the account that manages Exchange:

```powershell
cd 'C:\Program Files\ExchangeReSearch'
powershell.exe -ExecutionPolicy Bypass -File .\scripts\New-OperatorRoleGroup.ps1 -Server ex01.contoso.com -OrganizationalUnit contoso.com/Staff -QuarantineMailbox quarantine@contoso.com -Member CONTOSO\anna
```

Expected: the group, its three roles, the scope with the number of mailboxes in it, the members, `Quarantine mailbox: quarantine@contoso.com is in the scope`, and the list of what would be created. Nothing is changed yet. Look at the number of mailboxes. When it is right, run the same line again with `-Apply` at the end.

Expected: three lines that begin with `Created:`, for the role `ExchangeReSearch Server List`, the management scope `ExchangeReSearch Operators Scope` and the role group `ExchangeReSearch Operators`. Between them Exchange prints two warnings that the scope `won't be applied` to two of the roles. That is right: it limits only `ApplicationImpersonation`. Exchange can take some minutes until the roles work.

- Several operators: `-Member CONTOSO\anna,CONTOSO\boris`.
- Another scope: `-RecipientFilter "CustomAttribute1 -ne 'VIP'"`, alone or together with the OU, or `-WholeOrganization`. The quarantine mailbox must always be in it. With a filter the mailboxes outside of the scope stay in the list of the search and are named as `could not be checked`.
- The scope limits only `ApplicationImpersonation`. The other two are not limited by it. `View-Only Recipients` reads the properties of all mailboxes **and the message tracking logs of the whole organization: senders, recipients, subjects and times**. `ExchangeReSearch Server List` reads the list of Exchange servers; without it the program works and says that the list was not read.
- A second run changes nothing, and it adds no members either. It names the members that you did not give with `-Member`: they can open every mailbox of the scope too. A role, a group or a scope of the same name that is different is reported and left alone. One exception: a group of an earlier version may have the whole role `View-Only Configuration`; with `-Apply` the script replaces it by the small one, because the whole role also contains `Retry-Queue`, `Resume-Queue` and `Set-ServerMonitor`.
- Later, in the Exchange Management Shell: `Add-RoleGroupMember 'ExchangeReSearch Operators' -Member CONTOSO\boris` adds an operator, `Remove-RoleGroupMember 'ExchangeReSearch Operators' -Member CONTOSO\boris` takes one out.

**Do not work with an administrator of Exchange as operator.** Give the operators ordinary accounts that have only this group.

### 1.4 Create the source for the Windows Event Log

Plans, deletions, checks, restores, erasings, their confirmations and closed incidents are then also written to the log Application, where an operator cannot change them. On each computer the program is used on, in Windows PowerShell **as administrator**:

```powershell
cd 'C:\Program Files\ExchangeReSearch'
powershell.exe -ExecutionPolicy Bypass -File .\scripts\New-EventSource.ps1 -Apply
```

Expected: `Done: create the source ExchangeReSearch in the log Application.` Without the source the program works too and says `Windows Event Log: not written`.

### 1.5 Start it as an operator and check the rights

Log on as the operator, or run `runas /user:CONTOSO\anna powershell.exe`, enter the password of the operator, and type this in the new window:

```powershell
powershell.exe -ExecutionPolicy Bypass -File "C:\Program Files\ExchangeReSearch\ExchangeReSearch.ps1"
```

A group policy that allows only signed scripts goes before `-ExecutionPolicy Bypass`. The scripts are not signed: such a computer cannot run the program.

1. Type `ex01.contoso.com` into **Server** and press **Connect**. Expected: `Connected: ex01.contoso.com`.
2. Open the tab **Settings**. Expected below **EWS address**: `Works: https://...`. When it says that Windows does not trust the certificate, do not trust it unseen: ask the administrator of Exchange to run `Get-ExchangeCertificate -Server ex01 | Format-Table Thumbprint, Services, Subject` in the Exchange Management Shell. The thumbprint that is shown has to be in that list. **Trust this certificate** accepts exactly this one for exactly this server.
3. Type `quarantine@contoso.com` into **Quarantine mailbox** and press **Save**.
4. Press **Check rights**. Expected: five lines that begin with `OK`. A line `MISSING` says what does not work without it. When it is about mailboxes, wait some minutes after 1.3, press **Disconnect** and **Connect**, and check again.

![Settings after Check rights](img/0-settings.png)

These are settings of the operator who is logged on. Each operator enters the quarantine mailbox once.

## 2. One incident, from the message to the report

You need something to search for. Best is the **MessageId** of the phishing message: open it in Outlook, File, Properties, Internet headers, line `Message-ID`. Without it, sender and subject do.

Each step has a button at the top of the tab **Incident**. The coloured bar always says where you are. The pictures are from the lab: their names and numbers are not those of the text.

### 2.1 Search

1. Start the program and press **Connect**.
2. On the tab **Incident** enter the MessageId into **Message-ID**, with or without `<>`. Or enter **From** and **Subject contains**; a part of each is enough. Dates alone are not accepted.
3. Look at the line below: it says how many mailboxes will be searched. To search one OU only, enter it into **Only this unit (OU)**, for example `contoso.com/Staff`, and press **Read list**. **When the role group is limited to an OU (1.3), enter that OU here.** Otherwise all mailboxes outside of it are listed as `could not be checked`, and the incident cannot become green.
4. Press **Search**.

Expected: `Checked 120 of 5000 mailboxes, found 9` while it runs, then for example `11 messages in 9 mailboxes`. The list shows each message with its mailbox and folder. **Delivered to** lists to whom the servers have delivered it.

![Found](img/1-found.png)

- Blue is good. Yellow says that something could not be read; see part 3. A mailbox counts as checked only when it was read whole, twice with the same result.
- A sender can give each recipient another MessageId. **Find similar** enters sender and subject of the message that was found: check them and press **Search** again.
- **A message that somebody or a rule has forwarded has another MessageId** and is not found by the old one. Search by sender and subject too.
- The search only reads. Nothing is marked as read.

### 2.2 Make plan

Press **Make plan**.

Expected: `11 messages in 9 mailboxes. Valid until 14:20`. The table shows each mailbox, with its type, its archive and whether it is on hold. Nothing is deleted.

![The plan](img/2-plan.png)

- To leave a mailbox out, take away its tick and press **Make new plan**.
- A plan is valid for 15 minutes and cannot be changed. When it is out of date, press **Search again**.
- Messages that already lie in Recoverable Items are counted and are not in the plan. Entries in calendars come in only when the sender of the phishing invitation has called that meeting; others are held back and named.
- **What already lies in Recoverable Items stays there**, also the same message. This plan neither deletes nor erases it, and its owner can take it back.
- There is no plan when the search began more than 4 hours ago: search again. If the search itself takes that long, raise **Search for a plan begun at most, hours ago** in Settings.
- Once copying has begun, the 15 minutes do not count any more.
- Messages from a mailbox that was the quarantine of any incident on this computer never come into a plan.

### 2.3 Copy to quarantine

Press **Copy to quarantine**. A window shows what is copied where, and the result of each check. Press **Copy ... messages**.

Expected: `11 messages copied and checked. Nothing is deleted: they are still in the mailboxes`. Each copy was read back and compared with its message.

In the quarantine each plan has a folder `INC-<year>-<number> plan <number> <beginning of its SHA-256>`, and in it one for each message. A copy that differs from its message is named and **stays in the quarantine** too. Exchange adds one header line to the copy of an invitation; such a copy counts and is marked `one header more`.

![Copied](img/3-copied.png)

### 2.4 Delete

Press **Delete 11 messages**. Read the window: how many messages, from how many mailboxes, how many of them are on hold, and how old the search is. Type the number of messages into the field and press the button below. Enter alone does nothing.

![The question](img/4-question.png)

Expected: `Deleted 5 of 11`, then `Checking again: 3 of 9 mailboxes`, then in green `Removed: 11 messages from 9 mailboxes, 0 left`.

![Removed](img/5-removed.png)

- The messages are moved to **Recoverable Items** of their mailboxes. Users can take them back from there until Exchange removes them or you erase them (part 4).
- Right before a message goes, its copy and the message are read and compared once more. What is not good any more stays, with the reason.
- When the search began more than 4 hours ago, the window says so in yellow: new mail is not in the plan. After 7 days a deletion does not begin any more.
- **Stop** finishes the messages at hand and begins no others.
- Nobody gets a cancellation of a meeting or a read receipt.
- Green speaks of the mailboxes the page names, with their archives, and of every message of the plan. It does not speak of the quarantine, of public folders or of mailboxes outside of the search.

### 2.5 Save the report

Press **Save report** and choose a place. Expected: a page (`INC-2026-0001-report.html`) and a table with the same name (`.csv`). They name the conditions, the operator, each step with its numbers, every message with its outcome, what could not be read, and where the copies are. The content of messages is not in them. Senders, subjects and addresses are: treat the files as personal data.

![The report](img/8-report.png)

A green incident is finished. It leaves the list **Not finished**; **Also the finished ones** shows it again. Press **New search** for the next one.

## 3. When it stops

The bar at the top says what happened. Nothing goes on by itself, and nothing is lost: every step is written to the disk before it is done. When the program was closed or the computer was switched off, start it, press **Connect**, choose the incident in the list **Not finished** and press **Open**. If you do not see the list, press **New search**.

Use the same Windows account and computer, connect to the same Exchange server, and leave the quarantine mailbox and the EWS address as they were. Otherwise the program refuses to go on and says why.

A long text is folded: **Show details** opens it. Everything that warns or names something left over is shown without it.

### Searching and planning

| The bar says | It means | What to do |
|---|---|---|
| `Search not finished: 4880 mailboxes not checked` | You pressed Stop, or the connection was lost | **Continue**. It reads only the mailboxes that are missing |
| `11 messages in 9 mailboxes, 3 could not be checked` | 3 mailboxes were not read. They may have the message | **Retry unchecked**. The list names each mailbox with the reason. You can make a plan anyway; the page stays yellow |
| `Not found in 4997 mailboxes, 3 could not be checked` | The same, and nothing was found elsewhere | **Retry unchecked** |
| `Not found in 5000 mailboxes` | Every mailbox was read, nothing is there | Check the MessageId, or search by sender and subject |
| `Not found, but 1 message in 1 mailbox has a MessageId that contains this one` | Something similar, not the same | **Show similar**. It is never deleted with this search. If it is the one you mean, search for its own MessageId |
| `The plan is out of date: ...` | More than 15 minutes, another server, operator or computer, changed settings, or an edited file | **Search again**, then **Make plan** |
| `Not searched. ...` in a line below the fields | The search did not begin | Do what the line says: connect, enter a condition, check **EWS address** in Settings |

### Copying

| The bar says | It means | What to do |
|---|---|---|
| `Interrupted: 4 copied, 5 not started, 2 unknown` | Stopped, closed, or the connection was lost | **Continue**. It looks into the quarantine first, so nothing is copied twice. **Check unknown** only looks |
| `2 messages have no proven copy and will not be deleted` | They could not be copied, or the copy is not the same. The list has the reason | **Retry copy**. Two copies of a message at the most are tried. Or delete the others with **Delete the other 9...**. After that this plan makes no more copies: the 2 messages stay in the mailboxes and need a new search. When a message is too large, the administrator raises the limits of the quarantine mailbox (1.2) |
| `11 messages copied and checked...` in yellow | Some messages were moved or are gone since the search, or the quarantine folder has another number of messages than expected | **Retry copy** or **Check copies**, whichever is offered. What was moved needs a new search |
| `Nothing was copied: 2 messages not at their place any more` | All messages of the plan were moved or deleted since the search | **New search** |
| `Nothing was copied. ...` in a line below the fields | The step did not begin | Do what the line says, mostly enter the quarantine mailbox in Settings and search again |

### Deleting and checking

| The bar says | It means | What to do |
|---|---|---|
| `Interrupted: 4 deleted, 5 not started, 2 unknown` | Stopped, or an answer of the server was lost. Unknown: the message may or may not be deleted | **Check unknown** first, when it is there; it deletes nothing. It may ask you to look again after five minutes. Then **Continue**: it asks for the number that is left |
| `Not finished: 1 message is left in 1 mailbox` in red | A message of the search is still in a mailbox: it could not be deleted, was held back, or came after the plan | See the list. **Retry failed** when it is offered. For a new message **New search**. For one that was held back ask its owner or an administrator to remove it, then **Check again** |
| `0 left in 8 mailboxes, 1 could not be checked` | One mailbox could not be read again | **Retry unchecked** later |
| `0 left. 1 message with a similar MessageId was not touched` | See above, similar | **Show similar** |
| `0 left where they were. 1 deleted message could not be looked for in other mailboxes` in grey | A deleted message is nowhere in its mailbox any more, and its MessageId is missing, cut off or too short, or there are more than 200 different ones | Nothing is left where it was. **Check again**, or **Close incident** with the reason |
| `0 left in the checked mailboxes. 1 mailbox was left out by the operator` in grey | You took away a tick in the plan | Search again if this mailbox shall be cleaned too |
| `0 left. 2 messages in folders of quarantine copies were not touched` in grey | Copies of earlier incidents lie in an ordinary mailbox | Nothing, or let an administrator remove them |

### Damaged or changed files

| The bar says | It means | What to do |
|---|---|---|
| `Not known what happened to these messages: ...`, `Not known` | The journal of the incident is damaged, or a newer version has written it | It can only be looked at. Search again for a new incident. Keep the folder |
| `Not proven, the plan cannot be used. ...` | The file of the plan was changed or is missing | Nothing can be copied, deleted, checked, restored or erased with it any more. **Save report**, **Close incident**, search again |
| `Not proven, the list of the copies cannot be used. ...` | The list of the copies was changed or is missing | Nothing is deleted or erased for good with it any more. **Restore** still works. **Save report**, **Close incident**, search again. When copying was interrupted, **Continue** makes a new list |

### When an incident cannot become green

A mailbox may be gone, or a message cannot be found any more. **Close incident** ends it: type the reason. The page is grey then and says who closed it, when, why and what was open. Closing deletes nothing. Unknown messages have to be looked for with **Check unknown** first. After closing nothing is deleted or erased with this incident any more. **Restore** is still possible and opens it again.

**Take off the list** is for an incident in which nothing was deleted yet. It deletes no file. While a deletion, a restore or an erasing is not finished, the program refuses it: use **Close incident** there. Copies that were made stay in the quarantine.

### The window itself

| It says | What to do |
|---|---|
| `Problems` at the top has a number | Press it: it lists what could not be read, with the reason |
| The connection was lost | Press **Connect**, then the button the bar offers |
| The operator log cannot be written | Close the program that holds the file, mostly Excel. Without the log no step begins |
| The incident is open in another window | Close that window. One incident is open only once |
| `INCOMPLETE: no answer from ...` beside Delivered to | A server did not tell what it has delivered. The search does not depend on it. **Ask again** later |

## 4. Taking it back, and erasing for good

### 4.1 Restore

For a deletion that was a mistake.

> [!WARNING]
> After this the message is visible to its users again. If it is dangerous, that is dangerous.

1. Open the incident and press **Restore**. All messages whose deletion the server has confirmed have a tick. Take away those that shall stay deleted.
2. Press **Restore ... messages**, type the number and press the button.

Expected: `Restored: 1 of 1`. The list names the folder of each message.

![Restored](img/6-restored.png)

- A message returns to the folder it came from. When that folder is gone, it goes to the Inbox, also from an archive: to the Inbox of the primary mailbox.
- **The page is never green after a restore.** It is yellow while something of the deletion is open, and says what, else grey. A grey one is finished: it leaves the list **Not finished**, and **Close incident** is off.
- **This plan deletes and checks nothing any more.** To delete again, press **New search** and begin with 2.1.
- **If you want to erase some messages for good and restore others, erase first** (4.2).
- The copies stay in the quarantine.
- **Found in Recoverable Items** is a message of which the server has not confirmed that this program deleted it. Its owner may have done that. Restore and Erase list it apart, without a tick.

What it cannot bring back: a message that Exchange or its owner has removed from Recoverable Items, one that was erased for good, one whose content was changed, one that lay twice in its mailbox, and one that a later incident has deleted (restore it there). The page names the reason and the copy in the quarantine. The program never puts that copy into a mailbox; an administrator decides about it.

| The bar says | What to do |
|---|---|
| `Restore interrupted: 4 restored, 5 not started, 2 unknown` | **Check unknown**, then **Continue** |
| `Partly restored: 9 of 11, 2 were not brought back` | See the reasons in the list. **Retry failed** when it is offered, else **Close incident** |
| `Restored: 1 of 1. 2 messages were not deleted by this program`, or another sentence behind the number, in yellow | Something of the deletion is still open. **Close incident** with the reason, or search again |

### 4.2 Erase for good

After **Delete** users can still take the message back from Recoverable Items. This step takes that away.

> [!CAUTION]
> **It cannot be undone.** Restore is not possible for these messages afterwards. The only copy is the one in the quarantine.

1. Open the incident. **Erase for good** needs a check of the mailboxes that is not older than 4 hours. When the button is off, point at it: it says why. Mostly **Check again** helps. After a **Restore** there is no **Check again**: the other messages can be erased only until the last check is 4 hours old.
2. Press **Erase for good**. Take away the tick of each message that shall stay recoverable, and press **Erase ... messages for good**.
3. Read the window: where the only copy is, and in how many mailboxes a copy stays. Type the number and press the button.

Expected: `Erased for good: 11 of 11`, or `Erased for good: 11 of 11. Copies of 4 stay for an administrator`.

![Erased](img/7-erased.png)

- Only messages of this incident are erased, and only out of Recoverable Items: those whose deletion the server has confirmed, and those **only found in Recoverable Items** if you tick them yourself. The owner may have put the latter there. Each one is compared with its copy right before.
- **A mailbox on hold or with single item recovery keeps a copy** that users do not see and an administrator does, until the hold or the retention time ends. Exchange may keep such a copy of an invitation or a calendar entry without a hold too. The program cannot take it away. The page is grey then.
- `Users can no longer recover ...` is about the mailbox the message was deleted from. It was read there after the erasing.
- **An identical message that the owner has deleted later counts as the same message.** If only one lies there, it is erased; if there are two, none is.
- Mailboxes that the last check could not read are left out and named.
- After an erasing this plan deletes nothing any more. Messages that were not erased can still be restored.

| The bar says | What to do |
|---|---|
| `Not known whether 2 messages are erased: ...` | **Check unknown**. It erases nothing. If it stays, **Check again** |
| `Erasing interrupted: 5 of 11 erased, 6 not started` | **Continue**. Or **Restore** for the others |
| `Partly erased: 9 of 11, 2 not erased` | See the reasons in the list. **Retry failed** when it is offered, else **Check again** or **Close incident** |
| `Erased for good: 1 of 1. 2 messages from before the incident lie in Recoverable Items` | This incident did not delete those two. When an earlier one did, tick **Also the finished ones**, open it and erase them there |
| `Erased for good: 9 of 9. The deletion before it: ...` | The erasing is done, the deletion is not. **Check again**, or **Close incident** |

## 5. Files, logs, updating and removing

### 5.1 Files of the operator

All in `%APPDATA%\EXRESearcher`, the name of version 1.4.0:

| File | Has |
|---|---|
| `settings.json` | The settings. Values of 1.4.0 that are not used any more stay in it |
| `settings.json.bad` | A copy of a settings file that could not be read |
| `operator-log-2.csv` | The operator log: who did what, when, with which outcome |
| `operator-log.csv`, `search-audit.csv` | Logs of 1.4.0. They are shown on the tab Audit and never written |
| `incidents\INC-<year>-<number>\` | One folder for each search on the tab Incident: the journal, the mailboxes, what was found, the plans, the lists of copies and of the checks |

**The folders of incidents hold personal data**: the addresses of all mailboxes that were searched, and sender, subject, time, folder and MessageId of every message that was found. There is no text of a message and no attachment in them. Only the operator, SYSTEM and the administrators of the computer have rights to them.

In a folder `journal.jsonl` has one line for each step, `scope-*` the mailboxes, `search-*` what was found, `plan-*` the plans, `copies-*` the lists of copies, `verify-*` the checks after a deletion. If somebody else has rights to the folder, the page names them.

The program never deletes such a folder. To remove one, close the program and delete the folder `INC-...`. Then nothing can be restored or erased with that incident any more, and the program does not know any more that its quarantine mailbox was one. Keep the folders as long as messages may have to be restored. Do not rename, copy or empty them. Lists and reports lie where you have saved them; they hold personal data too.

### 5.2 Windows Event Log

With the source of 1.4, in the log Application, source `ExchangeReSearch`:

| Event | Is |
|---|---|
| 100 | a plan was made |
| 101 | the operator has confirmed a deletion, a restore or an erasing |
| 102 | messages were deleted |
| 103 | the mailboxes were checked again |
| 104 | messages were restored |
| 105 | an incident was closed |
| 106 | messages were erased for good |

```powershell
Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'ExchangeReSearch' } -MaxEvents 20 | Format-List TimeCreated, Id, Message
```

### 5.3 Settings and keys

On the tab **Settings**, for each operator. **Save** writes them.

| Setting | Is |
|---|---|
| Quarantine mailbox | Where copies go. Copies are written to no other mailbox |
| EWS address | Empty: found after Connect. Type one when it is not found. The logon goes only to this address, a redirect is not followed |
| Mailboxes checked at once | 1 to 8, at first 4 |
| Plan is valid for, minutes | 1 to 240, at first 15 |
| Search for a plan begun at most, hours ago | 1 to 24, at first 4. The same limit counts for the check before Erase for good |

What is grey there does not work in this version, and **Shared log folder** is saved but not used yet. `F5` reads again, `Ctrl+E` exports the list, `Ctrl+F` goes to the filter, `Escape` empties the filters. The environment variable `EXCHANGE_SERVER` fills in the name of the server; otherwise it is the last one used.

### 5.4 Updating

1. Finish or close open incidents if you can.
2. Close the program on that computer.
3. As administrator remove the old folder of the program and put the new one in its place, as in 1.1:

```powershell
Remove-Item 'C:\Program Files\ExchangeReSearch' -Recurse
```

The settings, logs and incidents are not in this folder and stay. The new version opens the settings of 1.4.0 and of all test versions of 2.0.0. A plan made by a test version before 2.0.0-alpha6 is never deleted from: search again. **Do not go back to an older version** while there are incidents of the new one: it may misunderstand them.

### 5.5 Removing

First finish the incidents. After this nothing can be restored or erased with the program.

1. **The role group.** In the Exchange Management Shell. When the group was made with `-WholeOrganization`, there is no scope: leave out the second line. The way back is the script of 1.3 with all operators in `-Member`.

```powershell
Remove-RoleGroup 'ExchangeReSearch Operators' -Confirm:$false
Remove-ManagementScope 'ExchangeReSearch Operators Scope' -Confirm:$false
Remove-ManagementRole 'ExchangeReSearch Server List' -Confirm:$false
```

Check:

```powershell
Get-RoleGroup | Where-Object Name -like 'ExchangeReSearch*'
Get-ManagementScope | Where-Object Name -like 'ExchangeReSearch*'
Get-ManagementRole | Where-Object Name -like 'ExchangeReSearch*'
Get-ManagementRoleAssignment | Where-Object Name -like '*ExchangeReSearch*'
```

Expected: no output.

2. **The event source and the program**, on each computer, in Windows PowerShell as administrator. The events that were written stay:

```powershell
cd 'C:\Program Files\ExchangeReSearch'
powershell.exe -ExecutionPolicy Bypass -File .\scripts\New-EventSource.ps1 -Remove -Apply
cd \
Remove-Item 'C:\Program Files\ExchangeReSearch' -Recurse
```

Expected: `Done: remove the source ExchangeReSearch from the log Application.`

3. **Settings, logs and incidents**, as each operator. This removes the record of what was deleted. Keep a copy if you have to:

```powershell
Remove-Item "$env:APPDATA\EXRESearcher" -Recurse
```

4. **The quarantine mailbox**, when nobody needs the copies any more. In the Exchange Management Shell. The second command removes the account too:

```powershell
Get-Mailbox quarantine@contoso.com | Format-List DisplayName, PrimarySmtpAddress, OrganizationalUnit, WhenCreated
Remove-Mailbox quarantine@contoso.com
```

Look at the first answer: it must be the quarantine mailbox. The second command asks before it removes. The way back: until the retention time of the database ends, the disconnected mailbox can be connected to an account again with `Connect-Mailbox`.

## 6. What is not known or not done

| What | How it is |
|---|---|
| Production | Never used there. Tested in a lab on Exchange 2019 and SE, with up to 200 mailboxes and messages up to 57 MB |
| Export, Cleanup, eDiscovery | The tabs are switched off |
| Exchange Online, Exchange 2016 and older | Not supported, not tested |
| Public folders | Not searched. The page says so |
| Text of messages, attachments, recipients | Cannot be searched for. Only MessageId, sender, subject and date |
| Mailboxes outside of the scope of the operator | Named as "could not be checked" when they are in the list, never as clean |
| A hold of the whole organization | Not shown to the role of an operator. The page says "not known" |
| Copies in backups and outside of Exchange, for example on phones or in exported files | Not known to the program |
| How long Exchange keeps deleted messages | It is set on the database, and the role does not show it |
| An incident closed while the file of its plan was damaged and messages were unknown | Its messages cannot be restored with the program any more, not even when the file comes back. An administrator can still look into Recoverable Items and the quarantine |
| An incident closed while its plan was damaged and the outcome of a restore was unknown | The same: nothing more can be restored with the program. The messages stay in Recoverable Items and the copies in the quarantine, and an administrator goes on from there |
| Free disk space of the quarantine database | Not known. The program checks only the quota of the mailbox |
| Incidents of other operators and other computers | Not known. Two operators can work on the same message without hearing of each other |
| A forged invitation with the address of the real organizer | Cannot be told from a real one. Look at calendar entries in the plan |
| A MessageId of less than five characters | Not looked for in other mailboxes: it would fit too many. The message is named |
| A MessageId longer than 255 characters | Exchange shows only its beginning. Such a message is marked and compared in full before it is copied |
| More than 200 different MessageIds in one plan | Then not every one is looked for in all other mailboxes |
| The SHA-256 of the files of an incident | Finds damage and edits. It is not a signature: whoever can write there can also calculate a new one |
| Cleaning the quarantine | Not done by the program. An administrator does it |
| Blocking the sender | Not done. Use the transport rules or the mail gateway |
