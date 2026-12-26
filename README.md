# ExchangeReSearch

Formerly EXRESearcher. The settings and the logs stay in `%APPDATA%\EXRESearcher`.

> [!WARNING]
> **Version 2 is in work. This is 2.0.0-alpha8, an alpha that deletes mail.** It moves the messages of a plan out of the mailboxes into Recoverable Items, it can bring them back from there while Exchange keeps them, and it can erase them from there for good. **Erasing cannot be undone.** Read [what Restore can and cannot bring back](#restore) and [what Erase for good does](#erase-for-good) before you rely on it. Try it in a test organization first.

What protects against a mistake:

- Only a message of the confirmed plan is deleted, by its id. There is no "delete whatever matches".
- Only a message with a proven copy in the quarantine. The copy is read and compared again right before the deletion, and so is the message. In doubt it stays, with the reason.
- The operator types the number of messages. Enter alone does nothing.
- It goes to Recoverable Items (`SoftDelete`). Erasing for good is a second step with a button and a question of its own, and only from there. The EWS client of the program refuses every other kind of deletion, every message that is not in the checked plan, and the quarantine mailbox. That holds for a quarantine of earlier incidents of this Windows account too, under every address of its mailbox. Incidents of another operator are not known here.
- Plans that were made by a version before alpha6 are never deleted from. Search again for a new plan.
- A request to delete is sent once. When its answer is lost, the program stops and looks before it goes on.
- Afterwards all mailboxes of the search are read again. "Removed" stands only for what the server has confirmed, and green only when nothing is left in any of the mailboxes that the search covered: those of the organization or of one organizational unit, with their archives, without the quarantine and public folders. Green speaks of every message of the plan, also of those that were held back, and not only of what the conditions find: a message with another subject, or one that its owner has moved to another mailbox, is looked for by its MessageId.

What is not there yet is switched off in the window and says so.

> [!CAUTION]
> **v1.4.0: do not press WhatIf in the Org-Wide Delete confirmation dialog, nor in the Show Script window it opens. It does not simulate, it runs the real deletion.**
>
> The button adds `-WhatIf` only to commands that do not start with `Get-` or `Test-`. The organization-wide command starts with `Get-Mailbox ... | Search-Mailbox ... -DeleteContent -Force`, so it runs without `-WhatIf`, for every mailbox, without the confirmation checkbox.
>
> - To see what would be affected, close the dialog and use **Estimate All**.
> - Do not use v1.4.0 for deletion in production. There is no fixed version. The old program is not in this tree any more, only under the tag `v1.4.0`.

## What it is going to be

A tool for the case "a phishing message has reached many mailboxes": find it in every mailbox of the organization, keep a copy in quarantine, remove it, and prove that it is gone. For Exchange Server 2019 and SE. The design is in [docs/design.md](docs/design.md), the decisions in [docs/decisions.md](docs/decisions.md) (both in Russian).

## What 2.0.0-alpha8 does

| Tab | Now |
|-----|-----|
| Incident | Finds a message in all mailboxes, or in those of one organizational unit, and lists to whom it was delivered. **Make plan** fixes what would be deleted, **Copy to quarantine** copies those messages and proves each copy, **Delete** moves them to Recoverable Items, and then all mailboxes are checked again. **Restore** puts them back, **Erase for good** takes them out of Recoverable Items, **Save report** writes down what was done, **Close incident** ends one that cannot become green. Shows the incidents that are not finished, and the finished ones on request |
| Mailbox | Finds messages in one mailbox and lists them with folder, time, sender, subject, size and attachments; the archive and Recoverable Items are named |
| Export, Cleanup, eDiscovery | The page of the later version, switched off |
| Audit | Shows the operator log, with the entries of 1.4.0; filters, details, export to CSV |
| Settings | Finds the address of EWS and checks it, or checks the one you type; **Check rights** shows what this account can do. Also saves the quarantine mailbox, how long a plan is valid, how old its search may be, how many mailboxes are checked at once and the shared log folder; what nothing uses yet says so |

The header with the connection, **Problems** and **Jobs** is the same on every tab.

- **Connection**: only through a remote session (Kerberos, `http://<server>/PowerShell/`), so that the roles of the operator apply. The Exchange snap-in is never loaded, not on an Exchange server either.
- **Operator log**: a CSV file with time, domain, operator, computer, action, target, result and details. Connecting, saving settings and every search are logged. If the entry cannot be written, the action is refused and the reason is shown.
- **EWS address**: found after Connect, first on the connected server, then under the names the directory gives. Another one can be typed. The logon goes only to that address, a redirect is not followed.
- **Certificate**: one that Windows does not trust is refused, with the reason. **Trust this certificate** accepts exactly this certificate for exactly this server; it is written to the operator log and can be taken back. There is no switch that turns the check off.
- **Mail**: of the mailboxes that are searched the program only reads. Its EWS client sends `GetFolder`, `FindFolder`, `FindItem`, `GetItem` and `ExportItems`, and refuses every other operation. `GetItem` asks for what proves a copy: MessageId, class, folder, search key and, of one message at a time, the content for its hash.
- **Writing**: `CreateFolder` and `UploadItems`, and only into the quarantine mailbox of Settings. The client itself compares each such request with the setting and refuses any other mailbox.
- **Deleting**: `DeleteItem` with `SoftDelete` and without cancellations of meetings, at most 100 messages of one mailbox at a time. The client itself reads the file of the plan and lets through only the ids in it, each for its mailbox and once.
- **Restoring**: `MoveItem`, only out of Recoverable Items of a mailbox of the plan into a folder of the same mailbox, only for messages that this incident has deleted, each once. The client itself reads the file of the plan and refuses the rest, above all the quarantine mailboxes. No operation copies a message into the mailbox of a user or changes one.
- **Erasing**: `DeleteItem` with `HardDelete`, only out of `Recoverable Items\Deletions` of a mailbox of the plan or its archive, never from a folder, only messages that this incident has deleted and that the client itself has seen there a moment ago, each once, never from a quarantine mailbox.
- **Check rights** opens the quarantine mailbox as a trial and says whether this account may write there. Nothing is written to find out.

## How it searches

- **What for**: a MessageId, or a sender and a subject (a part of each is enough), with a range of dates if wanted. Dates alone are refused, and so is text pasted around a MessageId. **Find similar** enters sender and subject of a message that was found: a message forwarded or redirected by a rule has another MessageId and is not found by the old one. The page says so beside the result.
- **Where**: before the search the page says how many mailboxes it covers, which server listed them and when. When that list was not read to its end, there is no search.
- **A mailbox counts as checked** only when two readings in a row have given the same folders and messages, with the archive and Recoverable Items: a message can move while it is read. All others are counted as "could not be checked", with the reason. "Not found" without this addition means that every mailbox of the list was read.
- **Exact or not**: a message whose MessageId only contains the one searched for is listed apart. Exchange shows only the first 255 characters of a MessageId; such a message is marked "not proven" until a plan is made: then its whole MessageId is read and compared.
- **Stop** works at any time. **Continue** and **Retry unchecked** read only the mailboxes that are not checked. A lost connection ends as a stopped search, never as "not found". Continue takes the mailboxes first that were not tried yet, then those tried least often.
- **Delivered to** comes from message tracking on every Exchange server. A server that does not answer is named and the list is marked INCOMPLETE. The search does not depend on it; it shows who got the message and does not have it any more. **Ask again** asks the servers without reading the mailboxes; what a server has told before stays until it answers again. With a sender, a subject or dates beside the MessageId the text is "not found with all conditions": tracking compares them in its own way.
- **Files**: also those of "With the message" have the mailboxes that were not read, with the reason. Times on the page are in the zone of this computer, named once beside the fields; in a file each time has its offset.
- Every search is in the operator log with its conditions, the number of mailboxes and the outcome (OK, INCOMPLETE, STOPPED or FAILED). Without the first entry it does not start. OK stands only where the page is not yellow.

## The plan

**Make plan** writes down what would be deleted: every message with its mailbox and folder, and of each mailbox its type, archive and hold. Nothing is deleted.

- Nothing comes in from a mailbox that was the quarantine of any incident on this computer, or from a folder of quarantine copies in another mailbox. Such messages are counted.
- Only exact messages come in. One that is only similar, or without an id, refuses the whole plan. Messages in Recoverable Items are counted and not in it. A message whose whole MessageId could not be read is held back, with the number.
- What Exchange did not tell of a mailbox is "not known", never "no". Holds of the whole organization are always "not known": the role of the operators does not show them.
- Entries in calendars are counted on their own. One comes in only when the meeting was called by the sender of the invitation that was found; others are held back and named, with both addresses. An invitation that was forged with the address of the real organizer cannot be told apart.
- The page is yellow when something may be left after all of this is deleted: mailboxes that could not be checked or were left out, messages or calendar entries that are held back, items that are not mail, or a list of mailboxes that may not be complete.
- The search must have begun less than 4 hours ago (Settings); its oldest part counts when it went on after a stop. A search that itself takes that long needs a higher limit. The page says when the search began.
- A plan never changes. Other ticks make a new plan with the next number, the old file stays.
- It is valid for 15 minutes (Settings). It is out of date earlier when the server, the EWS address, the operator, the computer, the quarantine mailbox or the conditions are others, when the computer or its clock was set anew, or when the file was changed. Then only **Search again** goes on.
- The SHA-256 of the file finds damage and an edited file. **It is not a signature**: someone who can write in the folder can also calculate a new one.
- **Not finished** lists the searches of earlier runs that were stopped or did not read every mailbox, their plans, and damaged incidents. Opening one asks no server. **Take off the list** deletes no file. An incident that is open in one window cannot be opened in a second one.

## The copy in the quarantine

**Copy to quarantine** copies every message of the plan into the quarantine mailbox. **This step deletes nothing**: the messages stay in the mailboxes as they are, not even marked as read.

- Before the start a window shows the number of messages, their size, the target, and each check with its result: the plan is unchanged, the quarantine is there and can be written to, it was not searched itself, its quota has room, how large the largest message is, and how many copies of the same messages earlier plans have left there. What the role of an operator does not show, such as the disk of the database, is "not known" and not taken as enough.
- A copy is **proven** when it is read back and its MessageId, search key, length and SHA-256 of the content are those of the message, and it lies in the folder of that message. The same message from three mailboxes makes three copies.
- Exchange adds one header line, `X-MS-Exchange-MessageSentRepresentingType: 1`, to the copy of an invitation, a cancelled meeting or an answer to one. Such a copy counts when all the rest is the same byte for byte, and it is marked "one header more".
- A copy that differs is named and **stays in the quarantine**. **Retry copy** makes another one, two at the most for a message.
- A message that was moved or deleted since the search is an outcome of its own, not an error.
- **Stop** and closing the window finish the message at hand. After a lost answer or a killed program the incident opens as Interrupted; **Continue** looks into the quarantine first, so it makes no second copy. **Check unknown** only looks. One copy that the server does not give back does not stop the others.
- At the end the program reads again what lies in the folders. A proven copy that is not there any more does not count, and anything else in them is named. When they could not be counted, or their number is another one, **Check copies** looks again.
- In the quarantine there is one folder for the plan, `INC-<year>-<number> plan <number> <beginning of its SHA-256>`, and in it one for each message.
- **Size of a message**: one that is larger than Exchange lets into the quarantine mailbox stays without a copy, and the page says so. Have an administrator set `MaxReceiveSize` and `MaxSendSize` of the quarantine mailbox to at least the size of the largest message; `Unlimited` there means the limit of the organization, which is often lower.
- The quarantine holds real malicious messages. Decide who may open it.

## The deletion

**Delete ... messages** moves the messages with a proven copy from their mailboxes to Recoverable Items. Those without one stay, and the page counts them.

- Before the start a window shows the number of messages and mailboxes, how many have no copy, what is on hold, whether and how long it can be undone, and how old the search and the copies are. Type the number to go on. When the search began longer ago than Settings allow, that is yellow: new mail is not in the plan. After 7 days a deletion does not begin any more.
- Nothing starts when the operator log or the journal of the incident cannot be written.
- One mailbox after the other. Right before a message goes, its copy is read from the quarantine and compared again, and then the message: same id, folder, MessageId and search key, and the same content when it was touched since the copy. Directly before the request all messages of the batch are looked at once more, and one that was changed in that moment stays. Between the check of a copy and the deletion are about 30 seconds at most, on a slow server never more than 120. What is not good any more stays, with its own reason, and the others go on.
- Nobody gets a cancellation of a meeting or a read receipt.
- **Stop** and closing the window finish the batch at hand. **Continue** asks for the remaining number and checks everything again.
- After a lost answer or a killed program the messages of that batch are "unknown". **Check unknown** looks for them in the mailbox and in Recoverable Items and deletes nothing. One that is still at its place counts as not deleted only at a second look five minutes later: the server may be late. One that lies in Recoverable Items is called "found in Recoverable Items", not removed, because the server has not confirmed that this program put it there.
- A mailbox on hold loses the message too, but the hold keeps a copy. The page says for how many.
- **Then all mailboxes of the search are searched again**, also those without a message in the plan, and those that have come since. The messages of the plan are also looked for by their MessageIds in all of them, up to 200 different ones, so a changed subject or a move to another mailbox does not hide one. The page says from when to when it was read. Green, "Removed: ... 0 left", needs all of this: every mailbox read whole, nothing left, no unknown outcome, no similar message, no mailbox left out. A deleted message that is in no part of its mailbox any more was purged, or brought back and moved to somebody else: it is looked for in all other mailboxes first. When that cannot be done, because its MessageId is missing, cut off or too short, or there are more than 200, the page is grey and says how many. **Check again** repeats it at any time.
- A message that came after the plan is named as new. It is not deleted: search again for a new plan.
- **Where the messages are**: in Recoverable Items of their mailboxes for as long as Exchange keeps deleted items, unless their owner purges them earlier, and as copies in the quarantine. The page says how many of them the last check has found there.
- **Messages that were held back** keep the page red as long as they are there. No plan of this program deletes them. Let the owner or an administrator remove a dangerous one and press **Check again**, or close the incident with a reason.
- A MessageId of less than five characters, such as `@`, is not searched: it would fit half of the mailboxes. The message is named. A deletion that the server has confirmed stays confirmed, so the page can still become green; when the message is not in its mailbox any more either, the page is grey, because it could not be looked for elsewhere.

## Restore

**Restore** puts messages that this incident has deleted back into the folders they came from. **Dangerous mail is then visible to its users again**, and the question before it says so.

What it can bring back:

- Messages whose deletion the server has confirmed and that still lie in `Recoverable Items\Deletions` of their mailbox, or of its archive. They come back with the same content, received time and read flag.
- Those only "found in Recoverable Items" too, but they are listed apart and have no tick: the server has not confirmed that this program deleted them.
- Into the folder of the plan, also when it was renamed or moved. When it is gone, into the Inbox; from an archive too, because an archive has no Inbox. The page and the report name the folder.

What it cannot bring back:

- A message that its owner or Exchange has purged, or whose retention time is over. The page names its copy in the quarantine. The program never uploads that copy into a mailbox: an administrator decides about it.
- A message whose content is not that of its proven copy any more. It stays where it is, with the reason.
- A message that its mailbox had twice, with the same MessageId and the same search key, as after copying it from one folder to another. Which of the two lies in Recoverable Items cannot be told, so neither is moved. The page names the copy in the quarantine.
- A message that another incident on this computer has deleted later: restore it there, the reason names the incident. **What was deleted from another computer or Windows account the program cannot know**; the question says so.
- A message that a damaged incident on this computer has in its plan: whether that one has deleted it later cannot be told. The others come back. When such a plan is missing, empty or changed, only the messages it still names are held back, and the question names the incident. Do not rename or empty the folders of incidents.
- A message the owner has put back already is not moved: "there already".

How it works:

- All confirmed messages have a tick at first; take away those that shall stay deleted. Type the number to go on. Enter alone does nothing.
- A request to move is sent once. After a lost answer, a killed program or **Stop** the page says "Restore interrupted". **Check unknown** looks for the messages and moves none, **Continue** asks for the rest.
- Afterwards each message is read in its folder. "Restored: 11 of 11" is said only when it is there once. The page is grey: a restored incident is never green again. It is yellow and stays in the list as long as something of the deletion is open: messages that this program did not delete (refused, moved by their owner, held back, without a copy), messages or unread mailboxes that the last check has found, or no check after the deletion at all. It says which and how many, and **Close incident** ends it with a reason. When every message of the plan is back, the whole deletion was taken back, and the page is grey.
- After a restore this plan deletes and checks nothing any more. To delete again, search again. The copies stay in the quarantine.
- Do not open the folder of an alpha7 with an older alpha: alpha6 takes a restore that was confirmed and not begun for a deletion that goes on.

## Erase for good

**Erase for good** takes messages that this incident has deleted out of Recoverable Items. **It cannot be undone**: Restore is not possible for them afterwards, and the only copy is the one in the quarantine. This is an alpha. Try it in a test organization first.

It is a second step. A message goes to Recoverable Items first, and only from there it can be erased. Nothing is ever erased from a folder.

When it is offered:

- After a check of all mailboxes that is not older than a search may be (Settings, 4 hours). Otherwise the button is off and says why, mostly "Press Check again first".
- A mailbox that this check could not read, or with a message of which nobody knows what became of it, is left out and named. The others are not held up.
- Not before **Check unknown** has looked for every message whose outcome is unknown, not in a closed incident, and not when the plan, the list of the copies or that of the last check was changed.
- Not for messages that were restored. After a restore the mailboxes cannot be checked again with this plan: the others can be erased only as long as the last check is fresh.
- A message only "found in Recoverable Items" is listed apart and has no tick: the server has not confirmed that this program deleted it.

What it does:

- A window shows what is erased, where the only copy is then, in how many mailboxes something stays, and what is not known. Type the number of messages to go on. Enter alone does nothing.
- Right before a message is erased it is found by its MessageId and search key, its content is compared with its copy, and the copy is read from the quarantine and compared again. Directly before the request the whole batch is looked at once more. Two that look the same, another content, a copy that is gone, changed or cannot be read, or a message that somebody has touched: it stays, with the reason.
- A message that a later incident on this computer has deleted is not erased here: it belongs to that one.
- A request is sent once. After a lost answer, a killed program or **Stop**, **Check unknown** looks and erases nothing, **Continue** asks for the rest.
- Afterwards each mailbox is read again. "Users can no longer recover 11 of 11 messages" is only said of what that reading has seen, and only of the mailbox the message was deleted from. A message counts as erased when the server has confirmed it and the reading does not find it. One that is gone without an answer of the server is counted apart.
- The messages that are left can still be restored, and all mailboxes can be checked again. This plan deletes nothing any more.

What stays:

- **A mailbox on hold or with single item recovery keeps a copy** where users do not see it, in `Purges` or `DiscoveryHolds`. Users cannot recover it, an administrator can, until the hold or the retention time ends. The program cannot take it away. The page says of how many messages, and is grey then: "Erased for good: 11 of 11. Copies of 4 stay for an administrator".
- **An invitation or an entry of a calendar may leave a copy also without a hold**: Exchange keeps versions of them in `Calendar Logging`. Users do not see it, an administrator does. The page counts it among the copies that stay.
- What Exchange did not say about a mailbox is "not known". A hold of the whole organization is never shown to the role of an operator. Backups and copies outside of Exchange are not known to this program either.
- A message that lay in Recoverable Items when the plan was made is not touched, even when it is the same one. The page says that users can recover it. **An identical message that the owner deleted after that counts as the same message**: the program cannot tell them apart. One such message is erased, of two none is.
- The quarantine. This version never cleans it.

The page is green, "Erased for good: 11 of 11", only when the deletion before it was green, all deleted messages were erased with an answer of the server, and nothing of them was found anywhere.

Do not open the folder of an alpha8 with an older alpha: it can only look at an incident with erased messages.

## Report and end

**Save report** writes one page (HTML) and one table (CSV) with the same name: conditions, scope, operator, server, times, the numbers of each step, what was not read, every message with its outcome, where the copies are, and the SHA-256 of the files. It is made from the journal and the files of the incident, not from the window. What they do not know is "not known". Subjects and addresses are written as plain text, so they are neither markup nor formulas, also where the semicolon divides the cells of a CSV. A mailbox with messages of the plan is listed as not proven clean until the last check has read it, and again after a restore. The content of messages is not in it. Both files are written, or none.

**Close incident** is for one that cannot become green, because a mailbox is gone or a message cannot be found any more. The operator types the reason. The page is grey and says who closed it, when, why, and what was open. Unknown messages have to be looked for with **Check unknown** first; those still unknown after that are named with their number. Closing deletes nothing and moves nothing. Only a restore opens the incident again.

## Logs

**Windows Event Log**: plans, confirmations, deletions, restores, erasings, checks and closed incidents are also written to the log Application, where an operator cannot change them. An administrator creates the source once on each computer; without it the page says "not written" and the work goes on:

```powershell
.\scripts\New-EventSource.ps1 -Apply
```

## Requirements

- Windows with a desktop, Windows PowerShell 5.1 (WPF does not work on Server Core)
- Exchange Server 2019 or SE, reachable over HTTP from this computer, in the same Active Directory forest or a trusted one
- An account with the roles `ApplicationImpersonation`, `View-Only Recipients` and `ExchangeReSearch Server List`, see below. The last one is created by a script and is for the list of Exchange servers; without it the program works and says that the list was not read

## Rights of the operators

`scripts/New-OperatorRoleGroup.ps1` creates the role group **ExchangeReSearch Operators** with the three roles and a management scope that you choose. The third role, **ExchangeReSearch Server List**, is created too: it is made from `View-Only Configuration` and has one command, `Get-ExchangeServer`. Run it as an administrator of Exchange. Without `-Apply` it only shows what it would do:

```powershell
.\scripts\New-OperatorRoleGroup.ps1 -Server ex01.contoso.com -OrganizationalUnit contoso.com/Staff -QuarantineMailbox quarantine@contoso.com -Member CONTOSO\anna
```

> [!WARNING]
> `ApplicationImpersonation` opens the **full content of every mailbox in the scope** to every member of the group, for reading and for changing, with any program that speaks EWS and not only with this one. Keep the scope and the group small.

- The scope is `-OrganizationalUnit`, `-RecipientFilter`, both, or `-WholeOrganization`, which has to be said. The quarantine mailbox must be in it: the copies are written with the same role, no other one is needed.
- The scope limits only `ApplicationImpersonation`. `View-Only Recipients` reads the properties of all mailboxes and `ExchangeReSearch Server List` the list of Exchange servers, both in the whole organization.
- The script lists the members of a group that exists and names those that you did not give with `-Member`: they can open every mailbox of the scope too.
- A second run changes nothing. A role, a group or a scope of the same name that is different is reported and left alone. One exception, and only with `-Apply`: a group of an earlier version has the whole role `View-Only Configuration`, which also contains `Retry-Queue`, `Resume-Queue` and `Set-ServerMonitor`, or no such role. The script names it, adds the small role and then takes the whole one away.
- To check the result, start the program as an operator, connect, enter the quarantine mailbox in Settings and press **Check rights**. Each missing right is named with what does not work without it.

## Start

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\ExchangeReSearch.ps1
```

Copy the whole folder, with `lib` and `gui`. Type the name of an Exchange server and press **Connect**. The environment variable `EXCHANGE_SERVER` fills in the name; otherwise it is the last server used.

Keys: `F5` reads again, `Ctrl+E` exports, `Ctrl+F` goes to the filter, `Escape` empties the filters.

## Files of the operator

All in `%APPDATA%\EXRESearcher`:

| File | |
|------|---|
| `settings.json` | Settings. Values of 1.4.0 that this version does not use stay in the file, and the Settings tab names them |
| `settings.json.bad` | Copy of a settings file that could not be read |
| `operator-log-2.csv` | The operator log of version 2 |
| `operator-log.csv`, `search-audit.csv` | Logs of 1.4.0, only read |
| `incidents\INC-<year>-<number>\` | One folder for each search on the tab Incident |

**A folder of an incident holds personal data**: the addresses of all mailboxes that were searched, and sender, subject, time, folder and MessageId of every message that was found. No text of a message and no attachment.

- `journal.jsonl` is what was done, one line for each step. `scope-*.jsonl` are the mailboxes, `search-*.jsonl` the results, `plan-*.jsonl` the plans, `copies-*.jsonl` the lists of the copies with their hashes, `verify-*.jsonl` what each check after a deletion has found, `cut-*.jsonl` the end of a journal that a power cut left unfinished, `incident.lock` marks an open incident.
- The rights are set when the folder is made: the operator, SYSTEM and the administrators of the computer. If somebody else has a right to it, the page names them.
- The program never deletes such a folder. To remove one, close the program and delete the folder `INC-...`; to remove all, delete `incidents`. The operator log stays. An exported list lies where you saved it.
- A damaged file is named. Such an incident stays in the list, can be looked at, and nothing is added to it. The same goes for a copy of a folder. Only a last line without its end, as after a power cut, is cut off when the incident is opened; it is kept in a file of its own.

## Tests

Pester 5, on Windows PowerShell 5.1 and on PowerShell 7 (there the tests that open a real window are skipped). Each file runs on its own, so they can run at the same time.

```powershell
Invoke-Pester -Path ./tests/
```

Much of the frame is copied from ExchangeRetry 0.11.2; each such file says so in its header.
