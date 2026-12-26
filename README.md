# ExchangeReSearch

English | [Русский](README.ru.md)

A window for one job: a phishing message has reached many mailboxes of your Exchange organization. Find it in all of them, keep a copy in a quarantine mailbox, delete it, and check that it is gone. For Exchange Server 2019 and SE on your own servers.

Version 2.0.0. Formerly EXRESearcher; the settings and logs are still in `%APPDATA%\EXRESearcher`.

> [!WARNING]
> **This program deletes mail, and what it has erased for good cannot be brought back.** It was tested in a lab on Exchange 2019 and Exchange SE with up to 200 mailboxes. It has never been used in production. Try it in a test organization first.

> [!CAUTION]
> **v1.4.0: do not press WhatIf in the Org-Wide Delete confirmation dialog, nor in the Show Script window it opens. It does not simulate, it runs the real deletion.**
>
> The button adds `-WhatIf` only to commands that do not start with `Get-` or `Test-`. The organization-wide command starts with `Get-Mailbox ... | Search-Mailbox ... -DeleteContent -Force`, so it runs without `-WhatIf`, for every mailbox, without the confirmation checkbox.
>
> - To see what would be affected, close the dialog and use **Estimate All**.
> - Do not use v1.4.0 for deletion in production. There is no fixed version of it. The old program is only under the tag `v1.4.0`.

**The [guide](docs/guide.md) explains everything step by step**: preparing, one incident from the message to the report, what to do when it stops, and removing the program.

## What it does

| Step | What happens |
|---|---|
| 1. Search | Finds the message by its MessageId, or by sender and subject, in every mailbox or in those of one organizational unit, with archives and Recoverable Items. Lists to whom it was delivered |
| 2. Plan | Writes down exactly which messages would be deleted. Nothing is deleted |
| 3. Copy | Copies each message into the quarantine mailbox, reads the copy back and compares it. Nothing is deleted |
| 4. Delete | Moves the messages with a proven copy to Recoverable Items, after you have typed their number |
| 5. Check | Searches all those mailboxes again and says what is left |
| Take back | **Restore** puts deleted messages back into their folders, while Exchange still keeps them |
| Erase | **Erase for good** takes them out of Recoverable Items. This cannot be undone |
| Report | One page (HTML) and one table (CSV) with every message and its outcome |

![The messages that were found](docs/img/1-found.png)

![The question before the deletion](docs/img/4-question.png)

![After the deletion and the check](docs/img/5-removed.png)

The tab Mailbox searches one mailbox, the tab Audit shows the operator log.

## What it does not do

- The tabs **Export**, **Cleanup** and **eDiscovery** are switched off and say so. Version 1.4.0 had functions of this kind; see the [changelog](CHANGELOG.md).
- It does not search public folders, and it does not search the text of messages.
- It does not block a sender and does not stop new mail. A message that arrives after the plan is named as new and needs a new search.
- It never deletes anything from the quarantine mailbox.
- It never puts a copy from the quarantine back into a mailbox.
- It does not work with Exchange Online.

## Limits and dangers

- **`ApplicationImpersonation` opens every mailbox of the scope.** Each member of the operators' role group can read and change the full content of all mailboxes in its scope, with any program that speaks EWS and not only with this one. Keep the scope and the group small.
- **Erase for good cannot be undone.** The only copy is then the one in the quarantine.
- **A user can take a deleted message back.** After Delete it lies in Recoverable Items of the mailbox, until Exchange removes it or you erase it.
- **After Restore the dangerous message is visible to its users again.** Restore works only while the message is still in Recoverable Items.
- **A mailbox on hold or with single item recovery keeps a copy** even after erasing. Users do not see it, an administrator does. Invitations and calendar entries may leave such a copy without a hold too.
- **The quarantine mailbox holds real malicious messages.** Decide who may open it.
- **The folders of incidents hold personal data**: addresses, senders, subjects, folders and times. The program never deletes them.
- **The program knows only the incidents of this Windows account on this computer.** What a colleague has deleted with another account or from another computer it cannot know.
- "Not found" is about the mailboxes the page names. One that could not be read is counted and named, never taken for clean.

What protects you: only messages of the plan are deleted, each by its own id, only with a copy that was compared again right before, and only after you have typed the number. A request to delete is sent once; when its answer is lost, the program stops and looks before it goes on. Green, "Removed", needs an answer about every message of the plan and every mailbox of the search. What is not known is called "not known". All limits are listed in the [guide](docs/guide.md#6-what-is-not-known-or-not-done).

## Requirements

- Windows with a desktop and Windows PowerShell 5.1. Server Core cannot open the window
- Exchange Server 2019 or SE, reached over HTTP (remote PowerShell) and HTTPS (EWS) from this computer, in the same Active Directory forest or a trusted one
- A quarantine mailbox
- An account with three roles: `ApplicationImpersonation` with a limited scope, `View-Only Recipients` (it also reads the message tracking logs of the whole organization) and `ExchangeReSearch Server List`. A script creates the role group. Do not work with an administrator of Exchange

## Start

Download version 2.0.0 under **Releases** (**Source code (zip)**), unpack the whole folder, and let an administrator prepare Exchange once, as in [part 1 of the guide](docs/guide.md#1-preparing-by-the-administrator). Then:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\ExchangeReSearch.ps1
```

Type the name of an Exchange server and press **Connect**. In **Settings** enter the quarantine mailbox, press **Save** and **Check rights**.

## More

- [Guide](docs/guide.md)
- [Changelog](CHANGELOG.md)
- Design, decisions and lab results, in Russian: [design](docs/design.md), [decisions](docs/decisions.md), [lab facts](docs/lab-facts.md)

Tests: Pester 5, on Windows PowerShell 5.1 and on PowerShell 7, where the tests that open a real window are skipped.

```powershell
Invoke-Pester -Path ./tests/
```

Much of the frame of the window is copied from ExchangeRetry 0.11.2; each such file says so in its header.
