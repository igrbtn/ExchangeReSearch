# ExchangeReSearch

Formerly EXRESearcher. The settings and the logs stay in `%APPDATA%\EXRESearcher`.

**Version 2 is in work. This is 2.0.0-alpha3: it finds messages and shows to whom they were delivered. It does not copy, move or delete anything yet.** Everything that is not there yet is switched off in the window and says so.

> [!CAUTION]
> **v1.4.0: do not press WhatIf in the Org-Wide Delete confirmation dialog, nor in the Show Script window it opens. It does not simulate, it runs the real deletion.**
>
> The button adds `-WhatIf` only to commands that do not start with `Get-` or `Test-`. The organization-wide command starts with `Get-Mailbox ... | Search-Mailbox ... -DeleteContent -Force`, so it runs without `-WhatIf`, for every mailbox, without the confirmation checkbox.
>
> - To see what would be affected, close the dialog and use **Estimate All**.
> - Do not use v1.4.0 for deletion in production. There is no fixed version. The old program is not in this tree any more, only under the tag `v1.4.0`.

## What it is going to be

A tool for the case "a phishing message has reached many mailboxes": find it in every mailbox of the organization, keep a copy in quarantine, remove it, and prove that it is gone. For Exchange Server 2019 and SE. The design is in [docs/design.md](docs/design.md), the decisions in [docs/decisions.md](docs/decisions.md) (both in Russian).

## What 2.0.0-alpha3 does

| Tab | Now |
|-----|-----|
| Incident | Finds a message in all mailboxes, or in those of one organizational unit, and lists to whom it was delivered. The steps after that are switched off |
| Mailbox | Finds messages in one mailbox and lists them with folder, time, sender, subject, size and attachments; the archive and Recoverable Items are named |
| Export, Cleanup, eDiscovery | The page of the later version, switched off |
| Audit | Shows the operator log, with the entries of 1.4.0; filters, details, export to CSV |
| Settings | Finds the address of EWS and checks it, or checks the one you type; **Check rights** shows what this account can do. Also saves the quarantine mailbox, how long a plan is valid, how many mailboxes are checked at once and the shared log folder; what nothing uses yet says so |

The header with the connection, **Problems** and **Jobs** is the same on every tab.

- **Connection**: only through a remote session (Kerberos, `http://<server>/PowerShell/`), so that the roles of the operator apply. The Exchange snap-in is never loaded, not on an Exchange server either.
- **Operator log**: a CSV file with time, domain, operator, computer, action, target, result and details. Connecting, saving settings and every search are logged. If the entry cannot be written, the action is refused and the reason is shown.
- **EWS address**: found after Connect, first on the connected server, then under the names the directory gives. Another one can be typed. The logon goes only to that address, a redirect is not followed.
- **Certificate**: one that Windows does not trust is refused, with the reason. **Trust this certificate** accepts exactly this certificate for exactly this server; it is written to the operator log and can be taken back. There is no switch that turns the check off.
- **Mail**: the program can only read. Its EWS client sends `GetFolder`, `FindFolder` and `FindItem` and refuses every other operation. **Check rights** opens the quarantine mailbox as a trial.

## How it searches

- **What for**: a MessageId, or a sender and a subject (a part of each is enough), with a range of dates if wanted. Dates alone are refused, and so is text pasted around a MessageId. **Find similar** enters sender and subject of a message that was found: a message forwarded or redirected by a rule has another MessageId.
- **Where**: before the search the page says how many mailboxes it covers, which server listed them and when. When that list was not read to its end, there is no search.
- **A mailbox counts as checked** only when two readings in a row have given the same folders and messages, with the archive and Recoverable Items: a message can move while it is read. All others are counted as "could not be checked", with the reason. "Not found" without this addition means that every mailbox of the list was read.
- **Exact or not**: a message whose MessageId only contains the one searched for is listed apart. Exchange shows only the first 255 characters of a MessageId; such a message is marked "not proven".
- **Stop** works at any time. **Continue** and **Retry unchecked** read only the mailboxes that are not checked. A lost connection ends as a stopped search, never as "not found". Continue takes the mailboxes first that were not tried yet, then those tried least often.
- **Delivered to** comes from message tracking on every Exchange server. A server that does not answer is named and the list is marked INCOMPLETE. The search does not depend on it; it shows who got the message and does not have it any more. **Ask again** asks the servers without reading the mailboxes; what a server has told before stays until it answers again. With a sender, a subject or dates beside the MessageId the text is "not found with all conditions": tracking compares them in its own way.
- **Files**: also those of "With the message" have the mailboxes that were not read, with the reason. Times on the page are in the zone of this computer, named once beside the fields; in a file each time has its offset.
- Every search is in the operator log with its conditions, the number of mailboxes and the outcome (OK, INCOMPLETE, STOPPED or FAILED). Without the first entry it does not start. OK stands only where the page is not yellow.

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

- The scope is `-OrganizationalUnit`, `-RecipientFilter`, both, or `-WholeOrganization`, which has to be said. The quarantine mailbox must be in it.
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

## Tests

Pester 5, on Windows PowerShell 5.1 and on PowerShell 7 (there the tests that open a real window are skipped). Each file runs on its own, so they can run at the same time.

```powershell
Invoke-Pester -Path ./tests/
```

Much of the frame is copied from ExchangeRetry 0.11.2; each such file says so in its header.
