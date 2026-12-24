# ExchangeReSearch

Formerly EXRESearcher. The settings and the logs stay in `%APPDATA%\EXRESearcher`.

**Version 2 is in work. This is 2.0.0-alpha2: it does not search or delete yet.** It has the window, the connection, the settings with a check of EWS and of the rights, and the operator log. The code that finds messages is there and tested, but no page starts it yet. Everything that is not there yet is switched off in the window and says so.

> [!CAUTION]
> **v1.4.0: do not press WhatIf in the Org-Wide Delete confirmation dialog, nor in the Show Script window it opens. It does not simulate, it runs the real deletion.**
>
> The button adds `-WhatIf` only to commands that do not start with `Get-` or `Test-`. The organization-wide command starts with `Get-Mailbox ... | Search-Mailbox ... -DeleteContent -Force`, so it runs without `-WhatIf`, for every mailbox, without the confirmation checkbox.
>
> - To see what would be affected, close the dialog and use **Estimate All**.
> - Do not use v1.4.0 for deletion in production. There is no fixed version. The old program is not in this tree any more, only under the tag `v1.4.0`.

## What it is going to be

A tool for the case "a phishing message has reached many mailboxes": find it in every mailbox of the organization, keep a copy in quarantine, remove it, and prove that it is gone. For Exchange Server 2019 and SE. The design is in [docs/design.md](docs/design.md), the decisions in [docs/decisions.md](docs/decisions.md) (both in Russian).

## What 2.0.0-alpha2 does

| Tab | Now |
|-----|-----|
| Incident, Mailbox, Export, Cleanup, eDiscovery | The page of the later version, switched off |
| Audit | Shows the operator log, with the entries of 1.4.0; filters, details, export to CSV |
| Settings | Finds the address of EWS and checks it, or checks the one you type; **Check rights** shows what this account can do. Also saves the quarantine mailbox, how long a plan is valid, how many mailboxes are checked at once and the shared log folder; what nothing uses yet says so |

The header with the connection, **Problems** and **Jobs** is the same on every tab.

- **Connection**: only through a remote session (Kerberos, `http://<server>/PowerShell/`), so that the roles of the operator apply. The Exchange snap-in is never loaded, not on an Exchange server either.
- **Operator log**: a CSV file with time, domain, operator, computer, action, target, result and details. Connecting and saving settings are logged. If the entry cannot be written, the action is refused and the reason is shown.
- **EWS address**: found after Connect, first on the connected server, then under the names the directory gives. Another one can be typed. The logon goes only to that address, a redirect is not followed.
- **Certificate**: one that Windows does not trust is refused, with the reason. **Trust this certificate** accepts exactly this certificate for exactly this server; it is written to the operator log and can be taken back. There is no switch that turns the check off.
- **Mail**: the program can only read. Its EWS client sends `GetFolder`, `FindFolder` and `FindItem` and refuses every other operation. **Check rights** opens the quarantine mailbox as a trial; no page searches mail yet. The code that will search counts a mailbox as checked only when two readings in a row have given the same folders and messages: a message can move while it is read. A message whose MessageId only contains the one searched for is listed apart and will never be deleted.

## Requirements

- Windows with a desktop, Windows PowerShell 5.1 (WPF does not work on Server Core)
- Exchange Server 2019 or SE, reachable over HTTP from this computer, in the same Active Directory forest or a trusted one
- An account with the roles `ApplicationImpersonation`, `View-Only Recipients` and `View-Only Configuration`, see below. The last one is for the list of Exchange servers; without it the program works and says that the list was not read

## Rights of the operators

`scripts/New-OperatorRoleGroup.ps1` creates the role group **ExchangeReSearch Operators** with the three roles and a management scope that you choose. Run it as an administrator of Exchange. Without `-Apply` it only shows what it would do:

```powershell
.\scripts\New-OperatorRoleGroup.ps1 -Server ex01.contoso.com -OrganizationalUnit contoso.com/Staff -QuarantineMailbox quarantine@contoso.com -Member CONTOSO\anna
```

> [!WARNING]
> `ApplicationImpersonation` opens the **full content of every mailbox in the scope** to every member of the group, for reading and for changing, with any program that speaks EWS and not only with this one. Keep the scope and the group small.

- The scope is `-OrganizationalUnit`, `-RecipientFilter`, both, or `-WholeOrganization`, which has to be said. The quarantine mailbox must be in it.
- The scope limits only `ApplicationImpersonation`. `View-Only Recipients` reads the properties of all mailboxes and `View-Only Configuration` the settings of Exchange in the whole organization. Exchange also puts `Retry-Queue`, `Resume-Queue` and `Set-ServerMonitor` into the last one.
- The script lists the members of a group that exists and names those that you did not give with `-Member`: they can open every mailbox of the scope too.
- A second run changes nothing. A group or a scope of the same name that is different is reported and left alone. Only a group that lacks nothing but `View-Only Configuration`, as an earlier version created it, gets this role, and only with `-Apply`.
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
