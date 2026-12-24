# ExchangeReSearch

Formerly EXRESearcher. The settings and the logs stay in `%APPDATA%\EXRESearcher`.

**Version 2 is in work. This is 2.0.0-alpha2: it does not search or delete yet.** It is the frame of the new program: the window, the connection, the settings and the operator log. Everything that is not there yet is switched off in the window and says so.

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
| Settings | Saves the quarantine mailbox, how long a plan is valid, how many mailboxes are checked at once and the shared log folder. Nothing uses them yet, and the tab says so |

The header with the connection, **Problems** and **Jobs** is the same on every tab.

- **Connection**: only through a remote session (Kerberos, `http://<server>/PowerShell/`), so that the roles of the operator apply. The Exchange snap-in is never loaded, not on an Exchange server either.
- **Operator log**: a CSV file with time, domain, operator, computer, action, target, result and details. Connecting and saving settings are logged. If the entry cannot be written, the action is refused and the reason is shown.
- **Mail**: this version sends no command that reads, copies, deletes or changes mail.

## Requirements

- Windows with a desktop, Windows PowerShell 5.1 (WPF does not work on Server Core)
- Exchange Server 2019 or SE, reachable over HTTP from this computer, in the same Active Directory forest or a trusted one
- An account that may open a remote Exchange session. To show the list of servers it needs a role with `Get-ExchangeServer`, for example `View-Only Configuration`; without it the connection works and the list is reported as not read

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
