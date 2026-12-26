# Changelog

## 2.0.0

The program was written anew. Nothing of the code of 1.4.0 is left. It was tested in a lab on Exchange 2019 and Exchange SE with up to 200 mailboxes, never in production.

### Warning about 1.4.0

**Do not press WhatIf in the Org-Wide Delete confirmation dialog of 1.4.0, nor in the Show Script window it opens. It runs the real deletion, for every mailbox.** There is no fixed version of 1.4.0. It is only under the tag `v1.4.0`.

### New

- The name is ExchangeReSearch, and the program starts with `ExchangeReSearch.ps1`. The folder `%APPDATA%\EXRESearcher` keeps its name.
- A new window (WPF) with the tabs Incident, Mailbox and Audit, and Settings. Lists of what could not be read (Problems) and of what runs (Jobs).
- **Incident** goes from the search to the report in steps: search, plan, copy to quarantine, delete, check, report. Every step is written to a journal before it is done, so an incident can go on after the program was closed.
- The search reads the mailboxes through EWS, by MessageId or by sender and subject, with archives and Recoverable Items. Each mailbox is counted as checked, or named with the reason why not.
- **Delivered to**: message tracking of all servers beside the search.
- Only messages of a plan are deleted, by their own id. Before that, each has a copy in the quarantine mailbox that was read back and compared.
- After the deletion all mailboxes of the incident are searched again.
- **Restore** puts deleted messages back while Exchange still keeps them.
- **Erase for good** takes messages this program has deleted out of Recoverable Items.
- A report as a page (HTML) and a table (CSV).
- **Mailbox**: the same search in one mailbox.
- `scripts/New-OperatorRoleGroup.ps1` creates a role group with only the rights an operator needs, for a limited scope. `scripts/New-EventSource.ps1` creates the source for the Windows Event Log.
- A new operator log, `operator-log-2.csv`. The logs of 1.4.0 are shown on the tab Audit and never written.

### Changed

- The program connects to Exchange only through remote PowerShell with the roles of the operator. It never loads the snap-in, which goes past the roles.
- Settings of 1.4.0 are opened. Values that are not used any more stay in the file.
- The rights are others: `ApplicationImpersonation` with a scope, `View-Only Recipients` and `ExchangeReSearch Server List`, in place of `Mailbox Search`, `Discovery Management` and `Mailbox Import Export`.

### Gone

- **Org-Wide Delete** with `Search-Mailbox -DeleteContent`, and its button WhatIf. The tab Incident is there in its place.
- **Mailbox Search** with free conditions (KQL): keywords, recipient, attachment name, size. The preview of messages, and deleting from the search. Now a search is by MessageId, sender, subject and dates.
- **Copy to Mailbox.** The tab Export is there, but switched off.
- **eDiscovery**: creating and removing searches. The tab is there, but switched off.
- **Folder Cleanup**: deleting by folder, purging the dumpster, duplicates, backup and delete. The tab Cleanup is there, but switched off.
- **Mailboxes**: the list of mailboxes with statistics.
- Finding a server and connecting by itself when started from the Exchange Management Shell. Now the operator types the server and presses Connect.
