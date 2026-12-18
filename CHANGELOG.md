# OZO AD Manage Delegations Change Log

|Date|Version|Comment|
|----|-------|-------|
|2026-Dec-16|1.0.1|Upgrading: requires OZO 1.10.0 or later and, new in this version, the OZOStrings module, version 1.5.0 or later. The script now uses `Test-OZOProcessScript` from OZO and `ConvertTo-OZOExcelLiteral` from OZOStrings in place of its own code for the same jobs.|
|2026-Dec-16|1.0.1|Changed: in the Excel report, text that starts with `=` is no longer written with an apostrophe in front of it; the cell now shows exactly the original text, as plain text. Text that starts with `+`, `-`, `@`, a tab, line feed, vertical tab, form feed, carriage return or space is now also written as plain text, so it is never run as a formula or turned into a number. The `-PassThru` objects, exit codes and log messages are unchanged.|
|2026-Dec-10|1.0.0|Upgrading: earlier versions changed permissions even with `-WhatIf`. If you ever used it, check what it granted; this version doesn't remove anything that an earlier one granted.|
|2026-Dec-10|1.0.0|Upgrading: the example in 0.0.1 and 0.0.2 gave a group control of the two default domain policies, which amounts to control of the domain. If you used it, remove that permission by hand.|
|2026-Dec-10|1.0.0|Upgrading: `EnableDisableComputers` and `EnableDisableUsers` now grant less: the right to change `userAccountControl`, which enables and disables accounts. Earlier versions granted the right to change all of an account's restrictions, which can be enough to take over a computer or a service account. This version doesn't remove that wider permission; if you granted it, remove it by hand. The README says how to find it.|
|2026-Dec-10|1.0.0|Upgrading: the script exits with code 1 if the configuration or the environment is invalid, any permission fails, or the report can't be written. Earlier versions reported failures only in the log or the report, so check any scheduled task or script that runs this one.|
|2026-Dec-10|1.0.0|Upgrading: the default configuration file is `ozo-ad-manage-delegations.json`, as documented. If it doesn't exist, the old default, `ad-create-delegations.json`, still works.|
|2026-Dec-10|1.0.0|Upgrading: requires Windows PowerShell 5.1, and DSACL 1.0.0, ImportExcel 7.8.10, OZO 1.9.1, OZOAD 1.1.1, OZOFiles 1.2.0 and OZOLogger 1.2.1 or later.|
|2026-Dec-10|1.0.0|Upgrading: a permission, identity, GPO or DFS target that doesn't exist is now reported as a failure. The only GPO permissions accepted are the four in the README; `None`, which removed a group's permission, no longer works.|
|2026-Dec-10|1.0.0|Added: `-PassThru`.|
|2026-Dec-10|1.0.0|Added: warnings about permissions on the root of the domain, in the Domain Controllers OU and on the two default domain policies, and about very broad groups and local accounts.|
|2026-Dec-10|1.0.0|Added: a warning when a DFS folder has no view permissions of its own, because the first one replaces those that it inherits and can hide the folder from everyone else.|
|2026-Dec-10|1.0.0|Added: a warning that lists the replication groups that a wildcard matches.|
|2026-Dec-10|1.0.0|Added: each permission is logged as soon as it's granted, so there's a record even if something stops the run.|
|2026-Dec-10|1.0.0|Added: a message when a group keeps a higher permission that it already has on a GPO, and a failure when a custom one stops `GpoRead` or `GpoEdit` from being granted. Earlier versions said that the permission was granted.|
|2026-Dec-10|1.0.0|Added: `DeleteChildUser` is accepted as another name for `DeleteChildUsers`.|
|2026-Dec-10|1.0.0|Changed: accounts found in Active Directory are passed to the GPO and DFS commands with the domain's name, so that a local account with the same name can't be used instead.|
|2026-Dec-10|1.0.0|Changed: if the report can't be written, the results are logged instead.|
|2026-Dec-10|1.0.0|Changed: the example is shorter, grants narrower permissions, and matches the example for OZO AD Manage Directory Objects. No group in it can change its own members or permissions, or those of another delegate group.|
|2026-Dec-10|1.0.0|Changed: the copyright and license notices name the copyright holder and say GPL-2.0-only. The license is still the GNU General Public License, version 2.|
|2026-Dec-10|1.0.0|Fixed: `-WhatIf` and `-Confirm` now work.|
|2026-Dec-10|1.0.0|Fixed: with `-Confirm` in a session that can't prompt, each permission fails and the script exits with code 1. An unexpected error also makes it exit with code 1.|
|2026-Dec-10|1.0.0|Fixed: `ReadBitLockerRecovery` now works.|
|2026-Dec-10|1.0.0|Fixed: failures keep their error text.|
|2026-Dec-10|1.0.0|Fixed: an OU whose name contains a comma, and an OU or identity whose distinguished name contains a slash, now work.|
|2026-Dec-10|1.0.0|Fixed: in Windows PowerShell 5.1, accented characters in a UTF-8 configuration file.|
|2026-Dec-10|1.0.0|Removed: `DomainLeaveComputer`, which never worked.|
|2026-Dec-10|1.0.0|Security: the README and the help now say what each permission really allows. Several allow more than earlier versions said: `DomainJoinComputer`, for example, can be enough to take over computers.|
|2026-Dec-10|1.0.0|Security: an invalid configuration file is reported without quoting it, and PowerShell's module logging no longer records its text, which may hold passwords.|
|2026-Dec-10|1.0.0|Security: the report's cells are never written as formulas or links.|
|2026-Sep-28|0.0.2|Documentation updates.|
|2026-Sep-27|0.0.1|Testing release.|
