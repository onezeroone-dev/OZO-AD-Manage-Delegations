# OZO AD Manage Delegations Change Log
|Date|Version|Comment|
|----|-------|-------|
|2026-Dec-09|1.0.0|Fixed: `-WhatIf` and `-Confirm` now work (earlier versions changed permissions even with `-WhatIf`); `ReadBitLockerRecovery` now works; permissions, identities, GPOs and DFS targets that don't exist are now rejected and reported; failures keep their error text; the default configuration file is `ozo-ad-manage-delegations.json`, as documented (the old default, `ad-create-delegations.json`, still works). Added: `-PassThru`; `DeleteChildUser` as an alias of `DeleteChildUsers`; unit tests. Changed: exits with code 1 on any failure; the example no longer grants control of the default domain policies. Removed: `DomainLeaveComputer`, which never worked.|
|2026-Sep-28|0.0.2|Documentation updates.|
|2026-Sep-27|0.0.1|Testing release.|
