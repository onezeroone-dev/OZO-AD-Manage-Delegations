# Status: resume here

Last handoff: 2026-12-09

**1.0.0 is built on `development`** (Pshelly): the must-fix and should-fix
items in the plan and [DECISIONS.md](DECISIONS.md) D2. Unit tests:
**111/111 on PowerShell 7 and 5.1**, PSScriptAnalyzer clean. The grants and
`-WhatIf` are **proven on the lab DC** ([KNOWLEDGE.md](KNOWLEDGE.md), "Lab
run"), but the run found an exit-code bug (step 1). Not yet reviewed by
PaulBlart, Commela, Lawra or Contesta.

## Blocker

None, but **don't release before step 1**.

## Next steps

1. **Fix: failed rows still exit 0 under `powershell.exe -File`.** Verified in
   the lab: 4 failed rows, exit 0. Cause (Verified by Pshelly in Directory
   Objects): `exit 1` becomes 0 when `#Requires` loads ImportExcel. Port the
   fix from `../OZO-AD-Manage-Directory-Objects/ozo-ad-manage-directory-objects.ps1`
   near line 889 (`$Host.SetShouldExit(1)`, with its conditions) to
   `ozo-ad-manage-delegations.ps1` line 944. The current tests miss it: the
   fake ImportExcel must call a function while it loads, as the real one
   does. Failing test first, then rerun the lab's `bl.json` case.
2. **PaulBlart (required: this script grants privilege):** see "For
   PaulBlart" in KNOWLEDGE.md, starting with the Account Restrictions finding.
3. **Example JSON errors (ours, fix with Pshelly):** seven entries use the
   misspelt "Admninistration Servers Delegates", including other departments'
   OUs; each "Service Accounts/<dept>" entry targets the People OU and group;
   the DFSN folder example names a root. OZO Lab's configuration probably has
   some of the same (see the global project's STATUS).
4. Commela (README needs a prominent "this changes who controls your domain;
   use `-WhatIf` first" warning; credits), then Lawra (DSACL's licence:
   `Tests/Support/OZOFakes.psm1` retypes its parameter names).
5. Contesta: audit and official run, once the editing is finished.
6. The human: `merge-release`, publish (the Gallery still has 0.0.1).

## Done but unverified

- Not run live: each OU permission's ACE against 0.0.2's (the calls are
  pinned identical in tests), `-Confirm`, the report's contents, DFSN folders
  and DFSR (no such roles in the lab), PowerShell 7, the old-name fallback.

## Open questions

- The human: GPO permission `None` (undocumented; it *removes* access) used
  to pass through and is now rejected. Agreed?
- The human: `Set-GPPermission` doesn't lower a higher existing level, yet
  the row says Granted (as in 0.0.2). Leave, or say so in the message?
- Accented names in BOM-less UTF-8 JSON (see Directory Objects' STATUS).
