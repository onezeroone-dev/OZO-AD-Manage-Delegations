# OZO AD Manage Delegations: onboarding plan (variant 1)

Status: **Done** 2026-12-10. M1 to M5 finished, v1.0.0 released; later work is in STATUS.md.

Author: Pshelly, 2026-12-04.

This script grants AD, GPO and DFS permissions from a JSON file. It changes
security descriptors in a live domain, so this plan puts a security review
next to the code review and keeps every live run in the AD lab. Existing JSON
configurations and the `-Configuration` and `-OutDir` parameters must keep
working (global backwards-compatibility rule).

## 1. Read and understand the project (M1)

Read in this order:

1. `README.md`: the permission catalogue is the contract.
2. `ozo-ad-manage-delegations-EXAMPLE.json` and the
   [One Zero One Unified AD JSON Schema](https://onezeroone.dev/ozo-unified-ad-json-schema/):
   which keys are read, and which are ignored (for example `Description`).
3. `ozo-ad-manage-delegations.ps1`: `Main` first (validation, dispatch,
   report), then `OUDelegation` and its 22 permission methods, then the GPO,
   DFSN root, DFSN folder and DFSR classes.
4. The [DSACL docs](https://github.com/SimonWahlin/DSACL/blob/master/docs) for
   every `Add-DSACL*` cmdlet used, and Microsoft's docs for `Set-GPPermission`,
   `Set-DfsnRoot`, `Grant-DfsnAccess` and `Grant-DfsrDelegation`.
5. The OZO helpers: `New-OZOLogger`, `Test-OZOPath`, `Get-OZO8601Date`,
   `New-OZOADGuidMap`, `New-OZOADExtendedRightsMap`.

Questions to answer and record in KNOWLEDGE.md:

- Exactly which ACEs does each permission name write (rights, object type,
  inherited object type, inheritance)? Build a table; it becomes test data.
- Do the DSACL cmdlets support `-WhatIf`, and does `$WhatIfPreference` reach
  cmdlets called from class methods?
- Does `Get-ADObject -Filter {SamAccountName -eq $this.Identity}` work at all?
- Are ACEs added twice when the script is re-run (idempotency)?
- What should happen to identities with spaces such as "All DFS Delegates":
  are these `sAMAccountName` values or display names?
- Which version is on the PowerShell Gallery (the script says 0.0.2)?

## 2. Initial code review by Pshelly (M2)

Scope: the script, its help, `PSScriptInfo` and the example JSON. Not DSACL or
the OZO modules (issues there go in an "outside scope" list).

What I'll run: `Invoke-ScriptAnalyzer -Path . -Recurse` (baseline 2026-12-04:
9 Information findings, trailing whitespace only), the parser on 5.1 and 7,
and `Test-ScriptFileInfo`. PSScriptAnalyzer misses most class logic, so the
manual review carries the weight: `ShouldProcess` and `ConfirmImpact`,
terminating versus non-terminating errors, the comparison and `-Match` traps,
`$null` handling, AD filter syntax, idempotency, exit codes, and performance
(schema maps rebuilt per combination).

Findings from the first read, to confirm:

**Must fix**

- `ozo-ad-manage-delegations.ps1:43`: `SupportsShouldProcess` but no
  `ShouldProcess` call anywhere. A script that grants Full Control must honour
  `-WhatIf` and `-Confirm`, with `ConfirmImpact = 'High'`. Until then,
  `-WhatIf` is a false promise.
- `ozo-ad-manage-delegations.ps1:756`: `DelegatDN` typo; `ReadBitLockerRecovery`
  can never succeed.
- `ozo-ad-manage-delegations.ps1:409,872`: permission validation can't fail
  (collection `-Match` compared to `$false`); unknown GPO permission names go
  straight to `Set-GPPermission`.
- `Get-ADObject -Filter {SamAccountName -eq $this.Identity}` (lines 389, 857,
  955, 1040, 1123): property access inside an AD filter, and "not found" isn't
  treated as an error in the GPO/DFS validators. Fix: copy to a local
  variable and use a string filter, and check for `$null`.
- The script always exits 0, so automation can't tell a partial failure.

**Should fix**

- Default configuration name (line 44) disagrees with the README.
- `New-OZOADGuidMap` and `New-OZOADExtendedRightsMap` built once per
  combination (line 330); build once in `Main` and pass in.
- The five near-identical report blocks (lines 250-262) and the near-identical
  permission methods could be table-driven, which also makes them testable.
- `SetGPOPermission` swallows the error text (line 891).
- `.SYNOPSIS` is "See description."; no `.EXAMPLE` in the help.
- No `Set-StrictMode`; no `#Requires -Version`.

**Consider**

- An opt-in `-Remove` or reconcile mode, if "Manage" should mean more than
  "grant". Ask the human first.
- Writing the result objects to the pipeline (opt-in `-PassThru`) as well as
  Excel.

## 3. Comments and documentation pass with Commela (M3)

Commela should look at:

- Comments against the OZO house style; several typos ("Permissiont",
  "Permissiosn", "Permisssions"), and method comments that don't match the
  method (line 427 says "CreateChildUsers" above `CreateChildComputers`).
- Help: default configuration name, `.SYNOPSIS`, a runnable `.EXAMPLE`, and a
  clear warning that the script changes AD permissions.
- README: "tesults", the `DeleteChildUser` row, the example link pointing at a
  lowercase repo URL, the empty "JSON Configuration Definition" section, what
  each permission actually grants, and a credits section.
- `GPOPermissions` descriptions still read "placeholder" (lines 805, 807).

## 4. Automated test suite (M4)

**CRITICAL finding: there is no automated test suite.** Per the global
testing standard this stays with the critical findings until fixed.

Proposed Pester 5+ suite (Pester 6.2.0 is on the workstation):

- `tests/Unit/`: runs anywhere. Stub and `Mock` `Get-ADObject`, `Get-Acl`,
  `Get-GPO`, `Set-GPPermission`, `Get-DfsnRoot`, `Set-DfsnRoot`,
  `Grant-DfsnAccess`, `Grant-DfsrDelegation`, every `Add-DSACL*` cmdlet,
  `Export-Excel` and the OZO helpers (ActiveDirectory, DSACL and ImportExcel
  aren't installed on `ZA-XPS-8940`, and RSAT's GroupPolicy and DFS modules
  are presumed absent too). Cases:
  - each permission name calls the right DSACL cmdlet with the right
    arguments (table-driven from the M1 ACE table);
  - `-WhatIf` makes no change calls (`Should -Invoke ... -Times 0`);
  - unknown permission, empty OU, missing identity, unknown GPO and missing
    DFS path are each reported and not applied;
  - bad JSON and a missing configuration file;
  - the configuration's cross product creates the right number of objects;
  - report sheets and the unwritable-`OutDir` fallback.
- Each must-fix bug gets a test that fails on the current code first.
- `tests/Lab/` tagged `Lab`: apply a small configuration in the human's AD lab
  (`~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`), then read the ACLs back
  with `Get-Acl "AD:..."` and compare; re-run to check idempotency. Excluded
  by default. The lab DC has no DFS roles yet; adding them is allowed (the lab
  is disposable) but should be recorded in the lab write-up. Not started for
  this onboarding.

## Teammates

- **PaulBlart** (security review, after M2): this tool's whole job is
  granting privilege. He should review least privilege in the permission
  catalogue (Full Control, `GpoEditDeleteModifySecurity`, DFSN root admin),
  the example configuration granting edit rights on the Default Domain
  Controllers Policy, the lack of a dry run, and the third-party DSACL module
  as supply chain.
- **Linny**: how delegations should be structured in a real domain (tiering,
  OU design, DFS administration) and whether the example reflects good
  practice; also adding DFS roles to the lab DC for the lab tests.
- **Commela**: M3.
- **Contesta**: runs and audits the suite once it's meant to be complete.
