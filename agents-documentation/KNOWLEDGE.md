# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

## Environment and commands

- **Unit tests** (no domain or RSAT, unelevated), from the repo root: `pwsh -NoProfile -File .\Tests\Invoke-UnitTests.ps1` and `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1`. They read the help, so a help edit needs a run. `OZO_TEST_SCRIPT=<path>` tests another copy of the script. **Verified** 2026-12-09.
- **Unit tests, 1.0.1** (2026-12-16): 291 passed, 9 skipped (ImportExcel not installed) on 7.6.11 and 5.1.26100, Pester 6.2.0; `ImportExcel.Tests.ps1` passes 9 of 9 with ImportExcel 7.8.10 on PSModulePath on both (a scratch copy, not installed). **Verified**. **Needs the development copies of OZO and OZOStrings** beside this repo (`..\OZO-PowerShell-Module`, `..\OZOStrings-PowerShell-Module`, on `development`) or in `$env:OZO_DEV_MODULE_ROOT`: `New-OZOTestModules` copies `Test-OZOProcessScript` and `ConvertTo-OZOExcelLiteral` from them, unchanged, into the fake OZO and OZOStrings modules, and throws if a copy is missing or older than the script's `#Requires`. The fake `Export-Excel` now records cells as ImportExcel 7.8.10 writes them, plus `Data.Literals`, the texts of cells passed as objects (StringBuilders), so the `+ - @`, tab and CR guard tests can fail; against 1.0.0, all 9 new behavioural tests fail. A carriage return comes back from a real .xlsx as a line feed (XML normalisation); the cell is still text. **Verified**.
- Lint: `Invoke-ScriptAnalyzer -Path . -Recurse`. On 2026-12-04 (PSScriptAnalyzer 1.25.0, PowerShell 7.6.10): 9 findings, all `PSAvoidTrailingWhitespace` (Information). **Verified**. It sees little inside classes, where all logic lives. **Inferred**.
- Parses cleanly in PowerShell 7.6.10. **Verified** (2026-12-04).
- On `ZA-XPS-8940` (2026-12-04): OZO 1.7.0, OZOAD 1.0.0, OZOFiles 1.1.0, OZOLogger 1.1.0, Pester 6.2.0 and PSScriptAnalyzer 1.25.0 are installed; **ActiveDirectory, GroupPolicy, DFSN, DFSR, DSACL and ImportExcel are not**. Unit tests must stub them. **Verified** for ActiveDirectory, DSACL and ImportExcel (`Get-Module -ListAvailable` didn't find them); GroupPolicy, DFSN and DFSR weren't queried and are **Inferred** absent because RSAT isn't installed.
- Live runs belong in the human's AD lab (`~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`), never on a production domain during development. **Inferred**.

## Architecture and key facts

- One file, 1152 lines, `PSScriptInfo` version 0.0.2. Classes: `Main` (validation, dispatch, report), `OUDelegation`, `GPOPermissions`, `DFSNRootPermissions`, `DFSNFolderPermissions`, `DFSRPermissions`. Each permission object does its work in its constructor and records `Validates`, `Success` and `Messages`. **Verified** (read 2026-12-04).
- Configuration keys used: `ADOUDelegations` (OUs × Identities × Permissions), `ADGPOPermissions` (GPONames × GroupNames × Permissions), `ADDFSNRootPermissions`, `ADDFSNFolderPermissions`, `ADDFSRPermissions` (paths/groups × Identities). Every combination becomes one object. **Verified**.
- OU delegations are written with the third-party **DSACL** module (`Add-DSACLCreateChild`, `Add-DSACLFullControl`, `Add-DSACLCustom` and others). GPO permissions use `Set-GPPermission`; DFSN roots use `Set-DfsnRoot -GrantAdminAccounts`; DFSN folders `Grant-DfsnAccess`; DFSR `Grant-DfsrDelegation`. **Verified**.
- The script only **adds** permissions; nothing removes or reconciles them. **Verified**.
- Report: one Excel workbook with a sheet per permission type, written to `OutDir` or, if that isn't writable, the current directory. **Verified**.

## Pitfalls in 0.0.2

All fixed or settled in 1.0.0 (DECISIONS.md D2), apart from the
`-Filter {... $this.Identity}` entry, which the lab disproved: it works.

- `SupportsShouldProcess` is declared (line 43) but `ShouldProcess` is never called. **Verified** by reading. Whether `-WhatIf` reaches the DSACL, GroupPolicy and DFS cmdlets from inside class methods is a **Hypothesis**; until proven, assume `-WhatIf` changes AD for real.
- Default `-Configuration` is `ad-create-delegations.json` (line 44 and help, line 25) but the README says `ozo-ad-manage-delegations.json`. **Verified**.
- `ReadBitLockerRecovery` splats `DelegatDN` (typo, line 756), so `Add-DSACLCustom` gets an unknown parameter and the delegation always fails. **Verified** by reading; the failure itself is **Inferred**.
- Permission validation (`$this.Permissions.PSObject.Properties -Match $this.Permission` then `-eq $false`, lines 409 and 872) filters a collection with a regex and compares the result to `$false`; it can't produce `$false`, so the check never rejects anything. In `OUDelegation`, `Permissions` is a hashtable typed as `[PSCustomObject]`, so its properties aren't the permission names anyway. The `Switch` default catches unknown OU permissions; unknown GPO permissions reach `Set-GPPermission`. **Inferred** from PowerShell comparison rules; needs a test.
- Identity lookup `Get-ADObject -Filter {SamAccountName -eq $this.Identity}` (lines 389, 857, 955, 1040, 1123). **Hypothesis**: the AD filter parser doesn't evaluate property access on a variable (`$this.Identity`), so lookups fail or match nothing. Also, `Get-ADObject -Filter` returning nothing doesn't throw, so the GPO and DFS validators accept identities that don't exist. Test in the lab.
- `New-OZOADGuidMap` and `New-OZOADExtendedRightsMap` run once per OU × identity × permission (line 330), each reading the AD schema. **Inferred** to be slow on large configurations.
- README permission table says `DeleteChildUser`; code uses `DeleteChildUsers`. Code also has `DomainLeaveComputer` in its description table with no handler. **Verified**.

## Developed expertise

- Edit rights on a GPO linked to domain controllers (the example grants `GpoEditDeleteModifySecurity` on "Default Domain Controllers Policy" and "Default Domain Policy" to "All GPO Delegates") are equivalent to Domain Admin: whoever edits it can run code on every DC. **Inferred** from standard AD tiering guidance; for PaulBlart and Linny to confirm.
- `Set-DfsnRoot -GrantAdminAccounts` grants **administration** of the namespace, which is more than the README's "grant access". **Inferred** from the cmdlet name; check the docs.

## Lab run (2026-12-09, Verified on the lab DC, Windows PowerShell 5.1)

After Directory Objects 1.0.0 populated the domain. "ACEs" counts explicit
ACEs on every OU except `Sales, EMEA`, which `Get-Acl "AD:..."` can't open.

| Run | Exit | Rows | ACEs | GPO permissions |
|---|---|---|---|---|
| Before | | | 445 | |
| OZO Lab configuration, `-WhatIf` | 0 | 88 WhatIf | 445, no report | 140 |
| The same, for real | 0 | 88 Granted | 478 | 187 |
| The same again | 0 | 88 Granted | 478 (no duplicates) | 187 |
| Edge cases | **0 (bug, fixed since)** | 5 Granted, 4 Failed | 480 | 188 |

- `ReadBitLockerRecovery` now writes ReadProperty + ExtendedRight, inherited
  type `ea715d30-...` = this schema's msFVE-RecoveryInformation.
- Rejected with clear messages: unknown permission, identity, GPO, DFS root.
  `CONTOSOGroup` and `Authenticated Users` work for GPOs.
- An OU whose name contains a comma failed here; fixed, see "Lab run 2".

## For PaulBlart

- The Account Restrictions property set, which `DomainJoinComputer` grants,
  includes `msDS-AllowedToActOnBehalfOfOtherIdentity`. **Verified** in the
  lab's schema. `EnableDisable*` no longer grant the set (D5).
- GPO and DFS identities not found in AD are accepted if they translate to a
  SID (so `Authenticated Users` keeps working).
- `ReadBitLockerRecovery` uses an empty ObjectType: all extended rights, on
  recovery objects only.
- `"DFSRGroups":["*"]` may match every group. **Hypothesis.**
- If the Excel write fails, what was granted is recorded only by `-PassThru`
  or the console.

## Lab run 2 (2026-12-09, Verified on the lab DC, 5.1)

- Failed rows now exit 1 with the real ImportExcel and `powershell.exe -File`.
- The OZO Lab configuration, rerun: 519 explicit ACEs and 193 GPO permissions
  before and after, so nothing is duplicated. `CONTOSO\name` matches the bare
  name.
- OUs named `Sales, T101` and `A/B T101`, and a group named `T101 H/K`: granted.
  AD returns `/` unescaped in a DN; DSACL's path needs it escaped.
- The warnings reach the event log under `-WhatIf`. Malformed JSON leaves no
  marker in the event logs.
- PowerShell 7 can't run the script: `#Requires` can't find GroupPolicy there.

## DFS, live (Linny, 2026-12-09, Verified)

The DC already had the DFS roles. All three DFS sections work, accept
`DOMAIN\sAMAccountName` and can be repeated; a DFSR wildcard granted on both
matching groups. `Set-DfsnRoot -GrantAdminAccounts` adds to the list.

- **The first `Grant-DfsnAccess` on a folder protects its ACL and drops the
  inherited view permissions.** With access-based enumeration on, now or
  later, everyone not listed stops seeing the folder, though they can still
  open it by path. Listing `Authenticated Users` keeps it visible.
- To undo: `Remove-DfsnAccess`. `Revoke-DfsnAccess` writes a DENY instead.
- **Moving an object** needs delete on the old OU, create on the new one, and
  write on both `name` and the RDN attribute (`cn` or `ou`).

## Mutants (Pshelly, 2026-12-09)

Killed unless marked "equivalent", which survive because they change nothing.

- **Exit:** X1-X9 (SetShouldExit missing or 0; its conditions; no `exit 1`;
  argument matching); X5 (case) equivalent.
- **Encoding:** E1-E6. **OU check:** O1-O5. **Example:** J1-J7.
- **Secrets:** S1, S2, S4; S3 equivalent. **Audit:** A1-A8. **Report:** F1-F4.
- **Warnings:** W1, W3-W21; W2 equivalent. **Check = grant:** C1-C5.
- **DFSR:** D1-D3, D5; D4 equivalent.

## Contesta's audit (2026-12-09): green and sound, 242/242

Killed: R-ALL22 (rights of all 22 permissions), R2-Bit-inherit,
R2-noinherit; V1-V9, V11 (checks ignored; V2 ambiguous identity); W1-W10
(`-WhatIf`, declined prompts, arguments dropped); E1, E2, E4-E8, E9, E10
(check = grant); B-Everyone, B2-B7, B-OTHER6 (warnings); X1-X8 (exit codes);
P1, P3-P13, P15 (results, secrets, paths); N7 (report file check).
Survived, low: P2 (several messages in one logged result), P14 ("please see"
log line), P16 (console table). Equivalent: R2-clone, V10, V12, E3, B1. P3
dies only on 5.1. An unexpected error exits 1 with the real ImportExcel.

## Lab run 3 (2026-12-09, Verified on the lab DC, 5.1)

- **`EnableDisable*`:** holders can enable and disable, and set PASSWD_NOTREQD,
  reversible encryption, DONT_EXPIRE_PASSWORD, SMARTCARD_REQUIRED,
  NOT_DELEGATED, USE_DES_KEY_ONLY and DONT_REQ_PREAUTH. Denied:
  TRUSTED_FOR_DELEGATION, TRUSTED_TO_AUTH, the RBCD attribute, accountExpires,
  SPNs, password reset and the other object class.
- **Log:** 10 grants, 10 events (ID 1000); none with `-WhatIf`.
- **GPO levels:** the kept-level message works with `-WhatIf` too. GpoApply is
  separate from editing. With GpoCustom, `Set-GPPermission` silently does
  nothing for GpoRead and GpoEdit (now Failed, exit 1), adds GpoApply beside
  it, and replaces it for GpoEditDeleteModifySecurity. Once the group also has
  GpoApply, GpoRead counts as kept (true: GpoApply includes reading), so a
  rerun's GpoRead row can change from Failed to Granted.
- **Examples in order:** Directory Objects 39/39, this one 10/13 (only the DFS
  rows, whose targets don't exist); a rerun duplicates nothing.

## Contesta's rerun (2026-12-09, third session): green and sound, 277/277

Killed: N1-N6, N8-N10 (`EnableDisable*` rights, inheritance, GUIDs); G1-G9,
G11-G14 (grant log: missing, under `-WhatIf`, console, failure, level); P1-P6,
P8-P17, P19, P20 (GPO levels, SID and denied filters, custom, messages);
J1-J6, S1 (example edits); L1-L8 (leak test weakened). Survived at first, then
given tests: N7 (missing schema name under `-WhatIf`), P18 (wrong GPO read),
P21 (custom beside GpoApply). Survived, low: G10 (warnings left out of the
grant's log text), L9 (GPO-only groups as holders), L10 (default Users OU).
