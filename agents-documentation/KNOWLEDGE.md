# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

## Environment and commands

- There is **no test suite** and no test command yet. Proposed: `Invoke-Pester -Path ./tests -ExcludeTagFilter Lab` from the repo root. **Verified** (2026-12-04): no tests in the repo.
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

## Pitfalls and fixes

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

## Hypotheses to test

- The `-WhatIf`, `-Filter` and validation hypotheses above, as Pester unit tests (mocked) and lab tests.
