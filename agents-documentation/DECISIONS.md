# Decisions

Append-only. Newest at the bottom. To change a decision, add a new entry that
supersedes the old one, and note that in the old entry.

## D1: Work on branch development for onboarding (2026-12-04)

- **Decision:** All onboarding work for this repo happens on the `development` branch.
- **Alternatives:** Working on `main`, or a dedicated `onboarding` branch.
- **Why:** Decided by the human 2026-12-04. Keeps `main` matching what's released while agents add documentation and, later, tests and fixes. The human squash-merges into `main`.
- **Revisit if:** The human sets up a different branching model for this repo.

## D2: Scope of 1.0.0 (2026-12-09)

- **Decision (the human):** implement everything in the plan and release **1.0.0**;
  exit 1 on any failure; the example stops granting delegates control of the two
  default domain policies. The consultant works independently and decides details.
- **Common design (both AD scripts, the consultant):**
  - Follow OZO-PowerShell-Script-Template: header, licence notice, strict mode,
    `OZOMain` taking the script's `$PSCmdlet`, a `Success` property, `exit 1`.
  - `-WhatIf`/`-Confirm`: our own `ShouldProcess` around every change and the
    Excel report. Default `ConfirmImpact`, never `High`: prompts would stall
    unattended runs. Under `-WhatIf` the checks still run and each row's message
    says it would be done.
  - Exit 1 when the configuration or environment is invalid, any row fails, or
    the report can't be written. "Already exists; skipping" is success. One
    bad row never stops the others, and the report is always written.
  - New opt-in `-PassThru` writes the result objects to the pipeline.
  - `#Requires` lists every module used and nothing else; modules on the
    Gallery stay out of `.EXTERNALMODULEDEPENDENCIES` (it makes
    `Install-Script` skip them), RSAT modules (not on the Gallery) go in it.
    Minimum versions (`ModuleVersion`, so newer is
    fine; the human, 2026-12-09): OZO 1.9.1, OZOAD 1.1.1, OZOFiles 1.2.0,
    OZOLogger 1.2.1, ImportExcel 7.8.10, DSACL 1.0.0. RSAT modules carry no
    version.
  - Existing JSON configurations and parameters keep working.
  - Pester suite: `Tests/Unit` + `Tests/Invoke-UnitTests.ps1` (model:
    OZO-Lab-Create-VMs), passing on PowerShell 7 and 5.1 without RSAT, each bug
    with a test that fails on the 0.0.2 code.
- **This script:**
  - **Verified 2026-12-09:** DSACL 1.0.0's `Add-DSACL*` functions have no
    `ShouldProcess` and write through .NET `CommitChanges()`, so `-WhatIf`
    changed ACLs for real. The permission check accepts any name (reproduced
    on 5.1 and 7). On the lab DC, `-Filter {SamAccountName -eq $this.Identity}`
    **does** work (the plan's hypothesis is wrong); "not found" still isn't
    caught by the GPO and DFS validators. DFSN cmdlets are script functions,
    so they don't inherit `-WhatIf` from a script either.
  - The default configuration is `ozo-ad-manage-delegations.json`. When
    `-Configuration` isn't given and only the old default,
    `ad-create-delegations.json`, exists, use that and log a warning.
  - The README's `DeleteChildUser` is accepted as an alias of `DeleteChildUsers`.
    `DomainLeaveComputer` (never worked, undocumented) is removed.
  - The schema map is built once in `OZOMain`; the unused extended-rights map
    goes. Permission methods and report blocks become table-driven.
  - Error messages keep the underlying error text (`SetGPOPermission` lost it).
  - Not included: a remove or reconcile mode (the plan says ask first). The
    script stays grant-only.

## D3: Security fixes in 1.0.0 (2026-12-09, the consultant)

- **Decision:**
  - PaulBlart's findings that don't change what operators get were fixed at
    once; the ones that do wait for the human (STATUS.md, "Open questions").
  - The configuration is read as strict UTF-8, falling back to the old
    reading, and parsed with `JsonObject.ConvertFromJson`, because module
    logging records everything bound to `ConvertFrom-Json`, passwords
    included.
  - If the report can't be written, every row goes to the event log.
  - Risky targets (domain root, Domain Controllers, the default policies) and
    broad identities are **warned about, never refused**.
  - The OU that is checked is the one granted: one lookup, AD's own DN.
    Domain accounts are passed as `DOMAIN\sAMAccountName`.
  - Not one domain controller per run: DSACL binds without naming a server.
- **Why:** existing configurations keep working.
- **Revisit if:** the human decides to refuse instead.

## D4: DFS folder permissions aren't purely additive (2026-12-09, the consultant)

- **Decision:** warn when a DFS folder has no view permissions of its own, and
  say so in the README; don't change the grant.
- **Why:** Linny proved that the first `Grant-DfsnAccess` on a folder replaces
  the inherited view permissions (KNOWLEDGE.md, "DFS, live").
- **Revisit if:** the human wants such a grant refused or made opt-in.

## D5: The human's answers before 1.0.0 (2026-12-09, the human)

- **Decision:** `EnableDisable*` grant only write on `userAccountControl`;
  DSACL isn't pinned; each grant is logged as it happens; a row says when a
  higher GPO level was kept; risky targets are warned about, not refused;
  the GPO permission `None` stays rejected; the example is redesigned now;
  Windows PowerShell 5.1 only; the README credit wording is right.
- **Decided by the consultant, to be confirmed:** a custom GPO permission makes
  `GpoRead` and `GpoEdit` rows fail, because `Set-GPPermission` then grants
  nothing and reports no error. PaulBlart recommended it; D2 says a permission
  that isn't granted is a failure. `GpoApply` and
  `GpoEditDeleteModifySecurity` still work.
- **The example (the consultant):** the IT department only, matching the
  Directory Objects example. Each group edits only the GPO of what it already
  controls, so there's no IT GPO Delegates group; staging is under
  Workstations; nothing is delegated on service accounts or `OU=Privileged`.
  `Tests/Support/` holds a copy of the other repo's example; a test fails if
  the two differ, so change both together.

## D6: A custom GPO permission makes a row Failed (2026-12-10, the human)

- **Decision:** confirmed what the consultant decided in D5: `GpoRead` and
  `GpoEdit` rows fail when the group has a custom permission on the GPO.
- **Why:** Windows grants nothing then, so "Granted" would be false.
- **Revisit if:** `Set-GPPermission` starts to grant it or to report an error.
