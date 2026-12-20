# Session log

## 2026-12-19 (README credit: Claude only)

Agents: the consultant, Commela (README edit), Lawra (wording review).
- Acknowledgements in the root README now credits Claude (Anthropic) and Claude Code only,
  not individual agents (the human's decision; wording rules in Orchestrator
  `claude/agents/commela.md`). Contributors below stays the internal record.
- Documentation only; no tests run. Before a release, check the credit's versions
  ("Version N was" versus "and later") still match.

## 2026-12-18 (release v1.0.1, consolidation Phase 4)

- Agents: consultant (merge-release; the human approved the draft).
- Squash-merged `development` into `main` (PR #4, merge `08d4de3`); release v1.0.1: https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/releases/tag/v1.0.1. `development` rebuilt from `main`.
- Next: the human publishes with OZO-Publish-PowerShell 2.0.2; the consultant verifies.

Newest first. Use 3–6 lines per session.

## 2026-12-17 (Contesta: pre-publication re-run at `13b2347`; green)

- Agents: Contesta. Code and tests not edited. Sibling dev modules: OZO-PowerShell-Module `ae7fc37`, OZOStrings-PowerShell-Module `ae1c814` (D12 guard), both `development`.
- Official run, unelevated, the documented commands from the repo root, with ImportExcel 7.8.10 (saved, not installed, in `%LOCALAPPDATA%\Temp\ozo-importexcel-scratch`) added to `PSModulePath`: **333 passed on Windows PowerShell 5.1.26100.10248 and PowerShell 7.6.11** (Pester 6.2.0, Windows 11 10.0.26300), exit 0, none skipped. All 32 real-ImportExcel tests ran.
- Refusal: with only OZO 1.9.1 and OZOStrings 1.4.0 installed, the `#Requires` exit-code tests (`Tests/Unit/Behaviour.Tests.ps1:533`) ran (none skipped) and passed.

## 2026-12-16 AD lab run, consolidation Phase 3 (Linny)

- Script 1.0.1 at `e6093ad`, run on the AD lab **DC** (WinPS 5.1.26100.1591) with DSACL 1.0.0, ImportExcel 7.8.10, OZOAD 1.1.1, OZOLogger 1.2.1 and the dev OZO 1.10.0 (`4a3d60d`), OZOFiles 1.3.0 (`8ed31d2`) and OZOStrings 1.5.0 (`2159252`). Changes only inside a temporary test OU and a test GPO, all deleted afterwards. **All checks pass.**
- `-WhatIf -PassThru`: exit 0, Outcome `WhatIf`, no report. Run A (`CreateChildUsers` on the test sub-OU, `GpoRead` on GPO `=Linny P3 GPO`): exit 0, both Granted, the ACE and GPO permission present. Run B, same plus permission names `=1+1`, `+SUM(1,2)`, `-2+3`, `@SUM(A1)`, `https://example.invalid/x` and `=HYPERLINK("https://example.invalid","x")`: exit 1, "6 of 8 permissions failed"; the re-grant left the OU's ACE count unchanged (37). Missing configuration file: exit 1.
- **Decision 6 guard confirmed:** in run B's report (read with `[OfficeOpenXml.ExcelPackage]`), every Description cell starting with those values, and `GpoRead for P3Group on =Linny P3 GPO`, is a String cell with the literal text, empty `.Formula` and no `.Hyperlink`; the apostrophe prefix is gone. Messages cells and the Success Booleans are unchanged.
- Seen, not new: the three DFS sheets are written empty (no header row) when the configuration has no DFS sections. 5.1 logs a 4100 "System error." at the end of each exit-1 run (harmless).

## 2026-12-16 Contesta's 1.0.1 audit gaps closed (tests only)

- Agents: Contesta (audit), Pshelly (fixes, briefed by the consultant)
- Contesta's audit of 1.0.1: green and sound, 291 passed and 9 skipped without ImportExcel, 300 with it, on 7 and 5.1; mutants M1-M15 killed. **The repo has no record of what M1-M15 changed**: her run logs held only the totals, and her mutant list wasn't written down. Ask her to list them here at her next audit.
- Her four gaps, closed: (1) the `#Requires` version tests now ask the child process which folders it searches (`Get-OZOChildModulePath`) and skip only if a copy at or above the minimum is in one, so an all-users OZO 1.10.0 or OZOStrings 1.5.0 in `C:\Program Files\WindowsPowerShell\Modules` no longer turns the 5.1 run red; (2) `ConvertTo-FakeCell` has direct control tests, and a differential test against the real `Export-Excel` when ImportExcel is available; five fake mutants (no `*` check, `=` kept, no number parse, Booleans stringified, StringBuilder passed through) each failed a control test; (3) unguarded `-5`, tab+5 and CR+5 are asserted as `[Double]` with the real ImportExcel; (4) skip warnings expand `<Key>` (`Tests/Support/OZOTestRunner.ps1`), because Pester 6.2.0 leaves templates unexpanded in a test that `BeforeEach` skips.
- Tests: 7.6.11: 333 passed with ImportExcel 7.8.10, 311 passed and 22 skipped without; 5.1 (5.1.26100): the same, 333 and 311/22. PSScriptAnalyzer clean.

## 2026-12-16 Function consolidation, Phase 2 (1.0.1)

- Agents: Pshelly (briefed by the consultant)
- Replaced `GetCellText` (apostrophe before `=`) and the inline `-File` test with OZOStrings 1.5.0 `ConvertTo-OZOExcelLiteral` and OZO 1.10.0 `Test-OZOProcessScript`; `#Requires` OZO 1.10.0 and OZOStrings 1.5.0 (new). Report cells change (decision 6): no apostrophe; `+ - @`, tab and CR now guarded (CHANGELOG).
- Tests: dev-module functions copied into the fakes; `#Requires` version tests; real-module run; PaulBlart's real ImportExcel test; fake `Export-Excel` records cells faithfully. 291 passed, 9 skipped on 7.6.11 and 5.1; ImportExcel file 9/9 with 7.8.10. PSScriptAnalyzer clean.
## 2026-12-10

- Agents: consultant
- Released [1.0.0 on GitHub](https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/releases/tag/v1.0.0) (PR #3, merge commit `2380c5c`); `development` was rebuilt from `main`.
- The publishing tool's `-WhatIf` run passed every check. The human published to the Gallery; `-VerifyOnly` and a separate signature and byte check both passed. Pins handed to OZO Lab.
- The human unlisted the old Gallery versions; the 0.0.x release notes now carry a warning. OZO Lab's configuration had 13 wrong delegations, fixed.

## 2026-12-09 (third session)

- Agents: consultant, Pshelly, Commela, PaulBlart, Contesta
- Made the changes the human chose (D5) and redesigned the example; proven in the lab.
- PaulBlart checked the permission table; its fixes are in. Contesta: green and sound, 277/277. Ready for `merge-release`.

## 2026-12-09 (second session)

- Agents: consultant, Pshelly, PaulBlart, Commela, Lawra, Contesta, Linny
- Fixed the exit code, comma and slash names, JSON encoding, the example, and PaulBlart's compatible findings; proven on the lab DC.
- Linny tested the DFS sections live: they work, but the first DFS folder grant replaces inherited view permissions (DECISIONS.md D4).
- Contesta: green and sound. Ready for the human's decisions, then `merge-release`.

## 2026-12-09

- Agents: consultant, Pshelly
- The human approved the plan, targeting 1.0.0 (D2), and asked for current Gallery module versions as minimums.
- Pshelly built 1.0.0 and its tests; the consultant ran it on the lab DC. Grants and `-WhatIf` worked; failed rows wrongly exit 0.
- Reviews deferred at the human's token limit.

## 2026-12-04

- Agents: consultant, Pshelly
- Onboarding: Pshelly read the README, CHANGELOG, example configuration and script; ran PSScriptAnalyzer (9 Information findings, all trailing whitespace) and the parser (clean).
- Created `agents-documentation/` and the onboarding plan; added the agent-documentation pointer to the repo-root `CLAUDE.md`.
- No code or project docs changed. Main findings: no test suite (critical), `-WhatIf` not honoured on a privilege-granting script, `ReadBitLockerRecovery` parameter typo, ineffective validation, and a high-privilege example configuration.
