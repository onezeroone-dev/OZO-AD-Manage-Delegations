# Status: resume here

**Released: v1.0.1** (2026-12-18, PR #4, merge `08d4de3`, https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/releases/tag/v1.0.1),
consolidation Phase 4. **On the PowerShell Gallery, signed and verified**
(2026-12-18): the human published it with OZO-Publish-PowerShell 2.0.2; the
tool's `-VerifyOnly` says Verified, and the consultant's nupkg check passed
(id, version, Valid Sectigo signature with timestamp, script equal to the tag).

**1.0.1 on `development` (2026-12-16, not released):** Phase 2 of the Orchestrator function consolidation (`~/Git/Orchestrator/claude/plans/orchestrator-function-consolidation-plan-1.md`). The script uses OZO 1.10.0 and OZOStrings 1.5.0 (a new prerequisite) instead of its own copies, and report cells change (no apostrophe; more characters guarded); see CHANGELOG 1.0.1 and LOG.md. Contesta audited it (green and sound) and her four test gaps are closed (LOG.md): 333 tests with ImportExcel, 311 passed and 22 skipped without, on 7 and 5.1. Next: Contesta re-run if wanted; AD lab check of the report cells (Phase 3); release only after OZO 1.10.0 and OZOStrings 1.5.0 are on the Gallery (publication party); Commela for the README and help wording.

Last handoff: 2026-12-10

**[1.0.0](https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/releases/tag/v1.0.0) is released**, on GitHub and the PowerShell
Gallery (2026-12-10). The Gallery package was verified against the tag. The old
Gallery versions are unlisted, and the 0.0.1 and 0.0.2 GitHub release notes
warn against using them. Contesta: green and sound, 277/277 on PowerShell 7
and 5.1; one test and two assertions were added after her audit (278 now). This
release cycle is finished.

## Blocker

None.

## Next steps

1. Nothing is planned. At the next change, have Contesta audit the one test
   added after her last run.

OZO Lab is raising its pins to 1.0.0
(`~/Git/Orchestrator/claude/global-projects/ozo-lab/PINS.md`); nothing to do
here unless a lab build finds a bug.


## Done but unverified

- `-Confirm` answered by hand in a real console; the old-name configuration
  fallback on a real machine.
- That grants stay off a real interactive console (tested with a fake logger).
- The README's "write account restrictions" wording: confirmed from Windows'
  own name tables, not by opening the dialog.

## Open questions for the human

None.
