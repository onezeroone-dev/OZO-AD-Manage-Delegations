# Status: resume here

Last handoff: 2026-12-10

**[1.0.0](https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/releases/tag/v1.0.0) is released on GitHub (2026-12-10), not yet on the Gallery.** The human has answered every question
and the changes are made (DECISIONS.md D5). Contesta: **green and sound,
277/277** on PowerShell 7 and Windows PowerShell 5.1; one test and two
assertions from her findings were added afterwards and pass on both (278 now).
PaulBlart: code clear to release, permission table checked, and the fixes it
asked for are in. Lawra: no blocker. The changes are proven on the lab DC
([KNOWLEDGE.md](KNOWLEDGE.md), "Lab run 3").

## Blocker

None.

## Next steps

1. Done 2026-12-10: merged and released on GitHub.
2. The human publishes with OZO-Publish-PowerShell 2.0.0 (the Gallery has
   0.0.1).
3. Once 1.0.0 is on the Gallery, the human (PaulBlart and Lawra agree):
   unlist 0.0.1, whose `-WhatIf` really changes permissions, and add to the
   0.0.1 and 0.0.2 GitHub release notes: "Don't use this version: `-WhatIf`
   really changes permissions. Use 1.0.0 or later."
4. OZO Lab raises its pins (the global project's STATUS).

## Done but unverified

- `-Confirm` answered by hand in a real console; the old-name configuration
  fallback on a real machine.
- That grants stay off a real interactive console (tested with a fake logger).
- The README's "write account restrictions" wording: confirmed from Windows'
  own name tables, not by opening the dialog.

## Open questions for the human

None.
