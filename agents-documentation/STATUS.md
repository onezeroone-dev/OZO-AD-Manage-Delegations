# Status: resume here

Last handoff: 2026-12-09 (third session)

**1.0.0 is ready for `merge-release`.** The human has answered every question
and the changes are made (DECISIONS.md D5). Contesta: **green and sound,
277/277** on PowerShell 7 and Windows PowerShell 5.1; one test and two
assertions from her findings were added afterwards and pass on both (278 now).
PaulBlart: code clear to release, permission table checked, and the fixes it
asked for are in. Lawra: no blocker. The changes are proven on the lab DC
([KNOWLEDGE.md](KNOWLEDGE.md), "Lab run 3").

## Blocker

None.

## Next steps

1. `merge-release`, **after Directory Objects 1.0.0**, because this README
   links to that repo's example on `main`. Set the CHANGELOG's 1.0.0 dates to
   the release date. GitHub first, because the Gallery page links to `main`.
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

1. **To confirm, not blocking:** when a group has a *custom* GPO permission,
   Windows silently grants nothing for `GpoRead` or `GpoEdit`. The row used to
   say Granted; the consultant made it Failed (D5). All right?
