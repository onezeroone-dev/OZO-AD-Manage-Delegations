# Status: resume here

Last handoff: 2026-12-09 (second session)

**1.0.0 is finished, apart from one decision by the human.** Contesta:
**green and sound, 242/242** on PowerShell 7 and Windows PowerShell 5.1.
PaulBlart: the code is clear to release. Lawra: no blocker. Commela's
documentation is done. Every section is proven on the lab DC, DFS included
([KNOWLEDGE.md](KNOWLEDGE.md), "Lab run 2" and "DFS, live").

## Blocker

**Open question 1** (PaulBlart's H1) decides what a permission grants, so it
has to be answered before 1.0.0. Changing it later would break compatibility.

## Next steps

1. Ask the human the open questions below.
2. If question 1 is "narrow": Pshelly, failing test first, replaces
   DSACL's property-set grant in `EnableDisableComputers` and
   `EnableDisableUsers` with `Add-DSACLCustom`, WriteProperty on
   `userAccountControl` only (GUID from the schema map; fail the row if it's
   missing), then checks the ACE in the lab. Commela edits the README's
   "Account restrictions" section and its table rows, the help's permission
   list, and the CHANGELOG. Then Contesta reruns.
3. PaulBlart looks once at the README's permission table (agreed at the
   recheck; it wasn't written yet then).
4. `merge-release`, with Directory Objects 1.0.0. Set the CHANGELOG's 1.0.0
   dates to the release date. GitHub first, then the human publishes with
   OZO-Publish-PowerShell 2.0.0 (the Gallery has 0.0.1).
5. Once 1.0.0 is on the Gallery, the human (PaulBlart and Lawra agree): unlist
   0.0.1, whose `-WhatIf` really changes permissions, and add to the 0.0.1
   and 0.0.2 GitHub release notes: "Don't use this version: `-WhatIf` really
   changes permissions. Use 1.0.0 or later."

## Done but unverified

- `-Confirm` answered by hand in a real console; the old-name configuration
  fallback on a real machine.

## Open questions for the human

1. **Blocks 1.0.0. Narrow `EnableDisable*`?** They write a whole property set
   that also lets the holder take over those computers. PaulBlart and the
   consultant recommend narrowing them to enabling and disabling.
2. **Pin DSACL to exactly 1.0.0?** Seven years unchanged and unsigned, and it
   runs as Domain Admin. The human chose minimum versions; PaulBlart
   recommends an exception here.
3. **Log every grant as it happens?** Today the event log gets counts unless
   the report fails. Recommended: yes, for the audit trail.
4. **Refuse risky targets and wildcards, or warn?** 1.0.0 warns. Recommended:
   keep.
5. **The example's structure** lets some delegate groups raise their own
   rights. Documented. Redesign later?
6. **GPO permission `None`** used to remove access and is now rejected.
   Agreed?
7. **`Set-GPPermission` doesn't lower a higher level**, yet the row says
   Granted (the README says so). Say so in the row too? Recommended: yes.
