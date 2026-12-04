# Status: resume here

Last handoff: 2026-12-04

The project is in **onboarding**: agents have read it for the first time and set up this folder. No code or project docs have been changed. This script **changes AD security descriptors, GPO permissions and DFS access**, so its defects matter more than in a report script. A first read found that `-WhatIf` is accepted but not honoured, that the `ReadBitLockerRecovery` delegation can never succeed, and that there is **no automated test suite** (critical under the global testing standard).

## Blocker

None.

## Next steps

1. Read [plans/ozo-ad-manage-delegations-onboarding-plan-1.md](plans/ozo-ad-manage-delegations-onboarding-plan-1.md) and confirm its scope and order with the human.
2. Until the `-WhatIf` finding is fixed, tell anyone running the script that `-WhatIf` gives no protection: run it only in the AD lab or with a reviewed configuration.
3. M1: answer the plan's section 1 questions, especially how the DSACL cmdlets and `New-OZOADGuidMap` behave. Record answers in KNOWLEDGE.md.
4. M2: Pshelly's code review (plan section 2), then ask PaulBlart for a security review of the delegation model and example configuration (plan "Teammates").
5. M4 alongside M2: build the Pester suite (plan section 4); each must-fix bug gets a failing test first.
6. M3: Commela's documentation pass (plan section 3).

## Done but unverified

- Nothing changed in code. The defects in the plan were found by reading only; none has been reproduced.

## Open questions

- Which version is published on the PowerShell Gallery? The script says 0.0.2; check before any release.
- Should "Manage" eventually include removing delegations, or stay grant-only?
- Is the example configuration (Edit/Delete/Modify Security on the Default Domain Controllers Policy for a delegate group) meant as a real recommendation? See KNOWLEDGE.md.
