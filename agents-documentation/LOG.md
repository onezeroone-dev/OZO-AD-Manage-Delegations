# Session log

Newest first. Use 3–6 lines per session.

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
