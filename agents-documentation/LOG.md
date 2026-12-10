# Session log

Newest first. Use 3–6 lines per session.

## 2026-12-09 (second session)

- Agents: consultant, Pshelly, PaulBlart, Commela, Lawra, Contesta, Linny
- Fixed the exit code, comma and slash names, JSON encoding, the example, and PaulBlart's compatible findings; proven on the lab DC.
- Linny tested the DFS sections live: they work, but the first DFS folder grant replaces inherited view permissions (DECISIONS.md D4).
- Stopped at the human's usage limit, before the last wording pass and Contesta's audit.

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
