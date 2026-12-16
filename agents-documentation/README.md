# Agent documentation: OZO AD Manage Delegations

A PowerShell script (`ozo-ad-manage-delegations.ps1`, published to the PowerShell Gallery as `ozo-ad-manage-delegations`) that reads a JSON configuration and grants Active Directory OU delegations, GPO permissions, DFS Namespace root and folder access, and DFS Replication delegations, then writes an Excel results report that can support an audit.

These files carry project state between sessions. They're written for an
agent, but they're readable by the operator. They're maintained by the
`handoff` skill.

## Reading order for a new session

1. [STATUS.md](STATUS.md): where things stand and what to do next. Start here.
2. [PLAN.md](PLAN.md): goals and milestones, done and pending.
3. [KNOWLEDGE.md](KNOWLEDGE.md): facts, commands, pitfalls and expertise.
4. [DECISIONS.md](DECISIONS.md): why things are the way they are.
5. [SOURCES.md](SOURCES.md): research references.
6. [LOG.md](LOG.md): session history, if you need more context.

Approved plans are kept in [plans/](plans/), named
`<project>-<subject>-plan-<variant>.md`.

## Other project docs

- [../README.md](../README.md): user-facing description, prerequisites, the permission catalogue and usage.
- [../CHANGELOG.md](../CHANGELOG.md): release history.
- [../ozo-ad-manage-delegations-EXAMPLE.json](../ozo-ad-manage-delegations-EXAMPLE.json): example configuration in the One Zero One Unified AD JSON Schema.
- [../LICENSE](../LICENSE): GNU GPL version 2.
- [../ozo-ad-manage-delegations.ps1](../ozo-ad-manage-delegations.ps1): the whole program.

## Contributors

Agents who have worked on this project, with their role. Each handoff adds
anyone new. Commela builds the credits in the repo's root README from this
list, so keep it accurate and don't remove past contributors.

- Claude (consultant): onboarding setup and coordination, lab runs
- Pshelly: PowerShell expert; onboarding plan, the 1.0.0 rewrite and the test suite, and the 1.0.1 switch to the OZO and OZOStrings module functions with its tests
- PaulBlart: the security review and its recheck; asked for the test against the real ImportExcel (1.0.1)
- Commela: the 1.0.0 documentation and the 1.0.1 wording pass
- Lawra: the licensing, trademark and privacy review
- Linny: the live DFS test in the AD lab
- Contesta: the test audits of 1.0.0 and 1.0.1
