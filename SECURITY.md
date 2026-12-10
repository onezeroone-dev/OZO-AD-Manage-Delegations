# Security policy

## Supported versions
Only the latest release of OZO AD Manage Delegations gets security fixes.

## Reporting a vulnerability
Please report security problems privately, not in a public issue:

- **Preferred:** use GitHub's private vulnerability reporting: on this repository's **Security** tab, select **Report a vulnerability**.
- **Or by email:** alievertz@onezeroone.dev.

Say which release you used, what you found and how to reproduce it. Remove real passwords, user names and domain names from any configuration or report you send. This is a one-person project maintained in spare time: reports are read and answered as soon as possible, but there's no guaranteed response time, and fixes come with no warranty (see [License](README.md#license)).

## Risks accepted by design
Reports about these alone aren't treated as vulnerabilities. The README says [how to protect the files](README.md#protecting-the-configuration-file-and-the-report) and [what each permission really allows](README.md#permissions).

- **Whoever can change the configuration file can use the domain rights of the person who runs the script.**
- **Several permissions let their holders take over computers, accounts or the whole domain.** The script grants what the configuration says; its warnings don't stop a grant and don't cover every risk.
- **The script never removes a permission that it granted,** and the first permission on a DFS folder can hide the folder from everyone else.
- **The Excel report shows who controls what.**

A grant that's broader than the README says, a grant made with `-WhatIf`, or a way for a password in the configuration file to reach the log, the messages or the report is still worth reporting.
