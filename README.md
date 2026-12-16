# OZO AD Manage Delegations

> [!CAUTION]
> **This script changes who controls your domain.** Some of the permissions it grants let their holders take over computers, accounts or the whole domain.
>
> - It never takes back a permission that it granted, and it can't undo a run.
> - It can hide a [DFS folder](#dfs-folders) from everyone who isn't in your configuration.
> - [Run it with `-WhatIf` first](#example-1-show-what-would-be-granted), and read every row.
> - Read [Before you delegate](#before-you-delegate) and [what each permission really allows](#permissions).

## Description
The `ozo-ad-manage-delegations` script reads a JSON configuration file and grants the permissions that it lists:

- permissions on organizational units (OUs) in Active Directory, which is called delegation
- permissions on Group Policy objects (GPOs)
- permissions on Distributed File System (DFS) namespaces, their folders, and DFS Replication groups

It's for administrators who want to delegate the same way every time, from one file that they can review.

For each combination of a target, an identity and a permission, the script checks that all three exist, grants the permission, and records the result in an Excel report. One that fails doesn't stop the others. You can correct the configuration and run the script again, but that doesn't remove a permission that an earlier run granted.

## Prerequisites
- A computer that's joined to the domain, and an account with the right to grant each permission in the configuration, such as a member of Domain Admins.
- Windows PowerShell 5.1. The script doesn't run on PowerShell 7, which can't find the _GroupPolicy_ module.
- The _ActiveDirectory_, _DFSN_, _DFSR_ and _GroupPolicy_ modules, which are part of the [Remote Server Administration Tools](https://learn.microsoft.com/troubleshoot/windows-server/system-management-components/remote-server-administration-tools).
- The _DSACL_ (1.0.0 or later), _ImportExcel_ (7.8.10 or later), _OZO_ (1.10.0 or later), _OZOAD_ (1.1.1 or later), _OZOFiles_ (1.2.0 or later), _OZOLogger_ (1.2.1 or later) and _OZOStrings_ (1.5.0 or later) modules.

## Installation
This script and the last seven modules are published to the [PowerShell Gallery](https://learn.microsoft.com/powershell/gallery/overview). In an Administrator Windows PowerShell session, run:

```powershell
Install-Module -Name DSACL, ImportExcel, OZO, OZOAD, OZOFiles, OZOLogger, OZOStrings
Install-Script -Name ozo-ad-manage-delegations
```

If you already have an earlier version of a module, update it with `Update-Module`.

### Upgrading from version 0.0.1 or 0.0.2
- **`-WhatIf` really changed permissions in those versions.** If you ever used it, check what it granted.
- **Their example gave the All GPO Delegates group control of the two default domain policies,** which amounts to control of the domain. If you used it, remove that permission by hand.
- **`EnableDisableComputers` and `EnableDisableUsers` now grant less,** but the wider permission that an earlier version granted stays until you remove it. To find it, open each OU's *Advanced* security settings, as described in [Removing a permission](#removing-a-permission), and look for an entry that allows a delegate to write *account restrictions*. `DomainJoinComputer` makes the same entry for computers, and still needs it.
- **Version 1.0.0 doesn't remove anything that an earlier version granted.** See [Removing a permission](#removing-a-permission).
- **The default configuration file is now `ozo-ad-manage-delegations.json`.** If it doesn't exist, the script still uses the old default, `ad-create-delegations.json`, and logs a warning.

The [change log](CHANGELOG.md) lists every change.

## Before you delegate
- **Don't delegate on the root of the domain or on the Domain Controllers OU.** Whoever controls a domain controller controls the domain.
- **Keep administrators' accounts, computers and groups out of delegated OUs.** A help desk that can reset an administrator's password can become that administrator. Active Directory protects only some of its own administrative groups, such as Domain Admins, and their members. It doesn't protect groups that you made.
- **Don't delegate group permissions on the OU that `ADDefaultObjectsOUs` names,** if you use that section of the configuration for OZO AD Manage Directory Objects. It moves the domain's default groups to that OU. Active Directory protects Domain Admins and similar groups, but not others, such as Group Policy Creator Owners and DnsAdmins.
- **Keep the delegate groups themselves out of delegated OUs.** Otherwise, someone who can change a group's members can add themselves to a more powerful one.
- **Remember who can edit each GPO.** Anyone who can edit a GPO controls the computers that it's linked to, and can act as the users who get its settings. Keep servers that control the domain, such as those for certificate services, out of OUs that such a GPO is linked to.
- **Use administrators' accounts only on computers that delegates don't control.** Whoever controls a computer can misuse the accounts that sign in to it. Don't type an administrator's password in an ordinary account's session either.
- **Before you move a computer out of a staging OU, check its owner and its permissions.** The person who joined it usually owns it, and so still controls it after the move. Make Domain Admins the owner.
- **Remember the sub-OUs.** Every OU permission is inherited by everything below the OU, at every level, including what's added later.
- **List everyone who should see a [DFS folder](#dfs-folders),** because its first permission can hide it from everyone else.
- **Grant permissions to groups made for the purpose,** and review their members.

The script logs a warning about a permission on the root of the domain or in the Domain Controllers OU, editing rights on either default domain policy, a very broad group, such as Authenticated Users or Domain Users, a wildcard that matches DFS Replication groups, a local account used for a GPO or DFS permission, and a DFS folder that has no view permissions of its own. There's no warning when a very broad group can only read or apply a GPO, or see a DFS folder, because that's normal. **A warning doesn't stop the permission from being granted,** and there's no warning about the other risks above.

## Protecting the configuration file and the report
**Anyone who can change the configuration file can use your domain rights.** For example, they could add a line that gives them full control of your administrators' accounts, and the script would grant it when you next run it.

**The file may also hold passwords as plain text.** One file can hold the settings for both this script and [OZO AD Manage Directory Objects](https://github.com/onezeroone-dev/OZO-AD-Manage-Directory-Objects), which creates users with the passwords that it lists.

So:

- Keep the file in a folder that only administrators can open. Don't use your *Downloads* folder, a share, or the script's own folder: when the script is installed for all users, other users of the computer can read that folder.
- Read the file through before each run, and use `-WhatIf` to see what it would do.
- If the file holds passwords, delete it after the run, or at least remove the passwords from it.
- Never commit a file that holds passwords to source control. This repository's `.gitignore` covers the default file names only; a file with any other name isn't covered.

**Treat the Excel report as sensitive too.** It shows who controls what, which tells an attacker whose account to go after. The script writes it to the current location if you don't use `-OutDir`, or if the folder you name isn't writable. Delete it, or keep it in the same folder as the configuration.

To make a folder that only administrators can open, run this in an Administrator PowerShell session, then create or copy the configuration file there. Don't move it there, because a moved file can keep its old permissions.

```powershell
New-Item -ItemType Directory -Path "C:\Delegations" -ErrorAction Stop
icacls "C:\Delegations" /inheritance:r /grant:r "*S-1-5-32-544:(OI)(CI)F" "*S-1-5-18:(OI)(CI)F"
```

The two numbers are the security identifiers of the local Administrators group and the SYSTEM account, which are the same in every language of Windows. Afterwards, open the folder from an Administrator session.

If the file isn't valid JSON, the script says so without quoting it, and it reads the file in a way that PowerShell's module logging doesn't record. There's one exception outside its control: after an "Invalid JSON" error, Windows PowerShell keeps the file's text, with any passwords, in its `$Error` variable. Close that PowerShell window before you share anything from it.

## Syntax
```powershell
ozo-ad-manage-delegations
    [[-Configuration] <String>]
    [[-OutDir] <String>]
    [-PassThru]
    [-WhatIf]
    [-Confirm]
    [<CommonParameters>]
```

## Parameters
|Parameter|Description|
|---------|-----------|
|`Configuration`|Specifies the path to the JSON configuration file. The default is `ozo-ad-manage-delegations.json` in the script's folder. If that file doesn't exist there but `ad-create-delegations.json`, the default of earlier versions, does, the script uses it and logs a warning.|
|`OutDir`|Specifies the folder for the Excel results report. The default is the current location. If the folder isn't writable, the script logs a warning and uses the current location.|
|`PassThru`|Writes one result object for each permission to the pipeline. By default, this script doesn't write objects to the pipeline.|
|`WhatIf`|Shows what would happen if the script runs. The checks still run and messages are still logged; no permission is granted and no report is written. To check that `OutDir` is writable, the script still creates and deletes a temporary file there.|
|`Confirm`|Prompts you for confirmation before granting each permission and before writing the Excel report. In a session that can't prompt, each of them fails.|

## Examples
These examples use the folder made in [Protecting the configuration file and the report](#protecting-the-configuration-file-and-the-report).

### Example 1: Show what would be granted
```powershell
ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations" -WhatIf -PassThru
```

Checks every permission in the configuration and shows what would be granted, without granting anything. `-PassThru` adds the messages, which say why a check failed.

### Example 2: Grant the permissions
```powershell
ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations"
```

Grants the permissions in `C:\Delegations\contoso.json` and writes the report to `C:\Delegations`.

### Example 3: Return the permissions that failed
```powershell
ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations" -PassThru | Where-Object { $_.Outcome -eq "Failed" }
```

Grants the permissions and returns the ones that failed.

## Permissions
### OU permissions
Use these names in the `Permissions` list of an `ADOUDelegations` entry. **Every one is inherited by all the sub-OUs, at every level,** so "every computer" means every computer in the OU and in any OU below it.

|Permission|What the holder can do|
|----------|----------------------|
|`CreateChildComputers`|Create computers.|
|`CreateChildContacts`|Create contacts.|
|`CreateChildGroups`|Create groups.|
|`CreateChildUsers`|Create users.|
|`CreateOUs`|Create OUs. The creator owns the new OU, and so fully controls it.|
|`DeleteChildComputers`|Delete every computer.|
|`DeleteChildContacts`|Delete every contact.|
|`DeleteChildGroups`|Delete every group.|
|`DeleteChildUsers`|Delete every user. `DeleteChildUser` is also accepted.|
|`DeleteOUs`|Delete the OUs below the named OU, but not the named OU itself.|
|`DomainJoinComputer`|Create computers and join them to the domain. **Also take over every computer that's already there:** reset its password, change its service principal names (SPNs) and DNS host name to anything, and change its account restrictions ([more below](#more-about-ou-permissions)). Use it only on a staging OU that holds nothing but new computers.|
|`EnableDisableComputers`|Enable and disable every computer, and change [some other account settings](#more-about-ou-permissions).|
|`EnableDisableUsers`|Enable and disable every user, and change [some other account settings](#more-about-ou-permissions), **including ones that weaken its password.**|
|`FullControlComputers`|Do anything to every computer, including changing its permissions and owner. **This includes taking it over,** and reading local administrator passwords that Windows LAPS (Local Administrator Password Solution) stores unencrypted.|
|`FullControlContacts`|Do anything to every contact, including changing its permissions and owner.|
|`FullControlGroups`|Do anything to every group, including changing its permissions and owner. **This includes adding anyone to it.**|
|`FullControlOUs`|Do anything to the OUs below the named OU, but not to the named OU itself. **The holder can grant themselves any permission on everything in those OUs.**|
|`FullControlUsers`|Do anything to every user, including changing its permissions and owner. **This includes resetting anyone's password and signing in as them.**|
|`LinkGPO`|Link GPOs to every OU, and unlink, disable or enforce the links that are there. Someone who can also edit a GPO can run their own code on every computer in those OUs, and as every user in them, by linking it.|
|`ModifyGroupMembership`|Add anyone to, or remove anyone from, every group.|
|`ReadBitLockerRecovery`|Read the BitLocker recovery passwords of every computer, including servers.|
|`ResetUserPasswords`|Reset the password of every user, including IT administrators, and so sign in as them.|

#### More about OU permissions
- **`EnableDisableComputers` and `EnableDisableUsers` allow more than enabling and disabling,** because Active Directory keeps that setting in one attribute, `userAccountControl`, with several others. The holder can also:
  - let an account have no password, or one that never expires
  - store its password with reversible encryption, or limit it to weak DES encryption
  - turn off Kerberos preauthentication, which lets an attacker guess the password offline
  - require a smart card, or stop requiring one
  - mark the account as sensitive, which stops it from being delegated, or remove that mark

  On their own, these permissions don't allow making an account trusted for delegation, or changing its password, expiry date, SPNs or `msDS-AllowedToActOnBehalfOfOtherIdentity`.
- **`DomainJoinComputer` lets its holder change all of a computer's *account restrictions*,** a set of properties that Active Directory treats as one. It includes `msDS-AllowedToActOnBehalfOfOtherIdentity`, which controls which other accounts may act on the computer in someone else's name (resource-based constrained delegation). Changing that is likely to be enough to take the computer over.
- **Whoever creates an object owns it,** and an owner can change its permissions.
- **On Windows Server 2025 domain controllers,** being able to create OUs, or having full control of them, can allow misuse of delegated managed service accounts (dMSAs). Keep domain controllers patched.
- **To let someone move objects between OUs,** grant the full control permission for that kind of object on the old OU, and the create permission on the new one. The delete and create permissions alone aren't enough, because a move also writes the object's `name` and `cn` (for an OU, `name` and `ou`).

### GPO permissions
Use these names in the `Permissions` list of an `ADGPOPermissions` entry. They can be granted only to groups.

|Permission|What the holder can do|
|----------|----------------------|
|`GpoRead`|Read the GPO's settings.|
|`GpoApply`|Read the GPO's settings, and have them applied.|
|`GpoEdit`|Edit the GPO, **and so run their own code wherever it's linked:** as SYSTEM on computers, or as the user who signs in.|
|`GpoEditDeleteModifySecurity`|As `GpoEdit`, and also delete the GPO and change who can edit it.|

**On the Default Domain Policy or the Default Domain Controllers Policy, `GpoEdit` or higher is equivalent to Domain Admin.** So is editing any other GPO that's linked to the root of the domain or to the Domain Controllers OU, and the script doesn't warn about those.

If the group already has another permission on the GPO:

- **A higher one is kept.** The result still says that the permission was granted, and its messages say which one was kept.
- **`GpoApply` is separate from the editing permissions,** so a group can have both.
- **If it's a custom one, `GpoRead` and `GpoEdit` fail,** because Windows keeps the custom one and grants nothing. Change the group's permissions in Group Policy Management.

### DFS permissions
These entries have no `Permissions` list.

|Section|What the holder can do|
|-------|----------------------|
|`ADDFSNRootPermissions`|Administer the namespace: add, change and remove its folders and the shares that they point to. **The holder can send everyone who opens a folder to a server of their choice,** which could capture their sign-ins or replace their files. The namespace's other administrators stay as they are.|
|`ADDFSNFolderPermissions`|See the folder in the namespace. This doesn't affect the permissions on the files in it. **It can hide the folder from everyone else:** see [DFS folders](#dfs-folders).|
|`ADDFSRPermissions`|Administer the replication group, including choosing which servers and folders it replicates.|

The name of a replication group can hold the wildcard `*`, which grants the permission on **every** group that matches. The script logs a warning that lists them, so run [Example 1](#example-1-show-what-would-be-granted) first.

#### DFS folders
> [!WARNING]
> The first permission on a DFS folder replaces the view permissions that the folder inherits. If access-based enumeration is on for the namespace, now or later, **everyone you didn't list stops seeing the folder.** They can still open it by its path.

So list every group that should see the folder. To keep it visible to everyone, list `Authenticated Users` too. The script logs a warning when a folder has no view permissions of its own yet.

The path of a folder can't contain wildcards.

### Removing a permission
The script never removes a permission that it granted: removing an entry from the configuration doesn't remove the permission. Remove it by hand:

- **OU permissions:** in Active Directory Users and Computers, turn on *View > Advanced Features*, then open the OU's *Properties > Security > Advanced*.
- **GPO permissions:** in Group Policy Management, select the GPO, then its *Delegation* tab.
- **DFS folder permissions:** use [Remove-DfsnAccess](https://learn.microsoft.com/powershell/module/dfsn/remove-dfsnaccess). Don't use `Revoke-DfsnAccess`, which adds a permission that denies access.
- **Other DFS permissions:** in DFS Management.

## Configuration file
The configuration is a JSON file that follows the [One Zero One Unified AD JSON Schema](https://onezeroone.dev/ozo-unified-ad-json-schema/). Save it as UTF-8, with or without a byte order mark. Windows PowerShell also reads the older ANSI encoding.

The script uses the sections in this table. Every section is optional, and the script ignores any others. Each section is a list of entries, and the script grants **every combination** of the values in an entry's lists.

|Section|Keys in each entry|
|-------|------------------|
|`ADOUDelegations`|`OUs` (distinguished names), `Identities`, `Permissions` (see [OU permissions](#ou-permissions))|
|`ADGPOPermissions`|`GPONames`, `GroupNames`, `Permissions` (see [GPO permissions](#gpo-permissions))|
|`ADDFSNRootPermissions`|`DFSNRoots` (paths such as `\\contoso.com\Shares`), `Identities`|
|`ADDFSNFolderPermissions`|`DFSNFolders` (paths such as `\\contoso.com\Shares\All`), `Identities`|
|`ADDFSRPermissions`|`DFSRGroups` (names of replication groups), `Identities`|

- An entry that lacks one of its keys fails. Other keys, such as `Description`, are ignored.
- `Identities` and `GroupNames` hold `sAMAccountName` values, such as `IT People Delegates`.
- Except in `ADOUDelegations`, they can also be in the form `DOMAIN\name`, or be well-known names such as `Authenticated Users`.
- In JSON, write each backslash twice: `"\\\\contoso.com\\Shares"` or `"CONTOSO\\name"`.

### The example file
[ozo-ad-manage-delegations-EXAMPLE.json](ozo-ad-manage-delegations-EXAMPLE.json) shows every section, for one IT department. No group in it can change its own members or permissions, or those of another delegate group. Some can still gain more indirectly, through the people, computers and shares that they control. **Still, change the names and review every entry before you use it.**

It matches the [example for OZO AD Manage Directory Objects](https://github.com/onezeroone-dev/OZO-AD-Manage-Directory-Objects/blob/main/ozo-ad-manage-directory-objects-EXAMPLE.json). Run that one first, then this one; only the three DFS permissions fail, until you create the namespace, folder and replication group that they name.

The two examples are designed to keep delegates away from what could raise their rights:

- **Everything privileged is in `OU=Privileged`:** the delegate groups and the administrators' accounts. Nothing is delegated there, and no GPO that a delegate can edit is linked there.
- **Administrators have two accounts:** an ordinary one, and one whose name starts with `adm-`, which holds the rights.
- **New workstations are joined in a staging OU,** because `DomainJoinComputer` is too powerful for an OU that's in use.
- **Nothing is delegated on the service accounts.**

## Outputs
### Excel report
The script writes an Excel (.xlsx) report to `OutDir`, with one worksheet for each kind of permission. Each row shows a permission, whether it was granted, and any messages. If the report can't be written, the result of every permission is logged instead.

**The report lists only the permissions in this run's configuration.** It can support a security audit as a record of what one run reported, but it isn't proof: anyone who can open the file for editing can change it, and it isn't a list of everyone's permissions. It doesn't show those granted in any other way, or whether a permission is still there.

Excel can treat text that starts with an equals sign (`=`), a plus sign (`+`), a minus sign (`-`), an at sign (`@`), a tab or a carriage return as a formula, so the script writes such text as plain text: the cell shows exactly the original text, and is never run as a formula or turned into a number. Text that looks like a web address isn't turned into a link.

### Result objects
With `-PassThru`, the script also writes one object to the pipeline for each permission, with the properties `Type`, `Target`, `Identity`, `Permission`, `Description`, `Validates`, `Success`, `Outcome` and `Messages`. `Success` is true only when the permission was granted. `Outcome` is one of these:

|Outcome|Meaning|
|-------|-------|
|`Granted`|The permission was granted.|
|`WhatIf`|The permission passed its checks and would be granted without `-WhatIf`.|
|`Declined`|You declined it at the `-Confirm` prompt. This isn't a failure.|
|`Failed`|The permission failed a check or couldn't be granted. The messages say why.|

### Exit codes
|Code|Meaning|
|----|-------|
|0|No permission failed. With `-WhatIf`, every permission passed its checks.|
|1|The configuration or the environment is invalid, the Active Directory schema couldn't be read, a permission failed, the report couldn't be written, or an unexpected error stopped the script.|

### Messages
Messages are written to the Windows Event Log:

- If the [One Zero One event provider](https://github.com/onezeroone-dev/OZO-Windows-Event-Log-Provider-Setup/blob/main/README.md) is installed, in *Applications and Services Logs > One Zero One > Operational*.
- Otherwise, in *Applications and Services Logs > Microsoft > Windows > PowerShell > Operational*, as event 4100.

In an interactive session, they're also written to the console, with one exception: each permission is logged as soon as it's granted, in the event log only. That leaves a record even if something stops the run.

## Notes
- The script grants OU permissions first, then those on GPOs, DFS namespaces, DFS folders and DFS Replication groups.
- **Known limitation:** if the session's `$ErrorActionPreference` or `$WarningPreference` is `Stop`, an error or a warning before the script starts checking permissions stops it there, before it grants anything. Once it has started checking, it always finishes.

## Running the tests
The unit tests need [Pester](https://pester.dev) 5.5 or later, but no domain and none of the modules above. They use fakes and never change Active Directory. The functions the script takes from the _OZO_ and _OZOStrings_ modules are read from their development copies, which must be cloned beside this repository (or in the folder named by the `OZO_DEV_MODULE_ROOT` environment variable); the tests never use copies installed from the PowerShell Gallery. One test file checks the real _ImportExcel_ module when it is installed, and is skipped when it isn't. Run them from a session that isn't elevated, in both editions of PowerShell:

```powershell
pwsh -NoProfile -File .\Tests\Invoke-UnitTests.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1
```

## Changelog
See the [change log](CHANGELOG.md). To report a security problem, see the [security policy](SECURITY.md).

## Related links
- [DSACL module documentation](https://github.com/SimonWahlin/DSACL/blob/master/docs)
- [Set-GPPermission](https://learn.microsoft.com/powershell/module/grouppolicy/set-gppermission)
- [Set-DfsnRoot](https://learn.microsoft.com/powershell/module/dfsn/set-dfsnroot)
- [Grant-DfsnAccess](https://learn.microsoft.com/powershell/module/dfsn/grant-dfsnaccess)
- [Grant-DfsrDelegation](https://learn.microsoft.com/powershell/module/dfsr/grant-dfsrdelegation)

## License
Copyright (C) 2025-2026 Andy Lievertz.

This script is free software, released under the [GNU General Public License, version 2 only (GPL-2.0-only)](LICENSE). It comes with no warranty, to the extent permitted by law; see sections 11 and 12 of the licence.

## Trademarks
Active Directory, BitLocker, Excel, PowerShell, Windows and Windows Server are trademarks of the Microsoft group of companies. Claude and Claude Code are trademarks of Anthropic. This project isn't affiliated with, sponsored by or endorsed by either company; their names are used only to identify the software that the script works with or was built with.

## Acknowledgements
Special thanks to my employer, [Sonic Healthcare USA](https://sonichealthcareusa.com), who supports the growth of my PowerShell skillset and enables me to contribute portions of my work product to the PowerShell community.

This project was developed with Claude (Anthropic) through Claude Code, working as a consultant alongside the agents Pshelly (PowerShell code and tests), PaulBlart (security review), Commela (comments and documentation), Contesta (test audit), Linny (DFS testing) and Lawra (licensing review). The consultant and the agents are all Claude, run with different instructions. The maintainer, Andy Lievertz, directed and reviewed all of this work and remains responsible for it.
