#Requires -Version 5.1
#Requires -Modules ActiveDirectory,DFSN,DFSR,GroupPolicy,@{ModuleName="DSACL";ModuleVersion="1.0.0"},@{ModuleName="ImportExcel";ModuleVersion="7.8.10"},@{ModuleName="OZO";ModuleVersion="1.9.1"},@{ModuleName="OZOAD";ModuleVersion="1.1.1"},@{ModuleName="OZOFiles";ModuleVersion="1.2.0"},@{ModuleName="OZOLogger";ModuleVersion="1.2.1"}

<#PSScriptInfo
    .VERSION 1.0.0
    .GUID 069ad55f-163a-4900-b35b-2a1100d64e81
    .AUTHOR Andy Lievertz <alievertz@onezeroone.dev>
    .COMPANYNAME One Zero One
    .COPYRIGHT Copyright (C) 2025-2026 Andy Lievertz. Released under the GNU General Public License, version 2 only (GPL-2.0-only).
    .TAGS
    .LICENSEURI https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/blob/main/LICENSE
    .PROJECTURI https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations
    .ICONURI
    .EXTERNALMODULEDEPENDENCIES ActiveDirectory,DFSN,DFSR,GroupPolicy
    .REQUIREDSCRIPTS
    .EXTERNALSCRIPTDEPENDENCIES
    .RELEASENOTES https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/blob/main/CHANGELOG.md
    .PRIVATEDATA
#>

<#
    .SYNOPSIS
    Grants the Active Directory, Group Policy and DFS permissions listed in a JSON configuration file.
    .DESCRIPTION
    WARNING: this script changes who controls your domain. It never takes back a permission that it granted. Some permissions let their holders take over computers, accounts or the whole domain, and the first permission on a DFS folder can hide the folder from everyone else; the Notes say what each permission really allows. Review the configuration and run the script with the WhatIf parameter first.

    The ozo-ad-manage-delegations script reads a JSON configuration file and grants the permissions it lists: delegations on organizational units (OUs), permissions on Group Policy objects (GPOs), administration of DFS namespace roots, access to DFS namespace folders, and delegations on DFS Replication groups. Each combination of a target, an identity and a permission is checked and then granted, and becomes one row of an Excel (.xlsx) results report.

    A permission is granted only if its target, its identity and its permission name all exist. A combination that fails a check or can't be granted is reported and makes the script exit with code 1, but doesn't stop the others. The script warns about permissions on the root of the domain or in the Domain Controllers OU, editing rights on the two default domain policies, very broad groups (unless they can only read or apply a GPO or see a DFS folder), wildcards that match replication groups, local accounts, and DFS folders that have no view permissions of their own; a warning doesn't stop a permission from being granted.

    The report lists only the permissions in this run's configuration. If it can't be written, the result of every permission is logged instead.
    .PARAMETER Configuration
    Specifies the path to the JSON configuration file. The default is ozo-ad-manage-delegations.json in the script's folder. If that file doesn't exist there but ad-create-delegations.json, the default of earlier versions, does, the script uses it and logs a warning.
    .PARAMETER OutDir
    Specifies the folder for the Excel results report. The default is the current location. If the folder isn't writable, the script logs a warning and uses the current location.
    .PARAMETER PassThru
    Writes one result object for each permission to the pipeline. By default, this script doesn't write objects to the pipeline.
    .PARAMETER WhatIf
    Shows what would happen if the script runs. The checks still run and messages are still logged; no permission is granted and no report is written. To check that OutDir is writable, the script still creates and deletes a temporary file there.
    .PARAMETER Confirm
    Prompts you for confirmation before granting each permission and before writing the Excel report. In a session that can't prompt, each of them fails.
    .EXAMPLE
    ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations" -WhatIf -PassThru
    Checks every permission in C:\Delegations\contoso.json and shows what would be granted, without granting anything. PassThru adds the messages, which say why a check failed.
    .EXAMPLE
    ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations"
    Grants the permissions in C:\Delegations\contoso.json and writes the report to C:\Delegations.
    .EXAMPLE
    ozo-ad-manage-delegations -Configuration "C:\Delegations\contoso.json" -OutDir "C:\Delegations" -PassThru | Where-Object { $_.Outcome -eq "Failed" }
    Grants the permissions and returns the ones that failed.
    .INPUTS
    None. You can't pipe objects to this script.
    .OUTPUTS
    None. By default, the script doesn't write objects to the pipeline. With the PassThru parameter, it writes one System.Management.Automation.PSCustomObject for each permission, with the properties Type, Target, Identity, Permission, Description, Validates, Success, Outcome and Messages. Outcome is Granted, WhatIf, Declined or Failed. Success is True only when the permission was granted.

    The exit code is 1 when the configuration or the environment is invalid, when the Active Directory schema couldn't be read, when any permission failed, when the report couldn't be written, or when an unexpected error stopped the script; otherwise it is 0.
    .LINK
    https://github.com/onezeroone-dev/OZO-AD-Manage-Delegations/blob/main/README.md
    .LINK
    https://github.com/SimonWahlin/DSACL/blob/master/docs
    .LINK
    https://learn.microsoft.com/powershell/module/grouppolicy/set-gppermission
    .LINK
    https://learn.microsoft.com/powershell/module/dfsn/set-dfsnroot
    .LINK
    https://learn.microsoft.com/powershell/module/dfsn/grant-dfsnaccess
    .LINK
    https://learn.microsoft.com/powershell/module/dfsr/grant-dfsrdelegation
    .NOTES
    Don't delegate on the root of the domain or on the Domain Controllers OU. Keep administrators' accounts, computers and groups, and the delegate groups themselves, out of delegated OUs. Use administrators' accounts only on computers that delegates don't control; anyone who can edit a GPO controls the computers it's linked to. Before you move a computer out of a staging OU, check its owner and its permissions, because the person who joined it usually owns it. Don't delegate group permissions on the OU that ADDefaultObjectsOUs names in the configuration for ozo-ad-manage-directory-objects, which moves the domain's default groups there: Active Directory protects Domain Admins and similar groups, but not others, such as Group Policy Creator Owners and DnsAdmins.

    What each OU permission allows its holder to do in the OU and, because every one is inherited, in all of its sub-OUs:

    CreateChildComputers, CreateChildContacts, CreateChildGroups and CreateChildUsers: create those objects. The creator owns, and so controls, each new object.

    CreateOUs: create OUs. The creator owns, and so fully controls, the new OU.

    DeleteChildComputers, DeleteChildContacts, DeleteChildGroups, DeleteChildUsers and DeleteOUs: delete those objects. DeleteOUs doesn't allow deleting the named OU itself.

    DomainJoinComputer: create computers and join them to the domain, and also take over every computer that's already there: reset its password, change its service principal names and DNS host name to anything, and change all of its account restrictions. Those are userAccountControl, the expiry date, and msDS-AllowedToActOnBehalfOfOtherIdentity (resource-based constrained delegation), which is likely to be enough to take the computer over. Use it only on a staging OU that holds nothing but new computers.

    EnableDisableComputers and EnableDisableUsers: enable and disable those accounts. Active Directory keeps that setting in userAccountControl, together with others, so the holder can also let an account have no password or one that never expires, store its password with reversible encryption, limit it to weak DES encryption, turn off Kerberos preauthentication (which lets an attacker guess the password offline), require a smart card or stop requiring one, or mark it as sensitive or unmark it. On their own, these permissions don't allow making an account trusted for delegation, or changing its password, expiry date, service principal names or msDS-AllowedToActOnBehalfOfOtherIdentity.

    FullControlComputers, FullControlContacts, FullControlGroups and FullControlUsers: do anything to those objects, including changing their permissions and owner. For users, that includes resetting anyone's password; for computers, taking them over and reading local administrator passwords that Windows LAPS stores unencrypted; for groups, adding anyone to them.

    FullControlOUs: do anything to the OUs below the named OU, but not to the named OU itself. The holder can grant themselves any permission on everything in those OUs.

    LinkGPO: link GPOs to OUs, and unlink, disable or enforce the links that are there.

    ModifyGroupMembership: add anyone to, or remove anyone from, every group.

    ReadBitLockerRecovery: read the BitLocker recovery passwords of every computer, including servers.

    ResetUserPasswords: reset the password of every user, including IT administrators.

    On Windows Server 2025 domain controllers, being able to create OUs, or having full control of them, can allow misuse of delegated managed service accounts (dMSAs). Keep domain controllers patched.

    To let someone move objects between OUs, grant the full control permission for that kind of object on the old OU, and the create permission on the new one. The delete and create permissions alone aren't enough, because a move also writes the object's name and cn (for an OU, name and ou).

    What the other permissions allow: GpoRead and GpoApply allow a group to read a GPO or have it applied. GpoEdit and GpoEditDeleteModifySecurity allow it to run its own code, as SYSTEM or as the user who signs in, wherever the GPO is linked; on either of the two default domain policies, that's equivalent to Domain Admin. A group that already has a higher permission on the GPO keeps it, and the result's messages say so; GpoApply is separate from the editing permissions, so a group can have both. If the group has a custom permission on the GPO, GpoRead and GpoEdit fail, because Windows doesn't replace it; change it in Group Policy Management. A DFSN root permission allows administering the namespace. A DFSN folder permission allows seeing the folder, and doesn't affect the permissions on its files. A DFSR permission allows administering the replication group; a wildcard in the group's name grants it on every group that matches.

    DFS folders: the first permission on a DFS folder replaces the view permissions that the folder inherits. If access-based enumeration is on for the namespace, now or later, everyone who isn't listed stops seeing the folder, though they can still open it by its path. List every group that should see it; listing Authenticated Users keeps it visible to everyone. To undo a permission on a folder, use Remove-DfsnAccess; Revoke-DfsnAccess adds a permission that denies access. The path of a folder can't contain wildcards.

    Anyone who can change the configuration file can use your domain rights, and the file may hold passwords for ozo-ad-manage-directory-objects. Keep it in a folder that only administrators can open (other users can read the script's own folder when the script is installed for all users). After an Invalid JSON error, close the PowerShell window before you share anything from it, because Windows PowerShell keeps the file's text in $Error. The Excel report shows who controls what, so treat it as sensitive too.

    Save the configuration file as UTF-8, with or without a byte order mark. Windows PowerShell also reads ANSI.

    Run this script as a user with the right to grant each permission (for example, a Domain Admin).

    Requires Windows PowerShell 5.1 (PowerShell 7 can't find the GroupPolicy module); the ActiveDirectory, DFSN, DFSR and GroupPolicy modules from the Remote Server Administration Tools; and these modules, at these versions or later: DSACL 1.0.0, ImportExcel 7.8.10, OZO 1.9.1, OZOAD 1.1.1, OZOFiles 1.2.0 and OZOLogger 1.2.1.

    Messages are written through OZOLogger to the Windows Event Log: to Applications and Services Logs > One Zero One > Operational when the One Zero One event provider is installed, and otherwise to Applications and Services Logs > Microsoft > Windows > PowerShell > Operational as event 4100. In an interactive session they're also written to the console, with one exception: each permission is logged as soon as it's granted, in the event log only, which leaves a record even if something stops the run. Writing to the event log doesn't support -WhatIf, so messages are logged even with -WhatIf.

    Known limitation: if the session's $ErrorActionPreference or $WarningPreference is Stop, or the script is started with -File and -ErrorAction Stop or -WarningAction Stop, an error or a warning before the script starts checking permissions stops it there, before it grants anything. Once it has started checking, it always finishes.

    Copyright (C) 2025-2026 Andy Lievertz. SPDX-License-Identifier: GPL-2.0-only. This program is free software; you can redistribute it and/or modify it under the terms of the GNU General Public License version 2 as published by the Free Software Foundation. It is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See https://www.gnu.org/licenses/old-licenses/gpl-2.0.html for details.
#>

# Parameters; Configuration has no default here, because Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of a script started with -File
[CmdletBinding(SupportsShouldProcess=$true)]
Param (
    [Parameter(Mandatory=$false,Position=0,HelpMessage="Specifies the path to the JSON configuration file.")][ValidateNotNullOrEmpty()][String]$Configuration,
    [Parameter(Mandatory=$false,Position=1,HelpMessage="Specifies the folder for the Excel results report.")][ValidateNotNullOrEmpty()][String]$OutDir = (Get-Location),
    [Parameter(Mandatory=$false,HelpMessage="Writes one result object for each permission to the pipeline.")][Switch]$PassThru
)

# Use strict mode to catch uninitialized variables and missing properties
Set-StrictMode -Version Latest

# CLASSES
# OZOMain class
Class OZOMain {
    # PROPERTIES: Booleans
    [Boolean] $Success = $true
    # PROPERTIES: Strings
    [String] $jsonPath  = $null
    [String] $OutDir    = $null
    [String] $excelPath = $null
    # PROPERTIES: Object Arrays
    [Object[]] $Json = @()
    # PROPERTIES: PSCustomObjects
    [PSCustomObject] $ozoLogger = $null
    # PROPERTIES: OZOPermission Lists
    [System.Collections.Generic.List[OZOPermission]] $Permissions = @()
    # PROPERTIES: Hidden PSCmdlets
    Hidden [System.Management.Automation.PSCmdlet] $ScriptCmdlet = $null
    # METHODS: Constructor method
    OZOMain([String]$Configuration,[String]$ScriptRoot,[String]$OutDir,[System.Management.Automation.PSCmdlet]$ScriptCmdlet) {
        # Set properties; ScriptCmdlet is the script's own $PSCmdlet, so methods can honour -WhatIf and -Confirm
        $this.ozoLogger    = (New-OZOLogger)
        $this.jsonPath     = $Configuration
        $this.OutDir       = $OutDir
        $this.ScriptCmdlet = $ScriptCmdlet
        # Log a process start message
        $this.ozoLogger.Write("Starting process.","Information")
        # Determine if no configuration was specified
        If ([String]::IsNullOrEmpty($Configuration)) {
            # No configuration was specified; use the default
            $this.SetDefaultConfiguration($ScriptRoot)
        }
        # Determine if the configuration and the environment are valid
        If ($this.ValidateConfiguration() -eq $true -And $this.ValidateEnvironment() -eq $true) {
            # Configuration and environment are valid; create every permission object before anything is granted
            $this.AddOUDelegations()
            $this.AddGPOPermissions()
            $this.AddDFSNRootPermissions()
            $this.AddDFSNFolderPermissions()
            $this.AddDFSRPermissions()
            # Grant the permissions
            $this.GrantPermissions()
            # Determine if writing the report failed
            If ($this.Report() -eq $false) {
                # Report failed; set Success
                $this.Success = $false
            }
        } Else {
            # Configuration or environment is invalid; set Success
            $this.Success = $false
        }
        # Determine if the process succeeded
        If ($this.Success -eq $true) {
            # Process succeeded; log a process end message
            $this.WriteLate("Process complete.","Information")
        } Else {
            # Process failed; log a process end message
            $this.WriteLate("Process complete with errors.","Warning")
        }
    }
    # METHODS: WriteLate method; logs a message once granting may have begun, when nothing may stop the report, the results or the exit code
    Hidden [Void] WriteLate([String]$Message,[String]$Level) {
        # Try to log the message
        Try {
            $this.ozoLogger.Write($Message,$Level)
            # Success
        } Catch {
            # Failure; the operator's preferences turned the console message into an exception, after it was written to the event log, so show it another way
            $Message | Out-Host
        }
    }
    # METHODS: WriteQuiet method; logs a message to the event log but not the console, when nothing may stop the report, the results or the exit code
    Hidden [Void] WriteQuiet([String]$Message,[String]$Level) {
        # Try to log the message with console output off
        Try {
            $this.ozoLogger.SetConsoleOutput("off")
            $this.ozoLogger.Write($Message,$Level)
            # Success
        } Catch {
            # Failure; the message may not have reached the event log, so show it instead
            $Message | Out-Host
        } Finally {
            # Turn console output on again for the other messages
            $this.ozoLogger.SetConsoleOutput("on")
        }
    }
    # METHODS: SetDefaultConfiguration method
    Hidden [Void] SetDefaultConfiguration([String]$ScriptRoot) {
        # Set the path of the default configuration, and of the default of versions before 1.0.0
        $this.jsonPath = (Join-Path -Path $ScriptRoot -ChildPath "ozo-ad-manage-delegations.json")
        [String] $oldPath = (Join-Path -Path $ScriptRoot -ChildPath "ad-create-delegations.json")
        # Determine if only the old default exists
        If ((Test-Path -LiteralPath $this.jsonPath -PathType Leaf) -eq $false -And (Test-Path -LiteralPath $oldPath -PathType Leaf) -eq $true) {
            # Only the old default exists; use it and log a warning
            $this.ozoLogger.Write(("Using the old default configuration file " + $oldPath + ". Please rename it to ozo-ad-manage-delegations.json."),"Warning")
            $this.jsonPath = $oldPath
        }
    }
    # METHODS: ValidateConfiguration method
    Hidden [Boolean] ValidateConfiguration() {
        # Control variable
        [Boolean] $Return = $true
        # Determine if the jsonPath is an existing file
        If ((Test-Path -LiteralPath $this.jsonPath -PathType Leaf) -eq $true) {
            # jsonPath is an existing file; try to read and parse it, through a variable so that Windows PowerShell 5.1 doesn't nest a top-level array
            Try {
                $Parsed = $this.ParseJson($this.ReadConfiguration())
                $this.Json = @($Parsed)
                # Success; count the parts of the JSON that are objects, without a pipeline, because module logging records what a command receives
                [Int32] $objectCount = 0
                ForEach ($jsonPart in $this.Json) {
                    # Determine if this part is an object
                    If ($null -ne $jsonPart -And $jsonPart.PSObject.BaseObject -Is [System.Management.Automation.PSCustomObject]) {
                        # This part is an object; count it
                        $objectCount++
                    }
                }
                # Determine if the JSON is not an object or an array of objects
                If ($objectCount -eq 0 -Or $objectCount -ne $this.Json.Count) {
                    # JSON is not an object; log an error
                    $this.ozoLogger.Write(("The JSON in " + $this.jsonPath + " is not an object."),"Error")
                    $Return = $false
                }
            } Catch {
                # Failure; log an error, leaving out the exception's message because it can quote the file, which may hold passwords for ozo-ad-manage-directory-objects
                $this.ozoLogger.Write(("Invalid JSON in " + $this.jsonPath + "."),"Error")
                $Return = $false
            }
        } Else {
            # jsonPath is not an existing file; log an error
            $this.ozoLogger.Write(("Could not read configuration file " + $this.jsonPath + "."),"Error")
            $Return = $false
        }
        # Return
        return $Return
    }
    # METHODS: ReadConfiguration method
    Hidden [String] ReadConfiguration() {
        # Try to read the file as strict UTF-8, or in the encoding that its byte order mark names; Windows PowerShell 5.1 would read UTF-8 without a byte order mark as ANSI
        Try {
            return [System.IO.File]::ReadAllText((Resolve-Path -LiteralPath $this.jsonPath -ErrorAction Stop).ProviderPath,[System.Text.UTF8Encoding]::new($false,$true))
        } Catch {
            # Failure; the file isn't UTF-8 or can't be read this way, so read it as earlier versions did
            return (Get-Content -LiteralPath $this.jsonPath -Raw -ErrorAction Stop)
        }
    }
    # METHODS: ParseJson method; calls the .NET method behind ConvertFrom-Json, because PowerShell's module logging would record the text given to ConvertFrom-Json
    Hidden [Object] ParseJson([String]$Text) {
        # Find the method's class through the command, which loads it; a class that isn't loaded can't be named here
        [Type] $JsonObject = (Get-Command -Name "Microsoft.PowerShell.Utility\ConvertFrom-Json" -CommandType Cmdlet -ErrorAction Stop).ImplementingType.Assembly.GetType("Microsoft.PowerShell.Commands.JsonObject")
        [System.Management.Automation.ErrorRecord] $ErrorRecord = $null
        # Parse the text; the method throws some errors and returns others in ErrorRecord
        $Return = $JsonObject::ConvertFromJson($Text,[ref]$ErrorRecord)
        # Determine if the method returned an error
        If ($null -ne $ErrorRecord) {
            # Method returned an error; throw it
            throw $ErrorRecord
        }
        # Return
        return $Return
    }
    # METHODS: ValidateEnvironment method
    Hidden [Boolean] ValidateEnvironment() {
        # Control variable
        [Boolean] $Return = $true
        # Get the folder for the report
        [String] $reportDir = $this.GetWritableDirectory($this.OutDir)
        # Determine if OutDir is not writable
        If ([String]::IsNullOrEmpty($reportDir)) {
            # OutDir is not writable; log a warning and fall back to the current location
            $this.ozoLogger.Write("Provided output directory is not writable.","Warning")
            $reportDir = $this.GetWritableDirectory((Get-Location).Path)
        }
        # Determine if no folder is writable
        If ([String]::IsNullOrEmpty($reportDir)) {
            # No folder is writable; log an error
            $this.ozoLogger.Write("Current directory is not writable; cannot proceed.","Error")
            $Return = $false
        } Else {
            # A folder is writable; set excelPath
            $this.excelPath = (Join-Path -Path $reportDir -ChildPath ((Get-OZO8601Date -Time) + "-ozo-ad-manage-delegations.xlsx"))
            $this.ozoLogger.Write(("Using " + $this.excelPath + " for the Excel report."),"Information")
        }
        # Return
        return $Return
    }
    # METHODS: GetWritableDirectory method
    Hidden [String] GetWritableDirectory([String]$Path) {
        # Control variable
        [String] $Return = ""
        # Try to resolve the path to a file system path
        Try {
            [System.Management.Automation.PathInfo] $pathInfo = (Resolve-Path -LiteralPath $Path -ErrorAction Stop)
            # Success; determine if the path is a file system directory
            If ($pathInfo.Provider.Name -eq "FileSystem" -And (Test-Path -LiteralPath $pathInfo.ProviderPath -PathType Container) -eq $true) {
                # Path is a file system directory; determine if it is writable; -WhatIf:$false because Test-OZOPath reports "not writable" with -WhatIf
                If ((Test-OZOPath -Path ([System.Management.Automation.WildcardPattern]::Escape($pathInfo.ProviderPath)) -Writable -WhatIf:$false -Confirm:$false) -eq $true) {
                    # Path is writable; set Return
                    $Return = $pathInfo.ProviderPath
                }
            }
        } Catch {
            # Failure; the path can't be used
            $Return = ""
        }
        # Return the full path, or an empty string if the path can't be used
        return $Return
    }
    # METHODS: GetEntries method
    Hidden [Object[]] GetEntries([String]$Key) {
        # Control variable
        [System.Collections.Generic.List[Object]] $Entries = @()
        # Iterate over the JSON objects
        ForEach ($jsonObject in $this.Json) {
            # Determine if the object has this key; look it up by name, because strict mode throws on a missing property
            If ($null -ne $jsonObject.PSObject.Properties[$Key]) {
                # Object has this key; iterate over its entries
                ForEach ($Entry in @($jsonObject.PSObject.Properties[$Key].Value)) {
                    # Determine if the entry is not null
                    If ($null -ne $Entry) {
                        # Entry is not null; add it to the list
                        $Entries.Add($Entry)
                    }
                }
            }
        }
        # Return
        return $Entries.ToArray()
    }
    # METHODS: GetValues method
    Hidden [String[]] GetValues([Object]$Entry,[String]$Key) {
        # Control variable; a missing key becomes one empty value, so it is reported as a failed permission instead of being ignored
        [String[]] $Return = @("")
        # Determine if the entry has a value for this key
        If ($null -ne $Entry.PSObject.Properties[$Key] -And $null -ne $Entry.PSObject.Properties[$Key].Value) {
            # Entry has a value; get it as an array of strings
            $Return = @($Entry.PSObject.Properties[$Key].Value | ForEach-Object { [String]$_ })
        }
        # Determine if the array is empty
        If ($Return.Count -eq 0) {
            # Array is empty; log a warning
            $this.ozoLogger.Write(("An entry in the configuration has an empty " + $Key + " list, so it grants nothing."),"Warning")
        }
        # Return
        return $Return
    }
    # METHODS: AddOUDelegations method
    Hidden [Void] AddOUDelegations() {
        # Get the entries
        [Object[]] $Entries = $this.GetEntries("ADOUDelegations")
        # Determine if there are entries to process
        If ($Entries.Count -gt 0) {
            # There are entries to process; get the schema map once, because it reads the whole AD schema
            $this.ozoLogger.Write("Processing Delegations.","Information")
            [Hashtable] $guidMap = $this.GetGuidMap()
            # Iterate over the entries
            ForEach ($Entry in $Entries) {
                # Iterate over the OUs
                ForEach ($ouDN in $this.GetValues($Entry,"OUs")) {
                    # Iterate over the Identities
                    ForEach ($Identity in $this.GetValues($Entry,"Identities")) {
                        # Iterate over the Permissions
                        ForEach ($Permission in $this.GetValues($Entry,"Permissions")) {
                            # Create an object for this OU + Identity + Permission
                            $this.Permissions.Add(([OUDelegation]::new($ouDN,$Identity,$Permission,$guidMap)))
                        }
                    }
                }
            }
        } Else {
            # There are no entries to process
            $this.ozoLogger.Write("No delegations to process.","Warning")
        }
    }
    # METHODS: GetGuidMap method
    Hidden [Hashtable] GetGuidMap() {
        # Control variable
        [Hashtable] $Return = @{}
        # Try to create the schema map
        Try {
            $Return = (New-OZOADGuidMap -ErrorAction Stop)
            # Success; determine if there is no map
            If ($null -eq $Return) {
                # There is no map; throw, so it is handled as a failure
                throw "New-OZOADGuidMap returned nothing."
            }
        } Catch {
            # Failure; log an error and set Success; delegations that need the map fail, and the others continue
            $this.ozoLogger.Write(("Could not read the AD schema. Error message is: " + $_),"Error")
            $this.Success = $false
            $Return = @{}
        }
        # Return
        return $Return
    }
    # METHODS: AddGPOPermissions method
    Hidden [Void] AddGPOPermissions() {
        # Get the entries
        [Object[]] $Entries = $this.GetEntries("ADGPOPermissions")
        # Determine if there are entries to process
        If ($Entries.Count -gt 0) {
            # There are entries to process; iterate over them
            $this.ozoLogger.Write("Processing GPO Permissions.","Information")
            ForEach ($Entry in $Entries) {
                # Iterate over the GPO Names
                ForEach ($gpoName in $this.GetValues($Entry,"GPONames")) {
                    # Iterate over the Group Names
                    ForEach ($Group in $this.GetValues($Entry,"GroupNames")) {
                        # Iterate over the Permissions
                        ForEach ($Permission in $this.GetValues($Entry,"Permissions")) {
                            # Create an object for this GPO Name + Group Name + Permission
                            $this.Permissions.Add(([GPOPermission]::new($gpoName,$Group,$Permission)))
                        }
                    }
                }
            }
        } Else {
            # There are no entries to process
            $this.ozoLogger.Write("No GPO permissions to process.","Warning")
        }
    }
    # METHODS: AddDFSNRootPermissions method
    Hidden [Void] AddDFSNRootPermissions() {
        # Get the entries
        [Object[]] $Entries = $this.GetEntries("ADDFSNRootPermissions")
        # Determine if there are entries to process
        If ($Entries.Count -gt 0) {
            # There are entries to process; iterate over them
            $this.ozoLogger.Write("Processing DFSN root permissions.","Information")
            ForEach ($Entry in $Entries) {
                # Iterate over the Roots
                ForEach ($dfsnRoot in $this.GetValues($Entry,"DFSNRoots")) {
                    # Iterate over the Identities
                    ForEach ($Identity in $this.GetValues($Entry,"Identities")) {
                        # Create an object for this Root + Identity
                        $this.Permissions.Add(([DFSNRootPermission]::new($dfsnRoot,$Identity)))
                    }
                }
            }
        } Else {
            # There are no entries to process
            $this.ozoLogger.Write("No DFSN root permissions to set.","Warning")
        }
    }
    # METHODS: AddDFSNFolderPermissions method
    Hidden [Void] AddDFSNFolderPermissions() {
        # Get the entries
        [Object[]] $Entries = $this.GetEntries("ADDFSNFolderPermissions")
        # Determine if there are entries to process
        If ($Entries.Count -gt 0) {
            # There are entries to process; iterate over them
            $this.ozoLogger.Write("Processing DFSN folder permissions.","Information")
            ForEach ($Entry in $Entries) {
                # Iterate over the Folders
                ForEach ($dfsnFolder in $this.GetValues($Entry,"DFSNFolders")) {
                    # Iterate over the Identities
                    ForEach ($Identity in $this.GetValues($Entry,"Identities")) {
                        # Create an object for this Folder + Identity
                        $this.Permissions.Add(([DFSNFolderPermission]::new($dfsnFolder,$Identity)))
                    }
                }
            }
        } Else {
            # There are no entries to process
            $this.ozoLogger.Write("No DFSN folder permissions to set.","Warning")
        }
    }
    # METHODS: AddDFSRPermissions method
    Hidden [Void] AddDFSRPermissions() {
        # Get the entries
        [Object[]] $Entries = $this.GetEntries("ADDFSRPermissions")
        # Determine if there are entries to process
        If ($Entries.Count -gt 0) {
            # There are entries to process; iterate over them
            $this.ozoLogger.Write("Processing DFSR Permissions.","Information")
            ForEach ($Entry in $Entries) {
                # Iterate over the Groups
                ForEach ($dfsrGroup in $this.GetValues($Entry,"DFSRGroups")) {
                    # Iterate over the Identities
                    ForEach ($Identity in $this.GetValues($Entry,"Identities")) {
                        # Create an object for this Group + Identity
                        $this.Permissions.Add(([DFSRPermission]::new($dfsrGroup,$Identity)))
                    }
                }
            }
        } Else {
            # There are no entries to process
            $this.ozoLogger.Write("No DFSR permissions to set.","Warning")
        }
    }
    # METHODS: GrantPermissions method
    Hidden [Void] GrantPermissions() {
        # Get the domain
        [Object] $Domain = $this.GetDomain()
        # Iterate over the permissions
        ForEach ($Permission in $this.Permissions) {
            # Try to check and grant this permission
            Try {
                # Check this permission
                $Permission.Check($Domain)
                # Iterate over its warnings
                ForEach ($Warning in $Permission.Warnings) {
                    # Log this warning, before anything is granted
                    $this.WriteLate(($Permission.Type + " " + $Permission.Description + ": " + $Warning),"Warning")
                }
                # Grant this permission
                $Permission.Run($this.ScriptCmdlet)
                # Success; determine if the permission was granted
                If ($Permission.Outcome -eq "Granted") {
                    # Permission was granted; log it now, so that there is a record even if something stops the run
                    $this.WriteQuiet([OZOMain]::GetGrantText($Permission),"Information")
                }
            } Catch {
                # Failure, such as a confirmation prompt that nobody can answer; add a message and carry on, because Run handles its own errors once it has begun to grant
                $Permission.Messages.Add("Stopped before granting " + $Permission.Type + ". Error message is: " + ([String]$_).Trim())
            }
        }
        # Get the number of permissions that failed
        [Int32] $failedCount = @($this.Permissions | Where-Object { $_.Outcome -eq "Failed" }).Count
        # Determine if any permission failed
        If ($failedCount -gt 0) {
            # At least one permission failed; log a warning and set Success
            $this.WriteLate(([String]$failedCount + " of " + $this.Permissions.Count + " permissions failed."),"Warning")
            $this.Success = $false
        }
    }
    # METHODS: GetDomain method
    Hidden [Object] GetDomain() {
        # Control variable
        [Object] $Return = $null
        # Determine if there are permissions
        If ($this.Permissions.Count -gt 0) {
            # There are permissions; try to get the domain
            Try {
                $Return = (Get-ADDomain -ErrorAction Stop)
                # Success
            } Catch {
                # Failure; log a warning and carry on, because only the warnings and the form of the account names need the domain
                $this.WriteLate(("Could not read the domain's details, so this run can't warn about the Domain Controllers OU and doesn't add the domain's name to account names. Error message is: " + $_),"Warning")
            }
        }
        # Return
        return $Return
    }
    # METHODS: GetCellText method; returns text that ImportExcel won't write as a formula, which text that starts with an equals sign becomes
    Static [String] GetCellText([String]$Text) {
        # Determine if the text starts with an equals sign
        If ($Text.StartsWith("=",[System.StringComparison]::Ordinal) -eq $true) {
            # Text starts with an equals sign; put an apostrophe before it
            return ("'" + $Text)
        }
        # Return
        return $Text
    }
    # METHODS: GetResultText method; returns a permission's result as one line of text
    Static [String] GetResultText([OZOPermission]$Permission) {
        # Control variable
        [String] $Return = ("Result: " + $Permission.Type + ": " + $Permission.Description + ": " + $Permission.Outcome)
        # Determine if the permission has any messages
        If ($Permission.Messages.Count -gt 0) {
            # Permission has messages; add them
            $Return += (": " + ($Permission.Messages -Join "; "))
        }
        # Return
        return $Return
    }
    # METHODS: GetGrantText method; returns a granted permission as one line of text, without its warnings, which were logged before it was granted
    Static [String] GetGrantText([OZOPermission]$Permission) {
        # Return
        return ((@("Granted " + $Permission.Type + ": " + $Permission.Description) + @($Permission.Messages | Where-Object { $_ -NotLike "WARNING: *" })) -Join ": ")
    }
    # METHODS: Report method
    Hidden [Boolean] Report() {
        # Control variable
        [Boolean] $Return = $true
        # Set the worksheets; each permission type has a worksheet name and the heading of its first column
        [Object[]] $Sheets = @(
            @{ Type = "OU delegation";          Name = "Delegations";             Heading = "Delegation"             }
            @{ Type = "GPO permission";         Name = "GPO Permissions";         Heading = "GPO Permission"         }
            @{ Type = "DFSN root permission";   Name = "DFSN Root Permissions";   Heading = "DFSN Root Permission"   }
            @{ Type = "DFSN folder permission"; Name = "DFSN Folder Permissions"; Heading = "DFSN Folder Permission" }
            @{ Type = "DFSR permission";        Name = "DFSR Permissions";        Heading = "DFSR Permission"        }
        )
        # Determine if no permissions were processed
        If ($this.Permissions.Count -eq 0) {
            # No permissions were processed; warn that there is no report, which is not a failure
            $this.WriteLate("No objects were processed.","Warning")
            # Return
            return $Return
        }
        # Determine if session is interactive
        If ([Environment]::UserInteractive -eq $true) {
            # Session is interactive; iterate over the worksheets to produce output for the operator
            ForEach ($Sheet in $Sheets) {
                # Show the permissions of this type
                $this.GetRows($Sheet.Type) | Select-Object -Property @{Name=$Sheet.Heading;Expression={$_.Description}},Success,Outcome | Format-Table | Out-Host
            }
        }
        # Try to export the report
        Try {
            # Determine if ShouldProcess allows the report; ShouldProcess honours -WhatIf and -Confirm, and throws if it can't prompt the operator
            If ($this.ScriptCmdlet.ShouldProcess($this.excelPath,"Export Excel report")) {
                # Report is allowed; iterate over the worksheets
                ForEach ($Sheet in $Sheets) {
                    # Export the permissions of this type
                    $this.GetRows($Sheet.Type) | Select-Object -Property @{Name=$Sheet.Heading;Expression={[OZOMain]::GetCellText($_.Description)}},Success,@{Name="Messages";Expression={[OZOMain]::GetCellText($_.Messages -Join "; ")}} | Export-Excel -WorksheetName $Sheet.Name -Path $this.excelPath -NoHyperLinkConversion "*" -ErrorAction Stop
                }
                # Determine if the report does not exist
                If ((Test-Path -LiteralPath $this.excelPath -PathType Leaf) -eq $false) {
                    # Report does not exist; throw, so it is handled as a failure
                    throw "The file does not exist."
                }
                # Success; log the report path
                $this.WriteLate(("For additional information, please see " + $this.excelPath + "."),"Information")
            }
        } Catch {
            # Failure; iterate over the permissions
            [String] $Failure = $_.Exception.Message
            ForEach ($Permission in $this.Permissions) {
                # Log this permission's result, because the log is now the only record of it
                $this.WriteLate([OZOMain]::GetResultText($Permission),"Information")
            }
            # Log an error
            $this.WriteLate(("Failed to write " + $this.excelPath + " with error " + $Failure + "."),"Error")
            $Return = $false
        }
        # Return
        return $Return
    }
    # METHODS: GetRows method
    Hidden [Object[]] GetRows([String]$Type) {
        # Return the permissions of this type
        return @($this.Permissions | Where-Object { $_.Type -eq $Type })
    }
    # METHODS: GetResults method
    [Object[]] GetResults() {
        # Return the permissions as plain objects for the pipeline; the comma keeps Messages an array when it has one element
        return @($this.Permissions | Select-Object -Property Type,Target,Identity,Permission,Description,Validates,Success,Outcome,@{Name="Messages";Expression={,$_.Messages.ToArray()}})
    }
}

# OZOPermission class; the base class of every permission, which checks a permission and then grants it
Class OZOPermission {
    # PROPERTIES: Booleans
    [Boolean] $Success   = $false
    [Boolean] $Validates = $false
    # PROPERTIES: Strings; Outcome is Granted, WhatIf, Declined or Failed
    [String] $Type        = $null
    [String] $Target      = $null
    [String] $Identity    = $null
    [String] $Permission  = $null
    [String] $Description = $null
    [String] $Outcome     = "Failed"
    # PROPERTIES: String Lists
    [System.Collections.Generic.List[String]] $Messages = @()
    [System.Collections.Generic.List[String]] $Warnings = @()
    # PROPERTIES: Hidden Objects; Domain is what Get-ADDomain returned, or null
    Hidden [Object] $Domain = $null
    # PROPERTIES: Hidden Strings; Account is the name that GPO and DFS cmdlets are given, and Sid is the identity's security identifier
    Hidden [String] $Account = $null
    Hidden [String] $Sid     = $null
    # PROPERTIES: Hidden Strings; LocalName is the full name of an identity that is a local account, or null
    Hidden [String] $LocalName = $null
    # PROPERTIES: Static Hashtables; BroadSids holds the well-known identities that include almost everyone, or anyone
    Static [Hashtable] $BroadSids = @{
        "S-1-1-0"      = "Everyone"
        "S-1-5-2"      = "Network"
        "S-1-5-4"      = "Interactive"
        "S-1-5-7"      = "Anonymous Logon"
        "S-1-5-11"     = "Authenticated Users"
        "S-1-5-15"     = "This Organization"
        "S-1-5-32-545" = "Users"
        "S-1-5-32-546" = "Guests"
        "S-1-5-32-554" = "Pre-Windows 2000 Compatible Access"
    }
    # PROPERTIES: Static Hashtables; BroadRids holds the same for the groups of a domain, by the last part of their SIDs
    Static [Hashtable] $BroadRids = @{
        "513" = "Domain Users"
        "514" = "Domain Guests"
        "515" = "Domain Computers"
    }
    # METHODS: Check method; checks the permission and collects its warnings, without changing anything
    [Void] Check([Object]$Domain) {
        # Set properties and check the permission
        $this.Domain    = $Domain
        $this.Validates = $this.Validate()
        # Determine if the permission does not validate
        If ($this.Validates -eq $false) {
            # Permission does not validate; add a message and return
            $this.Messages.Add($this.Type + " does not validate")
            return
        }
        # Iterate over the warnings
        ForEach ($Warning in @($this.GetTargetWarning(),$this.GetIdentityWarning(),$this.GetLocalWarning())) {
            # Determine if there is a warning
            If ([String]::IsNullOrEmpty($Warning) -eq $false) {
                # There is a warning; add it; a warning never stops the permission from being granted
                $this.Warnings.Add($Warning)
                $this.Messages.Add("WARNING: " + $Warning)
            }
        }
    }
    # METHODS: GetTargetWarning method; classes with sensitive targets replace it
    Hidden [String] GetTargetWarning() {
        # Return an empty string; there is no warning
        return ""
    }
    # METHODS: GetLocalWarning method
    Hidden [String] GetLocalWarning() {
        # Determine if the identity is not a local account
        If ([String]::IsNullOrEmpty($this.LocalName)) {
            # Identity is not a local account; return an empty string
            return ""
        }
        # Return
        return ("the identity isn't in AD and is a local account on this computer (" + $this.LocalName + ")")
    }
    # METHODS: GetIdentityWarning method; classes where a very broad group is normal replace it
    Hidden [String] GetIdentityWarning() {
        # Control variable
        [String] $Name = ""
        # Determine if the identity is a well-known identity that includes almost everyone
        If ([OZOPermission]::BroadSids.ContainsKey($this.Sid)) {
            # Identity is well known; get its usual name
            $Name = [OZOPermission]::BroadSids[$this.Sid]
        # ElseIf determine if the identity is one of a domain's groups that include almost everyone
        } ElseIf ($this.Sid -Match '^S-1-5-21-\d+-\d+-\d+-(51[345])$') {
            # Identity is one of a domain's groups; get its usual name
            $Name = [OZOPermission]::BroadRids[$Matches[1]]
        }
        # Determine if there is no name
        If ([String]::IsNullOrEmpty($Name)) {
            # There is no name; return an empty string
            return ""
        }
        # Return
        return ("the identity is a very broad group (" + $Name + "), so this permission reaches far more accounts than a delegation normally should")
    }
    # METHODS: Run method; grants a permission that Check found valid; this is the only method that calls Grant
    [Void] Run([System.Management.Automation.PSCmdlet]$ScriptCmdlet) {
        # Determine if the permission does not validate
        If ($this.Validates -eq $false) {
            # Permission does not validate; return without granting anything
            return
        }
        # Set the text for ShouldProcess, and a variable for the reason it declines
        [String] $Text = ("Grant " + $this.Type + ": " + $this.Description)
        [System.Management.Automation.ShouldProcessReason] $Reason = "None"
        # Determine if ShouldProcess allows the permission; ShouldProcess honours -WhatIf and -Confirm
        If ($ScriptCmdlet.ShouldProcess($Text,($Text + "?"),"Confirm",[ref]$Reason)) {
            # Permission is allowed; try to grant it
            Try {
                $this.Grant()
                # Success
                $this.Success = $true
                $this.Outcome = "Granted"
            } Catch {
                # Failure; keep the Failed outcome and add a message
                $this.Messages.Add("Error granting " + $this.Type + ". Error message is: " + ([String]$_).Trim())
            }
        # ElseIf determine if ShouldProcess declined because of -WhatIf
        } ElseIf ($Reason -eq "WhatIf") {
            # Declined because of -WhatIf
            $this.Outcome = "WhatIf"
            $this.Messages.Add("What if: this permission would be granted")
        } Else {
            # Declined at the prompt
            $this.Outcome = "Declined"
            $this.Messages.Add("Declined at the confirmation prompt; this permission was not granted")
        }
    }
    # METHODS: Validate method; each class replaces it
    Hidden [Boolean] Validate() {
        # Throw, because a class that doesn't replace this method has a bug
        throw "Validate is not implemented."
    }
    # METHODS: Grant method; each class replaces it
    Hidden [Void] Grant() {
        # Throw, because a class that doesn't replace this method has a bug
        throw "Grant is not implemented."
    }
    # METHODS: GetIdentityObject method
    Hidden [Object] GetIdentityObject() {
        # Escape the characters that are special in an LDAP filter; the backslash must be first
        [String] $Escaped = $this.Identity.Replace("\","\5c").Replace("*","\2a").Replace("(","\28").Replace(")","\29")
        # Get the AD objects with this sAMAccountName
        [Object[]] $adObjects = @(Get-ADObject -LDAPFilter ("(sAMAccountName=" + $Escaped + ")") -Properties objectSid,sAMAccountName -ErrorAction Stop | Where-Object { $null -ne $_ })
        # Determine if there is exactly one object
        If ($adObjects.Count -eq 1) {
            # There is exactly one object; return it
            return $adObjects[0]
        }
        # Return null
        return $null
    }
    # METHODS: ValidateAccount method; for GPO, DFSN and DFSR permissions, whose cmdlets take an account name
    Hidden [Boolean] ValidateAccount([String]$Label) {
        # Determine if Identity is empty or null
        If ([String]::IsNullOrEmpty($this.Identity)) {
            # Identity is empty or null
            $this.Messages.Add($Label + " cannot be empty or null")
            # Return
            return $false
        }
        # Try to find the Identity in AD
        Try {
            [Object] $adObject = $this.GetIdentityObject()
            # Determine if the Identity is the sAMAccountName of an AD object
            If ($null -ne $adObject) {
                # Identity is in AD; set properties
                $this.Account = $this.Identity
                $this.Sid     = [String]$adObject.objectSid
                # Determine if the domain is known and the object belongs to it; a built-in group such as Administrators doesn't
                If ($null -ne $this.Domain -And $this.Sid -Like "S-1-5-21-*") {
                    # Object belongs to the domain; add the domain's name, so that a local account with the same name can't be used instead
                    $this.Account = ([String]$this.Domain.NetBIOSName + "\" + [String]$adObject.sAMAccountName)
                }
                # Return
                return $true
            }
        } Catch {
            # Failure
            $this.Messages.Add("Could not look up " + $Label + " in AD. Error message is: " + $_)
            # Return
            return $false
        }
        # Try to translate the Identity to a SID; this accepts DOMAIN\Name, and well-known principals such as Authenticated Users, which have no sAMAccountName
        Try {
            [Object] $sidObject = (New-Object -TypeName System.Security.Principal.NTAccount -ArgumentList $this.Identity).Translate([System.Security.Principal.SecurityIdentifier])
            # Success
            $this.Account = $this.Identity
            $this.Sid     = [String]$sidObject
            # Try to translate the SID back to a full name
            Try {
                [String] $fullName = [String]$sidObject.Translate([System.Security.Principal.NTAccount])
                # Success; determine if the Identity is a local account, whose full name starts with this computer's name; a domain controller has none
                If ($fullName.StartsWith(($Env:COMPUTERNAME + "\"),[System.StringComparison]::OrdinalIgnoreCase)) {
                    # Identity is a local account; set LocalName, so that the permission has a warning
                    $this.LocalName = $fullName
                }
            } Catch {
                # Failure; the full name is needed only for a warning, so carry on without it
                $this.LocalName = $null
            }
            # Return
            return $true
        } Catch {
            # Failure
            $this.Messages.Add($Label + " does not exist in AD")
        }
        # Return
        return $false
    }
}

# OUDelegation class
Class OUDelegation : OZOPermission {
    # PROPERTIES: Hidden Strings; the distinguished names that AD returned
    Hidden [String] $identityDN = $null
    Hidden [String] $targetDN   = $null
    # PROPERTIES: Hidden Hashtables
    Hidden [Hashtable] $guidMap = @{}
    # PROPERTIES: Static Hashtables; Catalogue holds the DSACL command that grants each permission, and its arguments other than TargetDN and DelegateDN; Schema holds the arguments that take the schema GUID of a class or an attribute, and its name
    Static [Hashtable] $Catalogue = @{
        CreateChildComputers   = @{ Command = "Add-DSACLCreateChild";       Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        CreateChildContacts    = @{ Command = "Add-DSACLCreateChild";       Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        CreateChildGroups      = @{ Command = "Add-DSACLCreateChild";       Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        CreateChildUsers       = @{ Command = "Add-DSACLCreateChild";       Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        CreateOUs              = @{ Command = "Add-DSACLCreateChild";       Arguments = @{ AccessType = "Allow" }; Schema = @{ ObjectTypeGuid = "organizationalUnit" } }
        DeleteChildComputers   = @{ Command = "Add-DSACLDeleteChild";       Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        DeleteChildContacts    = @{ Command = "Add-DSACLDeleteChild";       Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        DeleteChildGroups      = @{ Command = "Add-DSACLDeleteChild";       Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        DeleteChildUsers       = @{ Command = "Add-DSACLDeleteChild";       Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        DeleteOUs              = @{ Command = "Add-DSACLDeleteChild";       Arguments = @{ AccessType = "Allow" }; Schema = @{ ObjectTypeGuid = "organizationalUnit" } }
        DomainJoinComputer     = @{ Command = "Add-DSACLJoinDomain";        Arguments = @{ AllowCreate = $true } }
        EnableDisableComputers = @{ Command = "Add-DSACLCustom";            Arguments = @{ ActiveDirectoryRights = "WriteProperty"; AccessControlType = "Allow"; InheritanceType = "Descendents" }; Schema = @{ ObjectType = "userAccountControl"; InheritedObjectType = "computer" } }
        EnableDisableUsers     = @{ Command = "Add-DSACLCustom";            Arguments = @{ ActiveDirectoryRights = "WriteProperty"; AccessControlType = "Allow"; InheritanceType = "Descendents" }; Schema = @{ ObjectType = "userAccountControl"; InheritedObjectType = "user" } }
        FullControlComputers   = @{ Command = "Add-DSACLFullControl";       Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        FullControlContacts    = @{ Command = "Add-DSACLFullControl";       Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        FullControlGroups      = @{ Command = "Add-DSACLFullControl";       Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        FullControlUsers       = @{ Command = "Add-DSACLFullControl";       Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        FullControlOUs         = @{ Command = "Add-DSACLFullControl";       Arguments = @{ AccessType = "Allow" }; Schema = @{ ObjectTypeGuid = "organizationalUnit" } }
        LinkGPO                = @{ Command = "Add-DSACLLinkGPO";           Arguments = @{ AccessType = "Allow" } }
        ModifyGroupMembership  = @{ Command = "Add-DSACLManageGroupMember"; Arguments = @{ AccessType = "Allow" } }
        ReadBitLockerRecovery  = @{ Command = "Add-DSACLCustom";            Arguments = @{ ActiveDirectoryRights = "ReadProperty, ExtendedRight"; AccessControlType = "Allow"; ObjectType = [Guid]::Empty; InheritanceType = "All" }; Schema = @{ InheritedObjectType = "msFVE-RecoveryInformation" } }
        ResetUserPasswords     = @{ Command = "Add-DSACLResetPassword";     Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
    }
    # PROPERTIES: Static Hashtables; Aliases holds other names that are accepted for a permission
    Static [Hashtable] $Aliases = @{
        DeleteChildUser = "DeleteChildUsers"
    }
    # METHODS: Constructor method
    OUDelegation([String]$ouDN,[String]$Identity,[String]$Permission,[Hashtable]$guidMap) {
        # Set properties
        $this.Type        = "OU delegation"
        $this.Target      = $ouDN
        $this.Identity    = $Identity
        $this.Permission  = $Permission
        $this.Description = ($Permission + " for " + $Identity + " on " + $ouDN)
        $this.guidMap     = $guidMap
    }
    # METHODS: GetLdapPathDN method; DSACL puts the distinguished name in an LDAP:// path, where a slash that isn't escaped ends the server name
    Static [String] GetLdapPathDN([String]$DistinguishedName) {
        # Return the distinguished name with its slashes escaped
        return $DistinguishedName.Replace("/","\/")
    }
    # METHODS: GetTargetWarning method
    Hidden [String] GetTargetWarning() {
        # Determine if the target is the root of a domain
        If ($this.targetDN -Like "DC=*") {
            # Target is the root of a domain
            return "the target is the root of the domain, so this permission reaches every object of its kind in the domain"
        }
        # Determine if the target is the Domain Controllers OU or is in it
        If ($null -ne $this.Domain -And ("," + $this.targetDN).EndsWith(("," + $this.Domain.DomainControllersContainer),[System.StringComparison]::OrdinalIgnoreCase)) {
            # Target is the Domain Controllers OU or is in it
            return "the target is in the Domain Controllers OU, and whoever controls a domain controller controls the domain"
        }
        # Return an empty string; there is no warning
        return ""
    }
    # METHODS: GetDefinition method
    Hidden [Hashtable] GetDefinition() {
        # Set the catalogue name
        [String] $Name = $this.Permission
        # Determine if the permission is an alias
        If ([OUDelegation]::Aliases.ContainsKey($Name)) {
            # Permission is an alias; use the name it stands for
            $Name = [OUDelegation]::Aliases[$Name]
        }
        # Return the definition, or null if the permission is not in the catalogue
        return [OUDelegation]::Catalogue[$Name]
    }
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable
        [Boolean] $Return = $true
        # Determine if the OU is empty or null
        If ([String]::IsNullOrEmpty($this.Target)) {
            # OU is empty or null
            $this.Messages.Add("OU cannot be empty or null")
            $Return = $false
        } Else {
            # OU is not empty or null; try to get its ACL, with Get-ADObject because the AD: drive can't find an OU whose name contains a comma
            Try {
                # Determine if the OU is not a distinguished name; Get-ADObject also accepts a GUID, but DSACL doesn't
                If ($this.Target -NotLike "*=*") {
                    # OU is not a distinguished name; throw, so it is handled as a failure
                    throw "It is not a distinguished name."
                }
                [Object] $ouObject = (Get-ADObject -Identity $this.Target -Properties nTSecurityDescriptor -ErrorAction Stop)
                # Determine if the ACL can't be read
                If ($null -eq $ouObject.nTSecurityDescriptor) {
                    # ACL can't be read; throw, so it is handled as a failure
                    throw "Its security descriptor can't be read."
                }
                # Success; keep the distinguished name that AD returned, so that what is granted is what was checked
                $this.targetDN = $ouObject.DistinguishedName
            } Catch {
                # Failure
                $this.Messages.Add("Unable to obtain ACL for " + $this.Target + ". Error message is: " + $_)
                $Return = $false
            }
        }
        # Determine if Identity is empty or null
        If ([String]::IsNullOrEmpty($this.Identity)) {
            # Identity is empty or null
            $this.Messages.Add("Identity cannot be empty or null")
            $Return = $false
        } Else {
            # Identity is not empty or null; try to get its distinguished name, which DSACL needs
            Try {
                [Object] $adObject = $this.GetIdentityObject()
                # Success; determine if the identity was not found
                If ($null -eq $adObject) {
                    # Identity was not found
                    $this.Messages.Add("Identity does not exist in AD")
                    $Return = $false
                } Else {
                    # Identity was found; set properties
                    $this.identityDN = $adObject.DistinguishedName
                    $this.Sid        = [String]$adObject.objectSid
                }
            } Catch {
                # Failure
                $this.Messages.Add("Could not look up Identity in AD. Error message is: " + $_)
                $Return = $false
            }
        }
        # Determine if Permission is null or empty
        If ([String]::IsNullOrEmpty($this.Permission)) {
            # Permission is null or empty
            $this.Messages.Add("Permission cannot be empty or null")
            # Return
            return $false
        }
        # Get the definition of the permission
        [Hashtable] $Definition = $this.GetDefinition()
        # Determine if the permission is not in the catalogue
        If ($null -eq $Definition) {
            # Permission is not in the catalogue
            $this.Messages.Add("Permission does not exist")
            $Return = $false
        # ElseIf determine if the permission needs the GUIDs of schema classes or attributes
        } ElseIf ($Definition.ContainsKey("Schema")) {
            # Permission needs GUIDs; iterate over the names
            ForEach ($schemaName in $Definition["Schema"].Values) {
                # Determine if the name is missing; without its GUID, the permission would apply to every class or property
                If ($null -eq $this.guidMap[$schemaName]) {
                    # Name is missing
                    $this.Messages.Add("The AD schema has no class or attribute named " + $schemaName)
                    $Return = $false
                }
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Get the definition of the permission, and a copy of its arguments so the catalogue isn't changed
        [Hashtable] $Definition = $this.GetDefinition()
        [String] $Command = $Definition["Command"]
        [Hashtable] $Parameters = $Definition["Arguments"].Clone()
        # Add the OU and the identity
        $Parameters["TargetDN"]   = [OUDelegation]::GetLdapPathDN($this.targetDN)
        $Parameters["DelegateDN"] = [OUDelegation]::GetLdapPathDN($this.identityDN)
        # Determine if the permission needs the GUIDs of schema classes or attributes
        If ($Definition.ContainsKey("Schema")) {
            # Permission needs GUIDs; iterate over the arguments that take them
            ForEach ($Name in $Definition["Schema"].Keys) {
                # Add this GUID
                $Parameters[$Name] = [Guid]$this.guidMap[$Definition["Schema"][$Name]]
            }
        }
        # Grant the permission
        & $Command @Parameters -ErrorAction Stop | Out-Null
    }
}

# GPOPermission class
Class GPOPermission : OZOPermission {
    # PROPERTIES: Static String Arrays
    Static [String[]] $Catalogue = @("GpoRead","GpoApply","GpoEdit","GpoEditDeleteModifySecurity")
    Static [String[]] $ReadLevels = @("GpoRead","GpoApply")
    # PROPERTIES: Static String Arrays; the GUIDs of the Default Domain Policy and the Default Domain Controllers Policy, which are the same in every domain
    Static [String[]] $DefaultPolicies = @("31b2f340-016d-11d2-945f-00c04fb984f9","6ac1786c-016f-11d2-945f-00c04fb984f9")
    # PROPERTIES: Static Hashtables; HigherLevels holds the levels that Set-GPPermission keeps instead of granting a lower one, highest first; GpoApply is separate from editing, so a group can have both
    Static [Hashtable] $HigherLevels = @{
        GpoRead = @("GpoEditDeleteModifySecurity","GpoEdit","GpoApply")
        GpoEdit = @("GpoEditDeleteModifySecurity")
    }
    # PROPERTIES: Hidden Strings
    Hidden [String] $gpoId = $null
    # METHODS: Constructor method
    GPOPermission([String]$gpoName,[String]$Group,[String]$Permission) {
        # Set properties
        $this.Type        = "GPO permission"
        $this.Target      = $gpoName
        $this.Identity    = $Group
        $this.Permission  = $Permission
        $this.Description = ($Permission + " for " + $Group + " on " + $gpoName)
    }
    # METHODS: GetTargetWarning method
    Hidden [String] GetTargetWarning() {
        # Determine if the GPO is a default policy and the permission is more than reading or applying it
        If ([GPOPermission]::DefaultPolicies -Contains $this.gpoId -And [GPOPermission]::ReadLevels -NotContains $this.Permission) {
            # Permission allows editing a default policy
            return "the GPO is one of the two default domain policies, and whoever can edit it can take control of the domain"
        }
        # Return an empty string; there is no warning
        return ""
    }
    # METHODS: ValidateExisting method; returns false if a permission that the group already has would stop this one from being granted
    Hidden [Boolean] ValidateExisting() {
        # Determine if Set-GPPermission always grants this permission
        If ([GPOPermission]::HigherLevels.ContainsKey($this.Permission) -eq $false) {
            # Set-GPPermission always grants this permission; return
            return $true
        }
        # Try to get the levels that the group already has, leaving out the ones that deny access
        [String[]] $Levels = @()
        Try {
            $Levels = @(Get-GPPermission -Name $this.Target -All -ErrorAction Stop | Where-Object { [String]$_.Trustee.Sid -eq $this.Sid -And $_.Denied -eq $false } | ForEach-Object { [String]$_.Permission })
            # Success
        } Catch {
            # Failure; add a message and carry on, because the permission can be granted without knowing this
            $this.Messages.Add("Could not read the GPO's permissions. Error message is: " + ([String]$_).Trim())
        }
        # Iterate over the higher levels
        ForEach ($Level in [GPOPermission]::HigherLevels[$this.Permission]) {
            # Determine if the group has this level
            If ($Levels -Contains $Level) {
                # Group has this level; add a message and return, because the group has at least what the configuration asks for
                $this.Messages.Add("The group already has the higher permission " + $Level + " on this GPO, which is kept")
                return $true
            }
        }
        # Determine if the group has a custom permission; Set-GPPermission then grants nothing, and reports no error
        If ($Levels -Contains "GpoCustom") {
            # Group has a custom permission
            $this.Messages.Add("The group already has a custom permission on this GPO, so " + $this.Permission + " can't be granted; change the group's permissions in Group Policy Management")
            return $false
        }
        # Return
        return $true
    }
    # METHODS: GetIdentityWarning method
    Hidden [String] GetIdentityWarning() {
        # Determine if the permission is only reading or applying the GPO, which is normal for a very broad group
        If ([GPOPermission]::ReadLevels -Contains $this.Permission) {
            # Permission is normal; return an empty string
            return ""
        }
        # Return the warning of the base class, if any
        return ([OZOPermission]$this).GetIdentityWarning()
    }
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable; check the group
        [Boolean] $Return = $this.ValidateAccount("Group")
        # Determine if the GPO name is null or empty
        If ([String]::IsNullOrEmpty($this.Target)) {
            # GPO name is null or empty
            $this.Messages.Add("GpoName cannot be empty or null")
            $Return = $false
        } Else {
            # GPO name is not null or empty; try to get the GPO
            Try {
                [Object] $Gpo = (Get-GPO -Name $this.Target -ErrorAction Stop)
                # Determine if no GPO was found
                If ($null -eq $Gpo) {
                    # No GPO was found
                    $this.Messages.Add("GPO does not exist in AD")
                    $Return = $false
                } Else {
                    # GPO was found; keep its GUID
                    $this.gpoId = [String]$Gpo.Id
                }
            } Catch {
                # Failure
                $this.Messages.Add("GPO does not exist in AD. Error message is: " + $_)
                $Return = $false
            }
        }
        # Determine if Permission is null or empty
        If ([String]::IsNullOrEmpty($this.Permission)) {
            # Permission is null or empty
            $this.Messages.Add("Permission cannot be empty or null")
            $Return = $false
        # ElseIf determine if the permission is not in the catalogue
        } ElseIf ([GPOPermission]::Catalogue -NotContains $this.Permission) {
            # Permission is not in the catalogue
            $this.Messages.Add("Permission is not handled")
            $Return = $false
        }
        # Determine if everything is valid so far
        If ($Return) {
            # Everything is valid so far; check the permissions that the group already has
            $Return = $this.ValidateExisting()
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Set-GPPermission -Name $this.Target -TargetName $this.Account -TargetType Group -PermissionLevel $this.Permission -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# DFSNRootPermission class
Class DFSNRootPermission : OZOPermission {
    # METHODS: Constructor method
    DFSNRootPermission([String]$dfsnRoot,[String]$Identity) {
        # Set properties
        $this.Type        = "DFSN root permission"
        $this.Target      = $dfsnRoot
        $this.Identity    = $Identity
        $this.Description = ("Permission for " + $Identity + " on " + $dfsnRoot)
    }
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable; check the identity
        [Boolean] $Return = $this.ValidateAccount("Identity")
        # Determine if the root is null or empty
        If ([String]::IsNullOrEmpty($this.Target)) {
            # Root is null or empty
            $this.Messages.Add("DFSNRoot cannot be empty or null")
            $Return = $false
        } Else {
            # Root is not null or empty; try to get it
            Try {
                # Determine if no root was found
                If ($null -eq (Get-DfsnRoot -Path $this.Target -ErrorAction Stop)) {
                    # No root was found
                    $this.Messages.Add("DFSN root does not exist in DFS")
                    $Return = $false
                }
            } Catch {
                # Failure
                $this.Messages.Add("DFSN root does not exist in DFS. Error message is: " + ([String]$_).Trim())
                $Return = $false
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Set-DfsnRoot -GrantAdminAccounts $this.Account -Path $this.Target -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# DFSNFolderPermission class
Class DFSNFolderPermission : OZOPermission {
    # METHODS: Constructor method
    DFSNFolderPermission([String]$dfsnFolder,[String]$Identity) {
        # Set properties
        $this.Type        = "DFSN folder permission"
        $this.Target      = $dfsnFolder
        $this.Identity    = $Identity
        $this.Description = ("Permission for " + $Identity + " on " + $dfsnFolder)
    }
    # METHODS: GetIdentityWarning method
    Hidden [String] GetIdentityWarning() {
        # Return an empty string; seeing a folder is normal for a very broad group
        return ""
    }
    # METHODS: GetTargetWarning method
    Hidden [String] GetTargetWarning() {
        # Try to get the folder's own permissions
        Try {
            # Determine if the folder has no permissions of its own
            If (@(Get-DfsnAccess -Path $this.Target -ErrorAction Stop | Where-Object { $null -ne $_ }).Count -eq 0) {
                # Folder has no permissions of its own, so it inherits them; warn that the first permission stops that
                return "the folder has no view permissions of its own yet; this permission replaces the ones it inherits, so everyone else stops seeing the folder if access-based enumeration is on"
            }
            # Success
        } Catch {
            # Failure; add a message and carry on, because only the warning needs the folder's permissions
            $this.Messages.Add("Could not read the folder's view permissions. Error message is: " + ([String]$_).Trim())
        }
        # Return an empty string; there is no warning
        return ""
    }
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable; check the identity
        [Boolean] $Return = $this.ValidateAccount("Identity")
        # Determine if the folder is null or empty
        If ([String]::IsNullOrEmpty($this.Target)) {
            # Folder is null or empty
            $this.Messages.Add("DFSNFolder cannot be empty or null")
            $Return = $false
        # ElseIf determine if the folder has wildcards; Get-DfsnFolder accepts them, but Grant-DfsnAccess doesn't
        } ElseIf ($this.Target -Match '[*?]') {
            # Folder has wildcards
            $this.Messages.Add("DFSNFolder cannot contain wildcards")
            $Return = $false
        } Else {
            # Folder is not null or empty, and has no wildcards; try to get it
            Try {
                # Determine if no folder was found
                If ($null -eq (Get-DfsnFolder -Path $this.Target -ErrorAction Stop)) {
                    # No folder was found
                    $this.Messages.Add("DFSN folder does not exist in DFS")
                    $Return = $false
                }
            } Catch {
                # Failure
                $this.Messages.Add("DFSN folder does not exist in DFS. Error message is: " + ([String]$_).Trim())
                $Return = $false
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Grant-DfsnAccess -Path $this.Target -AccountName $this.Account -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# DFSRPermission class
Class DFSRPermission : OZOPermission {
    # PROPERTIES: Hidden Strings; MatchText lists the replication groups that a wildcard matches
    Hidden [String] $MatchText = $null
    # METHODS: Constructor method
    DFSRPermission([String]$dfsrGroup,[String]$Identity) {
        # Set properties
        $this.Type        = "DFSR permission"
        $this.Target      = $dfsrGroup
        $this.Identity    = $Identity
        $this.Description = ("Permission for " + $Identity + " to " + $dfsrGroup)
    }
    # METHODS: GetTargetWarning method
    Hidden [String] GetTargetWarning() {
        # Return the list of replication groups, or an empty string if the target is not a wildcard
        return $this.MatchText
    }
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable; check the identity
        [Boolean] $Return = $this.ValidateAccount("Identity")
        # Determine if the replication group is null or empty
        If ([String]::IsNullOrEmpty($this.Target)) {
            # Replication group is null or empty
            $this.Messages.Add("DFSRGroup cannot be empty or null")
            $Return = $false
        } Else {
            # Replication group is not null or empty; try to get it
            Try {
                [String[]] $groupNames = @(Get-DfsReplicationGroup -GroupName $this.Target -ErrorAction Stop | Where-Object { $null -ne $_ } | ForEach-Object { $_.GroupName })
                # Determine if no replication group was found
                If ($groupNames.Count -eq 0) {
                    # No replication group was found
                    $this.Messages.Add("DFSR group does not exist in DFS")
                    $Return = $false
                # ElseIf determine if the target is a wildcard
                } ElseIf ($groupNames.Count -gt 1 -Or $groupNames[0] -ne $this.Target) {
                    # Target is a wildcard; list the replication groups it matches, because the permission is granted on all of them
                    $this.MatchText = ($this.Target + " matches " + $groupNames.Count + " replication group" + $(If ($groupNames.Count -ne 1) { "s" }) + ": " + ($groupNames -Join ", "))
                }
            } Catch {
                # Failure
                $this.Messages.Add("DFSR group does not exist in DFS. Error message is: " + $_)
                $Return = $false
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Force and -Confirm:$false because Run has already asked
        Grant-DfsrDelegation -GroupName $this.Target -AccountName $this.Account -Force -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# MAIN
# Try to create an OZOMain object; the constructor runs the whole process
Try {
    [OZOMain] $ozoMain = [OZOMain]::new($Configuration,$PSScriptRoot,$OutDir,$PSCmdlet)
    # Success
} Catch {
    # Failure; end the script with this error, which a calling script can catch, because a .NET exception would otherwise let the script run on and exit with 0
    $global:LASTEXITCODE = 1
    $PSCmdlet.ThrowTerminatingError($_)
}
# Determine if the operator wants the results on the pipeline
If ($PassThru -eq $true) {
    # Operator wants the results; write them
    $ozoMain.GetResults()
}
# Determine if the process failed
If ($ozoMain.Success -eq $false) {
    # Process failed; get the first script named on the command line, which is the script that this PowerShell process was started to run, if any
    [String] $startedScript = ([Environment]::GetCommandLineArgs() | Where-Object { $_ -Like "*.ps1" } | Select-Object -First 1)
    # Determine if it is this script and the process was not started with -NoExit
    If ($startedScript -Match ('(^|[\\/])' + [Regex]::Escape((Split-Path -Path $PSCommandPath -Leaf)) + '$') -And @([Environment]::GetCommandLineArgs() | Where-Object { $_ -Match '^[-/]+noe' }).Count -eq 0) {
        # Process was started to run this script; set its exit code, because loading ImportExcel through #Requires makes PowerShell ignore the code given to exit
        $Host.SetShouldExit(1)
    }
    # Exit with a non-zero code so callers such as scheduled tasks can detect the failure
    exit 1
}
