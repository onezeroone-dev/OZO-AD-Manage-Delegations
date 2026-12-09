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
    The ozo-ad-manage-delegations script reads a JSON configuration file and grants the permissions it lists: delegations on organizational units (OUs), permissions on Group Policy objects (GPOs), administration of DFS namespace roots, access to DFS namespace folders, and delegations on DFS Replication groups. Each combination of a target, an identity and a permission is checked and then granted, and becomes one row of an Excel (.xlsx) results report.

    WARNING: this script changes who can control your domain. It only grants permissions; it never removes any. Review the configuration and run the script with the WhatIf parameter first.

    A permission is granted only if its target, its identity and its permission name all exist. A combination that fails a check or can't be granted is reported and makes the script exit with code 1, but doesn't stop the others.
    .PARAMETER Configuration
    Specifies the path to the JSON configuration file. The default is ozo-ad-manage-delegations.json in the script's folder. If that file doesn't exist there but ad-create-delegations.json, the default of earlier versions, does, the script uses it and logs a warning.
    .PARAMETER OutDir
    Specifies the folder for the Excel results report. The default is the current location. If the folder isn't writable, the script logs a warning and uses the current location.
    .PARAMETER PassThru
    Writes one result object for each permission to the pipeline. By default, this script doesn't write objects to the pipeline.
    .PARAMETER WhatIf
    Shows what would happen if the script runs. The checks still run and messages are still logged; no permission is granted and no report is written. To check that OutDir is writable, the script still creates and deletes a temporary file there.
    .PARAMETER Confirm
    Prompts you for confirmation before granting each permission and before writing the Excel report.
    .EXAMPLE
    ozo-ad-manage-delegations -Configuration "C:\Delegations\delegations.json" -WhatIf
    Checks every permission in C:\Delegations\delegations.json and shows what would be granted, without granting anything.
    .EXAMPLE
    ozo-ad-manage-delegations -Configuration "C:\Delegations\delegations.json" -OutDir "C:\Reports"
    Grants the permissions in C:\Delegations\delegations.json and writes the results report to C:\Reports.
    .EXAMPLE
    ozo-ad-manage-delegations -PassThru | Where-Object { $_.Outcome -eq "Failed" }
    Grants the permissions in ozo-ad-manage-delegations.json in the script's folder and returns the ones that failed.
    .INPUTS
    None. You can't pipe objects to this script.
    .OUTPUTS
    None. By default, the script doesn't write objects to the pipeline. With the PassThru parameter, it writes one System.Management.Automation.PSCustomObject for each permission, with the properties Type, Target, Identity, Permission, Description, Validates, Success, Outcome and Messages. Outcome is Granted, WhatIf, Declined or Failed. Success is True only when the permission was granted.

    The exit code is 1 when the configuration or the environment is invalid, when any permission failed, or when the report couldn't be written; otherwise it is 0.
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
    Run this script as a user with rights to create AD delegations (for example, a Domain Admin).

    Requires Windows PowerShell 5.1 or PowerShell 7; the ActiveDirectory, DFSN, DFSR and GroupPolicy modules from the Remote Server Administration Tools; and these modules, at these versions or later: DSACL 1.0.0, ImportExcel 7.8.10, OZO 1.9.1, OZOAD 1.1.1, OZOFiles 1.2.0 and OZOLogger 1.2.1.

    Messages are written through OZOLogger to the Windows Event Log: to Applications and Services Logs > One Zero One > Operational when the One Zero One event provider is installed, and otherwise to Applications and Services Logs > Microsoft > Windows > PowerShell > Operational as event 4100. In an interactive session they're also written to the console. Writing to the event log doesn't support -WhatIf, so messages are logged even with -WhatIf.

    Known limitation: when the caller's $ErrorActionPreference is Stop, or the script is started with -File and -ErrorAction Stop, the first error that OZOLogger writes becomes a terminating error and the script stops at that error.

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
    # PROPERTIES: Object arrays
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
            $this.ozoLogger.Write("Process complete.","Information")
        } Else {
            # Process failed; log a process end message
            $this.ozoLogger.Write("Process complete with errors.","Warning")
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
                $Parsed = (Get-Content -LiteralPath $this.jsonPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop)
                $this.Json = @($Parsed)
                # Success; get the parts of the JSON that are objects
                [Object[]] $Objects = @($this.Json | Where-Object { $null -ne $_ -And $_.PSObject.BaseObject -Is [System.Management.Automation.PSCustomObject] })
                # Determine if the JSON is not an object or an array of objects
                If ($Objects.Count -eq 0 -Or $Objects.Count -ne $this.Json.Count) {
                    # JSON is not an object; log an error
                    $this.ozoLogger.Write(("The JSON in " + $this.jsonPath + " is not an object."),"Error")
                    $Return = $false
                }
            } Catch {
                # Failure; log an error
                $this.ozoLogger.Write(("Invalid JSON in " + $this.jsonPath + " with error " + $_.Exception.Message + "."),"Error")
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
        # Iterate over the permissions
        ForEach ($Permission in $this.Permissions) {
            # Check and grant this permission
            $Permission.Run($this.ScriptCmdlet)
        }
        # Get the number of permissions that failed
        [Int32] $failedCount = @($this.Permissions | Where-Object { $_.Outcome -eq "Failed" }).Count
        # Determine if any permission failed
        If ($failedCount -gt 0) {
            # At least one permission failed; log a warning and set Success
            $this.ozoLogger.Write(([String]$failedCount + " of " + $this.Permissions.Count + " permissions failed."),"Warning")
            $this.Success = $false
        }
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
            $this.ozoLogger.Write("No objects were processed.","Warning")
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
        # Determine if ShouldProcess allows the report; ShouldProcess honours -WhatIf and -Confirm
        If ($this.ScriptCmdlet.ShouldProcess($this.excelPath,"Export Excel report")) {
            # Report is allowed; try to export it
            Try {
                # Iterate over the worksheets
                ForEach ($Sheet in $Sheets) {
                    # Export the permissions of this type
                    $this.GetRows($Sheet.Type) | Select-Object -Property @{Name=$Sheet.Heading;Expression={$_.Description}},Success,@{Name="Messages";Expression={$_.Messages -Join "; "}} | Export-Excel -WorksheetName $Sheet.Name -Path $this.excelPath -ErrorAction Stop
                }
                # Success; log the report path
                $this.ozoLogger.Write(("For additional information, please see " + $this.excelPath + "."),"Information")
            } Catch {
                # Failure; log an error
                $this.ozoLogger.Write(("Failed to write " + $this.excelPath + " with error " + $_.Exception.Message + "."),"Error")
                $Return = $false
            }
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
    # METHODS: Run method; this is the only method that calls Grant
    [Void] Run([System.Management.Automation.PSCmdlet]$ScriptCmdlet) {
        # Check the permission
        $this.Validates = $this.Validate()
        # Determine if the permission does not validate
        If ($this.Validates -eq $false) {
            # Permission does not validate; add a message and return without granting anything
            $this.Messages.Add($this.Type + " does not validate")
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
                $this.Messages.Add("Error granting " + $this.Type + ". Error message is: " + $_)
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
    # METHODS: GetIdentityDN method
    Hidden [String] GetIdentityDN() {
        # Escape the characters that are special in an LDAP filter; the backslash must be first
        [String] $Escaped = $this.Identity.Replace("\","\5c").Replace("*","\2a").Replace("(","\28").Replace(")","\29")
        # Get the AD objects with this sAMAccountName
        [Object[]] $adObjects = @(Get-ADObject -LDAPFilter ("(sAMAccountName=" + $Escaped + ")") -ErrorAction Stop | Where-Object { $null -ne $_ })
        # Determine if there is exactly one object
        If ($adObjects.Count -eq 1) {
            # There is exactly one object; return its distinguished name
            return $adObjects[0].DistinguishedName
        }
        # Return an empty string
        return ""
    }
    # METHODS: ValidateAccount method; for GPO, DFSN and DFSR permissions, whose cmdlets take an account name
    Hidden [Boolean] ValidateAccount([String]$Label) {
        # Determine if Identity is empty or null
        If ([String]::IsNullOrEmpty($this.Identity)) {
            # Identity is empty or null
            $this.Messages.Add($Label + " cannot be empty or null")
            return $false
        }
        # Try to find the Identity in AD
        Try {
            # Determine if the Identity is the sAMAccountName of an AD object
            If ([String]::IsNullOrEmpty($this.GetIdentityDN()) -eq $false) {
                # Identity is in AD
                return $true
            }
        } Catch {
            # Failure
            $this.Messages.Add("Could not look up " + $Label + " in AD. Error message is: " + $_)
            return $false
        }
        # Try to translate the Identity to a SID; this accepts DOMAIN\Name, and well-known principals such as Authenticated Users, which have no sAMAccountName
        Try {
            (New-Object -TypeName System.Security.Principal.NTAccount -ArgumentList $this.Identity).Translate([System.Security.Principal.SecurityIdentifier]) | Out-Null
            # Success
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
    # PROPERTIES: Hidden strings
    Hidden [String] $identityDN = $null
    # PROPERTIES: Hidden hashtables
    Hidden [Hashtable] $guidMap = @{}
    # PROPERTIES: Static hashtables; Catalogue holds the DSACL command that grants each permission, and its arguments other than TargetDN and DelegateDN; SchemaParameter names the argument that takes the schema GUID of SchemaClass
    Static [Hashtable] $Catalogue = @{
        CreateChildComputers   = @{ Command = "Add-DSACLCreateChild";              Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        CreateChildContacts    = @{ Command = "Add-DSACLCreateChild";              Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        CreateChildGroups      = @{ Command = "Add-DSACLCreateChild";              Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        CreateChildUsers       = @{ Command = "Add-DSACLCreateChild";              Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        CreateOUs              = @{ Command = "Add-DSACLCreateChild";              Arguments = @{ AccessType = "Allow" }; SchemaParameter = "ObjectTypeGuid"; SchemaClass = "organizationalUnit" }
        DeleteChildComputers   = @{ Command = "Add-DSACLDeleteChild";              Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        DeleteChildContacts    = @{ Command = "Add-DSACLDeleteChild";              Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        DeleteChildGroups      = @{ Command = "Add-DSACLDeleteChild";              Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        DeleteChildUsers       = @{ Command = "Add-DSACLDeleteChild";              Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        DeleteOUs              = @{ Command = "Add-DSACLDeleteChild";              Arguments = @{ AccessType = "Allow" }; SchemaParameter = "ObjectTypeGuid"; SchemaClass = "organizationalUnit" }
        DomainJoinComputer     = @{ Command = "Add-DSACLJoinDomain";               Arguments = @{ AllowCreate = $true } }
        EnableDisableComputers = @{ Command = "Add-DSACLWriteAccountRestrictions"; Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        EnableDisableUsers     = @{ Command = "Add-DSACLWriteAccountRestrictions"; Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        FullControlComputers   = @{ Command = "Add-DSACLFullControl";              Arguments = @{ ObjectTypeName = "Computer"; AccessType = "Allow" } }
        FullControlContacts    = @{ Command = "Add-DSACLFullControl";              Arguments = @{ ObjectTypeName = "Contact";  AccessType = "Allow" } }
        FullControlGroups      = @{ Command = "Add-DSACLFullControl";              Arguments = @{ ObjectTypeName = "Group";    AccessType = "Allow" } }
        FullControlUsers       = @{ Command = "Add-DSACLFullControl";              Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
        FullControlOUs         = @{ Command = "Add-DSACLFullControl";              Arguments = @{ AccessType = "Allow" }; SchemaParameter = "ObjectTypeGuid"; SchemaClass = "organizationalUnit" }
        LinkGPO                = @{ Command = "Add-DSACLLinkGPO";                  Arguments = @{ AccessType = "Allow" } }
        ModifyGroupMembership  = @{ Command = "Add-DSACLManageGroupMember";        Arguments = @{ AccessType = "Allow" } }
        ReadBitLockerRecovery  = @{ Command = "Add-DSACLCustom";                   Arguments = @{ ActiveDirectoryRights = "ReadProperty, ExtendedRight"; AccessControlType = "Allow"; ObjectType = [Guid]::Empty; InheritanceType = "All" }; SchemaParameter = "InheritedObjectType"; SchemaClass = "msFVE-RecoveryInformation" }
        ResetUserPasswords     = @{ Command = "Add-DSACLResetPassword";            Arguments = @{ ObjectTypeName = "User";     AccessType = "Allow" } }
    }
    # PROPERTIES: Static hashtables; Aliases holds other names that are accepted for a permission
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
            # OU is not empty or null; try to get its ACL
            Try {
                Get-Acl -Path ("AD:" + $this.Target) -ErrorAction Stop | Out-Null
                # Success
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
                $this.identityDN = $this.GetIdentityDN()
                # Success; determine if the distinguished name is empty or null
                If ([String]::IsNullOrEmpty($this.identityDN)) {
                    # Distinguished name is empty or null
                    $this.Messages.Add("Identity does not exist in AD")
                    $Return = $false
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
            return $false
        }
        # Get the definition of the permission
        [Hashtable] $Definition = $this.GetDefinition()
        # Determine if the permission is not in the catalogue
        If ($null -eq $Definition) {
            # Permission is not in the catalogue
            $this.Messages.Add("Permission does not exist")
            $Return = $false
        # ElseIf determine if the permission needs a schema class that is missing; without its GUID, the permission would apply to every class
        } ElseIf ($Definition.ContainsKey("SchemaClass") -And $null -eq $this.guidMap[$Definition["SchemaClass"]]) {
            # Schema class is missing
            $this.Messages.Add("The AD schema has no class named " + $Definition["SchemaClass"])
            $Return = $false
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
        $Parameters["TargetDN"]   = $this.Target
        $Parameters["DelegateDN"] = $this.identityDN
        # Determine if the permission needs the GUID of a schema class
        If ($Definition.ContainsKey("SchemaClass")) {
            # Permission needs a GUID; add it
            $Parameters[$Definition["SchemaParameter"]] = [Guid]$this.guidMap[$Definition["SchemaClass"]]
        }
        # Grant the permission
        & $Command @Parameters -ErrorAction Stop | Out-Null
    }
}

# GPOPermission class
Class GPOPermission : OZOPermission {
    # PROPERTIES: Static string arrays
    Static [String[]] $Catalogue = @("GpoRead","GpoApply","GpoEdit","GpoEditDeleteModifySecurity")
    # METHODS: Constructor method
    GPOPermission([String]$gpoName,[String]$Group,[String]$Permission) {
        # Set properties
        $this.Type        = "GPO permission"
        $this.Target      = $gpoName
        $this.Identity    = $Group
        $this.Permission  = $Permission
        $this.Description = ($Permission + " for " + $Group + " on " + $gpoName)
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
                # Determine if no GPO was found
                If ($null -eq (Get-GPO -Name $this.Target -ErrorAction Stop)) {
                    # No GPO was found
                    $this.Messages.Add("GPO does not exist in AD")
                    $Return = $false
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
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Set-GPPermission -Name $this.Target -TargetName $this.Identity -TargetType Group -PermissionLevel $this.Permission -Confirm:$false -ErrorAction Stop | Out-Null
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
                $this.Messages.Add("DFSN root does not exist in DFS. Error message is: " + $_)
                $Return = $false
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Set-DfsnRoot -GrantAdminAccounts $this.Identity -Path $this.Target -Confirm:$false -ErrorAction Stop | Out-Null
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
    # METHODS: Validate method
    Hidden [Boolean] Validate() {
        # Control variable; check the identity
        [Boolean] $Return = $this.ValidateAccount("Identity")
        # Determine if the folder is null or empty
        If ([String]::IsNullOrEmpty($this.Target)) {
            # Folder is null or empty
            $this.Messages.Add("DFSNFolder cannot be empty or null")
            $Return = $false
        } Else {
            # Folder is not null or empty; try to get it
            Try {
                # Determine if no folder was found
                If ($null -eq (Get-DfsnFolder -Path $this.Target -ErrorAction Stop)) {
                    # No folder was found
                    $this.Messages.Add("DFSN folder does not exist in DFS")
                    $Return = $false
                }
            } Catch {
                # Failure
                $this.Messages.Add("DFSN folder does not exist in DFS. Error message is: " + $_)
                $Return = $false
            }
        }
        # Return
        return $Return
    }
    # METHODS: Grant method
    Hidden [Void] Grant() {
        # Grant the permission; -Confirm:$false because Run has already asked
        Grant-DfsnAccess -Path $this.Target -AccountName $this.Identity -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# DFSRPermission class
Class DFSRPermission : OZOPermission {
    # METHODS: Constructor method
    DFSRPermission([String]$dfsrGroup,[String]$Identity) {
        # Set properties
        $this.Type        = "DFSR permission"
        $this.Target      = $dfsrGroup
        $this.Identity    = $Identity
        $this.Description = ("Permission for " + $Identity + " to " + $dfsrGroup)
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
                # Determine if no replication group was found
                If ($null -eq (Get-DfsReplicationGroup -GroupName $this.Target -ErrorAction Stop)) {
                    # No replication group was found
                    $this.Messages.Add("DFSR group does not exist in DFS")
                    $Return = $false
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
        Grant-DfsrDelegation -GroupName $this.Target -AccountName $this.Identity -Force -Confirm:$false -ErrorAction Stop | Out-Null
    }
}

# MAIN
# Create an OZOMain object; the constructor runs the whole process
[OZOMain] $ozoMain = [OZOMain]::new($Configuration,$PSScriptRoot,$OutDir,$PSCmdlet)
# Determine if the operator wants the results on the pipeline
If ($PassThru -eq $true) {
    # Operator wants the results; write them
    $ozoMain.GetResults()
}
# Determine if the process failed
If ($ozoMain.Success -eq $false) {
    # Process failed; exit with a non-zero code so callers such as scheduled tasks can detect the failure
    exit 1
}
