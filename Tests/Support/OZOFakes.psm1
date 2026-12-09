<#
    .SYNOPSIS
    Fakes of every external command that ozo-ad-manage-delegations.ps1 calls.
    .DESCRIPTION
    New-OZOTestModules (in OZOTestDoubles.ps1) copies this file into one fake module for each module in the script's #Requires statement. The script then runs, unchanged, in a child process that loads the fakes instead of the real modules, so it can't reach a real domain.

    Each fake that stands for a change appends a record to the file named by the OZO_TEST_LOG environment variable, as one line of JSON, and changes nothing. The file named by OZO_TEST_STATE is a JSON object that describes the fake domain. Everything exists unless the state says otherwise:

    - MissingIdentities, MissingTargets: looking up the name writes an error, or finds nothing (identities).
    - EmptyTargets: looking up the target finds nothing, without an error.
    - WellKnown: names that aren't in AD but translate to a SID.
    - FailTargets: changing the target fails.
    - UnwritableFolders: Test-OZOPath returns False.
    - MissingClasses: names left out of the schema map.
    - ExportFails, SchemaFails, LookupFails: the command fails.

    The parameters of the Add-DSACL* fakes are those of DSACL 1.0.0, with their types, so that a misspelt or mistyped argument fails here as it does in DSACL.
#>

# Parameters
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification = 'The fakes must replace the real commands.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'The fakes change nothing; they record calls.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSShouldProcess', '', Justification = 'The fakes accept -WhatIf and -Confirm as the real commands do, and record every call.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification = 'The fakes keep the names of the real commands.')]
Param ()

# Stop loading if the child process wasn't started by the test suite
If ([String]::IsNullOrEmpty($env:OZO_TEST_LOG) -Or [String]::IsNullOrEmpty($env:OZO_TEST_STATE)) { throw "OZOFakes is only for the unit tests." }

# Read the state of the fake domain
$script:State = (Get-Content -LiteralPath $env:OZO_TEST_STATE -Raw | ConvertFrom-Json)

# Returns the state value of a key as an array
Function Get-FakeState {
    Param ([String]$Key)
    If ($null -ne $script:State.PSObject.Properties[$Key]) { return @($script:State.$Key) }
    return @()
}

# Records a call or a log message
Function Add-FakeRecord {
    Param ([String]$Kind, [String]$Name, [System.Collections.IDictionary]$Data)
    $Values = @{}
    ForEach ($Key in $Data.Keys) {
        If ($Key -notin @("ErrorAction")) { $Values[$Key] = [String]$Data[$Key] }
    }
    $Line = ([PSCustomObject]@{ Kind = $Kind; Name = $Name; Data = $Values } | ConvertTo-Json -Compress -Depth 5)
    [System.IO.File]::AppendAllText($env:OZO_TEST_LOG, ($Line + "`n"))
}

# Records a change, then fails if the state says the target fails
Function Add-FakeChange {
    [CmdletBinding()]
    Param ([String]$Name, [System.Collections.IDictionary]$Data, [String]$Target)
    Add-FakeRecord -Kind "Change" -Name $Name -Data $Data
    If ((Get-FakeState -Key "FailTargets") -contains $Target) { throw ("Access is denied: " + $Target) }
}

# Looks up a target
Function Get-FakeTarget {
    [CmdletBinding()]
    Param ([String]$Target)
    If ((Get-FakeState -Key "MissingTargets") -contains $Target) { Write-Error -Message ("Not found: " + $Target); return }
    If ((Get-FakeState -Key "EmptyTargets") -contains $Target) { return }
    return [PSCustomObject]@{ Name = $Target }
}

# ActiveDirectory
Function Get-ADObject {
    [CmdletBinding()]
    Param ($Filter, [String]$LDAPFilter)
    If ((Get-FakeState -Key "LookupFails") -contains "true") { Write-Error -Message "Unable to contact the server."; return }
    If ($PSBoundParameters.ContainsKey("LDAPFilter")) {
        Add-FakeRecord -Kind "Lookup" -Name "Get-ADObject" -Data @{ LDAPFilter = $LDAPFilter }
        If ($LDAPFilter -notmatch '^\(sAMAccountName=(.*)\)$') { throw ("Unexpected LDAP filter " + $LDAPFilter) }
        $Name = $Matches[1].Replace("\28", "(").Replace("\29", ")").Replace("\2a", "*").Replace("\5c", "\")
    } Else {
        # Version 0.0.2 uses -Filter {SamAccountName -eq $this.Identity}; find the caller's $this in the call stack
        $CallerThis = $null
        ForEach ($Frame in Get-PSCallStack) { If ($null -eq $CallerThis) { $CallerThis = $Frame.GetFrameVariables()["this"].Value } }
        $Name = If ("$Filter" -match 'Group') { $CallerThis.Group } Else { $CallerThis.Identity }
        If ([String]::IsNullOrEmpty($Name)) { throw "The fake Get-ADObject could not find the caller's identity." }
    }
    If ((Get-FakeState -Key "MissingIdentities") -contains $Name -Or (Get-FakeState -Key "WellKnown") -contains $Name) { return }
    return [PSCustomObject]@{ DistinguishedName = ("CN=" + $Name + ",OU=Fake,DC=contoso,DC=com") }
}
Function Get-Acl {
    [CmdletBinding()]
    Param ([Parameter(Position = 0)][String]$Path)
    If ($Path -notlike "AD:*") { throw ("Unexpected Get-Acl path " + $Path) }
    return (Get-FakeTarget -Target $Path.Substring(3))
}
# A test must not ask Windows to translate a name, because on a domain member that asks a domain controller
Function New-Object {
    [CmdletBinding()]
    Param ([Parameter(Position = 0)][String]$TypeName, [Parameter(Position = 1)][Object[]]$ArgumentList)
    If ($TypeName -ne "System.Security.Principal.NTAccount") { return (Microsoft.PowerShell.Utility\New-Object @PSBoundParameters) }
    $Account = [PSCustomObject]@{ Known = ((Get-FakeState -Key "WellKnown") -contains $ArgumentList[0]) }
    $Account | Add-Member -MemberType ScriptMethod -Name Translate -Value { If ($this.Known -eq $false) { throw "Some or all identity references could not be translated." }; return "S-1-5-11" }
    return $Account
}

# GroupPolicy
Function Get-GPO { [CmdletBinding()] Param ([String]$Name) Get-FakeTarget -Target $Name }
Function Set-GPPermission {
    [CmdletBinding(SupportsShouldProcess = $true)]
    Param ([String]$Name, [String]$TargetName, [ValidateSet("User", "Group", "Computer")][String]$TargetType, [ValidateSet("None", "GpoRead", "GpoApply", "GpoEdit", "GpoEditDeleteModifySecurity", "GpoCustom")][String]$PermissionLevel)
    Add-FakeChange -Name "Set-GPPermission" -Data $PSBoundParameters -Target $Name
    return [PSCustomObject]@{ DisplayName = $Name }
}

# DFSN
Function Get-DfsnRoot { [CmdletBinding()] Param ([String]$Path) Get-FakeTarget -Target $Path }
Function Get-DfsnFolder { [CmdletBinding()] Param ([String]$Path) Get-FakeTarget -Target $Path }
Function Set-DfsnRoot { [CmdletBinding(SupportsShouldProcess = $true)] Param ([String]$Path, [String[]]$GrantAdminAccounts) Add-FakeChange -Name "Set-DfsnRoot" -Data $PSBoundParameters -Target $Path }
Function Grant-DfsnAccess { [CmdletBinding(SupportsShouldProcess = $true)] Param ([String]$Path, [String[]]$AccountName) Add-FakeChange -Name "Grant-DfsnAccess" -Data $PSBoundParameters -Target $Path }

# DFSR
Function Get-DfsReplicationGroup { [CmdletBinding()] Param ([String[]]$GroupName) Get-FakeTarget -Target $GroupName[0] }
Function Grant-DfsrDelegation { [CmdletBinding(SupportsShouldProcess = $true)] Param ([String[]]$GroupName, [String[]]$AccountName, [Switch]$Force) Add-FakeChange -Name "Grant-DfsrDelegation" -Data $PSBoundParameters -Target $GroupName[0] }

# DSACL
Function Add-DSACLCreateChild {
    [CmdletBinding(DefaultParameterSetName = 'ByTypeName')]
    Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory, ParameterSetName = 'ByTypeName')][ValidateSet('Computer', 'Contact', 'Group', 'User')][String]$ObjectTypeName, [Parameter(Mandatory, ParameterSetName = 'ByGuid')][Guid]$ObjectTypeGuid, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance)
    Add-FakeChange -Name "Add-DSACLCreateChild" -Data $PSBoundParameters -Target $TargetDN
}
Function Add-DSACLDeleteChild {
    [CmdletBinding(DefaultParameterSetName = 'ByTypeName')]
    Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory, ParameterSetName = 'ByTypeName')][ValidateSet('Computer', 'Contact', 'Group', 'User')][String]$ObjectTypeName, [Parameter(Mandatory, ParameterSetName = 'ByGuid')][Guid]$ObjectTypeGuid, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance, [Switch]$IncludeChildren)
    Add-FakeChange -Name "Add-DSACLDeleteChild" -Data $PSBoundParameters -Target $TargetDN
}
Function Add-DSACLFullControl {
    [CmdletBinding(DefaultParameterSetName = 'ByTypeName')]
    Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory, ParameterSetName = 'ByTypeName')][ValidateSet('Computer', 'Contact', 'Group', 'User')][String]$ObjectTypeName, [Parameter(Mandatory, ParameterSetName = 'ByGuid')][Guid]$ObjectTypeGuid, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance)
    Add-FakeChange -Name "Add-DSACLFullControl" -Data $PSBoundParameters -Target $TargetDN
}
Function Add-DSACLJoinDomain { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Switch]$AllowCreate, [Switch]$NoInheritance) Add-FakeChange -Name "Add-DSACLJoinDomain" -Data $PSBoundParameters -Target $TargetDN }
Function Add-DSACLLinkGPO { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance) Add-FakeChange -Name "Add-DSACLLinkGPO" -Data $PSBoundParameters -Target $TargetDN }
Function Add-DSACLManageGroupMember { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance, [Switch]$DirectOnGroup) Add-FakeChange -Name "Add-DSACLManageGroupMember" -Data $PSBoundParameters -Target $TargetDN }
Function Add-DSACLResetPassword { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory)][ValidateSet('User', 'Computer', 'ManagedServiceAccount', 'GroupManagedServiceAccount')][String]$ObjectTypeName, [System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance) Add-FakeChange -Name "Add-DSACLResetPassword" -Data $PSBoundParameters -Target $TargetDN }
Function Add-DSACLWriteAccountRestrictions { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory)][ValidateSet('User', 'Computer', 'ManagedServiceAccount', 'GroupManagedServiceAccount')][String]$ObjectTypeName, [Parameter(Mandatory)][System.Security.AccessControl.AccessControlType]$AccessType, [Switch]$NoInheritance) Add-FakeChange -Name "Add-DSACLWriteAccountRestrictions" -Data $PSBoundParameters -Target $TargetDN }
Function Add-DSACLCustom { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory)][System.DirectoryServices.ActiveDirectoryRights[]]$ActiveDirectoryRights, [Parameter(Mandatory)][System.Security.AccessControl.AccessControlType]$AccessControlType, [Guid]$ObjectType, [System.DirectoryServices.ActiveDirectorySecurityInheritance]$InheritanceType, [Guid]$InheritedObjectType) Add-FakeChange -Name "Add-DSACLCustom" -Data $PSBoundParameters -Target $TargetDN }

# ImportExcel
Function Export-Excel {
    [CmdletBinding()]
    Param ([Parameter(ValueFromPipeline = $true)]$InputObject, [String]$WorksheetName, [String]$Path)
    Begin { $Rows = [System.Collections.Generic.List[Object]]::new() }
    Process { If ($null -ne $InputObject) { $Rows.Add($InputObject) } }
    End {
        If ((Get-FakeState -Key "ExportFails") -contains "true") { Write-Error -Message "The file is locked."; return }
        Add-FakeRecord -Kind "Sheet" -Name $WorksheetName -Data @{ Path = $Path; Rows = (@($Rows | ForEach-Object { $_ | ConvertTo-Json -Compress }) -join "`n") }
    }
}

# OZO, OZOAD, OZOFiles and OZOLogger
Function Get-OZO8601Date { [CmdletBinding()] Param ([Switch]$Time) If ($Time) { return "20261209120000" }; return "20261209" }
Function New-OZOADGuidMap {
    [CmdletBinding()]
    Param ()
    Add-FakeRecord -Kind "Lookup" -Name "New-OZOADGuidMap" -Data @{}
    If ((Get-FakeState -Key "SchemaFails") -contains "true") { throw "The schema can't be read." }
    $Map = @{ organizationalUnit = [Guid]"bf967aa5-0de6-11d0-a285-00aa003049e2"; "msFVE-RecoveryInformation" = [Guid]"ea715d30-8f53-40d0-bd1e-6109186d782c" }
    ForEach ($Name in (Get-FakeState -Key "MissingClasses")) { $Map.Remove($Name) }
    return $Map
}
Function New-OZOADExtendedRightsMap { [CmdletBinding()] Param () return @{} }
Function Test-OZOPath {
    # Like the real one, reports "not writable" with -WhatIf
    [CmdletBinding(SupportsShouldProcess = $true)]
    Param ([String]$Path, [Switch]$Writable)
    $null = $Writable
    If ($WhatIfPreference -eq $true) { return $false }
    return ((Get-FakeState -Key "UnwritableFolders") -notcontains $Path)
}
Function New-OZOLogger {
    [CmdletBinding()]
    Param ()
    $Logger = [PSCustomObject]@{ Name = "FakeLogger" }
    $AddRecord = ${function:Add-FakeRecord}
    $Logger | Add-Member -MemberType NoteProperty -Name AddRecord -Value $AddRecord
    $Logger | Add-Member -MemberType ScriptMethod -Name Write -Value { Param ([String]$Message, [String]$Level) & $this.AddRecord -Kind "Log" -Name $Level -Data @{ Message = $Message } }
    return $Logger
}
