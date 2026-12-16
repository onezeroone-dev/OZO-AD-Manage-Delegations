<#
    .SYNOPSIS
    Fakes of every external command that ozo-ad-manage-delegations.ps1 calls.
    .DESCRIPTION
    New-OZOTestModules (in OZOTestDoubles.ps1) copies this file into one fake module for each module in the script's #Requires statement. The script then runs, unchanged, in a child process that loads the fakes instead of the real modules, so it can't reach a real domain.

    Each fake that stands for a change appends a record to the file named by the OZO_TEST_LOG environment variable, as one line of JSON, and changes nothing. The file named by OZO_TEST_STATE is a JSON object that describes the fake domain. Everything exists unless the state says otherwise:

    - MissingIdentities, MissingTargets: looking up the name writes an error, or finds nothing (identities).
    - AmbiguousIdentities: looking up the name finds two objects.
    - EmptyTargets: looking up the target finds nothing, without an error.
    - WellKnown: names that aren't in AD but translate to a SID.
    - FailTargets: changing the target fails.
    - HiddenTargets: looking up the OU finds it without its security descriptor.
    - UnwritableFolders: Test-OZOPath returns False; * stands for every folder.
    - MissingClasses: names of classes and attributes left out of the schema map.
    - ExportWritesNothing: Export-Excel writes no file, without an error.
    - ExportFails, SchemaFails, LookupFails, DomainFails: the command fails.
    - InheritingFolders: Get-DfsnAccess finds no permissions on the DFSN folder. AccessFails: it fails.
    - NewlineErrors: errors about targets end with a line break, as the real DFSN commands' do.
    - CanonicalNames: "given|returned" pairs; looking up the first distinguished name returns the second.
    - ReplicationGroups: the names of the DFSR groups; without it, every name is a group.
    - GpoLevels: what Get-GPPermission finds on every GPO, as "SID|permission" or "SID|permission|denied". GpoLevelsFail: it fails.
    - LogStops: logging a message at one of these levels throws, after the message is recorded, as OZOLogger does when the operator's preferences are Stop. Granted stands for the messages about granted permissions.

    The fake Export-Excel records each cell as the real one (ImportExcel 7.8.10) writes it: a string starting with = becomes an object with Formula, a string that is a well-formed absolute URI becomes an object with Hyperlink (unless NoHyperLinkConversion is *), a number-like string becomes a number, and any other object that isn't a value type, such as the StringBuilder that ConvertTo-OZOExcelLiteral returns, becomes the text of its ToString(); the texts of those objects are also recorded in the sheet's Literals.

    To the OZO and OZOStrings copies, New-OZOTestModules appends the functions that the script takes from those modules (Test-OZOProcessScript and ConvertTo-OZOExcelLiteral), unchanged from their development copies.

    Each module calls a function while it loads, as the real ImportExcel does, which makes PowerShell ignore the code that a script run with -File gives to exit.

    The parameters of the Add-DSACL* fakes are those of DSACL 1.0.0 (MIT License, Copyright (c) Simon Wahlin), with their types, so that a misspelt or mistyped argument fails here as it does in DSACL.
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
    If ((Get-FakeState -Key "FailTargets") -contains $Target) { throw ("Access is denied: " + $Target + $(If ((Get-FakeState -Key "NewlineErrors") -contains "true") { " `r`n" })) }
}

# Looks up a target
Function Get-FakeTarget {
    [CmdletBinding()]
    Param ([String]$Target)
    If ((Get-FakeState -Key "MissingTargets") -contains $Target) { Write-Error -Message ("Not found: " + $Target + $(If ((Get-FakeState -Key "NewlineErrors") -contains "true") { " `r`n" })); return }
    If ((Get-FakeState -Key "EmptyTargets") -contains $Target) { return }
    return [PSCustomObject]@{ Name = $Target }
}

# ActiveDirectory
Function Get-ADObject {
    [CmdletBinding()]
    Param ($Filter, [String]$LDAPFilter, [String]$Identity, [String[]]$Properties)
    If ($PSBoundParameters.ContainsKey("Identity")) {
        # Like the real one, throws when the object isn't found, and returns only the requested properties
        Add-FakeRecord -Kind "Lookup" -Name "Get-ADObject -Identity" -Data @{ Identity = $Identity }
        If ((Get-FakeState -Key "MissingTargets") -contains $Identity) { throw ("Cannot find an object with identity: '" + $Identity + "'") }
        $Name = $Identity
        ForEach ($Pair in (Get-FakeState -Key "CanonicalNames")) { If (($Pair -split '\|')[0] -eq $Identity) { $Name = ($Pair -split '\|')[1] } }
        $Found = [PSCustomObject]@{ DistinguishedName = $Name }
        If ($Properties -contains "nTSecurityDescriptor" -and (Get-FakeState -Key "HiddenTargets") -notcontains $Identity) { $Found | Add-Member -MemberType NoteProperty -Name nTSecurityDescriptor -Value "O:DAG:DAD:" }
        return $Found
    }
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
    $Object = [PSCustomObject]@{ DistinguishedName = ("CN=" + $Name + ",OU=Fake,DC=contoso,DC=com") }
    # Like the real one, returns only the requested properties; some groups have well-known SIDs
    If ($Properties -contains "objectSid") { $Object | Add-Member -MemberType NoteProperty -Name objectSid -Value $(Switch ($Name) { "Domain Users" { "S-1-5-21-1-2-3-513" } "Renamed Users" { "S-1-5-21-1-2-3-513" } "Domain Guests" { "S-1-5-21-1-2-3-514" } "Domain Computers" { "S-1-5-21-1-2-3-515" } "Users" { "S-1-5-32-545" } "Administrators" { "S-1-5-32-544" } Default { "S-1-5-21-1-2-3-1105" } }) }
    If ($Properties -contains "sAMAccountName") { $Object | Add-Member -MemberType NoteProperty -Name sAMAccountName -Value $Name }
    If ((Get-FakeState -Key "AmbiguousIdentities") -contains $Name) { $Object }
    return $Object
}
Function Get-ADDomain {
    [CmdletBinding()]
    Param ()
    If ((Get-FakeState -Key "DomainFails") -contains "true") { throw "The domain can't be read." }
    return [PSCustomObject]@{ DistinguishedName = "DC=contoso,DC=com"; NetBIOSName = "CONTOSO"; DomainControllersContainer = "OU=Domain Controllers,DC=contoso,DC=com" }
}
Function Get-Acl {
    [CmdletBinding()]
    Param ([Parameter(Position = 0)][String]$Path)
    If ($Path -notlike "AD:*") { throw ("Unexpected Get-Acl path " + $Path) }
    # Like the real AD: drive, can't find a distinguished name that has a backslash
    If ($Path -like "*\*") { throw ("Cannot find path '" + $Path + "' because it does not exist.") }
    return (Get-FakeTarget -Target $Path.Substring(3))
}
# A test must not ask Windows to translate a name, because on a domain member that asks a domain controller
Function New-Object {
    [CmdletBinding()]
    Param ([Parameter(Position = 0)][String]$TypeName, [Parameter(Position = 1)][Object[]]$ArgumentList)
    If ($TypeName -ne "System.Security.Principal.NTAccount") { return (Microsoft.PowerShell.Utility\New-Object @PSBoundParameters) }
    $Account = [PSCustomObject]@{ Known = ((Get-FakeState -Key "WellKnown") -contains $ArgumentList[0]); Sid = $(Switch ($ArgumentList[0]) { "Everyone" { "S-1-1-0" } "Jeder" { "S-1-1-0" } "Authenticated Users" { "S-1-5-11" } { $_ -like "Sid S-1-*" } { $_.Substring(4) } Default { "S-1-5-21-1-2-3-1106" } }) }
    $Account | Add-Member -MemberType ScriptMethod -Name Translate -Value { If ($this.Known -eq $false) { throw "Some or all identity references could not be translated." }; return $this.SidObject }
    # The SID translates back to a name: a local account's starts with this computer's name
    $SidObject = [PSCustomObject]@{ Sid = $Account.Sid; Name = $(Switch ($ArgumentList[0]) { "Local One" { $env:COMPUTERNAME.ToLowerInvariant() + "\Local One" } "Near One" { $env:COMPUTERNAME + "2\Near One" } "Odd One" { "" } Default { "CONTOSO\" + $ArgumentList[0] } }) }
    $SidObject | Add-Member -MemberType ScriptMethod -Name ToString -Force -Value { $this.Sid }
    $SidObject | Add-Member -MemberType ScriptMethod -Name Translate -Value { If ($this.Name -eq "") { throw "Some or all identity references could not be translated." }; return $this.Name }
    $Account | Add-Member -MemberType NoteProperty -Name SidObject -Value $SidObject
    return $Account
}

# GroupPolicy
Function Get-GPO {
    [CmdletBinding()]
    Param ([String]$Name)
    $Gpo = Get-FakeTarget -Target $Name
    # The two default policies, renamed
    If ($null -ne $Gpo) { $Gpo | Add-Member -MemberType NoteProperty -Name Id -Value $(Switch ($Name) { "Renamed Policy" { [Guid]"31b2f340-016d-11d2-945f-00c04fb984f9" } "Renamed DC Policy" { [Guid]"6ac1786c-016f-11d2-945f-00c04fb984f9" } Default { [Guid]::NewGuid() } }) -PassThru }
}
Function Get-GPPermission {
    [CmdletBinding()]
    Param ([String]$Name, [Switch]$All)
    If ($All -eq $false) { throw "The fake Get-GPPermission only supports -All." }
    Add-FakeRecord -Kind "Lookup" -Name "Get-GPPermission" -Data $PSBoundParameters
    If ((Get-FakeState -Key "GpoLevelsFail") -contains "true") { Write-Error -Message "The permissions can't be read."; return }
    ForEach ($Level in (Get-FakeState -Key "GpoLevels")) {
        $Parts = $Level -split '\|'
        [PSCustomObject]@{ Trustee = [PSCustomObject]@{ Sid = [System.Security.Principal.SecurityIdentifier]$Parts[0] }; Permission = $Parts[1]; Denied = ($Parts.Count -gt 2) }
    }
}
Function Set-GPPermission {
    [CmdletBinding(SupportsShouldProcess = $true)]
    Param ([String]$Name, [String]$TargetName, [ValidateSet("User", "Group", "Computer")][String]$TargetType, [ValidateSet("None", "GpoRead", "GpoApply", "GpoEdit", "GpoEditDeleteModifySecurity", "GpoCustom")][String]$PermissionLevel)
    Add-FakeChange -Name "Set-GPPermission" -Data $PSBoundParameters -Target $Name
    return [PSCustomObject]@{ DisplayName = $Name }
}

# DFSN
Function Get-DfsnRoot { [CmdletBinding()] Param ([String]$Path) Get-FakeTarget -Target $Path }
Function Get-DfsnFolder { [CmdletBinding()] Param ([String]$Path) Get-FakeTarget -Target $Path }
Function Get-DfsnAccess {
    [CmdletBinding()]
    Param ([String]$Path)
    If ((Get-FakeState -Key "AccessFails") -contains "true") { Write-Error -Message "The access list can't be read.`r`n"; return }
    If ((Get-FakeState -Key "InheritingFolders") -notcontains $Path) { [PSCustomObject]@{ Path = $Path; AccountName = "CONTOSO\Others" } }
}
Function Set-DfsnRoot { [CmdletBinding(SupportsShouldProcess = $true)] Param ([String]$Path, [String[]]$GrantAdminAccounts) Add-FakeChange -Name "Set-DfsnRoot" -Data $PSBoundParameters -Target $Path }
Function Grant-DfsnAccess { [CmdletBinding(SupportsShouldProcess = $true)] Param ([String]$Path, [String[]]$AccountName) Add-FakeChange -Name "Grant-DfsnAccess" -Data $PSBoundParameters -Target $Path }

# DFSR
Function Get-DfsReplicationGroup {
    [CmdletBinding()]
    Param ([String[]]$GroupName)
    $Target = Get-FakeTarget -Target $GroupName[0]
    If ($null -eq $Target) { return }
    $Groups = @(Get-FakeState -Key "ReplicationGroups")
    If ($Groups.Count -eq 0) { $Groups = @($GroupName[0]) }
    $Groups | Where-Object { $_ -like $GroupName[0] } | ForEach-Object { [PSCustomObject]@{ GroupName = $_ } }
}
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
Function Add-DSACLCustom { [CmdletBinding()] Param ([Parameter(Mandatory)][String]$TargetDN, [Parameter(Mandatory)][String]$DelegateDN, [Parameter(Mandatory)][System.DirectoryServices.ActiveDirectoryRights[]]$ActiveDirectoryRights, [Parameter(Mandatory)][System.Security.AccessControl.AccessControlType]$AccessControlType, [Guid]$ObjectType, [System.DirectoryServices.ActiveDirectorySecurityInheritance]$InheritanceType, [Guid]$InheritedObjectType) Add-FakeChange -Name "Add-DSACLCustom" -Data $PSBoundParameters -Target $TargetDN }

# ImportExcel
# ConvertTo-FakeCell function; returns a cell value as the real Export-Excel (ImportExcel 7.8.10, Public/Export-Excel.ps1) would write it, in the same order of checks; -notcontains, because -ne on an array filters it
Function ConvertTo-FakeCell {
    Param ($Value, [String[]]$NoHyperLinkConversion)
    If ($null -eq $Value -or $Value -is [System.ValueType]) { return $Value }
    If ($Value -isnot [String]) { return $Value.ToString() }
    If ($Value.Length -gt 0 -and $Value[0] -eq '=') { return [PSCustomObject]@{ Formula = ($Value -replace '^=', '') } }
    If (@($NoHyperLinkConversion) -notcontains '*' -and [System.Uri]::IsWellFormedUriString($Value, [System.UriKind]::Absolute)) { return [PSCustomObject]@{ Hyperlink = $Value } }
    $Number = $null
    If ($Value -match '\d' -and [Double]::TryParse($Value, [System.Globalization.NumberStyles]::Any, [System.Globalization.NumberFormatInfo]::CurrentInfo, [Ref]$Number)) { return $Number }
    return $Value
}
Function Export-Excel {
    [CmdletBinding()]
    Param ([Parameter(ValueFromPipeline = $true)]$InputObject, [String]$WorksheetName, [String]$Path, [String[]]$NoHyperLinkConversion)
    Begin { $Rows = [System.Collections.Generic.List[Object]]::new() }
    Process { If ($null -ne $InputObject) { $Rows.Add($InputObject) } }
    End {
        If ((Get-FakeState -Key "ExportFails") -contains "true") { Write-Error -Message "The file is locked."; return }
        # Write a file, only in the tests' own folder
        If ([System.IO.Path]::GetFullPath($Path).StartsWith($env:OZO_TEST_ROOT + "\", [StringComparison]::OrdinalIgnoreCase) -eq $false) { throw ("The fake Export-Excel refused a path outside the tests' folder: " + $Path) }
        If ((Get-FakeState -Key "ExportWritesNothing") -notcontains "true") { [System.IO.File]::WriteAllText($Path, "fake") }
        # Record each row cell by cell, as the real one writes it, and the text of each cell that arrived as an object rather than a string or a value, such as a StringBuilder, which the real one writes as plain text whatever it starts with
        $Literals = [System.Collections.Generic.List[String]]::new()
        $Cells = @($Rows | ForEach-Object {
            $Row = [Ordered]@{}
            ForEach ($Property in $_.PSObject.Properties) {
                If ($null -ne $Property.Value -and $Property.Value -isnot [String] -and $Property.Value -isnot [System.ValueType]) { $Literals.Add($Property.Value.ToString()) }
                $Row[$Property.Name] = ConvertTo-FakeCell -Value $Property.Value -NoHyperLinkConversion $NoHyperLinkConversion
            }
            [PSCustomObject]$Row | ConvertTo-Json -Compress -Depth 3
        })
        Add-FakeRecord -Kind "Sheet" -Name $WorksheetName -Data @{ Path = $Path; NoHyperLinkConversion = ($NoHyperLinkConversion -join ","); Rows = ($Cells -join "`n"); Literals = (ConvertTo-Json -InputObject @($Literals.ToArray()) -Compress) }
    }
}

# OZO, OZOAD, OZOFiles and OZOLogger
Function Get-OZO8601Date { [CmdletBinding()] Param ([Switch]$Time) If ($Time) { return "20261209120000" }; return "20261209" }
Function New-OZOADGuidMap {
    [CmdletBinding()]
    Param ()
    Add-FakeRecord -Kind "Lookup" -Name "New-OZOADGuidMap" -Data @{}
    If ((Get-FakeState -Key "SchemaFails") -contains "true") { throw "The schema can't be read." }
    $Map = @{ organizationalUnit = [Guid]"bf967aa5-0de6-11d0-a285-00aa003049e2"; "msFVE-RecoveryInformation" = [Guid]"ea715d30-8f53-40d0-bd1e-6109186d782c"; computer = [Guid]"bf967a86-0de6-11d0-a285-00aa003049e2"; user = [Guid]"bf967aba-0de6-11d0-a285-00aa003049e2"; userAccountControl = [Guid]"bf967a68-0de6-11d0-a285-00aa003049e2" }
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
    # Like the real one, takes the path as a wildcard
    If ((Test-Path -Path $Path) -eq $false) { return $false }
    $Unwritable = @(Get-FakeState -Key "UnwritableFolders")
    return ($Unwritable -notcontains [System.Management.Automation.WildcardPattern]::Unescape($Path) -and $Unwritable -notcontains "*")
}
Function New-OZOLogger {
    [CmdletBinding()]
    Param ()
    $Logger = [PSCustomObject]@{ Name = "FakeLogger" }
    $AddRecord = ${function:Add-FakeRecord}
    $Logger | Add-Member -MemberType NoteProperty -Name AddRecord -Value $AddRecord
    $Logger | Add-Member -MemberType NoteProperty -Name Stops -Value @(Get-FakeState -Key "LogStops")
    $Logger | Add-Member -MemberType NoteProperty -Name Console -Value "on"
    $Logger | Add-Member -MemberType ScriptMethod -Name SetConsoleOutput -Value { Param ([String]$Setting) $this.Console = $Setting }
    $Logger | Add-Member -MemberType ScriptMethod -Name Write -Value { Param ([String]$Message, [String]$Level) & $this.AddRecord -Kind "Log" -Name $Level -Data @{ Message = $Message; Console = $this.Console }; If ($this.Stops -contains $Level -or ($this.Stops -contains "Granted" -and $Message -like "Granted *")) { throw $Message } }
    return $Logger
}

# Call a function while the module loads
$null = Get-FakeState -Key "Loading"
