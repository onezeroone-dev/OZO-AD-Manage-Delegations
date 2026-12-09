BeforeDiscovery {
    # Set the exact call that each OU permission makes, recorded from version 0.0.2; ReadBitLockerRecovery never worked there
    $Ou = "bf967aa5-0de6-11d0-a285-00aa003049e2"
    $script:OUPermissions = @(
        @{ Name = "CreateChildComputers"; Command = "Add-DSACLCreateChild"; Expected = "AccessType=Allow; ObjectTypeName=Computer" }
        @{ Name = "CreateChildContacts"; Command = "Add-DSACLCreateChild"; Expected = "AccessType=Allow; ObjectTypeName=Contact" }
        @{ Name = "CreateChildGroups"; Command = "Add-DSACLCreateChild"; Expected = "AccessType=Allow; ObjectTypeName=Group" }
        @{ Name = "CreateChildUsers"; Command = "Add-DSACLCreateChild"; Expected = "AccessType=Allow; ObjectTypeName=User" }
        @{ Name = "CreateOUs"; Command = "Add-DSACLCreateChild"; Expected = "AccessType=Allow; ObjectTypeGuid=$Ou" }
        @{ Name = "DeleteChildComputers"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeName=Computer" }
        @{ Name = "DeleteChildContacts"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeName=Contact" }
        @{ Name = "DeleteChildGroups"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeName=Group" }
        @{ Name = "DeleteChildUsers"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeName=User" }
        @{ Name = "DeleteChildUser"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeName=User" }
        @{ Name = "DeleteOUs"; Command = "Add-DSACLDeleteChild"; Expected = "AccessType=Allow; ObjectTypeGuid=$Ou" }
        @{ Name = "DomainJoinComputer"; Command = "Add-DSACLJoinDomain"; Expected = "AllowCreate=True" }
        @{ Name = "EnableDisableComputers"; Command = "Add-DSACLWriteAccountRestrictions"; Expected = "AccessType=Allow; ObjectTypeName=Computer" }
        @{ Name = "EnableDisableUsers"; Command = "Add-DSACLWriteAccountRestrictions"; Expected = "AccessType=Allow; ObjectTypeName=User" }
        @{ Name = "FullControlComputers"; Command = "Add-DSACLFullControl"; Expected = "AccessType=Allow; ObjectTypeName=Computer" }
        @{ Name = "FullControlContacts"; Command = "Add-DSACLFullControl"; Expected = "AccessType=Allow; ObjectTypeName=Contact" }
        @{ Name = "FullControlGroups"; Command = "Add-DSACLFullControl"; Expected = "AccessType=Allow; ObjectTypeName=Group" }
        @{ Name = "FullControlUsers"; Command = "Add-DSACLFullControl"; Expected = "AccessType=Allow; ObjectTypeName=User" }
        @{ Name = "FullControlOUs"; Command = "Add-DSACLFullControl"; Expected = "AccessType=Allow; ObjectTypeGuid=$Ou" }
        @{ Name = "LinkGPO"; Command = "Add-DSACLLinkGPO"; Expected = "AccessType=Allow" }
        @{ Name = "ModifyGroupMembership"; Command = "Add-DSACLManageGroupMember"; Expected = "AccessType=Allow" }
        @{ Name = "ReadBitLockerRecovery"; Command = "Add-DSACLCustom"; Expected = "AccessControlType=Allow; ActiveDirectoryRights=ReadProperty, ExtendedRight; InheritanceType=All; InheritedObjectType=ea715d30-8f53-40d0-bd1e-6109186d782c; ObjectType=00000000-0000-0000-0000-000000000000" }
        @{ Name = "ResetUserPasswords"; Command = "Add-DSACLResetPassword"; Expected = "AccessType=Allow; ObjectTypeName=User" }
    )
}

BeforeAll {
    # Load the helpers and write the fake modules
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestDoubles.ps1")
    New-OZOTestModules
    # Returns the arguments of a recorded change as sorted text, without the ones in Except
    Function Get-ChangeText {
        Param ($Change, [String[]]$Except = @())
        (@($Change.Data.PSObject.Properties | Where-Object { $Except -notcontains $_.Name } | Sort-Object -Property Name | ForEach-Object { $_.Name + "=" + $_.Value }) -join "; ")
    }
    # A configuration with one permission of every type
    $script:EveryType = @{
        ADOUDelegations         = @(@{ OUs = @("OU=A,DC=contoso,DC=com"); Identities = @("Delegates"); Permissions = @("FullControlUsers") })
        ADGPOPermissions        = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @("GpoEdit") })
        ADDFSNRootPermissions   = @(@{ DFSNRoots = @("\\contoso.com\Root"); Identities = @("Delegates") })
        ADDFSNFolderPermissions = @(@{ DFSNFolders = @("\\contoso.com\Root\Folder"); Identities = @("Delegates") })
        ADDFSRPermissions       = @(@{ DFSRGroups = @("RG1"); Identities = @("Delegates") })
    }
}

Describe "OU delegations" {
    BeforeAll {
        $script:OUName = "OU=A,DC=contoso,DC=com"
    }
    It "grants <Name> with exactly the expected <Command> call" -ForEach $script:OUPermissions {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $Name)
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Name | Should -Be $Command
        $Run.Changes[0].Data.TargetDN | Should -Be $script:OUName
        $Run.Changes[0].Data.DelegateDN | Should -Be "CN=Delegates,OU=Fake,DC=contoso,DC=com"
        Get-ChangeText -Change $Run.Changes[0] -Except "TargetDN", "DelegateDN" | Should -Be $Expected
        $Run.ExitCode | Should -Be 0
        (Get-OZOTestRows -Run $Run).Success | Should -BeTrue
    }
    It "creates one row for each OU, identity and permission, in order" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "OU=A", "OU=B" -Identities "I1", "I2" -Permissions "LinkGPO", "DeleteOUs")
        (Get-OZOTestRows -Run $Run).Description | Should -Be @("LinkGPO for I1 on OU=A", "DeleteOUs for I1 on OU=A", "LinkGPO for I2 on OU=A", "DeleteOUs for I2 on OU=A", "LinkGPO for I1 on OU=B", "DeleteOUs for I1 on OU=B", "LinkGPO for I2 on OU=B", "DeleteOUs for I2 on OU=B")
        $Run.Changes.Count | Should -Be 8
    }
    It "reads the AD schema once, however many rows there are" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Identities "I1", "I2", "I3")
        @($Run.Lookups | Where-Object { $_.Name -eq "New-OZOADGuidMap" }).Count | Should -Be 1
    }
    It "doesn't read the AD schema when there are no OU delegations" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = $script:EveryType.ADGPOPermissions }
        @($Run.Lookups | Where-Object { $_.Name -eq "New-OZOADGuidMap" }).Count | Should -Be 0
        $Run.Changes.Count | Should -Be 1
    }
    It "rejects the unknown permission '<_>', grants nothing and exits 1" -ForEach @("NoSuchPermission", "FullControl", "FullControl*", "DomainLeaveComputer", "Count") {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $_)
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Permission does not exist"
    }
    It "rejects a missing identity, a missing OU and an identity lookup that fails" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Identities "Nobody") -State @{ MissingIdentities = @("Nobody") }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Identity does not exist in AD"
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "OU=None") -State @{ MissingTargets = @("OU=None") }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Unable to obtain ACL for OU=None"
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -State @{ LookupFails = "true" }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Unable to contact the server"
    }
    It "doesn't accept a well-known principal that has no distinguished name" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Identities "Authenticated Users") -State @{ WellKnown = @("Authenticated Users") }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
    }
    It "escapes the identity in the LDAP filter" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Identities 'a*(b)\c')
        $Lookup = @($Run.Lookups | Where-Object { $_.Name -eq "Get-ADObject" })
        $Lookup.Count | Should -Be 1
        $Lookup[0].Data.LDAPFilter | Should -BeExactly '(sAMAccountName=a\2a\28b\29\5cc)'
    }
    It "never grants <Permission> when the schema has no <Class> class, because it would then apply to every class" -ForEach @(
        @{ Permission = "ReadBitLockerRecovery"; Class = "msFVE-RecoveryInformation" }
        @{ Permission = "FullControlOUs"; Class = "organizationalUnit" }
        @{ Permission = "CreateOUs"; Class = "organizationalUnit" }
        @{ Permission = "DeleteOUs"; Class = "organizationalUnit" }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $Permission, "LinkGPO") -State @{ MissingClasses = @($Class) }
        $Run.Changes.Name | Should -Be "Add-DSACLLinkGPO"
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run)[0].Messages | Should -Match ("no class named " + $Class)
    }
    It "carries on without the schema map when it can't be read, and exits 1" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions "FullControlOUs", "LinkGPO") -State @{ SchemaFails = "true" }
        $Run.Changes.Name | Should -Be "Add-DSACLLinkGPO"
        $Run.ExitCode | Should -Be 1
        $Run.Sheets.Count | Should -Be 5
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match "The schema can't be read" }).Count | Should -Be 1
    }
}

Describe "GPO and DFS permissions" {
    It "grants <_> with Set-GPPermission" -ForEach @("GpoRead", "GpoApply", "GpoEdit", "GpoEditDeleteModifySecurity") {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @($_) }) }
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Name | Should -Be "Set-GPPermission"
        Get-ChangeText -Change $Run.Changes[0] -Except "Confirm" | Should -Be ("Name=Test GPO; PermissionLevel=" + $_ + "; TargetName=Delegates; TargetType=Group")
        $Run.ExitCode | Should -Be 0
    }
    It "makes exactly the expected calls for DFS" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType
        $Run.Changes.Name | Should -Be @("Add-DSACLFullControl", "Set-GPPermission", "Set-DfsnRoot", "Grant-DfsnAccess", "Grant-DfsrDelegation")
        Get-ChangeText -Change $Run.Changes[2] -Except "Confirm" | Should -Be "GrantAdminAccounts=Delegates; Path=\\contoso.com\Root"
        Get-ChangeText -Change $Run.Changes[3] -Except "Confirm" | Should -Be "AccountName=Delegates; Path=\\contoso.com\Root\Folder"
        Get-ChangeText -Change $Run.Changes[4] -Except "Confirm", "Force" | Should -Be "AccountName=Delegates; GroupName=RG1"
        $Run.ExitCode | Should -Be 0
    }
    It "rejects the unknown GPO permission '<_>' without calling Set-GPPermission" -ForEach @("GpoNoSuch", "None", "GpoCustom", "Gpo") {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @($_) }) }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Permission is not handled"
    }
    It "rejects a missing identity in every type" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ MissingIdentities = @("Delegates") }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Count | Should -Be 5
        ForEach ($Row in $Rows) {
            $Row.Success | Should -BeFalse
            $Row.Messages | Should -Match "does not exist in AD"
        }
    }
    It "rejects a missing GPO, DFSN root, DFSN folder and DFSR group (<State>)" -ForEach @(@{ State = "MissingTargets" }, @{ State = "EmptyTargets" }) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ $State = @("Test GPO", "\\contoso.com\Root", "\\contoso.com\Root\Folder", "RG1") }
        $Run.Changes.Name | Should -Be "Add-DSACLFullControl"
        $Run.ExitCode | Should -Be 1
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows[1].Messages | Should -Match "GPO does not exist in AD"
        $Rows[2].Messages | Should -Match "DFSN root does not exist in DFS"
        $Rows[3].Messages | Should -Match "DFSN folder does not exist in DFS"
        $Rows[4].Messages | Should -Match "DFSR group does not exist in DFS"
    }
    It "accepts '<_>', which has no sAMAccountName but is a valid account name" -ForEach @("Authenticated Users", "CONTOSO\Delegates") {
        $Configuration = @{
            ADGPOPermissions  = @(@{ GPONames = @("Test GPO"); GroupNames = @($_); Permissions = @("GpoApply") })
            ADDFSRPermissions = @(@{ DFSRGroups = @("RG1"); Identities = @($_) })
        }
        $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration -State @{ WellKnown = @($_) }
        $Run.Changes.Name | Should -Be @("Set-GPPermission", "Grant-DfsrDelegation")
        $Run.Changes[0].Data.TargetName | Should -Be $_
        $Run.ExitCode | Should -Be 0
    }
    It "reports a lookup that fails as a failed lookup" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ LookupFails = "true" }
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        ForEach ($Row in @(Get-OZOTestRows -Run $Run)) { $Row.Messages | Should -Match "Unable to contact the server" }
    }
    It "keeps the underlying error when a grant fails, and carries on with the others" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ FailTargets = @("OU=A,DC=contoso,DC=com", "Test GPO", "\\contoso.com\Root", "\\contoso.com\Root\Folder") }
        $Run.Changes.Count | Should -Be 5
        $Run.ExitCode | Should -Be 1
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Success | Should -Be @($false, $false, $false, $false, $true)
        ForEach ($Row in $Rows[0..3]) { $Row.Messages | Should -Match "Access is denied" }
    }
}

Describe "-WhatIf and -Confirm" {
    It "changes nothing with -WhatIf, says what it would do and exits 0" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-WhatIf"
        $Run.Changes.Count | Should -Be 0
        $Run.Sheets.Count | Should -Be 0
        $Run.ExitCode | Should -Be 0
        @($Run.Lookups | Where-Object { $_.Name -eq "Get-ADObject" }).Count | Should -Be 5
        @([Regex]::Matches($Run.StdOut, "What if: Grant ")).Count | Should -Be 5
        $Run.StdOut | Should -Match "Export Excel report"
        $Run.Log.Message | Should -Not -Contain "Provided output directory is not writable."
    }
    It "still reports a permission that would fail with -WhatIf, and exits 1" {
        $Configuration = $script:EveryType.Clone()
        $Configuration.ADOUDelegations = @(@{ OUs = @("OU=A"); Identities = @("Delegates"); Permissions = @("NoSuch", "LinkGPO") })
        $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration -ArgumentList "-WhatIf" -PassThru
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
        $Run.Results.Outcome | Should -Be @("Failed", "WhatIf", "WhatIf", "WhatIf", "WhatIf", "WhatIf")
        $Run.Results.Success | Should -Not -Contain $true
        $Run.Results[1].Messages | Should -Match "would be granted"
    }
    It "asks before every permission with -Confirm, and grants only the ones that are confirmed" {
        # Yes, no, yes, no, no, and yes to the report
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -StandardInput "Y`r`nN`r`nY`r`nN`r`nN`r`nY`r`n"
        $Run.Changes.Name | Should -Be @("Add-DSACLFullControl", "Set-DfsnRoot")
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Success | Should -Be @($true, $false, $true, $false, $false)
        $Rows[1].Messages | Should -Match "Declined"
        $Run.ExitCode | Should -Be 0
    }
    It "doesn't prompt without -Confirm" {
        # With no standard input, a prompt would fail
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType
        $Run.Changes.Count | Should -Be 5
        $Run.ExitCode | Should -Be 0
        $Run.StdErr | Should -BeNullOrEmpty
    }
}

Describe "Configuration" {
    It "exits 1 and changes nothing when the configuration is <Case>" -ForEach @(
        @{ Case = "not JSON"; Text = "{ not json"; Message = "Invalid JSON" }
        @{ Case = "empty"; Text = ""; Message = "JSON" }
        @{ Case = "null"; Text = "null"; Message = "JSON" }
        @{ Case = "a string"; Text = '"ADOUDelegations"'; Message = "is not an object" }
        @{ Case = "an empty array"; Text = "[]"; Message = "JSON" }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $Text
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match $Message }).Count | Should -Be 1
        $Run.Log[-1].Message | Should -Be "Process complete with errors."
    }
    It "exits 1 when the configuration file doesn't exist" {
        $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", "C:\NoSuchFolder\none.json"
        $Run.ExitCode | Should -Be 1
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match "Could not read configuration file" }).Count | Should -Be 1
    }
    It "treats every top-level key as optional" -ForEach @("ADOUDelegations", "ADGPOPermissions", "ADDFSNRootPermissions", "ADDFSNFolderPermissions", "ADDFSRPermissions") {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ $_ = $script:EveryType[$_]; ADUsers = @("ignored") }
        $Run.Changes.Count | Should -Be 1
        $Run.ExitCode | Should -Be 0
        $Run.StdErr | Should -BeNullOrEmpty
    }
    It "warns and exits 0 when there is nothing to grant (<_>)" -ForEach @('{}', '{"ADOUDelegations":null,"ADGPOPermissions":[]}', '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":[],"Permissions":["LinkGPO"]}]}') {
        $Run = Invoke-OZOScriptUnderTest -Configuration $_
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 0
        $Run.Sheets.Count | Should -Be 0
        $Run.Log.Message | Should -Contain "No objects were processed."
    }
    It "reports an OU delegation entry without <_>, and grants nothing" -ForEach @("OUs", "Identities", "Permissions") {
        $Configuration = New-OZOTestDelegation
        $Configuration.ADOUDelegations[0].Remove($_)
        $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Count | Should -Be 1
        $Rows[0].Messages | Should -Match "cannot be empty or null"
    }
    It "reports a GPO or DFS entry without its keys, and grants nothing" {
        $Run = Invoke-OZOScriptUnderTest -Configuration '{"ADGPOPermissions":[{"Description":"x"}],"ADDFSNRootPermissions":[{}],"ADDFSNFolderPermissions":[{}],"ADDFSRPermissions":[{}]}'
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Count | Should -Be 4
        $Rows[0].Messages | Should -Match "Group cannot be empty.*GpoName cannot be empty.*Permission cannot be empty"
        $Rows[1].Messages | Should -Match "Identity cannot be empty.*DFSNRoot cannot be empty"
        $Rows[2].Messages | Should -Match "Identity cannot be empty.*DFSNFolder cannot be empty"
        $Rows[3].Messages | Should -Match "Identity cannot be empty.*DFSRGroup cannot be empty"
    }
    It "accepts a single value instead of an array, and a top-level array" {
        $Run = Invoke-OZOScriptUnderTest -Configuration '[{"ADOUDelegations":{"OUs":"OU=A","Identities":"I1","Permissions":"LinkGPO"}},{"ADOUDelegations":[{"OUs":"OU=B","Identities":"I1","Permissions":"LinkGPO"}]}]'
        $Run.Changes.Data.TargetDN | Should -Be @("OU=A", "OU=B")
        $Run.ExitCode | Should -Be 0
    }
}

Describe "Default configuration" {
    BeforeAll {
        $script:NewJson = (New-OZOTestDelegation -OUs "OU=New" | ConvertTo-Json -Depth 5)
        $script:OldJson = (New-OZOTestDelegation -OUs "OU=Old" | ConvertTo-Json -Depth 5)
    }
    It "is ozo-ad-manage-delegations.json in the script's folder, when started with -File" {
        $Run = Invoke-OZOScriptUnderTest -ScriptFolderFiles @{ "ozo-ad-manage-delegations.json" = $script:NewJson }
        $Run.Changes.Data.TargetDN | Should -Be "OU=New"
        $Run.ExitCode | Should -Be 0
        $Run.Log.Message -match "old default" | Should -BeNullOrEmpty
    }
    It "wins over the old default, ad-create-delegations.json" {
        $Run = Invoke-OZOScriptUnderTest -ScriptFolderFiles @{ "ozo-ad-manage-delegations.json" = $script:NewJson; "ad-create-delegations.json" = $script:OldJson }
        $Run.Changes.Data.TargetDN | Should -Be "OU=New"
        $Run.Log.Message -match "old default" | Should -BeNullOrEmpty
    }
    It "falls back to the old default with a warning" {
        $Run = Invoke-OZOScriptUnderTest -ScriptFolderFiles @{ "ad-create-delegations.json" = $script:OldJson }
        $Run.Changes.Data.TargetDN | Should -Be "OU=Old"
        $Run.ExitCode | Should -Be 0
        @($Run.Log | Where-Object { $_.Level -eq "Warning" -and $_.Message -match "old default configuration file .*ad-create-delegations\.json" }).Count | Should -Be 1
    }
    It "exits 1 when neither file exists" {
        $Run = Invoke-OZOScriptUnderTest -ScriptFolderFiles @{ "unrelated.txt" = "x" }
        $Run.ExitCode | Should -Be 1
        $Run.Log.Message -match "Could not read configuration file .*ozo-ad-manage-delegations\.json" | Should -Not -BeNullOrEmpty
    }
    It "isn't used when -Configuration names a file that doesn't exist" {
        $Run = Invoke-OZOScriptUnderTest -ScriptFolderFiles @{ "ozo-ad-manage-delegations.json" = $script:NewJson; "ad-create-delegations.json" = $script:OldJson } -ArgumentList "-Configuration", "C:\NoSuchFolder\none.json"
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
    }
}

Describe "Report" {
    It "has the same five worksheets and columns as version 0.0.2" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType
        $Run.Sheets.Name | Should -Be @("Delegations", "GPO Permissions", "DFSN Root Permissions", "DFSN Folder Permissions", "DFSR Permissions")
        $Headings = @($Run.Sheets | ForEach-Object { (@($_.Data.Rows[0].PSObject.Properties.Name) -join ",") })
        $Headings | Should -Be @("Delegation,Success,Messages", "GPO Permission,Success,Messages", "DFSN Root Permission,Success,Messages", "DFSN Folder Permission,Success,Messages", "DFSR Permission,Success,Messages")
        (Get-OZOTestRows -Run $Run).Description | Should -Be @("FullControlUsers for Delegates on OU=A,DC=contoso,DC=com", "GpoEdit for Delegates on Test GPO", "Permission for Delegates on \\contoso.com\Root", "Permission for Delegates on \\contoso.com\Root\Folder", "Permission for Delegates to RG1")
    }
    It "has all five worksheets even when only one type has rows" {
        (Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation)).Sheets.Count | Should -Be 5
    }
    It "is written to the current location by default" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation)
        $Run.Sheets[0].Data.Path | Should -Be (Join-Path -Path $Run.Folder -ChildPath "20261209120000-ozo-ad-manage-delegations.xlsx")
    }
    It "is written to OutDir" {
        $OutDir = Join-Path -Path $TestDrive -ChildPath "Out"
        $null = New-Item -ItemType Directory -Path $OutDir -Force
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -ArgumentList "-OutDir", $OutDir
        $Run.Sheets[0].Data.Path | Should -Be (Join-Path -Path $OutDir -ChildPath "20261209120000-ozo-ad-manage-delegations.xlsx")
    }
    It "falls back to the current location, with a warning, when OutDir <Case>" -ForEach @(@{ Case = "isn't writable"; Exists = $true }, @{ Case = "doesn't exist"; Exists = $false }) {
        $OutDir = Join-Path -Path $TestDrive -ChildPath ([Guid]::NewGuid().ToString("N"))
        If ($Exists) { $null = New-Item -ItemType Directory -Path $OutDir }
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -ArgumentList "-OutDir", $OutDir -State @{ UnwritableFolders = @($OutDir) }
        $Run.Sheets[0].Data.Path | Should -BeLike (Join-Path -Path $Run.Folder -ChildPath "*.xlsx")
        @($Run.Log | Where-Object { $_.Level -eq "Warning" -and $_.Message -eq "Provided output directory is not writable." }).Count | Should -Be 1
        $Run.ExitCode | Should -Be 0
    }
    It "grants nothing and exits 1 when nowhere is writable" {
        $Blocked = Join-Path -Path $TestDrive -ChildPath "Blocked"
        $null = New-Item -ItemType Directory -Path $Blocked -Force
        # The wrapper script runs in the child process, so the current location can be one that the state names
        $StateFile = @{ UnwritableFolders = @($Blocked, $env:SystemRoot) }
        $Wrapper = Join-Path -Path $TestDrive -ChildPath "location.ps1"
        $Json = Join-Path -Path $TestDrive -ChildPath "location.json"
        $StatePath = Join-Path -Path $TestDrive -ChildPath "location-state.json"
        $Log = Join-Path -Path $TestDrive -ChildPath "location.log"
        Set-Content -LiteralPath $Json -Value (New-OZOTestDelegation | ConvertTo-Json -Depth 5)
        Set-Content -LiteralPath $StatePath -Value ($StateFile | ConvertTo-Json)
        Set-Content -LiteralPath $Wrapper -Value ("Set-Location -LiteralPath '" + $env:SystemRoot + "'; & '" + $script:OZOScriptPath + "' -Configuration '" + $Json + "' -OutDir '" + $Blocked + "'; exit `$LASTEXITCODE")
        $Run = Start-OZOTestProcess -Path $Wrapper -LogPath $Log -StatePath $StatePath -WorkingDirectory $TestDrive
        $Run.ExitCode | Should -Be 1
        $Text = (Get-Content -LiteralPath $Log -Raw)
        $Text | Should -Match "cannot proceed"
        $Text | Should -Not -Match '"Change"'
    }
    It "is still written when a permission fails" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions "NoSuch", "LinkGPO")
        $Run.Sheets.Count | Should -Be 5
        (Get-OZOTestRows -Run $Run).Success | Should -Be @($false, $true)
        $Run.ExitCode | Should -Be 1
        $Run.Log.Message | Should -Contain "1 of 2 permissions failed."
    }
    It "makes the script exit 1, with an error, when it can't be written" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -State @{ ExportFails = "true" }
        $Run.Changes.Count | Should -Be 1
        $Run.ExitCode | Should -Be 1
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match "The file is locked" }).Count | Should -Be 1
    }
}

Describe "-PassThru" {
    It "writes one object for each permission" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -PassThru
        $Run.ExitCode | Should -Be 0
        $Run.Results.Count | Should -Be 5
        @($Run.Results[0].PSObject.Properties.Name) | Should -Be @("Type", "Target", "Identity", "Permission", "Description", "Validates", "Success", "Outcome", "Messages")
        $Run.Results.Type | Should -Be @("OU delegation", "GPO permission", "DFSN root permission", "DFSN folder permission", "DFSR permission")
        $Run.Results.Target | Should -Be @("OU=A,DC=contoso,DC=com", "Test GPO", "\\contoso.com\Root", "\\contoso.com\Root\Folder", "RG1")
        $Run.Results.Outcome | Should -Be @("Granted", "Granted", "Granted", "Granted", "Granted")
        $Run.Results[0].Identity | Should -Be "Delegates"
        $Run.Results[0].Permission | Should -Be "FullControlUsers"
        $Run.Results[0].Success | Should -BeTrue
        $Run.Results[0].Validates | Should -BeTrue
    }
    It "writes failures too, with Messages as an array, and exits 1" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ FailTargets = @("RG1") } -PassThru
        $Run.ExitCode | Should -Be 1
        $Run.Results.Outcome | Should -Be @("Granted", "Granted", "Granted", "Granted", "Failed")
        $Run.Results[4].Messages.Count | Should -Be 1
        ($Run.Results[4].Messages -is [String]) | Should -BeFalse
        $Run.Results[4].Messages[0] | Should -Match "Access is denied"
    }
    It "is off by default: the script writes nothing to the pipeline" {
        $Folder = Join-Path -Path $TestDrive -ChildPath "Pipeline"
        $null = New-Item -ItemType Directory -Path $Folder -Force
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "c.json") -Value ($script:EveryType | ConvertTo-Json -Depth 5)
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "s.json") -Value "{}"
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "w.ps1") -Value ("`$Out = @(& '" + $script:OZOScriptPath + "' -Configuration '" + (Join-Path -Path $Folder -ChildPath "c.json") + "'); exit (100 + `$Out.Count)")
        $Run = Start-OZOTestProcess -Path (Join-Path -Path $Folder -ChildPath "w.ps1") -LogPath (Join-Path -Path $Folder -ChildPath "l.log") -StatePath (Join-Path -Path $Folder -ChildPath "s.json") -WorkingDirectory $Folder
        $Run.ExitCode | Should -Be 100
        @(Get-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "l.log") | Where-Object { $_ -match '"Change"' }).Count | Should -Be 5
    }
}

Describe "Example configuration" {
    BeforeAll {
        $script:ExampleText = Get-Content -LiteralPath (Join-Path -Path $PSScriptRoot -ChildPath "..\..\ozo-ad-manage-delegations-EXAMPLE.json") -Raw
        $script:Example = $script:ExampleText | ConvertFrom-Json
    }
    It "never grants control of the default domain policies, which would be equivalent to Domain Admin" {
        $Names = @($script:Example.ADGPOPermissions | ForEach-Object { $_.GPONames })
        $Names.Count | Should -BeGreaterThan 40
        $Names | Should -Not -Contain "Default Domain Policy"
        $Names | Should -Not -Contain "Default Domain Controllers Policy"
        $script:ExampleText | Should -Not -Match 'Default Domain (Controllers )?Policy'
    }
    It "passes validation: every row is granted" {
        # Count the rows that the example defines
        $Count = 0
        ForEach ($Entry in $script:Example.ADOUDelegations) { $Count += $Entry.OUs.Count * $Entry.Identities.Count * $Entry.Permissions.Count }
        ForEach ($Entry in $script:Example.ADGPOPermissions) { $Count += $Entry.GPONames.Count * $Entry.GroupNames.Count * $Entry.Permissions.Count }
        ForEach ($Entry in $script:Example.ADDFSNRootPermissions) { $Count += $Entry.DFSNRoots.Count * $Entry.Identities.Count }
        ForEach ($Entry in $script:Example.ADDFSNFolderPermissions) { $Count += $Entry.DFSNFolders.Count * $Entry.Identities.Count }
        ForEach ($Entry in $script:Example.ADDFSRPermissions) { $Count += $Entry.DFSRGroups.Count * $Entry.Identities.Count }
        $Count | Should -BeGreaterThan 80
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:ExampleText
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be $Count
        @(Get-OZOTestRows -Run $Run | Where-Object { $_.Success -ne $true }).Count | Should -Be 0
    }
}
