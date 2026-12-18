BeforeDiscovery {
    # Set the exact call that each OU permission makes, recorded from version 0.0.2; ReadBitLockerRecovery never worked there, and EnableDisable* granted more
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
        @{ Name = "EnableDisableComputers"; Command = "Add-DSACLCustom"; Expected = "AccessControlType=Allow; ActiveDirectoryRights=WriteProperty; InheritanceType=Descendents; InheritedObjectType=bf967a86-0de6-11d0-a285-00aa003049e2; ObjectType=bf967a68-0de6-11d0-a285-00aa003049e2" }
        @{ Name = "EnableDisableUsers"; Command = "Add-DSACLCustom"; Expected = "AccessControlType=Allow; ActiveDirectoryRights=WriteProperty; InheritanceType=Descendents; InheritedObjectType=bf967aba-0de6-11d0-a285-00aa003049e2; ObjectType=bf967a68-0de6-11d0-a285-00aa003049e2" }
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
    It "grants on an OU whose name contains a comma or brackets (<_>)" -ForEach @('OU=Sales\, EMEA,DC=contoso,DC=com', 'OU=Lab [1],DC=contoso,DC=com') {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs $_)
        (Get-OZOTestRows -Run $Run).Messages | Should -BeNullOrEmpty
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Data.TargetDN | Should -BeExactly $_
        $Run.ExitCode | Should -Be 0
    }
    It "rejects an OU whose security descriptor can't be read" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -State @{ HiddenTargets = @("OU=A,DC=contoso,DC=com") }
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "Unable to obtain ACL for OU=A,DC=contoso,DC=com"
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
    }
    It "rejects an identity that two objects in AD share" {
        $Run = Invoke-OZOScriptUnderTest -State @{ AmbiguousIdentities = @("Twins") } -Configuration @{
            ADOUDelegations  = (New-OZOTestDelegation -Identities "Twins").ADOUDelegations
            ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Twins"); Permissions = @("GpoEdit") })
        }
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Count | Should -Be 2
        ForEach ($Row in $Rows) { $Row.Messages | Should -Match "does not exist in AD" }
    }
    It "rejects an OU that isn't a distinguished name, because DSACL can't use it" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "8c8d4d3f-3a5c-4b0e-9d0f-6f1c2f0d9a11")
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "not a distinguished name"
        $Run.Changes.Count | Should -Be 0
        $Run.ExitCode | Should -Be 1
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
    It "never grants <Permission> when the schema has no <Class>, because it would then apply to every class or property" -ForEach @(
        @{ Permission = "EnableDisableComputers"; Class = "userAccountControl" }
        @{ Permission = "EnableDisableComputers"; Class = "computer" }
        @{ Permission = "EnableDisableUsers"; Class = "userAccountControl" }
        @{ Permission = "EnableDisableUsers"; Class = "user" }
        @{ Permission = "ReadBitLockerRecovery"; Class = "msFVE-RecoveryInformation" }
        @{ Permission = "FullControlOUs"; Class = "organizationalUnit" }
        @{ Permission = "CreateOUs"; Class = "organizationalUnit" }
        @{ Permission = "DeleteOUs"; Class = "organizationalUnit" }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $Permission, "LinkGPO") -State @{ MissingClasses = @($Class) }
        $Run.Changes.Name | Should -Be "Add-DSACLLinkGPO"
        $Run.ExitCode | Should -Be 1
        (Get-OZOTestRows -Run $Run)[0].Messages | Should -Match ("no class or attribute named " + $Class)
        # -WhatIf says so too
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $Permission) -State @{ MissingClasses = @($Class) } -ArgumentList "-WhatIf" -PassThru
        $Run.Results[0].Outcome | Should -Be "Failed"
        $Run.ExitCode | Should -Be 1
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
        Get-ChangeText -Change $Run.Changes[0] -Except "Confirm" | Should -Be ("Name=Test GPO; PermissionLevel=" + $_ + "; TargetName=CONTOSO\Delegates; TargetType=Group")
        $Run.ExitCode | Should -Be 0
    }
    It "makes exactly the expected calls for DFS" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType
        $Run.Changes.Name | Should -Be @("Add-DSACLFullControl", "Set-GPPermission", "Set-DfsnRoot", "Grant-DfsnAccess", "Grant-DfsrDelegation")
        Get-ChangeText -Change $Run.Changes[2] -Except "Confirm" | Should -Be "GrantAdminAccounts=CONTOSO\Delegates; Path=\\contoso.com\Root"
        Get-ChangeText -Change $Run.Changes[3] -Except "Confirm" | Should -Be "AccountName=CONTOSO\Delegates; Path=\\contoso.com\Root\Folder"
        Get-ChangeText -Change $Run.Changes[4] -Except "Confirm", "Force" | Should -Be "AccountName=CONTOSO\Delegates; GroupName=RG1"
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
        # Each line names the identity, the permission and the target; the console may wrap it
        $Text = $Run.StdOut -replace '\s+', ' '
        ForEach ($Line in @("OU delegation: FullControlUsers for Delegates on OU=A,DC=contoso,DC=com", "GPO permission: GpoEdit for Delegates on Test GPO", "DFSN root permission: Permission for Delegates on \\contoso.com\Root", "DFSN folder permission: Permission for Delegates on \\contoso.com\Root\Folder", "DFSR permission: Permission for Delegates to RG1")) {
            $Text | Should -Match ([Regex]::Escape("What if: Grant " + $Line) + "( |$)")
        }
        $Run.Log.Message | Should -Not -Contain "Provided output directory is not writable."
    }
    It "fails every type with -WhatIf, and exits 1, when <Case>" -ForEach @(
        @{ Case = "the identity is missing"; State = @{ MissingIdentities = @("Delegates") }; Message = "does not exist in AD" }
        @{ Case = "looking the identity up fails"; State = @{ LookupFails = "true" }; Message = "Unable to contact the server" }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State $State -ArgumentList "-WhatIf" -PassThru
        $Run.ExitCode | Should -Be 1
        $Run.Results.Outcome | Should -Be @("Failed", "Failed", "Failed", "Failed", "Failed")
        ForEach ($Result in $Run.Results) { ($Result.Messages -join "; ") | Should -Match $Message }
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
    It "grants nothing and writes no report when every prompt is answered <Case>" -ForEach @(@{ Case = "No"; Answers = "N`r`nN`r`nN`r`nN`r`nN`r`nN`r`n" }, @{ Case = "No to All"; Answers = "L`r`n" }) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -StandardInput $Answers
        $Run.Changes.Count | Should -Be 0
        $Run.Sheets.Count | Should -Be 0
        $Run.ExitCode | Should -Be 0
        $Run.Log[-1].Message | Should -Be "Process complete."
    }
    It "grants what is confirmed, and writes no report when that is declined" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -StandardInput "N`r`nY`r`nN`r`nN`r`nY`r`nN`r`n"
        $Run.Changes.Name | Should -Be @("Set-GPPermission", "Grant-DfsrDelegation")
        $Run.Sheets.Count | Should -Be 0
        $Run.ExitCode | Should -Be 0
    }
    It "fails the rest, logs every result and exits 1 when the answers run out after <Count>" -ForEach @(@{ Count = 0; Answers = ""; Granted = @() }, @{ Count = 2; Answers = "Y`r`nN`r`n"; Granted = @("Add-DSACLFullControl") }) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -StandardInput $Answers
        $Run.ExitCode | Should -Be 1
        @($Run.Changes | ForEach-Object { $_.Name }) | Should -Be $Granted
        $Run.Sheets.Count | Should -Be 0
        $Results = @($Run.Log.Message -like "Result: *")
        $Results.Count | Should -Be 5
        @($Results -like "*: Failed: *").Count | Should -Be (5 - $Count)
        $Results[4] | Should -Match "Stopped before granting DFSR permission\. Error message is: \S"
        $Run.Log[-1].Message | Should -Be "Process complete with errors."
    }
    It "fails every permission and exits 1 with -Confirm in a session that can't prompt" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -HostArgumentList "-NonInteractive"
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        @($Run.Log.Message -like "Result: *: Failed: *").Count | Should -Be 5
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
    It "rejects a list that holds something other than an object" {
        $Run = Invoke-OZOScriptUnderTest -Configuration '[{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["LinkGPO"]}]},"text"]'
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match "is not an object" }).Count | Should -Be 1
    }
    It "reads a file whose path has brackets, in UTF-8 or not" {
        $Folder = Join-Path -Path $TestDrive -ChildPath "Lab [1]"
        $null = [System.IO.Directory]::CreateDirectory($Folder)
        $Path = Join-Path -Path $Folder -ChildPath "c [2].json"
        ForEach ($Text in @("x", [String][Char]0xE9)) {
            [System.IO.File]::WriteAllBytes($Path, [System.Text.Encoding]::GetEncoding(28591).GetBytes('{"Description":"@","ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["LinkGPO"]}]}'.Replace("@", $Text)))
            $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", $Path
            $Run.ExitCode | Should -Be 0
            $Run.Changes.Count | Should -Be 1
        }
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

Describe "Configuration encoding" {
    BeforeAll {
        # An OU name with an accent, which every encoding here can write, and one with Japanese letters as well, which only Unicode can
        $script:Accented = "OU=Jos" + [Char]0xE9 + ",DC=contoso,DC=com"
        $script:Unicode = "OU=Jos" + [Char]0xE9 + [Char]0x65E5 + [Char]0x672C + ",DC=contoso,DC=com"
        $script:JsonPattern = '{"ADOUDelegations":[{"OUs":["@"],"Identities":["Delegates"],"Permissions":["LinkGPO"]}]}'
    }
    It "reads a file that is <Case>" -ForEach @(
        @{ Case = "UTF-8 without a BOM"; Encoding = [System.Text.UTF8Encoding]::new($false) }
        @{ Case = "UTF-8 with a BOM"; Encoding = [System.Text.UTF8Encoding]::new($true) }
        @{ Case = "UTF-16 with a BOM"; Encoding = [System.Text.UnicodeEncoding]::new($false, $true) }
    ) {
        [Byte[]]$Bytes = @($Encoding.GetPreamble()) + @($Encoding.GetBytes($script:JsonPattern.Replace("@", $script:Unicode)))
        $Run = Invoke-OZOScriptUnderTest -Configuration $Bytes
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Data.TargetDN | Should -BeExactly $script:Unicode
    }
    It "reads a file that isn't valid UTF-8 as Get-Content does: as ANSI in Windows PowerShell 5.1" {
        # In Latin-1, the accented letter is the byte E9, which isn't valid UTF-8 when a comma follows it
        [Byte[]]$Bytes = [System.Text.Encoding]::GetEncoding(28591).GetBytes($script:JsonPattern.Replace("@", $script:Accented))
        $Expected = If ($PSVersionTable.PSEdition -eq "Core") { $script:Accented.Replace([Char]0xE9, [Char]0xFFFD) } Else { "OU=Jos" + [System.Text.Encoding]::Default.GetString([Byte[]]@(0xE9)) + ",DC=contoso,DC=com" }
        $Run = Invoke-OZOScriptUnderTest -Configuration $Bytes
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Data.TargetDN | Should -BeExactly $Expected
    }
    It "reads a file that another program has open for writing, as Get-Content does" {
        $Path = Join-Path -Path $TestDrive -ChildPath "open.json"
        Set-Content -LiteralPath $Path -Value $script:JsonPattern.Replace("@", "OU=Open") -Encoding Ascii
        $Stream = [System.IO.FileStream]::new($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::ReadWrite)
        Try { $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", $Path } Finally { $Stream.Dispose() }
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 1
    }
    It "reads a UTF-8 file named by a path relative to PowerShell's current location, when that isn't the process's" {
        $Folder = Join-Path -Path $TestDrive -ChildPath "Relative"
        $null = New-Item -ItemType Directory -Path $Folder -Force
        [System.IO.File]::WriteAllText((Join-Path -Path $Folder -ChildPath "relative.json"), $script:JsonPattern.Replace("@", $script:Unicode), [System.Text.UTF8Encoding]::new($false))
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "state.json") -Value "{}" -Encoding Ascii
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "w.ps1") -Encoding Ascii -Value ("Set-Location -LiteralPath '" + $Folder + "'; & '" + $script:OZOScriptPath + "' -Configuration 'relative.json'")
        $null = Start-OZOTestProcess -Path (Join-Path -Path $Folder -ChildPath "w.ps1") -LogPath (Join-Path -Path $Folder -ChildPath "l.log") -StatePath (Join-Path -Path $Folder -ChildPath "state.json") -WorkingDirectory $TestDrive
        $Changes = @(Get-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "l.log") -Encoding UTF8 | ForEach-Object { $_ | ConvertFrom-Json } | Where-Object { $_.Kind -eq "Change" })
        $Changes.Count | Should -Be 1
        $Changes[0].Data.TargetDN | Should -BeExactly $script:Unicode
    }
}

Describe "Exit code under -File" {
    # The fake modules call a function while they load, as the real ImportExcel does, so exit 1 alone would give exit code 0 here
    It "is 1 when <Case>" -ForEach @(
        @{ Case = "a permission fails"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["NoSuch"]}]}'; State = @{}; Extra = @() }
        @{ Case = "a permission fails with -WhatIf"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["NoSuch"]}]}'; State = @{}; Extra = @("-WhatIf") }
        @{ Case = "the configuration is invalid"; Json = '{ not json'; State = @{}; Extra = @() }
        @{ Case = "the configuration is invalid with -WhatIf"; Json = '{ not json'; State = @{}; Extra = @("-WhatIf") }
        @{ Case = "the schema can't be read"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["LinkGPO"]}]}'; State = @{ SchemaFails = "true" }; Extra = @() }
        @{ Case = "the report can't be written"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["LinkGPO"]}]}'; State = @{ ExportFails = "true" }; Extra = @() }
        @{ Case = "nowhere is writable"; Json = '{}'; State = @{ UnwritableFolders = @("*") }; Extra = @() }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $Json -State $State -ArgumentList $Extra
        $Run.ExitCode | Should -Be 1
        $Run.Log[-1].Message | Should -Be "Process complete with errors."
    }
    It "is 1 when the configuration file doesn't exist, with -WhatIf" {
        $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", "C:\NoSuchFolder\none.json", "-WhatIf"
        $Run.ExitCode | Should -Be 1
    }
    It "is 1 when another argument also ends in .ps1" {
        $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", "C:\NoSuchFolder\none.ps1"
        $Run.ExitCode | Should -Be 1
    }
    It "is set without ending a session started with -NoExit (<_>)" -ForEach @("-NoExit", "-noe") {
        # The session reads its next command from standard input
        $Run = Invoke-OZOScriptUnderTest -ArgumentList "-Configuration", "C:\NoSuchFolder\none.json" -HostArgumentList $_ -StandardInput "'STILL ' + 'HERE'`r`nexit 7`r`n"
        $Run.StdOut | Should -Match "STILL HERE"
        $Run.ExitCode | Should -Be 7
    }
    It "is set without ending a session that reads its commands from standard input" {
        $State = Join-Path -Path $TestDrive -ChildPath "stdin-state.json"
        Set-Content -LiteralPath $State -Value "{}" -Encoding Ascii
        $Run = Start-OZOTestProcess -StandardInput ("& '" + $script:OZOScriptPath + "' -Configuration 'C:\NoSuchFolder\none.json'`r`n`r`n'STILL ' + 'HERE'`r`n") -LogPath (Join-Path -Path $TestDrive -ChildPath "stdin.log") -StatePath $State -WorkingDirectory $TestDrive
        Get-Content -LiteralPath (Join-Path -Path $TestDrive -ChildPath "stdin.log") -Raw | Should -Match "Could not read configuration file"
        $Run.StdOut | Should -Match "STILL HERE"
    }
    It "is 1, with the error, when an exception stops the script" {
        # The first message the script logs raises an exception, from a method as a .NET exception would be
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ LogStops = @("Information") }
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
        $Run.StdErr | Should -Match "Starting process"
        # Nothing after the exception ran
        $Run.StdErr | Should -Not -Match "ozoMain"
    }
    It "lets a calling script catch an exception that stops the script, or carry on after it" {
        $Wrapper = Join-Path -Path $TestDrive -ChildPath "catcher.ps1"
        $State = Join-Path -Path $TestDrive -ChildPath "catcher-state.json"
        Set-Content -LiteralPath $State -Value '{"LogStops":["Information"]}' -Encoding Ascii
        Set-Content -LiteralPath $Wrapper -Encoding Ascii -Value ("Try { & '" + $script:OZOScriptPath + "'; 'Not caught' } Catch { 'Caught ' + `$_.Exception.GetBaseException().Message }; `$global:LASTEXITCODE = 0; & '" + $script:OZOScriptPath + "'; 'Caller continues after ' + `$LASTEXITCODE")
        $Run = Start-OZOTestProcess -Path $Wrapper -LogPath (Join-Path -Path $TestDrive -ChildPath "catcher.log") -StatePath $State -WorkingDirectory $TestDrive
        $Run.StdOut | Should -Match "Caught Starting process\."
        $Run.StdOut | Should -Not -Match "Not caught"
        $Run.StdOut | Should -Match "Caller continues after 1"
    }
    It "doesn't end the process of another script that runs this one (<_>)" -ForEach @("caller.ps1", "x-ozo-ad-manage-delegations.ps1") {
        $Wrapper = Join-Path -Path $TestDrive -ChildPath $_
        $State = Join-Path -Path $TestDrive -ChildPath "caller-state.json"
        Set-Content -LiteralPath $State -Value "{}" -Encoding Ascii
        Set-Content -LiteralPath $Wrapper -Encoding Ascii -Value ("& '" + $script:OZOScriptPath + "' -Configuration 'C:\NoSuchFolder\none.json'; Write-Output ('Caller continues after ' + `$LASTEXITCODE)")
        $Run = Start-OZOTestProcess -Path $Wrapper -LogPath (Join-Path -Path $TestDrive -ChildPath "caller.log") -StatePath $State -WorkingDirectory $TestDrive
        $Run.StdOut | Should -Match "Caller continues after 1"
        # The caller succeeded, so its own exit code must not become 1
        $Run.ExitCode | Should -Be 0
    }
}

Describe "Exit codes with -File, for the modules in #Requires" {
    It "asks the child process which folders it searches, which on Windows PowerShell 5.1 include Program Files" {
        $Root = New-OZOTestModuleRoot
        $Folders = @(Get-OZOChildModulePath -ModuleRoot $Root)
        $Folders[0] | Should -Be $Root
        If ($PSVersionTable.PSEdition -eq "Desktop") { $Folders | Should -Contain (Join-Path -Path $env:ProgramFiles -ChildPath "WindowsPowerShell\Modules") }
    }
    It "finds a copy of OZO at the minimum version, but not an older one, in a folder that the child searches" {
        $Root = New-OZOTestModuleRoot
        $New = New-OZOTestModuleRoot -Version @{ OZO = "1.10.0" }
        $Old = New-OZOTestModuleRoot -Version @{ OZO = "1.9.1" }
        @(Get-OZOQualifyingModule -Name "OZO" -ModuleRoot $Root, $New -Except $Root) | Where-Object { $_ -like ($New + "\*") } | Should -BeLike "*(1.10.0)"
        @(Get-OZOQualifyingModule -Name "OZO" -ModuleRoot $Root, $Old -Except $Root) | Where-Object { $_ -like ($Old + "\*") } | Should -BeNullOrEmpty
    }
    It "exits with 1, without running, when <Label>" -ForEach @(
        @{ Label = "OZO is 1.9.1, older than 1.10.0"; Without = @(); Version = @{ OZO = "1.9.1" }; Name = "OZO" }
        @{ Label = "OZOStrings is 1.4.0, older than 1.5.0"; Without = @(); Version = @{ OZOStrings = "1.4.0" }; Name = "OZOStrings" }
        @{ Label = "OZOStrings isn't installed"; Without = @("OZOStrings"); Version = @{}; Name = "OZOStrings" }
    ) {
        $Root = New-OZOTestModuleRoot -Without $Without -Version $Version
        # A copy that meets the minimum in any other folder the child searches (Windows PowerShell 5.1 adds Program Files) would answer #Requires instead; an older copy can't
        $Qualifying = @(Get-OZOQualifyingModule -Name $Name -ModuleRoot $Root -Except $Root)
        If ($Qualifying.Count -gt 0) { Set-ItResult -Skipped -Because ("a copy of " + $Name + " that meets the minimum is installed where the child process looks: " + ($Qualifying -join ", ")) }
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions "LinkGPO") -ModuleRoot $Root
        $Run.ExitCode | Should -Be 1
        # No fake was called and nothing was logged, because PowerShell refused to start the script
        $Run.Records.Count | Should -Be 0
        ($Run.StdOut + $Run.StdErr) | Should -Match ("\b" + $Name + "\b")
    }
    It "runs with the real OZO and OZOStrings from their development repositories, and exits with <Code> when <Label>" -ForEach @(
        @{ Label = "every permission is granted"; Json = '{"ADOUDelegations":[{"OUs":["OU=A,DC=contoso,DC=com"],"Identities":["Delegates"],"Permissions":["LinkGPO"]}]}'; State = @{}; Code = 0 }
        @{ Label = "a permission fails"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["NoSuch"]}]}'; State = @{}; Code = 1 }
        @{ Label = "the report can't be written"; Json = '{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["I"],"Permissions":["LinkGPO"]}]}'; State = @{ ExportFails = "true" }; Code = 1 }
        @{ Label = "the configuration is invalid"; Json = '{ not json'; State = @{}; Code = 1 }
    ) {
        $Fakes = New-OZOTestModuleRoot -Without "OZO", "OZOStrings"
        $Real = @("OZO", "OZOStrings" | ForEach-Object { Split-Path -Path (Split-Path -Path (Get-OZODevModulePath -Name $_) -Parent) -Parent })
        $Run = Invoke-OZOScriptUnderTest -Configuration $Json -State $State -ModuleRoot (@($Fakes) + $Real)
        $Run.ExitCode | Should -Be $Code
        # Canary: the fake logger answered, so the script ran against the fakes of the other modules
        @($Run.Log | Where-Object { $_.Message -eq "Starting process." }).Count | Should -Be 1
        If ($Code -eq 0) { @($Run.Sheets).Count | Should -Be 5 }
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
    It "isn't the old default when that is a folder" {
        $Folder = Join-Path -Path $TestDrive -ChildPath "OldFolder"
        $null = New-Item -ItemType Directory -Path (Join-Path -Path $Folder -ChildPath "ad-create-delegations.json") -Force
        Copy-Item -LiteralPath $script:OZOScriptPath -Destination (Join-Path -Path $Folder -ChildPath "ozo-ad-manage-delegations.ps1")
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "s.json") -Value "{}" -Encoding Ascii
        $Run = Start-OZOTestProcess -Path (Join-Path -Path $Folder -ChildPath "ozo-ad-manage-delegations.ps1") -LogPath (Join-Path -Path $Folder -ChildPath "l.log") -StatePath (Join-Path -Path $Folder -ChildPath "s.json") -WorkingDirectory $Folder
        $Run.ExitCode | Should -Be 1
        $Text = Get-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "l.log") -Raw
        $Text | Should -Match "Could not read configuration file .*ozo-ad-manage-delegations\.json"
        $Text | Should -Not -Match "old default"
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
    It "is written to an OutDir whose name has brackets" {
        $OutDir = Join-Path -Path $TestDrive -ChildPath "Out [1]"
        $null = [System.IO.Directory]::CreateDirectory($OutDir)
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation) -ArgumentList "-OutDir", $OutDir
        $Run.ExitCode | Should -Be 0
        $Run.Sheets[0].Data.Path | Should -Be (Join-Path -Path $OutDir -ChildPath "20261209120000-ozo-ad-manage-delegations.xlsx")
    }
    It "falls back to the current location when OutDir isn't in the file system, even if a folder there has its full name" {
        $Folder = Join-Path -Path $TestDrive -ChildPath "Registry"
        $null = New-Item -ItemType Directory -Path (Join-Path -Path $Folder -ChildPath "HKEY_CURRENT_USER\Software") -Force
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "c.json") -Value (New-OZOTestDelegation | ConvertTo-Json -Depth 5) -Encoding Ascii
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "s.json") -Value "{}" -Encoding Ascii
        $Run = Start-OZOTestProcess -Path $script:OZOScriptPath -ArgumentList "-Configuration", (Join-Path -Path $Folder -ChildPath "c.json"), "-OutDir", "HKCU:\Software" -LogPath (Join-Path -Path $Folder -ChildPath "l.log") -StatePath (Join-Path -Path $Folder -ChildPath "s.json") -WorkingDirectory $Folder
        $Run.ExitCode | Should -Be 0
        $Records = @(Get-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "l.log") | ForEach-Object { $_ | ConvertFrom-Json })
        @($Records | Where-Object { $_.Kind -eq "Log" -and $_.Data.Message -eq "Provided output directory is not writable." }).Count | Should -Be 1
        @($Records | Where-Object { $_.Kind -eq "Sheet" })[0].Data.Path | Should -Be (Join-Path -Path $Folder -ChildPath "20261209120000-ozo-ad-manage-delegations.xlsx")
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
    It "makes the script exit 1, with every result logged, when no file is written although there is no error" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ ExportWritesNothing = "true" }
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 5
        @($Run.Log.Message -like "Result: *").Count | Should -Be 5
        @($Run.Log | Where-Object { $_.Level -eq "Error" -and $_.Message -match "Failed to write .*The file does not exist" }).Count | Should -Be 1
        @($Run.Log.Message -like "For additional information*").Count | Should -Be 0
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

Describe "Secrets in the configuration" {
    # One file may feed this script and ozo-ad-manage-directory-objects, whose part holds passwords
    It "shows nothing from a file that is <Case>" -ForEach @(
        @{ Case = "cut short"; Text = '{"ADUsers":[{"Password":"Canary-S3cret"' }
        @{ Case = "missing a comma"; Text = '{"ADUsers":[{"SamAccountName":"a" "Password":"Canary-S3cret"}]}' }
        @{ Case = "not JSON"; Text = 'Canary-S3cret' }
        @{ Case = "followed by text"; Text = '{"ADUsers":[]} Canary-S3cret' }
        @{ Case = "JSON with the same key twice"; Text = '{"Canary-S3cret":1,"canary-s3cret":2,"Canary-S3cret":3' }
        @{ Case = "a JSON string"; Text = '"Canary-S3cret"' }
        @{ Case = "an array of strings"; Text = '["Canary-S3cret"]' }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $Text -ArgumentList "-Verbose"
        $Run.ExitCode | Should -Be 1
        $Errors = @($Run.Log | Where-Object { $_.Level -eq "Error" })
        $Errors.Count | Should -Be 1
        $Errors[0].Message | Should -Match "JSON in .*configuration\.json"
        ($Run.Log.Message -join "`n") | Should -Not -Match "Canary"
        $Run.StdOut | Should -Not -Match "Canary"
        $Run.StdErr | Should -Not -Match "Canary"
    }
    It "gives no command the text of a file that is <Case>, so module logging can't record it" -ForEach @(
        @{ Case = "valid"; Expected = "Add-DSACLLinkGPO"; Text = '{"ADUsers":[{"SamAccountName":"a","Password":"Canary-S3cret"}],"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["Delegates"],"Permissions":["LinkGPO"]}]}' }
        @{ Case = "valid, but not UTF-8"; Expected = "Add-DSACLLinkGPO"; Text = '{"ADUsers":[{"SamAccountName":"a","Password":"Canary-S3cret' + [Char]0xE9 + '"}],"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["Delegates"],"Permissions":["LinkGPO"]}]}' }
        @{ Case = "invalid JSON"; Expected = "New-OZOLogger"; Text = '{"ADUsers":[{"SamAccountName":"a" "Password":"Canary-S3cret"}]}' }
        @{ Case = "invalid JSON and not UTF-8"; Expected = "Get-Content"; Text = '{"ADUsers":[{"SamAccountName":"a" "Password":"Canary-S3cret' + [Char]0xE9 + '"}]}' }
        @{ Case = "a list of objects"; Expected = "Add-DSACLLinkGPO"; Text = '[{"ADUsers":[{"SamAccountName":"a","Password":"Canary-S3cret"}]},{"ADOUDelegations":[{"OUs":["OU=A"],"Identities":["Delegates"],"Permissions":["LinkGPO"]}]}]' }
    ) {
        $Folder = Join-Path -Path $TestDrive -ChildPath ("Trace" + [Guid]::NewGuid().ToString("N"))
        $null = New-Item -ItemType Directory -Path $Folder -Force
        [System.IO.File]::WriteAllBytes((Join-Path -Path $Folder -ChildPath "c.json"), [System.Text.Encoding]::GetEncoding(28591).GetBytes($Text))
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "s.json") -Value "{}" -Encoding Ascii
        $TracePath = Join-Path -Path $Folder -ChildPath "trace.txt"
        # The trace holds every argument that PowerShell binds to a command, which is what module logging records
        Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath "w.ps1") -Encoding Ascii -Value ("Trace-Command -Name ParameterBinding -FilePath '" + $TracePath + "' -Expression { & '" + $script:OZOScriptPath + "' -Configuration '" + (Join-Path -Path $Folder -ChildPath "c.json") + "' }")
        $null = Start-OZOTestProcess -Path (Join-Path -Path $Folder -ChildPath "w.ps1") -LogPath (Join-Path -Path $Folder -ChildPath "l.log") -StatePath (Join-Path -Path $Folder -ChildPath "s.json") -WorkingDirectory $Folder
        $Trace = Get-Content -LiteralPath $TracePath -Raw
        $Trace | Should -Match ("\[" + $Expected + "\]")
        $Trace | Should -Not -Match "Canary"
    }
}

Describe "Audit trail" {
    It "logs every result, and then the error, when the report can't be written" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ ExportFails = "true"; FailTargets = @("RG1") }
        $Run.ExitCode | Should -Be 1
        $Messages = @($Run.Log.Message)
        $Results = @($Messages | Where-Object { $_ -like "Result: *" })
        $Results.Count | Should -Be 5
        $Results[0] | Should -Be "Result: OU delegation: FullControlUsers for Delegates on OU=A,DC=contoso,DC=com: Granted"
        $Results[4] | Should -Match "^Result: DFSR permission: Permission for Delegates to RG1: Failed: .*Access is denied"
        # The error comes after the last result
        $LastResult = [Array]::LastIndexOf([String[]]$Messages, $Results[4])
        $ErrorIndex = 0..($Messages.Count - 1) | Where-Object { $Messages[$_] -match "The file is locked" }
        @($ErrorIndex).Count | Should -Be 1
        $ErrorIndex | Should -BeGreaterThan $LastResult
    }
    It "doesn't log each result when the report is written, or with -WhatIf" {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList $Extra
            $Run.Log.Count | Should -BeGreaterThan 3
            @($Run.Log.Message -like "Result: *").Count | Should -Be 0
        }
    }
    It "still logs every result, writes them with -PassThru and exits 1 when logging an error or a warning stops the caller" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ ExportFails = "true"; FailTargets = @("RG1"); LogStops = @("Error", "Warning") } -PassThru
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 5
        @($Run.Log.Message -like "Result: *").Count | Should -Be 5
        @($Run.Log | Where-Object { $_.Level -eq "Error" }).Count | Should -Be 1
        $Run.Results.Outcome | Should -Be @("Granted", "Granted", "Granted", "Granted", "Failed")
        $Run.Log[-1].Message | Should -Be "Process complete with errors."
    }
    It "still grants, reports and exits 1 under -File when logging a warning stops the caller" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ FailTargets = @("RG1"); LogStops = @("Error", "Warning") }
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 5
        $Run.Sheets.Count | Should -Be 5
        # The message reaches the console another way
        $Run.StdOut | Should -Match "1 of 5 permissions failed"
    }
}

Describe "Log of each grant" {
    It "logs every grant, right after it, in the event log only" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType
        $Logged = @($Run.Log | Where-Object { $_.Message -like "Granted *" })
        $Logged.Message | Should -Be @("Granted OU delegation: FullControlUsers for Delegates on OU=A,DC=contoso,DC=com", "Granted GPO permission: GpoEdit for Delegates on Test GPO", "Granted DFSN root permission: Permission for Delegates on \\contoso.com\Root", "Granted DFSN folder permission: Permission for Delegates on \\contoso.com\Root\Folder", "Granted DFSR permission: Permission for Delegates to RG1")
        @($Logged.Level | Sort-Object -Unique) | Should -Be @("Information")
        @($Logged.Console | Sort-Object -Unique) | Should -Be @("off")
        # Each message follows its own change, and comes before the next one
        $Order = @($Run.Records | Where-Object { $_.Kind -eq "Change" -or ($_.Kind -eq "Log" -and $_.Data.Message -like "Granted *") } | ForEach-Object { $_.Kind })
        $Order | Should -Be @("Change", "Log", "Change", "Log", "Change", "Log", "Change", "Log", "Change", "Log")
        # Every other message still reaches the console
        $Others = @($Run.Log | Where-Object { $_.Message -notlike "Granted *" })
        $Others.Count | Should -BeGreaterThan 3
        @($Others.Console | Sort-Object -Unique) | Should -Be @("on")
    }
    It "logs no grant with -WhatIf, when it's declined, or when it fails" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-WhatIf"
        $Run.Log.Count | Should -BeGreaterThan 3
        @($Run.Log.Message -like "Granted *").Count | Should -Be 0
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -ArgumentList "-Confirm" -StandardInput "N`r`nY`r`nN`r`nN`r`nN`r`nY`r`n"
        @($Run.Log.Message -like "Granted *") | Should -Be @("Granted GPO permission: GpoEdit for Delegates on Test GPO")
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ FailTargets = @("Test GPO") }
        @($Run.Log.Message -like "Granted *").Count | Should -Be 4
        @($Run.Log.Message -like "Granted GPO*").Count | Should -Be 0
    }
    It "still grants, reports and exits 0 when logging a grant fails, and shows the message" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ LogStops = @("Granted") } -PassThru
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 5
        $Run.Sheets.Count | Should -Be 5
        $Run.Results.Outcome | Should -Be @("Granted", "Granted", "Granted", "Granted", "Granted")
        ForEach ($Result in $Run.Results) { $Result.Messages.Count | Should -Be 0 }
        ($Run.StdOut -replace '\s+', ' ') | Should -Match "Granted GPO permission: GpoEdit for Delegates on Test GPO"
        # The console is on again for the last message
        $Run.Log[-1].Console | Should -Be "on"
    }
}

Describe "Permissions that a group already has on a GPO" {
    BeforeAll {
        # The SID of every fake identity that isn't special
        $script:Sid = "S-1-5-21-1-2-3-1105"
    }
    It "says that <Held> was kept when <Permission> is granted" -ForEach @(
        @{ Permission = "GpoRead"; Held = "GpoApply"; Levels = @("GpoApply") }
        @{ Permission = "GpoRead"; Held = "GpoEdit"; Levels = @("GpoEdit") }
        @{ Permission = "GpoRead"; Held = "GpoEditDeleteModifySecurity"; Levels = @("GpoApply", "GpoEditDeleteModifySecurity") }
        @{ Permission = "GpoRead"; Held = "GpoApply"; Levels = @("GpoCustom", "GpoApply") }
        @{ Permission = "gpoedit"; Held = "GpoEditDeleteModifySecurity"; Levels = @("GpoEditDeleteModifySecurity") }
    ) {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @($Permission) }) } -State @{ GpoLevels = @($Levels | ForEach-Object { $script:Sid + "|" + $_ }) } -ArgumentList $Extra -PassThru
            $Run.ExitCode | Should -Be 0
            $Run.Results[0].Outcome | Should -Be $(If ($Extra.Count -eq 0) { "Granted" } Else { "WhatIf" })
            $Run.Changes.Count | Should -Be (1 - $Extra.Count)
            $Run.Results[0].Messages.Count | Should -Be (1 + $Extra.Count)
            $Run.Results[0].Messages[0] | Should -BeExactly ("The group already has the higher permission " + $Held + " on this GPO, which is kept")
            # The log of the grant says so too
            @($Run.Log.Message -like ("Granted GPO permission: *: The group already has the higher permission " + $Held + "*")).Count | Should -Be (1 - $Extra.Count)
        }
    }
    It "says nothing when <Permission> is granted to a group that has <Levels>" -ForEach @(
        @{ Permission = "GpoRead"; Levels = @() }
        @{ Permission = "GpoRead"; Levels = @("GpoRead") }
        @{ Permission = "GpoApply"; Levels = @("GpoEditDeleteModifySecurity") }
        @{ Permission = "GpoApply"; Levels = @("GpoCustom") }
        @{ Permission = "GpoEdit"; Levels = @("GpoEdit") }
        @{ Permission = "GpoEdit"; Levels = @("GpoApply") }
        @{ Permission = "GpoEditDeleteModifySecurity"; Levels = @("GpoCustom") }
        @{ Permission = "GpoRead"; Levels = @("GpoEdit|denied") }
    ) {
        # Another group's permissions are there too
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @($Permission) }) } -State @{ GpoLevels = @("S-1-5-21-1-2-3-999|GpoEditDeleteModifySecurity", "S-1-5-21-1-2-3-998|GpoCustom") + @($Levels | ForEach-Object { $script:Sid + "|" + $_ }) } -PassThru
        $Run.Results[0].Outcome | Should -Be "Granted"
        $Run.Results[0].Messages.Count | Should -Be 0
    }
    It "fails <_> for a group that has a custom permission, because Set-GPPermission keeps that and grants nothing" -ForEach @("GpoRead", "GpoEdit") {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @($_, "GpoApply") }) } -State @{ GpoLevels = @($script:Sid + "|GpoCustom") } -ArgumentList $Extra -PassThru
            $Run.ExitCode | Should -Be 1
            $Run.Results[0].Validates | Should -BeFalse
            $Run.Results[0].Success | Should -BeFalse
            $Run.Results[0].Outcome | Should -Be "Failed"
            $Run.Results[0].Messages[0] | Should -BeLike ("The group already has a custom permission on this GPO, so " + $_ + " can't be granted*")
            @($Run.Changes | ForEach-Object { $_.Data.PermissionLevel }) | Should -Not -Contain $_
            @($Run.Lookups | Where-Object { $_.Name -eq "Get-GPPermission" } | ForEach-Object { $_.Data.Name }) | Should -Be @("Test GPO")
            # The other permission is still granted
            $Run.Results[1].Outcome | Should -Be $(If ($Extra.Count -eq 0) { "Granted" } Else { "WhatIf" })
            $Run.Changes.Count | Should -Be (1 - $Extra.Count)
        }
    }
    It "fails GpoEdit for a group that has GpoApply beside a custom permission" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @("GpoEdit") }) } -State @{ GpoLevels = @(($script:Sid + "|GpoCustom"), ($script:Sid + "|GpoApply")) } -PassThru
        $Run.Results[0].Outcome | Should -Be "Failed"
        $Run.Changes.Count | Should -Be 0
    }
    It "grants the permission, with a message, when the GPO's permissions can't be read" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Delegates"); Permissions = @("GpoRead") }) } -State @{ GpoLevelsFail = "true" } -PassThru
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 1
        $Run.Results[0].Outcome | Should -Be "Granted"
        $Run.Results[0].Messages | Should -Be "Could not read the GPO's permissions. Error message is: The permissions can't be read."
    }
}

Describe "Text that Excel would run" {
    It "isn't written to the report as a formula or a hyperlink, and -PassThru returns it unchanged" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions '=HYPERLINK(1)', "LinkGPO") -PassThru
        $Rows = @(Get-OZOTestRows -Run $Run)
        # [1.0.1] The cell shows the text itself, with no apostrophe in front, because ConvertTo-OZOExcelLiteral passes it to Export-Excel as a StringBuilder; the fake would record a bare string starting with = as a formula object
        $Rows[0].Description | Should -BeOfType [String]
        $Rows[0].Description | Should -BeExactly "=HYPERLINK(1) for Delegates on OU=A,DC=contoso,DC=com"
        $Rows[1].Description | Should -BeExactly "LinkGPO for Delegates on OU=A,DC=contoso,DC=com"
        $Run.Sheets[0].Data.Literals | Should -Contain "=HYPERLINK(1) for Delegates on OU=A,DC=contoso,DC=com"
        $Run.Sheets[0].Data.Literals | Should -Not -Contain "LinkGPO for Delegates on OU=A,DC=contoso,DC=com"
        $Run.Results[0].Description | Should -BeExactly "=HYPERLINK(1) for Delegates on OU=A,DC=contoso,DC=com"
        $Run.Results[0].Permission | Should -BeExactly "=HYPERLINK(1)"
        $Run.Sheets.Count | Should -Be 5
        $Run.Sheets.Data.NoHyperLinkConversion | Should -Be @("*", "*", "*", "*", "*")
    }
    It "isn't at the start of the Messages column either" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("=R*"); Identities = @("Delegates") }) } -State @{ ReplicationGroups = @("=RG") }
        (Get-OZOTestRows -Run $Run).Messages | Should -BeExactly "WARNING: =R* matches 1 replication group: =RG"
    }
    It "[1.0.1] is written as plain text when it starts with <Label>, which version 1.0.0 didn't guard" -ForEach @(
        @{ Label = "a plus sign"; Text = "+1+1" }
        @{ Label = "a minus sign"; Text = "-5" }
        @{ Label = "an at sign"; Text = "@SUM(A1)" }
        @{ Label = "a tab"; Text = "`t5" }
        @{ Label = "a carriage return"; Text = "`r5" }
    ) {
        $Description = $Text + " for Delegates on OU=A,DC=contoso,DC=com"
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -Permissions $Text) -PassThru
        $Rows = @(Get-OZOTestRows -Run $Run)
        $Rows.Count | Should -Be 1
        $Rows[0].Description | Should -BeOfType [String]
        $Rows[0].Description | Should -BeExactly $Description
        @($Run.Sheets | ForEach-Object { $_.Data.Literals }) | Should -Contain $Description
        $Run.Results[0].Description | Should -BeExactly $Description
    }
}

Describe "Warnings" {
    BeforeAll {
        # Runs a configuration with and without -WhatIf, and checks that the warnings are in the messages and the log and change nothing else
        Function Test-OZOWarning {
            Param ([Hashtable]$Configuration, [String[]]$WellKnown = @(), [String]$Expected)
            ForEach ($Extra in @(@(), @("-WhatIf"))) {
                $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration -State @{ WellKnown = $WellKnown } -ArgumentList $Extra -PassThru
                $Run.ExitCode | Should -Be 0
                $Run.Results.Count | Should -Be 1
                $Run.Results[0].Outcome | Should -Be $(If ($Extra.Count -eq 0) { "Granted" } Else { "WhatIf" })
                $Run.Changes.Count | Should -Be (1 - $Extra.Count)
                $Text = @($Run.Results[0].Messages | Where-Object { $_ -like "WARNING: *" })
                $Logged = @($Run.Log | Where-Object { $_.Level -eq "Warning" -and $_.Message -like ("*" + $Run.Results[0].Type + "*" + $Run.Results[0].Description + "*") })
                If ([String]::IsNullOrEmpty($Expected)) {
                    $Text.Count | Should -Be 0
                    $Logged.Count | Should -Be 0
                } Else {
                    $Text.Count | Should -Be 1
                    $Text[0] | Should -Match $Expected
                    $Logged.Count | Should -Be 1
                    $Logged[0].Message | Should -Match $Expected
                }
            }
        }
    }
    It "warns about <OU>" -ForEach @(
        @{ OU = "DC=contoso,DC=com"; Expected = "root of the domain" }
        @{ OU = "dc=CONTOSO,dc=com"; Expected = "root of the domain" }
        @{ OU = "OU=Domain Controllers,DC=contoso,DC=com"; Expected = "Domain Controllers OU" }
        @{ OU = "OU=Read-only,ou=domain controllers,DC=contoso,DC=com"; Expected = "Domain Controllers OU" }
    ) {
        Test-OZOWarning -Configuration (New-OZOTestDelegation -OUs $OU) -Expected $Expected
    }
    It "doesn't warn about <_>" -ForEach @("OU=A,DC=contoso,DC=com", "OU=Not Domain Controllers,DC=contoso,DC=com") {
        Test-OZOWarning -Configuration (New-OZOTestDelegation -OUs $_) -Expected ""
    }
    It "recognises the target by the name that AD returns" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "DC=contoso, DC=com") -State @{ CanonicalNames = @("DC=contoso, DC=com|DC=contoso,DC=com") }
        (Get-OZOTestRows -Run $Run).Messages | Should -Match "root of the domain"
    }
    It "warns about <Permission> on a default domain policy, recognised by its GUID (<GPO>): <Warns>" -ForEach @(
        @{ GPO = "Renamed Policy"; Permission = "GpoEdit"; Warns = $true }
        @{ GPO = "Renamed Policy"; Permission = "GpoEditDeleteModifySecurity"; Warns = $true }
        @{ GPO = "Renamed DC Policy"; Permission = "gpoedit"; Warns = $true }
        @{ GPO = "Renamed Policy"; Permission = "GpoRead"; Warns = $false }
        @{ GPO = "Renamed DC Policy"; Permission = "GpoApply"; Warns = $false }
        @{ GPO = "Default Domain Policy"; Permission = "GpoEdit"; Warns = $false }
    ) {
        Test-OZOWarning -Configuration @{ ADGPOPermissions = @(@{ GPONames = @($GPO); GroupNames = @("Delegates"); Permissions = @($Permission) }) } -Expected $(If ($Warns) { "default domain polic" } Else { "" })
    }
    It "warns about an OU delegation to <_>" -ForEach @("Domain Users", "Renamed Users", "Domain Guests", "Domain Computers", "Users") {
        Test-OZOWarning -Configuration (New-OZOTestDelegation -Identities $_) -Expected "very broad"
    }
    It "warns about a DFS permission for <Name>" -ForEach @(@{ Name = "Everyone"; WellKnown = @("Everyone") }, @{ Name = "Jeder"; WellKnown = @("Jeder") }, @{ Name = "Authenticated Users"; WellKnown = @("Authenticated Users") }, @{ Name = "Domain Users"; WellKnown = @() }) {
        Test-OZOWarning -Configuration @{ ADDFSNRootPermissions = @(@{ DFSNRoots = @("\\contoso.com\Root"); Identities = @($Name) }) } -WellKnown $WellKnown -Expected "very broad"
        # Letting everyone see a folder is normal
        Test-OZOWarning -Configuration @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @("\\contoso.com\Root\F"); Identities = @($Name) }) } -WellKnown $WellKnown -Expected ""
        Test-OZOWarning -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("RG1"); Identities = @($Name) }) } -WellKnown $WellKnown -Expected "very broad"
    }
    It "warns about <_>" -ForEach @("S-1-1-0", "S-1-5-2", "S-1-5-4", "S-1-5-7", "S-1-5-11", "S-1-5-15", "S-1-5-32-545", "S-1-5-32-546", "S-1-5-32-554") {
        Test-OZOWarning -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("RG1"); Identities = @("Sid " + $_) }) } -WellKnown ("Sid " + $_) -Expected "very broad"
    }
    It "warns about <Permission> on a GPO for <Name>: <Warns>" -ForEach @(
        @{ Name = "Authenticated Users"; Permission = "GpoRead"; Warns = $false }
        @{ Name = "Authenticated Users"; Permission = "gpoapply"; Warns = $false }
        @{ Name = "Authenticated Users"; Permission = "GpoEdit"; Warns = $true }
        @{ Name = "Everyone"; Permission = "GpoRead"; Warns = $false }
        @{ Name = "Everyone"; Permission = "GpoEdit"; Warns = $true }
        @{ Name = "Domain Computers"; Permission = "GpoRead"; Warns = $false; InAD = $true }
        @{ Name = "Domain Users"; Permission = "GpoApply"; Warns = $false; InAD = $true }
        @{ Name = "Domain Users"; Permission = "GpoEditDeleteModifySecurity"; Warns = $true; InAD = $true }
    ) {
        Test-OZOWarning -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @($Name); Permissions = @($Permission) }) } -WellKnown $(If ($InAD) { @() } Else { $Name }) -Expected $(If ($Warns) { "very broad" } Else { "" })
    }
    It "warns that '<Name>' is a local account: <Warns>" -ForEach @(
        @{ Name = "Local One"; Warns = $true }
        @{ Name = "Near One"; Warns = $false }
        @{ Name = "Odd One"; Warns = $false }
        @{ Name = "CONTOSO\Delegates"; Warns = $false }
    ) {
        $Expected = If ($Warns) { "local account on this computer \(" + [Regex]::Escape($env:COMPUTERNAME + "\Local One") + "\)" } Else { "" }
        Test-OZOWarning -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @($Name); Permissions = @("GpoRead") }) } -WellKnown $Name -Expected $Expected
        Test-OZOWarning -Configuration @{ ADDFSNRootPermissions = @(@{ DFSNRoots = @("\\contoso.com\Root"); Identities = @($Name) }) } -WellKnown $Name -Expected $Expected
        Test-OZOWarning -Configuration @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @("\\contoso.com\Root\F"); Identities = @($Name) }) } -WellKnown $Name -Expected $Expected
        Test-OZOWarning -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("RG1"); Identities = @($Name) }) } -WellKnown $Name -Expected $Expected
    }
    It "doesn't warn that an account in AD is local, even if its name is a local account's too" {
        Test-OZOWarning -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Local One"); Permissions = @("GpoRead") }) } -Expected ""
    }
    It "gives both warnings when both apply, and none when the permission isn't valid" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "DC=contoso,DC=com" -Identities "Domain Users" -Permissions "LinkGPO", "NoSuch") -PassThru
        @($Run.Results[0].Messages -like "WARNING: *").Count | Should -Be 2
        @($Run.Results[1].Messages -like "WARNING: *").Count | Should -Be 0
    }
    It "logs the warning before the permission is granted, and grants it even when logging a warning stops the caller" {
        # Every type, so the script logs no warning about a type with nothing to do
        $Configuration = $script:EveryType.Clone()
        $Configuration.ADOUDelegations = (New-OZOTestDelegation -OUs "DC=contoso,DC=com").ADOUDelegations
        $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration -State @{ LogStops = @("Warning") }
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 5
        $Run.Sheets.Count | Should -Be 5
        $Order = @($Run.Records | ForEach-Object { If ($_.Kind -eq "Change") { $_.Name } ElseIf ($_.Kind -eq "Log" -and $_.Data.Message -match "root of the domain") { "Warned" } })
        $Order[0..1] | Should -Be @("Warned", "Add-DSACLFullControl")
    }
    It "carries on, with a warning, when the domain's details can't be read" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:EveryType -State @{ DomainFails = "true" }
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 5
        $Run.Changes[1].Data.TargetName | Should -Be "Delegates"
        @($Run.Log | Where-Object { $_.Level -eq "Warning" -and $_.Message -match "The domain can't be read" }).Count | Should -Be 1
    }
}

Describe "What is checked is what is granted" {
    It "gives DSACL the distinguished name that AD returns, not the one in the configuration" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "ou=a, dc=contoso, dc=com") -State @{ CanonicalNames = @("ou=a, dc=contoso, dc=com|OU=A,DC=contoso,DC=com") }
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Data.TargetDN | Should -BeExactly "OU=A,DC=contoso,DC=com"
        (Get-OZOTestRows -Run $Run).Description | Should -BeExactly "FullControlUsers for Delegates on ou=a, dc=contoso, dc=com"
    }
    It "looks each OU up once" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation)
        @($Run.Lookups | Where-Object { $_.Name -eq "Get-ADObject -Identity" }).Count | Should -Be 1
    }
    It "escapes a slash in the target and in the identity, which would otherwise end the server name in DSACL's LDAP path" {
        $Run = Invoke-OZOScriptUnderTest -Configuration (New-OZOTestDelegation -OUs "OU=A/B,DC=contoso,DC=com" -Identities "Help/Desk")
        $Run.Changes.Count | Should -Be 1
        $Run.Changes[0].Data.TargetDN | Should -BeExactly 'OU=A\/B,DC=contoso,DC=com'
        $Run.Changes[0].Data.DelegateDN | Should -BeExactly 'CN=Help\/Desk,OU=Fake,DC=contoso,DC=com'
    }
    It "names a built-in group, which belongs to no domain, as the configuration does" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADGPOPermissions = @(@{ GPONames = @("Test GPO"); GroupNames = @("Administrators"); Permissions = @("GpoEdit") }) }
        $Run.Changes[0].Data.TargetName | Should -BeExactly "Administrators"
    }
}

Describe "DFSN folders" {
    BeforeAll {
        $script:FolderPath = "\\contoso.com\Root\Folder"
        $script:FolderConfiguration = @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @($script:FolderPath); Identities = @("Delegates") }) }
    }
    It "rejects the wildcard in '<_>', which Get-DfsnFolder accepts and Grant-DfsnAccess doesn't" -ForEach @("\\contoso.com\Root\F*", "\\contoso.com\Root\Folde?", "\\contoso.com\*\Folder") {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @($_); Identities = @("Delegates") }) } -ArgumentList $Extra -PassThru
            $Run.ExitCode | Should -Be 1
            $Run.Changes.Count | Should -Be 0
            $Run.Results[0].Outcome | Should -Be "Failed"
            ($Run.Results[0].Messages -join "; ") | Should -Match "DFSNFolder cannot contain wildcards"
        }
    }
    It "warns, before granting, that the first permission on a folder replaces the ones it inherits" {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration $script:FolderConfiguration -State @{ InheritingFolders = @($script:FolderPath) } -ArgumentList $Extra -PassThru
            $Run.ExitCode | Should -Be 0
            $Run.Results[0].Outcome | Should -Be $(If ($Extra.Count -eq 0) { "Granted" } Else { "WhatIf" })
            @($Run.Results[0].Messages -like "WARNING: *replaces the ones it inherits*access-based enumeration*").Count | Should -Be 1
            @($Run.Log | Where-Object { $_.Level -eq "Warning" -and $_.Message -like "DFSN folder permission*replaces the ones it inherits*" }).Count | Should -Be 1
            $Order = @($Run.Records | ForEach-Object { If ($_.Kind -eq "Change") { $_.Name } ElseIf ($_.Kind -eq "Log" -and $_.Data.Message -match "replaces the ones it inherits") { "Warned" } })
            $Order[0] | Should -Be "Warned"
            $Order.Count | Should -Be (2 - $Extra.Count)
        }
    }
    It "doesn't warn when the folder already has permissions of its own" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:FolderConfiguration -PassThru
        $Run.Results[0].Outcome | Should -Be "Granted"
        $Run.Results[0].Messages.Count | Should -Be 0
    }
    It "gives both that warning and a local account's" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @($script:FolderPath); Identities = @("Local One") }) } -State @{ InheritingFolders = @($script:FolderPath); WellKnown = @("Local One") } -PassThru
        @($Run.Results[0].Messages -like "WARNING: *").Count | Should -Be 2
    }
    It "grants the permission, with a message, when the folder's permissions can't be read" {
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:FolderConfiguration -State @{ AccessFails = "true"; InheritingFolders = @($script:FolderPath) } -PassThru
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be 1
        $Run.Results[0].Outcome | Should -Be "Granted"
        $Run.Results[0].Messages.Count | Should -Be 1
        $Run.Results[0].Messages[0] | Should -Match "The access list can't be read\.$"
        @($Run.Log.Message -like "*replaces*").Count | Should -Be 0
    }
    It "trims the line break at the end of an error, for a <Type> that <Case>" -ForEach @(
        @{ Type = "root"; Case = "doesn't exist"; Key = "MissingTargets"; Target = "\\contoso.com\Root"; Configuration = @{ ADDFSNRootPermissions = @(@{ DFSNRoots = @("\\contoso.com\Root"); Identities = @("Delegates") }) } }
        @{ Type = "folder"; Case = "doesn't exist"; Key = "MissingTargets"; Target = "\\contoso.com\Root\F"; Configuration = @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @("\\contoso.com\Root\F"); Identities = @("Delegates") }) } }
        @{ Type = "folder"; Case = "can't be changed"; Key = "FailTargets"; Target = "\\contoso.com\Root\F"; Configuration = @{ ADDFSNFolderPermissions = @(@{ DFSNFolders = @("\\contoso.com\Root\F"); Identities = @("Delegates") }) } }
    ) {
        $Run = Invoke-OZOScriptUnderTest -Configuration $Configuration -State @{ $Key = @($Target); NewlineErrors = "true" } -PassThru
        $Run.ExitCode | Should -Be 1
        $Run.Results[0].Messages[0] | Should -BeLike ("*" + $Target)
        ($Run.Results[0].Messages[0] -match '\s$') | Should -BeFalse
    }
}

Describe "DFSR wildcards" {
    It "lists the replication groups that '<Name>' matches: <Expected>" -ForEach @(
        @{ Name = "*"; Expected = "3 replication groups: RG1, RG2, Other" }
        @{ Name = "RG*"; Expected = "2 replication groups: RG1, RG2" }
        @{ Name = "Oth*"; Expected = "1 replication group: Other" }
        @{ Name = "RG1"; Expected = "" }
        @{ Name = "rg1"; Expected = "" }
    ) {
        ForEach ($Extra in @(@(), @("-WhatIf"))) {
            $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @($Name); Identities = @("Delegates") }) } -State @{ ReplicationGroups = @("RG1", "RG2", "Other") } -ArgumentList $Extra -PassThru
            $Run.ExitCode | Should -Be 0
            $Found = @($Run.Results[0].Messages -like "*replication group*")
            If ($Expected -eq "") { $Found.Count | Should -Be 0 } Else { $Found.Count | Should -Be 1; $Found[0] | Should -Match ([Regex]::Escape($Expected) + "$") }
            If ($Extra.Count -eq 0) { $Run.Changes[0].Data.GroupName | Should -Be $Name }
            # The log has the list too, as a warning
            $Logged = @($Run.Log | Where-Object { $_.Message -like "*replication group*" })
            If ($Expected -eq "") { $Logged.Count | Should -Be 0 } Else { $Logged.Count | Should -Be 1; $Logged[0].Level | Should -Be "Warning"; $Logged[0].Message | Should -Match ([Regex]::Escape($Expected) + "$") }
        }
    }
    It "logs the list before the permission is granted" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("RG*"); Identities = @("Delegates") }) } -State @{ ReplicationGroups = @("RG1", "RG2") }
        $Order = @($Run.Records | ForEach-Object { If ($_.Kind -eq "Change") { $_.Name } ElseIf ($_.Kind -eq "Log" -and $_.Data.Message -match "2 replication groups") { "Listed" } })
        $Order | Should -Be @("Listed", "Grant-DfsrDelegation")
    }
    It "rejects a wildcard that matches nothing" {
        $Run = Invoke-OZOScriptUnderTest -Configuration @{ ADDFSRPermissions = @(@{ DFSRGroups = @("X*"); Identities = @("Delegates") }) } -State @{ ReplicationGroups = @("RG1") }
        $Run.ExitCode | Should -Be 1
        $Run.Changes.Count | Should -Be 0
    }
}

Describe "Example configuration" {
    BeforeAll {
        $script:ExampleText = Get-Content -LiteralPath (Join-Path -Path $PSScriptRoot -ChildPath "..\..\ozo-ad-manage-delegations-EXAMPLE.json") -Raw
        $script:Example = $script:ExampleText | ConvertFrom-Json
        # A copy of the example of OZO-AD-Manage-Directory-Objects, which makes the objects that this example names
        $script:ObjectsPath = (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\ozo-ad-manage-directory-objects-EXAMPLE.json")
        $script:Objects = Get-Content -LiteralPath $script:ObjectsPath -Raw | ConvertFrom-Json
        # Returns every way that the holder of one permission in a configuration could take another: a group that holds rights, or an account in one, that is in an OU where somebody else's permission reaches it
        Function Get-Leak {
            Param ($Delegations, $Objects)
            # Get the identities that hold rights; the members of the local administrators groups hold rights on computers
            $Holders = @($Delegations.ADOUDelegations.Identities) + @($Delegations.ADGPOPermissions.GroupNames) + @($Delegations.ADDFSNRootPermissions.Identities) + @($Delegations.ADDFSNFolderPermissions.Identities) + @($Delegations.ADDFSRPermissions.Identities)
            $Holders += @($Objects.ADGroups.Name | Where-Object { $_ -like "* Local Administrators" })
            # Add the groups that are members of those, at any level
            Do {
                $Added = @($Objects.ADGroups | Where-Object { $Holders -notcontains $_.Name -and @($_.Groups | Where-Object { $Holders -contains $_ }).Count -gt 0 } | ForEach-Object { $_.Name })
                $Holders += $Added
            } While ($Added.Count -gt 0)
            # Get the OUs that permissions reach; whoever can edit a GPO controls what is in the OUs that it's linked to
            $Reached = @($Delegations.ADOUDelegations.OUs)
            ForEach ($Entry in @($Delegations.ADGPOPermissions | Where-Object { @($_.Permissions -like "GpoEdit*").Count -gt 0 })) {
                $Reached += @($Objects.ADGroupPolicyObjects | Where-Object { $Entry.GPONames -contains $_.Name } | ForEach-Object { $_.Links })
            }
            # Get the places where nothing may reach
            $Places = @($Objects.ADGroups | Where-Object { $Holders -contains $_.Name } | ForEach-Object { [PSCustomObject]@{ Name = $_.Name; Path = $_.Path } })
            $Places += @($Objects.ADUsers | Where-Object { $Holders -contains $_.SamAccountName -or @($_.Groups | Where-Object { $Holders -contains $_ }).Count -gt 0 } | ForEach-Object { [PSCustomObject]@{ Name = $_.SamAccountName; Path = $_.Path } })
            $Places += @(@($Objects.ADDefaultObjectsOUs.Groups, $Objects.ADDefaultObjectsOUs.Users) | ForEach-Object { [PSCustomObject]@{ Name = "the domain's default objects"; Path = $_ } })
            ForEach ($Place in $Places) {
                ForEach ($OU in $Reached) {
                    If (("," + $Place.Path).EndsWith(("," + $OU), [StringComparison]::OrdinalIgnoreCase)) { $Place.Name + " in " + $OU }
                }
            }
        }
    }
    It "lets no delegate group raise its own rights: nothing that holds rights is where another permission reaches" {
        $script:Objects.ADGroups.Count | Should -BeGreaterThan 5
        $script:Objects.ADUsers.Count | Should -BeGreaterThan 3
        @(Get-Leak -Delegations $script:Example -Objects $script:Objects) | Should -BeNullOrEmpty
    }
    It "would fail that test if <Case>" -ForEach @(
        @{ Case = "a delegate group were in a delegated OU"; Expected = "IT People Delegates in OU=IT,OU=Groups,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADGroups | Where-Object { $_.Name -eq "IT People Delegates" }).Path = "ou=it,OU=Groups,DC=contoso,DC=com" } }
        @{ Case = "a delegate group were below a delegated OU"; Expected = "DFS Delegates in OU=IT,OU=Groups,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADGroups | Where-Object { $_.Name -eq "DFS Delegates" }).Path = "OU=X,OU=Y,OU=IT,OU=Groups,DC=contoso,DC=com" } }
        @{ Case = "a local administrators group were in a delegated OU"; Expected = "IT Servers Local Administrators in OU=IT,OU=Groups,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADGroups | Where-Object { $_.Name -eq "IT Servers Local Administrators" }).Path = "OU=IT,OU=Groups,DC=contoso,DC=com" } }
        @{ Case = "an everyday account were in a delegate group"; Expected = "drichards in OU=IT,OU=People,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADUsers | Where-Object { $_.SamAccountName -eq "drichards" }).Groups = @("IT Share Modify", "DFS Delegates") } }
        @{ Case = "a share group were in a delegate group"; Expected = "IT Share Read in OU=IT,OU=Groups,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADGroups | Where-Object { $_.Name -eq "IT Share Read" }).Groups = @("IT People Delegates") } }
        @{ Case = "the Privileged OU were delegated"; Expected = "adm-phardy in OU=Privileged,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $O; $D.ADOUDelegations[0].OUs = @("OU=Privileged,DC=contoso,DC=com") } }
        @{ Case = "the domain were delegated"; Expected = "adm-phardy in DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $O; $D.ADOUDelegations[0].OUs = @("DC=contoso,DC=com") } }
        @{ Case = "the OU of the default groups were delegated"; Expected = "the domain's default objects in OU=Domain Groups,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $O; $D.ADOUDelegations[0].OUs = @("OU=Domain Groups,DC=contoso,DC=com") } }
        @{ Case = "a GPO that delegates edit were linked to the admin accounts"; Expected = "adm-phardy in OU=Accounts,OU=Privileged,DC=contoso,DC=com"; Change = { Param ($D, $O) $null = $D; ($O.ADGroupPolicyObjects | Where-Object { $_.Name -eq "IT People Settings" }).Links += "OU=Accounts,OU=Privileged,DC=contoso,DC=com" } }
    ) {
        $D = $script:Example | ConvertTo-Json -Depth 10 | ConvertFrom-Json
        $O = $script:Objects | ConvertTo-Json -Depth 10 | ConvertFrom-Json
        & $Change $D $O
        @(Get-Leak -Delegations $D -Objects $O) | Should -Contain $Expected
    }
    It "names only groups, OUs and GPOs that the example of OZO-AD-Manage-Directory-Objects makes" {
        $Identities = @($script:Example.ADOUDelegations.Identities) + @($script:Example.ADGPOPermissions.GroupNames) + @($script:Example.ADDFSNRootPermissions.Identities) + @($script:Example.ADDFSNFolderPermissions.Identities) + @($script:Example.ADDFSRPermissions.Identities)
        $Identities.Count | Should -BeGreaterThan 5
        ForEach ($Identity in $Identities) { $script:Objects.ADGroups.Name | Should -Contain $Identity }
        $OUs = @($script:Objects.ADOrganizationalUnits | ForEach-Object { "OU=" + $_.Name + "," + $_.Path })
        @($script:Example.ADOUDelegations.OUs).Count | Should -BeGreaterThan 2
        ForEach ($OU in $script:Example.ADOUDelegations.OUs) { $OUs | Should -Contain $OU }
        @($script:Example.ADGPOPermissions.GPONames).Count | Should -BeGreaterThan 2
        ForEach ($GPO in $script:Example.ADGPOPermissions.GPONames) { $script:Objects.ADGroupPolicyObjects.Name | Should -Contain $GPO }
    }
    It "is tested with the current example of OZO-AD-Manage-Directory-Objects" {
        $Original = Join-Path -Path $PSScriptRoot -ChildPath "..\..\..\OZO-AD-Manage-Directory-Objects\ozo-ad-manage-directory-objects-EXAMPLE.json"
        If ((Test-Path -LiteralPath $Original -PathType Leaf) -eq $false) { Set-ItResult -Skipped -Because "OZO-AD-Manage-Directory-Objects isn't cloned beside this repository"; return }
        # Compare without line endings, which Git may change
        ((Get-Content -LiteralPath $script:ObjectsPath) -join "`n") | Should -BeExactly ((Get-Content -LiteralPath $Original) -join "`n") -Because "Tests\Support holds a copy of it, which must be updated when it changes"
    }
    It "shows every section, with a description of each entry that names its group" {
        ForEach ($Section in @("ADOUDelegations", "ADGPOPermissions", "ADDFSNRootPermissions", "ADDFSNFolderPermissions", "ADDFSRPermissions")) {
            @($script:Example.$Section).Count | Should -BeGreaterThan 0 -Because $Section
            ForEach ($Entry in $script:Example.$Section) {
                $Group = If ($Section -eq "ADGPOPermissions") { $Entry.GroupNames } Else { $Entry.Identities }
                @($Group).Count | Should -Be 1
                $Entry.Description | Should -Match ("\b" + [Regex]::Escape(@($Group)[0]) + "\b")
            }
        }
    }
    It "never grants control of the default domain policies, which would be equivalent to Domain Admin" {
        $script:ExampleText | Should -Not -Match 'Default Domain (Controllers )?Policy'
    }
    It "grants narrow permissions: no full control, and joining computers only in a staging OU" {
        @($script:Example.ADOUDelegations.Permissions -like "FullControl*").Count | Should -Be 0
        $Joins = @($script:Example.ADOUDelegations | Where-Object { $_.Permissions -contains "DomainJoinComputer" })
        $Joins.Count | Should -Be 1
        $Joins[0].OUs | Should -Be "OU=Staging,OU=Workstations,DC=contoso,DC=com"
        # Nothing is delegated on the service accounts
        @($script:Example.ADOUDelegations.OUs -like "*OU=Service Accounts,*").Count | Should -Be 0
    }
    It "names a folder, not a root, in each DFSN folder permission" {
        $Folders = @($script:Example.ADDFSNFolderPermissions | ForEach-Object { $_.DFSNFolders })
        $Folders.Count | Should -BeGreaterThan 0
        # A root is \\domain\root; a folder is below it
        ForEach ($Folder in $Folders) { $Folder | Should -Match '^\\\\[^\\]+\\[^\\]+\\[^\\]+' }
    }
    It "passes validation: every row is granted, with no warning" {
        # Count the rows that the example defines
        $Count = 0
        ForEach ($Entry in $script:Example.ADOUDelegations) { $Count += $Entry.OUs.Count * $Entry.Identities.Count * $Entry.Permissions.Count }
        ForEach ($Entry in $script:Example.ADGPOPermissions) { $Count += $Entry.GPONames.Count * $Entry.GroupNames.Count * $Entry.Permissions.Count }
        ForEach ($Entry in $script:Example.ADDFSNRootPermissions) { $Count += $Entry.DFSNRoots.Count * $Entry.Identities.Count }
        ForEach ($Entry in $script:Example.ADDFSNFolderPermissions) { $Count += $Entry.DFSNFolders.Count * $Entry.Identities.Count }
        ForEach ($Entry in $script:Example.ADDFSRPermissions) { $Count += $Entry.DFSRGroups.Count * $Entry.Identities.Count }
        $Count | Should -BeGreaterThan 10
        $Run = Invoke-OZOScriptUnderTest -Configuration $script:ExampleText
        $Run.ExitCode | Should -Be 0
        $Run.Changes.Count | Should -Be $Count
        @(Get-OZOTestRows -Run $Run | Where-Object { $_.Success -ne $true }).Count | Should -Be 0
        @($Run.Log | Where-Object { $_.Level -eq "Warning" }).Count | Should -Be 0
    }
}
