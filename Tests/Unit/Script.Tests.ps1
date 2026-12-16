BeforeAll {
    # Load the helpers, then parse the script and read its text
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestDoubles.ps1")
    New-OZOTestModules
    $script:Tokens = $null
    $script:ParseErrors = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:OZOScriptPath, [ref]$script:Tokens, [ref]$script:ParseErrors)
    $script:Text = Get-Content -LiteralPath $script:OZOScriptPath -Raw
    $script:Commands = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.CommandAst] }, $true))
}

Describe "Test safety" {
    It "fakes every command that the script calls, except ones that are known to be harmless" {
        $Harmless = @("ForEach-Object", "Format-Table", "Get-Command", "Get-Content", "Get-Location", "Join-Path", "Out-Host", "Out-Null", "Resolve-Path", "Select-Object", "Set-StrictMode", "Test-Path", "Where-Object")
        $Fakes = @($script:OZOFakeModules.Values | ForEach-Object { $_ })
        # Get the commands that are called by name
        $Names = @($script:Commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $null -ne $_ } | Sort-Object -Unique)
        $Names.Count | Should -BeGreaterThan 20
        @($Names | Where-Object { $Harmless -notcontains $_ -and $Fakes -notcontains $_ }) | Should -BeNullOrEmpty
        # Get the calls whose command is a variable; the only one runs a command from the permission catalogue
        $Dynamic = @($script:Commands | Where-Object { $null -eq $_.GetCommandName() })
        $Dynamic.Count | Should -Be 1
        $Dynamic[0].CommandElements[0].Extent.Text | Should -Be '$Command'
        # Get the commands in the permission catalogue
        $Catalogue = @([Regex]::Matches($script:Text, '\bCommand = "([^"]*)"') | ForEach-Object { $_.Groups[1].Value })
        $Catalogue.Count | Should -Be 22
        @($Catalogue | Where-Object { $script:OZOFakeModules.DSACL -notcontains $_ }) | Should -BeNullOrEmpty
    }
    It "calls no .NET method that writes, starts a process or opens a connection" {
        $script:Text | Should -Not -Match 'Invoke-Expression|\biex\b|\[ADSI|DirectoryServices\.DirectoryEntry|WriteAll|Diagnostics\.Process|CommitChanges'
    }
    It "refuses to load the fakes outside the test suite" {
        { Import-Module -Name $script:OZOFakesPath -ErrorAction Stop } | Should -Throw "*only for the unit tests*"
    }
}

Describe "Script file" {
    It "parses without errors" {
        $script:ParseErrors | Should -BeNullOrEmpty
    }
    It "is ASCII, without control characters or trailing whitespace" {
        $Bytes = [System.IO.File]::ReadAllBytes($script:OZOScriptPath)
        @($Bytes | Where-Object { $_ -gt 126 -or ($_ -lt 32 -and $_ -ne 10 -and $_ -ne 13) }).Count | Should -Be 0
        @(Get-Content -LiteralPath $script:OZOScriptPath | Where-Object { $_ -match '[ \t]+$' }).Count | Should -Be 0
    }
    It "requires every module it uses and no others, with the decided minimum versions, and no versions for the RSAT modules" {
        $Modules = @{}
        ForEach ($Module in $script:Ast.ScriptRequirements.RequiredModules) { $Modules[$Module.Name] = $Module.Version }
        @($Modules.Keys | Sort-Object) | Should -Be @($script:OZOFakeModules.Keys | Sort-Object)
        $Expected = @{ DSACL = "1.0.0"; ImportExcel = "7.8.10"; OZO = "1.10.0"; OZOAD = "1.1.1"; OZOFiles = "1.2.0"; OZOLogger = "1.2.1"; OZOStrings = "1.5.0" }
        ForEach ($Name in $Expected.Keys) { [String]$Modules[$Name] | Should -Be $Expected[$Name] -Because $Name }
        ForEach ($Name in @("ActiveDirectory", "DFSN", "DFSR", "GroupPolicy")) { $Modules[$Name] | Should -BeNullOrEmpty -Because $Name }
        # ModuleVersion is a minimum; RequiredVersion and MaximumVersion would refuse newer versions
        @($script:Ast.ScriptRequirements.RequiredModules | Where-Object { $null -ne $_.RequiredVersion -or $null -ne $_.MaximumVersion }).Count | Should -Be 0
        # The help and the README name the same versions
        $Readme = Get-Content -LiteralPath (Join-Path -Path $PSScriptRoot -ChildPath "..\..\README.md") -Raw
        ForEach ($Name in $Expected.Keys) {
            $script:Text | Should -Match ("\b" + $Name + " " + [Regex]::Escape($Expected[$Name]))
            $Readme | Should -Match ("_" + $Name + "_ \(" + [Regex]::Escape($Expected[$Name]) + " or later\)")
        }
        $script:Ast.ScriptRequirements.RequiredPSVersion | Should -Be ([Version]"5.1")
    }
    It "uses the modules' functions instead of its own copies of them" {
        @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.FunctionMemberAst] }, $true) | ForEach-Object { $_.Name }) | Should -Not -Contain "GetCellText"
        $script:Text | Should -Not -Match "GetCommandLineArgs"
        @($script:Commands | Where-Object { $_.GetCommandName() -eq "Test-OZOProcessScript" } | ForEach-Object { $_.Extent.Text }) | Should -Be @('Test-OZOProcessScript -ScriptPath $PSCommandPath')
        @($script:Commands | Where-Object { $_.GetCommandName() -eq "ConvertTo-OZOExcelLiteral" }).Count | Should -Be 2
        # The script still sets the exit code itself, which a module function must not do
        $script:Text | Should -Match '\$Host\.SetShouldExit\(1\)'
    }
    It "lists only the RSAT modules, which aren't in the PowerShell Gallery, in .EXTERNALMODULEDEPENDENCIES" {
        # Install-Script doesn't install the modules named in this field
        $script:Text | Should -Match '(?m)^    \.EXTERNALMODULEDEPENDENCIES ActiveDirectory,DFSN,DFSR,GroupPolicy\r?$'
    }
    It "sets strict mode" {
        $script:Text | Should -Match '(?m)^Set-StrictMode -Version Latest'
    }
    It "calls Grant in one place only, after ShouldProcess" {
        $Calls = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $Node.Member.Extent.Text -eq "Grant" }, $true))
        $Calls.Count | Should -Be 1
        # Find the If statement around the call
        $Parent = $Calls[0].Parent
        While ($null -ne $Parent -and $Parent -isnot [System.Management.Automation.Language.IfStatementAst]) { $Parent = $Parent.Parent }
        $Parent | Should -Not -BeNullOrEmpty
        $Parent.Clauses[0].Item1.Extent.Text | Should -Match '^\$ScriptCmdlet\.ShouldProcess\('
        $Parent.Clauses[0].Item2.Extent.StartOffset | Should -BeLessThan $Calls[0].Extent.StartOffset
        $Parent.Clauses[0].Item2.Extent.EndOffset | Should -BeGreaterThan $Calls[0].Extent.EndOffset
    }
    It "passes -ErrorAction Stop to every call that looks up or changes the domain or writes the report" {
        $Checked = @("Get-ADDomain", "Get-ADObject", "Get-Acl", "Get-GPO", "Get-GPPermission", "Get-DfsnAccess", "Get-DfsnRoot", "Get-DfsnFolder", "Get-DfsReplicationGroup", "Set-GPPermission", "Set-DfsnRoot", "Grant-DfsnAccess", "Grant-DfsrDelegation", "New-OZOADGuidMap", "Export-Excel")
        $Calls = @($script:Commands | Where-Object { $Checked -contains $_.GetCommandName() -or $null -eq $_.GetCommandName() })
        $Calls.Count | Should -Be 16
        ForEach ($Call in $Calls) { $Call.Extent.Text | Should -Match '-ErrorAction Stop' }
    }
}

Describe "Prompts" {
    It "passes -Confirm:`$false to every change, and -Force to Grant-DfsrDelegation, so nothing but the script prompts" {
        ForEach ($Name in @("Set-GPPermission", "Set-DfsnRoot", "Grant-DfsnAccess", "Grant-DfsrDelegation")) {
            $Calls = @($script:Commands | Where-Object { $_.GetCommandName() -eq $Name })
            $Calls.Count | Should -Be 1 -Because $Name
            $Calls[0].Extent.Text | Should -Match '-Confirm:\$false' -Because $Name
            If ($Name -eq "Grant-DfsrDelegation") { $Calls[0].Extent.Text | Should -Match '-Force(\s|$)' }
        }
    }
}

Describe "PSScriptInfo, parameters and help" {
    BeforeAll {
        $script:Help = Get-Help -Name $script:OZOScriptPath -Full
    }
    It "has version 1.0.1, the same GUID as earlier versions, and the copyright line" {
        $script:Text | Should -Match '(?m)^    \.VERSION 1\.0\.1\r?$'
        $script:Text | Should -Match '(?m)^    \.GUID 069ad55f-163a-4900-b35b-2a1100d64e81\r?$'
        $script:Text | Should -Match ('(?m)^    \.COPYRIGHT ' + [Regex]::Escape('Copyright (C) 2025-2026 Andy Lievertz. Released under the GNU General Public License, version 2 only (GPL-2.0-only).') + '\r?$')
        $script:Text | Should -Not -Match 'All rights reserved'
    }
    It "keeps Configuration and OutDir as optional parameters at positions 0 and 1" {
        $Parameters = $script:Ast.ParamBlock.Parameters
        @($Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) | Should -Be @("Configuration", "OutDir", "PassThru")
        $Parameters[0].Extent.Text | Should -Match 'Mandatory=\$false,Position=0'
        $Parameters[1].Extent.Text | Should -Match 'Mandatory=\$false,Position=1'
    }
    It "supports -WhatIf and -Confirm, and doesn't raise ConfirmImpact, so unattended runs never stall at a prompt" {
        $Binding = @($script:Ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq "CmdletBinding" })
        $Binding.Count | Should -Be 1
        $Binding[0].Extent.Text | Should -Match 'SupportsShouldProcess'
        $Binding[0].Extent.Text | Should -Not -Match 'ConfirmImpact'
    }
    It "has help for every parameter, a synopsis, a warning and examples" {
        $script:Help.Synopsis | Should -Match "Grants"
        ($script:Help.Description | Out-String -Width 4096) | Should -Match "WARNING"
        ForEach ($Name in @("Configuration", "OutDir", "PassThru", "WhatIf", "Confirm")) {
            (@($script:Help.parameters.parameter | Where-Object { $_.name -eq $Name })[0].description | Out-String) | Should -Not -BeNullOrEmpty -Because $Name
        }
        @($script:Help.examples.example).Count | Should -BeGreaterOrEqual 3
    }
}

Describe "Test runner" {
    BeforeAll {
        . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestRunner.ps1")
    }
    # Pester leaves <Key> in the ExpandedPath of a data-driven test that BeforeEach skips (Pester 6.2.0, 5.1 and 7), so Invoke-UnitTests.ps1 expands it
    It "names a skipped test as <Expected> when its path is <Path>" -ForEach @(
        @{ Path = "Real Export-Excel.writes <Text> as text"; Data = @{ Text = "=1+1" }; Expected = "Real Export-Excel.writes =1+1 as text" }
        @{ Path = "D.writes <Text> as text"; Data = @{ Text = "`t5" }; Expected = 'D.writes `t5 as text' }
        @{ Path = "D.writes <Text> as text"; Data = @{ Text = "`r`n5" }; Expected = 'D.writes `r`n5 as text' }
        @{ Path = "D.<A> and <B>"; Data = @{ A = "x"; B = 2 }; Expected = "D.x and 2" }
        @{ Path = "D.keeps <Missing>"; Data = @{ Text = "x" }; Expected = "D.keeps <Missing>" }
        @{ Path = "D.single <_>"; Data = "value"; Expected = "D.single value" }
        @{ Path = "D.no data <Text>"; Data = $null; Expected = "D.no data <Text>" }
        @{ Path = "D.bell <Text>"; Data = @{ Text = [String][Char]7 }; Expected = "D.bell [char]0x07" }
    ) {
        Get-OZOTestDisplayName -Test ([PSCustomObject]@{ ExpandedPath = $Path; Data = $Data }) | Should -BeExactly $Expected
    }
}
