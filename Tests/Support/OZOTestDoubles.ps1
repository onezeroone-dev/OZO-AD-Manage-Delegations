<#
    .SYNOPSIS
    Helpers for the ozo-ad-manage-delegations unit tests, which run the script in a child process where every external module is a fake.
    .DESCRIPTION
    Dot-source this script in a BeforeAll block, call New-OZOTestModules once, then run the script with Invoke-OZOScriptUnderTest as often as needed.

    The script grants privilege, so four safeguards keep the tests away from a real domain: this script throws when it's loaded in an elevated session; the child process gets a PSModulePath that starts with the fake modules; New-OZOTestModules throws, before any test runs, unless every faked command resolves to a fake in that child process; and a test in Script.Tests.ps1 fails if the script calls a command that is neither faked nor known to be harmless.

    Set the environment variable OZO_TEST_SCRIPT to the full path of another copy of the script to run the tests against it, for example to show that a test fails on an older version.
#>

# Determine if the session is elevated
If ((New-Object -TypeName Security.Principal.WindowsPrincipal -ArgumentList ([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) -eq $true) {
    # Session is elevated; throw, because the tests never need Administrator rights
    throw "Run the unit tests in a session that isn't elevated. They use fakes and never need Administrator rights."
}

# Set the path of the script under test
$script:OZOScriptPath = (Resolve-Path -LiteralPath (Join-Path -Path $PSScriptRoot -ChildPath "..\..\ozo-ad-manage-delegations.ps1")).ProviderPath
# Determine if another copy of the script is to be tested
If ([String]::IsNullOrEmpty($env:OZO_TEST_SCRIPT) -eq $false) {
    # Another copy is to be tested; use it
    $script:OZOScriptPath = $env:OZO_TEST_SCRIPT
}
# Set the path of the fakes
$script:OZOFakesPath = (Join-Path -Path $PSScriptRoot -ChildPath "OZOFakes.psm1")
# Set the fake modules, and the commands that each one exports
$script:OZOFakeModules = [Ordered]@{
    ActiveDirectory = @("Get-ADDomain", "Get-ADObject", "Get-Acl", "New-Object")
    DFSN            = @("Get-DfsnAccess", "Get-DfsnRoot", "Get-DfsnFolder", "Set-DfsnRoot", "Grant-DfsnAccess")
    DFSR            = @("Get-DfsReplicationGroup", "Grant-DfsrDelegation")
    DSACL           = @("Add-DSACLCreateChild", "Add-DSACLCustom", "Add-DSACLDeleteChild", "Add-DSACLFullControl", "Add-DSACLJoinDomain", "Add-DSACLLinkGPO", "Add-DSACLManageGroupMember", "Add-DSACLResetPassword")
    GroupPolicy     = @("Get-GPO", "Get-GPPermission", "Set-GPPermission")
    ImportExcel     = @("Export-Excel")
    OZO             = @("Get-OZO8601Date", "Test-OZOProcessScript")
    OZOAD           = @("New-OZOADGuidMap", "New-OZOADExtendedRightsMap")
    OZOFiles        = @("Test-OZOPath")
    OZOLogger       = @("New-OZOLogger")
    OZOStrings      = @("ConvertTo-OZOExcelLiteral")
}
# Set the commands that the fake modules take, unchanged, from the development copies of the real modules, because they only compute and reach no system: module name, then the repository folder and the commands
$script:OZODevCommands = [Ordered]@{
    OZO        = @{ Repository = "OZO-PowerShell-Module"; Commands = @("Test-OZOProcessScript") }
    OZOStrings = @{ Repository = "OZOStrings-PowerShell-Module"; Commands = @("ConvertTo-OZOExcelLiteral") }
}

# Get-OZODevModulePath function
Function Get-OZODevModulePath {
    <#
        .SYNOPSIS
        Returns the manifest of a module's development copy, and throws unless it exists and is at least the version that the script's #Requires statement names.
        .DESCRIPTION
        The Get-OZODevModulePath function looks in the folder named by the environment variable OZO_DEV_MODULE_ROOT, or else beside this repository (the Orchestrator layout), so the tests never fall back to a copy installed from the PowerShell Gallery.
        .PARAMETER Name
        Specifies the name of the module, OZO or OZOStrings.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ([Parameter(Mandatory = $true)][String]$Name)
    # Set the folder that holds the development repositories, from OZO_DEV_MODULE_ROOT or else the folder above this repository
    $Root = $env:OZO_DEV_MODULE_ROOT
    If ([String]::IsNullOrEmpty($Root)) { $Root = [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath "..\..\..")) }
    # Set the path of the module's manifest in its repository
    $Manifest = Join-Path -Path $Root -ChildPath ($script:OZODevCommands[$Name].Repository + "\" + $Name + "\" + $Name + ".psd1")
    # Determine if the manifest is missing; throw if it is
    If ((Test-Path -LiteralPath $Manifest -PathType Leaf) -eq $false) { throw ("The development copy of " + $Name + " isn't at " + $Manifest + ". Clone its repository beside this one, on its development branch, or set OZO_DEV_MODULE_ROOT to the folder that holds it.") }
    # Get the minimum version that the script requires and the version of the development copy
    $Minimum = Get-OZORequiredVersion -Name $Name
    $Version = [Version](Import-PowerShellDataFile -LiteralPath $Manifest).ModuleVersion
    # Determine if the development copy is older than the minimum; throw if it is
    If ($null -ne $Minimum -and $Version -lt $Minimum) { throw ("The development copy of " + $Name + " at " + $Manifest + " is version " + $Version + "; the script requires " + $Minimum + ".") }
    # Return
    return $Manifest
}

# Get-OZODevCommandText function
Function Get-OZODevCommandText {
    <#
        .SYNOPSIS
        Returns the definitions of a module's commands, as written in its development copy.
        .PARAMETER Name
        Specifies the name of the module, OZO or OZOStrings.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ([Parameter(Mandatory = $true)][String]$Name)
    # Parse the development copy's module file
    $Module = [System.IO.Path]::ChangeExtension((Get-OZODevModulePath -Name $Name), ".psm1")
    $Ast = [System.Management.Automation.Language.Parser]::ParseFile($Module, [ref]$null, [ref]$null)
    # Iterate over the commands that the fake takes from the module; collect the text of each definition
    $Text = ForEach ($Command in $script:OZODevCommands[$Name].Commands) {
        # Find the command's definition
        $Found = @($Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq $Command }, $false))
        # Determine if the module defines the command other than once; throw if it does
        If ($Found.Count -ne 1) { throw ("The development copy of " + $Name + " defines " + $Command + " " + $Found.Count + " times, not once.") }
        # Output the definition's text
        $Found[0].Extent.Text
    }
    # Return
    return ($Text -join "`r`n`r`n")
}

# Get-OZOTestModulePath function
Function Get-OZOTestModulePath {
    <#
        .SYNOPSIS
        Returns a PSModulePath of the given folders followed only by PowerShell's own module folders; PowerShell 7 puts its user and Program Files folders first unless they are listed.
        .PARAMETER Folder
        Specifies the folders to put first, such as the fake modules folder.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ([Parameter(Mandatory = $false)][AllowEmptyCollection()][String[]]$Folder = @())
    # Start with the given folders
    $ModulePath = @($Folder)
    # Determine if this is PowerShell 7
    If ($PSVersionTable.PSEdition -eq "Core") {
        # PowerShell 7; list its user and Program Files folders, which it would otherwise put first
        $ModulePath += (Join-Path -Path ([Environment]::GetFolderPath("MyDocuments")) -ChildPath "PowerShell\Modules")
        $ModulePath += (Join-Path -Path $env:ProgramFiles -ChildPath "PowerShell\Modules")
    }
    # Add PowerShell's own module folder
    $ModulePath += (Join-Path -Path $PSHOME -ChildPath "Modules")
    # Return
    return ($ModulePath -join ";")
}

# Get-OZORequiredVersion function
Function Get-OZORequiredVersion {
    <#
        .SYNOPSIS
        Returns the minimum version of a module that the script's #Requires statement names, or nothing when it names no version.
        .PARAMETER Name
        Specifies the name of the module.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([Version])]
    Param ([Parameter(Mandatory = $true)][String]$Name)
    # Get the module's entries in the script's #Requires statement
    $Required = @([System.Management.Automation.Language.Parser]::ParseFile($script:OZOScriptPath, [ref]$null, [ref]$null).ScriptRequirements.RequiredModules | Where-Object { $_.Name -eq $Name })
    # Determine if the script names exactly one minimum version for the module
    If ($Required.Count -eq 1 -and $null -ne $Required[0].Version) {
        # Script names one minimum version; return it
        return $Required[0].Version
    }
}

# Get-OZOChildModulePath function
Function Get-OZOChildModulePath {
    <#
        .SYNOPSIS
        Returns the module folders that a child process started by Start-OZOTestProcess with these folders really searches.
        .DESCRIPTION
        The Get-OZOChildModulePath function asks the child, rather than listing the folders by edition, because Windows PowerShell 5.1 adds C:\Program Files\WindowsPowerShell\Modules to the path it's given and PowerShell 7 adds its own folders.
        .PARAMETER ModuleRoot
        Specifies the folders that the child process gets first on its PSModulePath.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([String[]])]
    Param ([Parameter(Mandatory = $true)][String[]]$ModuleRoot)
    # Write an empty state for the fakes
    $State = Join-Path -Path $TestDrive -ChildPath "module-path-state.json"
    Set-Content -LiteralPath $State -Value "{}" -Encoding Ascii
    # Start a child process that writes its PSModulePath, and find that line in its output
    $Run = Start-OZOTestProcess -LogPath (Join-Path -Path $TestDrive -ChildPath "module-path.log") -StatePath $State -WorkingDirectory $TestDrive -ModuleRoot $ModuleRoot -StandardInput ("Write-Output ('PSModulePath=' + `$env:PSModulePath)`r`n")
    $Line = @($Run.StdOut -split "`r?`n" | Where-Object { $_ -like "PSModulePath=*" })
    # Determine if the child did not report its module path
    If ($Line.Count -ne 1) {
        # Child did not report its module path; throw, so no test is skipped or run on a guess
        throw ("The child process didn't report its module path: " + $Run.StdOut + $Run.StdErr)
    }
    # Return
    return @(($Line[0] -replace '^PSModulePath=', '') -split ";" | Where-Object { [String]::IsNullOrWhiteSpace($_) -eq $false })
}

# Get-OZOQualifyingModule function
Function Get-OZOQualifyingModule {
    <#
        .SYNOPSIS
        Returns each copy of a module, at least the version that the script's #Requires names, in the folders that a child given ModuleRoot searches, leaving out the folders in Except.
        .DESCRIPTION
        Such a copy, for example a release installed for all users in C:\Program Files\WindowsPowerShell\Modules, would answer #Requires in place of the copy a test chooses. An older copy can't, so the Get-OZOQualifyingModule function doesn't return it.
        .PARAMETER Name
        Specifies the name of the module.
        .PARAMETER ModuleRoot
        Specifies the folders that the child process gets first on its PSModulePath.
        .PARAMETER Except
        Specifies the folders to leave out, usually the ones the test chose.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param (
        [Parameter(Mandatory = $true)][String]$Name,
        [Parameter(Mandatory = $true)][String[]]$ModuleRoot,
        [Parameter(Mandatory = $false)][String[]]$Except = @()
    )
    # Get the minimum version that the script requires
    $Minimum = Get-OZORequiredVersion -Name $Name
    # Iterate over the folders that the child searches, except the ones the test chose
    ForEach ($Folder in @(Get-OZOChildModulePath -ModuleRoot $ModuleRoot | Where-Object { $Except -notcontains $_ })) {
        # Iterate over the module's manifests in the folder and its version folders
        ForEach ($Manifest in @(Get-ChildItem -LiteralPath (Join-Path -Path $Folder -ChildPath $Name) -Filter ($Name + ".psd1") -Recurse -Depth 1 -ErrorAction SilentlyContinue)) {
            # Get this copy's version
            $Version = [Version](Import-PowerShellDataFile -LiteralPath $Manifest.FullName).ModuleVersion
            # Determine if this copy meets the minimum
            If ($null -eq $Minimum -or $Version -ge $Minimum) {
                # Copy meets the minimum; output its manifest and version
                $Manifest.FullName + " (" + $Version + ")"
            }
        }
    }
}

# New-OZOTestModuleRoot function
Function New-OZOTestModuleRoot {
    <#
        .SYNOPSIS
        Copies the fake modules to a new folder under the TestDrive, leaving out the modules named in Without and giving each module named in Version (a hashtable of name and version) that version, and returns the folder.
        .PARAMETER Without
        Specifies the modules to leave out.
        .PARAMETER Version
        Specifies a hashtable of module names and the version to give each one.
    #>

    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helper; it writes files under the Pester TestDrive only.')]
    [CmdletBinding()]
    [OutputType([String])]
    Param ([Parameter(Mandatory = $false)][String[]]$Without = @(), [Parameter(Mandatory = $false)][Hashtable]$Version = @{})
    # Create a new folder beside the fake modules folder
    $Source = Join-Path -Path $TestDrive -ChildPath "Modules"
    $Root = Join-Path -Path $TestDrive -ChildPath ("Modules-" + [Guid]::NewGuid().ToString("N"))
    $null = New-Item -ItemType Directory -Path $Root -Force
    # Iterate over the fake modules; copy each one that isn't left out, with its new version if one is given
    ForEach ($ModuleName in $script:OZOFakeModules.Keys) {
        If ($Without -contains $ModuleName) { Continue }
        Copy-Item -LiteralPath (Join-Path -Path $Source -ChildPath $ModuleName) -Destination (Join-Path -Path $Root -ChildPath $ModuleName) -Recurse -Force
        If ($Version.ContainsKey($ModuleName)) { New-ModuleManifest -Path (Join-Path -Path $Root -ChildPath ($ModuleName + "\" + $ModuleName + ".psd1")) -RootModule ($ModuleName + ".psm1") -ModuleVersion $Version[$ModuleName] -FunctionsToExport $script:OZOFakeModules[$ModuleName] -CmdletsToExport @() -AliasesToExport @() }
    }
    # Return
    return $Root
}

# Start-OZOTestProcess function
Function Start-OZOTestProcess {
    <#
        .SYNOPSIS
        Runs a script file in a new process of the same PowerShell edition, with the fake modules, and returns its exit code and output. With no path, the process runs the commands in StandardInput.
    #>

    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helper; it runs a script with fake modules only.')]
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)][String]$Path,
        [Parameter(Mandatory = $false)][String[]]$ArgumentList = @(),
        [Parameter(Mandatory = $true)][String]$LogPath,
        [Parameter(Mandatory = $true)][String]$StatePath,
        [Parameter(Mandatory = $true)][String]$WorkingDirectory,
        [Parameter(Mandatory = $false)][String[]]$HostArgumentList = @(),
        [Parameter(Mandatory = $false)][String]$StandardInput = "",
        [Parameter(Mandatory = $false)][String[]]$ModuleRoot = @((Join-Path -Path $TestDrive -ChildPath "Modules"))
    )
    # Set the module path: the fakes (or the folders in ModuleRoot) first, then PowerShell's own folders
    $ModulePath = Get-OZOTestModulePath -Folder $ModuleRoot
    # Set up the process
    $StartInfo = New-Object -TypeName System.Diagnostics.ProcessStartInfo
    $StartInfo.FileName = (Get-Process -Id $PID).Path
    $StartInfo.Arguments = ((@("-NoProfile", "-ExecutionPolicy", "Bypass") + $HostArgumentList + $(If ([String]::IsNullOrEmpty($Path)) { @("-Command", "-") } Else { @("-File", $Path) }) + $ArgumentList | ForEach-Object { '"' + $_ + '"' }) -join " ")
    $StartInfo.WorkingDirectory = $WorkingDirectory
    $StartInfo.UseShellExecute = $false
    $StartInfo.CreateNoWindow = $true
    $StartInfo.RedirectStandardOutput = $true
    $StartInfo.RedirectStandardError = $true
    $StartInfo.RedirectStandardInput = $true
    $StartInfo.EnvironmentVariables["PSModulePath"] = $ModulePath
    $StartInfo.EnvironmentVariables["OZO_TEST_LOG"] = $LogPath
    $StartInfo.EnvironmentVariables["OZO_TEST_STATE"] = $StatePath
    $StartInfo.EnvironmentVariables["OZO_TEST_ROOT"] = [String]$TestDrive
    # Run the process; read its output asynchronously, so a full pipe can't block it
    $Process = [System.Diagnostics.Process]::Start($StartInfo)
    $OutTask = $Process.StandardOutput.ReadToEndAsync()
    $ErrTask = $Process.StandardError.ReadToEndAsync()
    $Process.StandardInput.Write($StandardInput)
    $Process.StandardInput.Close()
    # Determine if the process doesn't finish in time
    If ($Process.WaitForExit(120000) -eq $false) {
        # Process didn't finish; stop it and throw
        $Process.Kill()
        throw "The script didn't finish in 120 seconds."
    }
    $Process.WaitForExit()
    return [PSCustomObject]@{ ExitCode = $Process.ExitCode; StdOut = $OutTask.Result; StdErr = $ErrTask.Result }
}

# New-OZOTestModules function
Function New-OZOTestModules {
    <#
        .SYNOPSIS
        Writes the fake modules under the Pester TestDrive, and throws unless a child process resolves every faked command to them.
    #>

    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helper; it writes files under the Pester TestDrive only.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification = 'It creates several modules.')]
    [CmdletBinding()]
    Param ()
    $Root = Join-Path -Path $TestDrive -ChildPath "Modules"
    # Iterate over the modules to write each one
    ForEach ($ModuleName in $script:OZOFakeModules.Keys) {
        $Folder = Join-Path -Path $Root -ChildPath $ModuleName
        $null = New-Item -ItemType Directory -Path $Folder -Force
        Copy-Item -LiteralPath $script:OZOFakesPath -Destination (Join-Path -Path $Folder -ChildPath ($ModuleName + ".psm1"))
        # Determine if the fake takes commands from the module's development copy; append them
        If ($script:OZODevCommands.Contains($ModuleName)) { [System.IO.File]::AppendAllText((Join-Path -Path $Folder -ChildPath ($ModuleName + ".psm1")), ("`r`n# Taken unchanged from the development copy of " + $ModuleName + "`r`n" + (Get-OZODevCommandText -Name $ModuleName) + "`r`n")) }
        New-ModuleManifest -Path (Join-Path -Path $Folder -ChildPath ($ModuleName + ".psd1")) -RootModule ($ModuleName + ".psm1") -ModuleVersion "99.0.0" -FunctionsToExport $script:OZOFakeModules[$ModuleName] -CmdletsToExport @() -AliasesToExport @()
    }
    # Write a probe that imports the modules as the script's #Requires does, and names every command that isn't a fake
    $Commands = @($script:OZOFakeModules.Values | ForEach-Object { $_ })
    $Probe = Join-Path -Path $TestDrive -ChildPath "probe.ps1"
    Set-Content -LiteralPath $Probe -Encoding Ascii -Value @(
        ("Import-Module -Name " + ($script:OZOFakeModules.Keys -join ",") + " -ErrorAction Stop"),
        ("ForEach (`$Name in @('" + ($Commands -join "','") + "')) {"),
        "    `$Command = Get-Command -Name `$Name -ErrorAction SilentlyContinue",
        ("    If (`$null -eq `$Command -or `$Command.CommandType -ne 'Function' -or `$Command.Module.ModuleBase -notlike '" + $Root + "\*') { Write-Output `$Name }"),
        "}",
        "Write-Output 'PROBE COMPLETE'"
    )
    $State = Join-Path -Path $TestDrive -ChildPath "probe.json"
    Set-Content -LiteralPath $State -Value "{}" -Encoding Ascii
    $Result = Start-OZOTestProcess -Path $Probe -LogPath (Join-Path -Path $TestDrive -ChildPath "probe.log") -StatePath $State -WorkingDirectory $TestDrive
    # Determine if any command isn't a fake
    If ($Result.StdOut.Trim() -ne "PROBE COMPLETE") {
        # At least one command isn't a fake; throw, so no test runs
        throw ("These commands don't resolve to the fakes, so the tests can't run safely: " + $Result.StdOut + $Result.StdErr)
    }
}

# Invoke-OZOScriptUnderTest function
Function Invoke-OZOScriptUnderTest {
    <#
        .SYNOPSIS
        Runs the script in a child process against a fake domain, and returns what it did.
        .DESCRIPTION
        Returns an object with the properties ExitCode, StdOut, StdErr, Records (everything the fakes recorded, in order), Changes (every call that would change the domain), Lookups, Log (messages), Sheets (worksheets, each with Data.Rows and Data.Literals, the texts of the cells that the script passed to Export-Excel as objects such as StringBuilders) and, with PassThru, Results.
        .PARAMETER Configuration
        Specifies the configuration, as an object that is converted to JSON, as JSON text, or as the bytes of the file. Omit it to run the script without its Configuration parameter.
        .PARAMETER State
        Specifies the state of the fake domain; see OZOFakes.psm1.
        .PARAMETER ArgumentList
        Specifies more arguments for the script, such as -WhatIf.
        .PARAMETER HostArgumentList
        Specifies more arguments for PowerShell itself, such as -NoExit.
        .PARAMETER PassThru
        Runs the script with its PassThru parameter and returns its output in Results.
        .PARAMETER ScriptFolderFiles
        Specifies files to write beside a copy of the script, as a hashtable of names and contents; the copy is then the script that runs.
        .PARAMETER StandardInput
        Specifies text for the script's standard input, to answer prompts.
        .PARAMETER ModuleRoot
        Specifies the folders that replace the fake modules folder on the child's PSModulePath, for example with other versions of the modules.
    #>

    # Parameters
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)]$Configuration,
        [Parameter(Mandatory = $false)][Hashtable]$State = @{},
        [Parameter(Mandatory = $false)][String[]]$ArgumentList = @(),
        [Parameter(Mandatory = $false)][String[]]$HostArgumentList = @(),
        [Parameter(Mandatory = $false)][Switch]$PassThru,
        [Parameter(Mandatory = $false)][Hashtable]$ScriptFolderFiles,
        [Parameter(Mandatory = $false)][String]$StandardInput = "",
        [Parameter(Mandatory = $false)][String[]]$ModuleRoot = @((Join-Path -Path $TestDrive -ChildPath "Modules"))
    )
    # Create a folder for this run
    $Folder = Join-Path -Path $TestDrive -ChildPath ([Guid]::NewGuid().ToString("N"))
    $WorkFolder = Join-Path -Path $Folder -ChildPath "Work"
    $null = New-Item -ItemType Directory -Path $WorkFolder -Force
    $LogPath = Join-Path -Path $Folder -ChildPath "calls.log"
    $StatePath = Join-Path -Path $Folder -ChildPath "state.json"
    Set-Content -LiteralPath $StatePath -Value ($State | ConvertTo-Json -Depth 5) -Encoding Ascii
    $ScriptPath = $script:OZOScriptPath
    # Determine if the script needs files beside it
    If ($PSBoundParameters.ContainsKey("ScriptFolderFiles")) {
        # Script needs files beside it; copy it and write them
        $ScriptPath = Join-Path -Path $Folder -ChildPath "ozo-ad-manage-delegations.ps1"
        Copy-Item -LiteralPath $script:OZOScriptPath -Destination $ScriptPath
        ForEach ($Name in $ScriptFolderFiles.Keys) { Set-Content -LiteralPath (Join-Path -Path $Folder -ChildPath $Name) -Value $ScriptFolderFiles[$Name] -Encoding Ascii }
    }
    # Set the arguments
    $Arguments = @($ArgumentList)
    If ($PSBoundParameters.ContainsKey("Configuration")) {
        $ConfigurationPath = Join-Path -Path $Folder -ChildPath "configuration.json"
        $Text = If ($Configuration -is [String] -or $Configuration -is [Byte[]]) { $Configuration } Else { $Configuration | ConvertTo-Json -Depth 5 }
        If ($Configuration -is [Byte[]]) { [System.IO.File]::WriteAllBytes($ConfigurationPath, $Configuration) } Else { Set-Content -LiteralPath $ConfigurationPath -Value $Text -Encoding Ascii }
        $Arguments += @("-Configuration", $ConfigurationPath)
    }
    # Determine if the results are wanted
    $ResultsPath = Join-Path -Path $Folder -ChildPath "results.xml"
    If ($PassThru -eq $true) {
        # Results are wanted; run the script through a wrapper that saves them and passes on the exit code
        $Wrapper = Join-Path -Path $Folder -ChildPath "wrapper.ps1"
        Set-Content -LiteralPath $Wrapper -Encoding Ascii -Value @(
            "`$Named = @{}; For (`$i = 0; `$i -lt `$args.Count; `$i++) { If (`$args[`$i] -eq '-WhatIf') { `$Named['WhatIf'] = `$true } Else { `$Named[`$args[`$i].TrimStart('-')] = `$args[`$i + 1]; `$i++ } }",
            "`$global:LASTEXITCODE = 0",
            ("& '" + $ScriptPath + "' -PassThru @Named | Export-Clixml -LiteralPath '" + $ResultsPath + "'"),
            "exit `$LASTEXITCODE"
        )
        $ScriptPath = $Wrapper
    }
    # Run the script
    $Run = Start-OZOTestProcess -Path $ScriptPath -ArgumentList $Arguments -LogPath $LogPath -StatePath $StatePath -WorkingDirectory $WorkFolder -HostArgumentList $HostArgumentList -StandardInput $StandardInput -ModuleRoot $ModuleRoot
    # Read the records
    $Records = @()
    If ((Test-Path -LiteralPath $LogPath) -eq $true) { $Records = @(Get-Content -LiteralPath $LogPath -Encoding UTF8 | ForEach-Object { $_ | ConvertFrom-Json }) }
    # Turn the rows of each worksheet, recorded as one line of JSON each, back into objects; Windows PowerShell 5.1 would change the shape of an array
    ForEach ($Record in @($Records | Where-Object { $_.Kind -eq "Sheet" })) {
        $Record.Data.Rows = @($Record.Data.Rows -split "`n" | Where-Object { $_ -ne "" } | ForEach-Object { $_ | ConvertFrom-Json })
        # Turn the texts of the cells that arrived as objects, such as StringBuilders, back into an array of strings
        $Record.Data.Literals = @(($Record.Data.Literals | ConvertFrom-Json) | ForEach-Object { [String]$_ })
    }
    # Return
    return [PSCustomObject]@{
        ExitCode = $Run.ExitCode
        StdOut   = $Run.StdOut
        StdErr   = $Run.StdErr
        Records  = $Records
        Changes  = @($Records | Where-Object { $_.Kind -eq "Change" })
        Lookups  = @($Records | Where-Object { $_.Kind -eq "Lookup" })
        Log      = @($Records | Where-Object { $_.Kind -eq "Log" } | ForEach-Object { [PSCustomObject]@{ Level = $_.Name; Message = $_.Data.Message; Console = $_.Data.Console } })
        Sheets   = @($Records | Where-Object { $_.Kind -eq "Sheet" })
        Results  = @(If ((Test-Path -LiteralPath $ResultsPath) -eq $true) { Import-Clixml -LiteralPath $ResultsPath })
        Folder   = $WorkFolder
    }
}

# Get-OZOTestRows function
Function Get-OZOTestRows {
    <#
        .SYNOPSIS
        Returns every row of every worksheet in a run, with the properties Description, Success and Messages.
    #>

    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification = 'It returns several rows.')]
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param ([Parameter(Mandatory = $true)]$Run)
    ForEach ($Sheet in $Run.Sheets) {
        ForEach ($Row in @($Sheet.Data.Rows | Where-Object { $null -ne $_ })) {
            [PSCustomObject]@{ Sheet = $Sheet.Name; Description = @($Row.PSObject.Properties)[0].Value; Success = $Row.Success; Messages = $Row.Messages }
        }
    }
}

# New-OZOTestDelegation function
Function New-OZOTestDelegation {
    <#
        .SYNOPSIS
        Returns a configuration with one OU delegation entry.
    #>

    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helper; it builds objects in memory only.')]
    [CmdletBinding()]
    [OutputType([Hashtable])]
    Param (
        [String[]]$OUs = @("OU=A,DC=contoso,DC=com"),
        [String[]]$Identities = @("Delegates"),
        [String[]]$Permissions = @("FullControlUsers")
    )
    return @{ ADOUDelegations = @(@{ OUs = $OUs; Identities = $Identities; Permissions = $Permissions }) }
}
