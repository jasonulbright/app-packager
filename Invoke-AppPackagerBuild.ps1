#Requires -Version 5.1

<#
.SYNOPSIS
    Stages or packages one application through a workbench profile, without
    the GUI.

.DESCRIPTION
    Creates a run snapshot from the selected application and profile, sets
    the child bridge environment variables, and launches the packager with
    powershell.exe exactly as the GUI does.

    Precedence of explicit parameters over the profile:

      Global defaults -> packager defaults -> profile -> variant override
      -> target override -> run override

    Every parameter listed under "Run overrides" below is a run override: it
    outranks the saved profile for this build only, is recorded in the run
    snapshot and in the build record, and is never written back into the
    profile. Omit a run override to inherit the profile's value; the profile
    in turn inherits anything it does not set. -Target and -DownloadRoot are
    run inputs rather than profile fields and always apply as given.

    Environment passed to the child:
      APP_PACKAGER_RUN_SNAPSHOT   path of this run's snapshot
      APP_PACKAGER_SIGNING        signing policy JSON
      APP_PACKAGER_WORKBENCH_ROOT data root, so the child resolves the same
      APP_PACKAGER_REQUIREMENTS / _VARIANTS / _COMMANDS / _INSTALL_MODE /
      _TITLE_MODE                 legacy bridge for consumers not yet reading
                                  the snapshot
      APP_PACKAGER_VERSION_RULE / _SUPERSEDENCE
                                  the command line level of the version rule
                                  and the supersedence mode

.EXAMPLE
    .\Invoke-AppPackagerBuild.ps1 -Application catalog:package-7zip -Profile Managed -Stage

    Targets name the destinations of a publish. ConfigMgr, Intune and WSUS are
    independent and optional: a target that does not name ConfigMgr needs no site,
    share or Configuration Manager console. The names are ContentOnly (no destination), ConfigMgr,
    IntuneOnly, WSUSOnly, ConfigMgrAndIntune, ConfigMgrAndWSUS, IntuneAndWSUS and
    ConfigMgrAndIntuneAndWSUS. -Package cannot publish to Intune. Publish to Intune
    in the application window.
    WSUS targets:
      WSUSOnly     Package stages the application and publishes its
                   installer to WSUS; no site, share, or console.
      ConfigMgrAndWSUS  Package creates the ConfigMgr application, then
                        publishes the installer to WSUS.
    The old value names MECM, MECMAndIntune and MECMAndWSUS still work.
    The WSUS publish reads the manifest staged in this run, so a ConfigMgrAndWSUS
    publish needs -Stage and -Package together. -Wsus* parameters outrank
    the Wsus section of the preferences file. When the approval or a decline
    fails after a successful publish, the update stays published, Wsus.Warnings
    names the failure, and the exit code is 1.
    To approve, expire or remove the published updates from the command line,
    use Invoke-AppPackagerWsus.ps1.

.EXAMPLE
    .\Invoke-AppPackagerBuild.ps1 -Application package-git.ps1 -Profile default -Target ConfigMgr -Package -EstimatedMinutes 10 -MaximumMinutes 25

.EXAMPLE
    .\Invoke-AppPackagerBuild.ps1 -Application package-7zip.ps1 -Target WSUSOnly -Package -WsusServer wsus01.contoso.com -WsusPort 8531 -WsusUseSsl -WsusApprovalGroup Pilot
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Application,

    [string]$Profile = 'default',

    [string]$Version,

    [ValidateSet('ContentOnly', 'ConfigMgr', 'ConfigMgrAndIntune', 'IntuneOnly', 'ConfigMgrAndWSUS', 'WSUSOnly', 'IntuneAndWSUS', 'ConfigMgrAndIntuneAndWSUS', 'MECM', 'MECMAndIntune', 'MECMAndWSUS')]
    [string]$Target = 'ConfigMgr',

    [switch]$Stage,

    [switch]$Package,

    [string]$DownloadRoot,

    [int]$EstimatedMinutes,

    [int]$MaximumMinutes,

    [string]$PackagersRoot,

    [string]$PreferencesPath,

    [string]$LogFolder,

    [string]$SiteCode,

    [string]$ProviderMachineName,

    [string]$FileServerPath,

    [AllowEmptyString()][string]$Comment = '',

    [string]$WsusServer,

    [ValidateRange(1, 65535)]
    [int]$WsusPort,

    [switch]$WsusUseSsl,

    [string]$WsusClassification,

    [string]$WsusApprovalGroup,

    [switch]$WsusDeclineSuperseded,

    # Supersedence. -VersionRule and -Supersedence outrank the title override and the site default of Options.
    [ValidateSet('Minimum', 'Exact')]
    [string]$VersionRule,

    # Off, Replace or ReplaceAndUninstall (also replace-uninstall). ReplaceAndUninstall needs -VersionRule Exact.
    [string]$Supersedence,

    # Yes applies the supersedence of a title whose supersedence is on (the older version of the same title and vendor is
    # looked up and superseded). Skip, the default, packages the application without it. A run with nobody to ask never applies it.
    [ValidateSet('Yes', 'Skip')]
    [string]$SupersedenceAnswer,

    # The value read from the installed product of -Application and -Version (the Exact guard compares it). Runs alone.
    [string]$RecordInstalledValue,

    # Accepts the block of the Exact guard for -Application and -Version. The clause is then written as Minimum. Runs alone.
    [switch]$AcceptExactBlock
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$supersedenceRecord = ($PSBoundParameters.ContainsKey('RecordInstalledValue') -or $AcceptExactBlock)
if (-not $Stage -and -not $Package -and -not $supersedenceRecord) {
    throw 'Specify -Stage, -Package, or both.'
}
$supersedenceModeToken = $null
if ($PSBoundParameters.ContainsKey('Supersedence')) {
    $supersedenceModeToken = switch -Regex (([string]$Supersedence).Trim().ToLowerInvariant().Replace('_', '-').Replace(' ', '-')) {
        '^off$' { 'Off' } '^replace$' { 'Replace' } '^(replace-uninstall|replaceanduninstall|replace-and-uninstall)$' { 'ReplaceAndUninstall' } default { $null }
    }
    if (-not $supersedenceModeToken) { throw "Unknown -Supersedence value '$Supersedence'; expected Off, Replace or ReplaceAndUninstall." }
}
if ($PSBoundParameters.ContainsKey('VersionRule') -and $supersedenceModeToken -eq 'ReplaceAndUninstall' -and $VersionRule -eq 'Minimum') {
    throw 'Replace and uninstall needs the version rule Exact. With Minimum, the detection of the old application still finds the new version after the uninstall, and the uninstall is reported as failed. Set the version rule to Exact, or set the supersedence mode to Replace or Off.'
}
if ($supersedenceRecord) {
    if ($PSBoundParameters.ContainsKey('RecordInstalledValue') -and $AcceptExactBlock) { throw '-RecordInstalledValue and -AcceptExactBlock are separate runs; give one.' }
    if ($Stage -or $Package) { throw '-RecordInstalledValue and -AcceptExactBlock run alone: they do not stage, package or rewrite.' }
    if (-not $PSBoundParameters.ContainsKey('Version')) { throw '-RecordInstalledValue and -AcceptExactBlock need -Version: the value belongs to one version.' }
    if ($PSBoundParameters.ContainsKey('Profile')) { throw '-Profile does not apply to -RecordInstalledValue and -AcceptExactBlock: the value belongs to the title and the version.' }
}
if ([string]::IsNullOrWhiteSpace($PackagersRoot)) { $PackagersRoot = Join-Path $PSScriptRoot 'Packagers' }
if ([string]::IsNullOrWhiteSpace($PreferencesPath)) { $PreferencesPath = Join-Path $PSScriptRoot 'AppPackager.preferences.json' }

# The snapshot's signing gate resolves the certificate through Get-Command, so the signing service must be
# loaded in this host before New-RunSnapshot runs or every signed build fails as "not loaded".
Import-Module (Join-Path $PackagersRoot 'AppPackagerSigning.psd1') -Force -ErrorAction Stop
Import-Module (Join-Path $PackagersRoot 'AppPackagerWorkbench.psd1') -Force -ErrorAction Stop

# The old value names MECM, MECMAndIntune and MECMAndWSUS still work: the workbench module maps them to the current names.
$Target = ConvertTo-CurrentDeploymentTarget -Value $Target -Default $Target
# The destinations ConfigMgr, Intune and WSUS are independent and optional. A value that is
# not a target name never selects a destination; the parameter validation lists the valid names.
$targetDestinations = Get-DeploymentTargetDestinations -Target $Target
$publishesToWsus = [bool]($targetDestinations -and $targetDestinations.WSUS)
$publishesToConfigMgr = [bool]($targetDestinations -and $targetDestinations.ConfigMgr)
$cliBoundParameters = @{} + $PSBoundParameters
if ($publishesToConfigMgr -and $publishesToWsus -and $Package -and -not $Stage) {
    throw "With the target $Target, -Package publishes the build that the same run staged. Pass -Stage together with -Package."
}
if ($Package -and $targetDestinations -and $targetDestinations.Intune) {
    throw "Target $Target cannot be packaged from the command line: Intune publishing runs only from the application window. Use -Target ConfigMgr, WSUSOnly or ContentOnly, or publish to Intune from the window."
}
if ($Target -eq 'ContentOnly' -and $Package) {
    if (-not $Stage) { throw 'Target ContentOnly stages content and publishes nothing, so there is nothing to package. Pass -Stage.' }
    Write-Warning 'Target ContentOnly publishes nothing; the package phase is skipped.'
    $Package = $false
}

function Read-CliPreferences {
    # The preferences file sits beside the launcher, so a run from a suite or
    # custom install reads that install's signing policy, site and share. A
    # file that exists but cannot be read stops the run: continuing would
    # drop a required-signing policy without a message.
    if (-not (Test-Path -LiteralPath $PreferencesPath)) { return $null }
    try { return ([System.IO.File]::ReadAllText($PreferencesPath) | ConvertFrom-Json) }
    catch { throw "The preferences file could not be read: $PreferencesPath ($($_.Exception.Message))" }
}

function Get-CliCustomScriptRoot {
    # User-authored packagers outside the install tree live beside the
    # workbench data; the picker discovers them under the same folder.
    return (Join-Path (Get-WorkbenchDataRoot) 'scripts')
}

function Resolve-CliApplication {
    param([string]$Value, [string]$Root)

    if ($Value -match '^(catalog|custom|byo):') { return $Value }
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Value)
    foreach ($candidate in @("$base.ps1", "$base.notps1")) {
        if (Test-Path -LiteralPath (Join-Path $Root $candidate)) { return (New-ApplicationId -Kind Catalog -Name $base) }
    }
    foreach ($candidate in @("$base.ps1", "$base.notps1")) {
        if (Test-Path -LiteralPath (Join-Path (Get-CliCustomScriptRoot) $candidate)) { return (New-ApplicationId -Kind Custom -Name $base) }
    }
    return (New-ApplicationId -Kind Catalog -Name $base)
}

function Resolve-CliProfile {
    param([string]$ApplicationId, [string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value) -or $Value -eq 'default') { return 'default' }
    $profiles = @(Get-Profiles -ApplicationId $ApplicationId)
    $match = @($profiles | Where-Object { $_.ProfileId -eq $Value })
    if ($match.Count -eq 0) { $match = @($profiles | Where-Object { $_.Name -eq $Value }) }
    if ($match.Count -eq 0) { throw "Profile '$Value' was not found for application '$ApplicationId'." }
    if ($match.Count -gt 1) { throw "Profile name '$Value' is ambiguous for application '$ApplicationId'; pass the profile id." }
    return [string]$match[0].ProfileId
}

function ConvertTo-CliProcessArgument {
    param([AllowNull()][string]$Argument)

    if ($null -eq $Argument -or $Argument.Length -eq 0) { return '""' }
    if ($Argument -notmatch '[\s"]') { return $Argument }
    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append('"')
    $backslashes = 0
    foreach ($character in $Argument.ToCharArray()) {
        if ($character -eq '\') { $backslashes++; continue }
        if ($character -eq '"') {
            if ($backslashes -gt 0) { [void]$builder.Append(('\' * ($backslashes * 2))) }
            [void]$builder.Append('\"')
            $backslashes = 0
            continue
        }
        if ($backslashes -gt 0) { [void]$builder.Append(('\' * $backslashes)); $backslashes = 0 }
        [void]$builder.Append($character)
    }
    if ($backslashes -gt 0) { [void]$builder.Append(('\' * ($backslashes * 2))) }
    [void]$builder.Append('"')
    return $builder.ToString()
}

function Set-CliArgumentList {
    param(
        [Parameter(Mandatory)][System.Diagnostics.ProcessStartInfo]$StartInfo,
        [Parameter(Mandatory)][AllowEmptyString()][string[]]$Arguments
    )
    if ($StartInfo.GetType().GetProperty('ArgumentList')) {
        try { $StartInfo.ArgumentList.Clear() } catch { <# Clearing the ArgumentList is best-effort; the next step sets the arguments. #> $null = $_ }
        foreach ($argument in $Arguments) { [void]$StartInfo.ArgumentList.Add($argument) }
        return
    }
    $StartInfo.Arguments = (($Arguments | ForEach-Object { ConvertTo-CliProcessArgument $_ }) -join ' ')
}

function ConvertTo-CliRequirementsJson {
    param($Profile)
    $rules = @()
    foreach ($operation in @($Profile.Requirements.Operations)) {
        if ($null -eq $operation) { continue }
        if ([string]$operation.Op -eq 'Remove') { continue }
        if (@($operation.AppliesTo) -and (@($operation.AppliesTo) -notcontains '*')) { continue }
        if ($operation.Rule) { $rules += $operation.Rule }
    }
    if ($rules.Count -eq 0) { return '' }
    return (@{ SchemaVersion = 1; Rules = $rules } | ConvertTo-Json -Depth 6 -Compress)
}

$preferences = Read-CliPreferences

function Get-CliPreference {
    # Strict mode terminates on a property the file does not carry, and a
    # preferences file written by an older release lacks newer keys.
    param([Parameter(Mandatory)][string]$Name)
    if ($null -eq $preferences -or -not $preferences.PSObject.Properties[$Name]) { return $null }
    return $preferences.$Name
}
$applicationId = Resolve-CliApplication -Value $Application -Root $PackagersRoot

if ($supersedenceRecord) {
    # The value or the acceptance is stored in the Supersedence section of the preferences file, under the key that the Exact guard reads.
    Import-Module (Join-Path $PackagersRoot 'AppPackagerCommon.psd1') -Force -ErrorAction Stop
    $recordSettings = Get-SupersedenceSettings -PreferencesPath $PreferencesPath
    if ($AcceptExactBlock) { $recordKey = Add-SupersedenceAcceptedBlock -Settings $recordSettings -TitleKey $applicationId -Version $Version; $recordText = "Accepted the Exact block: $recordKey" }
    else { $recordKey = Set-SupersedenceInstalledValue -Settings $recordSettings -TitleKey $applicationId -Version $Version -InstalledValue $RecordInstalledValue; $recordText = "Recorded the installed value '$RecordInstalledValue' under $recordKey" }
    $recordRoot = $(if ($null -ne $preferences) { $preferences } else { [pscustomobject]@{} })
    $recordSection = [pscustomobject]@{
        Mode = $recordSettings.Mode; ConfigMgrVersionRule = $recordSettings.ConfigMgrVersionRule; IntuneVersionRule = $recordSettings.IntuneVersionRule
        TitleOverrides = $recordSettings.TitleOverrides; InstalledValues = $recordSettings.InstalledValues; AcceptedExactBlocks = @($recordSettings.AcceptedExactBlocks)
    }
    if ($recordRoot.PSObject.Properties['Supersedence']) { $recordRoot.Supersedence = $recordSection } else { Add-Member -InputObject $recordRoot -NotePropertyName Supersedence -NotePropertyValue $recordSection }
    Set-Content -LiteralPath $PreferencesPath -Value ($recordRoot | ConvertTo-Json -Depth 8) -Encoding UTF8
    Write-Host $recordText
    return
}

$profileId = Resolve-CliProfile -ApplicationId $applicationId -Value $Profile
$profileObject = Get-Profile -ApplicationId $applicationId -ProfileId $profileId

# A BYO application has no packager script: it stages from the installer
# revision persisted with its definition, through the same ad-hoc path the
# drop intake uses.
$isByo = ($applicationId -like 'byo:*')
$packagerPath = $null
$byoSource = $null

if ($isByo) {
    Import-Module (Join-Path $PackagersRoot 'AppPackagerCommon.psd1') -Force -ErrorAction Stop
    $byoDefinition = Get-ApplicationDefinition -ApplicationId $applicationId
    if (-not $byoDefinition.Persisted) { throw "BYO application '$applicationId' is not stored in this data root." }
    $revisions = @(@($byoDefinition.Sources) | Where-Object { $null -ne $_ })
    if ($revisions.Count -eq 0) { throw "BYO application '$applicationId' has no stored source revision." }
    if ($PSBoundParameters.ContainsKey('Version') -and -not [string]::IsNullOrWhiteSpace($Version)) {
        $byoSource = @($revisions | Where-Object { [string]$_.SoftwareVersion -eq $Version } | Select-Object -Last 1)[0]
        if (-not $byoSource) { throw "BYO application '$applicationId' has no source revision for version '$Version'." }
    }
    else {
        $byoSource = $revisions[-1]
    }
    if (-not (Test-Path -LiteralPath ([string]$byoSource.Path) -PathType Leaf)) {
        throw "BYO source revision $($byoSource.Revision) is missing its installer: $($byoSource.Path)"
    }
}
else {
    $packagerName = ($applicationId -split ':', 2)[1]
    $scriptRoot = if ($applicationId -like 'custom:*') { Get-CliCustomScriptRoot } else { $PackagersRoot }
    foreach ($candidate in @("$packagerName.ps1", "$packagerName.notps1")) {
        $probe = Join-Path $scriptRoot $candidate
        if (Test-Path -LiteralPath $probe) { $packagerPath = $probe; break }
    }
    if (-not $packagerPath) { throw "No packager script for application '$applicationId' under $scriptRoot." }
}

if ([string]::IsNullOrWhiteSpace($DownloadRoot)) {
    $DownloadRoot = if ((Get-CliPreference 'DownloadRoot')) { [string](Get-CliPreference 'DownloadRoot') } else { 'C:\temp\ap' }
}
$effectiveDownloadRoot = $DownloadRoot
if ($profileId -ne 'default') {
    $effectiveDownloadRoot = Join-Path (Join-Path $DownloadRoot 'profiles') $profileId
}
if ([string]::IsNullOrWhiteSpace($LogFolder)) { $LogFolder = Join-Path $DownloadRoot '_logs' }
if (-not (Test-Path -LiteralPath $LogFolder)) { New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null }

$runOverrides = @{}
if ($PSBoundParameters.ContainsKey('EstimatedMinutes')) { $runOverrides['EstimatedMinutes'] = $EstimatedMinutes }
if ($PSBoundParameters.ContainsKey('MaximumMinutes')) { $runOverrides['MaximumMinutes'] = $MaximumMinutes }
if ($PSBoundParameters.ContainsKey('Version') -and -not [string]::IsNullOrWhiteSpace($Version)) { $runOverrides['PinnedVersion'] = $Version }

function Test-CliVersionEqual {
    param([string]$Left, [string]$Right)

    $a = $Left.Trim().TrimStart('vV'); $b = $Right.Trim().TrimStart('vV')
    $parsedA = $null; $parsedB = $null
    if ([version]::TryParse($a, [ref]$parsedA) -and [version]::TryParse($b, [ref]$parsedB)) { return ($parsedA -eq $parsedB) }
    return [string]::Equals($a, $b, [System.StringComparison]::OrdinalIgnoreCase)
}

# The child PowerShell is the system copy, started by its full path, with its input closed and a time limit. An input that stays
# open would let a prompt in a packager wait for ever.
$script:CliPowerShell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

function Wait-CliProcess {
    param([Parameter(Mandatory)][System.Diagnostics.Process]$Process, [Parameter(Mandatory)][int]$TimeoutMinutes)
    if ($Process.WaitForExit($TimeoutMinutes * 60000)) { return }
    $null = & (Join-Path $env:SystemRoot 'System32\taskkill.exe') '/PID' ([string]$Process.Id) '/T' '/F' 2>&1
    try { $Process.Kill() } catch { $null = $_ }
    [void]$Process.WaitForExit(10000)
    throw ('The child PowerShell did not finish in {0} minutes and was stopped.' -f $TimeoutMinutes)
}

function Get-CliPackagerLatestVersion {
    # Catalog packagers stage the vendor's current release and take no version
    # input, so a pinned version can only be honored when it is the current one.
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $script:CliPowerShell
    $startInfo.WorkingDirectory = Split-Path -Parent $packagerPath
    Set-CliArgumentList -StartInfo $startInfo -Arguments @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $packagerPath, '-GetLatestVersionOnly', '-DownloadRoot', $effectiveDownloadRoot)
    $startInfo.EnvironmentVariables['APP_PACKAGER_VERSION_QUERY'] = '1'
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardInput = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $process = [System.Diagnostics.Process]::Start($startInfo)
    $process.StandardInput.Close()
    $stdoutTask = $process.StandardOutput.ReadToEndAsync()
    $stderrTask = $process.StandardError.ReadToEndAsync()
    Wait-CliProcess -Process $process -TimeoutMinutes 10
    $lines = @(([string]$stdoutTask.Result -split "`r?`n") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($process.ExitCode -ne 0 -or $lines.Count -eq 0) {
        throw ("The latest version of '{0}' could not be read, so the pinned version {1} cannot be checked. {2}" -f $applicationId, $Version, ([string]$stderrTask.Result).Trim())
    }
    return $lines[-1].Trim()
}

if (-not $isByo -and $runOverrides.ContainsKey('PinnedVersion')) {
    if (-not $Stage) {
        throw 'On a catalog application -Version selects the build the stage phase produces. Add -Stage.'
    }
    $latestVersion = Get-CliPackagerLatestVersion
    if (-not (Test-CliVersionEqual -Left $latestVersion -Right $Version)) {
        throw ("Version {0} was requested, but '{1}' stages only the current vendor release, {2}. Nothing was staged." -f $Version, $applicationId, $latestVersion)
    }
}

$signingPolicy = $null
if ($preferences -and $preferences.PSObject.Properties['ScriptSigning']) { $signingPolicy = $preferences.ScriptSigning }
$signingJson = if ($signingPolicy) { ($signingPolicy | ConvertTo-Json -Depth 6 -Compress) } else { '' }

$snapshot = New-RunSnapshot -ApplicationId $applicationId -ProfileId $profileId -Target $Target `
    -RunOverrides $runOverrides -SigningPolicy $signingPolicy -PackagerScriptPath $packagerPath -DownloadRoot $effectiveDownloadRoot

$legacy = @{
    APP_PACKAGER_RUN_SNAPSHOT   = [string]$snapshot.Path
    APP_PACKAGER_WORKBENCH_ROOT = (Get-WorkbenchDataRoot)
}
if ($signingJson) { $legacy['APP_PACKAGER_SIGNING'] = $signingJson }
# The command line level of the version rule and the supersedence mode; the module reads them and they outrank the other levels.
if ($PSBoundParameters.ContainsKey('VersionRule')) { $legacy['APP_PACKAGER_VERSION_RULE'] = $VersionRule }
if ($supersedenceModeToken) { $legacy['APP_PACKAGER_SUPERSEDENCE'] = $supersedenceModeToken }
if ($PSBoundParameters.ContainsKey('SupersedenceAnswer')) { $legacy['APP_PACKAGER_SUPERSEDENCE_ANSWER'] = $SupersedenceAnswer }

$requirementsJson = ConvertTo-CliRequirementsJson -Profile $profileObject
if ($requirementsJson) { $legacy['APP_PACKAGER_REQUIREMENTS'] = $requirementsJson }
if ($profileObject.Variants -and $profileObject.Variants.Split) {
    $legacy['APP_PACKAGER_VARIANTS'] = ($profileObject.Variants.Split | ConvertTo-Json -Depth 6 -Compress)
}
# Inherit-everything profile sections are emitted as property-less objects; StrictMode makes a
# direct member access on them terminate, so every optional field is probed by name first.
function Get-CliProfileField {
    param($Container, [string]$Name)
    if ($null -eq $Container) { return $null }
    if (-not $Container.PSObject.Properties[$Name]) { return $null }
    return $Container.$Name
}

$commands = @{ SchemaVersion = 1 }
$installCommand = Get-CliProfileField (Get-CliProfileField $profileObject 'Install') 'Command'
$uninstallCommand = Get-CliProfileField (Get-CliProfileField $profileObject 'Uninstall') 'Command'
if ($installCommand) { $commands['Install'] = [string]$installCommand }
if ($uninstallCommand) { $commands['Uninstall'] = [string]$uninstallCommand }
if ($commands.Count -gt 1) { $legacy['APP_PACKAGER_COMMANDS'] = ($commands | ConvertTo-Json -Depth 3 -Compress) }
$installModeValue = Get-CliProfileField $profileObject 'InstallMode'
if ($installModeValue) { $legacy['APP_PACKAGER_INSTALL_MODE'] = [string]$installModeValue }
# The installer type of the application (Options > Applications > All Applications) is stored with the deployment conditions.
$installerTypeValue = ''
$conditionApps = Get-CliProfileField (Get-CliPreference 'DeploymentConditions') 'Apps'
$conditionEntry = Get-CliProfileField $conditionApps $packagerName
$installerTypeValue = [string](Get-CliProfileField $conditionEntry 'InstallerType')
if ($installerTypeValue -in @('EXE', 'MSI')) { $legacy['APP_PACKAGER_INSTALLER_TYPE'] = $installerTypeValue }
$titleModeValue = [string](Get-CliProfileField (Get-CliProfileField $profileObject 'Application') 'TitleMode')
$titleModeValue = switch ($titleModeValue) { 'Include version' { 'IncludeVersion' } 'No version' { 'NoVersion' } default { $titleModeValue } }
if (-not $titleModeValue -and [bool](Get-CliProfileField $preferences 'IncludeVersionInTitle')) { $titleModeValue = 'IncludeVersion' }
if (-not $titleModeValue -and [bool](Get-CliProfileField $preferences 'RemoveVersionFromTitle')) { $titleModeValue = 'NoVersion' }
if ($titleModeValue) { $legacy['APP_PACKAGER_TITLE_MODE'] = $titleModeValue }

function Invoke-CliPackagerPhase {
    param([Parameter(Mandatory)][ValidateSet('Stage', 'Package')][string]$Phase)

    $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
    $base = [System.IO.Path]::GetFileNameWithoutExtension($packagerPath)
    $structuredLog = Join-Path $LogFolder ('{0}-{1}-{2}.structured.log' -f $base, $Phase.ToLowerInvariant(), $stamp)

    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $script:CliPowerShell
    $startInfo.WorkingDirectory = Split-Path -Parent $packagerPath
    $siteFree = -not $publishesToConfigMgr
    $phaseSwitch = if ($Phase -eq 'Stage' -or $siteFree) { '-StageOnly' } else { '-PackageOnly' }
    $arguments = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $packagerPath, $phaseSwitch, '-LogPath', $structuredLog)

    if ($Phase -eq 'Package' -and -not $siteFree) {
        $resolvedSite = if ($SiteCode) { $SiteCode } elseif ((Get-CliPreference 'SiteCode')) { [string](Get-CliPreference 'SiteCode') } else { 'MCM' }
        $arguments += @('-SiteCode', $resolvedSite, '-Comment', $Comment)
        $resolvedShare = if ($FileServerPath) { $FileServerPath } elseif ((Get-CliPreference 'FileShareRoot')) { [string](Get-CliPreference 'FileShareRoot') } else { '' }
        if ($resolvedShare) {
            $head = (Get-Content -LiteralPath $packagerPath -TotalCount 120 -ErrorAction SilentlyContinue | Out-String)
            if ($head -match '\$FileServerPath') { $arguments += @('-FileServerPath', $resolvedShare) }
        }
    }
    $arguments += @('-DownloadRoot', $effectiveDownloadRoot)
    if ($runOverrides.ContainsKey('EstimatedMinutes')) {
        $arguments += @('-EstimatedRuntimeMins', [string]$runOverrides['EstimatedMinutes'])
    }
    if ($runOverrides.ContainsKey('MaximumMinutes')) {
        $arguments += @('-MaximumRuntimeMins', [string]$runOverrides['MaximumMinutes'])
    }

    Set-CliArgumentList -StartInfo $startInfo -Arguments $arguments
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    foreach ($key in $legacy.Keys) { $startInfo.EnvironmentVariables[$key] = [string]$legacy[$key] }
    if ($ProviderMachineName) { $startInfo.EnvironmentVariables['APP_PACKAGER_CM_PROVIDER'] = $ProviderMachineName }
    elseif ((Get-CliPreference 'ProviderMachineName')) { $startInfo.EnvironmentVariables['APP_PACKAGER_CM_PROVIDER'] = [string](Get-CliPreference 'ProviderMachineName') }
    if ([string](Get-CliPreference 'ContentFallback')) { $startInfo.EnvironmentVariables['APP_PACKAGER_DT_CONTENT_FALLBACK'] = [string](Get-CliPreference 'ContentFallback') }
    if ([string](Get-CliPreference 'SlowNetworkDeploymentMode')) { $startInfo.EnvironmentVariables['APP_PACKAGER_DT_SLOW_NETWORK_MODE'] = [string](Get-CliPreference 'SlowNetworkDeploymentMode') }

    $startInfo.RedirectStandardInput = $true
    $process = [System.Diagnostics.Process]::Start($startInfo)
    $process.StandardInput.Close()
    # A phase ends within the maximum run time of the application when it has one, and within four hours otherwise.
    $phaseMinutes = 240
    if ($runOverrides.ContainsKey('MaximumMinutes') -and [int]$runOverrides['MaximumMinutes'] -gt 0) { $phaseMinutes = [int]$runOverrides['MaximumMinutes'] + 5 }
    try { Wait-CliProcess -Process $process -TimeoutMinutes $phaseMinutes }
    finally { $exit = if ($process.HasExited) { $process.ExitCode } else { -1 } }
    return [pscustomobject]@{ Phase = $Phase; ExitCode = $exit; StructuredLog = $structuredLog }
}

function Invoke-CliAdHocPhases {
    <#
        The ad-hoc stage and package run in this process, so the child bridge
        variables sit on the process environment for the duration of the run
        only: leaving them behind would hand the next build a policy and a
        data root nobody selected for it.
    #>
    $saved = @{}
    foreach ($key in $legacy.Keys) {
        $saved[$key] = [Environment]::GetEnvironmentVariable($key, 'Process')
        [Environment]::SetEnvironmentVariable($key, [string]$legacy[$key], 'Process')
    }
    $phases = New-Object System.Collections.ArrayList
    try {
        $analysis = Get-InstallerAnalysis -Path ([string]$byoSource.Path)
        $stageResult = $null
        if ($Package -and -not $Stage -and -not $publishesToWsus) {
            # Package alone consumes the build the last -Stage left behind; the
            # folder shape mirrors the ad-hoc stage so nothing is re-staged. A
            # WSUS target stages again, because its publish accepts only a
            # manifest that carries this run's BuildId.
            $vendorFolder = ConvertTo-SafePathSegment ([string]$byoDefinition.Publisher)
            if ([string]::IsNullOrWhiteSpace($vendorFolder)) { $vendorFolder = 'Unknown' }
            $appFolder = ConvertTo-SafePathSegment ([string]$byoDefinition.DisplayName)
            $versionFolder = ConvertTo-SafePathSegment ([string]$byoSource.SoftwareVersion)
            if ([string]::IsNullOrWhiteSpace($appFolder) -or [string]::IsNullOrWhiteSpace($versionFolder)) {
                throw 'The custom application name and version must each contain a usable folder name.'
            }
            $stagedPath = Join-Path (Join-Path (Join-Path $effectiveDownloadRoot $vendorFolder) $appFolder) $versionFolder
            Assert-PathUnderRoot -Path $stagedPath -Root $effectiveDownloadRoot
            $manifestPath = Join-Path $stagedPath 'stage-manifest.json'
            if (Test-Path -LiteralPath $manifestPath) {
                $stageResult = [pscustomobject]@{ StagedPath = $stagedPath; ManifestPath = $manifestPath; VendorFolder = $vendorFolder; AppFolder = $appFolder }
            }
        }
        if ($Stage -or ($Package -and -not $stageResult)) {
            $stageArguments = @{
                Analysis        = $analysis
                DownloadRoot    = $effectiveDownloadRoot
                AppName         = [string]$byoDefinition.DisplayName
                Publisher       = [string]$byoDefinition.Publisher
                SoftwareVersion = [string]$byoSource.SoftwareVersion
            }
            # The ad-hoc stage emits progress objects ahead of its result, so the pipeline is filtered
            # down to the record that actually carries the staged path.
            $stageResult = @(New-AdHocStage @stageArguments | Where-Object { $_ -and $_.PSObject.Properties['StagedPath'] })[-1]
            [void]$phases.Add([pscustomobject]@{ Phase = 'Stage'; ExitCode = 0; StagedPath = $stageResult.StagedPath })
        }
        if ($Package -and $publishesToConfigMgr) {
            $resolvedSite = if ($SiteCode) { $SiteCode } elseif ((Get-CliPreference 'SiteCode')) { [string](Get-CliPreference 'SiteCode') } else { 'MCM' }
            $resolvedProvider = if ($ProviderMachineName) { $ProviderMachineName } elseif ((Get-CliPreference 'ProviderMachineName')) { [string](Get-CliPreference 'ProviderMachineName') } else { '' }
            $resolvedShare = if ($FileServerPath) { $FileServerPath } elseif ((Get-CliPreference 'FileShareRoot')) { [string](Get-CliPreference 'FileShareRoot') } else { '' }
            $layout = if ((Get-CliPreference 'ContentLayout')) { [string](Get-CliPreference 'ContentLayout') } else { 'Nested' }
            if (-not (Connect-CMSite -SiteCode $resolvedSite -ProviderMachineName $resolvedProvider)) {
                throw "Site connection to '$resolvedSite' failed; the staged content is intact and packaging was skipped."
            }
            # Connecting leaves the session on the CM provider drive, where the ad-hoc packager's bare UNC
            # content paths resolve through the provider and collapse to a null path.
            Set-Location -LiteralPath $PSScriptRoot
            $packageArguments = @{
                StagedPath      = $stageResult.StagedPath
                VendorFolder    = $stageResult.VendorFolder
                AppFolder       = $stageResult.AppFolder
                FileServerPath  = $resolvedShare
                SiteCode        = $resolvedSite
                Comment         = $Comment
                ContentLayout   = $layout
            }
            if ($runOverrides.ContainsKey('EstimatedMinutes')) { $packageArguments['EstimatedRuntimeMins'] = [int]$runOverrides['EstimatedMinutes'] }
            if ($runOverrides.ContainsKey('MaximumMinutes')) { $packageArguments['MaximumRuntimeMins'] = [int]$runOverrides['MaximumMinutes'] }
            [void](Invoke-AdHocPackage @packageArguments)
            [void]$phases.Add([pscustomobject]@{ Phase = 'Package'; ExitCode = 0; StagedPath = $stageResult.StagedPath })
        }
    }
    finally {
        foreach ($key in $saved.Keys) { [Environment]::SetEnvironmentVariable($key, $saved[$key], 'Process') }
    }
    return @($phases)
}

$results = New-Object System.Collections.ArrayList
if ($isByo) {
    foreach ($phase in (Invoke-CliAdHocPhases)) { [void]$results.Add($phase) }
}
else {
    if ($Stage) { [void]$results.Add((Invoke-CliPackagerPhase -Phase 'Stage')) }
    if ($Package -and @(@($results) | Where-Object { $_.ExitCode -ne 0 }).Count -eq 0) {
        [void]$results.Add((Invoke-CliPackagerPhase -Phase 'Package'))
    }
}

$exitCode = 0
foreach ($result in $results) { if ($result.ExitCode -ne 0) { $exitCode = $result.ExitCode } }

function Resolve-CliWsusSettings {
    # Explicit parameters outrank the preferences file; the publisher
    # validates every value again before it connects. A stored port belongs
    # to the stored SSL choice, so an SSL change without a port takes the
    # default port of the new scheme.
    param([Parameter(Mandatory)][hashtable]$Bound)

    $stored = @{}
    if ($preferences -and $preferences.PSObject.Properties['Wsus'] -and $preferences.Wsus) {
        foreach ($property in $preferences.Wsus.PSObject.Properties) { $stored[$property.Name] = $property.Value }
    }
    $settings = @{
        ServerName        = [string]$stored['ServerName']
        UseSsl            = [bool]$stored['UseSsl']
        Classification    = $(if ($stored['Classification']) { [string]$stored['Classification'] } else { 'Updates' })
        ApprovalGroup     = [string]$stored['ApprovalGroup']
        DeclineSuperseded = [bool]$stored['DeclineSuperseded']
    }
    if ($Bound.ContainsKey('WsusServer'))            { $settings.ServerName = [string]$Bound['WsusServer'] }
    if ($Bound.ContainsKey('WsusUseSsl'))            { $settings.UseSsl = [bool]$Bound['WsusUseSsl'] }
    if ($Bound.ContainsKey('WsusClassification'))    { $settings.Classification = [string]$Bound['WsusClassification'] }
    if ($Bound.ContainsKey('WsusApprovalGroup'))     { $settings.ApprovalGroup = [string]$Bound['WsusApprovalGroup'] }
    if ($Bound.ContainsKey('WsusDeclineSuperseded')) { $settings.DeclineSuperseded = [bool]$Bound['WsusDeclineSuperseded'] }

    $storedPort = 0
    [void][int]::TryParse([string]$stored['PortNumber'], [ref]$storedPort)
    if ($Bound.ContainsKey('WsusPort')) { $settings['PortNumber'] = [int]$Bound['WsusPort'] }
    elseif ($storedPort -ge 1 -and [bool]$stored['UseSsl'] -eq $settings.UseSsl) { $settings['PortNumber'] = $storedPort }
    else { $settings['PortNumber'] = $(if ($settings.UseSsl) { 8531 } else { 8530 }) }
    return $settings
}

$pinnedVersionNote = ''
if (-not $isByo -and $runOverrides.ContainsKey('PinnedVersion') -and $Stage -and $exitCode -eq 0) {
    try {
        Import-Module (Join-Path $PackagersRoot 'AppPackagerCommon.psd1') -ErrorAction Stop
        $stagedForPin = Resolve-StageManifestForBuild -BuildId ([string]$snapshot.BuildId) -SearchRoot $effectiveDownloadRoot
        $stagedVersion = [string](Read-StageManifest -Path ([string]$stagedForPin.Path)).SoftwareVersion
        if (-not (Test-CliVersionEqual -Left $stagedVersion -Right $Version)) {
            $pinnedVersionNote = "Version $Version was requested, but the stage holds $stagedVersion."
            $exitCode = 1
        }
    }
    catch {
        $pinnedVersionNote = "The staged version could not be checked against the requested version ${Version}: $($_.Exception.Message)"
        $exitCode = 1
    }
}

$wsusOutcome = $null
if ($publishesToWsus -and $Package -and $exitCode -eq 0) {
    try {
        Import-Module (Join-Path $PackagersRoot 'AppPackagerCommon.psd1') -ErrorAction Stop
        Import-Module (Join-Path $PackagersRoot 'AppPackagerWsus.psd1') -Force -ErrorAction Stop
        $wsusSettings = Resolve-CliWsusSettings -Bound $cliBoundParameters
        if ([string]::IsNullOrWhiteSpace([string]$wsusSettings.ServerName)) {
            throw 'No WSUS server: pass -WsusServer or set the server in Options, Connections, WSUS.'
        }
        $staged = Resolve-StageManifestForBuild -BuildId ([string]$snapshot.BuildId) -SearchRoot $effectiveDownloadRoot
        $stagedManifest = Read-StageManifest -Path ([string]$staged.Path)
        $published = Publish-WsusSoftwareUpdate -Manifest $stagedManifest -ContentFolder ([string]$staged.StageRoot) -Settings $wsusSettings
        $wsusOutcome = [pscustomobject]@{ Ok = $true; PackageId = [string]$published.PackageId; Outcome = [string]$published.Outcome; Warnings = @($published.Warnings); Message = [string]$published.Message }
        if (@($published.Warnings).Count -gt 0) { $exitCode = 1 }
    }
    catch {
        $wsusOutcome = [pscustomobject]@{ Ok = $false; PackageId = ''; Outcome = 'Failed'; Warnings = @(); Message = $_.Exception.Message }
        $exitCode = 1
    }
}

[pscustomobject]@{
    ApplicationId = $applicationId
    ProfileId     = $profileId
    BuildId       = [string]$snapshot.BuildId
    Snapshot      = [string]$snapshot.Path
    Target        = $Target
    DownloadRoot  = $effectiveDownloadRoot
    Phases        = @($results)
    Wsus          = $wsusOutcome
    PinnedVersion = $pinnedVersionNote
    ExitCode      = $exitCode
}

exit $exitCode
