<#
Vendor: 7-Zip
App: 7-Zip
CMName: 7-Zip
VendorUrl: https://www.7-zip.org/
CPE: cpe:2.3:a:7-zip:7-zip:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://www.7-zip.org/history.txt
DownloadPageUrl: https://www.7-zip.org/download.html
IconSource: External
VersionQueryTimeoutSeconds: 120
UpdateCadenceDays: 90
SupportsVariants: Architecture
SupportsInstallerTypes: EXE, MSI
WsusSupport: Yes
ArpName: 7-Zip [0-9]*

.SYNOPSIS
    Packages 7-Zip (x64) MSI for ConfigMgr, optionally with an ARM64 variant.

.DESCRIPTION
    Downloads the latest 7-Zip x64 MSI from the official 7-zip.org download page,
    stages content to a versioned local folder with ARP detection metadata, and
    creates a ConfigMgr Application with registry-based detection.

    The installer type is a setting of the application (Options > Applications
    > All Applications > Installer Type). MSI is the default: msiexec /qn
    /norestart, detection by the ProductCode ARP key. EXE stages the vendor x64
    exe installer from the same download page instead: /S, uninstall with
    Uninstall.exe /S, detection by the fixed 7-Zip ARP key. Both types read the
    version from the MSI of the same release.

    Supports two-phase operation:
      -StageOnly    Download, derive ARP detection from MSI properties, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").
    The PSDrive is assumed to already exist in the session.

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\7-Zip\7-Zip\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\7-Zip).
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase: download installer, derive ARP detection from MSI
    properties, generate content wrappers and stage manifest.

.PARAMETER PackageOnly
    Runs only the Package phase: read stage manifest, copy content to network,
    create ConfigMgr application with registry-based detection.

.PARAMETER GetLatestVersionOnly
    Outputs only the latest available 7-Zip version string and exits.

.REQUIREMENTS
    - PowerShell 5.1
    - Configuration Manager console installed (ConfigurationManager PowerShell module available)
    - RBAC permissions to create Applications and Deployment Types
    - Write access to FileServerPath
#>

param(
    [string]$SiteCode = "MCM",
    [string]$Comment = "",
    [string]$FileServerPath = "\\fileserver\sccm$",
    [ValidateSet('Nested','Flat')]
    [string]$ContentLayout = "Nested",
    [string]$DownloadRoot = "C:\temp\ap",
    [int]$EstimatedRuntimeMins = 15,
    [int]$MaximumRuntimeMins = 30,
    [string]$LogPath,
    [switch]$GetLatestVersionOnly,
    [switch]$StageOnly,
    [switch]$PackageOnly,
    [switch]$VerboseLog
)


Import-Module "$PSScriptRoot\AppPackagerCommon.psd1" -Force -ErrorAction Stop
Initialize-Logging -LogPath $LogPath -VerboseLogging:$VerboseLog

if ($StageOnly -and $PackageOnly) {
    Write-Log "-StageOnly and -PackageOnly cannot be used together." -Level ERROR
    exit 1
}

# --- Configuration ---
$DownloadPageUrl = "https://www.7-zip.org/download.html"

$VendorFolder = "7-Zip"
$AppFolder    = "7-Zip"

$BaseDownloadRoot = Join-Path $DownloadRoot "7-Zip"
$MsiFileName      = "7zip-x64.msi"
$ArmExeFileName   = "7zip-arm64.exe"
$ExeFileName      = "7zip-x64.exe"

# --- Functions ---


function Resolve-7ZipX64MsiUrl {
    param([switch]$Quiet)

    Write-Log "7-Zip download page          : $DownloadPageUrl" -Quiet:$Quiet

    try {
        $html = (Invoke-QueryCurl -L --fail --silent --show-error $DownloadPageUrl) -join "`n"
        if ($LASTEXITCODE -ne 0) { throw "Failed to fetch 7-Zip download page: $DownloadPageUrl" }

        # Typical links: a/7z2501-x64.msi
        $rx = [regex]'href\s*=\s*"(?<href>[^"]*?7z(?<ver>\d{4})-x64\.msi)"'
        $rxMatches = $rx.Matches($html)

        if (-not $rxMatches -or $rxMatches.Count -lt 1) {
            throw "Could not locate any x64 MSI links on the download page."
        }

        $candidates = foreach ($m in $rxMatches) {
            [pscustomobject]@{
                Href      = $m.Groups["href"].Value
                VerDigits = [int]$m.Groups["ver"].Value
            }
        }

        $best = $candidates | Sort-Object VerDigits -Descending | Select-Object -First 1
        $base = [uri]"https://www.7-zip.org/"
        $final = ([uri]::new($base, $best.Href)).AbsoluteUri

        if ($final -notmatch '\.msi($|\?)') {
            throw "Resolved URL does not appear to be an MSI: $final"
        }

        Write-Log "Resolved MSI URL             : $final" -Quiet:$Quiet

        return $final
    }
    catch {
        Write-Log "Failed to resolve 7-Zip MSI URL: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


function Resolve-7ZipArm64ExeUrl {
    param([switch]$Quiet, [ValidateSet('arm64', 'x64')][string]$Architecture = 'arm64')

    try {
        $html = (Invoke-QueryCurl -L --fail --silent --show-error $DownloadPageUrl) -join "`n"
        if ($LASTEXITCODE -ne 0) { throw "Failed to fetch 7-Zip download page: $DownloadPageUrl" }

        # Links are relative (a/7z2501-arm64.exe) or absolute GitHub release
        # URLs; [uri]::new against the site base handles both.
        $rx = [regex]('href\s*=\s*"(?<href>[^"]*?7z(?<ver>\d{4})-' + $Architecture + '\.exe)"')
        $rxMatches = $rx.Matches($html)
        if (-not $rxMatches -or $rxMatches.Count -lt 1) {
            throw "Could not locate any $Architecture exe links on the download page."
        }

        $candidates = foreach ($m in $rxMatches) {
            [pscustomobject]@{
                Href      = $m.Groups["href"].Value
                VerDigits = [int]$m.Groups["ver"].Value
            }
        }
        $best = $candidates | Sort-Object VerDigits -Descending | Select-Object -First 1
        $base = [uri]"https://www.7-zip.org/"
        $final = ([uri]::new($base, $best.Href)).AbsoluteUri

        Write-Log "Resolved $Architecture exe URL       : $final" -Quiet:$Quiet
        return [pscustomobject]@{ Url = $final; VerDigits = $best.VerDigits }
    }
    catch {
        Write-Log "Failed to resolve 7-Zip ARM64 exe URL: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


function Get-7ZipDisplayVersion {
    param([Parameter(Mandatory)][string]$RawVersion)

    try {
        $v = [version]$RawVersion
        return ("{0:D2}.{1:D2}" -f $v.Major, $v.Minor)
    }
    catch {
        $parts = $RawVersion -split '\.'
        if ($parts.Count -ge 2) { return ("{0}.{1}" -f $parts[0], $parts[1]) }
        return $RawVersion
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-Stage7Zip {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "7-Zip (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Download ---
    $msiUrl = Resolve-7ZipX64MsiUrl
    if (-not $msiUrl) { throw "Could not resolve 7-Zip MSI download URL." }

    $localMsi = Join-Path $BaseDownloadRoot $MsiFileName
    Write-Log "Local MSI path               : $localMsi"
    Write-Log ""
    Write-Log "Downloading MSI..."
    Invoke-DownloadWithRetry -Url $msiUrl -OutFile $localMsi

    # --- Extract MSI properties ---
    $props = Get-MsiPropertyMap -MsiPath $localMsi

    $productName       = $props["ProductName"]
    $productVersionRaw = $props["ProductVersion"]   # e.g. 25.01.00.0
    $manufacturer      = $props["Manufacturer"]
    $productCode       = $props["ProductCode"]

    if ([string]::IsNullOrWhiteSpace($productName))       { throw "MSI ProductName missing." }
    if ([string]::IsNullOrWhiteSpace($productVersionRaw)) { throw "MSI ProductVersion missing." }
    if ([string]::IsNullOrWhiteSpace($productCode))       { throw "MSI ProductCode missing." }

    $displayVersion = Get-7ZipDisplayVersion -RawVersion $productVersionRaw  # e.g. 25.01

    # The installer type is the application's setting: MSI by default, EXE on request. The MSI stays the version source for both.
    $installerType = Get-RequestedInstallerType
    if (-not $installerType) { $installerType = 'MSI' }
    Write-Log "Installer type               : $installerType"

    Write-Log "MSI ProductName              : $productName"
    Write-Log "MSI ProductVersion (raw)     : $productVersionRaw"
    Write-Log "Version (display)            : $displayVersion"
    Write-Log "MSI Manufacturer             : $manufacturer"
    Write-Log "MSI ProductCode              : $productCode"
    Write-Log ""

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $displayVersion
    Initialize-Folder -Path $localContentPath

    if ($installerType -eq 'MSI') {
        $stagedMsi = Join-Path $localContentPath $MsiFileName
        if (-not (Test-Path -LiteralPath $stagedMsi)) {
            Copy-Item -LiteralPath $localMsi -Destination $stagedMsi -Force -ErrorAction Stop
            Write-Log "Copied MSI to staged folder  : $stagedMsi"
        }
        else {
            Write-Log "Staged MSI exists. Skipping copy."
        }
    }
    else {
        # The vendor x64 exe of the same release. Its version digits must match the MSI.
        $exeInfo = Resolve-7ZipArm64ExeUrl -Architecture x64
        if (-not $exeInfo) { throw "EXE installer type requested but the x64 exe URL could not be resolved." }
        $expectedDigitsX64 = $displayVersion -replace '\.', ''
        if ([string]$exeInfo.VerDigits -ne $expectedDigitsX64) {
            throw "x64 exe version ($($exeInfo.VerDigits)) does not match the MSI version ($displayVersion); refusing to stage a mismatched pair."
        }
        $localExe = Join-Path $BaseDownloadRoot $ExeFileName
        Invoke-DownloadWithRetry -Url $exeInfo.Url -OutFile $localExe
        Copy-Item -LiteralPath $localExe -Destination (Join-Path $localContentPath $ExeFileName) -Force -ErrorAction Stop
        Write-Log "Copied EXE to staged folder  : $localContentPath"
    }

    # A folder of this version may hold the installer of the other type from an earlier run. Only the chosen type ships.
    # It goes after the chosen installer is staged, so a failed stage leaves the earlier content in place.
    $otherInstaller = Join-Path $localContentPath $(if ($installerType -eq 'MSI') { $ExeFileName } else { $MsiFileName })
    Remove-Item -LiteralPath $otherInstaller -Force -ErrorAction SilentlyContinue

    # --- Derive ARP detection from MSI properties ---
    # For standard MSI installs the ARP uninstall key name is the ProductCode GUID.
    # This avoids a temp install/uninstall cycle that can crash Explorer when the
    # product registers shell extensions (e.g. 7-Zip context menu).
    if ($installerType -eq 'MSI') {
        $arpRegistryKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\" + $productCode
        $arpEntry = [pscustomobject]@{
            RegistryKeyRelative = $arpRegistryKey
            DisplayName         = $productName
            DisplayVersion      = $productVersionRaw   # raw MSI ProductVersion = what Windows writes to registry
            Is64Bit             = $true
        }
        Write-Log "ARP detection derived from MSI properties (no temp install needed)."
    }
    else {
        # The NSIS exe writes the fixed key 7-Zip and the display version (for example 25.01).
        $arpEntry = [pscustomobject]@{
            RegistryKeyRelative = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\7-Zip'
            DisplayName         = $productName
            DisplayVersion      = $displayVersion
            Is64Bit             = $true
        }
        Write-Log "ARP detection for the exe    : fixed 7-Zip key, DisplayVersion $displayVersion"
    }

    Write-Log ""
    Write-Log "ARP DisplayName              : $($arpEntry.DisplayName)"
    Write-Log "ARP DisplayVersion           : $($arpEntry.DisplayVersion)"
    Write-Log "ARP RegistryKey              : $($arpEntry.RegistryKeyRelative)"
    Write-Log "ARP Is64Bit                  : $($arpEntry.Is64Bit)"
    Write-Log ""

    # --- Generate content wrappers ---
    if ($installerType -eq 'MSI') {
        $wrapperContent = New-MsiWrapperContent -MsiFileName $MsiFileName
    }
    else {
        $wrapperContent = New-ExeWrapperContent -InstallerFileName $ExeFileName -InstallArgs "'/S'" `
            -UninstallCommand 'C:\Program Files\7-Zip\Uninstall.exe' -UninstallArgs "'/S'"
    }
    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $wrapperContent.Install `
        -UninstallPs1Content $wrapperContent.Uninstall

    # --- Optional ARM64 variant (Architecture split) ---
    # The x64 payload is an MSI; the vendor ships ARM64 as an exe installer
    # only, so the variant carries its own wrappers and detects on the exe
    # installer's fixed ARP key instead of a ProductCode.
    $deploymentTypes = $null
    $variants = Get-RequestedPackagerVariants
    if ($variants -and $variants.Split -eq 'Architecture') {
        Write-Log ""
        Write-Log "Architecture split requested : staging ARM64 variant"

        $armInfo = Resolve-7ZipArm64ExeUrl
        if (-not $armInfo) { throw "Architecture split requested but the ARM64 exe URL could not be resolved." }

        $expectedDigits = $displayVersion -replace '\.', ''
        if ([string]$armInfo.VerDigits -ne $expectedDigits) {
            throw "ARM64 exe version ($($armInfo.VerDigits)) does not match the staged x64 version ($displayVersion); refusing to ship a mismatched pair."
        }

        $localArmExe = Join-Path $BaseDownloadRoot $ArmExeFileName
        Invoke-DownloadWithRetry -Url $armInfo.Url -OutFile $localArmExe

        $armContentPath = Join-Path $localContentPath "arm64"
        Initialize-Folder -Path $armContentPath
        Copy-Item -LiteralPath $localArmExe -Destination (Join-Path $armContentPath $ArmExeFileName) -Force -ErrorAction Stop
        Write-Log "Copied ARM64 exe to staged   : $armContentPath"

        $armWrappers = New-ExeWrapperContent -InstallerFileName $ArmExeFileName -InstallArgs "'/S'" `
            -UninstallCommand 'C:\Program Files\7-Zip\Uninstall.exe' -UninstallArgs "'/S'"
        Write-ContentWrappers -OutputPath $armContentPath `
            -InstallPs1Content $armWrappers.Install `
            -UninstallPs1Content $armWrappers.Uninstall

        # Both entries are gated: a machine that is neither x64 nor ARM64
        # should install neither variant.
        $deploymentTypes = @(
            @{
                NameSuffix     = 'ARM64'
                ContentSubpath = 'arm64'
                Detection      = @{
                    Type                = 'RegistryKeyValue'
                    RegistryKeyRelative = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\7-Zip'
                    ValueName           = 'DisplayVersion'
                    DisplayName         = $productName
                    DisplayVersion      = $displayVersion
                    Is64Bit             = $true
                }
                Requirements   = @(@{ ConditionId = 'cpu-arch'; Value = 'ARM64' })
            },
            @{
                NameSuffix   = 'x64'
                Requirements = @(@{ ConditionId = 'cpu-arch'; Value = 'x64' })
            }
        )
    }

    # --- Write stage manifest ---
    $publisher = $manufacturer
    if ([string]::IsNullOrWhiteSpace($publisher)) { $publisher = "Igor Pavlov" }

    # One application covering both architectures drops the MSI's
    # "(x64 edition)" (and embedded version) from its name; single-DT runs
    # keep the ProductName so existing site apps keep upgrading in place.
    $appName = if ($deploymentTypes) { "7-Zip" } else { $productName }

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    $manifestData = @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $displayVersion
        InstallerFile   = $(if ($installerType -eq 'MSI') { $MsiFileName } else { $ExeFileName })
        InstallerType   = $installerType
        InstallArgs     = $(if ($installerType -eq 'MSI') { "/qn /norestart" } else { "/S" })
        UninstallArgs   = $(if ($installerType -eq 'MSI') { "/qn /norestart" } else { "/S" })
        RunningProcess  = @("7zFM", "7zG")
        Detection       = @{
            Type                = "RegistryKeyValue"
            RegistryKeyRelative = $arpEntry.RegistryKeyRelative
            ValueName           = "DisplayVersion"
            DisplayName         = $arpEntry.DisplayName
            DisplayVersion      = $arpEntry.DisplayVersion
            Is64Bit             = $arpEntry.Is64Bit
        }
    }
    if ($installerType -eq 'MSI') { $manifestData['ProductCode'] = $productCode }
    if ($deploymentTypes) { $manifestData['DeploymentTypes'] = $deploymentTypes }
    Write-StageManifest -Path $manifestPath -ManifestData $manifestData

    Write-Log ""
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-Package7Zip {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "7-Zip (x64) - PACKAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    # --- Resolve version from local staging ---
    Initialize-Folder -Path $BaseDownloadRoot

    $localMsi = Join-Path $BaseDownloadRoot $MsiFileName
    if (-not (Test-Path -LiteralPath $localMsi)) {
        throw "Local MSI not found - run Stage phase first: $localMsi"
    }

    $props = Get-MsiPropertyMap -MsiPath $localMsi
    if (-not $props -or [string]::IsNullOrWhiteSpace($props["ProductVersion"])) {
        throw "Cannot read ProductVersion from cached MSI."
    }

    $displayVersion   = Get-7ZipDisplayVersion -RawVersion $props["ProductVersion"]
    $localContentPath = Join-Path $BaseDownloadRoot $displayVersion
    $manifestPath     = Join-Path $localContentPath "stage-manifest.json"

    # --- Read manifest ---
    $manifest = Read-StageManifest -Path $manifestPath

    Write-Log "AppName                      : $($manifest.AppName)"
    Write-Log "Publisher                    : $($manifest.Publisher)"
    Write-Log "SoftwareVersion              : $($manifest.SoftwareVersion)"
    Write-Log "Detection Key                : $($manifest.Detection.RegistryKeyRelative)"
    Write-Log "Detection Value              : $($manifest.Detection.DisplayVersion)"
    Write-Log ""

    # --- Network share ---
    if (-not (Test-NetworkShareAccess -Path $FileServerPath)) {
        throw "Network root path not accessible: $FileServerPath"
    }

    $networkContentPath = Get-NetworkContentPath -FileServerPath $FileServerPath -VendorFolder $VendorFolder -AppFolder $AppFolder -Version $manifest.SoftwareVersion -Layout $ContentLayout

    Write-Log "Network content path         : $networkContentPath"
    Write-Log ""

    # --- Copy staged content to network (recursive: a variant split stages
    # its payload in a subfolder) ---
    Sync-StagedContentToNetwork -LocalContentPath $localContentPath -NetworkContentPath $networkContentPath -Manifest $manifest

    # --- ConfigMgr application ---
    New-MECMApplicationFromManifest `
        -Manifest $manifest `
        -SiteCode $SiteCode `
        -Comment $Comment `
        -NetworkContentPath $networkContentPath `
        -EstimatedRuntimeMins $EstimatedRuntimeMins `
        -MaximumRuntimeMins $MaximumRuntimeMins
}


# --- Latest-only mode ---
if ($GetLatestVersionOnly) {
    Enter-VersionQueryMode
    try {
        $ProgressPreference = 'SilentlyContinue'
        Initialize-Folder -Path $BaseDownloadRoot

        $msiUrl = Resolve-7ZipX64MsiUrl -Quiet
        if (-not $msiUrl) { exit 1 }

        $localMsi = Join-Path $BaseDownloadRoot "7zip-x64.msi"
        Invoke-DownloadWithRetry -Url $msiUrl -OutFile $localMsi -Quiet

        $props = Get-MsiPropertyMap -MsiPath $localMsi
        if (-not $props -or [string]::IsNullOrWhiteSpace($props["ProductVersion"])) { exit 1 }

        $normalized = Get-7ZipDisplayVersion -RawVersion $props["ProductVersion"]
        Write-Output $normalized
        exit 0
    }
    catch {
        [Console]::Error.WriteLine("7-Zip GetLatestVersionOnly failed: $($_.Exception.Message)")
        exit 1
    }
}

# --- Main ---
try {
    $startLocation = Get-Location

    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "7-Zip (x64) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "DownloadPageUrl              : $DownloadPageUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-Stage7Zip
    }
    elseif ($PackageOnly) {
        Invoke-Package7Zip
    }
    else {
        Invoke-Stage7Zip
        Invoke-Package7Zip
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-7zip'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
