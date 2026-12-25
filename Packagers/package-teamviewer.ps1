<#
Vendor: TeamViewer
App: TeamViewer (x64)
CMName: TeamViewer
VendorUrl: https://www.teamviewer.com/
CPE: cpe:2.3:a:teamviewer:teamviewer:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://www.teamviewer.com/en-us/whats-new/
DownloadPageUrl: https://www.teamviewer.com/en-us/download/windows/
SecurityAdvisoryUrl: https://www.teamviewer.com/en/trust-center/security-bulletins/
IconSource: Installer
VersionQueryTimeoutSeconds: 300
WsusSupport: Yes
ArpName: TeamViewer | TeamViewer [0-9]*

.SYNOPSIS
    Packages TeamViewer (x64) MSI for ConfigMgr.

.DESCRIPTION
    Downloads the latest TeamViewer x64 MSI ZIP from TeamViewer's static download
    URL, extracts the MSI, stages content to a versioned local folder with ARP
    detection metadata, and creates a ConfigMgr Application with registry-based detection.

    Supports two-phase operation:
      -StageOnly    Download ZIP, extract MSI, derive ARP detection, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

    NOTE: The download URL always serves the current release. The version is read
    from MSI properties after extraction.

    GetLatestVersionOnly downloads the ZIP, extracts version from the MSI, and
    cleans up. No lighter-weight version API is available.

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").
    The PSDrive is assumed to already exist in the session.

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\TeamViewer\TeamViewer\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\TeamViewer).
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase: download ZIP, extract MSI, derive ARP detection
    from MSI properties, generate content wrappers and stage manifest.

.PARAMETER PackageOnly
    Runs only the Package phase: read stage manifest, copy content to network,
    create ConfigMgr application with registry-based detection.

.PARAMETER GetLatestVersionOnly
    Downloads the TeamViewer ZIP, extracts the MSI version, outputs the version
    string, and exits. No ConfigMgr changes are made.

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
$ZipDownloadUrl = "https://download.teamviewer.com/download/version_15x/TeamViewer_MSI64.zip"
$ZipFileName    = "TeamViewer_MSI64.zip"

$VendorFolder = "TeamViewer"
$AppFolder    = "TeamViewer"

$BaseDownloadRoot = Join-Path $DownloadRoot "TeamViewer"

# --- Functions ---


function Get-TeamViewerMsi {
    <#
    .SYNOPSIS
        Downloads and extracts the TeamViewer MSI from the ZIP archive.
        Returns the path to the extracted MSI. The caller holds the lock of
        the _extracted folder until it has read or copied the MSI.
    #>
    param([switch]$Quiet)

    Initialize-Folder -Path $BaseDownloadRoot

    $localZip = Join-Path $BaseDownloadRoot $ZipFileName
    $extractDir = Join-Path $BaseDownloadRoot "_extracted"

    # Download ZIP
    Invoke-CachedDownload -Url $ZipDownloadUrl -OutFile $localZip -Quiet:$Quiet

    # Extract
    if (Test-Path -LiteralPath $extractDir) {
        Remove-Item -LiteralPath $extractDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    Expand-ArchiveBounded -Path $localZip -DestinationPath $extractDir

    # Find MSI inside extracted folder
    $msiFile = Get-ChildItem -Path $extractDir -Filter "*.msi" -Recurse -File | Select-Object -First 1
    if (-not $msiFile) { throw "No MSI found inside TeamViewer ZIP." }

    Write-Log "Extracted MSI                : $($msiFile.FullName)" -Quiet:$Quiet
    return $msiFile.FullName
}


function Get-LatestTeamViewerVersion {
    param([switch]$Quiet)

    Write-Log "TeamViewer ZIP URL           : $ZipDownloadUrl" -Quiet:$Quiet

    # A version check and a Stage run use the same _extracted folder: the second run waits until the first has read the MSI.
    $extractLock = $null
    try {
        $extractLock = Enter-FolderLock -Path (Join-Path $BaseDownloadRoot "_extracted")
        $msiPath = Get-TeamViewerMsi -Quiet:$Quiet
        $props = Get-MsiPropertyMap -MsiPath $msiPath
        $version = $props["ProductVersion"]
        if ([string]::IsNullOrWhiteSpace($version)) { throw "MSI ProductVersion missing." }

        Write-Log "Latest TeamViewer version    : $version" -Quiet:$Quiet
        return $version
    }
    catch {
        Write-Log "Failed to get TeamViewer version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
    finally {
        Exit-FolderLock -Lock $extractLock
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageTeamViewer {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "TeamViewer (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    # --- Download and extract ---
    # A second run (a version check or another Stage run) deletes and writes the same _extracted folder: this run holds the
    # lock of the folder until the MSI is in the staged folder.
    $extractLock = Enter-FolderLock -Path (Join-Path $BaseDownloadRoot "_extracted")
    try {
        $extractedMsiPath = Get-TeamViewerMsi
        $MsiFileName = [System.IO.Path]::GetFileName($extractedMsiPath)

        # --- Extract MSI properties ---
        $props = Get-MsiPropertyMap -MsiPath $extractedMsiPath

        $productName       = $props["ProductName"]
        $productVersionRaw = $props["ProductVersion"]
        $manufacturer      = $props["Manufacturer"]
        $productCode       = $props["ProductCode"]

        if ([string]::IsNullOrWhiteSpace($productVersionRaw)) { throw "MSI ProductVersion missing." }
        if ([string]::IsNullOrWhiteSpace($productCode))       { throw "MSI ProductCode missing." }

        Write-Log "MSI ProductName              : $productName"
        Write-Log "MSI ProductVersion           : $productVersionRaw"
        Write-Log "MSI Manufacturer             : $manufacturer"
        Write-Log "MSI ProductCode              : $productCode"
        Write-Log "MSI FileName                 : $MsiFileName"
        Write-Log ""

        # --- Versioned local content folder ---
        $localContentPath = Join-Path $BaseDownloadRoot $productVersionRaw
        Initialize-Folder -Path $localContentPath

        $stagedMsi = Join-Path $localContentPath $MsiFileName
        if (-not (Test-Path -LiteralPath $stagedMsi)) {
            Copy-Item -LiteralPath $extractedMsiPath -Destination $stagedMsi -Force -ErrorAction Stop
            Write-Log "Copied MSI to staged folder  : $stagedMsi"
        }
        else {
            Write-Log "Staged MSI exists. Skipping copy."
        }
    }
    finally {
        Exit-FolderLock -Lock $extractLock
    }

    # --- Derive ARP detection from MSI properties ---
    $arpRegistryKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\" + $productCode
    Write-Log "ARP detection derived from MSI properties (no temp install needed)."
    Write-Log ""
    Write-Log "ARP RegistryKey              : $arpRegistryKey"
    Write-Log "ARP DisplayVersion           : $productVersionRaw"
    Write-Log ""

    # --- Generate content wrappers ---
    # Post-install the TV MSI can launch TeamViewer.exe in the SYSTEM session
    # under ConfigMgr. Kill it so a SYSTEM-context GUI doesn't end up sitting on
    # the user's desktop (click-to-SYSTEM-shell exposure).
    $wrapperContent = New-MsiWrapperContent `
        -MsiFileName $MsiFileName `
        -PostInstallKillProcesses @('TeamViewer','tv_w32','tv_x64')
    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $wrapperContent.Install `
        -UninstallPs1Content $wrapperContent.Uninstall

    # --- Write stage manifest ---
    $publisher = "TeamViewer"
    $appName = "TeamViewer $productVersionRaw"

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $productVersionRaw
        InstallerFile   = $MsiFileName
        InstallerType   = "MSI"
        InstallArgs     = "/qn /norestart"
        UninstallArgs   = "/qn /norestart"
        ProductCode     = $productCode
        RunningProcess  = @("TeamViewer")
        Detection       = @{
            Type                = "RegistryKeyValue"
            RegistryKeyRelative = $arpRegistryKey
            ValueName           = "DisplayVersion"
            ExpectedValue       = $productVersionRaw
            Is64Bit             = $true
        }
    }

    Write-Log ""
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageTeamViewer {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "TeamViewer (x64) - PACKAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    # --- Resolve version from extracted MSI ---
    Initialize-Folder -Path $BaseDownloadRoot

    # The Package run reads the MSI in the _extracted folder that a version check or a Stage run also deletes and writes.
    $extractLock = Enter-FolderLock -Path (Join-Path $BaseDownloadRoot "_extracted")
    try {
        $extractedMsiPath = Get-TeamViewerMsi
        $props = Get-MsiPropertyMap -MsiPath $extractedMsiPath
    }
    finally {
        Exit-FolderLock -Lock $extractLock
    }
    if (-not $props -or [string]::IsNullOrWhiteSpace($props["ProductVersion"])) {
        throw "Cannot read ProductVersion from cached MSI."
    }

    $productVersion   = $props["ProductVersion"]
    $localContentPath = Join-Path $BaseDownloadRoot $productVersion
    $manifestPath     = Join-Path $localContentPath "stage-manifest.json"

    # --- Read manifest ---
    $manifest = Read-StageManifest -Path $manifestPath

    Write-Log "AppName                      : $($manifest.AppName)"
    Write-Log "Publisher                    : $($manifest.Publisher)"
    Write-Log "SoftwareVersion              : $($manifest.SoftwareVersion)"
    Write-Log "Detection Key                : $($manifest.Detection.RegistryKeyRelative)"
    Write-Log "Detection Value              : $($manifest.Detection.ExpectedValue)"
    Write-Log ""

    # --- Network share ---
    if (-not (Test-NetworkShareAccess -Path $FileServerPath)) {
        throw "Network root path not accessible: $FileServerPath"
    }

    $networkContentPath = Get-NetworkContentPath -FileServerPath $FileServerPath -VendorFolder $VendorFolder -AppFolder $AppFolder -Version $manifest.SoftwareVersion -Layout $ContentLayout

    Write-Log "Network content path         : $networkContentPath"
    Write-Log ""

    # --- Copy staged content to network ---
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
        $v = Get-LatestTeamViewerVersion -Quiet
        if (-not $v) { exit 1 }
        Write-Output $v
        exit 0
    }
    catch {
        exit 1
    }
}

# --- Main ---
try {
    $startLocation = Get-Location

    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "TeamViewer (x64) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "ZipDownloadUrl               : $ZipDownloadUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageTeamViewer
    }
    elseif ($PackageOnly) {
        Invoke-PackageTeamViewer
    }
    else {
        Invoke-StageTeamViewer
        Invoke-PackageTeamViewer
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-teamviewer'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
