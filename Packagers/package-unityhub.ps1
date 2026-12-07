<#
Vendor: Unity Technologies
App: Unity Hub
CMName: Unity Hub
VendorUrl: https://unity.com/
CPE: cpe:2.3:a:unity:unity_hub:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://unity.com/unity-hub/release-notes
DownloadPageUrl: https://unity.com/download
IconSource: External
UpdateCadenceDays: 60
WsusSupport: No (InstallerTypeUnsupported|CustomInstall)
ArpName: Unity Hub*

.SYNOPSIS
    Packages Unity Hub (x64) MSIX for ConfigMgr.

.DESCRIPTION
    Resolves the current Unity Hub version from the vendor update feed at
    public-cdn.cloud.unity3d.com, downloads the vendor MSIX, checks its identity
    and signature, stages content to a versioned local folder, and creates a
    ConfigMgr Application that provisions the package for every user
    (Add-AppxProvisionedPackage) with script detection.

    The package needs Windows 10 build 19043 or later. The Hub updates itself
    through the .appinstaller file inside the package. This package does not
    remove Unity Hub 3. The uninstall of Unity Hub 3 deletes its whole
    installation folder, with anything else stored there
    (https://docs.unity.com/en-us/hub/install-hub-win-mac).

    Supports two-phase operation:
      -StageOnly    Download, verify identity and signature, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

    Unity Hub is a launcher: Unity Editor versions are downloaded separately by
    the signed-in user and are subject to Unity's own licensing terms.

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").
    The PSDrive is assumed to already exist in the session.

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\Unity Technologies\Unity Hub\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\UnityHub).
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase: download the package, check it, generate content
    wrappers and the stage manifest.

.PARAMETER PackageOnly
    Runs only the Package phase: read stage manifest, copy content to network,
    create ConfigMgr application with script detection.

.PARAMETER GetLatestVersionOnly
    Outputs only the latest available Unity Hub version string and exits.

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
$HubCdnRoot      = "https://public-cdn.cloud.unity3d.com/hub/prod/"
$LatestYmlUrl    = $HubCdnRoot + "latest.yml"
$PackageIdentity = "UnityTechnologies.UnityHub"
$SignerName      = "Unity Technologies SF"

$VendorFolder = "Unity Technologies"
$AppFolder    = "Unity Hub"

$BaseDownloadRoot = Join-Path $DownloadRoot "UnityHub"

# --- Functions ---


function Get-LatestUnityHubRelease {
    <#
    .SYNOPSIS
        Returns the current Unity Hub version and the address of its x64 MSIX.
    .DESCRIPTION
        The version is the version line of the update feed. The files that the
        feed lists are update programs of Unity Hub 3 that fail for the system
        account, so the MSIX address is built from the version.
    #>
    param([switch]$Quiet)

    Write-Log "Unity Hub update feed        : $LatestYmlUrl" -Quiet:$Quiet

    try {
        $lines = Invoke-QueryCurl -L --fail --silent --show-error $LatestYmlUrl
        if ($LASTEXITCODE -ne 0) { throw "Failed to fetch Unity Hub update feed: $LatestYmlUrl" }

        $verMatch = [regex]::Match(($lines -join "`n"), '(?m)^version:\s*(?<ver>\d+(\.\d+)+)\s*$')
        if (-not $verMatch.Success) { throw "Could not parse a version from the Unity Hub update feed." }
        $version = $verMatch.Groups['ver'].Value

        Write-Log "Latest Unity Hub version     : $version" -Quiet:$Quiet

        $fileName = "UnityHubSetup-$version-x64.msix"
        return [pscustomobject]@{
            Version     = $version
            FileName    = $fileName
            DownloadUrl = "$HubCdnRoot$version/$fileName"
        }
    }
    catch {
        Write-Log "Failed to get Unity Hub version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


function Get-VerifiedUnityHubPackage {
    <#
    .SYNOPSIS
        Checks the identity and the signature of the MSIX and returns what the
        wrappers and the detection need.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Version
    )

    $identity = (Get-MsixManifestDocument -Path $Path).Package.Identity
    if ([string]$identity.Name -ne $PackageIdentity) {
        throw "MSIX identity is '$($identity.Name)' but '$PackageIdentity' was expected; refusing to stage an unexpected package."
    }
    if ([string]$identity.ProcessorArchitecture -ne 'x64') {
        throw "MSIX architecture is '$($identity.ProcessorArchitecture)' but x64 was expected."
    }
    if (-not ([string]$identity.Version).StartsWith("$Version.")) {
        throw "MSIX identity version '$($identity.Version)' does not match the feed version '$Version'."
    }

    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    $subject = if ($signature.SignerCertificate) { [string]$signature.SignerCertificate.Subject } else { '' }
    if ($signature.Status -ne 'Valid' -or $subject -notmatch ('^CN=' + [regex]::Escape($SignerName) + '(,|$)')) {
        throw "The package signature is not a valid $SignerName signature (status: $($signature.Status), signer: $subject)."
    }

    return [pscustomobject]@{
        IdentityVersion = [string]$identity.Version
        PublisherId     = Get-MsixPublisherId -Publisher ([string]$identity.Publisher)
        Thumbprint      = [string]$signature.SignerCertificate.Thumbprint
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageUnityHub {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Unity Hub (x64 MSIX) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Get version ---
    $release = Get-LatestUnityHubRelease
    if (-not $release) { throw "Could not resolve Unity Hub version." }

    $version  = $release.Version
    $fileName = $release.FileName

    Write-Log "Version                      : $version"
    Write-Log "Package filename             : $fileName"
    Write-Log ""

    # --- Download ---
    $localMsix = Join-Path $BaseDownloadRoot $fileName
    if (-not (Test-Path -LiteralPath $localMsix)) {
        Write-Log "Download URL                 : $($release.DownloadUrl)"
        Write-Log "Downloading MSIX..."
        Invoke-DownloadWithRetry -Url $release.DownloadUrl -OutFile $localMsix
    }
    else {
        Write-Log "Local MSIX exists. Skipping download."
    }

    # --- Identity and signature ---
    $package = Get-VerifiedUnityHubPackage -Path $localMsix -Version $version

    Write-Log "MSIX identity version        : $($package.IdentityVersion)"
    Write-Log "MSIX publisher id            : $($package.PublisherId)"
    Write-Log "MSIX signer thumbprint       : $($package.Thumbprint)"
    Write-Log ""

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath
    Copy-Item -LiteralPath $localMsix -Destination (Join-Path $localContentPath $fileName) -Force -ErrorAction Stop

    # --- Content wrappers ---
    $wrappers = New-MsixWrapperContent -MsixFileName $fileName -SignatureSha1 $package.Thumbprint -PublisherId $package.PublisherId
    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $wrappers.Install `
        -UninstallPs1Content $wrappers.Uninstall

    # --- Write stage manifest ---
    Remove-EarlierStageInstaller -ContentPath $localContentPath -InstallerFile $fileName
    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = "Unity Hub"
        Publisher       = "Unity Technologies"
        SoftwareVersion = $version
        InstallerFile   = $fileName
        InstallerType   = "MSIX"
        InstallArgs     = ""
        UninstallArgs   = ""
        RunningProcess  = @("Unity Hub")
        Detection       = @{
            Type           = "Script"
            ScriptLanguage = "PowerShell"
            ScriptText     = (New-MsixDetectionScript -PackageIdentity $PackageIdentity -PublisherId $package.PublisherId -MinimumVersion $package.IdentityVersion)
        }
    }

    # Save version marker for Package phase
    Set-Content -LiteralPath (Join-Path $BaseDownloadRoot "staged-version.txt") -Value $version -Encoding ASCII -ErrorAction Stop

    Write-Log ""
    Write-Log "Detection                    : provisioned $PackageIdentity version $($package.IdentityVersion) or newer"
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageUnityHub {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Unity Hub (x64 MSIX) - PACKAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    # --- Resolve version from local staging ---
    Initialize-Folder -Path $BaseDownloadRoot

    $versionFile = Join-Path $BaseDownloadRoot "staged-version.txt"
    if (-not (Test-Path -LiteralPath $versionFile)) {
        throw "Version marker not found - run Stage phase first: $versionFile"
    }
    $version = (Get-Content -LiteralPath $versionFile -Raw -ErrorAction Stop).Trim()

    $localContentPath = Join-Path $BaseDownloadRoot $version
    $manifestPath     = Join-Path $localContentPath "stage-manifest.json"

    # --- Read manifest ---
    $manifest = Read-StageManifest -Path $manifestPath

    Write-Log "AppName                      : $($manifest.AppName)"
    Write-Log "Publisher                    : $($manifest.Publisher)"
    Write-Log "SoftwareVersion              : $($manifest.SoftwareVersion)"
    Write-Log "Detection type               : $($manifest.Detection.Type)"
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
        $info = Get-LatestUnityHubRelease -Quiet
        if (-not $info) { exit 1 }
        Write-Output $info.Version
        exit 0
    }
    catch {
        [Console]::Error.WriteLine("Unity Hub GetLatestVersionOnly failed: $($_.Exception.Message)")
        exit 1
    }
}

# --- Main ---
try {
    $startLocation = Get-Location

    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Unity Hub (x64 MSIX) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "LatestYmlUrl                 : $LatestYmlUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageUnityHub
    }
    elseif ($PackageOnly) {
        Invoke-PackageUnityHub
    }
    else {
        Invoke-StageUnityHub
        Invoke-PackageUnityHub
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-unityhub'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
