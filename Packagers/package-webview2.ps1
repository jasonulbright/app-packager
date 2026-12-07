<#
Vendor: Microsoft
App: Microsoft Edge WebView2 Runtime (x64)
CMName: Microsoft Edge WebView2 Runtime
VendorUrl: https://developer.microsoft.com/microsoft-edge/webview2/
CPE: cpe:2.3:a:microsoft:edge_webview2:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://learn.microsoft.com/en-us/microsoft-edge/webview2/release-notes/
DownloadPageUrl: https://developer.microsoft.com/en-us/microsoft-edge/webview2/
SecurityAdvisoryUrl: https://msrc.microsoft.com/update-guide
IconSource: Installer
WsusSupport: Yes
ArpName: Microsoft Edge WebView2 Runtime

.SYNOPSIS
    Packages Microsoft Edge WebView2 Runtime (x64) for ConfigMgr.

.DESCRIPTION
    Downloads the latest WebView2 Runtime x64 standalone installer from the
    official Microsoft link, stages content to a versioned local folder with
    file-based version detection metadata, and creates a ConfigMgr Application
    with file-based detection.
    Detection uses msedgewebview2.exe version in the version-specific
    EdgeWebView\Application path.

    Supports two-phase operation:
      -StageOnly    Download, generate content wrappers, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").
    The PSDrive is assumed to already exist in the session.

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\Microsoft\WebView2\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\WebView2).
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase: download installer, generate content wrappers
    and stage manifest.

.PARAMETER PackageOnly
    Runs only the Package phase: read stage manifest, copy content to network,
    create ConfigMgr application with file-based detection.

.PARAMETER GetLatestVersionOnly
    Outputs only the latest available WebView2 version string and exits.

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
$WebView2ExeUrl  = "https://go.microsoft.com/fwlink/?linkid=2124701"
$EdgeVersionUrl  = "https://edgeupdates.microsoft.com/api/products?view=enterprise"

$VendorFolder = "Microsoft"
$AppFolder    = "WebView2"
$ExeFileName  = "MicrosoftEdgeWebView2RuntimeInstallerX64.exe"

$BaseDownloadRoot = Join-Path $DownloadRoot "WebView2"

# --- Functions ---


function Get-LatestWebView2Version {
    param([switch]$Quiet)

    Write-Log "WebView2 version API         : $EdgeVersionUrl" -Quiet:$Quiet

    try {
        $json = (Invoke-QueryCurl -L --fail --silent --show-error $EdgeVersionUrl) -join ''
        if ($LASTEXITCODE -ne 0) { throw "Failed to fetch version info: $EdgeVersionUrl" }

        $response = ConvertFrom-Json $json
        $stableChannel = $response | Where-Object { $_.Product -eq "Stable" }
        $latestVersion = $stableChannel.Releases |
            Where-Object { $_.Platform -eq "Windows" -and $_.Architecture -eq "x64" } |
            Sort-Object { [version]$_.ProductVersion } -Descending |
            Select-Object -First 1 -ExpandProperty ProductVersion

        if (-not $latestVersion) {
            throw "Could not determine latest WebView2 version."
        }

        Write-Log "Latest WebView2 version      : $latestVersion" -Quiet:$Quiet
        return $latestVersion
    }
    catch {
        Write-Log "Failed to get WebView2 version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageWebView2 {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "WebView2 Runtime (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Get version ---
    $version = Get-LatestWebView2Version
    if (-not $version) { throw "Could not resolve WebView2 version." }

    Write-Log "Version                      : $version"
    Write-Log "Installer filename           : $ExeFileName"
    Write-Log ""

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath

    # --- Download ---
    # The evergreen URL always serves the current release under one file
    # name, so the download lands in the versioned folder; a shared cache
    # would stage an older release under the new version.
    $stagedExe = Join-Path $localContentPath $ExeFileName
    Write-Log "Staged installer path        : $stagedExe"

    if (-not (Test-Path -LiteralPath $stagedExe)) {
        Write-Log "Download URL                 : $WebView2ExeUrl"
        Write-Log ""
        Write-Log "Downloading installer..."
        Invoke-DownloadWithRetry -Url $WebView2ExeUrl -OutFile $stagedExe
    }
    else {
        Write-Log "Staged installer exists. Skipping download."
    }

    # --- Generate content wrappers ---
    $installContent = (
        ('$exePath = Join-Path $PSScriptRoot ''{0}''' -f $ExeFileName),
        '$proc = Start-Process -FilePath $exePath -ArgumentList @(''/silent'', ''/install'') -Wait -PassThru -NoNewWindow',
        'exit $proc.ExitCode'
    ) -join "`r`n"

    $uninstallContent = (
        ('$exePath = Join-Path $PSScriptRoot ''{0}''' -f $ExeFileName),
        '$proc = Start-Process -FilePath $exePath -ArgumentList @(''/silent'', ''/uninstall'') -Wait -PassThru -NoNewWindow',
        'exit $proc.ExitCode'
    ) -join "`r`n"

    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $installContent `
        -UninstallPs1Content $uninstallContent

    # --- Write stage manifest ---
    # WebView2 ARP key is stable (not version-specific) - use registry detection
    # instead of file detection in versioned folder path
    $arpRegistryKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Microsoft EdgeWebView"

    $appName   = "Microsoft Edge WebView2 Runtime"
    $publisher = "Microsoft Corporation"

    Write-Log ""
    Write-Log "ARP Registry Key             : $arpRegistryKey"
    Write-Log ""

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $version
        InstallerFile   = $ExeFileName
        InstallerType   = "EXE"
        InstallArgs     = "/silent /install"
        UninstallArgs   = "/silent /uninstall"
        RunningProcess  = @()
        Detection       = @{
            Type                = "RegistryKeyValue"
            RegistryKeyRelative = $arpRegistryKey
            ValueName           = "DisplayVersion"
            PropertyType        = "Version"
            ExpectedValue       = $version
            Operator            = "GreaterEquals"
            Is64Bit             = $false
        }
    }

    # Save version marker for Package phase
    Set-Content -LiteralPath (Join-Path $BaseDownloadRoot "staged-version.txt") -Value $version -Encoding ASCII -ErrorAction Stop

    Write-Log ""
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageWebView2 {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "WebView2 Runtime (x64) - PACKAGE phase"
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
    Write-Log "Detection Path               : $($manifest.Detection.FilePath)"
    Write-Log "Detection File               : $($manifest.Detection.FileName)"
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
        $v = Get-LatestWebView2Version -Quiet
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
    Write-Log "WebView2 Runtime (x64) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "EdgeVersionUrl               : $EdgeVersionUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageWebView2
    }
    elseif ($PackageOnly) {
        Invoke-PackageWebView2
    }
    else {
        Invoke-StageWebView2
        Invoke-PackageWebView2
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-webview2'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
