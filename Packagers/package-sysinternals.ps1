<#
Vendor: Microsoft
App: Sysinternals Suite
CMName: Sysinternals Suite
VendorUrl: https://learn.microsoft.com/en-us/sysinternals/
CPE: cpe:2.3:a:microsoft:sysinternals:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://learn.microsoft.com/en-us/sysinternals/
DownloadPageUrl: https://learn.microsoft.com/en-us/sysinternals/downloads/
SecurityAdvisoryUrl: https://msrc.microsoft.com/update-guide
IconSource: External
WsusSupport: No (CustomInstall)
ArpName: none

.SYNOPSIS
    Packages Sysinternals Suite for ConfigMgr.

.DESCRIPTION
    Downloads the latest Sysinternals Suite ZIP from Microsoft, stages content to
    a versioned local folder with registry-version detection metadata, and creates
    a ConfigMgr Application.

    Supports two-phase operation:
      -StageOnly    Download ZIP, resolve version from Last-Modified header, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

    Sysinternals Suite is a ZIP archive of standalone tools -- there is no
    traditional installer. The install wrapper extracts the ZIP to
    C:\Program Files\Sysinternals. The uninstall wrapper removes the folder.

    The suite uses date-based versioning (for example 2026.2.4) derived from the
    Last-Modified header on the download ZIP. Individual tools have their own
    independent version numbers.

    NOTE: Each Sysinternals tool shows a EULA dialog on first run. Users can
    suppress this by passing -accepteula to any tool, or an administrator can
    pre-accept by setting registry keys under HKCU:\Software\Sysinternals.

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\Microsoft\Sysinternals Suite\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes. Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes. Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase.

.PARAMETER PackageOnly
    Runs only the Package phase.

.PARAMETER GetLatestVersionOnly
    Queries the Sysinternals download headers for the latest date-based
    version, outputs the version string, and exits. No ConfigMgr changes are made.

.REQUIREMENTS
    - PowerShell 5.1
    - Configuration Manager console installed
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
$ZipDownloadUrl = "https://download.sysinternals.com/files/SysinternalsSuite.zip"
$ZipFileName    = "SysinternalsSuite.zip"
$DetectionRegistryPath = 'HKLM:\SOFTWARE\App Packager\Sysinternals Suite'

$VendorFolder = "Microsoft"
$AppFolder    = "Sysinternals Suite"

$BaseDownloadRoot = Join-Path $DownloadRoot "Sysinternals"

# --- Functions ---


function Get-LatestSysinternalsVersion {
    param([switch]$Quiet)

    Write-Log "ZIP download URL             : $ZipDownloadUrl" -Quiet:$Quiet

    try {
        $headers = (Invoke-QueryCurl --head --silent --show-error $ZipDownloadUrl)
        if ($LASTEXITCODE -ne 0) { throw "Failed to query Sysinternals download headers." }

        $lastModLine = $headers | Where-Object { $_ -match '^Last-Modified:' } | Select-Object -First 1
        if (-not $lastModLine) { throw "No Last-Modified header from Sysinternals download." }

        $lastModValue = ($lastModLine -replace '^Last-Modified:\s*', '').Trim()
        $date = [datetime]::ParseExact(
            $lastModValue,
            'ddd, dd MMM yyyy HH:mm:ss GMT',
            [System.Globalization.CultureInfo]::InvariantCulture
        )
        $version = '{0}.{1}.{2}' -f $date.Year, $date.Month, $date.Day

        Write-Log "Latest Sysinternals version  : $version" -Quiet:$Quiet
        return $version
    }
    catch {
        Write-Log "Failed to get Sysinternals version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageSysinternals {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Sysinternals Suite - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Get latest version ---
    $version = Get-LatestSysinternalsVersion
    if (-not $version) { throw "Could not determine latest Sysinternals version." }

    # --- Download ---
    $localZip = Join-Path $BaseDownloadRoot $ZipFileName

    Write-Log "Download URL                 : $ZipDownloadUrl"
    Write-Log "Local ZIP path               : $localZip"
    Write-Log "Version                      : $version"
    Write-Log ""

    # Always re-download since URL is static (always latest) and we have a new version
    Write-Log "Downloading Sysinternals Suite..."
    Invoke-DownloadWithRetry -Url $ZipDownloadUrl -OutFile $localZip

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath

    # An earlier copy is replaced. The client script extracts this ZIP as SYSTEM, so its entries and its expanded size are
    # read here with the limits of Expand-ArchiveBounded and nothing is written.
    $stagedZip = Join-Path $localContentPath $ZipFileName
    # The new ZIP is read before it replaces the staged one, so a bad download keeps the earlier stage.
    Expand-ArchiveBounded -Path $localZip -DestinationPath (Join-Path $BaseDownloadRoot '_zipcheck') -TestOnly
    Copy-Item -LiteralPath $localZip -Destination $stagedZip -Force -ErrorAction Stop
    Write-Log "Copied ZIP to staged folder  : $stagedZip"

    # --- Generate content wrappers ---
    # Install: extract ZIP to Program Files, no traditional installer
    $installPs1 = @(
        "`$zipPath = Join-Path `$PSScriptRoot '$ZipFileName'"
        "`$installDir = Join-Path `$env:ProgramFiles 'Sysinternals'"
        "try {"
        "    if (-not (Test-Path `$installDir)) { New-Item -Path `$installDir -ItemType Directory -Force -ErrorAction Stop | Out-Null }"
        "    Expand-Archive -Path `$zipPath -DestinationPath `$installDir -Force -ErrorAction Stop"
        "    New-Item -Path '$DetectionRegistryPath' -Force -ErrorAction Stop | Out-Null"
        "    New-ItemProperty -Path '$DetectionRegistryPath' -Name Version -Value '$version' -PropertyType String -Force -ErrorAction Stop | Out-Null"
        "} catch { [Console]::Error.WriteLine(`$_.Exception.Message); exit 1 }"
        "exit 0"
    ) -join "`r`n"

    $uninstallPs1 = @(
        "`$installDir = Join-Path `$env:ProgramFiles 'Sysinternals'"
        "try {"
        "    if (Test-Path `$installDir) { Remove-Item -Path `$installDir -Recurse -Force -ErrorAction Stop }"
        "    if (Test-Path '$DetectionRegistryPath') { Remove-Item -Path '$DetectionRegistryPath' -Recurse -Force -ErrorAction Stop }"
        "} catch { [Console]::Error.WriteLine(`$_.Exception.Message); exit 1 }"
        "exit 0"
    ) -join "`r`n"

    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $installPs1 `
        -UninstallPs1Content $uninstallPs1

    # --- Write stage manifest ---
    $appName   = "Sysinternals Suite $version"
    $publisher = "Microsoft Corporation"

    Write-Log "Detection key                : $DetectionRegistryPath Version >= $version"
    Write-Log ""

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $version
        InstallerFile   = $ZipFileName
        InstallerType   = "EXE"
        InstallArgs     = ""
        UninstallArgs   = ""
        RunningProcess  = @()
        Detection       = @{
            Type                = "RegistryKeyValue"
            RegistryKeyRelative = ($DetectionRegistryPath -replace '^HKLM:\\', '')
            ValueName           = "Version"
            PropertyType        = "Version"
            Operator            = "GreaterEquals"
            ExpectedValue       = $version
            Is64Bit             = $true
        }
    }

    Set-Content -LiteralPath (Join-Path $BaseDownloadRoot "staged-version.txt") -Value $version -Encoding ASCII -ErrorAction Stop

    Write-Log ""
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageSysinternals {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Sysinternals Suite - PACKAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    $versionFile = Join-Path $BaseDownloadRoot "staged-version.txt"
    if (-not (Test-Path -LiteralPath $versionFile)) {
        throw "Version marker not found - run Stage phase first: $versionFile"
    }
    $version = (Get-Content -LiteralPath $versionFile -Raw -ErrorAction Stop).Trim()

    $localContentPath = Join-Path $BaseDownloadRoot $version
    $manifestPath     = Join-Path $localContentPath "stage-manifest.json"

    $manifest = Read-StageManifest -Path $manifestPath

    Write-Log "AppName                      : $($manifest.AppName)"
    Write-Log "Publisher                    : $($manifest.Publisher)"
    Write-Log "SoftwareVersion              : $($manifest.SoftwareVersion)"
    Write-Log ""

    if (-not (Test-NetworkShareAccess -Path $FileServerPath)) {
        throw "Network root path not accessible: $FileServerPath"
    }

    $networkContentPath = Get-NetworkContentPath -FileServerPath $FileServerPath -VendorFolder $VendorFolder -AppFolder $AppFolder -Version $manifest.SoftwareVersion -Layout $ContentLayout

    Write-Log "Network content path         : $networkContentPath"
    Write-Log ""

    Sync-StagedContentToNetwork -LocalContentPath $localContentPath -NetworkContentPath $networkContentPath -Manifest $manifest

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
        $v = Get-LatestSysinternalsVersion -Quiet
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
    Write-Log "Sysinternals Suite Auto-Packager starting"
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
        Invoke-StageSysinternals
    }
    elseif ($PackageOnly) {
        Invoke-PackageSysinternals
    }
    else {
        Invoke-StageSysinternals
        Invoke-PackageSysinternals
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-sysinternals'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
