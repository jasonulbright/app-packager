<#
Vendor: The Vim Project
App: Vim
CMName: Vim
VendorUrl: https://www.vim.org/
CPE: cpe:2.3:a:vim:vim:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://github.com/vim/vim-win32-installer/releases
DownloadPageUrl: https://github.com/vim/vim-win32-installer/releases
IconSource: Installer
WsusSupport: No (DetectionNotMappable)
ArpName: Vim [0-9]*

.SYNOPSIS
    Packages Vim/gVim (x64) for ConfigMgr.

.DESCRIPTION
    Downloads the latest gVim x64 installer from GitHub releases, stages content
    to a versioned local folder with ARP-based detection metadata, and creates
    a ConfigMgr Application.

    Supports two-phase operation:
      -StageOnly    Download, generate content wrappers, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

    The version is resolved from the GitHub releases API for the
    vim/vim-win32-installer repository.

    The ARP key uses the major.minor format (for example, "Vim 9.2") which remains
    stable across patch updates, making it reliable for ConfigMgr detection.

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\Vim\Vim (x64)\<Version>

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
    Queries the GitHub releases API for the latest gVim version, outputs the
    version string, and exits. No ConfigMgr changes are made.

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
$GitHubApiUrl = "https://api.github.com/repos/vim/vim-win32-installer/releases?per_page=30"

$VendorFolder = "Vim"
$AppFolder    = "Vim (x64)"

$BaseDownloadRoot = Join-Path $DownloadRoot "Vim"

# --- Functions ---


function Get-LatestVimVersion {
    param([switch]$Quiet)

    Write-Log "GitHub releases API          : $GitHubApiUrl" -Quiet:$Quiet

    try {
        $json = (Invoke-QueryCurl -L --fail --silent --show-error @(Get-GitHubApiCurlArgs) $GitHubApiUrl) -join ''
        if ($LASTEXITCODE -ne 0) { throw "Failed to query GitHub releases API." }

        $release = Select-GitHubReleaseByAsset -Releases @(ConvertFrom-Json $json) -AssetFilter { $_.name -like "gvim_*_x64.exe" }
        $version = Assert-VersionText ($release.tag_name -replace '^v', '')

        if ([string]::IsNullOrWhiteSpace($version)) {
            throw "Could not parse version from GitHub release tag."
        }

        # Find the x64 gVim EXE asset
        $asset = $release.assets | Where-Object { $_.name -like "gvim_*_x64.exe" } | Select-Object -First 1
        if (-not $asset) {
            throw "Could not find gvim_*_x64.exe in release assets."
        }

        Write-Log "Latest Vim version           : $version" -Quiet:$Quiet

        return [PSCustomObject]@{
            Version     = $version
            FileName    = $asset.name
            DownloadUrl = $asset.browser_download_url
        }
    }
    catch {
        Write-Log "Failed to get Vim version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageVim {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Vim (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Get latest version ---
    $versionInfo = Get-LatestVimVersion
    if (-not $versionInfo) { throw "Could not determine latest Vim version." }

    $version          = $versionInfo.Version
    $installerFileName = $versionInfo.FileName
    $downloadUrl      = $versionInfo.DownloadUrl

    Write-Log "Download URL                 : $downloadUrl"
    Write-Log "Version                      : $version"
    Write-Log ""

    # --- Download ---
    $localExe = Join-Path $BaseDownloadRoot $installerFileName
    Write-Log "Local installer path         : $localExe"

    if (-not (Test-Path -LiteralPath $localExe)) {
        Write-Log "Downloading gVim..."
        Invoke-DownloadWithRetry -Url $downloadUrl -OutFile $localExe
    }
    else {
        Write-Log "Local installer exists. Skipping download."
    }

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath

    $stagedExe = Join-Path $localContentPath $installerFileName
    if (-not (Test-Path -LiteralPath $stagedExe)) {
        Copy-Item -LiteralPath $localExe -Destination $stagedExe -Force -ErrorAction Stop
        Write-Log "Copied EXE to staged folder  : $stagedExe"
    }
    else {
        Write-Log "Staged EXE exists. Skipping copy."
    }

    # --- Generate content wrappers ---
    # NSIS installer: /S for silent (must be uppercase). Without /allusers the
    # installer aborts with exit code 666660 when no install scope is chosen.
    $wrapperContent = New-ExeWrapperContent `
        -InstallerFileName $installerFileName `
        -InstallArgs "'/S','/allusers'" `
        -UninstallCommand "placeholder" `
        -UninstallArgs "'/S','/allusers'"

    # The ARP key is named "Vim" and its UninstallString names the uninstaller
    # in the install folder the installer chose.
    $uninstallPs1 = @(
        "`$cmd = `$null"
        "foreach (`$root in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Vim', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Vim') {"
        "    if (Test-Path -LiteralPath `$root) { `$cmd = (Get-ItemProperty -LiteralPath `$root).UninstallString; if (`$cmd) { break } }"
        "}"
        "if (-not `$cmd) { Write-Error 'Vim uninstall entry not found.'; exit 1 }"
        "if (`$cmd -match '^`"([^`"]+)`"') { `$uninstaller = `$matches[1] } else { `$uninstaller = `$cmd.Trim() }"
        "if (-not (Test-Path -LiteralPath `$uninstaller)) { Write-Error 'Vim uninstaller not found.'; exit 1 }"
        "`$proc = Start-Process -FilePath `$uninstaller -ArgumentList @('/S', '/allusers') -Wait -PassThru -NoNewWindow"
        "exit `$proc.ExitCode"
    ) -join "`r`n"
    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $wrapperContent.Install `
        -UninstallPs1Content $uninstallPs1

    # --- Write stage manifest ---
    $versionParts = $version.Split('.')
    $majorMinor = "{0}.{1}" -f $versionParts[0], $versionParts[1]
    # The 9.2 installer names its uninstall key "Vim" without the major.minor
    # suffix; only DisplayName ("Vim 9.2 (x64)") and DisplayVersion carry it.
    $arpRegistryKey = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Vim"

    $appName   = "Vim $majorMinor (x64)"
    $publisher = "The Vim Project"

    Write-Log "ARP Registry Key             : $arpRegistryKey"
    Write-Log ""

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $version
        InstallerFile   = $installerFileName
        InstallerType   = "EXE"
        InstallArgs     = "/S /allusers"
        UninstallArgs   = "/S /allusers"
        RunningProcess  = @("gvim", "vim")
        Detection       = @{
            Type                = "RegistryKeyValue"
            RegistryKeyRelative = $arpRegistryKey
            ValueName           = "DisplayVersion"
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

function Invoke-PackageVim {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Vim (x64) - PACKAGE phase"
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
        $info = Get-LatestVimVersion -Quiet
        if (-not $info) { exit 1 }
        Write-Output $info.Version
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
    Write-Log "Vim (x64) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "GitHubApiUrl                 : $GitHubApiUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageVim
    }
    elseif ($PackageOnly) {
        Invoke-PackageVim
    }
    else {
        Invoke-StageVim
        Invoke-PackageVim
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-vim'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
