<#
Vendor: Notepad++ Team
App: Notepad++ (x64)
CMName: Notepad++
VendorUrl: https://notepad-plus-plus.org/
CPE: cpe:2.3:a:notepad-plus-plus:notepad%2b%2b:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://notepad-plus-plus.org/news/
DownloadPageUrl: https://notepad-plus-plus.org/downloads/
IconSource: Installer
SupportsInstallerTypes: EXE, MSI
WsusSupport: Yes
ArpName: Notepad++ (64-bit x64)

.SYNOPSIS
    Packages Notepad++ (x64) for ConfigMgr.

.DESCRIPTION
    Downloads the latest Notepad++ x64 installer from the official GitHub
    releases API, stages content to a versioned local folder with file-based
    detection metadata, and creates a ConfigMgr Application with file-version-based
    detection.
    Detection uses notepad++.exe version >= packaged version in the Program
    Files install path.

    The installer type is a setting of the application (Options > Applications
    > All Applications > Installer Type). EXE is the default: the NSIS installer
    with /S /noUpdater, uninstall.exe /S. MSI stages the x64 MSI of the same
    GitHub release: msiexec /qn /norestart. Detection is the same file version
    for both types.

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
    Content is staged under: <FileServerPath>\Applications\Notepad++\Notepad++\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\NotepadPlusPlus).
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
    Outputs only the latest available Notepad++ version string and exits.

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
$GitHubApiUrl = "https://api.github.com/repos/notepad-plus-plus/notepad-plus-plus/releases?per_page=30"

$VendorFolder = "Notepad++"
$AppFolder    = "Notepad++"

$BaseDownloadRoot = Join-Path $DownloadRoot "NotepadPlusPlus"

# --- Functions ---


function Get-LatestNotepadPlusPlusVersion {
    param([switch]$Quiet, [ValidateSet('EXE', 'MSI')][string]$InstallerType = 'EXE')

    # The EXE (NSIS) and the MSI are both release assets of the same GitHub release.
    $assetPattern = if ($InstallerType -eq 'MSI') { '*Installer.x64.msi' } else { '*Installer.x64.exe' }

    Write-Log "GitHub API URL               : $GitHubApiUrl" -Quiet:$Quiet

    try {
        $json = (Invoke-QueryCurl -L --fail --silent --show-error -A "PowerShell" @(Get-GitHubApiCurlArgs) $GitHubApiUrl) -join ''
        if ($LASTEXITCODE -ne 0) { throw "Failed to fetch GitHub release info: $GitHubApiUrl" }

        $release = Select-GitHubReleaseByAsset -Releases @(ConvertFrom-Json $json) -AssetFilter { $_.name -like $assetPattern }
        $version = Assert-VersionText ($release.tag_name -replace '^v')

        $downloadUrl = $null
        foreach ($asset in $release.assets) {
            if ($asset.name -like $assetPattern) {
                $downloadUrl = $asset.browser_download_url
                break
            }
        }

        if (-not $downloadUrl) {
            throw "Could not find the x64 $InstallerType installer asset in GitHub release."
        }

        Write-Log "Latest Notepad++ version     : $version" -Quiet:$Quiet

        return [PSCustomObject]@{
            Version     = $version
            DownloadUrl = $downloadUrl
            FileName    = [System.IO.Path]::GetFileName($downloadUrl)
        }
    }
    catch {
        Write-Log "Failed to get Notepad++ version: $($_.Exception.Message)" -Level ERROR
        return $null
    }
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageNotepadPlusPlus {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Notepad++ (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # --- Get version ---
    $installerType = Get-RequestedInstallerType
    if (-not $installerType) { $installerType = 'EXE' }
    Write-Log "Installer type               : $installerType"

    $releaseInfo = Get-LatestNotepadPlusPlusVersion -InstallerType $installerType
    if (-not $releaseInfo) { throw "Could not resolve Notepad++ version." }

    $version           = $releaseInfo.Version
    $downloadUrl       = $releaseInfo.DownloadUrl
    $installerFileName = $releaseInfo.FileName

    Write-Log "Version                      : $version"
    Write-Log "Installer filename           : $installerFileName"
    Write-Log ""

    # --- Download ---
    $localExe = Join-Path $BaseDownloadRoot $installerFileName
    Write-Log "Local installer path         : $localExe"

    if (-not (Test-Path -LiteralPath $localExe)) {
        Write-Log "Download URL                 : $downloadUrl"
        Write-Log ""
        Write-Log "Downloading installer..."
        Invoke-DownloadWithRetry -Url $downloadUrl -OutFile $localExe -ExtraCurlArgs @('-A', 'PowerShell')
    }
    else {
        Write-Log "Local installer exists. Skipping download."
    }

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath

    # A folder of this version may hold the installer of the other type from an earlier run. Only the chosen type ships.
    foreach ($stale in @(Get-ChildItem -LiteralPath $localContentPath -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '*Installer*' -and $_.Name -ne $installerFileName })) {
        Remove-Item -LiteralPath $stale.FullName -Force -ErrorAction SilentlyContinue
    }

    $stagedExe = Join-Path $localContentPath $installerFileName
    if (-not (Test-Path -LiteralPath $stagedExe)) {
        Copy-Item -LiteralPath $localExe -Destination $stagedExe -Force -ErrorAction Stop
        Write-Log "Copied EXE to staged folder  : $stagedExe"
    }
    else {
        Write-Log "Staged EXE exists. Skipping copy."
    }

    # --- Generate content wrappers ---
    $msiProductCode = $null
    if ($installerType -eq 'MSI') {
        # Install: kill Notepad++ first, then msiexec /qn /norestart. Uninstall: msiexec /x of the staged MSI.
        $msiProps = Get-MsiPropertyMap -MsiPath $stagedExe
        $msiProductCode = $msiProps['ProductCode']
        if ([string]::IsNullOrWhiteSpace($msiProductCode)) { throw "MSI ProductCode missing: $stagedExe" }
        $msiWrappers = New-MsiWrapperContent -MsiFileName $installerFileName
        $installContent = (
            'Stop-Process -Name "notepad++" -Force -ErrorAction SilentlyContinue',
            $msiWrappers.Install
        ) -join "`r`n"
        $uninstallContent = $msiWrappers.Uninstall
    }
    else {
        # Install: kill Notepad++ process first, then run NSIS silent installer
        $installContent = (
            'Stop-Process -Name "notepad++" -Force -ErrorAction SilentlyContinue',
            ('$exePath = Join-Path $PSScriptRoot ''{0}''' -f $installerFileName),
            '$proc = Start-Process -FilePath $exePath -ArgumentList @(''/S'', ''/noUpdater'') -Wait -PassThru -NoNewWindow',
            'exit $proc.ExitCode'
        ) -join "`r`n"

        # Uninstall: run NSIS uninstaller from install path
        $uninstallContent = (
            '$proc = Start-Process -FilePath ''C:\Program Files\Notepad++\uninstall.exe'' -ArgumentList @(''/S'') -Wait -PassThru -NoNewWindow',
            'exit $proc.ExitCode'
        ) -join "`r`n"
    }

    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $installContent `
        -UninstallPs1Content $uninstallContent

    # --- Write stage manifest ---
    $detectionPath = "{0}\Notepad++" -f $env:ProgramFiles

    $appName   = "Notepad++ (64-bit x64)"
    $publisher = "Don Ho"

    Write-Log ""
    Write-Log "Detection path               : $detectionPath"
    Write-Log "Detection file               : notepad++.exe"
    Write-Log ""

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    $manifestData = @{
        AppName         = $appName
        Publisher       = $publisher
        SoftwareVersion = $version
        InstallerFile   = $installerFileName
        InstallerType   = $installerType
        InstallArgs     = $(if ($installerType -eq 'MSI') { "/qn /norestart" } else { "/S /noUpdater" })
        UninstallArgs   = $(if ($installerType -eq 'MSI') { "/qn /norestart" } else { "/S" })
        RunningProcess  = @("notepad++")
        Detection       = @{
            Type          = "File"
            FilePath      = $detectionPath
            FileName      = "notepad++.exe"
            PropertyType  = "Version"
            Operator      = "GreaterEquals"
            ExpectedValue = $version
            Is64Bit       = $true
        }
    }
    if ($msiProductCode) { $manifestData['ProductCode'] = $msiProductCode }
    Write-StageManifest -Path $manifestPath -ManifestData $manifestData

    # Save version marker for Package phase
    Set-Content -LiteralPath (Join-Path $BaseDownloadRoot "staged-version.txt") -Value $version -Encoding ASCII -ErrorAction Stop

    Write-Log ""
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageNotepadPlusPlus {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "Notepad++ (x64) - PACKAGE phase"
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
        $latestType = Get-RequestedInstallerType
        if (-not $latestType) { $latestType = 'EXE' }
        $info = Get-LatestNotepadPlusPlusVersion -Quiet -InstallerType $latestType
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
    Write-Log "Notepad++ (x64) Auto-Packager starting"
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
        Invoke-StageNotepadPlusPlus
    }
    elseif ($PackageOnly) {
        Invoke-PackageNotepadPlusPlus
    }
    else {
        Invoke-StageNotepadPlusPlus
        Invoke-PackageNotepadPlusPlus
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-notepadplusplus'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
