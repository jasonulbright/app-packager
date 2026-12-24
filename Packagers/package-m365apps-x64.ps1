<#
Vendor: Microsoft
App: M365 Apps for Enterprise (x64)
CMName: M365 Apps for Enterprise
VendorUrl: https://www.microsoft.com/microsoft-365
CPE: cpe:2.3:a:microsoft:365_apps:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://learn.microsoft.com/en-us/officeupdates/update-history-microsoft365-apps-by-date
DownloadPageUrl: https://www.microsoft.com/en-us/microsoft-365
SecurityAdvisoryUrl: https://msrc.microsoft.com/update-guide
IconSource: External
VersionQueryTimeoutSeconds: 120
SupportsVariants: Network
WsusSupport: No (InstallerTypeUnsupported)
ArpName: Microsoft 365 Apps for enterprise - *

.SYNOPSIS
    Packages M365 Apps for Enterprise (x64) for ConfigMgr using the Office Deployment Tool.

.DESCRIPTION
    Downloads the latest Office Deployment Tool, uses it to download the offline
    source files for M365 Apps for Enterprise (x64) from the configured update
    channel (Monthly Enterprise or Current), stages content to a versioned local folder with file-based detection
    metadata, and creates a ConfigMgr Application.

    Detection uses WINWORD.EXE file version >= packaged version in the
    Program Files install path.

    Supports two-phase operation:
      -StageOnly    Download ODT + Office source, generate wrappers + manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase.

.PARAMETER PackageOnly
    Runs only the Package phase.

.PARAMETER GetLatestVersionOnly
    Outputs only the latest available version string and exits.

.REQUIREMENTS
    - PowerShell 5.1
    - Configuration Manager console installed (Package phase)
    - Write access to FileServerPath (Package phase)
    - Internet access (Stage phase)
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
    [ValidateSet('MonthlyEnterprise','Current')]
    [string]$M365Channel = "MonthlyEnterprise",
    [ValidateSet('Managed','Online')]
    [string]$M365DeployMode = "Managed",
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

# --- Imported configuration.xml ---
# A file imported in Options sets the channel and the deploy mode. The packager still sets the edition,
# the version, the source path and the silent display, and keeps its own detection.
$UserConfigPath = ''
try {
    $UserConfigPath = Get-OdtUserConfigPath -Preferences (Get-PackagerPreferences)
    if ($UserConfigPath) {
        $userConfigInfo = Get-OdtUserConfigInfo -Text ([System.IO.File]::ReadAllText($UserConfigPath, [System.Text.Encoding]::UTF8))
        if ($userConfigInfo.Channel) { $M365Channel = $userConfigInfo.Channel }
        $M365DeployMode = $userConfigInfo.DeployMode
        Write-Log "Imported configuration.xml   : $UserConfigPath (channel $M365Channel, deploy mode $M365DeployMode)"
    }
}
catch {
    # Only a stage needs the file. Check Latest and Package run without it.
    if ($StageOnly -or -not ($GetLatestVersionOnly -or $PackageOnly)) { Write-Log ("The imported configuration.xml cannot be used: {0}" -f $_.Exception.Message) -Level ERROR; exit 1 }
    $UserConfigPath = ''
}

# --- Configuration ---
# Channel resolution from preference
$ChannelMap = @{
    'MonthlyEnterprise' = @{ Guid = '55336b82-a18d-4dd6-b5f6-9e5095c314a6'; Name = 'MonthlyEnterprise'; Display = 'Monthly Enterprise Channel'; Tag = 'MEC' }
    'Current'           = @{ Guid = '492350f6-3a01-4f97-b9c0-c7c6ddf67d60'; Name = 'Current';           Display = 'Current Channel';              Tag = 'CC' }
}
$ch = $ChannelMap[$M365Channel]
if (-not $ch) { Write-Log "Invalid M365Channel: $M365Channel" -Level ERROR; exit 1 }
$ChannelGuid     = $ch.Guid
$ChannelName     = $ch.Name
$ProductId       = "O365ProPlusRetail"
$Architecture    = "64"
$CdnBaseUrl      = "https://officecdn.microsoft.com/pr/$ChannelGuid/Office/Data"
$CdnCabUrl       = "$CdnBaseUrl/v64.cab"
$OdtSetupUrl     = "https://officecdn.microsoft.com/pr/wsus/setup.exe"

$VendorFolder    = "Microsoft"
$AppFolder       = "M365 Apps for Enterprise (x64) [$($ch.Tag)]"
$BaseDownloadRoot = Join-Path $DownloadRoot "M365Apps-x64-$($ch.Tag)"

$DetectionExe    = "WINWORD.EXE"
$DetectionPath   = "{0}\Microsoft Office\root\Office16" -f $env:ProgramFiles
$ProductIds      = @($ProductId)

# --- Functions ---


function Get-M365VersionFromCdn {
    <#
    .SYNOPSIS
        Queries the Office CDN for the current channel version.
    #>
    param([switch]$Quiet)

    Write-Log "CDN cab URL                  : $CdnCabUrl" -Quiet:$Quiet

    $cdnLock = $null
    try {
        $tempDir = Join-Path $BaseDownloadRoot "_cdntemp"
        # Two runs of this packager use the same folder: the second waits for the first.
        $cdnLock = Enter-FolderLock -Path $tempDir
        Initialize-Folder -Path $tempDir

        $cabPath = Join-Path $tempDir "v$Architecture.cab"
        Invoke-DownloadWithRetry -Url $CdnCabUrl -OutFile $cabPath -Quiet:$Quiet

        # Extract VersionDescriptor.xml from the cab
        $expandRun = Invoke-BoundedProcess -FilePath (Join-Path $env:SystemRoot 'System32\expand.exe') -ArgumentList @($cabPath, '-F:VersionDescriptor.xml', $tempDir) -TimeoutSec 120
        $expandOut = ($expandRun.StdOut + $expandRun.StdErr).Trim()
        $vdPath = Join-Path $tempDir "VersionDescriptor.xml"
        if (-not (Test-Path -LiteralPath $vdPath)) {
            throw "VersionDescriptor.xml not found in cab file. expand.exe output: $expandOut"
        }

        if ((Get-Item -LiteralPath $vdPath).Length -gt 1048576) { throw 'VersionDescriptor.xml is larger than 1 MB.' }
        $vdXml = ConvertTo-SafeXml -Text (Get-Content -LiteralPath $vdPath -Raw -ErrorAction Stop)
        $version = $vdXml.Version.Available.I640Version
        if ([string]::IsNullOrWhiteSpace($version)) {
            throw "Build version not found in VersionDescriptor.xml."
        }

        Write-Log "CDN version        : $version" -Quiet:$Quiet

        return $version
    }
    catch {
        Write-Log "Failed to get M365 version from CDN: $($_.Exception.Message)" -Level ERROR
        return $null
    }
    finally {
        # The cab and the XML are removed on a failure too.
        # Only the run that holds the lock removes the folder; a run whose wait ended must not delete the files of the other run.
        if ($tempDir -and $cdnLock) { Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
        Exit-FolderLock -Lock $cdnLock
    }
}


function Get-OdtSetupExe {
    <#
    .SYNOPSIS
        Downloads the Office Deployment Tool setup.exe from the Office CDN.
    #>

    $setupExe = Join-Path $BaseDownloadRoot "setup.exe"

    Write-Log "ODT setup.exe URL            : $OdtSetupUrl"
    Write-Log "Downloading ODT setup.exe..."
    # The Office Deployment Tool runs with the rights of the operator here and as SYSTEM on every client: only a file that
    # Microsoft signed is used.
    Invoke-DownloadWithRetry -Url $OdtSetupUrl -OutFile $setupExe -ExpectedSigner 'Microsoft Corporation' -RequireSigned

    if (-not (Test-Path -LiteralPath $setupExe)) {
        throw "ODT setup.exe download failed: $setupExe"
    }

    Write-Log "ODT setup.exe downloaded     : $setupExe"
    return $setupExe
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageM365Apps {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "M365 Apps for Enterprise (x64) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    Initialize-Folder -Path $BaseDownloadRoot

    # Network split: one application carrying both modes - the Online
    # (CDN) deployment type gated to VPN, the Managed (precached) one as
    # the unconditional on-site fallback. The Managed payload stages at
    # the content root; Online staging follows below.
    $variants = Get-RequestedPackagerVariants
    $networkSplit = ($variants -and $variants.Split -eq 'Network')
    $isOnline = ($M365DeployMode -eq 'Online') -and -not $networkSplit
    Write-Log "Deploy mode                  : $M365DeployMode"
    if ($networkSplit) {
        Write-Log "Network split requested      : staging Managed (root) + Online (online\) payloads"
        if ($M365DeployMode -eq 'Online') {
            Write-Log "M365DeployMode 'Online' ignored: the network split stages both modes." -Level WARN
        }
    }

    # --- Load preferences ---
    $prefs = Get-PackagerPreferences
    $companyName = if ($prefs -and $prefs.CompanyName) { $prefs.CompanyName } else { $null }
    $excludeApps = if ($prefs -and $null -ne $prefs.M365ExcludeApps) { @($prefs.M365ExcludeApps) } else { @('Groove','Lync','OneDrive','Teams') }
    $odtOptions = Get-OdtGeneratedOption -Preferences $prefs

    if ($isOnline) {
        # -- Online mode: CDN-direct, no source download, no version pin --
        $version = "Latest"
        Write-Log "Version                      : Latest (CDN-direct, no precache)"
        Write-Log ""

        $localContentPath = Join-Path $BaseDownloadRoot $version  # CDN mode: version is 'Latest'
        Initialize-Folder -Path $localContentPath

        # Download ODT setup.exe only
        $setupExe = Get-OdtSetupExe
        $contentSetupExe = Join-Path $localContentPath "setup.exe"
        Copy-Item -LiteralPath $setupExe -Destination $contentSetupExe -Force -ErrorAction Stop
        [void](Assert-InstallerTrust -Path $contentSetupExe -ExpectedSigner 'Microsoft Corporation' -RequireSigned)
        Write-Log "Copied setup.exe to content  : $contentSetupExe"

        # Install XML: no SourcePath, no Version - pulls latest from CDN
        $installXmlPath = Join-Path $localContentPath "install.xml"
        $installXml = New-OdtConfigXml -OfficeClientEdition $Architecture -ProductIds $ProductIds -Channel $ChannelName -CompanyName $companyName -ExcludeApps $excludeApps -UserConfigPath $UserConfigPath @odtOptions
        Set-Content -LiteralPath $installXmlPath -Value $installXml -Encoding ASCII -ErrorAction Stop
        Write-Log "Written install.xml          : $installXmlPath (online, no version pin)"

        # Detection: existence only - WSUS/CDN handles updates
        $detection = @{
            Type         = "File"
            FilePath     = $DetectionPath
            FileName     = $DetectionExe
            PropertyType = "Existence"
            Is64Bit      = $true
        }

        $appName = "M365 Apps for Enterprise (x64) ($($ch.Tag))"
    }
    else {
        # -- Managed mode: pin version, precache source --
        $version = Get-M365VersionFromCdn
        if (-not $version) { throw "Could not determine M365 version from CDN." }

        Write-Log "Version                      : $version"
        Write-Log ""

        $localContentPath = Join-Path $BaseDownloadRoot $version
        Initialize-Folder -Path $localContentPath

        # Download ODT
        $setupExe = Get-OdtSetupExe

        # Download config - includes SourcePath for offline caching
        $downloadXmlPath = Join-Path $BaseDownloadRoot "download.xml"
        $downloadXml = New-OdtConfigXml -OfficeClientEdition $Architecture -Version $version -ProductIds $ProductIds -SourcePath $localContentPath -Channel $ChannelName -CompanyName $companyName -ExcludeApps $excludeApps -UserConfigPath $UserConfigPath @odtOptions
        Set-Content -LiteralPath $downloadXmlPath -Value $downloadXml -Encoding ASCII -ErrorAction Stop
        Write-Log "Written download.xml         : $downloadXmlPath"

        # Download Office source files
        Write-Log ""
        Write-Log "Downloading Office source files (this may take several minutes)..."
        $dlProc = Start-Process -FilePath $setupExe -ArgumentList @('/download', ('"{0}"' -f $downloadXmlPath)) -Wait -PassThru -NoNewWindow
        if ($dlProc.ExitCode -ne 0) {
            throw "ODT /download failed with exit code $($dlProc.ExitCode)."
        }
        Write-Log "Office source download complete."
        Write-Log ""

        # Copy setup.exe into content folder
        $contentSetupExe = Join-Path $localContentPath "setup.exe"
        # An earlier copy is replaced, and the copy that ships is checked again.
        Copy-Item -LiteralPath $setupExe -Destination $contentSetupExe -Force -ErrorAction Stop
        [void](Assert-InstallerTrust -Path $contentSetupExe -ExpectedSigner 'Microsoft Corporation' -RequireSigned)
        Write-Log "Copied setup.exe to content  : $contentSetupExe"

        # Install XML: offline, version-pinned
        $installXmlPath = Join-Path $localContentPath "install.xml"
        $installXml = New-OdtConfigXml -OfficeClientEdition $Architecture -Version $version -ProductIds $ProductIds -Channel $ChannelName -CompanyName $companyName -ExcludeApps $excludeApps -UserConfigPath $UserConfigPath @odtOptions
        Set-Content -LiteralPath $installXmlPath -Value $installXml -Encoding ASCII -ErrorAction Stop
        Write-Log "Written install.xml          : $installXmlPath"

        # Detection: version-based
        $detection = @{
            Type          = "File"
            FilePath      = $DetectionPath
            FileName      = $DetectionExe
            PropertyType  = "Version"
            Operator      = "GreaterEquals"
            ExpectedValue = $version
            Is64Bit       = $true
        }

        $appName = "M365 Apps for Enterprise - $version (x64) ($($ch.Tag))"
    }

    # --- Uninstall XML (same for both modes) ---
    $uninstallXmlPath = Join-Path $localContentPath "uninstall.xml"
    $uninstallXml = @(
        '<Configuration>',
        '  <Remove>',
        ('    <Product ID="{0}" />' -f $ProductId),
        '  </Remove>',
        '  <Display Level="None" AcceptEULA="TRUE" />',
        '</Configuration>'
    ) -join "`r`n"
    Set-Content -LiteralPath $uninstallXmlPath -Value $uninstallXml -Encoding ASCII -ErrorAction Stop
    Write-Log "Written uninstall.xml        : $uninstallXmlPath"

    # --- Generate content wrappers ---
    $installPs1 = @(
        '$setupPath = Join-Path $PSScriptRoot ''setup.exe''',
        '$configPath = Join-Path $PSScriptRoot ''install.xml''',
        '$proc = Start-Process -FilePath $setupPath -ArgumentList @(''/configure'', "`"$configPath`"") -Wait -PassThru -NoNewWindow -WorkingDirectory $PSScriptRoot',
        'exit $proc.ExitCode'
    ) -join "`r`n"

    $uninstallPs1 = @(
        '$setupPath = Join-Path $PSScriptRoot ''setup.exe''',
        '$configPath = Join-Path $PSScriptRoot ''uninstall.xml''',
        '$proc = Start-Process -FilePath $setupPath -ArgumentList @(''/configure'', "`"$configPath`"") -Wait -PassThru -NoNewWindow -WorkingDirectory $PSScriptRoot',
        'exit $proc.ExitCode'
    ) -join "`r`n"

    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $installPs1 `
        -UninstallPs1Content $uninstallPs1

    # --- Optional Online payload (Network split) ---
    $deploymentTypes = $null
    if ($networkSplit) {
        $onlineContentPath = Join-Path $localContentPath "online"
        Initialize-Folder -Path $onlineContentPath

        Copy-Item -LiteralPath $contentSetupExe -Destination (Join-Path $onlineContentPath "setup.exe") -Force -ErrorAction Stop
        [void](Assert-InstallerTrust -Path (Join-Path $onlineContentPath 'setup.exe') -ExpectedSigner 'Microsoft Corporation' -RequireSigned)

        # Online install.xml: no SourcePath, no Version - pulls latest
        # from the CDN over the VPN-side connection.
        $onlineInstallXml = New-OdtConfigXml -OfficeClientEdition $Architecture -ProductIds $ProductIds -Channel $ChannelName -CompanyName $companyName -ExcludeApps $excludeApps -UserConfigPath $UserConfigPath @odtOptions
        Set-Content -LiteralPath (Join-Path $onlineContentPath "install.xml") -Value $onlineInstallXml -Encoding ASCII -ErrorAction Stop
        Set-Content -LiteralPath (Join-Path $onlineContentPath "uninstall.xml") -Value $uninstallXml -Encoding ASCII -ErrorAction Stop
        Write-ContentWrappers -OutputPath $onlineContentPath `
            -InstallPs1Content $installPs1 `
            -UninstallPs1Content $uninstallPs1
        Write-Log "Online payload staged        : $onlineContentPath"

        $deploymentTypes = @(
            @{
                NameSuffix     = 'Online'
                ContentSubpath = 'online'
                # Existence-only detection: the CDN install is whatever is
                # current, so a version pin would false-negative.
                Detection      = @{
                    Type         = 'File'
                    FilePath     = $DetectionPath
                    FileName     = $DetectionExe
                    PropertyType = 'Existence'
                    Is64Bit      = $true
                }
                Requirements   = @(@{ ConditionId = 'vpn-connected'; Value = $true })
            },
            @{
                NameSuffix = 'Managed'
            }
        )
        $appName = "M365 Apps for Enterprise (x64) ($($ch.Tag))"
    }

    # --- Write stage manifest ---
    $publisher = "Microsoft"

    Write-Log ""
    Write-Log "Detection path               : $DetectionPath"
    Write-Log "Detection file               : $DetectionExe"
    Write-Log ""

    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    $manifestData = @{
        AppName         = $appName
        DisplayName     = "M365 Apps for Enterprise (x64)"
        Publisher       = $publisher
        SoftwareVersion = $version
        InstallerFile   = "setup.exe"
        InstallerType   = "ODT"
        InstallArgs     = "/configure install.xml"
        UninstallArgs   = "/configure uninstall.xml"
        RunningProcess  = @("WINWORD", "EXCEL", "OUTLOOK", "POWERPNT", "MSACCESS", "ONENOTE", "MSPUB")
        Detection       = $detection
    }
    if ($deploymentTypes) { $manifestData['DeploymentTypes'] = $deploymentTypes }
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

function Invoke-PackageM365Apps {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "M365 Apps for Enterprise (x64) - PACKAGE phase"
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

    # --- Copy staged content to network (recursive for Office data) ---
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
        $v = Get-M365VersionFromCdn -Quiet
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
    Write-Log "M365 Apps for Enterprise (x64) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "Channel                      : $($ch.Display)"
    Write-Log "Deploy mode                  : $M365DeployMode"
    Write-Log "Product                      : $ProductId"
    Write-Log "Architecture                 : x$Architecture"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageM365Apps
    }
    elseif ($PackageOnly) {
        Invoke-PackageM365Apps
    }
    else {
        Invoke-StageM365Apps
        Invoke-PackageM365Apps
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-m365apps-x64'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
