<#
Vendor: AxCrypt
App: AxCrypt
CMName: AxCrypt
VendorUrl: https://www.axcrypt.net/
CPE: cpe:2.3:a:axcrypt:axcrypt:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://www.axcrypt.net/download/
DownloadPageUrl: https://www.axcrypt.net/download/
IconSource: External
UpdateCadenceDays: 90
VersionQueryTimeoutSeconds: 600
WsusSupport: No (InstallerTypeUnsupported|CustomInstall)
ArpName: AxCrypt*

.SYNOPSIS
    Packages AxCrypt (x64) MSIX for ConfigMgr.

.DESCRIPTION
    Downloads the current AxCrypt x64 MSIX from the vendor distribution host and
    the x64 and x86 Windows App Runtime framework packages (provisioning on x64
    Windows takes both), checks identity and signature, stages content to a versioned local
    folder, and creates a ConfigMgr Application that provisions AxCrypt for every
    user (Add-AppxProvisionedPackage with -DependencyPackagePath) with script
    detection.

    The package needs Windows 10 version 1809 (build 17763) or later. The
    uninstall leaves the Windows App Runtime on the device.

    A ConfigMgr site that holds the earlier AxCrypt MSI application at the same
    version does not replace it. Remove axcrypt-3-appsetup-win_x64.msi from the
    content folder on the share and from the local stage folder first. Then
    publish with Overwrite, or delete that application and publish again. The
    stage removes that file from the local folder when the earlier stage
    manifest names it.

    Supports two-phase operation:
      -StageOnly    Download, verify, write manifest
      -PackageOnly  Read manifest, copy to network, create ConfigMgr application

    NOTE: The vendor MSIX address is unversioned and always serves the current
    release. The version is the one of the package manifest, so a version query
    downloads the package.

.PARAMETER SiteCode
    ConfigMgr site code PSDrive name (for example, "MCM").
    The PSDrive is assumed to already exist in the session.

.PARAMETER Comment
    Free-form change/WO text stored on the ConfigMgr application Description field.

.PARAMETER FileServerPath
    UNC root that contains your Applications folder (example: \\fileserver\sccm$).
    Content is staged under: <FileServerPath>\Applications\AxCrypt\AxCrypt\<Version>

.PARAMETER DownloadRoot
    Local root folder for staging downloaded installers.
    Each packager creates a subfolder under this path (for example, <DownloadRoot>\AxCrypt).
    Default: C:\temp\ap

.PARAMETER EstimatedRuntimeMins
    Estimated runtime in minutes for the ConfigMgr deployment type.
    Default: 15

.PARAMETER MaximumRuntimeMins
    Maximum allowed runtime in minutes for the ConfigMgr deployment type.
    Default: 30

.PARAMETER StageOnly
    Runs only the Stage phase: download the package and the Windows App Runtime,
    check both, generate content wrappers and the stage manifest.

.PARAMETER PackageOnly
    Runs only the Package phase: read stage manifest, copy content to network,
    create ConfigMgr application with script detection.

.PARAMETER GetLatestVersionOnly
    Outputs only the latest available AxCrypt version string and exits.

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
$MsixDownloadUrl = "https://downloader1.axcrypt.net/windows/axcrypt-3-appsetup-win_x64.msix"
$MsixFileName    = "axcrypt-3-appsetup-win_x64.msix"
$PackageIdentity = "AxCrypt"
$SignerName      = "AxCrypt AB"

# The redistributable archive of the Windows App Runtime. Provisioning on x64 Windows takes the framework
# packages of both architectures.
$RuntimeZipUrl    = "https://aka.ms/windowsappsdk/1.7/1.7.260224002/Microsoft.WindowsAppRuntime.Redist.1.7.zip"
$RuntimeZipName   = "Microsoft.WindowsAppRuntime.Redist.1.7.zip"
$RuntimeZipSha256 = "C6E2D4C7D1E73899CC666093930E09349D288AA52DA1B6357A1F4917692F8D39"
$RuntimeFileName  = "Microsoft.WindowsAppRuntime.1.7.msix"
$RuntimeArchitectures = @('x64', 'x86')

$VendorFolder = "AxCrypt"
$AppFolder    = "AxCrypt"

$BaseDownloadRoot = Join-Path $DownloadRoot "AxCrypt"

# --- Functions ---


function Get-AxCryptRemoteStamp {
    <#
    .SYNOPSIS
        A text that names one state of the file on the server: size, entity tag and change time of a HEAD request.
        Empty when the server gives none of them or the request fails.
    #>
    param([Parameter(Mandatory)][string]$Url)

    try {
        $lines = @(curl.exe -L --silent --head --fail --max-time 20 $Url 2>$null)
        if ($LASTEXITCODE -ne 0) { return '' }
        # With redirects the output holds one header block for each response; the last block is the file.
        $last = @()
        foreach ($line in $lines) {
            if ($line -match '^HTTP/') { $last = @() }
            $last += [string]$line
        }
        $parts = foreach ($name in 'content-length', 'etag', 'last-modified') {
            $hit = @($last | Where-Object { $_ -match ('^' + $name + ':\s*(.+?)\s*$') } | ForEach-Object { $Matches[1] })
            if ($hit.Count -gt 0) { "$name=$($hit[0])" }
        }
        $parts = @($parts)
        if ($parts.Count -lt 2 -or -not ($parts | Where-Object { $_ -like 'content-length=*' })) { return '' }
        return ($parts -join '|')
    }
    catch { return '' }
}


function Get-AxCryptPackage {
    <#
    .SYNOPSIS
        Downloads the current MSIX, checks its identity and returns the path, the
        version and the manifest.
    #>
    param([switch]$Quiet)

    Initialize-Folder -Path $BaseDownloadRoot
    $localMsix = Join-Path $BaseDownloadRoot $MsixFileName

    Write-Log "Download URL                 : $MsixDownloadUrl" -Quiet:$Quiet
    # The version is the identity version inside the MSIX, so the query needs the file. A file of an earlier query or stage
    # that has the stamp of the server file (size, entity tag, change time) is read again instead of downloaded again.
    $stampFile = "$localMsix.stamp"
    $remoteStamp = Get-AxCryptRemoteStamp -Url $MsixDownloadUrl
    $keptStamp = if (Test-Path -LiteralPath $stampFile) { (Get-Content -LiteralPath $stampFile -Raw).Trim() } else { '' }
    if ($remoteStamp -and $remoteStamp -ceq $keptStamp -and (Test-Path -LiteralPath $localMsix)) {
        Write-Log "The file of the earlier download has the stamp of the server file; it is not downloaded again." -Quiet:$Quiet
    }
    else {
        if (Test-Path -LiteralPath $stampFile) { Remove-Item -LiteralPath $stampFile -Force }
        Invoke-DownloadWithRetry -Url $MsixDownloadUrl -OutFile $localMsix -Quiet:$Quiet
        if ($remoteStamp) { Set-Content -LiteralPath $stampFile -Value $remoteStamp -Encoding ASCII }
    }

    $manifest = Get-MsixManifestDocument -Path $localMsix
    $identity = $manifest.Package.Identity
    if ([string]$identity.Name -ne $PackageIdentity) {
        throw "MSIX identity is '$($identity.Name)' but '$PackageIdentity' was expected; refusing to stage an unexpected package."
    }
    if ([string]$identity.ProcessorArchitecture -ne 'x64') {
        throw "MSIX architecture is '$($identity.ProcessorArchitecture)' but x64 was expected."
    }
    if ([string]$identity.Version -notmatch '^\d+(\.\d+){3}$') {
        throw "MSIX identity version is not four numbers: '$($identity.Version)'."
    }

    Write-Log "Latest AxCrypt version       : $($identity.Version)" -Quiet:$Quiet
    return [pscustomobject]@{ Path = $localMsix; Version = [string]$identity.Version; Manifest = $manifest }
}


function Assert-VendorSignature {
    <#
    .SYNOPSIS
        Throws unless the file has a valid signature of the named organization,
        and returns the certificate thumbprint.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Name
    )

    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    $subject = if ($signature.SignerCertificate) { [string]$signature.SignerCertificate.Subject } else { '' }
    if ($signature.Status -ne 'Valid' -or $subject -notmatch ('^CN=' + [regex]::Escape($Name) + '(,|$)')) {
        throw "The signature of $(Split-Path -Leaf $Path) is not a valid $Name signature (status: $($signature.Status), signer: $subject)."
    }
    return [string]$signature.SignerCertificate.Thumbprint
}


function Expand-WindowsAppRuntime {
    <#
    .SYNOPSIS
        Writes the framework package of the redistributable archive to the
        destination file.
    #>
    param(
        [Parameter(Mandatory)][string]$ZipPath,
        [Parameter(Mandatory)][string]$Entry,
        [Parameter(Mandatory)][string]$Destination
    )

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

    $zip = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        $found = @($zip.Entries | Where-Object { $_.FullName.Replace('\', '/') -ieq $Entry })
        if ($found.Count -ne 1) { throw "The archive $(Split-Path -Leaf $ZipPath) has no $Entry." }
        Initialize-Folder -Path (Split-Path -Parent $Destination)
        [System.IO.Compression.ZipFileExtensions]::ExtractToFile($found[0], $Destination, $true)
    }
    finally { $zip.Dispose() }
}


function Assert-FrameworkDependency {
    <#
    .SYNOPSIS
        Throws unless every required PackageDependency of the application is the
        framework package, at the minimum version or newer.

    .DESCRIPTION
        Provisioning can report success while a framework package is missing, and
        the application then does not run.
    #>
    param(
        [Parameter(Mandatory)][xml]$Application,
        [Parameter(Mandatory)][xml]$Framework
    )

    $staged = $Framework.Package.Identity
    $needed = @($Application.SelectNodes("//*[local-name()='Dependencies']/*[local-name()='PackageDependency']"))
    foreach ($dependency in $needed) {
        if (@($dependency.Attributes | Where-Object { $_.LocalName -eq 'Optional' -and $_.Value -in 'true', '1' }).Count -gt 0) { continue }
        $name = $dependency.GetAttribute('Name')
        $minimum = $dependency.GetAttribute('MinVersion')
        if ($name -ne [string]$staged.Name) {
            throw "AxCrypt needs the framework package $name $minimum, which this packager does not stage."
        }
        if ([version]$staged.Version -lt [version]$minimum) {
            throw "AxCrypt needs $name $minimum, and the staged package is $($staged.Version)."
        }
    }
}


function Get-WindowsAppRuntimeArchive {
    <#
    .SYNOPSIS
        Returns the path of the redistributable archive with the pinned SHA-256.
    #>
    $local = Join-Path $BaseDownloadRoot $RuntimeZipName
    if ((Test-Path -LiteralPath $local) -and (Get-FileHash -LiteralPath $local -Algorithm SHA256 -ErrorAction Stop).Hash -ne $RuntimeZipSha256) {
        Remove-Item -LiteralPath $local -Force -ErrorAction Stop
    }
    if (-not (Test-Path -LiteralPath $local)) {
        Write-Log "Downloading $RuntimeZipName..."
        Invoke-DownloadWithRetry -Url $RuntimeZipUrl -OutFile $local
    }
    $actual = (Get-FileHash -LiteralPath $local -Algorithm SHA256 -ErrorAction Stop).Hash
    if ($actual -ne $RuntimeZipSha256) {
        Remove-Item -LiteralPath $local -Force -ErrorAction SilentlyContinue
        throw "SHA256 mismatch for $RuntimeZipName (expected $RuntimeZipSha256, file $actual)."
    }
    return $local
}


# ---------------------------------------------------------------------------
# Stage phase
# ---------------------------------------------------------------------------

function Invoke-StageAxCrypt {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "AxCrypt (x64 MSIX) - STAGE phase"
    Write-Log ("=" * 60)
    Write-Log ""

    # --- Download ---
    # The address is unversioned, so the package is downloaded again each time.
    $package = Get-AxCryptPackage
    $version = $package.Version
    $thumbprint = Assert-VendorSignature -Path $package.Path -Name $SignerName
    $publisherId = Get-MsixPublisherId -Publisher ([string]$package.Manifest.Package.Identity.Publisher)

    Write-Log "MSIX publisher id            : $publisherId"
    Write-Log "MSIX signer thumbprint       : $thumbprint"
    Write-Log ""

    # --- Versioned local content folder ---
    $localContentPath = Join-Path $BaseDownloadRoot $version
    Initialize-Folder -Path $localContentPath
    Copy-Item -LiteralPath $package.Path -Destination (Join-Path $localContentPath $MsixFileName) -Force -ErrorAction Stop

    # --- Windows App Runtime ---
    $runtimeZip = Get-WindowsAppRuntimeArchive
    $dependencyFiles = @()
    foreach ($architecture in $RuntimeArchitectures) {
        $relative = "Dependencies\$architecture\$RuntimeFileName"
        $runtime = Join-Path $localContentPath $relative
        Expand-WindowsAppRuntime -ZipPath $runtimeZip -Entry "MSIX/win10-$architecture/$RuntimeFileName" -Destination $runtime
        $null = Assert-VendorSignature -Path $runtime -Name 'Microsoft Corporation'
        $framework = Get-MsixManifestDocument -Path $runtime
        Assert-FrameworkDependency -Application $package.Manifest -Framework $framework
        Write-Log "Dependency staged            : $relative $($framework.Package.Identity.Version)"
        $dependencyFiles += $relative
    }
    Write-Log ""

    # --- Content wrappers ---
    $wrappers = New-MsixWrapperContent -MsixFileName $MsixFileName -SignatureSha1 $thumbprint `
        -PublisherId $publisherId -DependencyFileName $dependencyFiles
    Write-ContentWrappers -OutputPath $localContentPath `
        -InstallPs1Content $wrappers.Install `
        -UninstallPs1Content $wrappers.Uninstall

    # --- Write stage manifest ---
    Remove-EarlierStageInstaller -ContentPath $localContentPath -InstallerFile $MsixFileName
    $manifestPath = Join-Path $localContentPath "stage-manifest.json"
    Write-StageManifest -Path $manifestPath -ManifestData @{
        AppName         = "AxCrypt $version"
        Publisher       = "AxCrypt AB"
        SoftwareVersion = $version
        InstallerFile   = $MsixFileName
        InstallerType   = "MSIX"
        InstallArgs     = ""
        UninstallArgs   = ""
        RunningProcess  = @("AxCrypt")
        Detection       = @{
            Type           = "Script"
            ScriptLanguage = "PowerShell"
            ScriptText     = (New-MsixDetectionScript -PackageIdentity $PackageIdentity -PublisherId $publisherId -MinimumVersion $version)
        }
    }

    # Save version marker for Package phase
    Set-Content -LiteralPath (Join-Path $BaseDownloadRoot "staged-version.txt") -Value $version -Encoding ASCII -ErrorAction Stop

    Write-Log ""
    Write-Log "Detection                    : provisioned $PackageIdentity version $version or newer"
    Write-Log "Note: for the earlier AxCrypt MSI application at this version, first remove axcrypt-3-appsetup-win_x64.msi from the content folder on the share and from the local stage folder." -Level WARN
    Write-Log "Note: then publish with Overwrite, or delete that application and publish again." -Level WARN
    Write-Log "Stage complete               : $localContentPath"

    return $localContentPath
}


# ---------------------------------------------------------------------------
# Package phase
# ---------------------------------------------------------------------------

function Invoke-PackageAxCrypt {
    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "AxCrypt (x64 MSIX) - PACKAGE phase"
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
    try {
        $ProgressPreference = 'SilentlyContinue'
        Write-Output (Get-AxCryptPackage -Quiet).Version
        exit 0
    }
    catch {
        [Console]::Error.WriteLine("AxCrypt GetLatestVersionOnly failed: $($_.Exception.Message)")
        exit 1
    }
}

# --- Main ---
try {
    $startLocation = Get-Location

    Write-Log ""
    Write-Log ("=" * 60)
    Write-Log "AxCrypt (x64 MSIX) Auto-Packager starting"
    Write-Log ("=" * 60)
    Write-Log ""
    Write-Log ("RunAsUser                    : {0}\{1}" -f $env:USERDOMAIN,$env:USERNAME)
    Write-Log ("Machine                      : {0}" -f $env:COMPUTERNAME)
    Write-Log "Start location               : $startLocation"
    Write-Log "SiteCode                     : $SiteCode"
    Write-Log "FileServerPath               : $FileServerPath"
    Write-Log "BaseDownloadRoot             : $BaseDownloadRoot"
    Write-Log "MsixDownloadUrl              : $MsixDownloadUrl"
    Write-Log ""

    if ($StageOnly) {
        Invoke-StageAxCrypt
    }
    elseif ($PackageOnly) {
        Invoke-PackageAxCrypt
    }
    else {
        Invoke-StageAxCrypt
        Invoke-PackageAxCrypt
    }

    Write-Log ""
    Write-Log "Script execution complete."
}
catch {
    Write-LogErrorRecord -ErrorRecord $_ -Context 'package-axcrypt'
    Write-Log "SCRIPT FAILED: $($_.Exception.Message)" -Level ERROR
    exit 1
}
finally {
    Set-Location $startLocation -ErrorAction SilentlyContinue
}
