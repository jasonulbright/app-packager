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
VersionQueryTimeoutSeconds: 300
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
    needs the package. The file of an earlier query or stage is read again while
    it has the size and the stamp of the file on the server.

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

# The time budget of a version query, in seconds. The caller stops the query at the header tag VersionQueryTimeoutSeconds
# (300), so the stamp request, the download and the work after it (the signature of the file, the manifest) have to fit in
# it. The test of this packager asserts the sum.
$QueryHeadLimitSec     = 20
$QueryDownloadLimitSec = 240

# --- Functions ---


function Get-AxCryptStampLength {
    # The size in bytes that a stamp text of Get-RemoteFileStamp holds, or -1.
    param([AllowNull()][string]$Stamp)
    $match = [regex]::Match([string]$Stamp, '(?:^|\|)content-length=(\d{1,15})(?:\||$)')
    if ($match.Success) { return [int64]$match.Groups[1].Value }
    return -1
}


function Remove-AxCryptDownload {
    # Removes the downloaded MSIX and its stamp. A file that is locked stays; the next download replaces it.
    param([Parameter(Mandatory)][string]$Path)
    foreach ($file in @($Path, "$Path.stamp")) {
        try { if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force -ErrorAction Stop } } catch { $null = $_ }
    }
}


function Remove-AxCryptStaleParts {
    # A kill or a Cancel of an earlier run stops it before its cleanup, so its part files (the download and the stamp) stay.
    # A part file that nothing wrote to for a long time belongs to no run any more, and this removes it.
    param([Parameter(Mandatory)][string]$Path, [int]$OlderThanMinutes = 30)
    $limit = (Get-Date).AddMinutes(-1 * $OlderThanMinutes)
    $folder = Split-Path -Parent $Path
    $pattern = '{0}.*.part' -f (Split-Path -Leaf $Path)
    foreach ($file in @(Get-ChildItem -LiteralPath $folder -Filter $pattern -File -ErrorAction SilentlyContinue)) {
        if ($file.LastWriteTime -lt $limit) {
            try { Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop } catch { $null = $_ }
        }
    }
}


function Receive-AxCryptMsix {
    <#
    .SYNOPSIS
        Downloads the MSIX to a file of its own, moves it to its place when it is complete, and then writes the stamp of the
        server file next to it. A second process never reads a file that is not complete, and never finds a stamp for one.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [AllowEmptyString()][string]$Stamp = '',
        [switch]$Query,
        [switch]$Quiet
    )

    $part = '{0}.{1}.part' -f $Path, [guid]::NewGuid().ToString('N')
    $limits = @{}
    # The version query has to end inside the wait that the header tag gives it; the stage may take as long as the download takes.
    if ($Query) { $limits = @{ ConnectTimeoutSec = 30; MaxTimeSec = $QueryDownloadLimitSec; RetryCount = 0 } }
    Remove-AxCryptDownload -Path $Path
    try {
        Invoke-DownloadWithRetry -Url $MsixDownloadUrl -OutFile $part -Quiet:$Quiet @limits
        Move-Item -LiteralPath $part -Destination $Path -Force -ErrorAction Stop
    }
    finally { if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force -ErrorAction SilentlyContinue } }
    # A stamp that names another size than the file that arrived (the server told one size to the HEAD request and sent
    # another) would make every later check download again, so such a stamp is not kept.
    $expectedLength = Get-AxCryptStampLength -Stamp $Stamp
    if ($Stamp -and $expectedLength -ne (Get-Item -LiteralPath $Path).Length) {
        Write-Log "The size of the download is not the size that the server named; the stamp is not kept." -Level WARN -Quiet:$Quiet
        $Stamp = ''
    }
    if ($Stamp) {
        try {
            $stampPart = '{0}.stamp.{1}.part' -f $Path, [guid]::NewGuid().ToString('N')
            Set-Content -LiteralPath $stampPart -Value $Stamp -Encoding ASCII -ErrorAction Stop
            Move-Item -LiteralPath $stampPart -Destination "$Path.stamp" -Force -ErrorAction Stop
        }
        catch {
            # The stamp only saves a download later. Without it the next query downloads again.
            Write-Log "The stamp of the download was not written: $($_.Exception.Message)" -Level WARN -Quiet:$Quiet
            if ($stampPart -and (Test-Path -LiteralPath $stampPart)) { Remove-Item -LiteralPath $stampPart -Force -ErrorAction SilentlyContinue }
        }
    }
}


function Read-AxCryptMsix {
    # The identity of the MSIX, checked: name, architecture and four-number version. Throws for any other file.
    param([Parameter(Mandatory)][string]$Path, [switch]$VerifySignature, [switch]$Quiet)

    # The check of the shared downloader skips the name of a part file, so it runs here on the final file, also for a file that
    # an earlier run left. It records the signer for the stage manifest and removes a file whose signature fails.
    Test-DownloadedInstallerSignature -Path $Path -Quiet:$Quiet
    $manifest = Get-MsixManifestDocument -Path $Path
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
    $thumbprint = ''
    if ($VerifySignature) { $thumbprint = Assert-VendorSignature -Path $Path -Name $SignerName }
    return [pscustomobject]@{ Path = $Path; Version = [string]$identity.Version; Manifest = $manifest; Thumbprint = $thumbprint }
}


function Get-AxCryptPackage {
    <#
    .SYNOPSIS
        Returns the current MSIX (path, version, manifest and, with -VerifySignature, the thumbprint of the signer).
    .DESCRIPTION
        The file of an earlier query or stage is read again when it has the size and the stamp of the file on the server.
        A file that fails the checks is deleted and downloaded once more. -Query is for the version query: its download has
        time limits that end it inside the wait of the caller.
    #>
    param([switch]$Quiet, [switch]$Query, [switch]$VerifySignature)

    Initialize-Folder -Path $BaseDownloadRoot
    Remove-AxCryptStaleParts -Path (Join-Path $BaseDownloadRoot $MsixFileName)
    $localMsix = Join-Path $BaseDownloadRoot $MsixFileName
    $stampFile = "$localMsix.stamp"

    Write-Log "Download URL                 : $MsixDownloadUrl" -Quiet:$Quiet
    # The version is the identity version inside the MSIX, so the query needs the file. A file that has the stamp of the
    # server file (size, entity tag, change time) is read again instead of downloaded again.
    $remoteStamp = Get-RemoteFileStamp -Url $MsixDownloadUrl -TimeoutSec $QueryHeadLimitSec
    $keptStamp = ''
    try { $keptStamp = ([string](Get-Content -LiteralPath $stampFile -Raw -ErrorAction SilentlyContinue)).Trim() } catch { $keptStamp = '' }
    $expectedLength = Get-AxCryptStampLength -Stamp $remoteStamp
    $reuse = $false
    if ($remoteStamp -and $remoteStamp -ceq $keptStamp -and $expectedLength -ge 0 -and (Test-Path -LiteralPath $localMsix)) {
        $reuse = ((Get-Item -LiteralPath $localMsix -ErrorAction SilentlyContinue).Length -eq $expectedLength)
    }

    if ($reuse) {
        Write-Log "The file of the earlier download has the size and the stamp of the server file; it is not downloaded again." -Quiet:$Quiet
        try { $package = Read-AxCryptMsix -Path $localMsix -VerifySignature:$VerifySignature -Quiet:$Quiet }
        catch {
            Write-Log "The file of the earlier download failed the check ($($_.Exception.Message)); it is downloaded again." -Level WARN -Quiet:$Quiet
            $reuse = $false
        }
    }
    if (-not $reuse) {
        Receive-AxCryptMsix -Path $localMsix -Stamp $remoteStamp -Query:$Query -Quiet:$Quiet
        $package = Read-AxCryptMsix -Path $localMsix -VerifySignature:$VerifySignature -Quiet:$Quiet
    }

    Write-Log "Latest AxCrypt version       : $($package.Version)" -Quiet:$Quiet
    return $package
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
    # The address is unversioned. The file of an earlier query is used again while it has the size and the stamp of the server file.
    $package = Get-AxCryptPackage -VerifySignature
    $version = $package.Version
    $thumbprint = $package.Thumbprint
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
    Enter-VersionQueryMode
    try {
        $ProgressPreference = 'SilentlyContinue'
        Write-Output (Get-AxCryptPackage -Quiet -Query).Version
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
