<#
.SYNOPSIS
    Shared module for AppPackager packager scripts.

.DESCRIPTION
    Import this module at the top of every packager script to get:
      - TLS 1.2 enforcement
      - Structured logging (Write-Log, Initialize-Logging)
      - Download with retry (Invoke-DownloadWithRetry)
      - Admin check (Test-IsAdmin)
      - ConfigMgr site connection (Connect-CMSite)
      - Folder initialization (Initialize-Folder)
      - Network share access test (Test-NetworkShareAccess)
      - Content wrapper generation (Write-ContentWrappers, New-MsiWrapperContent)
      - ConfigMgr application creation (New-MECMApplicationFromManifest)
      - CM revision history cleanup (Remove-CMApplicationRevisionHistoryByCIId)

.EXAMPLE
    Import-Module "$PSScriptRoot\AppPackagerCommon.psd1" -Force
    Initialize-Logging -LogPath $LogPath

    Write-Log "Starting packager..."
    Write-Log "Something went wrong" -Level ERROR
    Invoke-DownloadWithRetry -Url $url -OutFile $file
#>

# ---------------------------------------------------------------------------
# Shared core
# ---------------------------------------------------------------------------

# The site database account of the app. A copy of this module alone, for a packager run, has no use for it.
$signInModule = Join-Path $PSScriptRoot 'SiteDatabaseSignIn.psm1'
if (Test-Path -LiteralPath $signInModule) { Import-Module -Name $signInModule -Global -DisableNameChecking }

# SuiteCommon (vendored at ..\Lib\SuiteCommon) supplies logging, settings,
# and the CM connection core. Guarded, not -Force: a -Force reimport of
# this module (background runspace init) must not reset SuiteCommon's
# attached logging state.
if (-not (Get-Module -Name SuiteCommon)) {
    try {
        Import-Module -Name (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking -ErrorAction Stop
    }
    catch {
        # A blocked file (Mark-of-the-Web from a zip download) fails this
        # import while the caller keeps running, so every module function
        # then surfaces as an unrelated unknown-command error mid-run.
        throw ("AppPackagerCommon could not load its shared core (Lib\SuiteCommon). " +
            "If these files came from a downloaded zip, clear the Mark-of-the-Web first: " +
            "Get-ChildItem <app folder> -Recurse | Unblock-File. Underlying error: {0}" -f $_.Exception.Message)
    }
}
# Packager scripts and operators set APP_PACKAGER_VERBOSE; SuiteCommon
# gates DEBUG on SUITE_VERBOSE. Bridge once at import.
if (-not [string]::IsNullOrWhiteSpace($env:APP_PACKAGER_VERBOSE) -and [string]::IsNullOrWhiteSpace($env:SUITE_VERBOSE)) {
    $env:SUITE_VERBOSE = $env:APP_PACKAGER_VERBOSE
}

# The workbench (build model, finalization hook, build records) and the
# signing service load beside this module and are imported -Global so the
# 285 packager scripts reach their functions without a per-packager import.
# Same guard shape as SuiteCommon: a -Force reimport of this module must not
# reset their attached state.
function Test-IsAppPackagerTestHost {
    <#
    .SYNOPSIS
        True when this import is a unit-test host rather than a deployment run.
    #>
    if ($env:APP_PACKAGER_TEST_HOST -eq '1') { return $true }
    return [bool](Get-Module -Name Pester)
}

$script:WorkbenchModulesAvailable = @{}
foreach ($companion in @(
        @{ Name = 'AppPackagerWorkbench'; Role = 'build model and stage finalization' },
        @{ Name = 'AppPackagerSigning';   Role = 'script signing service' })) {
    $script:WorkbenchModulesAvailable[$companion.Name] = $false
    if (Get-Module -Name $companion.Name) {
        $script:WorkbenchModulesAvailable[$companion.Name] = $true
        continue
    }
    $manifest = Join-Path $PSScriptRoot ('{0}.psd1' -f $companion.Name)
    if (Test-Path -LiteralPath $manifest -PathType Leaf) {
        try {
            Import-Module -Name $manifest -Global -DisableNameChecking -ErrorAction Stop
            $script:WorkbenchModulesAvailable[$companion.Name] = $true
            continue
        }
        catch {
            throw ("AppPackagerCommon could not load {0} ({1}) from '{2}'. If these files came from a downloaded zip, clear the Mark-of-the-Web first: Get-ChildItem <app folder> -Recurse | Unblock-File. Underlying error: {3}" -f $companion.Name, $companion.Role, $manifest, $_.Exception.Message)
        }
    }
    # Only the unit-test host may run without them: the module files are part
    # of every shipped install, so their absence anywhere else is a broken
    # installation that must fail now rather than at stage time.
    if (-not (Test-IsAppPackagerTestHost)) {
        throw ("AppPackagerCommon requires {0}.psd1 ({1}) beside it in '{2}'. Reinstall AppPackager; a partial copy of the Packagers folder cannot stage or package." -f $companion.Name, $companion.Role, $PSScriptRoot)
    }
}

# ---------------------------------------------------------------------------
# Workbench adapters (signing policy, plan digest, launcher commands, timing)
# ---------------------------------------------------------------------------

function Resolve-CommonSigningPolicy {
    <#
    .SYNOPSIS
        Returns the effective script-signing policy, or all-off defaults.

    .DESCRIPTION
        Get-SigningPolicy lives in the signing module. A host without it (unit
        tests, a partial checkout) resolves to every switch off so unsigned
        output stays byte-identical to the pre-signing behavior.
    #>
    $defaults = [pscustomobject]@{
        SignDetection = $false; SignRequirements = $false; SignDeployment = $false
        RequireDetection = $false; RequireRequirements = $false; RequireDeployment = $false
        CertificateThumbprint = ''; StoreLocation = 'CurrentUser'
        TimestampServer = ''; TimestampRequired = $false; HashAlgorithm = 'SHA256'
    }
    if (-not (Get-Command -Name Get-SigningPolicy -ErrorAction SilentlyContinue)) { return $defaults }
    try {
        $policy = Get-SigningPolicy
        if ($policy) { return $policy }
    }
    catch {
        Write-Log ("Signing policy unavailable; treating every signing switch as off: {0}" -f $_.Exception.Message) -Level WARN
    }
    return $defaults
}

function Get-PolicyFlag {
    <#
    .SYNOPSIS
        Reads one boolean off a signing policy object without assuming shape.
    #>
    param($Policy, [Parameter(Mandatory)][string]$Name)
    if (-not $Policy) { return $false }
    if ($Policy -is [hashtable]) { return [bool]$Policy[$Name] }
    $property = $Policy.PSObject.Properties[$Name]
    if (-not $property) { return $false }
    return [bool]$property.Value
}

function ConvertTo-CanonicalManifestObject {
    <#
    .SYNOPSIS
        Deep copy of manifest data with every mapping's keys ordered by name.

    .DESCRIPTION
        The plan digest must not change when an unrelated caller inserts a key
        in a different order, so hashtables and objects are rewritten as
        ordered dictionaries sorted with the invariant ordinal comparer.
        Arrays keep their order: deployment-type and clause order is meaning.
    #>
    param($Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [string] -or $Value -is [System.ValueType]) { return $Value }

    if ($Value -is [System.Collections.IDictionary]) {
        $ordered = [ordered]@{}
        foreach ($key in @($Value.Keys | Sort-Object -CaseSensitive:$false)) {
            $ordered[[string]$key] = ConvertTo-CanonicalManifestObject -Value $Value[$key]
        }
        return $ordered
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        return @(foreach ($item in $Value) { ConvertTo-CanonicalManifestObject -Value $item })
    }
    if ($Value -is [pscustomobject]) {
        $ordered = [ordered]@{}
        foreach ($property in @($Value.PSObject.Properties | Sort-Object Name)) {
            $ordered[$property.Name] = ConvertTo-CanonicalManifestObject -Value $property.Value
        }
        return $ordered
    }
    return $Value
}

function Get-StageManifestPlanDigest {
    <#
    .SYNOPSIS
        SHA-256 over the canonical JSON of a manifest's resolved plan.

    .DESCRIPTION
        FileHashes covers the payload bytes; stage-manifest.json is excluded
        from its own hash list, so a metadata-only change (commands, detection,
        timing, signing status) would otherwise leave no integrity record.
        FileHashes, PlanDigest and StagedAt are excluded: the first is already
        covered, the second is the output, and the third changes on every run.
    #>
    param([Parameter(Mandatory)]$ManifestData)

    $copy = [ordered]@{}
    $names = if ($ManifestData -is [System.Collections.IDictionary]) { @($ManifestData.Keys) } else { @($ManifestData.PSObject.Properties.Name) }
    foreach ($name in $names) {
        if (@('FileHashes', 'PlanDigest', 'StagedAt') -contains [string]$name) { continue }
        $copy[[string]$name] = if ($ManifestData -is [System.Collections.IDictionary]) { $ManifestData[$name] } else { $ManifestData.$name }
    }
    $canonical = ConvertTo-CanonicalManifestObject -Value $copy
    $json = $canonical | ConvertTo-Json -Depth 12
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($json))
    }
    finally {
        $sha.Dispose()
    }
    return (($bytes | ForEach-Object { $_.ToString('X2') }) -join '')
}

function Get-DeploymentLauncherCommandLine {
    <#
    .SYNOPSIS
        The command line a .bat shim or fallback launcher uses to run a .ps1.

    .DESCRIPTION
        Unsigned mode reproduces the historical string byte for byte. Signed
        mode drops -ExecutionPolicy Bypass so the endpoint's configured policy
        governs, and adds -NoProfile because the detection/deployment chain
        must not inherit a profile. The signing module owns the authoritative
        strings; a returned command that does not name the requested script is
        rejected rather than written into deployed content.
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptToken,
        [switch]$Signed,
        [ValidateSet('x64', 'x86')][string]$ScriptHost = 'x64',
        [string]$ExecutableName = 'PowerShell.exe'
    )

    $executable = if ($ScriptHost -eq 'x86') { '%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe' } else { $ExecutableName }
    $fallback = if ($Signed) {
        '{0} -NoProfile -NonInteractive -File "{1}"' -f $executable, $ScriptToken
    }
    else {
        '{0} -NonInteractive -ExecutionPolicy Bypass -File "{1}"' -f $executable, $ScriptToken
    }

    # A caller that pins the executable spelling (the PSADT fallback keeps the
    # toolkit's own lowercase form) owns the whole string; the service builds
    # its own executable name.
    if ($ExecutableName -cne 'PowerShell.exe') { return $fallback }
    if (-not (Get-Command -Name New-DeploymentLauncherCommand -ErrorAction SilentlyContinue)) { return $fallback }
    try {
        $produced = [string]((New-DeploymentLauncherCommand -Script $ScriptToken -Signed ([bool]$Signed) -ScriptHost $ScriptHost).CommandLine)
    }
    catch {
        Write-Log ("Launcher command service unavailable; using the built-in launcher string: {0}" -f $_.Exception.Message) -Level WARN
        return $fallback
    }
    if ([string]::IsNullOrWhiteSpace($produced) -or $produced -notlike ("*" + $ScriptToken + "*")) {
        Write-Log "Launcher command service returned a command that does not name the requested script; using the built-in launcher string." -Level WARN
        return $fallback
    }
    return $produced
}

function Resolve-DeploymentTypeTiming {
    <#
    .SYNOPSIS
        Validates and resolves estimated/maximum runtime minutes.

    .DESCRIPTION
        Manifest Timing wins over the caller's parameters. Both values are
        whole minutes greater than zero; the estimate may not exceed the
        maximum. A maximum above the documented 12-hour monitoring ceiling is
        accepted but reported, because a maximum longer than a maintenance
        window prevents the deployment type from running at all.

    .OUTPUTS
        [pscustomobject] EstimatedRuntimeMins, MaximumRuntimeMins, Source.
    #>
    param(
        $Timing,
        [int]$DefaultEstimated = 15,
        [int]$DefaultMaximum = 30,
        [string]$Context = 'deployment type'
    )

    $estimated = $DefaultEstimated
    $maximum = $DefaultMaximum
    $source = 'parameters'

    $read = {
        param($Object, $Name)
        if (-not $Object) { return $null }
        if ($Object -is [System.Collections.IDictionary]) { return $Object[$Name] }
        $property = $Object.PSObject.Properties[$Name]
        if (-not $property) { return $null }
        return $property.Value
    }

    $manifestEstimated = & $read $Timing 'EstimatedMinutes'
    $manifestMaximum = & $read $Timing 'MaximumMinutes'
    if ($null -ne $manifestEstimated -and '' -ne [string]$manifestEstimated) { $estimated = [int]$manifestEstimated; $source = 'manifest' }
    if ($null -ne $manifestMaximum -and '' -ne [string]$manifestMaximum) { $maximum = [int]$manifestMaximum; $source = 'manifest' }

    foreach ($pair in @(@{ Name = 'estimated installation time'; Value = $estimated }, @{ Name = 'maximum allowed run time'; Value = $maximum })) {
        if ($pair.Value -lt 1 -or $pair.Value -gt 1440) {
            throw ("Timing for the $Context is out of range: {0} is {1} minutes; use a whole number of minutes from 1 to 1440." -f $pair.Name, $pair.Value)
        }
    }
    if ($estimated -gt $maximum) {
        throw ("Timing for the $Context is inconsistent: estimated installation time {0} minutes exceeds the maximum allowed run time {1} minutes." -f $estimated, $maximum)
    }
    if ($maximum -gt 720) {
        Write-Log ("Maximum allowed run time      : {0} minutes exceeds the 12-hour monitoring ceiling; a maintenance window shorter than this blocks the deployment type." -f $maximum) -Level WARN
    }

    return [pscustomobject]@{
        EstimatedRuntimeMins = $estimated
        MaximumRuntimeMins   = $maximum
        Source               = $source
    }
}

# ---------------------------------------------------------------------------
# Download with retry
# ---------------------------------------------------------------------------

function Get-StoredGitHubToken {
    <#
    .SYNOPSIS
        Returns the GitHub token that Options, Tools saved, or '' when there is none.

    .DESCRIPTION
        The token sits in AppPackager.preferences.json as DPAPI text for the current Windows user.
        Another account or another computer cannot read it, and the function then returns ''.
        The token is never written to a log.
    #>
    $path = Join-Path (Split-Path -Parent $PSScriptRoot) 'AppPackager.preferences.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return '' }
    try {
        $data = Get-Content -LiteralPath $path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        $protected = [string]$data.GitHub.TokenProtected
        if ([string]::IsNullOrWhiteSpace($protected)) { return '' }
        $secure = ConvertTo-SecureString -String $protected -ErrorAction Stop
        $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
        try { return [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
        finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }
    catch { return '' }
}

function Select-GitHubReleaseWithAsset {
    <#
    .SYNOPSIS
        The newest published release that carries an installer asset, read from the asset list of each release.
    .DESCRIPTION
        releases/latest names the newest release, but a release can ship without the installer that a packager needs
        (PowerShell 7.7.0 publishes no MSI). This reads the assets and never builds a file name from the version.
        A draft or a pre-release is not a candidate. The result holds the release, the asset, the version from the tag,
        the download URL of the asset and the versions of the newer releases that were passed over. Returns $null when no
        release carries the asset.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][object[]]$Releases,
        [Parameter(Mandatory)][string]$AssetPattern
    )
    # Windows PowerShell 5.1 returns a JSON array as one object that holds the array; flatten any nesting.
    $flat = @(); foreach ($entry in @($Releases)) { $flat += $entry }
    $ordered = @($flat | Where-Object { $_ -and -not [bool]$_.draft -and -not [bool]$_.prerelease } |
            Sort-Object -Property @{ Expression = { $d = [datetime]::MinValue; if ([datetime]::TryParse([string]$_.published_at, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$d)) { $d } else { [datetime]::MinValue } }; Descending = $true })
    $skipped = New-Object System.Collections.Generic.List[string]
    foreach ($release in $ordered) {
        $asset = @($release.assets | Where-Object { $_ -and (Test-BoundedMatch -Text ([string]$_.name) -Pattern $AssetPattern) }) | Select-Object -First 1
        $version = ([string]$release.tag_name) -replace '^v', ''
        if ($asset) {
            Register-ReleaseAssetDigest -Release $release
            return [pscustomobject]@{
                Release = $release; Asset = $asset; Version = $version; Tag = [string]$release.tag_name
                AssetName = [string]$asset.name; DownloadUrl = [string]$asset.browser_download_url; SkippedNewer = @($skipped)
            }
        }
        $skipped.Add($version)
    }
    return $null
}
Export-ModuleMember -Function Select-GitHubReleaseWithAsset

function Get-CurrentNewerNote {
    <#
    .SYNOPSIS
        The note for a product whose installed version is newer than the version of the catalog, when that is expected.
    .DESCRIPTION
        PowerShell 7 devices that were installed from the MSI take newer versions through Microsoft Update (the MSI property
        USE_MU), also when the release of the newer version publishes no MSI. For such a product a version newer than the
        catalog is compliant. Returns an empty string for any other packager.
    #>
    param([AllowEmptyString()][AllowNull()][string]$PackagerScript)
    if ([string]::IsNullOrWhiteSpace($PackagerScript)) { return '' }
    switch -Regex ([System.IO.Path]::GetFileName($PackagerScript)) {
        '^package-powershell7\.ps1$' { return 'Newer versions arrive through Microsoft Update, so a newer installed version is compliant.' }
        default { return '' }
    }
}
Export-ModuleMember -Function Get-CurrentNewerNote
function Assert-DownloadAvailable {
    <#
    .SYNOPSIS
        Stops with a clear message when the installer file is not published at the URL, before any download starts.
    .DESCRIPTION
        A version feed or a release tag can run ahead of the file (a release without the installer, a file that is not
        uploaded yet). A range request of the first byte answers without a download. A status other than 200 or 206 stops the run.
    #>
    param([Parameter(Mandatory)][string]$Url, [string]$What = 'The installer file')
    $code = ''
    try { $code = ([string]((Invoke-QueryCurl -L --silent --range 0-0 --output NUL --write-out '%{http_code}' --max-time 60 --max-redirs 10 $Url) -join '')).Trim() } catch { $code = 'error' }
    if ($code -notin @('200', '206')) {
        throw ("{0} is not published at {1} (HTTP status {2}). The version was announced before the file was published, or the file moved. Nothing was downloaded." -f $What, $Url, $(if ($code) { $code } else { 'none' }))
    }
    Write-Log ("Download check               : {0} answers HTTP {1}" -f $Url, $code)
}
Export-ModuleMember -Function Assert-DownloadAvailable

function Invoke-DownloadFromAddresses {
    <#
    .SYNOPSIS
        Downloads one file that a vendor serves under more than one address: the first address that gives an installer wins.
    .DESCRIPTION
        For Tableau (esdalt and tssoftware serve the same file). The addresses are tried in order. An address is skipped for
        any reason: a refused or missing file (403, 404, another HTTP error), a connection failure, a redirect to a web page
        (a sign-in page), a body that is not an executable (it must start with MZ), or a failed signature or digest check
        that Invoke-DownloadWithRetry applies. The log says which address was used and why each earlier one was skipped. The
        run fails only when every address failed, and the message lists each address with its reason. Returns the address
        that was used.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string[]]$Urls,
        [Parameter(Mandatory)][string]$OutFile,
        [string[]]$ExtraCurlArgs = @()
    )
    $list = @($Urls | Where-Object { $_ })
    $failures = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $list.Count; $i++) {
        $url = $list[$i]
        $reason = $null
        try {
            # An earlier address that failed is the retry of the last one: only the last address gets the second attempt.
            Invoke-DownloadWithRetry -Url $url -OutFile $OutFile -ExtraCurlArgs $ExtraCurlArgs -RetryCount $(if ($i -lt $list.Count - 1) { 0 } else { 1 })
            if (-not (Test-Path -LiteralPath $OutFile)) { $reason = 'the download produced no file' }
            else {
                $head = New-Object byte[] 2
                $stream = [System.IO.File]::OpenRead($OutFile)
                try { $read = $stream.Read($head, 0, 2) } finally { $stream.Dispose() }
                if ($read -lt 2 -or $head[0] -ne 0x4D -or $head[1] -ne 0x5A) {
                    $reason = 'the file is not an installer (it does not start with MZ; a sign-in page or an error page)'
                    Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue
                }
            }
        }
        catch {
            # The error of the download does not say what the host answered; one more small request does.
            $code = ''
            try { $code = ([string]((Invoke-QueryCurl -L --silent --range 0-0 --output NUL --write-out '%{http_code}' --max-time 30 --max-redirs 10 @ExtraCurlArgs (ConvertTo-SafeCurlUrl $url) 2>$null) -join '')).Trim() } catch { $code = '' }
            $answer = if ($code -match '^[1-5]\d\d$') { "the host answers HTTP $code" } else { 'the host gives no HTTP answer' }
            $reason = '{0} ({1})' -f $_.Exception.Message, $answer
        }

        if (-not $reason) {
            Write-Log ("Download address used        : {0}" -f $url)
            return $url
        }
        $failures.Add(('{0}: {1}' -f $url, $reason))
        if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
        if ($i -lt $list.Count - 1) { Write-Log ("Address skipped             : {0}; trying the next one" -f $failures[$failures.Count - 1]) -Level WARN }
    }
    $message = 'The installer could not be downloaded from any of its addresses. ' + ($failures -join ' | ')
    Write-Log $message -Level ERROR
    throw $message
}
Export-ModuleMember -Function Invoke-DownloadFromAddresses

function Assert-InstallerSignature {
    <#
    .SYNOPSIS
        Checks the Authenticode signature of a downloaded installer before it is staged: the status must be Valid and the
        signer must be the expected publisher.
    .DESCRIPTION
        For a vendor that publishes no digest but signs the installer. The signer is matched against the CN of the signing
        certificate (a whole name, case-insensitive). With -RemoveOnFailure a file that fails is deleted, so that the next
        run downloads it again instead of reusing a bad file. The message names the file, the status or the signer, and says
        that nothing was staged.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ExpectedSigner,
        [string]$What = '',
        [switch]$RemoveOnFailure
    )
    $name = if ($What) { $What } else { [System.IO.Path]::GetFileName($Path) }
    $fail = {
        param([string]$Message)
        if ($RemoveOnFailure) { Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue }
        throw $Message
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { & $fail "The installer $name is missing, so its signature cannot be checked. Nothing was staged." }
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ($signature.Status -ne 'Valid') {
        & $fail ("The installer {0} has no valid Authenticode signature (status: {1}). It may be damaged or not from the vendor. Nothing was staged." -f $name, $signature.Status)
    }
    $verdict = Get-InstallerTrustVerdict -SignatureStatus ([string]$signature.Status) -HasSigner ($null -ne $signature.SignerCertificate) -ChainStatusFlags (Get-SignerChainStatusFlags -Certificate $signature.SignerCertificate) -Timestamped ($null -ne $signature.TimeStamperCertificate)
    if ($verdict.State -eq 'Refuse') {
        & $fail ("The installer {0} has an Authenticode signature that does not pass (status: {1}). Nothing was staged." -f $name, $verdict.Reason)
    }
    $subject = [string]$signature.SignerCertificate.Subject
    $cn = ''
    if ($subject -match '(?:^|,\s*)CN=(?:"(?<q>[^"]+)"|(?<n>[^,]+))') { $cn = if ($Matches['q']) { $Matches['q'] } else { $Matches['n'] } }
    if ($cn.Trim() -ne $ExpectedSigner) {
        & $fail ("The installer {0} is signed by '{1}', not by '{2}'. Nothing was staged." -f $name, $cn.Trim(), $ExpectedSigner)
    }
    return $cn.Trim()
}

function Assert-InstallerDigest {
    <#
    .SYNOPSIS
        Compares the SHA-256 hash of a downloaded installer with the digest that the vendor publishes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Sha256,
        [string]$What = '',
        [switch]$RemoveOnFailure
    )
    $name = if ($What) { $What } else { [System.IO.Path]::GetFileName($Path) }
    $expected = ($Sha256 -replace '^sha256:', '').Trim().ToUpperInvariant()
    $actual = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToUpperInvariant()
    if ($actual -ne $expected) {
        if ($RemoveOnFailure) { Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue }
        throw ("The installer {0} does not match the SHA-256 digest of the vendor (expected {1}, got {2}). Nothing was staged." -f $name, $expected, $actual)
    }
    return $actual
}
Export-ModuleMember -Function Assert-InstallerSignature, Assert-InstallerDigest

function Select-GitHubReleaseByAsset {
    <#
    .SYNOPSIS
        The newest published release whose asset list passes the filter of the packager; the release object itself.
    .DESCRIPTION
        A packager that reads releases/latest stops when the newest release ships without its installer. This reads the list of
        releases and returns the newest published release (no draft, no pre-release) that has an asset which passes
        -AssetFilter. The filter is the test of the packager on one asset ($_ is the asset). When no release passes, the newest
        published release is returned, so the packager reports its own "asset not found" message. The release objects are
        returned as they are; the code of the packager that follows does not change. A passed-over newer release is named
        in the log.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][object[]]$Releases,
        [Parameter(Mandatory)][scriptblock]$AssetFilter
    )
    $flat = @(); foreach ($entry in @($Releases)) { $flat += $entry }
    $ordered = @($flat | Where-Object { $_ -and -not [bool]$_.draft -and -not [bool]$_.prerelease } |
            Sort-Object -Property @{ Expression = { $d = [datetime]::MinValue; if ([datetime]::TryParse([string]$_.published_at, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$d)) { $d } else { [datetime]::MinValue } }; Descending = $true })
    if ($ordered.Count -eq 0) { return $null }
    $skipped = New-Object System.Collections.Generic.List[string]
    foreach ($release in $ordered) {
        $match = @($release.assets | Where-Object $AssetFilter) | Select-Object -First 1
        if ($match) {
            if ($skipped.Count -gt 0) { Write-Log ("Release {0} has no matching installer; using {1}." -f ($skipped -join ', '), [string]$release.tag_name) -Level WARN }
            Register-ReleaseAssetDigest -Release $release
            return $release
        }
        $skipped.Add([string]$release.tag_name)
    }
    Register-ReleaseAssetDigest -Release $ordered[0]
    return $ordered[0]
}
Export-ModuleMember -Function Select-GitHubReleaseByAsset
function Select-GitHubReleaseJson {
    <#
    .SYNOPSIS
        The JSON text of the newest published release that matches a pattern; for packagers that read the release as text.
    .DESCRIPTION
        Same rule as Select-GitHubReleaseByAsset, for a packager that matches a regular expression against the JSON text of
        the release. The pattern is the pattern of the packager. When no release matches, the newest published release is
        returned, so the packager reports its own message.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Json, [Parameter(Mandatory)][string]$Pattern)
    $parsed = ConvertFrom-Json $Json
    $flat = @(); foreach ($entry in @($parsed)) { $flat += $entry }
    $ordered = @($flat | Where-Object { $_ -and -not [bool]$_.draft -and -not [bool]$_.prerelease } |
            Sort-Object -Property @{ Expression = { $d = [datetime]::MinValue; if ([datetime]::TryParse([string]$_.published_at, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$d)) { $d } else { [datetime]::MinValue } }; Descending = $true })
    if ($ordered.Count -eq 0) { return $Json }
    $skipped = New-Object System.Collections.Generic.List[string]
    foreach ($release in $ordered) {
        $text = ConvertTo-Json -InputObject $release -Depth 20 -Compress
        # The pattern reads text that GitHub returns; a time limit stops a pattern that runs away. A timeout counts as no match.
        $isMatch = $false
        try { $isMatch = (New-BoundedRegex -Pattern $Pattern).IsMatch($text) }
        catch [System.Text.RegularExpressions.RegexMatchTimeoutException] { Write-Log ("The pattern timed out on release {0}." -f [string]$release.tag_name) -Level WARN }
        if ($isMatch) {
            if ($skipped.Count -gt 0) { Write-Log ("Release {0} has no matching installer; using {1}." -f ($skipped -join ', '), [string]$release.tag_name) -Level WARN }
            Register-ReleaseAssetDigest -Release $release
            return $text
        }
        $skipped.Add([string]$release.tag_name)
    }
    Register-ReleaseAssetDigest -Release $ordered[0]
    return (ConvertTo-Json -InputObject $ordered[0] -Depth 20 -Compress)
}
Export-ModuleMember -Function Select-GitHubReleaseJson
function Find-GitHubCli {
    <#
    .SYNOPSIS
        The path of gh.exe, or '' when the GitHub CLI is not installed for this user.
    .DESCRIPTION
        Looks on the PATH of this process first. A program that the suite launcher or a shortcut started can hold a PATH that
        lacks the folder of gh.exe (the installer changes the PATH of new sessions only), so the function then reads the
        system and user PATH from the registry and tries the folders where the installers of the GitHub CLI put it:
        Program Files and the user profile (winget, scoop). -SearchFolder replaces the default folders (for a test).
    #>
    param([string[]]$SearchFolder)
    if ($SearchFolder) {
        foreach ($folder in $SearchFolder) { $candidate = Join-Path $folder 'gh.exe'; if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate } }
        return ''
    }
    $found = Get-Command -Name 'gh.exe' -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return [string]$found.Source }
    $folders = New-Object System.Collections.Generic.List[string]
    foreach ($scope in 'Machine', 'User') {
        try {
            $value = [Environment]::GetEnvironmentVariable('Path', $scope)
            if ($value) { foreach ($part in $value.Split(';')) { if ($part.Trim()) { $folders.Add([Environment]::ExpandEnvironmentVariables($part.Trim())) } } }
        }
        catch { <# A PATH that cannot be read adds no folder. #> $null = $_ }
    }
    foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) { if ($root) { $folders.Add((Join-Path $root 'GitHub CLI')) } }
    if ($env:LOCALAPPDATA) {
        $folders.Add((Join-Path $env:LOCALAPPDATA 'Programs\GitHub CLI'))
        $folders.Add((Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Links'))
    }
    if ($env:USERPROFILE) { $folders.Add((Join-Path $env:USERPROFILE 'scoop\shims')) }
    foreach ($folder in $folders) {
        $candidate = Join-Path $folder 'gh.exe'
        if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
    }
    return ''
}

function Get-GitHubApiToken {
    <#
    .SYNOPSIS
        The GitHub token that every GitHub call of the app uses, and where it comes from.
    .DESCRIPTION
        The one place that resolves the token: the packagers (through Get-GitHubApiCurlArgs) and the GitHub status in Options
        both call it, so the status cannot disagree with the calls. Order: the token saved in Options, Tools (the operator
        typed it, so it wins), APP_PACKAGER_GITHUB_TOKEN, GITHUB_TOKEN, GH_TOKEN, then the sign-in of the GitHub CLI
        (gh auth token). Returns Token and Source; Source is 'Settings', the variable name, 'gh auth login', or '' with no token.
        A token is never logged. The CLI lookup runs once per process; -Refresh runs it again.
    #>
    [CmdletBinding()]
    param([switch]$Refresh)

    $stored = Get-StoredGitHubToken
    if (-not [string]::IsNullOrWhiteSpace($stored)) { return [pscustomobject]@{ Token = $stored.Trim(); Source = 'Settings' } }
    foreach ($name in 'APP_PACKAGER_GITHUB_TOKEN', 'GITHUB_TOKEN', 'GH_TOKEN') {
        $value = [Environment]::GetEnvironmentVariable($name)
        if (-not [string]::IsNullOrWhiteSpace($value)) { return [pscustomobject]@{ Token = $value.Trim(); Source = $name } }
    }
    if ($Refresh) { $script:GitHubCliToken = $null }
    if ($null -eq $script:GitHubCliToken) {
        $script:GitHubCliToken = ''
        $gh = Find-GitHubCli
        if ($gh) {
            try {
                $cliToken = (& $gh auth token 2>$null | Select-Object -First 1)
                if ($LASTEXITCODE -eq 0 -and -not [string]::IsNullOrWhiteSpace($cliToken)) { $script:GitHubCliToken = [string]$cliToken }
            }
            catch { $script:GitHubCliToken = '' }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($script:GitHubCliToken)) { return [pscustomobject]@{ Token = $script:GitHubCliToken.Trim(); Source = 'gh auth login' } }
    return [pscustomobject]@{ Token = ''; Source = '' }
}

function Get-GitHubApiCurlArgs {
    <#
    .SYNOPSIS
        Returns the curl.exe arguments that authenticate a GitHub REST API call.
    .DESCRIPTION
        The unauthenticated GitHub API allows 60 requests per hour per source
        address; a version sweep over the catalog issues more than that. The
        token comes from Get-GitHubApiToken (the token saved in Options, Tools,
        then APP_PACKAGER_GITHUB_TOKEN, GITHUB_TOKEN, GH_TOKEN, then the GitHub CLI's
        stored sign-in); with a token the call carries it as a bearer token and the limit
        is 5000 per hour. Returns an empty array when no token is available,
        so callers can splat the result unconditionally. The CLI lookup runs
        once per process. A token that GitHub refuses is not dropped: the call fails with 401, and the
        GitHub row in Options, Tools says so.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Returns the argument list for one call.')]
    param()

    $token = (Get-GitHubApiToken).Token
    if ([string]::IsNullOrWhiteSpace($token)) { return @() }
    return @('-H', ('Authorization: Bearer ' + $token.Trim()), '-H', 'X-GitHub-Api-Version: 2022-11-28')
}

function Get-GitHubSourcePhrase {
    <#
    .SYNOPSIS
        The words that name a token source (the same words as in App Packager Desktop).
    #>
    param([AllowEmptyString()][string]$Source)
    switch ($Source) {
        '' { return 'No token' }
        'Settings' { return 'Token saved in settings' }
        'gh auth login' { return 'GitHub CLI sign-in' }
        default { return ('Environment variable ' + $Source) }
    }
}

function Format-GitHubAuthStatus {
    <#
    .SYNOPSIS
        The one status text of the GitHub sign-in, with the wording of App Packager Desktop.
    .DESCRIPTION
        The text names the source, the account and the quota, for example 'Token saved in settings as octocat (...)',
        'Environment variable GITHUB_TOKEN as octocat (...)', the sign-in of the GitHub CLI,
        'Not authenticated: 60 requests per hour (57 remaining)'. A token that GitHub refuses (401) and a blocked request (403) say so.
    #>
    param([Parameter(Mandatory)]$Status)
    $culture = [cultureinfo]::InvariantCulture
    $phrase = Get-GitHubSourcePhrase -Source ([string]$Status.Source)
    $suffix = $(if ([string]::IsNullOrWhiteSpace([string]$Status.Error)) { '' } else { ' (' + [string]$Status.Error + ')' })
    if ([int]$Status.HttpStatus -eq 401) { return ('Token rejected (401): GitHub refused the credential (' + $phrase + ')' + $suffix + '. Replace the token, remove it, or sign in with the GitHub CLI again.') }
    if ([int]$Status.HttpStatus -eq 403) { return ('GitHub refused the request (403)' + $suffix + '. ' + $(if ($Status.Authenticated) { $phrase + ' is in use' } else { 'No token is in use' }) + '.') }
    if ($Status.Error) { return ('Unavailable - ' + [string]$Status.Error) }
    $limitText = ''
    if ($Status.Limit) { $limitText = ([int]$Status.Limit).ToString('N0', $culture) }
    $remainingText = ''
    if ($Status.Remaining) { $remainingText = ([int]$Status.Remaining).ToString('N0', $culture) }
    if ($Status.Authenticated) {
        $quota = ''
        if ($limitText) { $quota = ' (' + $limitText + ' requests per hour' + $(if ($remainingText) { ', ' + $remainingText + ' remaining' } else { '' }) + ')' }
        $who = $(if ($Status.Account) { ' as ' + [string]$Status.Account } else { '' })
        if ([string]$Status.Source -eq 'gh auth login') { return ('Signed in by using GitHub CLI' + $who + $quota) }
        return ($phrase + $who + $quota)
    }
    if (-not $limitText) { $limitText = '60' }
    return ('Not authenticated: ' + $limitText + ' requests per hour' + $(if ($remainingText) { ' (' + $remainingText + ' remaining)' } else { '' }))
}

function Get-GitHubApiAuthStatus {
    <#
    .SYNOPSIS
        Asks api.github.com once what the token of the app is worth, and returns the status for Options.
    .DESCRIPTION
        Uses Get-GitHubApiToken, the function that the packagers use, so the status is the state of the real calls. One call
        to /rate_limit gives the limit and the HTTP status (401 for a token that GitHub refuses, 403 for a blocked request);
        with a token one call to /user names the account. The answer is cached for a minute; -Force asks again. The token is
        never written to a log. The result has Authenticated, Source, Account, Limit, Remaining, HttpStatus and Error;
        Format-GitHubAuthStatus turns it into the text.
    #>
    [CmdletBinding()]
    param([switch]$Force)

    if (-not $Force -and $script:GitHubStatusCache -and ([DateTime]::UtcNow - $script:GitHubStatusCacheTime).TotalSeconds -lt 60) { return $script:GitHubStatusCache }
    $info = Get-GitHubApiToken -Refresh:$Force
    $status = [pscustomobject]@{ Authenticated = (-not [string]::IsNullOrWhiteSpace($info.Token)); Source = [string]$info.Source; Account = ''; Limit = ''; Remaining = ''; HttpStatus = 0; Error = '' }
    $curl = Get-Command curl.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $curl) {
        $status.Error = 'curl.exe was not found'
        return $status
    }
    $call = {
        param($Url)
        $lines = @(Invoke-CurlProtected -CurlPath $curl.Source -Arguments (@('-s', '-i', '--max-time', '8', '-A', 'app-packager') + @(Get-GitHubApiCurlArgs) + @($Url)) 2>$null)
        $text = ($lines -join "`n") -replace "`r", ''
        $code = 0
        if ($text -match '(?s)^HTTP/\S+\s+(\d{3})') { $code = [int]$Matches[1] }
        # With a proxy or a redirect the text can hold more than one header block; the last block is the answer.
        $headerEnd = $text.LastIndexOf("`n`n")
        $head = $(if ($headerEnd -ge 0) { $text.Substring(0, $headerEnd) } else { $text })
        $body = $(if ($headerEnd -ge 0) { $text.Substring($headerEnd).Trim() } else { '' })
        [pscustomobject]@{ Code = $code; Head = $head; Body = $body }
    }
    try {
        $rate = & $call 'https://api.github.com/rate_limit'
        if ($rate.Code -eq 0) { $status.Error = 'api.github.com did not answer'; return $status }
        if ($rate.Head -match '(?im)^x-ratelimit-limit:\s*(\d+)') { $status.Limit = $Matches[1] }
        if ($rate.Head -match '(?im)^x-ratelimit-remaining:\s*(\d+)') { $status.Remaining = $Matches[1] }
        if ($rate.Code -in 401, 403) {
            $status.HttpStatus = $rate.Code
            try { $status.Error = [string](ConvertFrom-Json -InputObject $rate.Body -ErrorAction Stop).message } catch { <# The message is optional text. #> $null = $_ }
        }
        elseif ($rate.Code -ne 200) { $status.Error = ('api.github.com answered ' + $rate.Code) }
        elseif ($status.Authenticated) {
            $user = & $call 'https://api.github.com/user'
            if ($user.Code -eq 200) { try { $status.Account = [string](ConvertFrom-Json -InputObject $user.Body -ErrorAction Stop).login } catch { <# The account name is optional text. #> $null = $_ } }
            elseif ($user.Code -in 401, 403) {
                $status.HttpStatus = $user.Code
                try { $status.Error = [string](ConvertFrom-Json -InputObject $user.Body -ErrorAction Stop).message } catch { <# The message is optional text. #> $null = $_ }
            }
        }
    }
    catch { $status.Error = 'the status could not be read' }
    $script:GitHubStatusCache = $status
    $script:GitHubStatusCacheTime = [DateTime]::UtcNow
    return $status
}

function Get-GitHubTokenBoxHint {
    <#
    .SYNOPSIS
        The note under the token box in Options: which source is in use and that a typed token overrides it.
    #>
    param([bool]$HasSavedToken, [AllowEmptyString()][string]$Source)
    if ($HasSavedToken) { return 'A token is saved here (encrypted for the current Windows user). It wins over the environment variables and the GitHub CLI. Leave the box empty to keep it.' }
    if ([string]::IsNullOrEmpty($Source)) { return 'No token is in use. Type one here, set GITHUB_TOKEN, or sign in with the GitHub CLI (gh auth login).' }
    return ((Get-GitHubSourcePhrase -Source $Source) + ' provides the token now. A token you save here wins over it.')
}

function ConvertTo-SafeCurlUrl {
    <#
    .SYNOPSIS
        Returns a URL that is safe to pass to curl.exe as one argument from
        Windows PowerShell 5.1, and throws for any other text.

    .DESCRIPTION
        Windows PowerShell 5.1 does not escape a double quote inside an
        argument it passes to a native command. A quote in a URL taken from a
        vendor page ends the argument, and the rest of the text then acts as
        further curl options, such as an output path. A scheme other than
        https would also fall outside the downloads the packagers make
        (a plain http download can be changed on the way), and text that
        starts with a dash would be read as an option.
        The function refuses a URL with a quote character, a control
        character, a trailing backslash, or a scheme other than https, and
        returns the URL without surrounding white space.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Url)

    $text = $Url.Trim()
    if ($text -notmatch '^(?i)https://[^\s]') {
        throw ("The URL is not an https address: {0}" -f $text)
    }
    if ($text -match '["\x00-\x1F\x7F]' -or $text.EndsWith('\')) {
        throw ("The URL carries a quote, control character or trailing backslash and is not passed to curl.exe: {0}" -f ($text -replace '[\x00-\x1F\x7F]', '?'))
    }
    return $text
}

function Assert-VersionText {
    <#
    .SYNOPSIS
        Returns a version text from a vendor page or API when it is safe to use in a path, a file name and a command, and throws otherwise.

    .DESCRIPTION
        A scraped version becomes a folder name, a file name and part of an install command. The text must start with a letter or
        a digit and then hold only letters, digits, dot, plus, underscore and hyphen, up to 64 characters. A slash, a space, a
        quote, two dots in a row at the start of a path part, or a line break all fail. The text is returned unchanged.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][AllowNull()][string]$Version, [string]$Source = 'the vendor')

    $text = [string]$Version
    if ($text -notmatch '^[0-9A-Za-z][0-9A-Za-z.+_-]{0,63}\z' -or $text.Contains('..')) {
        $shown = ($text -replace '[\x00-\x1F\x7F]', '?')
        if ($shown.Length -gt 80) { $shown = $shown.Substring(0, 80) + '...' }
        throw ("The version text from {0} is not a plain version and is not used: '{1}'" -f $Source, $shown)
    }
    return $text
}

function Protect-AppPackagerSecret {
    <#
    .SYNOPSIS
        Protects a secret text for the current Windows user (DPAPI) and returns the protected text. An empty text gives an empty text.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '', Justification='The text is protected with DPAPI at once.')]
    param([AllowEmptyString()][AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    return (ConvertTo-SecureString -String $Text.Trim() -AsPlainText -Force | ConvertFrom-SecureString)
}

function Unprotect-AppPackagerSecret {
    <#
    .SYNOPSIS
        Gives back the text that Protect-AppPackagerSecret protected for the current Windows user. A text that another user or
        another computer protected, or that is not protected text, gives an empty text.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Protected)
    if ([string]::IsNullOrWhiteSpace($Protected)) { return '' }
    try {
        $secure = ConvertTo-SecureString -String $Protected.Trim() -ErrorAction Stop
        $pointer = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($secure)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringUni($pointer) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer) }
    }
    catch { return '' }
}

function ConvertFrom-SecretParameter {
    <#
    .SYNOPSIS
        Gives the plain text of a secret parameter. The parameter is a SecureString or a text. Throws for an empty secret and for
        another type.

    .DESCRIPTION
        A caller passes a SecureString, which Windows keeps protected in memory (DPAPI) until the request that needs the text. A
        plain text is still accepted, so a script of an earlier version keeps working.
    #>
    param([AllowNull()]$Secret, [string]$Name = 'ClientSecret')

    if ($Secret -is [System.Security.SecureString]) {
        if ($Secret.Length -eq 0) { throw ('-{0} is empty.' -f $Name) }
        $pointer = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($Secret)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringUni($pointer) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer) }
    }
    if ($Secret -is [string]) {
        if ([string]::IsNullOrEmpty($Secret)) { throw ('-{0} is empty.' -f $Name) }
        return [string]$Secret
    }
    throw ('-{0} takes a SecureString or a text.' -f $Name)
}

function New-BoundedRegex {
    <#
    .SYNOPSIS
        Makes a regular expression with a time limit, for a pattern that reads text from the network.

    .DESCRIPTION
        A pattern with nested or lazy quantifiers over a page of a vendor can run for a very long time on text that the vendor
        controls. The regular expression that this function returns throws System.Text.RegularExpressions.RegexMatchTimeoutException
        after TimeoutSeconds seconds instead.
    #>
    param(
        [Parameter(Mandatory)][string]$Pattern,
        [System.Text.RegularExpressions.RegexOptions]$Options = [System.Text.RegularExpressions.RegexOptions]::None,
        [double]$TimeoutSeconds = 5
    )
    return (New-Object System.Text.RegularExpressions.Regex($Pattern, $Options, [TimeSpan]::FromSeconds($TimeoutSeconds)))
}

# The time limit of a pattern that this module runs on a text from outside (a vendor page, a ConfigMgr object, a command line).
$script:RegexTimeout = [TimeSpan]::FromSeconds(5)

function Test-BoundedMatch {
    <#
    .SYNOPSIS
        Tests a text against a pattern with a time limit. Use it in place of -match for a text from the network.

    .DESCRIPTION
        The -match operator has no time limit. This function ignores case as -match does (-CaseSensitive keeps the case) and
        throws System.Text.RegularExpressions.RegexMatchTimeoutException after TimeoutSeconds seconds. It does not set $Matches:
        use New-BoundedRegex when the groups are necessary. $null is an empty text.
    #>
    param(
        [AllowNull()][AllowEmptyString()][string]$Text,
        [Parameter(Mandatory)][string]$Pattern,
        [switch]$CaseSensitive,
        [double]$TimeoutSeconds = 5
    )
    $options = if ($CaseSensitive) { [System.Text.RegularExpressions.RegexOptions]::None } else { [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
    return [regex]::IsMatch([string]$Text, $Pattern, $options, [TimeSpan]::FromSeconds($TimeoutSeconds))
}

# One lock for each shared folder. The name comes from the full path, so every run that writes the folder uses the same lock.
$script:FolderLockTimeoutSec = 600

function Enter-FolderLock {
    <#
    .SYNOPSIS
        Takes the lock of a folder for every run on this computer. Returns a lock object for Exit-FolderLock. Throws when the wait ends.

    .DESCRIPTION
        Two runs of a packager (a version check next to a Stage run, or two Stage runs) write the same shared folder: a staging
        folder, the folder for the catalog files, the folder of the download cache. The second run waits for the first. The lock
        belongs to a thread, so the same thread can take it twice. A lock of another account cannot be opened: the run then
        goes on without the lock and a warning is logged.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [int]$TimeoutSeconds = $script:FolderLockTimeoutSec)

    $root = [System.IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)).TrimEnd('\') + '\'
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $hash = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($root.ToLowerInvariant())) } finally { $sha.Dispose() }
    $name = 'Global\AppPackager-' + [System.BitConverter]::ToString($hash).Replace('-', '').Substring(0, 32)
    $mutex = $null
    $held = $false
    try {
        $mutex = New-Object System.Threading.Mutex($false, $name)
        try { $held = $mutex.WaitOne([TimeSpan]::FromSeconds($TimeoutSeconds)) } catch [System.Threading.AbandonedMutexException] { $held = $true }
        if (-not $held) {
            $mutex.Dispose()
            throw ('Another run is writing {0}. The wait ended after {1} seconds.' -f $root, $TimeoutSeconds)
        }
    }
    catch [System.UnauthorizedAccessException] {
        Write-Log 'The folder lock belongs to another account; going on without it.' -Level WARN
        $held = $false; $mutex = $null
    }
    return [pscustomobject]@{ Mutex = $mutex; Held = $held; Root = $root }
}

function Exit-FolderLock {
    <#
    .SYNOPSIS
        Gives back a lock from Enter-FolderLock. Safe to call with $null.
    #>
    param([AllowNull()]$Lock)
    if ($null -eq $Lock -or $null -eq $Lock.Mutex) { return }
    try { if ($Lock.Held) { $Lock.Mutex.ReleaseMutex() } }
    finally { $Lock.Mutex.Dispose() }
}

function Initialize-AppPackagerLogging {
    <#
    .SYNOPSIS
        Starts the log file of a run without erasing the log of another instance.

    .DESCRIPTION
        Initialize-Logging writes a new header over an existing file unless -Attach is given. A second instance of the app, or a
        monitor run, that names a log that already has text would erase it. This function attaches when the file has text that was
        written in the last ActiveMinutes minutes. An older or empty file, or no file, starts a new log. A lock on the log path makes the check and the start one step.
    #>
    param([string]$LogPath, [switch]$VerboseLogging, [int]$ActiveMinutes = 10)

    if ([string]::IsNullOrWhiteSpace($LogPath)) { Initialize-Logging -LogPath $LogPath -VerboseLogging:$VerboseLogging; return }
    $lock = $null
    try { $lock = Enter-FolderLock -Path ($LogPath.Trim() + '.lock') -TimeoutSeconds 30 } catch { $lock = $null }
    try {
        $attach = $false
        $item = Get-Item -LiteralPath $LogPath.Trim() -ErrorAction SilentlyContinue
        # A log that another instance wrote a short time ago belongs to a run that may still go on. An old log starts over, so a
        # log with a fixed name does not grow without end.
        if ($item -and -not $item.PSIsContainer -and $item.Length -gt 0 -and $item.LastWriteTime -gt (Get-Date).AddMinutes(-$ActiveMinutes)) { $attach = $true }
        # A lock that could not be taken means another instance is starting: attach when the file exists.
        if (-not $lock -and $item -and -not $item.PSIsContainer) { $attach = $true }
        Initialize-Logging -LogPath $LogPath -Attach:$attach -VerboseLogging:$VerboseLogging
    }
    finally { Exit-FolderLock -Lock $lock }
}

function Split-CurlSecretArgument {
    <#
    .SYNOPSIS
        Takes the secret options out of a curl.exe argument list and returns them as the text of a curl config file.

    .DESCRIPTION
        The command line of a process can be read by every other process of the computer. A header with a token (Authorization,
        Proxy-Authorization, apiKey, X-Api-Key, Cookie), a user and password, and a bearer token must not be in the arguments.
        The function returns Arguments (the list without those options, with -K - added) and ConfigText (the options as curl
        config lines, for the standard input of curl.exe). ConfigText is empty when the list has no secret. A value with a line
        break is refused, because it would start another config line.
    #>
    param([AllowEmptyCollection()][string[]]$Arguments = @())

    $secretHeader = '^\s*(Authorization|Proxy-Authorization|apiKey|X-Api-Key|X-Auth-Token|Cookie)\s*:'
    # The short options -u and -U differ only in case, so the table compares case-sensitively.
    $valueOptions = New-Object System.Collections.Hashtable([System.StringComparer]::Ordinal)
    foreach ($pair in @(@('-u', 'user'), @('--user', 'user'), @('--proxy-user', 'proxy-user'), @('-U', 'proxy-user'), @('--oauth2-bearer', 'oauth2-bearer'), @('-b', 'cookie'), @('--cookie', 'cookie'))) { $valueOptions[$pair[0]] = $pair[1] }
    $rest = New-Object System.Collections.Generic.List[string]
    $config = New-Object System.Collections.Generic.List[string]
    $list = @($Arguments)
    for ($i = 0; $i -lt $list.Count; $i++) {
        $argument = [string]$list[$i]
        $name = $null
        if (($argument -eq '-H' -or $argument -eq '--header') -and ($i + 1) -lt $list.Count -and ([string]$list[$i + 1]) -match $secretHeader) { $name = 'header' }
        elseif ($valueOptions.ContainsKey($argument) -and ($i + 1) -lt $list.Count) {
            $name = $valueOptions[$argument]
            # A cookie that names a file (no equal sign) is a path, not a secret.
            if ($name -eq 'cookie' -and ([string]$list[$i + 1]) -notmatch '=') { $name = $null }
        }
        if ($null -eq $name) { $rest.Add($argument); continue }
        $value = [string]$list[$i + 1]
        if ($value -match '[\x00-\x1F\x7F]') { throw ('The value of {0} holds a control character and is not passed to curl.exe.' -f $argument) }
        $config.Add($name + ' = "' + $value.Replace('\', '\\').Replace('"', '\"') + '"')
        $i++
    }
    if ($config.Count -eq 0) { return [pscustomobject]@{ Arguments = $list; ConfigText = '' } }
    return [pscustomobject]@{ Arguments = (@('-K', '-') + $rest.ToArray()); ConfigText = (($config -join "`n") + "`n") }
}

function ConvertTo-CommandLineArgument {
    <#
    .SYNOPSIS
        Quotes one value for a Windows command line, by the rules that CommandLineToArgvW reads.
    #>
    param([AllowEmptyString()][string]$Value)
    if ($Value -eq '') { return '""' }
    if ($Value -notmatch '[\s"]') { return $Value }
    $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"', [System.Text.RegularExpressions.RegexOptions]::None, $script:RegexTimeout)
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1', [System.Text.RegularExpressions.RegexOptions]::None, $script:RegexTimeout)
    return '"' + $escaped + '"'
}

function Invoke-CurlProtected {
    <#
    .SYNOPSIS
        Runs curl.exe so that a token, a password or a cookie in the arguments does not appear on the command line.

    .DESCRIPTION
        Splits the secret options out with Split-CurlSecretArgument and passes them as a config text on the standard input
        (-K -). The output is the output of curl.exe and $LASTEXITCODE is its exit code. With no secret in the arguments, the
        call is the same as a direct call.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Runs one call.')]
    param([AllowEmptyCollection()][string[]]$Arguments = @(), [string]$CurlPath = 'curl.exe')

    $split = Split-CurlSecretArgument -Arguments $Arguments
    $curlArguments = [string[]]@($split.Arguments)
    if ($split.ConfigText) {
        # The config text goes to the standard input as UTF-8 bytes with no byte order mark. A pipe from PowerShell depends on
        # the host encoding: Windows PowerShell 5.1 sends ASCII or a byte order mark that curl rejects as an unknown option.
        $info = New-Object System.Diagnostics.ProcessStartInfo
        $info.FileName = $CurlPath
        $info.Arguments = (@($curlArguments | ForEach-Object { ConvertTo-CommandLineArgument -Value $_ }) -join ' ')
        # A relative path in the arguments is relative to the PowerShell location, not to the folder of the process.
        $info.WorkingDirectory = (Get-Location -PSProvider FileSystem).ProviderPath
        $info.UseShellExecute = $false
        $info.CreateNoWindow = $true
        $info.RedirectStandardInput = $true
        $info.RedirectStandardOutput = $true
        $info.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
        # The writer of the redirected input uses the input encoding of the console. With code page 65001 it writes a byte order mark first.
        $savedInput = $null
        try { $savedInput = [Console]::InputEncoding; [Console]::InputEncoding = New-Object System.Text.UTF8Encoding($false) }
        catch { Write-Verbose 'The console input encoding is not available.' }
        try { $process = [System.Diagnostics.Process]::Start($info) }
        finally { if ($savedInput) { try { [Console]::InputEncoding = $savedInput } catch { Write-Verbose 'The console input encoding was not restored.' } } }
        try {
            $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes([string]$split.ConfigText)
            # A curl that ends before it reads the config closes the pipe: its exit code tells what happened.
            try {
                $process.StandardInput.BaseStream.Write($bytes, 0, $bytes.Length)
                $process.StandardInput.BaseStream.Flush()
                $process.StandardInput.Close()
            }
            catch [System.IO.IOException] { Write-Verbose 'curl closed its input before it read the whole config.' }
            $text = $process.StandardOutput.ReadToEnd()
            $process.WaitForExit()
            $global:LASTEXITCODE = $process.ExitCode
        }
        finally { $process.Dispose() }
        if ($text) {
            # One string per line, empty lines kept (a response has an empty line between its headers and its body), as a native call gives.
            $lines = @($text -split "\r?\n")
            if ($lines[-1] -eq '') { $lines = @($lines[0..($lines.Count - 2)]) }
            $lines
        }
    }
    else { & $CurlPath @curlArguments }
}

# The SHA-256 digests that GitHub lists for the assets of the releases that a packager read in this session: the URL of the
# asset (lower case) points at 'sha256:<hex>', or at '' when the release lists none.
$script:ReleaseAssetDigests = @{}

function Register-ReleaseAssetDigest {
    <#
    .SYNOPSIS
        Remembers the digests that GitHub lists for the assets of a release, so that Invoke-DownloadWithRetry checks the
        file that it downloads from one of those assets.
    #>
    [CmdletBinding()]
    param([AllowNull()]$Release)
    if ($null -eq $Release) { return }
    foreach ($asset in @($Release.assets)) {
        if ($null -eq $asset) { continue }
        $url = [string]$asset.browser_download_url
        if ($url) { $script:ReleaseAssetDigests[$url.ToLowerInvariant()] = [string]$asset.digest }
    }
}

function Register-DownloadDigest {
    <#
    .SYNOPSIS
        Registers the SHA-256 digest that a vendor publishes for one download URL. Invoke-DownloadWithRetry checks the file
        against it. An empty digest says the vendor published none: the download logs a warning and goes on.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Url, [AllowEmptyString()][string]$Digest = '')
    $text = $Digest.Trim()
    if ($text -match '^[0-9A-Fa-f]{64}$') { $text = 'sha256:' + $text }
    $script:ReleaseAssetDigests[$Url.Trim().ToLowerInvariant()] = $text
}

function Test-ReleaseAssetDigest {
    <#
    .SYNOPSIS
        Compares a downloaded file with the SHA-256 digest that GitHub lists for the release asset it came from.
    .DESCRIPTION
        A mismatch removes the file and stops with a clear message. A release asset with no digest in the API answer logs a
        warning and goes on. A download that is not a registered release asset is not checked.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Url, [Parameter(Mandatory)][string]$OutFile, [switch]$Quiet)
    $key = $Url.Trim().ToLowerInvariant()
    if (-not $script:ReleaseAssetDigests.ContainsKey($key)) { return }
    $name = [System.IO.Path]::GetFileName($OutFile)
    $digest = [string]$script:ReleaseAssetDigests[$key]
    if ($digest -notmatch '^sha256:(?<h>[0-9A-Fa-f]{64})$') {
        Write-Log ("No SHA-256 digest is published for {0}; the file is not checked against one." -f $name) -Level WARN -Quiet:$Quiet
        return
    }
    $expected = $Matches['h'].ToUpperInvariant()
    $actual = (Get-FileHash -LiteralPath $OutFile -Algorithm SHA256).Hash.ToUpperInvariant()
    if ($actual -ne $expected) {
        Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue
        throw ("The download {0} does not match the SHA-256 digest that the vendor publishes (expected {1}, got {2}). The file was removed and nothing was staged." -f $name, $expected, $actual)
    }
    Write-Log ("SHA-256 digest matches the one published for {0}." -f $name) -Quiet:$Quiet
}

Export-ModuleMember -Function Register-ReleaseAssetDigest, Register-DownloadDigest, Test-ReleaseAssetDigest

# The Authenticode result of each installer that Invoke-DownloadWithRetry checked in this session, by file name (lower case).
$script:DownloadSignatures = @{}

# The file types whose embedded Authenticode signature is checked: executables, installer packages and patches, update and cab
# packages, and app packages.
$script:SignedFileExtensions = @('.exe', '.dll', '.msi', '.msp', '.msm', '.msu', '.cab', '.msix', '.msixbundle', '.appx', '.appxbundle')

function Get-InstallerTrustVerdict {
    <#
    .SYNOPSIS
        The decision of the signature rule for one file, from the Authenticode status and the chain status of the signer.
    .DESCRIPTION
        A signed file is refused only for a bad digest (HashMismatch) or for a signer chain that is revoked or distrusted. A file
        with no signature is Unsigned and goes on as before. A signature that does not chain to a trusted root on this computer,
        an expired certificate and a signature that cannot be read are Unverifiable: they warn and do not refuse, because they
        depend on this computer and show no change of the file. A chain whose revocation cannot be asked (offline) is not
        refused. Returns an object with State (Valid, Unsigned, Unverifiable or Refuse) and Reason.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SignatureStatus,
        [bool]$HasSigner = $true,
        [int]$ChainStatusFlags = 0,
        [bool]$Timestamped = $false
    )
    $revoked = [int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::Revoked
    $distrust = [int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::ExplicitDistrust
    # A reported digest mismatch is refused whether or not a signer certificate came with it.
    if ($SignatureStatus -eq 'HashMismatch') { return [pscustomobject]@{ State = 'Refuse'; Reason = 'HashMismatch' } }
    if ($SignatureStatus -eq 'NotSigned' -or -not $HasSigner) {
        $state = if ($SignatureStatus -eq 'NotSigned') { 'Unsigned' } else { 'Unverifiable' }
        return [pscustomobject]@{ State = $state; Reason = $SignatureStatus }
    }
    if (($ChainStatusFlags -band $revoked) -ne 0) {
        # A timestamped signature that Windows still reads as Valid was made before the revocation: it warns and does not refuse.
        if ($Timestamped -and $SignatureStatus -eq 'Valid') { return [pscustomobject]@{ State = 'Unverifiable'; Reason = 'RevokedAfterSigning' } }
        return [pscustomobject]@{ State = 'Refuse'; Reason = 'Revoked' }
    }
    if (($ChainStatusFlags -band $distrust) -ne 0) { return [pscustomobject]@{ State = 'Refuse'; Reason = 'Distrusted' } }
    if ($SignatureStatus -eq 'Valid') { return [pscustomobject]@{ State = 'Valid'; Reason = 'Valid' } }
    return [pscustomobject]@{ State = 'Unverifiable'; Reason = $SignatureStatus }
}

function Get-SignerChainStatusFlags {
    <#
    .SYNOPSIS
        The combined chain status flags of a signer certificate, with an online revocation request for every certificate
        below the root.
    .DESCRIPTION
        A revocation server that cannot be reached gives no answer (RevocationStatusUnknown or OfflineRevocation), which is not
        a refusal. Returns the flags as an integer; 0 when the chain builds with no problem or cannot be built at all.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
    $chain = New-Object System.Security.Cryptography.X509Certificates.X509Chain
    try {
        $chain.ChainPolicy.RevocationMode = [System.Security.Cryptography.X509Certificates.X509RevocationMode]::Online
        $chain.ChainPolicy.RevocationFlag = [System.Security.Cryptography.X509Certificates.X509RevocationFlag]::ExcludeRoot
        $chain.ChainPolicy.UrlRetrievalTimeout = [TimeSpan]::FromSeconds(15)
        [void]$chain.Build($Certificate)
        $flags = 0
        foreach ($status in $chain.ChainStatus) { $flags = $flags -bor [int]$status.Status }
        return $flags
    }
    catch { return 0 }
    finally {
        $chain.Reset()
        if ($chain -is [System.IDisposable]) { $chain.Dispose() }
    }
}

function Get-SignerCommonName {
    # The common name of a signer certificate subject, or the whole subject when it has none.
    param([AllowEmptyString()][string]$Subject)
    if ($Subject -match '(?:^|,\s*)CN=(?:"(?<q>[^"]+)"|(?<n>[^,]+))') { return $(if ($Matches['q']) { $Matches['q'] } else { $Matches['n'] }).Trim() }
    return $Subject
}

function Assert-InstallerTrust {
    <#
    .SYNOPSIS
        Applies the signature rule to one file and returns its signature record. Throws and removes the file when the rule
        refuses it.
    .DESCRIPTION
        A signed file is checked and refused for a bad digest or for a signer chain that is revoked or distrusted (online
        revocation request through X509Chain). An unsigned file passes as before. A signature that does not chain to a trusted
        root only warns. The SHA-256 of the file is recorded only after a valid signature. With -ExpectedSigner the signer
        common name or organization must be that name; with -RequireSigned an unsigned file is refused too.
        Returns a hashtable with Status, Signer, Thumbprint and, for a valid signature, Sha256 and the checked path.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$ExpectedSigner = '',
        [switch]$RequireSigned,
        [switch]$Quiet,
        [switch]$NoRemove
    )
    $name = [System.IO.Path]::GetFileName($Path) -replace '\.refresh$', ''
    $fail = {
        param([string]$Message)
        # -NoRemove is for a file that the operator owns (a local source file or a tool path): it is refused and left in place.
        if (-not $NoRemove) { Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue }
        throw $Message
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw ("The file {0} is missing, so its signature cannot be checked. Nothing was staged." -f $name) }
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    $status = [string]$signature.Status
    $certificate = $signature.SignerCertificate
    $flags = 0
    if ($certificate -and $status -ne 'HashMismatch' -and $status -ne 'NotSigned') { $flags = Get-SignerChainStatusFlags -Certificate $certificate }
    $verdict = Get-InstallerTrustVerdict -SignatureStatus $status -HasSigner ($null -ne $certificate) -ChainStatusFlags $flags -Timestamped ($null -ne $signature.TimeStamperCertificate)
    if ($verdict.State -eq 'Refuse') {
        & $fail ("The download {0} has an Authenticode signature that does not pass (status: {1}). The file may be damaged or changed after signing. The file was removed and nothing was staged." -f $name, $verdict.Reason)
    }
    if ($verdict.State -eq 'Valid') {
        $signer = Get-SignerCommonName -Subject ([string]$certificate.Subject)
        if ($ExpectedSigner) {
            $organization = ''
            if ([string]$certificate.Subject -match '(?:^|,\s*)O=(?:"(?<q>[^"]+)"|(?<n>[^,]+))') { $organization = $(if ($Matches['q']) { $Matches['q'] } else { $Matches['n'] }).Trim() }
            if ($signer -ne $ExpectedSigner -and $organization -ne $ExpectedSigner) {
                & $fail ("The file {0} is signed by '{1}', not by '{2}'. The file was removed and nothing was staged." -f $name, $signer, $ExpectedSigner)
            }
        }
        $thumbprint = [string]$certificate.Thumbprint
        $sha256 = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
        Write-Log ("Authenticode signature of {0}: Valid, signer {1}, thumbprint {2}." -f $name, $signer, $thumbprint) -Quiet:$Quiet
        return @{ Status = 'Valid'; Signer = $signer; Thumbprint = $thumbprint; Sha256 = $sha256 }
    }
    if ($RequireSigned -or $ExpectedSigner) {
        & $fail ("The file {0} has no valid Authenticode signature (status: {1}). It must be signed by {2}. The file was removed and nothing was staged." -f $name, $verdict.Reason, $(if ($ExpectedSigner) { $ExpectedSigner } else { 'its vendor' }))
    }
    if ($verdict.State -eq 'Unsigned') { Write-Log ("{0} is not signed; the file is not checked by signature." -f $name) -Level WARN -Quiet:$Quiet }
    else { Write-Log ("The signature of {0} could not be checked (status: {1}); the file is not checked by signature." -f $name, $verdict.Reason) -Level WARN -Quiet:$Quiet }
    return @{ Status = [string]$verdict.Reason; Signer = ''; Thumbprint = '' }
}

function Test-DownloadedInstallerSignature {
    <#
    .SYNOPSIS
        Checks the Authenticode signature of a downloaded file with the signature rule and records the signer and the
        thumbprint.
    .DESCRIPTION
        Applies to EXE, DLL, MSI, MSP, MSM, MSU, CAB, MSIX and APPX files. -Extension names the type when the file has a
        side name such as a .refresh file. The rule is in Assert-InstallerTrust: a bad digest or a revoked or distrusted
        chain removes the file and stops; an unsigned file passes with a warning.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Extension = '',
        [string]$ExpectedSigner = '',
        [switch]$RequireSigned,
        [switch]$Quiet
    )
    $ext = if ($Extension) { $Extension.ToLowerInvariant() } else { [System.IO.Path]::GetExtension($Path).ToLowerInvariant() }
    if ($script:SignedFileExtensions -notcontains $ext) { return }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return }
    $name = [System.IO.Path]::GetFileName($Path) -replace '\.refresh$', ''
    $record = Assert-InstallerTrust -Path $Path -ExpectedSigner $ExpectedSigner -RequireSigned:$RequireSigned -Quiet:$Quiet
    $script:DownloadSignatures[$name.ToLowerInvariant()] = $record
}

function Get-RecordedInstallerSignature {
    # The signature record of an installer that Invoke-DownloadWithRetry checked, or $null.
    [CmdletBinding()]
    param([AllowEmptyString()][AllowNull()][string]$FileName)
    if ([string]::IsNullOrWhiteSpace($FileName)) { return $null }
    $key = ([System.IO.Path]::GetFileName($FileName)).ToLowerInvariant()
    if ($script:DownloadSignatures.ContainsKey($key)) { return $script:DownloadSignatures[$key] }
    return $null
}
Export-ModuleMember -Function Test-DownloadedInstallerSignature, Get-RecordedInstallerSignature, Assert-InstallerTrust, Get-InstallerTrustVerdict, Get-SignerChainStatusFlags, Expand-ArchiveBounded, Read-BoundedText, ConvertTo-SafeXml, Invoke-BoundedProcess, Assert-StageManifestTrusted, Get-StageFolderTrustProblem

function Invoke-CurlDownload {
    <#
    .SYNOPSIS
        Runs curl.exe with the given arguments and gives its exit code. A function of its own so that a test can replace it.
    #>
    param([Parameter(Mandatory)][string[]]$Arguments)

    # Windows PowerShell 5.1 turns curl's stderr text into a terminating error under ErrorAction Stop,
    # which skipped the exit code check and the fallback. Read the exit code instead.
    $savedEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { Invoke-CurlProtected -Arguments $Arguments 2>$null } finally { $ErrorActionPreference = $savedEap }
    return $LASTEXITCODE
}

function Get-AppPackagerUserAgent {
    # The User-Agent text that Invoke-WebRequest of this host sends, built the same way, so that a vendor or a CDN that
    # refuses a request without one answers as before. Windows PowerShell 5.1: "Mozilla/5.0 (Windows NT; Windows NT 10.0;
    # en-US) WindowsPowerShell/5.1.x". PowerShell 7: "Mozilla/5.0 (Windows NT 10.0; Microsoft Windows 10.0.x; en-US)
    # PowerShell/7.x". A test compares the text with the one that Invoke-WebRequest sends to a listener.
    $version = [System.Environment]::OSVersion.Version.ToString(2)
    $culture = [System.Globalization.CultureInfo]::CurrentCulture.Name
    if ($PSVersionTable.PSEdition -eq 'Core') {
        return ('Mozilla/5.0 (Windows NT {0}; {1}; {2}) PowerShell/{3}' -f $version, [System.Runtime.InteropServices.RuntimeInformation]::OSDescription, $culture, $PSVersionTable.PSVersion)
    }
    return ('Mozilla/5.0 (Windows NT; Windows NT {0}; {1}) WindowsPowerShell/{2}' -f $version, $culture, $PSVersionTable.PSVersion)
}

function Get-DownloadFailureText {
    # The cause of a failed HttpClient call, always one of a fixed set of sentences. Windows PowerShell 5.1 shows only "One or
    # more errors occurred." for a Task failure, so every inner exception is read. The text of a .NET exception is never
    # passed on: it can hold a host name, a port or a query. An unknown cause gives "The download failed (<type name>)."
    param([Parameter(Mandatory)][System.Exception]$Exception)
    $chain = New-Object System.Collections.Generic.List[object]
    $e = $Exception
    while ($e -and $chain.Count -lt 20) { $chain.Add($e); $e = $e.InnerException }
    foreach ($e in $chain) {
        if ($e -is [System.TimeoutException]) { return [string]$e.Message }
    }
    foreach ($e in $chain) {
        if ($e -is [System.Net.Sockets.SocketException]) {
            switch ($e.SocketErrorCode) {
                'ConnectionRefused' { return 'The server refused the connection.' }
                { $_ -in 'HostNotFound', 'NoData', 'TryAgain' } { return 'The host name does not resolve.' }
                'TimedOut' { return 'The connection timed out.' }
                { $_ -in 'NetworkUnreachable', 'HostUnreachable' } { return 'The network or the host cannot be reached.' }
                { $_ -in 'ConnectionReset', 'ConnectionAborted', 'Shutdown', 'Disconnecting' } { return 'The server closed the connection.' }
            }
        }
    }
    foreach ($e in $chain) {
        if ($e -is [System.Net.WebException]) {
            switch ($e.Status) {
                'NameResolutionFailure' { return 'The host name does not resolve.' }
                'ConnectFailure' { return 'The connection did not open.' }
                { $_ -in 'SecureChannelFailure', 'TrustFailure' } { return 'The TLS handshake failed.' }
                'Timeout' { return 'The connection timed out.' }
                { $_ -in 'ConnectionClosed', 'ReceiveFailure', 'SendFailure', 'KeepAliveFailure', 'PipelineFailure' } { return 'The server closed the connection.' }
            }
        }
        if ($e -is [System.Security.Authentication.AuthenticationException]) { return 'The TLS handshake failed.' }
        if ($e -is [System.IO.IOException] -and ([string]$e.Message) -match '(?i)handshake|\bSSL\b|\bTLS\b|secure channel|certificate') { return 'The TLS handshake failed.' }
    }
    foreach ($e in $chain) {
        if ($e -is [System.IO.IOException] -and ([string]$e.Message) -match '(?i)forcibly closed|connection.*(closed|reset|aborted)|unexpected EOF|prematurely') { return 'The server closed the connection.' }
        if ($e -is [System.Net.Http.HttpRequestException] -and ([string]$e.Message) -match 'status code does not indicate success: (\d{3})') { return ('The server answered with status {0}.' -f $Matches[1]) }
    }
    return ('The download failed ({0}).' -f $chain[$chain.Count - 1].GetType().Name)
}

$script:VersionQueryMode = $false
# Limits of Invoke-QueryCurl, in seconds. A test sets other values in the module scope.
$script:QueryCurlConnectSec = 30
$script:QueryCurlMaxTimeSec = 120

function Enter-VersionQueryMode {
    <#
    .SYNOPSIS
        Marks the packager that runs as a latest version check, so that the downloads of Invoke-DownloadWithRetry wait at
        most 30 seconds for a connection.
    .DESCRIPTION
        Every packager calls this first in its -GetLatestVersionOnly branch, so the limit also holds when a person or a script
        starts the packager with that switch. The mark is a variable of this module, not of the process: every packager
        imports the module again with -Force when it starts, which clears the mark, so a stage in the same console after a
        query has no connect limit. The app and Invoke-AppPackagerBuild.ps1 start the query as a child process and set the
        environment variable APP_PACKAGER_VERSION_QUERY for that child only. The direct reads of pages and APIs have their
        limits through Invoke-QueryCurl.
    #>
    $script:VersionQueryMode = $true
}

function Invoke-QueryCurl {
    <#
    .SYNOPSIS
        Runs curl.exe for a read of a page, an API answer or the headers of a file in a version query, with a limit for the
        connection and a limit for the whole read.
    .DESCRIPTION
        Takes the arguments of curl.exe as they are (a list inside the arguments is spread). The limits come first, so an
        argument of the caller (--max-time) replaces them. The output is the output of curl.exe, and $LASTEXITCODE is its exit
        code. A download of a file does not use this function: it goes through Invoke-DownloadWithRetry.
    #>
    $flat = New-Object System.Collections.Generic.List[string]
    foreach ($argument in $args) {
        if ($argument -is [System.Array]) { foreach ($inner in $argument) { $flat.Add([string]$inner) } }
        else { $flat.Add([string]$argument) }
    }
    $all = @('--connect-timeout', [string]$script:QueryCurlConnectSec, '--max-time', [string]$script:QueryCurlMaxTimeSec) + $flat.ToArray()
    $savedEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { Invoke-CurlProtected -Arguments $all } finally { $ErrorActionPreference = $savedEap }
    $code = $LASTEXITCODE
    Set-Variable -Name LASTEXITCODE -Value $code -Scope Global
}

function Invoke-BoundedWebDownload {
    <#
    .SYNOPSIS
        Downloads a file through the system proxy and gives up when TimeoutSec seconds in total have passed.

    .DESCRIPTION
        Invoke-WebRequest -TimeoutSec limits only the wait for the headers, so a body that trickles in has no end. This
        function waits for the headers and for every read of the body with the time that is left, and throws when it is
        used up. It starts no job and no runspace and calls no script block on another thread.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$OutFile,
        [Parameter(Mandatory)][ValidateRange(1, 3600)][double]$TimeoutSec
    )

    Add-Type -AssemblyName System.Net.Http -ErrorAction Stop
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $handler = New-Object System.Net.Http.HttpClientHandler
    $client = $null; $response = $null; $stream = $null; $file = $null
    try {
        try {
            $handler.AllowAutoRedirect = $true
            $handler.MaxAutomaticRedirections = 20
            [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
            $handler.Proxy = [System.Net.WebRequest]::DefaultWebProxy
            $client = New-Object System.Net.Http.HttpClient($handler)
            $client.Timeout = [System.Threading.Timeout]::InfiniteTimeSpan
            $client.DefaultRequestHeaders.UserAgent.ParseAdd((Get-AppPackagerUserAgent))

            $task = $client.GetAsync($Url, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead)
            if (-not $task.Wait([int][math]::Max(1, ($TimeoutSec - $timer.Elapsed.TotalSeconds) * 1000))) {
                $client.CancelPendingRequests()
                throw (New-Object System.TimeoutException(('The server sent no answer in {0} seconds.' -f $TimeoutSec)))
            }
            $response = $task.Result
            [void]$response.EnsureSuccessStatusCode()
            $streamTask = $response.Content.ReadAsStreamAsync()
            if (-not $streamTask.Wait([int][math]::Max(1, ($TimeoutSec - $timer.Elapsed.TotalSeconds) * 1000))) { throw (New-Object System.TimeoutException(('The transfer passed {0} seconds.' -f $TimeoutSec))) }
            $stream = $streamTask.Result
            $file = [System.IO.File]::Create($OutFile)
            $buffer = New-Object byte[] 81920
            while ($true) {
                $read = $stream.ReadAsync($buffer, 0, $buffer.Length)
                if (-not $read.Wait([int][math]::Max(1, ($TimeoutSec - $timer.Elapsed.TotalSeconds) * 1000))) { throw (New-Object System.TimeoutException(('The transfer passed {0} seconds.' -f $TimeoutSec))) }
                if ($read.Result -le 0) { break }
                $file.Write($buffer, 0, $read.Result)
            }
        }
        catch { throw (Get-DownloadFailureText -Exception $_.Exception) }
    }
    finally {
        if ($file) { $file.Dispose() }
        if ($stream) { $stream.Dispose() }
        if ($response) { $response.Dispose() }
        if ($client) { $client.Dispose() }
        $handler.Dispose()
    }
}

function Invoke-DownloadWithRetry {
    <#
    .SYNOPSIS
        Downloads a file through curl.exe, falling back to Invoke-WebRequest, with
        a single retry on failure.

    .DESCRIPTION
        curl.exe is primary (curl.exe -L --fail --silent --show-error -o <file> <url>):
        the in-box Schannel build trusts the Windows certificate store and
        negotiates modern TLS regardless of per-machine .NET registry state.

        When curl fails, the attempt falls back to Invoke-WebRequest, which
        discovers WinINET/system proxy settings curl does not read. The
        fallback sends default credentials to the system proxy (Kerberos/NTLM
        auth proxies) and suppresses the 5.1 progress bar that cripples
        download throughput. TLS 1.2 is forced at module import.

        With -MaxTimeSec the whole call, curl and the fallback together, ends inside that time. The fallback then runs
        through Invoke-BoundedWebDownload with the time that is left. A curl transfer that used all of the time (exit code
        28 after about -MaxTimeSec seconds) does not start the fallback. Exit code 28 after a shorter time is a connection
        that did not open, and the fallback still runs for it.

        Throws on final failure (both methods, all attempts).

        Does NOT wrap scraping/variable-capture calls or URL-resolution calls.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Url,

        [Parameter(Mandatory)]
        [string]$OutFile,

        [string[]]$ExtraCurlArgs = @(),

        [int]$RetryCount = 1,

        [int]$RetryDelaySec = 5,

        # Seconds to wait for a connection (curl; the fallback without -MaxTimeSec). -1 (default): 30 in a latest version check (the
        # mark of Enter-VersionQueryMode, or the environment variable APP_PACKAGER_VERSION_QUERY=1 that the app sets for the child), and no limit otherwise, so
        # that the download of a stage keeps its own pace. 0: the limit of the tool.
        # MaxTimeSec: seconds that the call may take in total, 0 for no limit.
        [ValidateRange(-1, 3600)][int]$ConnectTimeoutSec = -1,

        [ValidateRange(0, 3600)][int]$MaxTimeSec = 0,

        # The type that the signature check reads when the file has a side name (a .refresh file), and the signer that the
        # signature must name. -RequireSigned refuses an unsigned file.
        [string]$SignatureExtension = '',
        [string]$ExpectedSigner = '',
        [switch]$RequireSigned,

        # The most bytes that the transfer may deliver; curl stops a larger file. A download that stays below a minimum
        # speed for the stall time is stopped too.
        [long]$MaxFileBytes = 8589934592,

        [switch]$Quiet
    )

    $Url = ConvertTo-SafeCurlUrl $Url
    $signatureArgs = @{ Quiet = $Quiet }
    if ($SignatureExtension) { $signatureArgs['Extension'] = $SignatureExtension }
    if ($ExpectedSigner) { $signatureArgs['ExpectedSigner'] = $ExpectedSigner }
    if ($RequireSigned) { $signatureArgs['RequireSigned'] = $true }
    if ($ConnectTimeoutSec -lt 0) { $ConnectTimeoutSec = if ($script:VersionQueryMode -or $env:APP_PACKAGER_VERSION_QUERY -eq '1') { 30 } else { 0 } }

    $maxAttempts = 1 + $RetryCount
    $lastCurlExit = 0
    $fallbackTried = $false
    $total = [System.Diagnostics.Stopwatch]::StartNew()

    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        if ($MaxTimeSec -gt 0 -and $total.Elapsed.TotalSeconds -ge $MaxTimeSec - 1) { break }
        if ($attempt -gt 1) {
            Write-Log ("Retrying download (attempt {0} of {1}) after {2}s delay..." -f $attempt, $maxAttempts, $RetryDelaySec) -Level WARN -Quiet:$Quiet
            Start-Sleep -Seconds $RetryDelaySec
        }

        $limitArgs = @()
        if ($ConnectTimeoutSec -gt 0) { $limitArgs += @('--connect-timeout', [string]$ConnectTimeoutSec) }
        $curlLimit = 0
        if ($MaxTimeSec -gt 0) {
            $curlLimit = [int][math]::Max(1, [math]::Floor($MaxTimeSec - $total.Elapsed.TotalSeconds))
            $limitArgs += @('--max-time', [string]$curlLimit)
        }
        # A redirect of an https address stays on https. The size and the stall limits end a transfer that never finishes.
        $protoArgs = @('--globoff', '--max-filesize', [string]$MaxFileBytes, '--speed-limit', '1024', '--speed-time', '120')
        if ($Url -match '^(?i)https://') { $protoArgs += @('--proto-redir', '=https') }
        $allArgs = @('-L', '--fail', '--silent', '--show-error') + $protoArgs + $limitArgs + $ExtraCurlArgs + @('-o', $OutFile, $Url)
        $curlTimer = [System.Diagnostics.Stopwatch]::StartNew()
        $exitCode = Invoke-CurlDownload -Arguments $allArgs
        $curlSeconds = $curlTimer.Elapsed.TotalSeconds

        if ($exitCode -eq 0) {
            Test-ReleaseAssetDigest -Url $Url -OutFile $OutFile -Quiet:$Quiet
            Test-DownloadedInstallerSignature -Path $OutFile @signatureArgs
            return
        }

        $lastCurlExit = $exitCode
        if ($exitCode -eq 63) {
            # curl stopped at the size limit. A second download through .NET would take the same file without the limit.
            if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
            throw ('Download failed: the file is larger than the limit of {0} bytes. Download address: {1}' -f $MaxFileBytes, $Url)
        }
        if ($exitCode -eq 28 -and $curlLimit -gt 0 -and $curlSeconds -ge ($curlLimit - 2)) {
            # The total time ran out inside curl. No time is left for the fallback.
            Write-Log ("curl.exe stopped after {0} seconds (exit code 28, the time limit); the transfer is not repeated through Invoke-WebRequest." -f [int][math]::Round($curlSeconds)) -Level WARN -Quiet:$Quiet
            if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
            if ($attempt -lt $maxAttempts) { Write-Log ("Download attempt {0} failed. Will retry." -f $attempt) -Level WARN -Quiet:$Quiet }
            continue
        }
        # curl exit codes that name a TLS, certificate or protocol refusal. A second attempt through .NET would take a weaker
        # check, so these end the attempt: only a connect, name, time or reset failure falls back.
        $tlsRefusals = @(1, 35, 51, 53, 54, 58, 59, 60, 64, 66, 77, 80, 82, 83, 90, 91, 95)
        if ($exitCode -in $tlsRefusals) {
            if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue }
            # A refusal does not change on a retry.
            throw ("Download failed: curl.exe stopped on a TLS, certificate or protocol error (exit code {0}). Invoke-WebRequest is not tried, because it checks less. Download address: {1}" -f $exitCode, $Url)
        }
        Write-Log ("curl.exe failed (exit code {0}); falling back to Invoke-WebRequest." -f $exitCode) -Level WARN -Quiet:$Quiet

        # curl leaves a partial file when the transfer dies mid-stream; remove
        # it so a fallback/retry never passes integrity checks with torn content.
        if (Test-Path -LiteralPath $OutFile) {
            Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue
        }

        $left = 0
        if ($MaxTimeSec -gt 0) {
            $left = $MaxTimeSec - $total.Elapsed.TotalSeconds
            if ($left -lt 2) {
                Write-Log 'No time is left for Invoke-WebRequest.' -Level WARN -Quiet:$Quiet
                continue
            }
        }

        $fallbackTried = $true
        $savedProgress = $ProgressPreference
        # The .NET stack does not check revocation unless it is told to, and the curl attempt did.
        $savedRevocation = [System.Net.ServicePointManager]::CheckCertificateRevocationList
        [System.Net.ServicePointManager]::CheckCertificateRevocationList = $true
        try {
            # Authenticated system proxies (the environments where curl fails)
            # reject anonymous CONNECT; hand the default proxy our credentials.
            [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials

            # 5.1 redraws the progress bar per buffer read; silencing it is the
            # difference between KB/s and full line speed on large installers.
            $ProgressPreference = 'SilentlyContinue'

            if ($MaxTimeSec -gt 0) {
                Invoke-BoundedWebDownload -Url $Url -OutFile $OutFile -TimeoutSec $left
            }
            else {
                $webArgs = @{ Uri = $Url; OutFile = $OutFile; UseBasicParsing = $true; ErrorAction = 'Stop' }
                if ($ConnectTimeoutSec -gt 0) { $webArgs['TimeoutSec'] = $ConnectTimeoutSec }
                Invoke-WebRequest @webArgs
            }

            if ((Get-Item -LiteralPath $OutFile).Length -gt $MaxFileBytes) {
                Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue
                throw ('The download is larger than the limit of {0} bytes.' -f $MaxFileBytes)
            }
            Write-Log "Download succeeded through Invoke-WebRequest fallback." -Quiet:$Quiet
            Test-ReleaseAssetDigest -Url $Url -OutFile $OutFile -Quiet:$Quiet
            Test-DownloadedInstallerSignature -Path $OutFile @signatureArgs
            return
        }
        catch {
            Write-Log ("Invoke-WebRequest fallback failed: {0}" -f $_.Exception.Message) -Level WARN -Quiet:$Quiet
            if (Test-Path -LiteralPath $OutFile) {
                Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue
            }
        }
        finally {
            $ProgressPreference = $savedProgress
            [System.Net.ServicePointManager]::CheckCertificateRevocationList = $savedRevocation
        }

        if ($attempt -lt $maxAttempts) {
            Write-Log ("Download attempt {0} failed through both curl.exe and Invoke-WebRequest. Will retry." -f $attempt) -Level WARN -Quiet:$Quiet
        }
    }

    # curl exit code 6: the host name does not resolve. The cause is the vendor (an outage or a removed download host).
    if ($lastCurlExit -eq 6) {
        $failedHost = try { ([System.Uri]$Url).Host } catch { $Url }
        $msg = "Download failed: the vendor download host does not resolve ($failedHost). The vendor site can be down, or the vendor removed the host. Try again later. Download address: $Url"
    }
    elseif ($fallbackTried) {
        $msg = "Download failed after $maxAttempts attempt(s) via both curl.exe and Invoke-WebRequest: $Url"
    }
    else {
        $msg = "Download failed after $maxAttempts attempt(s) via curl.exe (the time limit of $MaxTimeSec seconds ran out): $Url"
    }
    Write-Log $msg -Level ERROR -Quiet:$Quiet
    throw $msg
}

function Get-RemoteFileStamp {
    <#
    .SYNOPSIS
        A text that names one state of a file on a server: its size, entity tag and change time from a HEAD request.
        Empty when the request fails or the server does not tell the size and one more of the three.

    .DESCRIPTION
        The request goes through HttpClient with the credentials of the user for the system proxy, as the download
        fallback does, so it works where curl.exe does not see the proxy. A redirect is followed, and the headers of the
        last response count. The text has the form content-length=N|etag=...|last-modified=... (only the headers present).
        A caller that keeps the text with a downloaded file can read the file again while the text is unchanged.

        The request asks for the file as it is stored (Accept-Encoding identity) and the client does not unpack an answer.
        Invoke-WebRequest -Headers does not replace the default Accept-Encoding of PowerShell 7, and a compressed answer has
        no content-length, so that route gave an empty stamp on 7 and a full stamp on 5.1.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [ValidateRange(1, 600)][int]$TimeoutSec = 20
    )

    $handler = $null; $client = $null; $request = $null; $response = $null
    try {
        $Url = ConvertTo-SafeCurlUrl $Url
        Add-Type -AssemblyName System.Net.Http -ErrorAction Stop
        [System.Net.WebRequest]::DefaultWebProxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
        $handler = New-Object System.Net.Http.HttpClientHandler
        $handler.AllowAutoRedirect = $true
        $handler.MaxAutomaticRedirections = 10
        $handler.AutomaticDecompression = [System.Net.DecompressionMethods]::None
        $handler.Proxy = [System.Net.WebRequest]::DefaultWebProxy
        $client = New-Object System.Net.Http.HttpClient($handler)
        $client.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
        $request = New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::Head, $Url)
        [void]$request.Headers.TryAddWithoutValidation('Accept-Encoding', 'identity')
        $request.Headers.UserAgent.ParseAdd((Get-AppPackagerUserAgent))
        $response = $client.SendAsync($request, [System.Net.Http.HttpCompletionOption]::ResponseHeadersRead).GetAwaiter().GetResult()
        [void]$response.EnsureSuccessStatusCode()

        $found = @{}
        $sets = @($response.Headers)
        if ($response.Content) { $sets += $response.Content.Headers }
        foreach ($set in $sets) {
            foreach ($pair in $set) { $found[([string]$pair.Key).ToLowerInvariant()] = (@($pair.Value) -join ',') }
        }
        $parts = @()
        $hasLength = $false
        foreach ($name in 'content-length', 'etag', 'last-modified') {
            $value = $found[$name]
            if ([string]::IsNullOrWhiteSpace($value)) { continue }
            if ($name -eq 'content-length') { $hasLength = $true }
            $parts += ('{0}={1}' -f $name, $value.Trim())
        }
        if (-not $hasLength -or $parts.Count -lt 2) { return '' }
        return ($parts -join '|')
    }
    catch { return '' }
    finally {
        if ($response) { $response.Dispose() }
        if ($request) { $request.Dispose() }
        if ($client) { $client.Dispose() }
        if ($handler) { $handler.Dispose() }
    }
}
Export-ModuleMember -Function Get-RemoteFileStamp

function Invoke-CachedDownload {
    <#
    .SYNOPSIS
        Downloads a fixed-name file once, then refreshes it only when the
        server reports a newer copy.

    .DESCRIPTION
        For vendor URLs that always serve the current release under one file
        name. The first call downloads; later calls send the cached file's
        timestamp as If-Modified-Since, so an unchanged release costs one
        round trip and a new release replaces the cache. The saved file keeps
        the server's Last-Modified time so the condition stays exact. A
        failed refresh keeps the cached file and logs a warning.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$OutFile,
        [switch]$Quiet,
        [string]$DownloadRoot = $env:APP_PACKAGER_DOWNLOAD_ROOT
    )

    # Per-profile staging points -DownloadRoot at a profile subfolder, which
    # would otherwise re-download the same vendor file once per profile. The
    # shared cache keeps one copy keyed by URL plus file name; the profile's
    # own path still receives the file, so callers see today's layout. Without
    # a known download root there is no shared cache and the file is fetched
    # into its own path exactly as before.
    $cacheRoot = Get-SharedDownloadCacheRootSafe -DownloadRoot $DownloadRoot
    if ($cacheRoot) {
        $cached = Join-Path $cacheRoot (Get-SharedDownloadCacheKey -Url $Url -FileName (Split-Path -Leaf $OutFile))
        # The lock covers the copy too, so a second run cannot replace the cache file while it is copied.
        $cacheLock = Enter-FolderLock -Path $cached
        try {
            Invoke-CachedDownloadToPath -Url $Url -OutFile $cached -Quiet:$Quiet
            Copy-Item -LiteralPath $cached -Destination $OutFile -Force -ErrorAction Stop
            # The If-Modified-Since condition reads the file's timestamp, so the
            # copy must carry the server's Last-Modified time, not the copy time.
            (Get-Item -LiteralPath $OutFile).LastWriteTimeUtc = (Get-Item -LiteralPath $cached).LastWriteTimeUtc
        }
        finally { Exit-FolderLock -Lock $cacheLock }
        return
    }
    Invoke-CachedDownloadToPath -Url $Url -OutFile $OutFile -Quiet:$Quiet
}

function Get-SharedDownloadCacheRootSafe {
    <#
    .SYNOPSIS
        The shared download cache folder, or $null when none is configured.
    #>
    param([AllowEmptyString()][AllowNull()][string]$DownloadRoot)

    if ([string]::IsNullOrWhiteSpace($DownloadRoot)) { return $null }
    if (-not (Get-Command -Name Get-SharedDownloadCacheRoot -ErrorAction SilentlyContinue)) { return $null }
    try {
        $root = [string](Get-SharedDownloadCacheRoot -DownloadRoot $DownloadRoot)
    }
    catch {
        Write-Log ("Shared download cache unavailable; caching per download root: {0}" -f $_.Exception.Message) -Level WARN
        return $null
    }
    if ([string]::IsNullOrWhiteSpace($root)) { return $null }
    if (-not (Test-Path -LiteralPath $root)) { New-Item -ItemType Directory -Path $root -Force -ErrorAction Stop | Out-Null }
    return $root
}

function Get-SharedDownloadCacheKey {
    <#
    .SYNOPSIS
        Cache file name for a URL plus its download file name.

    .DESCRIPTION
        Two vendors can serve the same file name, and one vendor can serve
        different content under one name per channel, so the key carries a
        digest of the URL as well as the readable file name.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$FileName
    )
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Url))
    }
    finally {
        $sha.Dispose()
    }
    $digest = (($bytes[0..7] | ForEach-Object { $_.ToString('x2') }) -join '')
    return ('{0}-{1}' -f $digest, $FileName)
}

function Invoke-CachedDownloadToPath {
    <#
    .SYNOPSIS
        The conditional download itself, against one concrete path.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$OutFile,
        [switch]$Quiet
    )

    # Two runs of the same packager share the cache file and its .refresh side file: the second waits for the first.
    $cacheLock = Enter-FolderLock -Path $OutFile
    try { Invoke-CachedDownloadToPathLocked -Url $Url -OutFile $OutFile -Quiet:$Quiet }
    finally { Exit-FolderLock -Lock $cacheLock }
}

function Invoke-CachedDownloadToPathLocked {
    param(
        [Parameter(Mandatory)][string]$Url,
        [Parameter(Mandatory)][string]$OutFile,
        [switch]$Quiet
    )

    if (-not (Test-Path -LiteralPath $OutFile)) {
        Write-Log "Downloading                  : $Url" -Quiet:$Quiet
        Invoke-DownloadWithRetry -Url $Url -OutFile $OutFile -Quiet:$Quiet -ExtraCurlArgs @('-R')
        return
    }

    # The refresh lands in a side file: a 304 writes nothing, a failure removes
    # only the side file, and the cache is replaced only by a complete download.
    $refresh = $OutFile + '.refresh'
    if (Test-Path -LiteralPath $refresh) { Remove-Item -LiteralPath $refresh -Force -ErrorAction SilentlyContinue }
    Write-Log "Cached download present; refreshing only if newer." -Quiet:$Quiet
    try {
        # The side file has the extension .refresh: the signature check reads the type of the cache file, so a refresh gets the
        # same check as the first download.
        Invoke-DownloadWithRetry -Url $Url -OutFile $refresh -Quiet:$Quiet -ExtraCurlArgs @('-R', '-z', $OutFile) -SignatureExtension ([System.IO.Path]::GetExtension($OutFile))
    }
    catch {
        Write-Log ("Cached download kept; refresh failed: {0}" -f $_.Exception.Message) -Level WARN -Quiet:$Quiet
        return
    }

    if (Test-Path -LiteralPath $refresh) {
        Move-Item -LiteralPath $refresh -Destination $OutFile -Force -ErrorAction Stop
        Write-Log "Cached download replaced by a newer release." -Quiet:$Quiet
    }
    else {
        Write-Log "Cached download is current." -Quiet:$Quiet
    }
}

# ---------------------------------------------------------------------------
# TLS 1.2 enforcement
# ---------------------------------------------------------------------------

# TLS 1.2 stays on and TLS 1.3 is added where this build of .NET has it, so the process default does not fall back to older ones.
$tlsProtocols = [Net.SecurityProtocolType]::Tls12
if ([enum]::GetNames([Net.SecurityProtocolType]) -contains 'Tls13') { $tlsProtocols = $tlsProtocols -bor [Net.SecurityProtocolType]::Tls13 }
[Net.ServicePointManager]::SecurityProtocol = $tlsProtocols

function Get-ProfileContentScope {
    <#
    .SYNOPSIS
        The profile-scoped suffix for network content folders.

    .DESCRIPTION
        Two profiles of one application at one vendor version must never write to the
        same network folder. The scope comes from the run snapshot the caller inherits,
        so every path helper resolves the same value without a packager change. The
        virtual default profile has no suffix and keeps today's paths byte for byte.
    #>
    param([AllowNull()][string]$SnapshotPath = $env:APP_PACKAGER_RUN_SNAPSHOT)

    $empty = [pscustomobject]@{ ProfileId = 'default'; Name = ''; Suffix = '' }
    if ([string]::IsNullOrWhiteSpace($SnapshotPath) -or -not (Test-Path -LiteralPath "FileSystem::$SnapshotPath")) { return $empty }

    try { $snapshot = Get-Content -LiteralPath $SnapshotPath -Raw | ConvertFrom-Json }
    catch { return $empty }

    $profileId = ''
    if ($snapshot.PSObject.Properties['ProfileId']) { $profileId = [string]$snapshot.ProfileId }
    if ([string]::IsNullOrWhiteSpace($profileId) -or $profileId -eq 'default') { return $empty }

    $name = ''
    if ($snapshot.PSObject.Properties['Profile'] -and $snapshot.Profile -and
        $snapshot.Profile.PSObject.Properties['Name']) {
        $name = [string]$snapshot.Profile.Name
    }
    $suffix = ($name -replace '[^A-Za-z0-9._-]', '').TrimEnd([char]'.', [char]' ')
    if ([string]::IsNullOrWhiteSpace($suffix)) {
        $suffix = ($profileId -replace '[^A-Za-z0-9._-]', '')
        if ($suffix.Length -gt 8) { $suffix = $suffix.Substring(0, 8) }
    }
    return [pscustomobject]@{ ProfileId = $profileId; Name = $name; Suffix = $suffix }
}

function Get-ProfileScopedVersionFolder {
    <#
    .SYNOPSIS
        The version folder name for the current profile scope.
    #>
    param(
        [Parameter(Mandatory)][string]$Version,
        [AllowEmptyString()][string]$ProfileSuffix = (Get-ProfileContentScope).Suffix
    )
    if ([string]::IsNullOrWhiteSpace($ProfileSuffix)) { return $Version }
    return ('{0}-{1}' -f $Version, $ProfileSuffix)
}

function ConvertTo-SafePathSegment {
    <#
    .SYNOPSIS
        Turns an identity string into one folder name, or '' when nothing
        usable remains.

    .DESCRIPTION
        Removes path separators, drive and wildcard characters and control
        characters, collapses whitespace, and trims trailing dots and spaces
        (Windows strips them, so the stored name would differ from the
        requested one). A result made only of dots is refused, and a reserved
        device name gets a trailing underscore, so the segment can never climb
        out of or alias the folder it is joined to.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Value)

    if ($null -eq $Value) { return '' }
    $segment = (($Value -replace '[\\/:*?"<>|\x00-\x1F]', '') -replace '\s+', ' ').Trim()
    $segment = $segment.TrimEnd([char]'.', [char]' ')
    if ($segment -eq '' -or $segment -match '^\.+$') { return '' }
    if ($segment -match '^(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') { $segment += '_' }
    return $segment
}

function Assert-SafePathSegment {
    <#
    .SYNOPSIS
        Throws unless a value is one plain folder name.
    #>
    param(
        [AllowNull()][AllowEmptyString()][string]$Value,
        [Parameter(Mandatory)][string]$Label
    )

    if ([string]::IsNullOrWhiteSpace($Value) -or $Value -match '[\\/:*?"<>|\x00-\x1F]' -or $Value.Trim() -match '^\.+$') {
        throw "$Label '$Value' is not a usable folder name."
    }
}

function Assert-PathUnderRoot {
    <#
    .SYNOPSIS
        Throws unless a path resolves to a location beneath a root folder.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Root
    )

    $fullRoot = [System.IO.Path]::GetFullPath($Root).TrimEnd([char]'\', [char]'/') + '\'
    $fullPath = [System.IO.Path]::GetFullPath($Path)
    if (-not $fullPath.StartsWith($fullRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Path '$fullPath' is outside the root folder '$fullRoot'."
    }
}

function Get-NetworkContentPath {
    <#
    .SYNOPSIS
        Creates and returns the network content folder for one application
        version in the configured share layout.

    .DESCRIPTION
        Nested (default): <FileServerPath>\Applications\<Vendor>\<App>\<Version>
        Flat:             <FileServerPath>\Applications\<Vendor>-<App>-<Version>

        Both layouts live under Applications\. Nested keeps an app's version
        folders adjacent (retention pruning deletes old version folders in
        place); Flat serves org conventions that mandate one folder per
        package. The layout choice must stay consistent across a site: mixing
        them leaves content split across two trees.
    #>
    param(
        [Parameter(Mandatory)][string]$FileServerPath,
        [Parameter(Mandatory)][string]$VendorFolder,
        [Parameter(Mandatory)][string]$AppFolder,
        [Parameter(Mandatory)][string]$Version,
        [ValidateSet('Nested', 'Flat')][string]$Layout = 'Nested',
        [AllowEmptyString()][string]$ProfileSuffix = (Get-ProfileContentScope).Suffix
    )

    Assert-SafePathSegment -Value $VendorFolder -Label 'Vendor folder'
    Assert-SafePathSegment -Value $AppFolder -Label 'Application folder'
    Assert-SafePathSegment -Value $Version -Label 'Version folder'

    # The version segment carries the profile scope in both layouts, so the stage, the
    # integrity check, the network sync and the deployment type all resolve one path.
    $versionFolder = Get-ProfileScopedVersionFolder -Version $Version -ProfileSuffix $ProfileSuffix

    if ($Layout -eq 'Flat') {
        $appsRoot    = Join-Path $FileServerPath 'Applications'
        $contentPath = Join-Path $appsRoot (('{0}-{1}-{2}' -f $VendorFolder, $AppFolder, $versionFolder).TrimEnd([char]'.', [char]' '))
        Initialize-Folder -Path $appsRoot -NoProtect
        Initialize-Folder -Path $contentPath -NoProtect
        return $contentPath
    }

    $appRoot     = Get-NetworkAppRoot -FileServerPath $FileServerPath -VendorFolder $VendorFolder -AppFolder $AppFolder
    $contentPath = Join-Path $appRoot $versionFolder
    Initialize-Folder -Path $contentPath -NoProtect
    return $contentPath
}

# ---------------------------------------------------------------------------
# Environment & pre-flight checks
# ---------------------------------------------------------------------------

function Test-IsAdmin {
    try {
        $identity  = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        Write-Log "Admin check failed: $($_.Exception.Message)" -Level WARN
        return $false
    }
}

function Get-AppPackagerRootPreferences {
    $prefsPath = Join-Path $PSScriptRoot '..\AppPackager.preferences.json'
    if (-not (Test-Path -LiteralPath $prefsPath)) { return $null }

    try {
        $raw = Get-Content -LiteralPath $prefsPath -Raw -Encoding UTF8 -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
        return ($raw | ConvertFrom-Json -ErrorAction Stop)
    }
    catch {
        return $null
    }
}


function Resolve-CMProviderMachineName {
    param([string]$ProviderMachineName)

    if (-not [string]::IsNullOrWhiteSpace($ProviderMachineName)) {
        return $ProviderMachineName.Trim()
    }

    if (-not [string]::IsNullOrWhiteSpace($env:APP_PACKAGER_CM_PROVIDER)) {
        return $env:APP_PACKAGER_CM_PROVIDER.Trim()
    }

    $prefs = Get-AppPackagerRootPreferences
    if ($prefs) {
        foreach ($propName in @('ProviderMachineName','ServerFQDN','ProviderServer')) {
            $prop = $prefs.PSObject.Properties[$propName]
            if ($prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
                return ([string]$prop.Value).Trim()
            }
        }
        if ($prefs.MECM) {
            foreach ($propName in @('ProviderMachineName','ServerFQDN','ProviderServer')) {
                $prop = $prefs.MECM.PSObject.Properties[$propName]
                if ($prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
                    return ([string]$prop.Value).Trim()
                }
            }
        }
    }

    return $null
}


function Connect-CMSite {
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [string]$ProviderMachineName = $null
    )
    # Resolution stays app-side: preferences, the AdminUI connect script,
    # and APP_PACKAGER_CM_PROVIDER feed Resolve-CMProviderMachineName; the
    # drive and session mechanics live in SuiteCommon. Site verification
    # stays off: packager runs never queried the site on connect.
    $provider = Resolve-CMProviderMachineName -ProviderMachineName $ProviderMachineName
    if ([string]::IsNullOrWhiteSpace($provider) -and
        -not (Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue)) {
        Write-Log "Configuration Manager PSDrive '$SiteCode' is not available and no provider computer name is configured. Set Site server / SMS Provider in Options > Connections > ConfigMgr, copy the ProviderMachineName value from the AdminUI connect script, or set APP_PACKAGER_CM_PROVIDER." -Level ERROR
        return $false
    }
    return (SuiteCommon\Connect-CMSite -SiteCode $SiteCode -SMSProvider $provider -SkipSiteVerification)
}

function Protect-StageFolder {
    <#
    .SYNOPSIS
        Gives a folder that this run created a private ACL: no inherited rights, full control for SYSTEM, for Administrators and
        for the current user.
    .DESCRIPTION
        A folder under C:\ inherits write rights for every signed-in user on a default Windows install. The stage tree holds the
        installers, the wrappers and the manifest that the Package phase trusts, so another user must not write there. A failure
        to set the ACL (a drive that is not NTFS) logs a warning and does not stop the run.
    #>
    param([Parameter(Mandatory)][string]$Path)
    try {
        $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $icacls = Join-Path $env:SystemRoot 'System32\icacls.exe'
        $null = & $icacls $Path '/inheritance:r' '/grant:r' '*S-1-5-18:(OI)(CI)F' '*S-1-5-32-544:(OI)(CI)F' ('*{0}:(OI)(CI)F' -f $sid) 2>&1
        if ($LASTEXITCODE -ne 0) { Write-Log ("The ACL of the stage folder {0} could not be set (icacls exit code {1}); it keeps the inherited rights." -f $Path, $LASTEXITCODE) -Level WARN }
    }
    catch { Write-Log ("The ACL of the stage folder {0} could not be set: {1}" -f $Path, $_.Exception.Message) -Level WARN }
}

function Initialize-Folder {
    # -NoProtect is for a content source that the site server and the distribution points read: it keeps the inherited rights.
    param([Parameter(Mandatory)][string]$Path, [switch]$NoProtect)

    $origLocation = Get-Location
    try {
        Set-Location C: -ErrorAction Stop
        if (-not (Test-Path -LiteralPath $Path)) {
            # The first folder that this call creates is protected: it is the root of what the run writes. A folder that already
            # exists keeps its rights, and a share is left to its own ACL.
            $firstNew = $null
            if (-not $NoProtect -and $Path -match '^[A-Za-z]:\\') {
                $probe = $Path.TrimEnd('\')
                while ($probe -and -not (Test-Path -LiteralPath $probe)) { $firstNew = $probe; $probe = Split-Path -Path $probe -Parent }
            }
            New-Item -ItemType Directory -Path $Path -Force | Out-Null
            if ($firstNew -and (Test-Path -LiteralPath $firstNew)) { Protect-StageFolder -Path $firstNew }
        }
    }
    finally {
        Set-Location $origLocation -ErrorAction SilentlyContinue
    }
}

function Get-StageFolderTrustProblem {
    <#
    .SYNOPSIS
        The reason a stage folder cannot be trusted as written by this user, or an empty string.
    .DESCRIPTION
        A folder is a problem when its owner is not the current user, Administrators or SYSTEM, or when it grants a right to
        write to Users, Authenticated Users or Everyone.
    #>
    param([Parameter(Mandatory)][string]$Folder)
    try {
        $acl = Get-Acl -LiteralPath "FileSystem::$Folder" -ErrorAction Stop
        $ownerSid = $acl.GetOwner([System.Security.Principal.SecurityIdentifier]).Value
        $mine = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        if ($ownerSid -notin @($mine, 'S-1-5-32-544', 'S-1-5-18', 'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464')) {
            return ('the folder is owned by {0}' -f $ownerSid)
        }
        $write = [System.Security.AccessControl.FileSystemRights]::WriteData -bor [System.Security.AccessControl.FileSystemRights]::AppendData -bor
            [System.Security.AccessControl.FileSystemRights]::Delete -bor [System.Security.AccessControl.FileSystemRights]::DeleteSubdirectoriesAndFiles -bor
            [System.Security.AccessControl.FileSystemRights]::ChangePermissions -bor [System.Security.AccessControl.FileSystemRights]::TakeOwnership
        foreach ($rule in $acl.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier])) {
            if ($rule.AccessControlType -ne 'Allow') { continue }
            # Write access for any account other than this user, Administrators, SYSTEM, TrustedInstaller and CREATOR OWNER needs the seal.
            if ($rule.IdentityReference.Value -in @($mine, 'S-1-5-32-544', 'S-1-5-18', 'S-1-3-0', 'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464')) { continue }
            if (($rule.FileSystemRights -band $write) -ne 0) { return ('the folder grants write access to {0}' -f $rule.IdentityReference.Value) }
        }
    }
    catch { return ('the folder rights could not be read: {0}' -f $_.Exception.Message) }
    return ''
}

function Get-StageSealPath {
    # The per-user record of the stage manifest that the Stage phase wrote: one small file per manifest path.
    param([Parameter(Mandatory)][string]$ManifestPath)
    $base = if ($env:APP_PACKAGER_SEAL_ROOT) { $env:APP_PACKAGER_SEAL_ROOT }
    elseif ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA 'AppPackager\stage-seals' }
    else { Join-Path ([System.IO.Path]::GetTempPath()) 'AppPackager\stage-seals' }
    $key = [System.IO.Path]::GetFullPath($ManifestPath).ToLowerInvariant()
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $hex = ([System.BitConverter]::ToString($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($key))) -replace '-', '') }
    finally { $sha.Dispose() }
    return (Join-Path $base ($hex + '.seal'))
}

function Write-StageSeal {
    # Records the SHA-256 of a stage manifest in the data folder of the current user, outside the stage tree.
    param([Parameter(Mandatory)][string]$ManifestPath, [Parameter(Mandatory)][byte[]]$Bytes)
    try {
        $seal = Get-StageSealPath -ManifestPath $ManifestPath
        $folder = Split-Path -Path $seal -Parent
        if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        # The digest is of the bytes that the Stage phase wrote, not of what the path holds after the write.
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { $hash = [System.BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') } finally { $sha.Dispose() }
        Set-Content -LiteralPath $seal -Value $hash -Encoding ASCII -ErrorAction Stop
    }
    catch {
        # A folder that needs the seal and has none makes a later Package run fail, so Stage fails now.
        $needs = Get-StageFolderTrustProblem -Folder (Split-Path -Path ([System.IO.Path]::GetFullPath($ManifestPath)) -Parent)
        if ($needs) { throw ("The stage record could not be written ({0}), and the stage folder needs it: {1}" -f $_.Exception.Message, $needs) }
        Write-Log ("The stage record could not be written: {0}" -f $_.Exception.Message) -Level WARN
    }
}

function Assert-StageManifestTrusted {
    <#
    .SYNOPSIS
        Stops the Package phase when a stage manifest sits in a folder that other users can write and the Stage phase of this user
        left no matching record of it.
    .DESCRIPTION
        A folder that only the current user, Administrators and SYSTEM can write needs no record. In any other folder the manifest
        must equal the one that the Stage phase of this user wrote, so a manifest and payload that another user planted are
        refused. The fix is to run the Stage phase again.
    #>
    param([Parameter(Mandatory)][string]$ManifestPath, [byte[]]$Bytes)
    $folder = Split-Path -Path ([System.IO.Path]::GetFullPath($ManifestPath)) -Parent
    $problem = Get-StageFolderTrustProblem -Folder $folder
    if (-not $problem) { return }
    $seal = Get-StageSealPath -ManifestPath $ManifestPath
    $expected = ''
    if (Test-Path -LiteralPath $seal) { $expected = (Get-Content -LiteralPath $seal -Raw -ErrorAction SilentlyContinue).Trim() }
    # With -Bytes the digest is of the bytes that the caller parses, so no change between the check and the read can pass.
    if ($PSBoundParameters.ContainsKey('Bytes')) {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try { $actual = [System.BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') } finally { $sha.Dispose() }
    }
    else { $actual = (Get-FileHash -LiteralPath $ManifestPath -Algorithm SHA256).Hash }
    if ($expected -and $expected -eq $actual) {
        Write-Log ("The stage folder {0} can be changed by others ({1}); its manifest equals the one that this user staged." -f $folder, $problem) -Level WARN
        return
    }
    throw ("The stage folder {0} can be changed by others ({1}), and its manifest is not the one that the Stage phase of this user wrote. Run the Stage phase again, or fix the folder rights." -f $folder, $problem)
}

function Expand-ArchiveBounded {
    <#
    .SYNOPSIS
        Extracts a ZIP with every read bounded: the number of entries, the expanded bytes and the ratio of expanded to
        compressed bytes. An entry that leaves the destination refuses the whole archive.
    .DESCRIPTION
        The bytes that the stream produces are counted, not the sizes that the ZIP declares. An entry with a drive letter, a
        stream colon, a rooted name or a path that resolves outside the destination stops the extraction. Files written so far
        are removed when the extraction stops. -TestOnly reads every entry and writes nothing.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$DestinationPath,
        [int]$MaxEntries = 20000,
        [long]$MaxBytes = 4294967296,
        [int]$MaxRatio = 1000,
        [switch]$TestOnly
    )
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw ('The archive does not exist: {0}' -f $Path) }
    $zipName = [System.IO.Path]::GetFileName($Path)
    $zipLength = [math]::Max(1L, (Get-Item -LiteralPath $Path).Length)
    $root = [System.IO.Path]::GetFullPath($DestinationPath).TrimEnd('\') + '\'
    $written = New-Object System.Collections.Generic.List[string]
    # One run at a time writes a destination folder: a second run (a version check next to a Stage run) waits for the first, so
    # neither reads a half-written tree.
    $folderLock = Enter-FolderLock -Path $root
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
        if ($zip.Entries.Count -gt $MaxEntries) { throw ('The archive {0} has {1} entries; the limit is {2}.' -f $zipName, $zip.Entries.Count, $MaxEntries) }
        if (-not $TestOnly) { [void][System.IO.Directory]::CreateDirectory($root) }
        $total = 0L
        $buffer = New-Object byte[] 1048576
        foreach ($entry in $zip.Entries) {
            $name = $entry.FullName.Replace('/', '\')
            if ($name.Contains(':') -or $name.StartsWith('\')) { throw ("The archive {0} has the entry '{1}' with a drive, a stream or a rooted name." -f $zipName, $entry.FullName) }
            $target = [System.IO.Path]::GetFullPath($root + $name)
            if (-not $target.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw ("The archive {0} has the entry '{1}' that leaves the destination folder." -f $zipName, $entry.FullName)
            }
            $isFolder = $name.EndsWith('\')
            if ($isFolder) { if (-not $TestOnly) { [void][System.IO.Directory]::CreateDirectory($target) }; continue }
            $in = $entry.Open()
            $out = $null
            try {
                if (-not $TestOnly) {
                    [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($target))
                    $out = [System.IO.File]::Create($target)
                    $written.Add($target)
                }
                while (($read = $in.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    $total += $read
                    if ($total -gt $MaxBytes) { throw ('The archive {0} expands to more than {1} bytes.' -f $zipName, $MaxBytes) }
                    if ($total -gt 67108864 -and ($total / [double]$zipLength) -gt $MaxRatio) { throw ('The archive {0} expands more than {1} times its size.' -f $zipName, $MaxRatio) }
                    if ($out) { $out.Write($buffer, 0, $read) }
                }
            }
            finally {
                if ($out) { $out.Dispose() }
                $in.Dispose()
            }
        }
    }
    catch {
        foreach ($file in $written) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
        throw
    }
    finally {
        if ($zip) { $zip.Dispose() }
        Exit-FolderLock -Lock $folderLock
    }
}

function Read-BoundedText {
    <#
    .SYNOPSIS
        Reads a text stream to its end and throws when it is longer than MaxChars.
    #>
    param([Parameter(Mandatory)][System.IO.TextReader]$Reader, [int]$MaxChars = 1048576)
    $buffer = New-Object char[] ($MaxChars + 1)
    $count = 0
    while ($count -lt $buffer.Length) {
        $read = $Reader.Read($buffer, $count, $buffer.Length - $count)
        if ($read -le 0) { break }
        $count += $read
    }
    if ($count -gt $MaxChars) { throw ('The text is longer than {0} characters.' -f $MaxChars) }
    return (New-Object System.String -ArgumentList $buffer, 0, $count)
}

function ConvertTo-SafeXml {
    <#
    .SYNOPSIS
        Parses XML text with DTD processing prohibited and the document size limited.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text, [long]$MaxCharacters = 1048576)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.MaxCharactersInDocument = $MaxCharacters
    $stringReader = New-Object System.IO.StringReader($Text)
    $xmlReader = [System.Xml.XmlReader]::Create($stringReader, $settings)
    try {
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Load($xmlReader)
        return $document
    }
    finally { $xmlReader.Dispose(); $stringReader.Dispose() }
}

function Initialize-BoundedStreamReader {
    # The reader type compiles once for each process.
    if ('AppPackager.BoundedStreamReader' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Text;
using System.Threading;
namespace AppPackager {
    public sealed class BoundedStreamReader {
        private readonly StringBuilder text = new StringBuilder();
        private readonly Thread thread;
        private readonly int limit;
        private BoundedStreamReader(TextReader reader, int limit) {
            this.limit = limit;
            thread = new Thread(() => {
                char[] buffer = new char[8192];
                int read;
                try {
                    while ((read = reader.Read(buffer, 0, buffer.Length)) > 0) {
                        lock (text) { int room = this.limit - text.Length; if (room > 0) { text.Append(buffer, 0, Math.Min(room, read)); } }
                    }
                } catch (IOException) { } catch (ObjectDisposedException) { }
            });
            thread.IsBackground = true;
            thread.Start();
        }
        public static BoundedStreamReader Start(TextReader reader, int limit) { return new BoundedStreamReader(reader, limit); }
        public string GetText(int waitMilliseconds) { thread.Join(waitMilliseconds); lock (text) { return text.ToString(); } }
    }
}
'@
}

function Invoke-BoundedProcess {
    <#
    .SYNOPSIS
        Runs a program with its own input closed, both output streams read, and a time limit; a program that passes the limit is
        stopped with its child processes.
    .DESCRIPTION
        Returns an object with ExitCode, StdOut, StdErr and TimedOut. Each stream keeps at most MaxOutputChars characters. The
        arguments are quoted by the rules of CommandLineToArgvW, so a value with a quote or a space stays one argument.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [string[]]$ArgumentList = @(),
        [int]$TimeoutSec = 300,
        [int]$MaxOutputChars = 1048576,
        [string]$WorkingDirectory = ''
    )
    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $FilePath
    $startInfo.Arguments = (@($ArgumentList | ForEach-Object { SuiteCommon\ConvertTo-SuiteNativeArgument -Value ([string]$_) }) -join ' ')
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardInput = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    if ($WorkingDirectory) { $startInfo.WorkingDirectory = $WorkingDirectory }
    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    try {
        [void]$process.Start()
        # The run keeps the process, so Cancel stops it with its children.
        Register-RunChild -Process $process
        $process.StandardInput.Close()
        # The readers keep the first MaxOutputChars characters and drain the rest, so a program that prints without end cannot
        # fill the memory before the time limit.
        Initialize-BoundedStreamReader
        $outReader = [AppPackager.BoundedStreamReader]::Start($process.StandardOutput, $MaxOutputChars)
        $errReader = [AppPackager.BoundedStreamReader]::Start($process.StandardError, $MaxOutputChars)
        $timedOut = -not $process.WaitForExit($TimeoutSec * 1000)
        if ($timedOut) {
            Stop-ProcessTreeById -ProcessId $process.Id
            [void]$process.WaitForExit(10000)
        }
        $stdout = $outReader.GetText(10000)
        $stderr = $errReader.GetText(10000)
        $code = if ($timedOut) { -1 } else { $process.ExitCode }
        return [pscustomobject]@{ ExitCode = $code; StdOut = $stdout; StdErr = $stderr; TimedOut = $timedOut }
    }
    finally {
        try { Unregister-RunChild -ProcessId $process.Id } catch { $null = $_ }
        $process.Dispose()
    }
}

function Test-NetworkShareAccess {
    param([Parameter(Mandatory)][string]$Path)

    $origLocation = Get-Location
    try {
        Set-Location C: -ErrorAction Stop

        if (-not (Test-Path -LiteralPath $Path -ErrorAction SilentlyContinue)) {
            Write-Log "Network path does not exist or is inaccessible: $Path" -Level ERROR
            return $false
        }

        try {
            $tmp = Join-Path $Path ("_write_test_{0}.txt" -f (Get-Random))
            Set-Content -LiteralPath $tmp -Value "test" -Encoding ASCII -ErrorAction Stop
            Remove-Item -LiteralPath $tmp -ErrorAction Stop
            return $true
        }
        catch {
            Write-Log "Network share is not writable: $Path ($($_.Exception.Message))" -Level ERROR
            return $false
        }
    }
    finally {
        Set-Location $origLocation -ErrorAction SilentlyContinue
    }
}

# ---------------------------------------------------------------------------
# ConfigMgr helpers
# ---------------------------------------------------------------------------

function Get-BurnBundleId {
    param([Parameter(Mandatory)][string]$Path)

    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try {
        $reader = New-Object System.IO.BinaryReader($stream)
        if ($stream.Length -lt 0x40 -or $reader.ReadUInt16() -ne 0x5A4D) { return $null }
        $stream.Position = 0x3C
        $peOffset = $reader.ReadInt32()
        if ($peOffset -lt 0 -or $peOffset + 24 -gt $stream.Length) { return $null }
        $stream.Position = $peOffset
        if ($reader.ReadUInt32() -ne 0x00004550) { return $null }
        $stream.Position = $peOffset + 6
        $sectionCount = $reader.ReadUInt16()
        $stream.Position = $peOffset + 20
        $optionalHeaderSize = $reader.ReadUInt16()
        $sectionTable = $peOffset + 24 + $optionalHeaderSize
        for ($i = 0; $i -lt $sectionCount; $i++) {
            $entry = $sectionTable + (40 * $i)
            if ($entry + 40 -gt $stream.Length) { return $null }
            $stream.Position = $entry
            $name = [System.Text.Encoding]::ASCII.GetString($reader.ReadBytes(8)).TrimEnd([char]0)
            if ($name -ne '.wixburn') { continue }
            $stream.Position = $entry + 20
            $rawOffset = $reader.ReadUInt32()
            if ($rawOffset + 24 -gt $stream.Length) { return $null }
            $stream.Position = $rawOffset
            if ($reader.ReadUInt32() -ne 0x00F14300) { return $null }
            [void]$reader.ReadUInt32()
            return ('{{{0}}}' -f ([guid]::new($reader.ReadBytes(16))).ToString().ToLowerInvariant())
        }
        return $null
    }
    finally {
        $stream.Dispose()
    }
}
function Get-MsiPropertyMap {
    param([Parameter(Mandatory)][string]$MsiPath)

    $installer = $null
    $db = $null
    $view = $null
    $record = $null

    try {
        $installer = New-Object -ComObject WindowsInstaller.Installer
        $db = $installer.GetType().InvokeMember("OpenDatabase", "InvokeMethod", $null, $installer, @($MsiPath, 0))

        $wanted = @("ProductName", "ProductVersion", "Manufacturer", "ProductCode")
        $map = @{}

        foreach ($p in $wanted) {
            $sql  = "SELECT `Value` FROM `Property` WHERE `Property`='$p'"
            $view = $db.GetType().InvokeMember("OpenView", "InvokeMethod", $null, $db, @($sql))
            $view.GetType().InvokeMember("Execute", "InvokeMethod", $null, $view, $null) | Out-Null
            $record = $view.GetType().InvokeMember("Fetch", "InvokeMethod", $null, $view, $null)

            if ($null -ne $record) {
                $val = $record.GetType().InvokeMember("StringData", "GetProperty", $null, $record, 1)
                $map[$p] = $val
            }
            else {
                $map[$p] = $null
            }
        }

        return $map
    }
    finally {
        foreach ($o in @($record, $view, $db, $installer)) {
            if ($null -ne $o -and [System.Runtime.InteropServices.Marshal]::IsComObject($o)) {
                [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) | Out-Null
            }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# ---------------------------------------------------------------------------
# ARP (Add/Remove Programs) registry discovery
# ---------------------------------------------------------------------------

function Find-UninstallEntry {
    <#
    .SYNOPSIS
        Searches the ARP uninstall registry keys for a product by DisplayName.

    .DESCRIPTION
        Searches both native and WOW6432Node uninstall registry paths for entries
        matching the given DisplayName pattern. Returns the registry key path
        (relative, ready for New-CMDetectionClauseRegistryKeyValue), DisplayVersion,
        Publisher, and uninstall strings.

        Supports retry/polling for installers that register asynchronously.
    #>
    param(
        [Parameter(Mandatory)][string]$DisplayNamePattern,

        [string]$ExpectedVersion,

        [int]$MaxRetries = 1,

        [int]$RetryDelaySec = 0
    )

    $uninstallRoots = @(
        @{ Path = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"; Is64Bit = $true },
        @{ Path = "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"; Is64Bit = $false }
    )

    $found = $null

    for ($attempt = 1; $attempt -le $MaxRetries; $attempt++) {
        if ($attempt -gt 1) {
            Write-Log ("Registry poll attempt {0}/{1} - sleeping {2}s..." -f $attempt, $MaxRetries, $RetryDelaySec) -Level WARN
            Start-Sleep -Seconds $RetryDelaySec
        }

        $candidates = @()

        foreach ($root in $uninstallRoots) {
            $keys = Get-ChildItem -Path $root.Path -ErrorAction SilentlyContinue
            if (-not $keys) { continue }

            foreach ($k in $keys) {
                $props = Get-ItemProperty -Path $k.PSPath -ErrorAction SilentlyContinue
                $dn = $props.DisplayName
                if ([string]::IsNullOrWhiteSpace($dn)) { continue }

                if ($dn -like $DisplayNamePattern) {
                    $regRelative = ($root.Path -replace '^HKLM:\\', '') + '\' + $k.PSChildName

                    $candidates += [pscustomobject]@{
                        RegistryKeyRelative  = $regRelative
                        DisplayName          = $dn
                        DisplayVersion       = $props.DisplayVersion
                        Publisher            = $props.Publisher
                        UninstallString      = $props.UninstallString
                        QuietUninstallString = $props.QuietUninstallString
                        Is64Bit              = $root.Is64Bit
                    }
                }
            }
        }

        if ($candidates.Count -gt 0) {
            if ($ExpectedVersion) {
                $match = $candidates | Where-Object { $_.DisplayVersion -eq $ExpectedVersion } | Select-Object -First 1
                if ($match) { $found = $match; break }
            }

            $found = $candidates | Select-Object -First 1
            break
        }
    }

    return $found
}

# ---------------------------------------------------------------------------
# Stage manifest
# ---------------------------------------------------------------------------

function Get-StageFileHashes {
    <#
    .SYNOPSIS
        Computes SHA256 + size metadata for files under a stage folder.

    .DESCRIPTION
        Returns an ordered list of RelativePath/Sha256/Size records. Relative
        paths use backslashes so manifest data is stable across callers. The
        stage manifest itself is excluded by default because it is the recorder.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [string[]]$Exclude = @('stage-manifest.json')
    )

    if (-not (Test-Path -LiteralPath $Root)) {
        throw "Stage root not found: $Root"
    }

    $rootItem = Get-Item -LiteralPath $Root -ErrorAction Stop
    if (-not $rootItem.PSIsContainer) {
        throw "Stage root is not a directory: $Root"
    }

    $rootFull = $rootItem.FullName.TrimEnd('\', '/')
    $excludeSet = @{}
    foreach ($item in @($Exclude)) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        $normalized = ([string]$item).TrimStart('\', '/') -replace '/', '\'
        $excludeSet[$normalized.ToLowerInvariant()] = $true
    }

    $records = New-Object System.Collections.Generic.List[object]
    $files = @(Get-ChildItem -LiteralPath $rootFull -File -Recurse -Force -ErrorAction Stop | Sort-Object FullName)
    foreach ($file in $files) {
        $relative = $file.FullName.Substring($rootFull.Length).TrimStart('\', '/') -replace '/', '\'
        if ($excludeSet.ContainsKey($relative.ToLowerInvariant())) { continue }

        $hash = Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256 -ErrorAction Stop
        $records.Add([pscustomobject]@{
            RelativePath = $relative
            Sha256       = $hash.Hash.ToUpperInvariant()
            Size         = [Int64]$file.Length
        })
    }

    return @($records.ToArray())
}

function Compare-StageFileHashes {
    <#
    .SYNOPSIS
        Compares a folder tree to expected stage-manifest file hashes.

    .DESCRIPTION
        Returns a result object instead of throwing so callers can decide
        whether to hard-fail or warn. Missing expected hash lists are treated as
        a soft-landing pass for pre-1.0.7 manifests.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [AllowNull()][object[]]$Expected,
        [string[]]$Exclude = @('stage-manifest.json'),
        [switch]$AllowExtra
    )

    if ($null -eq $Expected) {
        return [pscustomobject]@{
            Pass          = $true
            Skipped       = $true
            Reason        = 'Stage manifest does not contain FileHashes.'
            Missing       = @()
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = 0
            ActualCount   = 0
            Root          = $Root
        }
    }

    if (-not (Test-Path -LiteralPath $Root)) {
        return [pscustomobject]@{
            Pass          = $false
            Skipped       = $false
            Reason        = "Stage root not found: $Root"
            Missing       = @($Expected)
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = @($Expected).Count
            ActualCount   = 0
            Root          = $Root
        }
    }

    $expectedMap = @{}
    foreach ($entry in @($Expected)) {
        if ($null -eq $entry -or [string]::IsNullOrWhiteSpace([string]$entry.RelativePath)) { continue }
        $relative = ([string]$entry.RelativePath).TrimStart('\', '/') -replace '/', '\'
        $expectedMap[$relative.ToLowerInvariant()] = [pscustomobject]@{
            RelativePath = $relative
            Sha256       = ([string]$entry.Sha256).ToUpperInvariant()
            Size         = [Int64]$entry.Size
        }
    }

    $actual = @(Get-StageFileHashes -Root $Root -Exclude $Exclude)
    $actualMap = @{}
    foreach ($entry in $actual) {
        $actualMap[[string]$entry.RelativePath.ToLowerInvariant()] = $entry
    }

    $missing = New-Object System.Collections.Generic.List[object]
    $mismatches = New-Object System.Collections.Generic.List[object]
    foreach ($key in $expectedMap.Keys) {
        $expectedEntry = $expectedMap[$key]
        if (-not $actualMap.ContainsKey($key)) {
            $missing.Add($expectedEntry)
            continue
        }

        $actualEntry = $actualMap[$key]
        if ([Int64]$actualEntry.Size -ne [Int64]$expectedEntry.Size -or
            ([string]$actualEntry.Sha256).ToUpperInvariant() -ne ([string]$expectedEntry.Sha256).ToUpperInvariant()) {
            $mismatches.Add([pscustomobject]@{
                RelativePath   = $expectedEntry.RelativePath
                ExpectedSha256 = $expectedEntry.Sha256
                ActualSha256   = $actualEntry.Sha256
                ExpectedSize   = [Int64]$expectedEntry.Size
                ActualSize     = [Int64]$actualEntry.Size
            })
        }
    }

    $extra = New-Object System.Collections.Generic.List[object]
    if (-not $AllowExtra) {
        foreach ($key in $actualMap.Keys) {
            if (-not $expectedMap.ContainsKey($key)) {
                $extra.Add($actualMap[$key])
            }
        }
    }

    $missingArray = @($missing.ToArray())
    $mismatchArray = @($mismatches.ToArray())
    $extraArray = @($extra.ToArray())

    return [pscustomobject]@{
        Pass          = ($missingArray.Count -eq 0 -and $mismatchArray.Count -eq 0 -and $extraArray.Count -eq 0)
        Skipped       = $false
        Reason        = ''
        Missing       = $missingArray
        Mismatches    = $mismatchArray
        Extra         = $extraArray
        ExpectedCount = $expectedMap.Count
        ActualCount   = $actual.Count
        Root          = $Root
    }
}

function Compare-StageFileLengths {
    <#
    .SYNOPSIS
        Checks that each expected file exists under a folder with the expected length.

    .DESCRIPTION
        Reads no file content: it looks at file names and lengths only. Used for
        the content on the network share, except for the one SHA-256 pass of
        Compare-ShareFileHashes when its setting is on. A manifest entry
        without a Size is checked for existence only. The result has the same
        shape as the result of Compare-StageFileHashes; Extra is always empty.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [AllowNull()][object[]]$Expected
    )

    if ($null -eq $Expected) {
        return [pscustomobject]@{
            Pass          = $true
            Skipped       = $true
            Reason        = 'Stage manifest does not contain FileHashes.'
            Missing       = @()
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = 0
            ActualCount   = 0
            Root          = $Root
        }
    }

    if (-not (Test-Path -LiteralPath $Root)) {
        return [pscustomobject]@{
            Pass          = $false
            Skipped       = $false
            Reason        = "Content folder not found: $Root"
            Missing       = @($Expected)
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = @($Expected).Count
            ActualCount   = 0
            Root          = $Root
        }
    }

    $missing = New-Object System.Collections.Generic.List[object]
    $mismatches = New-Object System.Collections.Generic.List[object]
    $expectedCount = 0
    $actualCount = 0
    foreach ($entry in @($Expected)) {
        if ($null -eq $entry -or [string]::IsNullOrWhiteSpace([string]$entry.RelativePath)) { continue }
        $expectedCount++
        $relative = ([string]$entry.RelativePath).TrimStart('\', '/') -replace '/', '\'
        $path = Join-Path $Root $relative
        $item = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
        if ($null -eq $item -or $item.PSIsContainer) {
            $missing.Add([pscustomobject]@{ RelativePath = $relative })
            continue
        }

        $actualCount++
        $hasSize = $entry.PSObject.Properties.Name -contains 'Size' -and $null -ne $entry.Size
        if ($hasSize -and [Int64]$item.Length -ne [Int64]$entry.Size) {
            $mismatches.Add([pscustomobject]@{
                RelativePath = $relative
                ExpectedSize = [Int64]$entry.Size
                ActualSize   = [Int64]$item.Length
            })
        }
    }

    $missingArray = @($missing.ToArray())
    $mismatchArray = @($mismatches.ToArray())
    return [pscustomobject]@{
        Pass          = ($missingArray.Count -eq 0 -and $mismatchArray.Count -eq 0)
        Skipped       = $false
        Reason        = ''
        Missing       = $missingArray
        Mismatches    = $mismatchArray
        Extra         = @()
        ExpectedCount = $expectedCount
        ActualCount   = $actualCount
        Root          = $Root
    }
}

function Get-VerifyShareContentSetting {
    <#
    .SYNOPSIS
        Returns the setting ContentDistribution.VerifyShareContent; $false when it is not set.

    .DESCRIPTION
        Takes the value that the window hands to the packager process in
        APP_PACKAGER_VERIFY_SHARE_CONTENT (1 or 0). Without it, reads
        AppPackager.preferences.json in the folder of the application, the file
        that a packager process reads for the other ContentDistribution settings.
        Off is the default: a missing file, a missing key and a value that is not a
        boolean all give $false. A file that exists but cannot be read or parsed
        also gives $false, with a warning in the log.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    # The window hands its own value to each packager process (APP_PACKAGER_VERIFY_SHARE_CONTENT, 1 or 0),
    # so another window that saves the file, or a packagers folder in another place, changes nothing during
    # a run. Without a handed value the preferences file is read.
    $handed = [string]$env:APP_PACKAGER_VERIFY_SHARE_CONTENT
    if ($handed -eq '1') { return $true }
    if ($handed -eq '0') { return $false }

    $prefs = Get-AppPackagerRootPreferences
    if ($null -eq $prefs) {
        $prefsPath = Join-Path $PSScriptRoot '..\AppPackager.preferences.json'
        if (Test-Path -LiteralPath $prefsPath) {
            Write-Log ("Share content SHA-256        : the setting could not be read from '{0}'; the SHA-256 check is off" -f $prefsPath) -Level WARN
        }
        return $false
    }
    if (-not $prefs.PSObject.Properties['ContentDistribution'] -or $null -eq $prefs.ContentDistribution) { return $false }
    $cd = $prefs.ContentDistribution
    if (-not $cd.PSObject.Properties['VerifyShareContent'] -or $cd.VerifyShareContent -isnot [bool]) { return $false }
    return [bool]$cd.VerifyShareContent
}

function Format-ShareFileSize {
    param([Parameter(Mandatory)][Int64]$Bytes)

    # The invariant culture keeps the log text the same on every computer.
    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    if ($Bytes -ge 1GB) { return ('{0} GB' -f ($Bytes / 1GB).ToString('N2', $invariant)) }
    if ($Bytes -ge 1MB) { return ('{0} MB' -f ($Bytes / 1MB).ToString('N1', $invariant)) }
    if ($Bytes -ge 1KB) { return ('{0} KB' -f ($Bytes / 1KB).ToString('N1', $invariant)) }
    return ('{0} bytes' -f $Bytes.ToString([System.Globalization.CultureInfo]::InvariantCulture))
}

function Compare-ShareFileHashes {
    <#
    .SYNOPSIS
        Reads each expected file under a folder once and compares its SHA-256 with the stage manifest.

    .DESCRIPTION
        Used for the content on the network share when the setting Verify the content
        on the file share with SHA-256 is on. One pass: each file is read once. The log
        gets one line for each file, with its size, before the file is read, so that a
        large file does not look like a hang. A file under 1 MiB has no line of its
        own: one summary line gives their count and total size. A file with another
        length than the manifest is a mismatch without a read. An entry without a
        SHA-256 is not read, is not counted and gets one warning. The result has the same shape as the
        result of Compare-StageFileHashes; Extra is always empty, because the file
        names on the share are checked before the copy. Cancel needs no check here:
        the window stops the process of the run.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [AllowNull()][object[]]$Expected
    )

    if ($null -eq $Expected) {
        return [pscustomobject]@{
            Pass          = $true
            Skipped       = $true
            Reason        = 'Stage manifest does not contain FileHashes.'
            Missing       = @()
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = 0
            ActualCount   = 0
            Root          = $Root
        }
    }

    if (-not (Test-Path -LiteralPath $Root)) {
        return [pscustomobject]@{
            Pass          = $false
            Skipped       = $false
            Reason        = "Content folder not found: $Root"
            Missing       = @($Expected)
            Mismatches    = @()
            Extra         = @()
            ExpectedCount = @($Expected).Count
            ActualCount   = 0
            Root          = $Root
        }
    }

    $entries = @(@($Expected) | Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.RelativePath) })
    $missing = New-Object System.Collections.Generic.List[object]
    $mismatches = New-Object System.Collections.Generic.List[object]
    $actualCount = 0
    $position = 0
    $noHash = 0
    $smallCount = 0
    $smallBytes = [Int64]0
    foreach ($entry in $entries) {
        $position++
        $relative = ([string]$entry.RelativePath).TrimStart('\', '/') -replace '/', '\'
        $path = Join-Path $Root $relative
        $item = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
        if ($null -eq $item -or $item.PSIsContainer) {
            $missing.Add([pscustomobject]@{ RelativePath = $relative })
            continue
        }

        $actualCount++
        $expectedSha = ([string]$entry.Sha256).ToUpperInvariant()
        $hasSize = $entry.PSObject.Properties.Name -contains 'Size' -and $null -ne $entry.Size
        $expectedSize = $(if ($hasSize) { [Int64]$entry.Size } else { [Int64]-1 })
        $sizeText = Format-ShareFileSize -Bytes ([Int64]$item.Length)
        if ($hasSize -and [Int64]$item.Length -ne $expectedSize) {
            Write-Log ("Share content SHA-256        : [{0}/{1}] {2} ({3}) length differs, not read" -f $position, $entries.Count, $relative, $sizeText) -Level WARN
            $mismatches.Add([pscustomobject]@{
                RelativePath   = $relative
                ExpectedSha256 = $expectedSha
                ActualSha256   = ''
                ExpectedSize   = $expectedSize
                ActualSize     = [Int64]$item.Length
            })
            continue
        }

        if ([string]::IsNullOrWhiteSpace($expectedSha)) { $noHash++; continue }
        if ([Int64]$item.Length -ge 1MB) {
            Write-Log ("Share content SHA-256        : [{0}/{1}] {2} ({3})" -f $position, $entries.Count, $relative, $sizeText)
        }
        else {
            $smallCount++
            $smallBytes += [Int64]$item.Length
        }
        try {
            $actualSha = (Get-FileHash -LiteralPath $path -Algorithm SHA256 -ErrorAction Stop).Hash.ToUpperInvariant()
        }
        catch {
            throw ("Package integrity verification failed: cannot read '{0}' on the file share: {1}" -f $relative, $_.Exception.Message)
        }
        if ($actualSha -ne $expectedSha) {
            $mismatches.Add([pscustomobject]@{
                RelativePath   = $relative
                ExpectedSha256 = $expectedSha
                ActualSha256   = $actualSha
                ExpectedSize   = $expectedSize
                ActualSize     = [Int64]$item.Length
            })
        }
    }

    if ($smallCount -gt 0) {
        Write-Log ("Share content SHA-256        : {0} file(s) under 1 MB, {1} in total" -f $smallCount, (Format-ShareFileSize -Bytes $smallBytes))
    }
    if ($noHash -gt 0) {
        Write-Log ("Share content SHA-256        : {0} file(s) have no SHA-256 in the stage manifest and were not read" -f $noHash) -Level WARN
    }

    $missingArray = @($missing.ToArray())
    $mismatchArray = @($mismatches.ToArray())
    return [pscustomobject]@{
        Pass          = ($missingArray.Count -eq 0 -and $mismatchArray.Count -eq 0)
        Skipped       = $false
        Reason        = ''
        Missing       = $missingArray
        Mismatches    = $mismatchArray
        Extra         = @()
        ExpectedCount = $entries.Count - $noHash
        ActualCount   = $actualCount
        Root          = $Root
    }
}

function Sync-StagedContentToNetwork {
    <#
    .SYNOPSIS
        Copies staged content to the network share, refreshing stale files.

    .DESCRIPTION
        Enumerates the local stage recursively and mirrors it under
        NetworkContentPath, recreating intermediate directories. Presence alone
        is not proof of currency: a destination file that already exists is
        compared by length and last write time with the local file, and is
        overwritten when either differs. No file on the share is hashed.
        Copy-Item keeps the last write time of the source on the copy.

        When the destination already holds files and this stage would add or
        change any of them, and the existing-application policy is not
        Overwrite, nothing is written: the copy is recorded and
        New-MECMApplicationFromManifest runs it only when no application
        exists or the application is replaced. -NoDefer copies regardless.

        When Manifest carries FileHashes, the local stage is checked against it
        before anything is copied. The stage manifest itself is never copied.

    .OUTPUTS
        Nothing unless -PassThru is supplied, in which case a summary object
        with Copied/Refreshed/Unchanged counts and the relative paths touched.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$LocalContentPath,
        [Parameter(Mandatory)][string]$NetworkContentPath,
        [AllowNull()][object]$Manifest,
        [string[]]$Exclude = @('stage-manifest.json'),
        [switch]$PassThru,
        [switch]$NoDefer
    )

    $localRoot = (Resolve-Path -LiteralPath $LocalContentPath -ErrorAction Stop).Path.TrimEnd('\', '/')

    $excludeSet = @{}
    foreach ($item in @($Exclude)) {
        if ([string]::IsNullOrWhiteSpace($item)) { continue }
        $normalized = ([string]$item).TrimStart('\', '/') -replace '/', '\'
        $excludeSet[$normalized.ToLowerInvariant()] = $true
    }

    $expectedMap = @{}
    if ($null -ne $Manifest -and $Manifest.PSObject.Properties.Name -contains 'FileHashes' -and $null -ne $Manifest.FileHashes) {
        foreach ($entry in @($Manifest.FileHashes)) {
            if ($null -eq $entry -or [string]::IsNullOrWhiteSpace([string]$entry.RelativePath)) { continue }
            $relative = ([string]$entry.RelativePath).TrimStart('\', '/') -replace '/', '\'
            $expectedMap[$relative.ToLowerInvariant()] = $true
        }
    }

    # A stage that was refused after the packager wrote files leaves a folder
    # whose files no longer match the manifest beside them. That folder is
    # refused here, before any of it reaches the share.
    if ($expectedMap.Count -gt 0) {
        $localCheck = Compare-StageFileHashes -Root $localRoot -Expected @($Manifest.FileHashes) -Exclude $Exclude
        if (-not $localCheck.Skipped -and -not $localCheck.Pass) {
            throw ("Staged content in '{0}' does not match its stage manifest: {1}. Re-run the Stage phase; nothing was copied." -f $localRoot, (Format-StageFileHashComparison -Comparison $localCheck))
        }
    }

    $script:DeferredContentSync = $null
    $destinationHadFiles = (Test-Path -LiteralPath $NetworkContentPath) -and
        $null -ne (Get-ChildItem -LiteralPath $NetworkContentPath -File -Recurse -Force -ErrorAction Stop | Select-Object -First 1)

    $plan = New-Object System.Collections.Generic.List[object]
    $localFiles = @(Get-ChildItem -LiteralPath $localRoot -File -Recurse -Force -ErrorAction Stop | Sort-Object FullName)
    foreach ($f in $localFiles) {
        $relative = $f.FullName.Substring($localRoot.Length).TrimStart('\', '/') -replace '/', '\'
        if ($excludeSet.ContainsKey($relative.ToLowerInvariant())) { continue }

        $dest = Join-Path $NetworkContentPath $relative
        $action = 'Copy'
        if (Test-Path -LiteralPath $dest) {
            # Length and last write time only; the share content is never read.
            $destItem = Get-Item -LiteralPath $dest -Force -ErrorAction Stop
            $sameLength = [Int64]$destItem.Length -eq [Int64]$f.Length
            $sameTime = [Math]::Abs(($destItem.LastWriteTimeUtc - $f.LastWriteTimeUtc).TotalSeconds) -le 2
            $action = if ($sameLength -and $sameTime) { 'Unchanged' } else { 'Refresh' }
        }
        $plan.Add([pscustomobject]@{ Source = $f.FullName; Relative = $relative; Destination = $dest; Action = $action })
    }

    # Content already on the share may belong to a published application.
    # Changing it before New-MECMApplicationFromManifest decides on that
    # application rewrites the source of an application that Skip or Fail
    # then leaves in place, and the next redistribution ships the new files.
    $changes = @($plan | Where-Object { $_.Action -ne 'Unchanged' })
    if (-not $NoDefer -and $destinationHadFiles -and $changes.Count -gt 0 -and
        (Resolve-OnExistingBehavior -Requested '').Behavior -ne 'Overwrite') {
        $script:DeferredContentSync = [pscustomobject]@{
            LocalContentPath   = $LocalContentPath
            NetworkContentPath = $NetworkContentPath
            Manifest           = $Manifest
            Exclude            = $Exclude
        }
        Write-Log ("Network content differs      : {0} file(s); the copy waits for the existing-application decision" -f $changes.Count) -Level WARN
        if ($PassThru) {
            return [pscustomobject]@{
                LocalContentPath   = $localRoot
                NetworkContentPath = $NetworkContentPath
                Deferred           = $true
                Copied             = @()
                Refreshed          = @()
                Unchanged          = @()
                CopiedCount        = 0
                RefreshedCount     = 0
                UnchangedCount     = 0
            }
        }
        return
    }

    # A file on the share that the manifest does not name is refused here,
    # before any file on the share changes: the copy never removes files. The
    # check compares file names only.
    if ($destinationHadFiles -and $expectedMap.Count -gt 0) {
        $shareRoot = (Get-Item -LiteralPath $NetworkContentPath -Force -ErrorAction Stop).FullName.TrimEnd('\', '/')
        $extra = New-Object System.Collections.Generic.List[string]
        foreach ($shareFile in @(Get-ChildItem -LiteralPath $shareRoot -File -Recurse -Force -ErrorAction Stop | Sort-Object FullName)) {
            $shareRelative = $shareFile.FullName.Substring($shareRoot.Length).TrimStart('\', '/') -replace '/', '\'
            $shareKey = $shareRelative.ToLowerInvariant()
            if ($excludeSet.ContainsKey($shareKey) -or $expectedMap.ContainsKey($shareKey)) { continue }
            $extra.Add($shareRelative)
        }
        if ($extra.Count -gt 0) {
            throw ("Network content folder '{0}' holds {1} file(s) that the stage manifest does not name: {2}. Remove them or publish to an empty folder; nothing was copied." -f $NetworkContentPath, $extra.Count, (($extra | Select-Object -First 5) -join ', '))
        }
    }

    if (-not (Test-Path -LiteralPath $NetworkContentPath)) {
        New-Item -ItemType Directory -Path $NetworkContentPath -Force -ErrorAction Stop | Out-Null
    }

    $copied = New-Object System.Collections.Generic.List[string]
    $refreshed = New-Object System.Collections.Generic.List[string]
    $unchanged = New-Object System.Collections.Generic.List[string]

    foreach ($entry in $plan) {
        if ($entry.Action -eq 'Unchanged') {
            Write-Log "Already on network           : $($entry.Relative)"
            $unchanged.Add($entry.Relative)
            continue
        }

        $destDir = Split-Path -Parent $entry.Destination
        if ($destDir -and -not (Test-Path -LiteralPath $destDir)) {
            New-Item -ItemType Directory -Path $destDir -Force -ErrorAction Stop | Out-Null
        }
        Copy-Item -LiteralPath $entry.Source -Destination $entry.Destination -Force -ErrorAction Stop
        if ($entry.Action -eq 'Copy') {
            Write-Log "Copied to network            : $($entry.Relative)"
            $copied.Add($entry.Relative)
        }
        else {
            Write-Log "Refreshed on network         : $($entry.Relative)"
            $refreshed.Add($entry.Relative)
        }
    }

    if ($PassThru) {
        return [pscustomobject]@{
            LocalContentPath   = $localRoot
            NetworkContentPath = $NetworkContentPath
            Deferred           = $false
            Copied             = @($copied.ToArray())
            Refreshed          = @($refreshed.ToArray())
            Unchanged          = @($unchanged.ToArray())
            CopiedCount        = $copied.Count
            RefreshedCount     = $refreshed.Count
            UnchangedCount     = $unchanged.Count
        }
    }
}

function Format-StageFileHashComparison {
    param([Parameter(Mandatory)]$Comparison)

    if ($Comparison.Pass) { return 'Stage/package file integrity verified.' }
    if ($Comparison.Skipped) { return [string]$Comparison.Reason }

    $parts = New-Object System.Collections.Generic.List[string]
    if ($Comparison.Missing.Count -gt 0) {
        $sample = @($Comparison.Missing | Select-Object -First 5 | ForEach-Object { $_.RelativePath }) -join ', '
        $parts.Add(("missing {0}: {1}" -f $Comparison.Missing.Count, $sample))
    }
    if ($Comparison.Mismatches.Count -gt 0) {
        $sample = @($Comparison.Mismatches | Select-Object -First 5 | ForEach-Object { $_.RelativePath }) -join ', '
        $parts.Add(("mismatched {0}: {1}" -f $Comparison.Mismatches.Count, $sample))
    }
    if ($Comparison.Extra.Count -gt 0) {
        $sample = @($Comparison.Extra | Select-Object -First 5 | ForEach-Object { $_.RelativePath }) -join ', '
        $parts.Add(("extra {0}: {1}" -f $Comparison.Extra.Count, $sample))
    }
    if ($parts.Count -eq 0 -and $Comparison.Reason) { $parts.Add([string]$Comparison.Reason) }
    return ($parts.ToArray() -join '; ')
}

# ---------------------------------------------------------------------------
# Installer icon extraction
# ---------------------------------------------------------------------------

# ConfigMgr's Set-CMApplication -IconLocationFile and Intune's win32LobApp
# largeIcon both accept .ico and .png; ConfigMgr stores at most 512x512, so a
# larger extraction is downscaled before it is handed over.
$script:IconMaxDimension = 512

# A 16- or 32-pixel-only icon resource is what generic installer stubs ship;
# real application icons carry a 48px or larger image. Distinguishing an
# NSIS/Inno default setup icon from a real one by content is not reliable,
# so the size floor plus the per-packager IconSource opt-in is the control.
$script:IconMinimumDimension = 32

function Initialize-IconNativeType {
    <#
    .SYNOPSIS
        Compiles the icon-resource P/Invoke helper once per process.

    .DESCRIPTION
        Add-Type registers the type in the AppDomain permanently; a second
        call in the same process throws on the duplicate name, so the type
        presence is the guard rather than a script-scope flag (a -Force
        module reimport resets script scope but not the AppDomain).
    #>
    if ('AppPackager.IconNative' -as [type]) { return }

    $memberDefinition = @'
    private const int RT_GROUP_ICON = 14;
    private const int RT_ICON = 3;
    private const uint LOAD_LIBRARY_AS_DATAFILE = 0x00000002;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryExW(string lpFileName, IntPtr hFile, uint dwFlags);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool FreeLibrary(IntPtr hModule);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr FindResourceW(IntPtr hModule, IntPtr lpName, IntPtr lpType);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr LoadResource(IntPtr hModule, IntPtr hResInfo);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr LockResource(IntPtr hResData);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint SizeofResource(IntPtr hModule, IntPtr hResInfo);

    public delegate bool EnumResNameProc(IntPtr hModule, IntPtr lpszType, IntPtr lpszName, IntPtr lParam);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool EnumResourceNamesW(IntPtr hModule, IntPtr lpszType, EnumResNameProc lpEnumFunc, IntPtr lParam);

    private static byte[] ResourceBytes(IntPtr hModule, IntPtr type, IntPtr name)
    {
        IntPtr info = FindResourceW(hModule, name, type);
        if (info == IntPtr.Zero) { return null; }
        uint size = SizeofResource(hModule, info);
        if (size == 0) { return null; }
        IntPtr data = LoadResource(hModule, info);
        if (data == IntPtr.Zero) { return null; }
        IntPtr ptr = LockResource(data);
        if (ptr == IntPtr.Zero) { return null; }
        byte[] buffer = new byte[size];
        Marshal.Copy(ptr, buffer, 0, (int)size);
        return buffer;
    }

    // Returns a single-image .ico file built from the largest RT_ICON in the
    // module's first icon group. Returns null when the file carries no icon
    // group. The reported pixel size is the true resource size: the group
    // directory is read directly rather than asking the shell for a scaled
    // handle, which would report whatever size was requested.
    public static byte[] ExtractLargestIcon(string path, out int pixelSize)
    {
        pixelSize = 0;
        IntPtr hModule = LoadLibraryExW(path, IntPtr.Zero, LOAD_LIBRARY_AS_DATAFILE);
        if (hModule == IntPtr.Zero) { return null; }
        try
        {
            IntPtr firstGroup = IntPtr.Zero;
            EnumResNameProc collect = delegate(IntPtr m, IntPtr t, IntPtr n, IntPtr l)
            {
                firstGroup = n;
                return false;
            };
            EnumResourceNamesW(hModule, (IntPtr)RT_GROUP_ICON, collect, IntPtr.Zero);
            if (firstGroup == IntPtr.Zero) { return null; }

            byte[] group = ResourceBytes(hModule, (IntPtr)RT_GROUP_ICON, firstGroup);
            if (group == null || group.Length < 6) { return null; }

            int count = BitConverter.ToUInt16(group, 4);
            if (count <= 0 || group.Length < 6 + (count * 14)) { return null; }

            int bestIndex = -1;
            int bestSize = -1;
            int bestBits = -1;
            for (int i = 0; i < count; i++)
            {
                int off = 6 + (i * 14);
                int w = group[off];
                int h = group[off + 1];
                // A zero width/height byte encodes 256 in the icon directory.
                if (w == 0) { w = 256; }
                if (h == 0) { h = 256; }
                int dim = Math.Max(w, h);
                int bits = BitConverter.ToUInt16(group, off + 6);
                if (dim > bestSize || (dim == bestSize && bits > bestBits))
                {
                    bestSize = dim;
                    bestBits = bits;
                    bestIndex = i;
                }
            }
            if (bestIndex < 0) { return null; }

            int bestOff = 6 + (bestIndex * 14);
            int iconId = BitConverter.ToUInt16(group, bestOff + 12);
            byte[] image = ResourceBytes(hModule, (IntPtr)RT_ICON, (IntPtr)iconId);
            if (image == null || image.Length == 0) { return null; }

            byte[] ico = new byte[22 + image.Length];
            ico[2] = 1;
            ico[4] = 1;
            ico[6] = group[bestOff];
            ico[7] = group[bestOff + 1];
            ico[8] = group[bestOff + 2];
            ico[10] = group[bestOff + 4];
            ico[11] = group[bestOff + 5];
            ico[12] = group[bestOff + 6];
            ico[13] = group[bestOff + 7];
            Buffer.BlockCopy(BitConverter.GetBytes(image.Length), 0, ico, 14, 4);
            Buffer.BlockCopy(BitConverter.GetBytes(22), 0, ico, 18, 4);
            Buffer.BlockCopy(image, 0, ico, 22, image.Length);

            pixelSize = bestSize;
            return ico;
        }
        finally
        {
            FreeLibrary(hModule);
        }
    }
'@

    Add-Type -MemberDefinition $memberDefinition `
        -Name 'IconNative' `
        -Namespace 'AppPackager' `
        -ErrorAction Stop
}

function ConvertTo-SingleLargestIconFrame {
    <#
    .SYNOPSIS
        Rebuilds .ico bytes as a single-frame icon holding the largest frame.

    .DESCRIPTION
        .ico directory entries are 16 bytes; a zero width or height byte
        encodes 256. Input that is not a parseable icon directory is returned
        unchanged.
    #>
    param([Parameter(Mandatory)][byte[]]$Bytes)

    if ($Bytes.Length -lt 22) { return $Bytes }
    if ([BitConverter]::ToUInt16($Bytes, 0) -ne 0 -or [BitConverter]::ToUInt16($Bytes, 2) -ne 1) { return $Bytes }
    $count = [BitConverter]::ToUInt16($Bytes, 4)
    if ($count -le 1 -or $Bytes.Length -lt (6 + $count * 16)) { return $Bytes }

    $bestIndex = -1; $bestDim = -1; $bestBits = -1
    for ($i = 0; $i -lt $count; $i++) {
        $off = 6 + ($i * 16)
        $w = [int]$Bytes[$off]; if ($w -eq 0) { $w = 256 }
        $h = [int]$Bytes[$off + 1]; if ($h -eq 0) { $h = 256 }
        $dim = [Math]::Max($w, $h)
        $bits = [BitConverter]::ToUInt16($Bytes, $off + 6)
        if ($dim -gt $bestDim -or ($dim -eq $bestDim -and $bits -gt $bestBits)) {
            $bestDim = $dim; $bestBits = $bits; $bestIndex = $i
        }
    }
    if ($bestIndex -lt 0) { return $Bytes }

    $entryOff = 6 + ($bestIndex * 16)
    $imageSize = [BitConverter]::ToInt32($Bytes, $entryOff + 8)
    $imageOff = [BitConverter]::ToInt32($Bytes, $entryOff + 12)
    if ($imageSize -le 0 -or $imageOff -le 0 -or ($imageOff + $imageSize) -gt $Bytes.Length) { return $Bytes }

    $out = New-Object byte[] (22 + $imageSize)
    $out[2] = 1; $out[4] = 1
    [Array]::Copy($Bytes, $entryOff, $out, 6, 8)
    [Buffer]::BlockCopy([BitConverter]::GetBytes($imageSize), 0, $out, 14, 4)
    [Buffer]::BlockCopy([BitConverter]::GetBytes(22), 0, $out, 18, 4)
    [Array]::Copy($Bytes, $imageOff, $out, 22, $imageSize)
    return $out
}

function Get-IconBytesDimension {
    <#
    .SYNOPSIS
        Reads the largest image dimension out of .ico file bytes.

    .DESCRIPTION
        Returns 0 when the buffer is not an icon directory. A zero width or
        height byte in an ICONDIRENTRY encodes 256 pixels.
    #>
    param([Parameter(Mandatory)][AllowNull()][byte[]]$Bytes)

    if ($null -eq $Bytes -or $Bytes.Length -lt 22) { return 0 }
    if ([BitConverter]::ToUInt16($Bytes, 0) -ne 0 -or [BitConverter]::ToUInt16($Bytes, 2) -ne 1) { return 0 }

    $count = [BitConverter]::ToUInt16($Bytes, 4)
    if ($count -le 0 -or $Bytes.Length -lt (6 + ($count * 16))) { return 0 }

    $best = 0
    for ($i = 0; $i -lt $count; $i++) {
        $off = 6 + ($i * 16)
        $w = [int]$Bytes[$off]; if ($w -eq 0) { $w = 256 }
        $h = [int]$Bytes[$off + 1]; if ($h -eq 0) { $h = 256 }
        $dim = [Math]::Max($w, $h)
        if ($dim -gt $best) { $best = $dim }
    }
    return $best
}

function Get-MsiIconBytes {
    <#
    .SYNOPSIS
        Reads an icon stream out of an MSI Icon table.

    .DESCRIPTION
        Prefers the icon named by the ARP ProductIcon property, falling back
        to the first row of the Icon table. Returns $null when the database
        has no Icon table or no rows. The COM objects are released explicitly
        because a live WindowsInstaller.Database handle keeps a write lock on
        the file for the rest of the process lifetime.
    #>
    param([Parameter(Mandatory)][string]$Path)

    $installer = $null
    $database = $null
    try {
        $installer = New-Object -ComObject WindowsInstaller.Installer -ErrorAction Stop
        $database = $installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $installer, @($Path, 0))

        $wanted = ''
        try {
            $propView = $database.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $database,
                @("SELECT Value FROM Property WHERE Property = 'ARPPRODUCTICON'"))
            $null = $propView.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $propView, $null)
            $propRec = $propView.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $propView, $null)
            if ($propRec) {
                $wanted = [string]$propRec.GetType().InvokeMember('StringData', 'GetProperty', $null, $propRec, @(1))
            }
            $null = $propView.GetType().InvokeMember('Close', 'InvokeMethod', $null, $propView, $null)
        }
        catch {
            # An MSI without a Property table row for the ARP icon is normal;
            # the Icon table fallback still applies.
            $wanted = ''
        }

        $query = if ([string]::IsNullOrWhiteSpace($wanted)) {
            'SELECT Name, Data FROM Icon'
        }
        else {
            "SELECT Name, Data FROM Icon WHERE Name = '{0}'" -f ($wanted -replace "'", "''")
        }

        $view = $null
        try {
            $view = $database.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $database, @($query))
            $null = $view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null)
            $record = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)
        }
        catch {
            return $null
        }

        if (-not $record -and -not [string]::IsNullOrWhiteSpace($wanted)) {
            # A ProductIcon name that does not resolve (authoring drift) still
            # leaves the table's own rows usable.
            $null = $view.GetType().InvokeMember('Close', 'InvokeMethod', $null, $view, $null)
            $view = $database.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $database, @('SELECT Name, Data FROM Icon'))
            $null = $view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null)
            $record = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)
        }
        if (-not $record) { return $null }

        $size = [int]$record.GetType().InvokeMember('DataSize', 'GetProperty', $null, $record, @(2))
        if ($size -le 0) { return $null }
        $bytes = $record.GetType().InvokeMember('ReadStream', 'InvokeMethod', $null, $record, @(2, $size, 1))
        $null = $view.GetType().InvokeMember('Close', 'InvokeMethod', $null, $view, $null)

        if ($bytes -is [string]) {
            # MsiReadStreamInteger (1) hands back a binary string; each char is
            # one byte of the stream.
            $buffer = New-Object byte[] $bytes.Length
            for ($i = 0; $i -lt $bytes.Length; $i++) { $buffer[$i] = [byte][char]$bytes[$i] }
            return $buffer
        }
        return [byte[]]$bytes
    }
    catch {
        Write-Log ("MSI icon read failed         : {0}" -f $_.Exception.Message) -Level DEBUG
        return $null
    }
    finally {
        foreach ($comObject in @($database, $installer)) {
            if ($comObject) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comObject) } catch { <# Releasing or disposing an object is cleanup. #> $null = $_ }
            }
        }
    }
}

function Get-InstallerIcon {
    <#
    .SYNOPSIS
        Extracts an application icon from an installer into a ConfigMgr-compatible file.

    .DESCRIPTION
        PE inputs (.exe, .dll) yield the largest image of the first icon group,
        read from the resource directory so the reported size is the real one.
        ExtractAssociatedIcon is the fallback and caps at 32 pixels. MSI inputs
        are read from the Icon table, preferring the ARPPRODUCTICON stream.

        OutputPath's extension selects the written format: .png converts through
        System.Drawing, anything else writes the icon bytes verbatim. Images
        wider than 512 pixels are downscaled, the ConfigMgr ceiling.

        Returns $null when no icon exists or the largest image is under
        MinimumSize.

    .OUTPUTS
        [pscustomobject] with Path, PixelSize, Format, and Source, or $null.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$OutputPath,
        [int]$MinimumSize = $script:IconMinimumDimension
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Installer not found: $Path"
    }

    $full = (Get-Item -LiteralPath $Path -ErrorAction Stop).FullName
    $extension = [System.IO.Path]::GetExtension($full).ToLowerInvariant()

    $bytes = $null
    $pixelSize = 0
    $source = ''

    if ($extension -eq '.msi') {
        $bytes = Get-MsiIconBytes -Path $full
        if ($null -ne $bytes) {
            $pixelSize = Get-IconBytesDimension -Bytes $bytes
            $source = 'MsiIconTable'
            if ($pixelSize -gt 0) {
                # An Icon table stream is a multi-frame .ico file whose first
                # directory entry is often the smallest frame; downstream
                # conversion reads entry 0, so the largest frame is promoted
                # to a single-frame icon here.
                $bytes = ConvertTo-SingleLargestIconFrame -Bytes $bytes
                $pixelSize = Get-IconBytesDimension -Bytes $bytes
            }
            if ($pixelSize -eq 0) {
                # An Icon table row may hold an EXE rather than an .ico; the
                # PE reader handles that shape.
                $temp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), ([guid]::NewGuid().ToString('n') + '.exe'))
                try {
                    [System.IO.File]::WriteAllBytes($temp, $bytes)
                    Initialize-IconNativeType
                    # Same transient-load retry as the direct PE path; the temp
                    # file was written a moment ago.
                    $peSize = 0
                    $peBytes = $null
                    foreach ($delayMs in 0, 400, 1200) {
                        if ($delayMs) { Start-Sleep -Milliseconds $delayMs }
                        $peBytes = [AppPackager.IconNative]::ExtractLargestIcon($temp, [ref]$peSize)
                        if ($peBytes) { break }
                    }
                    if ($peBytes) { $bytes = $peBytes; $pixelSize = $peSize; $source = 'MsiIconTablePe' }
                }
                finally { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
            }
        }
    }
    else {
        Initialize-IconNativeType
        # LoadLibraryExW fails transiently on a freshly written file (an
        # on-access scan still holds it) and the helper returns null with no
        # error, which would silently degrade to the 32px fallback on the
        # very first probe of a just-downloaded payload.
        $nativeSize = 0
        $bytes = $null
        foreach ($delayMs in 0, 400, 1200) {
            if ($delayMs) { Start-Sleep -Milliseconds $delayMs }
            $bytes = [AppPackager.IconNative]::ExtractLargestIcon($full, [ref]$nativeSize)
            if ($bytes) { break }
        }
        if ($bytes) {
            $pixelSize = $nativeSize
            $source = 'PeResource'
        }
        else {
            try {
                Add-Type -AssemblyName System.Drawing -ErrorAction Stop
                $associated = [System.Drawing.Icon]::ExtractAssociatedIcon($full)
                if ($associated) {
                    $stream = New-Object System.IO.MemoryStream
                    try {
                        $associated.Save($stream)
                        $bytes = $stream.ToArray()
                    }
                    finally { $stream.Dispose(); $associated.Dispose() }
                    $pixelSize = Get-IconBytesDimension -Bytes $bytes
                    $source = 'ExtractAssociatedIcon'
                }
            }
            catch {
                Write-Log ("Icon fallback failed         : {0}" -f $_.Exception.Message) -Level DEBUG
            }
        }
    }

    if ($null -eq $bytes -or $bytes.Length -eq 0) {
        Write-Log ("No icon resource found       : {0}" -f (Split-Path -Leaf $full)) -Level DEBUG
        return $null
    }

    if ($pixelSize -lt $MinimumSize) {
        Write-Log ("Icon rejected (too small)    : {0}px from {1} (floor {2}px)" -f $pixelSize, (Split-Path -Leaf $full), $MinimumSize) -Level WARN
        return $null
    }

    $outExtension = [System.IO.Path]::GetExtension($OutputPath).ToLowerInvariant()
    $outDirectory = Split-Path -Path $OutputPath -Parent
    if ($outDirectory -and -not (Test-Path -LiteralPath $outDirectory)) {
        New-Item -Path $outDirectory -ItemType Directory -Force -ErrorAction Stop | Out-Null
    }

    if ($outExtension -eq '.png' -or $pixelSize -gt $script:IconMaxDimension) {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $target = [Math]::Min($pixelSize, $script:IconMaxDimension)
        $pngPath = if ($outExtension -eq '.png') { $OutputPath } else { [System.IO.Path]::ChangeExtension($OutputPath, '.png') }

        # A 256px icon frame is normally stored PNG-compressed rather than as a
        # DIB, and System.Drawing.Icon cannot decode that shape; the frame is
        # already the wanted file, so it is copied out byte for byte.
        $imageOffset = if ($bytes.Length -ge 22) { [BitConverter]::ToInt32($bytes, 18) } else { 0 }
        $isPngFrame = ($imageOffset -gt 0 -and $bytes.Length -gt ($imageOffset + 8) -and
            $bytes[$imageOffset] -eq 0x89 -and $bytes[$imageOffset + 1] -eq 0x50 -and
            $bytes[$imageOffset + 2] -eq 0x4E -and $bytes[$imageOffset + 3] -eq 0x47)

        $sourceBitmap = $null
        $bitmap = $null
        $icon = $null
        $stream = $null
        try {
            if ($isPngFrame) {
                $frame = New-Object byte[] ($bytes.Length - $imageOffset)
                [Array]::Copy($bytes, $imageOffset, $frame, 0, $frame.Length)
                if ($pixelSize -le $script:IconMaxDimension) {
                    [System.IO.File]::WriteAllBytes($pngPath, $frame)
                    $OutputPath = $pngPath
                    $pixelSize = $target
                    $frame = $null
                }
                else {
                    $stream = New-Object System.IO.MemoryStream (, $frame)
                    $sourceBitmap = [System.Drawing.Image]::FromStream($stream)
                }
            }
            else {
                $stream = New-Object System.IO.MemoryStream (, $bytes)
                $icon = New-Object System.Drawing.Icon ($stream, $target, $target)
                $sourceBitmap = $icon.ToBitmap()
            }

            if ($sourceBitmap) {
                $bitmap = New-Object System.Drawing.Bitmap ($sourceBitmap, $target, $target)
                $bitmap.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
                $OutputPath = $pngPath
                $pixelSize = $target
            }
        }
        finally {
            foreach ($disposable in @($bitmap, $sourceBitmap, $icon, $stream)) {
                if ($disposable) { try { $disposable.Dispose() } catch { <# Releasing or disposing an object is cleanup. #> $null = $_ } }
            }
        }
    }
    else {
        [System.IO.File]::WriteAllBytes($OutputPath, $bytes)
    }

    # Configuration Manager caps icon images at 256 KB. An .ico carrying every
    # frame can exceed that even when its largest frame is small, so an
    # oversized file is re-encoded as a single PNG, downscaling until it fits.
    $maxIconBytes = 256KB
    if ((Get-Item -LiteralPath $OutputPath).Length -gt $maxIconBytes) {
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        $pngPath = [System.IO.Path]::ChangeExtension($OutputPath, '.png')
        $fileBytes = [System.IO.File]::ReadAllBytes($OutputPath)
        # Same PNG-compressed-frame trap as above: System.Drawing.Icon throws
        # on such frames, so they decode through Image.FromStream instead.
        $frameOffset = if ($fileBytes.Length -ge 22 -and $fileBytes[0] -eq 0 -and $fileBytes[2] -eq 1) { [BitConverter]::ToInt32($fileBytes, 18) } else { 0 }
        $hasPngFrame = ($frameOffset -gt 0 -and $fileBytes.Length -gt ($frameOffset + 8) -and
            $fileBytes[$frameOffset] -eq 0x89 -and $fileBytes[$frameOffset + 1] -eq 0x50)
        foreach ($target in @($pixelSize, 256, 128, 64) | Where-Object { $_ -le $pixelSize } | Sort-Object -Descending -Unique) {
            $stream = $null; $icon = $null; $sourceBitmap = $null; $bitmap = $null
            try {
                if ($hasPngFrame) {
                    $frame = New-Object byte[] ($fileBytes.Length - $frameOffset)
                    [Array]::Copy($fileBytes, $frameOffset, $frame, 0, $frame.Length)
                    $stream = New-Object System.IO.MemoryStream (, $frame)
                    $sourceBitmap = [System.Drawing.Image]::FromStream($stream)
                }
                elseif ($fileBytes[0] -eq 0x89 -and $fileBytes[1] -eq 0x50) {
                    $stream = New-Object System.IO.MemoryStream (, $fileBytes)
                    $sourceBitmap = [System.Drawing.Image]::FromStream($stream)
                }
                else {
                    $stream = New-Object System.IO.MemoryStream (, $fileBytes)
                    $icon = New-Object System.Drawing.Icon ($stream, $target, $target)
                    $sourceBitmap = $icon.ToBitmap()
                }
                $bitmap = New-Object System.Drawing.Bitmap ($sourceBitmap, $target, $target)
                $bitmap.Save($pngPath, [System.Drawing.Imaging.ImageFormat]::Png)
            }
            catch { continue }
            finally {
                foreach ($disposable in @($bitmap, $sourceBitmap, $icon, $stream)) {
                    if ($disposable) { try { $disposable.Dispose() } catch { <# Releasing or disposing an object is cleanup. #> $null = $_ } }
                }
            }
            if ((Get-Item -LiteralPath $pngPath).Length -le $maxIconBytes) {
                if ($pngPath -ne $OutputPath) { Remove-Item -LiteralPath $OutputPath -Force -ErrorAction SilentlyContinue }
                $OutputPath = $pngPath
                $pixelSize = $target
                break
            }
        }
        if ((Get-Item -LiteralPath $OutputPath).Length -gt $maxIconBytes) {
            Write-Log ("Icon rejected (too large)    : {0} exceeds the 256 KB image limit after re-encoding" -f (Split-Path -Leaf $OutputPath)) -Level WARN
            Remove-Item -LiteralPath $OutputPath -Force -ErrorAction SilentlyContinue
            return $null
        }
    }

    Write-Log ("Extracted installer icon     : {0} ({1}px, {2})" -f (Split-Path -Leaf $OutputPath), $pixelSize, $source)

    return [pscustomobject]@{
        Path      = $OutputPath
        PixelSize = $pixelSize
        Format    = [System.IO.Path]::GetExtension($OutputPath).TrimStart('.').ToLowerInvariant()
        Source    = $source
    }
}

function Get-PackagerIconSource {
    <#
    .SYNOPSIS
        Reads the IconSource header tag out of a packager script.

    .DESCRIPTION
        Returns 'Installer', 'External', or 'None'. An absent, unreadable, or
        unrecognized tag is 'None', which keeps every untagged packager on the
        pre-icon path.
    #>
    param([AllowNull()][string]$ScriptPath)

    if ([string]::IsNullOrWhiteSpace($ScriptPath) -or -not (Test-Path -LiteralPath $ScriptPath -PathType Leaf)) {
        return 'None'
    }

    try {
        $head = Get-Content -LiteralPath $ScriptPath -TotalCount 40 -ErrorAction Stop
    }
    catch {
        return 'None'
    }

    foreach ($line in $head) {
        if ($line -match '^\s*(?:#\s*)?IconSource\s*:\s*(.+?)\s*$') {
            $value = $Matches[1]
            foreach ($known in @('Installer', 'External', 'None')) {
                if ($value -eq $known) { return $known }
            }
            return 'None'
        }
    }
    return 'None'
}

function Add-StageIcon {
    <#
    .SYNOPSIS
        Places app-icon.* in a stage folder, icon pack first, then per the
        packager's IconSource tag.

    .DESCRIPTION
        An icon pack entry Packagers\Icons\<packagername>.png|ico wins for
        every tag: pack icons are at least 256x256, extracted installer icons
        are often 64x64 or 128x128. Without a pack entry, Installer extracts
        from the staged installer named by the manifest's InstallerFile,
        External warns, and None is a no-op.

        Sets ManifestData['Icon'] to the icon's file name on success so the
        Package phase can find it inside the content folder. Never throws: an
        icon is decoration, and a failed extraction must not fail a stage.
    #>
    param(
        [Parameter(Mandatory)][string]$StageRoot,
        [Parameter(Mandatory)][hashtable]$ManifestData,
        [AllowNull()][string]$PackagerScriptPath,
        [string]$IconsDirectory = (Join-Path $PSScriptRoot 'Icons')
    )

    $iconSource = Get-PackagerIconSource -ScriptPath $PackagerScriptPath

    try {
        if (-not [string]::IsNullOrWhiteSpace($PackagerScriptPath)) {
            $baseName = [System.IO.Path]::GetFileNameWithoutExtension($PackagerScriptPath) -replace '^package-', ''
            $candidate = @(Get-ChildItem -LiteralPath $IconsDirectory -Filter "$baseName.*" -File -ErrorAction SilentlyContinue |
                Where-Object { $_.BaseName -eq $baseName -and $_.Extension -match '^\.(ico|png)$' } | Sort-Object Extension | Select-Object -First 1)
            if ($candidate.Count -gt 0) {
                $destination = Join-Path $StageRoot ('app-icon' + $candidate[0].Extension.ToLowerInvariant())
                Copy-Item -LiteralPath $candidate[0].FullName -Destination $destination -Force -ErrorAction Stop
                $ManifestData['Icon'] = Split-Path -Leaf $destination
                Write-Log ("Staged icon pack icon        : {0}" -f $ManifestData['Icon'])
                return
            }
        }

        if ($iconSource -eq 'None') { return }
        if ($iconSource -eq 'External') {
            Write-Log ("IconSource External but no Packagers\Icons\{0}.ico|png found; continuing without an icon." -f $baseName) -Level WARN
            return
        }

        $installerFile = [string]$ManifestData['InstallerFile']
        if ([string]::IsNullOrWhiteSpace($installerFile)) {
            Write-Log 'IconSource Installer but the manifest declares no InstallerFile; continuing without an icon.' -Level WARN
            return
        }

        $installerPath = Join-Path $StageRoot $installerFile
        if (-not (Test-Path -LiteralPath $installerPath -PathType Leaf)) {
            Write-Log ("IconSource Installer but {0} is not in the stage folder; continuing without an icon." -f $installerFile) -Level WARN
            return
        }

        $result = Get-InstallerIcon -Path $installerPath -OutputPath (Join-Path $StageRoot 'app-icon.ico')
        if ($null -eq $result) { return }

        $ManifestData['Icon'] = Split-Path -Leaf $result.Path
    }
    catch {
        Write-Log ("Icon staging failed          : {0}" -f $_.Exception.Message) -Level WARN
    }
}

function Set-CMApplicationIconFromManifest {
    <#
    .SYNOPSIS
        Applies a manifest's icon to an existing ConfigMgr application.

    .DESCRIPTION
        Warns and returns on any failure. A missing or rejected icon is not a
        packaging error, and Set-CMApplication reports success without the
        provider having accepted the write, so the failure surface here is
        advisory either way.
    #>
    param(
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [Parameter(Mandatory)][string]$AppName,
        [Parameter(Mandatory)][string]$NetworkContentPath
    )

    $iconName = if ($Manifest.PSObject.Properties.Name -contains 'Icon') { [string]$Manifest.Icon } else { '' }
    if ([string]::IsNullOrWhiteSpace($iconName)) { return }

    $iconPath = Join-Path $NetworkContentPath $iconName
    # This runs while the session sits on the CMSite provider drive, where a
    # bare UNC Test-Path resolves through the CM provider and fails.
    if (-not (Test-Path -LiteralPath ("FileSystem::{0}" -f $iconPath) -PathType Leaf)) {
        Write-Log ("Application icon not found   : {0}" -f $iconPath) -Level WARN
        return
    }

    try {
        Set-CMApplication -Name $AppName -IconLocationFile $iconPath -ErrorAction Stop
        Write-Log ("Application icon set         : {0}" -f $iconName)
    }
    catch {
        Write-Log ("Application icon not applied : {0}" -f $_.Exception.Message) -Level WARN
    }
}

function Get-IconMimeContent {
    <#
    .SYNOPSIS
        Builds a Graph mimeContent object for an icon file.

    .DESCRIPTION
        win32LobApp.largeIcon is a mimeContent: a content mime type plus the
        raw bytes, which Graph JSON carries base64-encoded. Returns $null when
        the file is missing or unreadable.
    #>
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }

    try {
        $bytes = [System.IO.File]::ReadAllBytes($Path)
    }
    catch {
        Write-Log ("Icon read failed             : {0}" -f $_.Exception.Message) -Level WARN
        return $null
    }
    if ($bytes.Length -eq 0) { return $null }

    $type = switch ([System.IO.Path]::GetExtension($Path).ToLowerInvariant()) {
        '.png'  { 'image/png' }
        '.jpg'  { 'image/jpeg' }
        '.jpeg' { 'image/jpeg' }
        default { 'image/x-icon' }
    }

    return @{
        '@odata.type' = '#microsoft.graph.mimeContent'
        type          = $type
        value         = [Convert]::ToBase64String($bytes)
    }
}

function Write-StageManifest {
    <#
    .SYNOPSIS
        Writes a stage-manifest.json file.

    .DESCRIPTION
        Serializes ManifestData to JSON with schema metadata.

        Schema v2 adds optional fields for PSADT/deployment tool integration:
          InstallerType     "MSI" or "EXE"
          InstallArgs       Silent install arguments
          UninstallArgs     Silent uninstall arguments
          UninstallCommand  Full uninstall command (for EXE products)
          ProductCode       MSI ProductCode GUID (for MSI products)
          RunningProcess    Array of process names to close before install

        Schema v3 adds FileHashes, an ordered list of every staged payload and
        wrapper file with RelativePath, SHA256, and Size. stage-manifest.json is
        excluded from its own hash list.

        Icon names the extracted or copied app-icon.<ext> in the same folder
        when the packager declares an IconSource header tag; it is absent
        otherwise and is covered by FileHashes when present.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][hashtable]$ManifestData,
        [AllowNull()][string]$PackagerScriptPath
    )

    $stageRoot = Split-Path -Path $Path -Parent
    $manifestName = Split-Path -Path $Path -Leaf

    # The icon lands before the hashes are computed so it is covered by stage
    # integrity like any other payload file. The packager script is located
    # from the call stack rather than a parameter, which keeps all 284
    # packagers' Write-StageManifest calls unchanged.
    if (-not $PSBoundParameters.ContainsKey('PackagerScriptPath') -or [string]::IsNullOrWhiteSpace($PackagerScriptPath)) {
        $callerFrame = @(Get-PSCallStack | Where-Object { $_.ScriptName -and $_.ScriptName -ne $PSCommandPath }) | Select-Object -First 1
        if ($callerFrame) { $PackagerScriptPath = [string]$callerFrame.ScriptName }
    }
    # A requested install mode rewrites arguments, uninstaller, detection and
    # wrappers before the icon lands and the hashes are computed.
    $requestedMode = Get-RequestedInstallMode
    if ($requestedMode) {
        [void](Set-StageManifestInstallMode -StageRoot $stageRoot -ManifestData $ManifestData -Mode $requestedMode)
    }

    # The signature rule runs on the staged copy of the installer, the file that ships. A copy that was reused from an earlier run,
    # or that differs from the file that the download check saw, gets the same check, and the SHA-256 enters the record only after
    # a valid signature. A bad digest or a revoked or distrusted chain stops the stage and removes the copy.
    $recordedSignature = $null
    $stagedInstallerName = [string]$ManifestData['InstallerFile']
    if (-not [string]::IsNullOrWhiteSpace($stagedInstallerName)) {
        $stagedInstallerPath = Join-Path $stageRoot $stagedInstallerName
        if ($script:SignedFileExtensions -contains [System.IO.Path]::GetExtension($stagedInstallerPath).ToLowerInvariant() -and
            (Test-Path -LiteralPath $stagedInstallerPath -PathType Leaf)) {
            $recordedSignature = Assert-InstallerTrust -Path $stagedInstallerPath
        }
    }
    # The signer and the thumbprint of the installer, when the download was checked (Test-DownloadedInstallerSignature).
    if (-not $recordedSignature) { $recordedSignature = Get-RecordedInstallerSignature -FileName ([string]$ManifestData['InstallerFile']) }
    if ($recordedSignature) { $ManifestData['InstallerSignature'] = $recordedSignature }

    Add-StageIcon -StageRoot $stageRoot -ManifestData $ManifestData -PackagerScriptPath $PackagerScriptPath

    # Operator command overrides resolve before finalization so the launcher
    # chain check inspects the commands the build actually ships.
    $stageOverrides = Get-RequestedCommandOverrides
    if ($stageOverrides) {
        $ManifestData['CommandOverrides'] = @{
            Install   = [string]$stageOverrides.Install
            Uninstall = [string]$stageOverrides.Uninstall
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$stageOverrides.Install)) {
            $ManifestData['InstallCommandLine'] = [string]$stageOverrides.Install
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$stageOverrides.Uninstall)) {
            $ManifestData['UninstallCommandLine'] = [string]$stageOverrides.Uninstall
        }
        Write-Log "Command overrides recorded in manifest."
    }

    # Profile customization, custom source files and script signing all land
    # here, after the icon and before hashing, so every byte the finalizer
    # writes is covered by FileHashes and nothing edits a signed file after.
    if (Get-Command -Name Invoke-StageFinalization -ErrorAction SilentlyContinue) {
        [void](Invoke-StageFinalization -StageRoot $stageRoot -ManifestData $ManifestData -PackagerScriptPath $PackagerScriptPath)
    }

    $fileHashes = Get-StageFileHashes -Root $stageRoot -Exclude @($manifestName)

    $ManifestData['SchemaVersion'] = 4
    $ManifestData['StagedAt'] = (Get-Date -Format 'o')
    $ManifestData['FileHashes'] = @($fileHashes)
    # FileHashes cannot cover the manifest that records them, so a separate
    # digest seals the resolved plan: commands, detection, timing, signing.
    $ManifestData['PlanDigest'] = Get-StageManifestPlanDigest -ManifestData $ManifestData

    $json = $ManifestData | ConvertTo-Json -Depth 8
    # The file is written from the bytes that the seal covers: UTF-8 with a byte order mark, as Set-Content -Encoding UTF8 does.
    $manifestBytes = (New-Object System.Text.UTF8Encoding($true)).GetPreamble() + [System.Text.Encoding]::UTF8.GetBytes($json + [Environment]::NewLine)
    [System.IO.File]::WriteAllBytes($Path, $manifestBytes)
    Write-StageSeal -ManifestPath $Path -Bytes $manifestBytes
    Write-Log "Wrote stage manifest         : $Path"
    Write-Log ("Recorded file hashes         : {0} file(s)" -f @($fileHashes).Count)

    $verification = Compare-StageFileHashes -Root $stageRoot -Expected $fileHashes -Exclude @($manifestName)
    if (-not $verification.Pass) {
        throw ("Stage integrity verification failed: {0}" -f (Format-StageFileHashComparison -Comparison $verification))
    }
    Write-Log ("Stage integrity verified     : {0} file(s)" -f $verification.ExpectedCount)

    # The build record is the workbench's durable provenance for this stage and
    # the only copy of the signed detection/requirement scripts that survives
    # content pruning.
    if (Get-Command -Name Write-BuildRecord -ErrorAction SilentlyContinue) {
        [void](Write-BuildRecord -StageRoot $stageRoot -Manifest $ManifestData)
    }
}

function Format-ApplicationTitleArchitecture {
    <#
    .SYNOPSIS
        Applies the architecture rule to a final application title.
    .DESCRIPTION
        A repeated tag such as (x64) (x64) becomes one. A trailing tag (x64), (x86), (arm64),
        (arm), (32-bit) or (64-bit) goes when -Append is false. Same rule as App Packager Desktop.
    #>
    param([Parameter(Mandatory)][string]$Title, [bool]$Append = $true)
    $tag = '\(\s*(?:x64|x86|arm64|arm|32-bit|64-bit)\s*\)'
    $result = [regex]::Replace($Title, '(' + $tag + ')(\s+\1)+', '$1', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase, $script:RegexTimeout)
    if (-not $Append) { $result = [regex]::Replace($result, '\s*' + $tag + '\s*$', '', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase, $script:RegexTimeout) }
    return $result.Trim()
}

function Get-PackagedApplicationName {
    param(
        [Parameter(Mandatory)][string]$AppName,
        [Parameter(Mandatory)][string]$Version,
        [ValidateSet('', 'Default', 'IncludeVersion', 'NoVersion')][string]$Mode = $env:APP_PACKAGER_TITLE_MODE
    )
    if (-not $Mode -or $Mode -eq 'Default') { return $AppName }
    # Remove only this release's exact version token, preserving product
    # years, architecture, language, and channel qualifiers.
    $pattern = '(?<![\w.])v?' + [regex]::Escape($Version) + '(?![\w.])'
    if ($Mode -eq 'IncludeVersion' -and [regex]::IsMatch($AppName, $pattern, 'IgnoreCase')) { return $AppName }
    $baseName = [regex]::Replace($AppName, $pattern, '', 'IgnoreCase')
    $baseName = $baseName -replace '\(\s*\)', ''
    $baseName = [regex]::Replace($baseName, '\s+-\s+(?=\(|$)', ' ', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase, $script:RegexTimeout) -replace '\s{2,}', ' '
    $baseName = $baseName.Trim().TrimEnd('-').Trim()
    if (-not $baseName) { throw 'Application title cannot consist only of its version.' }
    if ($Mode -eq 'IncludeVersion') { return "$baseName - $Version" }
    return $baseName
}

function Write-PackagePreflight {
    param([Parameter(Mandatory)][string]$AppName, [Parameter(Mandatory)][string]$Version)
    # Only the isolated GUI probe process sets this flag. Stop at the
    # packager's authoritative manifest selection, before share/site writes.
    if ($env:APP_PACKAGER_PACKAGE_PREFLIGHT -eq '1') {
        $identity = @{ AppName = $AppName; Version = $Version } | ConvertTo-Json -Compress
        # Packagers assign Read-StageManifest to a variable: bypass the
        # success pipeline so the probe marker still reaches child stdout.
        [Console]::Out.WriteLine("[APP_PACKAGER_PREFLIGHT] $identity")
        exit 0
    }
}

function Get-FileHeaderBytes {
    <#
    .SYNOPSIS
        The first Count bytes of a file as a byte array, fewer when the
        file is shorter. Throws when the file cannot be opened.
    .DESCRIPTION
        Get-Content -Encoding Byte does not exist in PowerShell 7 and
        -AsByteStream does not exist in Windows PowerShell; a stream read
        works on both hosts.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][ValidateRange(1, 1048576)][int]$Count
    )
    $stream = [System.IO.File]::OpenRead($Path)
    try {
        $buffer = New-Object byte[] $Count
        $read = $stream.Read($buffer, 0, $Count)
        if ($read -lt $Count) { $buffer = $buffer[0..([Math]::Max($read, 1) - 1)]; if ($read -eq 0) { $buffer = [byte[]]@() } }
        return ,[byte[]]$buffer
    }
    finally { $stream.Dispose() }
}

function Read-StageManifest {
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Stage manifest not found: $Path"
    }
    # The file is read once. The check and the parse use the same bytes.
    $manifestBytes = [System.IO.File]::ReadAllBytes($Path)
    Assert-StageManifestTrusted -ManifestPath $Path -Bytes $manifestBytes
    $json = (New-Object System.Text.UTF8Encoding($false)).GetString($manifestBytes).TrimStart([char]0xFEFF)
    $manifest = $json | ConvertFrom-Json

    if (-not $manifest.SchemaVersion) {
        throw "Invalid stage manifest (missing SchemaVersion): $Path"
    }

    # A newer AppPackager can add fields this build would silently ignore, and
    # an ignored detection or signing field publishes the wrong thing.
    $schemaVersion = [int]$manifest.SchemaVersion
    if ($schemaVersion -gt 4) {
        throw "Stage manifest schema version $schemaVersion is newer than this AppPackager understands (maximum 4): $Path. Update AppPackager, or re-run the Stage phase with this version."
    }

    $hasFileHashes = ($manifest.PSObject.Properties.Name -contains 'FileHashes') -and $null -ne $manifest.FileHashes
    if (-not $hasFileHashes) {
        if ($schemaVersion -ge 3) {
            throw "Invalid stage manifest (SchemaVersion $($manifest.SchemaVersion) missing FileHashes): $Path"
        }
        Write-Log "Stage manifest has no file hashes; byte-level integrity verification skipped for this pre-1.0.7 manifest." -Level WARN
    }

    Write-Log "Read stage manifest          : $Path"
    $titleMode = [string]$env:APP_PACKAGER_TITLE_MODE
    if ($manifest.PSObject.Properties['TitleMode'] -and [string]$manifest.TitleMode) { $titleMode = [string]$manifest.TitleMode }
    # The title lock: an application with supersedence on carries the version in its title, because this release and the older
    # one must be separate applications. The notice names the application whose title changes, so nobody is surprised.
    $lockId = [string](Get-SupersedenceProperty $manifest 'ApplicationId')
    if ([string]::IsNullOrWhiteSpace($lockId)) { $lockId = [string](Get-SupersedenceFallbackApplicationId) }
    if (-not [string]::IsNullOrWhiteSpace($lockId) -and $titleMode -ne 'IncludeVersion') {
        try {
            $lockResolved = Resolve-Supersedence -Settings (Get-SupersedenceSettings) -ApplicationId $lockId -CommandLine (Get-SupersedenceCommandLine)
            if ([string]$lockResolved.Mode.Value -ne 'Off') {
                $titleBefore = $(if ($titleMode -and $titleMode -ne 'Default') { Get-PackagedApplicationName -AppName $manifest.AppName -Version $manifest.SoftwareVersion -Mode $titleMode } else { [string]$manifest.AppName })
                if (-not (Test-SupersedenceVersionInTitle -Title $titleBefore -Version ([string]$manifest.SoftwareVersion))) {
                    Write-Log (Get-SupersedenceTitleNotice -Title $titleBefore) -Level WARN
                }
                $titleMode = 'IncludeVersion'
            }
        }
        catch { $null = $_ }
    }
    if ($titleMode -and $titleMode -ne 'Default') {
        $manifest.AppName = Get-PackagedApplicationName -AppName $manifest.AppName -Version $manifest.SoftwareVersion -Mode $titleMode
    }
    if ($env:APP_PACKAGER_TITLE_APPEND_ARCH -eq '0') {
        $manifest.AppName = Format-ApplicationTitleArchitecture -Title ([string]$manifest.AppName) -Append $false
    }
    if ($env:APP_PACKAGER_PACKAGE_PREFLIGHT -eq '1') {
        Write-PackagePreflight -AppName $manifest.AppName -Version $manifest.SoftwareVersion
    }
    return $manifest
}

# ---------------------------------------------------------------------------
# ConfigMgr helpers (continued)
# ---------------------------------------------------------------------------

function Remove-CMApplicationRevisionHistoryByCIId {
    param(
        [Parameter(Mandatory)][UInt32]$CI_ID,
        [UInt32]$KeepLatest = 1
    )

    $history = Get-CMApplicationRevisionHistory -Id $CI_ID -ErrorAction SilentlyContinue
    if (-not $history) { return }

    $revs = @()
    foreach ($h in @($history)) {
        if ($h.PSObject.Properties.Name -contains 'Revision') { $revs += [UInt32]$h.Revision; continue }
        if ($h.PSObject.Properties.Name -contains 'CIVersion') { $revs += [UInt32]$h.CIVersion; continue }
    }

    $revs = $revs | Sort-Object -Unique -Descending
    if ($revs.Count -le $KeepLatest) { return }

    foreach ($rev in ($revs | Select-Object -Skip $KeepLatest)) {
        try {
            Remove-CMApplicationRevisionHistory -Id $CI_ID -Revision $rev -Force -ErrorAction Stop
        }
        catch [System.Management.Automation.ItemNotFoundException] {
            # Removing one revision can retire others in the same chain, so a
            # revision enumerated a moment ago may already be gone. Cleanup is
            # housekeeping and must not fail a completed application.
            Write-Log ("Revision {0} already removed : CI_ID {1}" -f $rev, $CI_ID) -Level DEBUG
        }
    }
}

# ---------------------------------------------------------------------------
# Network path helpers
# ---------------------------------------------------------------------------

function Get-NetworkAppRoot {
    <#
    .SYNOPSIS
        Creates and returns the network content root for an application.

    .DESCRIPTION
        Builds the path <FileServerPath>\Applications\<VendorFolder>\<AppFolder>,
        creating each level if it does not exist. Returns the final path.
    #>
    param(
        [Parameter(Mandatory)][string]$FileServerPath,
        [Parameter(Mandatory)][string]$VendorFolder,
        [Parameter(Mandatory)][string]$AppFolder
    )

    # Windows strips trailing dots and spaces when creating a directory, but the site stores the
    # literal path and resolves it through \\?\UNC\, which does not normalize: an untrimmed segment
    # distributes as 0x80070003. Trim before the path reaches either side.
    $appsRoot   = Join-Path $FileServerPath "Applications"
    $vendorPath = Join-Path $appsRoot ($VendorFolder.TrimEnd([char]'.', [char]' '))
    $appPath    = Join-Path $vendorPath ($AppFolder.TrimEnd([char]'.', [char]' '))

    Initialize-Folder -Path $appsRoot -NoProtect
    Initialize-Folder -Path $vendorPath -NoProtect
    Initialize-Folder -Path $appPath -NoProtect

    return $appPath
}

# ---------------------------------------------------------------------------
# Content wrapper generation
# ---------------------------------------------------------------------------

function Write-ContentWrappers {
    <#
    .SYNOPSIS
        Creates install/uninstall .bat and .ps1 wrapper files in a content folder.

    .DESCRIPTION
        Writes four files to OutputPath: install.bat, install.ps1, uninstall.bat,
        uninstall.ps1. The .bat files are thin shims that call the corresponding
        .ps1. The .ps1 content is passed as strings by the caller.

        Overwrites existing wrapper files so regenerated staged content remains
        deterministic. All files are written with -Encoding ASCII to avoid BOM
        issues.

    .PARAMETER InstallBatExitCode
        Exit code expression for install.bat. Default: '%ERRORLEVEL%'.
        Use '3010' for products that always require reboot (for example VMware Tools).

    .PARAMETER UninstallBatExitCode
        Exit code expression for uninstall.bat. Default: '%ERRORLEVEL%'.
    #>
    param(
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory)][string]$InstallPs1Content,
        [Parameter(Mandatory)][string]$UninstallPs1Content,
        [string]$InstallBatExitCode   = '%ERRORLEVEL%',
        [string]$UninstallBatExitCode = '%ERRORLEVEL%'
    )

    $InstallPs1Content   = Add-StartProcessFailFast $InstallPs1Content
    $UninstallPs1Content = Add-StartProcessFailFast $UninstallPs1Content

    $installBatPath   = Join-Path $OutputPath "install.bat"
    $installPs1Path   = Join-Path $OutputPath "install.ps1"
    $uninstallBatPath = Join-Path $OutputPath "uninstall.bat"
    $uninstallPs1Path = Join-Path $OutputPath "uninstall.ps1"

    # .bat wrapper template: @echo off, call PowerShell, propagate exit code
    # When exit code override is set (e.g. 3010), only apply on success --
    # real failures must propagate so ConfigMgr can detect them.
    # Signed deployment mode removes the execution-policy argument so the
    # endpoint's configured policy governs the launched script.
    $signed = Get-PolicyFlag -Policy (Resolve-CommonSigningPolicy) -Name 'SignDeployment'
    $installLaunch = Get-DeploymentLauncherCommandLine -ScriptToken '%~dp0install.ps1' -Signed:$signed
    $uninstallLaunch = Get-DeploymentLauncherCommandLine -ScriptToken '%~dp0uninstall.ps1' -Signed:$signed

    $installBat = if ($InstallBatExitCode -eq '%ERRORLEVEL%') {
        (@(
            '@echo off',
            $installLaunch,
            'exit /b %ERRORLEVEL%'
        ) -join "`r`n")
    } else {
        (@(
            '@echo off',
            $installLaunch,
            ('if %ERRORLEVEL% EQU 0 exit /b {0}' -f $InstallBatExitCode),
            'exit /b %ERRORLEVEL%'
        ) -join "`r`n")
    }

    $uninstallBat = if ($UninstallBatExitCode -eq '%ERRORLEVEL%') {
        (@(
            '@echo off',
            $uninstallLaunch,
            'exit /b %ERRORLEVEL%'
        ) -join "`r`n")
    } else {
        (@(
            '@echo off',
            $uninstallLaunch,
            ('if %ERRORLEVEL% EQU 0 exit /b {0}' -f $UninstallBatExitCode),
            'exit /b %ERRORLEVEL%'
        ) -join "`r`n")
    }

    $files = @(
        @{ Path = $installBatPath;   Content = $installBat;          Label = 'install.bat' },
        @{ Path = $installPs1Path;   Content = $InstallPs1Content;   Label = 'install.ps1' },
        @{ Path = $uninstallBatPath; Content = $uninstallBat;        Label = 'uninstall.bat' },
        @{ Path = $uninstallPs1Path; Content = $UninstallPs1Content; Label = 'uninstall.ps1' }
    )

    foreach ($f in $files) {
        Set-Content -LiteralPath $f.Path -Value $f.Content -Encoding ASCII -Force -ErrorAction Stop
        Write-Log "Wrote wrapper                : $($f.Label)"
    }
}

function ConvertTo-SingleQuotedContent {
    <#
    .SYNOPSIS
        Escapes text for use inside a single-quoted PowerShell string literal
        in generated script content.

    .DESCRIPTION
        PowerShell ends a single-quoted string at an apostrophe and also at the
        typographic quotes U+2018, U+2019, U+201A and U+201B. Doubling only the
        apostrophe leaves the other four able to end the literal early, so
        text that came from a vendor page or a file name could add statements
        to the generated script.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)

    return [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($Text)
}

function Add-StartProcessFailFast {
    <#
    .SYNOPSIS
        Wraps each captured Start-Process call in wrapper script content so a
        target that cannot start ends the script with exit code 1.

    .DESCRIPTION
        Start-Process reports a target that cannot start as a statement-
        terminating error, which -ErrorAction does not turn into a script-
        terminating one. The script then continues, reads ExitCode from a null
        process, and exits 0, which reports success for an install or
        uninstall that never ran. Inside try/catch the failure is caught and
        the script exits 1.

        Only single-line assignments of the form $name = Start-Process ... are
        changed. A line that names -ErrorAction, ends in a line continuation,
        or carries a pipeline is left as written. Remove-StartProcessFailFast
        reverses the change.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Content)

    # A backtick that escapes a character inside an argument is part of the
    # call; a backtick at the line end is a continuation and stays unmatched.
    # A line with a statement separator or a comment mark is left as written.
    $pattern = '(?m)^(?<indent>[ \t]*)(?<call>\$\w+[ \t]*=[ \t]*Start-Process\b(?:(?!-ErrorAction)(?:`[^\r\n]|[^\r\n`|;#]))*?)(?<end>[ \t]*)(?=\r?$)'
    return [regex]::Replace($Content, $pattern, '${indent}try { ${call} -ErrorAction Stop } catch { Write-Error $$_.Exception.Message; exit 1 }${end}')
}

function Remove-StartProcessFailFast {
    <#
    .SYNOPSIS
        Returns wrapper script content as it was before Add-StartProcessFailFast.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Content)

    $pattern = '(?m)^(?<indent>[ \t]*)try \{ (?<call>\$\w+[ \t]*=[ \t]*Start-Process\b[^\r\n]*?) -ErrorAction Stop \} catch \{ Write-Error \$_\.Exception\.Message; exit 1 \}(?<end>[ \t]*)(?=\r?$)'
    return [regex]::Replace($Content, $pattern, '${indent}${call}${end}')
}

function New-MsiWrapperContent {
    <#
    .SYNOPSIS
        Returns install and uninstall .ps1 content strings for an MSI product.

    .DESCRIPTION
        Generates PowerShell script content that uses Start-Process with
        array-based ArgumentList (avoiding quoting issues). Returns a hashtable
        with Install and Uninstall keys.

        -ExtraInstallArgs: optional MSI properties (for example "APITOKEN=xxx",
        'ASSIGNMENTOPTIONS="--grant-easy-access"') appended to the install
        command line. Each entry becomes one Start-Process argument.

        -PostInstallKillProcesses: optional array of process names (no .exe)
        that the install.ps1 should Stop-Process after msiexec returns. Used
        to kill the installer-spawned GUI that runs under the SYSTEM context
        (TeamViewer, TeamViewer Host, anything else that helpfully launches
        a post-install splash).
    #>
    param(
        [Parameter(Mandatory)][string]$MsiFileName,
        [string[]]$ExtraInstallArgs = @(),
        [string[]]$PostInstallKillProcesses = @(),
        [string[]]$ExtraUninstallArgs = @()
    )

    # The filename lands inside a single-quoted literal in the generated
    # script; an unescaped quote character terminates the string early.
    $MsiFileName = ConvertTo-SingleQuotedContent $MsiFileName

    $installLines = @(
        ('$msiPath = Join-Path $PSScriptRoot ''{0}''' -f $MsiFileName),
        '$args = @(''/i'', "`"$msiPath`"", ''/qn'', ''/norestart'')'
    )
    foreach ($extra in $ExtraInstallArgs) {
        $escaped = ConvertTo-SingleQuotedContent $extra
        $installLines += ('$args += ''{0}''' -f $escaped)
    }
    $installLines += '$proc = Start-Process msiexec.exe -ArgumentList $args -Wait -PassThru -NoNewWindow'
    $installLines += '$exit = $proc.ExitCode'
    if ($PostInstallKillProcesses.Count -gt 0) {
        $procList = ($PostInstallKillProcesses | ForEach-Object { "'" + (ConvertTo-SingleQuotedContent $_) + "'" }) -join ', '
        $installLines += ('foreach ($pn in @({0})) {{ Get-Process -Name $pn -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue }}' -f $procList)
    }
    $installLines += 'exit $exit'
    $install = $installLines -join "`r`n"

    $uninstallLines = @(
        ('$msiPath = Join-Path $PSScriptRoot ''{0}''' -f $MsiFileName),
        '$args = @(''/x'', "`"$msiPath`"", ''/qn'', ''/norestart'')'
    )
    foreach ($extra in $ExtraUninstallArgs) {
        $uninstallLines += ('$args += ''{0}''' -f (ConvertTo-SingleQuotedContent $extra))
    }
    $uninstallLines += '$proc = Start-Process msiexec.exe -ArgumentList $args -Wait -PassThru -NoNewWindow'
    $uninstallLines += 'exit $proc.ExitCode'
    $uninstall = $uninstallLines -join "`r`n"

    return @{
        Install   = $install
        Uninstall = $uninstall
    }
}

function Get-MsixRegionScript {
    <#
    .SYNOPSIS
        Returns the lines of a generated install script that set $regions for
        the call to Add-AppxProvisionedPackage.

    .DESCRIPTION
        Without a region list, Windows provisions a package only if it is
        pinned to the Start layout. -Regions applies to client Windows, version
        1803 (build 17134) and later.
    #>
    return (@(
        '$regions = @{}',
        'try { $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop } catch { [Console]::Error.WriteLine($_.Exception.Message); exit 1 }',
        'if ($os.ProductType -eq 1 -and [int]$os.BuildNumber -ge 17134) { $regions[''Regions''] = ''all'' }'
    ) -join "`r`n")
}

function New-MsixWrapperContent {
    <#
    .SYNOPSIS
        Returns install and uninstall .ps1 content strings for an MSIX/APPX
        package, using the Script deployment-type pattern (install.bat +
        install.ps1) so ConfigMgr treats it the same way as MSI / EXE packagers.

    .DESCRIPTION
        ConfigMgr also supports a native MSIX deployment type through
        Add-CMWindowsAppxDeploymentType, but the house rule is Script
        deployment for everything we can shoehorn that way (single code
        path, uniform logging, consistent detection authoring). These
        wrappers use Add-AppxProvisionedPackage for deployment-wide
        (per-device) installs. Per-user MSIX can layer on top of this
        pattern but isn't the default.

        -MsixFileName  : name of the .msix / .appx / .msixbundle in the
                         package content folder.
        -Provisioned   : when true (default), installs through
                         Add-AppxProvisionedPackage -Online so all users
                         (including new accounts) get the app. Uninstall
                         uses Remove-AppxProvisionedPackage.
                         When false, installs per-user through Add-AppxPackage.
        -DependencyFileName : framework packages in the content folder, as
                         paths below it. The install hands them to the one
                         call that installs the package.
        -PublisherId   : optional publisher id of the package. The uninstall
                         then removes only packages of that publisher.
        -SignatureSha1 : optional SHA1 thumbprint of the expected signing
                         certificate. When set, install.ps1 verifies the
                         MSIX is signed by that cert before invoking the
                         AppX cmdlet (catches tampered / wrong-package
                         downloads before deployment).
    #>
    param(
        [Parameter(Mandatory)][string]$MsixFileName,
        [bool]$Provisioned = $true,
        [string]$SignatureSha1 = '',
        [string[]]$DependencyFileName = @(),
        [string]$PublisherId = ''
    )

    # The file name lands inside single-quoted literals in the generated scripts.
    $MsixFileName = ConvertTo-SingleQuotedContent $MsixFileName

    $sigCheckLines = @()
    if (-not [string]::IsNullOrWhiteSpace($SignatureSha1)) {
        $sigCheckLines = @(
            ('$expected = ''{0}''' -f (ConvertTo-SingleQuotedContent $SignatureSha1)),
            '$sig = Get-AuthenticodeSignature -LiteralPath $msixPath',
            'if ($sig.Status -ne ''Valid'') { Write-Error "MSIX signature not valid: $($sig.Status)"; exit 2 }',
            'if ($sig.SignerCertificate.Thumbprint -ne $expected) { Write-Error "MSIX signed by unexpected cert (got $($sig.SignerCertificate.Thumbprint), expected $expected)"; exit 3 }'
        )
    }

    $dependencyLines = @()
    $dependencyArgument = ''
    if ($DependencyFileName.Count -gt 0) {
        $list = ($DependencyFileName | ForEach-Object { "(Join-Path `$PSScriptRoot '" + (ConvertTo-SingleQuotedContent $_) + "')" }) -join ', '
        $dependencyLines = @(
            ('$dependencies = @({0})' -f $list),
            'foreach ($dependency in $dependencies) { if (-not (Test-Path -LiteralPath $dependency)) { [Console]::Error.WriteLine("Dependency package not found: $dependency"); exit 1 } }'
        )
        $dependencyArgument = if ($Provisioned) { ' -DependencyPackagePath $dependencies' } else { ' -DependencyPath $dependencies' }
    }

    $readManifest = @(
        'Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem',
        ('$msixPath = Join-Path $PSScriptRoot ''{0}''' -f $MsixFileName),
        'if (-not (Test-Path -LiteralPath $msixPath)) { exit 0 }',
        '$zip = [System.IO.Compression.ZipFile]::OpenRead($msixPath)',
        'try {',
        '    $entry = $zip.GetEntry(''AppxManifest.xml'')',
        '    if (-not $entry) { Write-Error ''AppxManifest.xml not found in MSIX''; exit 4 }',
        '    $reader = New-Object System.IO.StreamReader($entry.Open())',
        '    try { $manifest = New-Object System.Xml.XmlDocument; $manifest.XmlResolver = $null; $manifest.LoadXml($reader.ReadToEnd()) } finally { $reader.Dispose() }',
        '} finally { $zip.Dispose() }',
        '$name = $manifest.Package.Identity.Name'
    )

    $publisherFilter = ''
    $installedFilter = ''
    if (-not [string]::IsNullOrWhiteSpace($PublisherId)) {
        $publisher = ConvertTo-SingleQuotedContent $PublisherId
        $publisherFilter = " -and `$_.PackageName -like '*_$publisher'"
        $installedFilter = " | Where-Object { `$_.PublisherId -eq '$publisher' }"
    }

    if ($Provisioned) {
        $installBody = $dependencyLines + @(
            (Get-MsixRegionScript),
            ('try {{ Add-AppxProvisionedPackage -Online -PackagePath $msixPath{0} -SkipLicense -ErrorAction Stop @regions | Out-Null }} catch {{ [Console]::Error.WriteLine($_.Exception.Message); exit 1 }}' -f $dependencyArgument)
        )
        # Both removals run even when the first one fails: a user copy that is newer than the provisioned
        # package refuses the deprovision, while the removal for all users then takes the provisioning
        # entry away. The result is the provisioning entry that is left, judged only after a failure.
        $uninstallBody = $readManifest + @(
            ('$mine = {{ @(Get-AppxProvisionedPackage -Online -ErrorAction Stop | Where-Object {{ $_.DisplayName -eq $name{0} }}) }}' -f $publisherFilter),
            '$failure = $null',
            'try {',
            '    foreach ($package in (& $mine)) { Remove-AppxProvisionedPackage -Online -PackageName $package.PackageName -ErrorAction Stop | Out-Null }',
            '} catch { $failure = $_.Exception.Message }',
            'try {',
            ('    Get-AppxPackage -AllUsers -Name $name -ErrorAction Stop{0} | ForEach-Object {{ Remove-AppxPackage -Package $_.PackageFullName -AllUsers -ErrorAction Stop }}' -f $installedFilter),
            '} catch { if (-not $failure) { $failure = $_.Exception.Message } }',
            'if ($failure) {',
            '    try { $left = @(& $mine) } catch { [Console]::Error.WriteLine($failure); exit 1 }',
            '    if ($left.Count -gt 0) { [Console]::Error.WriteLine($failure); exit 1 }',
            '}',
            'exit 0'
        )
    } else {
        $installBody = $dependencyLines + @(
            ('try {{ Add-AppxPackage -Path $msixPath{0} -ErrorAction Stop }} catch {{ [Console]::Error.WriteLine($_.Exception.Message); exit 1 }}' -f $dependencyArgument)
        )
        $uninstallBody = $readManifest + @(
            ('try {{ Get-AppxPackage -Name $name -ErrorAction Stop{0} | Remove-AppxPackage -ErrorAction Stop }} catch {{ [Console]::Error.WriteLine($_.Exception.Message); exit 1 }}' -f $installedFilter),
            'exit 0'
        )
    }

    $installLines = @(
        'Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem',
        ('$msixPath = Join-Path $PSScriptRoot ''{0}''' -f $MsixFileName),
        'if (-not (Test-Path -LiteralPath $msixPath)) { Write-Error "MSIX not found: $msixPath"; exit 1 }'
    ) + $sigCheckLines + $installBody + @('exit 0')

    return @{
        Install   = ($installLines -join "`r`n")
        Uninstall = ($uninstallBody -join "`r`n")
    }
}

function Get-MsixManifestDocument {
    <#
    .SYNOPSIS
        Returns AppxManifest.xml of an MSIX or APPX package as an XML document.
    #>
    param([Parameter(Mandatory)][string]$Path)

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.GetEntry('AppxManifest.xml')
        if (-not $entry) { throw "AppxManifest.xml not found in the package: $Path" }
        $reader = New-Object System.IO.StreamReader($entry.Open())
        try { $manifest = ConvertTo-SafeXml -Text (Read-BoundedText -Reader $reader) } finally { $reader.Dispose() }
    }
    finally { $zip.Dispose() }

    return $manifest
}

function Get-MsixPublisherId {
    <#
    .SYNOPSIS
        Returns the 13-character publisher id that completes a package full name.

    .DESCRIPTION
        The first 64 bits of the SHA-256 of the UTF-16LE publisher string, padded
        with one zero bit and written in 5-bit groups over the Crockford base32
        alphabet.
    #>
    param([Parameter(Mandatory)][string]$Publisher)

    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { $digest = $sha.ComputeHash([System.Text.Encoding]::Unicode.GetBytes($Publisher)) }
    finally { $sha.Dispose() }

    $bits = ''
    foreach ($byte in $digest[0..7]) { $bits += [Convert]::ToString($byte, 2).PadLeft(8, '0') }
    $bits += '0'

    $alphabet = '0123456789abcdefghjkmnpqrstvwxyz'
    $id = ''
    for ($i = 0; $i -lt 65; $i += 5) { $id += $alphabet[[Convert]::ToInt32($bits.Substring($i, 5), 2)] }
    return $id
}

function Get-MsixReplacementWarning {
    <#
    .SYNOPSIS
        Returns the warning for an MSIX publish that leaves an application of
        another installer type in place, or nothing.

    .DESCRIPTION
        The MSIX detections name the provisioning store, an Appx cmdlet or the
        WindowsApps folder, and a Windows app package deployment type names its
        technology. A model with none of them was made for another installer
        type. An empty model gives no warning.
    #>
    param(
        [Parameter(Mandatory)]$Manifest,
        [Parameter(Mandatory)][string]$ApplicationName,
        [AllowEmptyString()][string]$ApplicationModel = ''
    )

    if ([string]$Manifest.InstallerType -ne 'MSIX') { return }
    if ([string]::IsNullOrWhiteSpace($ApplicationModel)) { return }
    if ($ApplicationModel -match 'AppxAllUserStore|Get-AppxProvisionedPackage|Get-AppxPackage|WindowsApps|Windows8App') { return }
    return "The ConfigMgr application '$ApplicationName' detects no MSIX package, so this MSIX stage does not replace it by itself. Remove the installer file of the earlier type from the content folder on the share and from the local stage folder first. Then publish with Overwrite, or delete that application and publish again."
}

function Remove-EarlierStageInstaller {
    <#
    .SYNOPSIS
        Removes the installer that an earlier MSI or EXE stage of the same
        folder recorded.

    .DESCRIPTION
        Every file of a version folder becomes content, and the share refuses a
        file that the manifest does not name. Only the file that the earlier
        stage manifest names as its installer is removed, and never the
        installer of the new stage. Call it before the new manifest is written.
    #>
    param(
        [Parameter(Mandatory)][string]$ContentPath,
        [Parameter(Mandatory)][string]$InstallerFile
    )

    $manifestPath = Join-Path $ContentPath 'stage-manifest.json'
    if (-not (Test-Path -LiteralPath $manifestPath)) { return }
    try { $earlier = Get-Content -LiteralPath $manifestPath -Raw -ErrorAction Stop | ConvertFrom-Json }
    catch {
        Write-Log "The earlier stage manifest cannot be read: $($_.Exception.Message)" -Level WARN
        return
    }

    $type = [string]$earlier.InstallerType
    $name = [string]$earlier.InstallerFile
    if ($type -notin 'MSI', 'EXE') { return }
    if ($name -notmatch '^[^\\/:]+\.(msi|exe)$' -or $name -eq $InstallerFile) { return }
    $path = Join-Path $ContentPath $name
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return }
    Remove-Item -LiteralPath $path -Force -ErrorAction Stop
    Write-Log "Removed the installer of the earlier $type stage: $name"
}

function New-MsixDetectionScript {
    <#
    .SYNOPSIS
        Returns a detection script: the provisioned package at the packaged
        version or newer.

    .DESCRIPTION
        Provisioning writes one key per package full name under the all-user
        store, and removing the provisioning removes the key. The script reads
        the 64-bit view, so it needs no elevation and gives the same answer from
        a 32-bit host.
    #>
    param(
        [Parameter(Mandatory)][string]$PackageIdentity,
        [Parameter(Mandatory)][string]$PublisherId,
        [Parameter(Mandatory)][string]$MinimumVersion
    )

    return (@(
        ('$minimum = [version]''{0}''' -f ([version]$MinimumVersion)),
        '$base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64)',
        '$store = $base.OpenSubKey(''SOFTWARE\Microsoft\Windows\CurrentVersion\Appx\AppxAllUserStore\Applications'')',
        'if ($store) {',
        '    foreach ($key in $store.GetSubKeyNames()) {',
        ('        if ($key -match (''^'' + [regex]::Escape(''{0}'') + ''_(?<v>\d+(\.\d+){{1,3}})_[^_]+_[^_]*_'' + [regex]::Escape(''{1}'') + ''$'')) {{' -f (ConvertTo-SingleQuotedContent $PackageIdentity), (ConvertTo-SingleQuotedContent $PublisherId)),
        '            if ([version]$Matches[''v''] -ge $minimum) { Write-Output ''Installed''; break }',
        '        }',
        '    }',
        '}',
        'exit 0'
    ) -join "`r`n")
}

function New-ExeWrapperContent {
    <#
    .SYNOPSIS
        Returns install and uninstall .ps1 content strings for an EXE product.

    .DESCRIPTION
        Generates PowerShell script content that uses Start-Process with
        array-based ArgumentList for the installer EXE. Returns a hashtable
        with Install and Uninstall keys.

        For products where uninstall uses a different command (for example registry
        lookup, msiexec), the caller should build uninstall content directly
        and pass it to Write-ContentWrappers.

        -PostInstallKillProcesses: process names (no .exe) the installer
        launches on success. Start-Process -Wait also waits for those
        descendants, so the wrapper then waits for the installer alone and
        closes the launched instances, which a system-context install would
        otherwise leave running where no user can see them.
    #>
    param(
        [Parameter(Mandatory)][string]$InstallerFileName,
        [Parameter(Mandatory)][string]$InstallArgs,
        [Parameter(Mandatory)][string]$UninstallCommand,
        [string]$UninstallArgs = '',
        [string[]]$PostInstallKillProcesses = @()
    )

    # Filename and uninstall path land inside single-quoted literals in the
    # generated script; an unescaped quote character terminates the string
    # early. InstallArgs/UninstallArgs are excluded: they are caller-authored
    # PowerShell element lists interpolated into @() as-is.
    $InstallerFileName = ConvertTo-SingleQuotedContent $InstallerFileName
    $UninstallCommand  = ConvertTo-SingleQuotedContent $UninstallCommand

    if ($PostInstallKillProcesses.Count -gt 0) {
        $procList = ($PostInstallKillProcesses | ForEach-Object { "'" + (ConvertTo-SingleQuotedContent $_) + "'" }) -join ', '
        # Without -Wait, Windows PowerShell 5.1 leaves ExitCode null after the
        # process exits unless the handle is read while it runs.
        $install = (
            ('$exePath = Join-Path $PSScriptRoot ''{0}''' -f $InstallerFileName),
            ('$proc = Start-Process -FilePath $exePath -ArgumentList @({0}) -PassThru -NoNewWindow' -f $InstallArgs),
            '$null = $proc.Handle',
            '$proc.WaitForExit()',
            '$exit = $proc.ExitCode',
            'Start-Sleep -Seconds 3',
            ('foreach ($pn in @({0})) {{ Get-Process -Name $pn -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue }}' -f $procList),
            'exit $exit'
        ) -join "`r`n"
    }
    else {
        $install = (
            ('$exePath = Join-Path $PSScriptRoot ''{0}''' -f $InstallerFileName),
            ('$proc = Start-Process -FilePath $exePath -ArgumentList @({0}) -Wait -PassThru -NoNewWindow' -f $InstallArgs),
            'exit $proc.ExitCode'
        ) -join "`r`n"
    }

    # The uninstall path may carry %VAR% segments (a per-user uninstaller
    # under %LOCALAPPDATA%); a single-quoted literal would hand them to
    # Start-Process verbatim, so the wrapper expands them at run time in the
    # context the deployment type runs under.
    $uninstallPathLine = ('$uninstallPath = [Environment]::ExpandEnvironmentVariables(''{0}'')' -f $UninstallCommand)
    if ($UninstallArgs -ne '') {
        $uninstall = (
            $uninstallPathLine,
            ('$proc = Start-Process -FilePath $uninstallPath -ArgumentList @({0}) -Wait -PassThru -NoNewWindow' -f $UninstallArgs),
            'exit $proc.ExitCode'
        ) -join "`r`n"
    }
    else {
        $uninstall = (
            $uninstallPathLine,
            '$proc = Start-Process -FilePath $uninstallPath -Wait -PassThru -NoNewWindow',
            'exit $proc.ExitCode'
        ) -join "`r`n"
    }

    return @{
        Install   = $install
        Uninstall = $uninstall
    }
}

function New-TargetSecretBlock {
    <#
    .SYNOPSIS
        Returns install-script lines that give each target its own random
        secret.

    .DESCRIPTION
        The generated lines create a 32 character random value on the target,
        store it computer-protected (DPAPI, LocalMachine) in a folder that only
        SYSTEM, Administrators and the installing account can read, and leave it
        in the named variable for the installer argument list. A later run reuses the stored value so
        the file always matches the product, but only from a folder that those
        principals own and alone can access. If the secret cannot be generated,
        stored or trusted, the script exits 1 before the installer starts.
    #>
    param(
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9-]{1,64}$')][string]$FolderName,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9.-]{1,64}$')][string]$FileName,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z][A-Za-z0-9]{0,31}$')][string]$VariableName,
        [string]$Label = 'product'
    )

    if ($Label -notmatch '^[A-Za-z0-9 ]{1,40}$') { throw "Label '$Label' is not usable." }

    $lines = @(
        'try {',
        '    Add-Type -AssemblyName System.Security -ErrorAction Stop',
        ('    $secretDir = Join-Path $env:ProgramData ''{0}''' -f $FolderName),
        ('    $secretFile = Join-Path $secretDir ''{0}''' -f $FileName),
        '    $trusted = @(''S-1-5-18'', ''S-1-5-32-544'', [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value)',
        '    if (Test-Path -LiteralPath $secretDir) {',
        '        # A folder that already exists is used only when SYSTEM, Administrators or this account own it and',
        '        # are the only principals it grants access to; a standard user can create the folder first.',
        '        $acl = Get-Acl -LiteralPath $secretDir',
        '        $ownerSid = $acl.GetOwner([System.Security.Principal.SecurityIdentifier]).Value',
        '        if ($trusted -notcontains $ownerSid) { throw "the folder $secretDir is owned by $ownerSid" }',
        '        foreach ($rule in $acl.Access) {',
        '            $ruleSid = $rule.IdentityReference.Translate([System.Security.Principal.SecurityIdentifier]).Value',
        '            if ($rule.AccessControlType -eq ''Allow'' -and $trusted -notcontains $ruleSid) { throw "the folder $secretDir grants access to $ruleSid" }',
        '        }',
        '    }',
        '    else {',
        '        New-Item -ItemType Directory -Path $secretDir -Force -ErrorAction Stop | Out-Null',
        '        $grants = @(''*S-1-5-18:(OI)(CI)F'', ''*S-1-5-32-544:(OI)(CI)F'')',
        '        if ($trusted[2] -ne ''S-1-5-18'') { $grants += (''*'' + $trusted[2] + '':(OI)(CI)F'') }',
        '        & icacls.exe $secretDir /inheritance:r /grant:r $grants | Out-Null',
        '        if ($LASTEXITCODE -ne 0) { Remove-Item -LiteralPath $secretDir -Recurse -Force -ErrorAction SilentlyContinue; throw "icacls failed with exit code $LASTEXITCODE" }',
        '    }',
        '    if (Test-Path -LiteralPath $secretFile) {',
        '        $plain = [System.Security.Cryptography.ProtectedData]::Unprotect([System.IO.File]::ReadAllBytes($secretFile), $null, [System.Security.Cryptography.DataProtectionScope]::LocalMachine)',
        ('        ${0} = [System.Text.Encoding]::UTF8.GetString($plain)' -f $VariableName),
        '    }',
        '    else {',
        '        $alphabet = ''ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789''',
        '        $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()',
        '        $chars = New-Object char[] 32',
        '        $byte = New-Object byte[] 1',
        '        for ($index = 0; $index -lt $chars.Length; ) {',
        '            $rng.GetBytes($byte)',
        '            if ($byte[0] -lt (256 - (256 % $alphabet.Length))) { $chars[$index] = $alphabet[$byte[0] % $alphabet.Length]; $index++ }',
        '        }',
        '        $rng.Dispose()',
        ('        ${0} = -join $chars' -f $VariableName),
        ('        $protected = [System.Security.Cryptography.ProtectedData]::Protect([System.Text.Encoding]::UTF8.GetBytes(${0}), $null, [System.Security.Cryptography.DataProtectionScope]::LocalMachine)' -f $VariableName),
        '        [System.IO.File]::WriteAllBytes($secretFile, $protected)',
        '    }',
        '}',
        'catch {',
        ('    Write-Error ("Could not create the {0} secret: " + $_.Exception.Message)' -f $Label),
        '    exit 1',
        '}'
    )
    return ($lines -join "`r`n")
}

function New-PostgreSqlSuperuserSecretBlock {
    <#
    .SYNOPSIS
        Install-script lines that give each target its own PostgreSQL
        superuser password in $pgSuperPassword.
    #>
    param([Parameter(Mandatory)][ValidatePattern('^\d{1,3}$')][string]$MajorVersion)

    return (New-TargetSecretBlock -FolderName 'PostgreSQL-Superuser-Secret' -FileName ('postgresql-{0}.dpapi' -f $MajorVersion) -VariableName 'pgSuperPassword' -Label 'PostgreSQL superuser')
}
# ---------------------------------------------------------------------------
# Supersedence: version rule, Exact guard, supersedence mode
# ---------------------------------------------------------------------------
# The rules are the rules of App Packager Desktop (Services/Supersedence). The version rule sets the
# operator of the version clause in the published detection: Minimum is GreaterEquals (this version or
# newer), Exact is IsEquals (this version only). The supersedence mode sets how the new ConfigMgr
# application relates to the older one of the same product line: Off, Replace, ReplaceAndUninstall.
# A mode is a token here ('Off', 'Replace', 'ReplaceAndUninstall'); the text of a mode is 'Replace and uninstall'.

$script:SupersedenceBlockedText = 'Replace and uninstall needs the version rule Exact. With Minimum, the detection of the old application still finds the new version after the uninstall, and the uninstall is reported as failed. Set the version rule to Exact, or set the supersedence mode to Replace or Off.'

function Get-SupersedenceProperty {
    # The value of a property, or $null when the object has none (safe under strict mode).
    param($InputObject, [Parameter(Mandatory)][string]$Name)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $null
    }
    $p = $InputObject.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function Get-SupersedenceMapEntry {
    # The key and value pairs of a hashtable or of a pscustomobject used as a map.
    param($Map)
    $entries = @()
    if ($null -eq $Map) { return $entries }
    if ($Map -is [System.Collections.IDictionary]) {
        foreach ($key in $Map.Keys) { $entries += [pscustomobject]@{ Key = [string]$key; Value = $Map[$key] } }
    }
    else {
        foreach ($p in $Map.PSObject.Properties) { $entries += [pscustomobject]@{ Key = [string]$p.Name; Value = $p.Value } }
    }
    return $entries
}

function ConvertTo-SupersedenceRule {
    # 'Minimum' or 'Exact' (any letter case), or $null for another word.
    param([AllowNull()][string]$Text)
    switch (([string]$Text).Trim().ToLowerInvariant()) {
        'minimum' { return 'Minimum' }
        'exact' { return 'Exact' }
        default { return $null }
    }
}

function ConvertTo-SupersedenceMode {
    # 'Off', 'Replace' or 'ReplaceAndUninstall', or $null for another word.
    param([AllowNull()][string]$Text)
    switch (([string]$Text).Trim().ToLowerInvariant().Replace('_', '-').Replace(' ', '-')) {
        'off' { return 'Off' }
        'replace' { return 'Replace' }
        { $_ -in @('replace-uninstall', 'replaceanduninstall', 'replace-and-uninstall') } { return 'ReplaceAndUninstall' }
        default { return $null }
    }
}

function Get-SupersedenceModeText {
    param([Parameter(Mandatory)][string]$Mode)
    switch ($Mode) {
        'Replace' { return 'Replace' }
        'ReplaceAndUninstall' { return 'Replace and uninstall' }
        default { return 'Off' }
    }
}

function New-SupersedenceSettings {
    # The shipped settings: Minimum, Minimum and Off.
    [CmdletBinding()]
    param()
    return [pscustomobject]@{
        ConfigMgrVersionRule = 'Minimum'
        IntuneVersionRule    = 'Minimum'
        Mode                 = 'Off'
        TitleOverrides       = @{}
        InstalledValues      = @{}
        AcceptedExactBlocks  = @()
    }
}

function Get-SupersedenceOverrideKey {
    # The key of a per-title override: the application identifier; $null for a title that has none.
    param([AllowNull()][string]$ApplicationId)
    if ([string]::IsNullOrWhiteSpace($ApplicationId)) { return $null }
    return $ApplicationId.Trim()
}

function Get-SupersedenceBlockedCombination {
    # The refusal text when the mode is ReplaceAndUninstall and the ConfigMgr rule is Minimum; $null otherwise.
    param([Parameter(Mandatory)][string]$ConfigMgrRule, [Parameter(Mandatory)][string]$Mode)
    if ($Mode -eq 'ReplaceAndUninstall' -and $ConfigMgrRule -eq 'Minimum') { return $script:SupersedenceBlockedText }
    return $null
}

function Resolve-Supersedence {
    <#
    .SYNOPSIS
        Resolves the version rules and the supersedence mode of one publish.
    .DESCRIPTION
        Each setting resolves by itself in the order command line, per-title override, site default. The
        blocked combination is checked after both are resolved. A word that is not allowed throws.
        CommandLine is an object or a hashtable with VersionRule and Mode (the words as typed), or $null.
    #>
    param(
        [Parameter(Mandatory)]$Settings,
        [AllowNull()][string]$ApplicationId,
        $CommandLine = $null
    )

    $title = $null
    $key = Get-SupersedenceOverrideKey -ApplicationId $ApplicationId
    if ($key) {
        foreach ($entry in @(Get-SupersedenceMapEntry -Map (Get-SupersedenceProperty $Settings 'TitleOverrides'))) {
            if ($entry.Key.Trim() -eq $key) { $title = $entry.Value; break }
        }
    }
    $cliRule = [string](Get-SupersedenceProperty $CommandLine 'VersionRule')
    $cliMode = [string](Get-SupersedenceProperty $CommandLine 'Mode')
    $titleRule = [string](Get-SupersedenceProperty $title 'VersionRule')
    $titleMode = [string](Get-SupersedenceProperty $title 'Mode')

    $rule = {
        param($cli, $over, $site, $name)
        if (-not [string]::IsNullOrWhiteSpace($cli)) { $where = 'the command line option -VersionRule'; $text = $cli; $source = 'CommandLine' }
        elseif (-not [string]::IsNullOrWhiteSpace($over)) { $where = "the override of this title ($name)"; $text = $over; $source = 'TitleOverride' }
        else { $where = "the site default ($name)"; $text = $site; $source = 'SiteDefault' }
        $value = ConvertTo-SupersedenceRule -Text $text
        if (-not $value) { throw "The version rule '$text' in $where is not Minimum or Exact." }
        return [pscustomobject]@{ Value = $value; Source = $source }
    }
    # The per-title override sets one version rule for the title; it applies to both targets.
    $configMgrRule = & $rule $cliRule $titleRule ([string](Get-SupersedenceProperty $Settings 'ConfigMgrVersionRule')) 'ConfigMgr version rule'
    $intuneRule = & $rule $cliRule $titleRule ([string](Get-SupersedenceProperty $Settings 'IntuneVersionRule')) 'Intune version rule'

    if (-not [string]::IsNullOrWhiteSpace($cliMode)) { $where = 'the command line option -Supersedence'; $text = $cliMode; $source = 'CommandLine' }
    elseif (-not [string]::IsNullOrWhiteSpace($titleMode)) { $where = 'the override of this title'; $text = $titleMode; $source = 'TitleOverride' }
    else { $where = 'the site default'; $text = [string](Get-SupersedenceProperty $Settings 'Mode'); $source = 'SiteDefault' }
    $modeValue = ConvertTo-SupersedenceMode -Text $text
    if (-not $modeValue) { throw "The supersedence mode '$text' in $where is not Off, Replace or Replace and uninstall." }
    $mode = [pscustomobject]@{ Value = $modeValue; Source = $source }

    return [pscustomobject]@{
        ConfigMgrRule = $configMgrRule
        IntuneRule    = $intuneRule
        Mode          = $mode
        Blocked       = (Get-SupersedenceBlockedCombination -ConfigMgrRule $configMgrRule.Value -Mode $mode.Value)
    }
}

# ---- the version rule on a detection ----

function Get-SupersedenceClauseDescription {
    # The words of a clause for a log line or a message.
    param([Parameter(Mandatory)]$Clause)
    if ([string](Get-SupersedenceProperty $Clause 'Type') -eq 'File') {
        return ('file {0}\{1}' -f (Get-SupersedenceProperty $Clause 'FilePath'), (Get-SupersedenceProperty $Clause 'FileName'))
    }
    return ('registry {0}\{1}' -f (Get-SupersedenceProperty $Clause 'RegistryKeyRelative'), (Get-SupersedenceProperty $Clause 'ValueName'))
}

function Test-SupersedenceVersionClause {
    # True for the clause that the version rule may change: a File version clause or a registry version clause
    # whose operator is GreaterEquals and whose expected value is the packaged version.
    param([Parameter(Mandatory)]$Clause, [AllowNull()][string]$PackagedVersion)
    if ([string]::IsNullOrWhiteSpace($PackagedVersion)) { return $false }
    $expected = [string](Get-SupersedenceProperty $Clause 'ExpectedValue')
    if ($expected.Trim() -ne $PackagedVersion.Trim()) { return $false }
    $type = [string](Get-SupersedenceProperty $Clause 'Type')
    $operator = [string](Get-SupersedenceProperty $Clause 'Operator')
    $propertyType = [string](Get-SupersedenceProperty $Clause 'PropertyType')
    if ($type -eq 'File') {
        if ([string]::IsNullOrWhiteSpace($propertyType)) { $propertyType = 'Version' }
        if ([string]::IsNullOrWhiteSpace($operator)) { $operator = 'GreaterEquals' }
        return ($propertyType -eq 'Version' -and $operator -eq 'GreaterEquals')
    }
    if ($type -eq 'RegistryKeyValue') {
        $isVersion = ($propertyType -eq 'Version') -or (([string](Get-SupersedenceProperty $Clause 'ValueName')).IndexOf('Version', [StringComparison]::OrdinalIgnoreCase) -ge 0)
        return ($isVersion -and $operator -eq 'GreaterEquals')
    }
    return $false
}

function Copy-SupersedenceObject {
    # A deep copy of a detection (objects, arrays and values); the original is never changed.
    param($InputObject)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [string] -or $InputObject.GetType().IsValueType) { return $InputObject }
    if ($InputObject -is [System.Collections.IEnumerable] -and $InputObject -isnot [System.Collections.IDictionary]) {
        return @(foreach ($item in $InputObject) { Copy-SupersedenceObject -InputObject $item })
    }
    $copy = [ordered]@{}
    foreach ($p in $InputObject.PSObject.Properties) { $copy[$p.Name] = Copy-SupersedenceObject -InputObject $p.Value }
    return [pscustomobject]$copy
}

function Set-SupersedenceOperator {
    param([Parameter(Mandatory)]$Clause, [Parameter(Mandatory)][string]$Operator)
    if ($Clause.PSObject.Properties['Operator']) { $Clause.Operator = $Operator }
    else { Add-Member -InputObject $Clause -NotePropertyName Operator -NotePropertyValue $Operator }
}

function Invoke-SupersedenceWalk {
    # Writes IsEquals to each version clause that the guard allows, and records one outcome per clause.
    param($Detection, [string]$Version, [scriptblock]$Guard, [System.Collections.ArrayList]$Outcomes)
    if ($null -eq $Detection) { return }
    if ([string](Get-SupersedenceProperty $Detection 'Type') -eq 'Compound') {
        foreach ($clause in @(Get-SupersedenceProperty $Detection 'Clauses')) { Invoke-SupersedenceWalk -Detection $clause -Version $Version -Guard $Guard -Outcomes $Outcomes }
        return
    }
    if (-not (Test-SupersedenceVersionClause -Clause $Detection -PackagedVersion $Version)) { return }
    $verdict = $null
    if ($Guard) { $verdict = & $Guard $Detection }
    if (-not $verdict) { $verdict = [pscustomobject]@{ Result = 'ExactBlocked'; Detail = 'No installed value is recorded for this version.' } }
    if ($verdict.Result -eq 'ExactApplied') { Set-SupersedenceOperator -Clause $Detection -Operator 'IsEquals' }
    [void]$Outcomes.Add([pscustomobject]@{ Clause = (Get-SupersedenceClauseDescription -Clause $Detection); Result = $verdict.Result; Detail = $verdict.Detail })
}

function Set-DetectionVersionRule {
    <#
    .SYNOPSIS
        A copy of a detection with the version rule written.
    .DESCRIPTION
        With the rule Minimum the copy equals the original and there are no outcomes. The guard (a script block
        that takes a clause and returns an object with Result and Detail) is asked once for each clause that would change.
    #>
    param(
        [Parameter(Mandatory)]$Detection,
        [AllowNull()][string]$PackagedVersion,
        [Parameter(Mandatory)][ValidateSet('Minimum', 'Exact')][string]$Rule,
        [AllowNull()][scriptblock]$Guard
    )
    $copy = Copy-SupersedenceObject -InputObject $Detection
    $outcomes = New-Object System.Collections.ArrayList
    if ($Rule -eq 'Exact') { Invoke-SupersedenceWalk -Detection $copy -Version $PackagedVersion -Guard $Guard -Outcomes $outcomes }
    return [pscustomobject]@{ Detection = $copy; Outcomes = @($outcomes) }
}

function Set-ManifestVersionRule {
    <#
    .SYNOPSIS
        A copy of a manifest with the version rule written into its detection and into the detection of each deployment type.
    .DESCRIPTION
        The manifest is not changed. With the rule Minimum the original object comes back and there are no outcomes.
    #>
    param(
        [Parameter(Mandatory)]$Manifest,
        [Parameter(Mandatory)][ValidateSet('Minimum', 'Exact')][string]$Rule,
        [AllowNull()][scriptblock]$Guard
    )
    if ($Rule -ne 'Exact') { return [pscustomobject]@{ Manifest = $Manifest; Outcomes = @() } }
    $outcomes = New-Object System.Collections.ArrayList
    $version = [string](Get-SupersedenceProperty $Manifest 'SoftwareVersion')
    $copy = $Manifest.PSObject.Copy()
    $detection = Copy-SupersedenceObject -InputObject (Get-SupersedenceProperty $Manifest 'Detection')
    Invoke-SupersedenceWalk -Detection $detection -Version $version -Guard $Guard -Outcomes $outcomes
    if ($copy.PSObject.Properties['Detection']) { $copy.Detection = $detection } elseif ($null -ne $detection) { Add-Member -InputObject $copy -NotePropertyName Detection -NotePropertyValue $detection }
    $types = Get-SupersedenceProperty $Manifest 'DeploymentTypes'
    if ($types) {
        $newTypes = @()
        foreach ($type in @($types)) {
            $typeCopy = $type.PSObject.Copy()
            $own = Get-SupersedenceProperty $type 'Detection'
            if ($own) {
                $ownCopy = Copy-SupersedenceObject -InputObject $own
                Invoke-SupersedenceWalk -Detection $ownCopy -Version $version -Guard $Guard -Outcomes $outcomes
                $typeCopy.Detection = $ownCopy
            }
            $newTypes += $typeCopy
        }
        $copy.DeploymentTypes = $newTypes
    }
    return [pscustomobject]@{ Manifest = $copy; Outcomes = @($outcomes) }
}

# ---- the Exact guard ----

function Get-SupersedenceRecordKey {
    # The key of a recorded installed value or of an accepted block: the title and the version.
    param([Parameter(Mandatory)][string]$TitleKey, [Parameter(Mandatory)][string]$Version)
    return ('{0}|{1}' -f $TitleKey.Trim(), $Version.Trim())
}

function Test-SupersedenceSameVersionText {
    # The text compare of the specification: + and - become a dot, and no zero part is ignored.
    param([AllowNull()][string]$A, [AllowNull()][string]$B)
    $normalize = { param($v) ([string]$v).Trim().Replace('+', '.').Replace('-', '.') }
    return ((& $normalize $A) -eq (& $normalize $B))
}

function Test-SupersedenceMsiProductClause {
    # True for the registry clause on the Windows Installer product of an MSI: Uninstall\{ProductCode}, DisplayVersion.
    param([Parameter(Mandatory)]$Manifest, [Parameter(Mandatory)]$Clause)
    $productCode = [string](Get-SupersedenceProperty $Manifest 'ProductCode')
    return (([string](Get-SupersedenceProperty $Manifest 'InstallerType')) -eq 'MSI' -and
        ([string](Get-SupersedenceProperty $Clause 'Type')) -eq 'RegistryKeyValue' -and
        ([string](Get-SupersedenceProperty $Clause 'ValueName')) -eq 'DisplayVersion' -and
        -not [string]::IsNullOrWhiteSpace($productCode) -and
        ([string](Get-SupersedenceProperty $Clause 'RegistryKeyRelative')).IndexOf($productCode, [StringComparison]::OrdinalIgnoreCase) -ge 0)
}

function Get-ExactGuardVerdict {
    <#
    .SYNOPSIS
        The verdict of the Exact guard for one clause.
    .DESCRIPTION
        IsEquals hides nothing: a clause that says 3.7.7 does not find a product that reports 3.7.7.1234. So Exact
        applies to a clause only when a value that was read from the installed product equals the expected value:
        the ProductVersion of an MSI for the clause on the Windows Installer product, and for any other clause the
        value that a test install recorded for the title and the version. Result is ExactApplied, ExactBlocked or
        ExactAcceptedBlock.
    #>
    param(
        [Parameter(Mandatory)]$Manifest,
        [Parameter(Mandatory)]$Clause,
        [AllowNull()][string]$TitleKey,
        [AllowNull()][scriptblock]$MsiProductVersion,
        $Recorded,
        [string[]]$Accepted
    )
    $expected = [string](Get-SupersedenceProperty $Clause 'ExpectedValue')
    $version = [string](Get-SupersedenceProperty $Manifest 'SoftwareVersion')
    $key = $null
    if (-not [string]::IsNullOrWhiteSpace($TitleKey)) { $key = Get-SupersedenceRecordKey -TitleKey $TitleKey -Version $version }
    $installed = $null
    $source = ''
    if (Test-SupersedenceMsiProductClause -Manifest $Manifest -Clause $Clause) {
        if ($MsiProductVersion) { $installed = & $MsiProductVersion $Manifest }
        $source = 'the ProductVersion of the MSI'
    }
    else {
        if ($key) {
            foreach ($entry in @(Get-SupersedenceMapEntry -Map $Recorded)) { if ($entry.Key -eq $key) { $installed = [string]$entry.Value } }
        }
        $source = 'the value that a test install recorded'
    }
    if (-not [string]::IsNullOrWhiteSpace([string]$installed) -and (Test-SupersedenceSameVersionText -A $installed -B $expected)) {
        return [pscustomobject]@{ Result = 'ExactApplied'; Detail = $null }
    }
    $describe = Get-SupersedenceClauseDescription -Clause $Clause
    if ([string]::IsNullOrWhiteSpace([string]$installed)) {
        $reason = "No installed value exists for $describe (version $version). Run the test install of the title to record it."
    }
    else {
        $reason = "The installed value '$installed' ($source) differs from the expected value '$expected' of $describe."
    }
    $isAccepted = $false
    if ($key) { foreach ($a in @($Accepted)) { if ($a -eq $key) { $isAccepted = $true } } }
    return [pscustomobject]@{ Result = $(if ($isAccepted) { 'ExactAcceptedBlock' } else { 'ExactBlocked' }); Detail = $reason }
}


function Get-SupersedencePlan {
    <#
    .SYNOPSIS
        What a publish does with the version rule: the manifest that each target publishes,
        the lines for the log and the refusal when the row cannot be published.
    .DESCRIPTION
        A refused plan creates nothing. MsiProductVersion is a script block that takes the manifest and returns
        the ProductVersion of its staged MSI, or $null.
    #>
    param(
        [Parameter(Mandatory)]$Manifest,
        [Parameter(Mandatory)]$Settings,
        $CommandLine = $null,
        [bool]$PublishesToConfigMgr = $true,
        [bool]$PublishesToIntune = $false,
        [AllowNull()][scriptblock]$MsiProductVersion = $null,
        [AllowNull()][string]$FallbackApplicationId = $null
    )
    # A grid stage of the default profile runs without a snapshot, so its manifest has no application identifier; the run knows it.
    $applicationId = [string](Get-SupersedenceProperty $Manifest 'ApplicationId')
    if ([string]::IsNullOrWhiteSpace($applicationId)) { $applicationId = $FallbackApplicationId }
    $log = New-Object System.Collections.Generic.List[string]
    $refused = { param($text) [pscustomobject]@{ ConfigMgrManifest = $Manifest; IntuneManifest = $Manifest; Refusal = $text; Log = @($log); Mode = 'Off'; ConfigMgrRule = 'Minimum' } }

    try { $resolved = Resolve-Supersedence -Settings $Settings -ApplicationId $applicationId -CommandLine $CommandLine }
    catch { return (& $refused $_.Exception.Message) }

    $where = { param($source) switch ($source) { 'CommandLine' { 'command line' } 'TitleOverride' { 'title override' } default { 'site default' } } }
    if ($PublishesToConfigMgr) {
        $log.Add(('Version rule (ConfigMgr)    : {0} ({1})' -f $resolved.ConfigMgrRule.Value, (& $where $resolved.ConfigMgrRule.Source)))
        $log.Add(('Supersedence mode           : {0} ({1})' -f (Get-SupersedenceModeText -Mode $resolved.Mode.Value), (& $where $resolved.Mode.Source)))
        if ($resolved.Blocked) { return (& $refused $resolved.Blocked) }
    }
    if ($PublishesToIntune) {
        $log.Add(('Version rule (Intune)       : {0} ({1})' -f $resolved.IntuneRule.Value, (& $where $resolved.IntuneRule.Source)))
    }

    # A title with no identifier has no key: nothing is recorded for it and no block can be accepted.
    $titleKey = Get-SupersedenceOverrideKey -ApplicationId $applicationId
    $recorded = Get-SupersedenceProperty $Settings 'InstalledValues'
    $accepted = @(Get-SupersedenceProperty $Settings 'AcceptedExactBlocks' | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ })
    $guard = { param($clause) Get-ExactGuardVerdict -Manifest $Manifest -Clause $clause -TitleKey $titleKey -MsiProductVersion $MsiProductVersion -Recorded $recorded -Accepted $accepted }.GetNewClosure()
    $state = @{ AcceptedBlock = $false; Refusal = '' }

    $forTarget = {
        param($target, $rule)
        $applied = Set-ManifestVersionRule -Manifest $Manifest -Rule $rule -Guard $guard
        foreach ($outcome in $applied.Outcomes) {
            switch ($outcome.Result) {
                'ExactApplied' { $log.Add(('Version rule ({0})' -f $target).PadRight(28) + (': Exact written to {0}' -f $outcome.Clause)) }
                'ExactAcceptedBlock' {
                    $state.AcceptedBlock = $true
                    $log.Add(('Version rule ({0})' -f $target).PadRight(28) + (': Exact not applied to {0} (block accepted for this version). {1}' -f $outcome.Clause, $outcome.Detail))
                }
                default {
                    if ($state.Refusal.Length -gt 0) { $state.Refusal += ' ' }
                    $state.Refusal += ('The version rule Exact cannot be applied for {0}: {1}' -f $target, $outcome.Detail)
                }
            }
        }
        return $applied.Manifest
    }.GetNewClosure()

    $configMgrManifest = $Manifest
    $intuneManifest = $Manifest
    if ($PublishesToConfigMgr) { $configMgrManifest = & $forTarget 'ConfigMgr' $resolved.ConfigMgrRule.Value }
    if ($PublishesToIntune) { $intuneManifest = & $forTarget 'Intune' $resolved.IntuneRule.Value }
    if ($state.Refusal.Length -gt 0) {
        return (& $refused ($state.Refusal + ' Set the version rule of this title to Minimum, or accept the block for this version.'))
    }

    # Exact guard rule 5: a title whose Exact was not applied cannot be uninstalled by supersedence.
    if ($PublishesToConfigMgr -and $state.AcceptedBlock -and $resolved.Mode.Value -eq 'ReplaceAndUninstall') {
        return (& $refused 'The version rule Exact was not applied to this title (the block is accepted), so Replace and uninstall is blocked for it. Set the supersedence mode of the title to Replace or Off.')
    }

    return [pscustomobject]@{
        ConfigMgrManifest = $configMgrManifest
        IntuneManifest    = $intuneManifest
        Refusal           = $null
        Log               = @($log)
        Mode              = $resolved.Mode.Value
        ConfigMgrRule     = $resolved.ConfigMgrRule.Value
    }
}

# ---- recording an installed value and accepting a block ----

function Test-SupersedenceValidValue {
    # True for the text of an installed value: starts with a digit, letters, digits and . + _ - only, at most 64 characters.
    param([AllowNull()][string]$Text)
    return ($null -ne $Text -and $Text -cmatch '^[0-9][0-9A-Za-z.+_-]{0,63}\z')
}

function Test-SupersedenceValidVersionText {
    # True for the version of a title: 1 to 64 characters, no control character, no "|", no space at an end.
    param([AllowNull()][string]$Text)
    if ($null -eq $Text -or $Text.Length -lt 1 -or $Text.Length -gt 64 -or $Text -ne $Text.Trim()) { return $false }
    return ($Text -cnotmatch '[\p{Cc}|]')
}

function Get-SupersedenceStoredKey {
    param([string]$TitleKey, [string]$Version)
    if ([string]::IsNullOrWhiteSpace($TitleKey)) { throw 'The title has no identifier, so nothing can be recorded for it.' }
    if (-not (Test-SupersedenceValidVersionText -Text $Version)) { throw "The version '$Version' is empty, longer than 64 characters, or holds a control character, a space at an end, or '|'." }
    return (Get-SupersedenceRecordKey -TitleKey $TitleKey -Version $Version)
}

function Set-SupersedenceInstalledValue {
    <#
    .SYNOPSIS
        Stores the installed value of a title and a version in the settings; returns the key.
    #>
    param([Parameter(Mandatory)]$Settings, [Parameter(Mandatory)][string]$TitleKey, [Parameter(Mandatory)][string]$Version, [Parameter(Mandatory)][string]$InstalledValue)
    $key = Get-SupersedenceStoredKey -TitleKey $TitleKey -Version $Version
    if (-not (Test-SupersedenceValidValue -Text $InstalledValue)) {
        throw "The installed value '$InstalledValue' is not a version (it starts with a digit and holds letters, digits and . + _ - only)."
    }
    # Rebuild the map so that two keys never differ only in letter case.
    $values = [ordered]@{}
    foreach ($entry in @(Get-SupersedenceMapEntry -Map (Get-SupersedenceProperty $Settings 'InstalledValues'))) {
        $existing = @($values.Keys | Where-Object { $_ -ieq $entry.Key })
        foreach ($k in $existing) { $values.Remove($k) }
        $values[$entry.Key] = $entry.Value
    }
    foreach ($k in @($values.Keys | Where-Object { $_ -ieq $key })) { $values.Remove($k) }
    $values[$key] = $InstalledValue
    $stored = [pscustomobject]$values
    if ($Settings.PSObject.Properties['InstalledValues']) { $Settings.InstalledValues = $stored } else { Add-Member -InputObject $Settings -NotePropertyName InstalledValues -NotePropertyValue $stored }
    return $key
}

function Add-SupersedenceAcceptedBlock {
    # Accepts the block of the Exact guard for a title and a version; the clause is then written as Minimum. Returns the key.
    param([Parameter(Mandatory)]$Settings, [Parameter(Mandatory)][string]$TitleKey, [Parameter(Mandatory)][string]$Version)
    $key = Get-SupersedenceStoredKey -TitleKey $TitleKey -Version $Version
    $list = @(Get-SupersedenceProperty $Settings 'AcceptedExactBlocks' | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ })
    if (-not ($list | Where-Object { $_ -ieq $key })) { $list += $key }
    if ($Settings.PSObject.Properties['AcceptedExactBlocks']) { $Settings.AcceptedExactBlocks = $list } else { Add-Member -InputObject $Settings -NotePropertyName AcceptedExactBlocks -NotePropertyValue $list }
    return $key
}


# ---- the settings as the publish reads them ----

function Get-SupersedenceSettings {
    <#
    .SYNOPSIS
        The Supersedence section of the preferences file, with the shipped values for what is missing.
    .DESCRIPTION
        The preferences file sits beside the Packagers folder. A file that is missing or cannot be read gives
        the shipped settings (Minimum, Minimum, Off). A word that is not allowed stays as written, so the
        resolver refuses the row with the place of the word.
    #>
    [CmdletBinding()]
    param([string]$PreferencesPath = (Join-Path $PSScriptRoot '..\AppPackager.preferences.json'))
    $settings = New-SupersedenceSettings
    try {
        if (-not (Test-Path -LiteralPath $PreferencesPath)) { return $settings }
        $raw = Get-Content -LiteralPath $PreferencesPath -Raw -Encoding UTF8 -ErrorAction Stop
        if ([string]::IsNullOrWhiteSpace($raw)) { return $settings }
        $section = ($raw | ConvertFrom-Json -ErrorAction Stop).Supersedence
    }
    catch { return $settings }
    if ($null -eq $section) { return $settings }
    foreach ($name in 'ConfigMgrVersionRule', 'IntuneVersionRule', 'Mode') {
        $value = Get-SupersedenceProperty $section $name
        if (-not [string]::IsNullOrWhiteSpace([string]$value)) { $settings.$name = [string]$value }
    }
    $overrides = Get-SupersedenceProperty $section 'TitleOverrides'
    if ($overrides) { $settings.TitleOverrides = $overrides }
    $values = Get-SupersedenceProperty $section 'InstalledValues'
    if ($values) { $settings.InstalledValues = $values }
    $accepted = Get-SupersedenceProperty $section 'AcceptedExactBlocks'
    if ($null -ne $accepted) { $settings.AcceptedExactBlocks = @($accepted | ForEach-Object { [string]$_ }) }
    return $settings
}

function Get-SupersedenceCommandLine {
    # The version rule and the mode that the command line gave. They outrank the other levels. $null when none was given.
    [CmdletBinding()]
    param()
    $rule = [string]$env:APP_PACKAGER_VERSION_RULE
    $mode = [string]$env:APP_PACKAGER_SUPERSEDENCE
    if ([string]::IsNullOrWhiteSpace($rule) -and [string]::IsNullOrWhiteSpace($mode)) { return $null }
    return [pscustomobject]@{ VersionRule = $rule; Mode = $mode }
}

function Get-SupersedenceMsiProductVersion {
    # The ProductVersion of the staged MSI of a manifest; $null when the installer is not an MSI or cannot be read.
    param([Parameter(Mandatory)]$Manifest, [Parameter(Mandatory)][string]$ContentPath)
    if ([string](Get-SupersedenceProperty $Manifest 'InstallerType') -ne 'MSI') { return $null }
    try {
        $path = Join-Path $ContentPath ([string](Get-SupersedenceProperty $Manifest 'InstallerFile'))
        $map = Get-MsiPropertyMap -MsiPath $path
        $version = [string]$map['ProductVersion']
        if ([string]::IsNullOrWhiteSpace($version)) { return $null }
        return $version
    }
    catch { return $null }
}

# ---- the lookup of the old application and the pairing of deployment types ----
# A line application is [pscustomobject]@{ CiId; Title; SoftwareVersion; IsExpired; DeploymentTypes = @([pscustomobject]@{ CiId; Name }) }.

function ConvertTo-SupersedenceVersionText {
    # A version string that [version] can parse, or the input unchanged when it is not one. A build or pre-release
    # suffix after + or -, a spaced pre-release word (2.5 beta, 2.5 RC1) with what follows it, a trailing channel word,
    # the space before it, and a fifth number are dropped; a bare number reads as N.0.
    param([AllowNull()][string]$Value)
    $text = [regex]::Replace(([string]$Value).Trim(), '[+-].*$', '')
    Import-SupersedenceVersionRule
    $text = Remove-VersionPreReleaseWord -Version $text
    $text = [regex]::Replace($text, '[A-Za-z]+$', '', [System.Text.RegularExpressions.RegexOptions]::None, $script:RegexTimeout).TrimEnd()
    $text = [regex]::Replace($text, '^((\d+\.){3}\d+)\..*$', '$1')
    return [regex]::Replace($text, '^(\d+)$', '$1.0')
}

function ConvertTo-SupersedenceVersion {
    # The four numbers of a version text, or $null when it cannot be read. The numbers are decimal: a build
    # stamp such as 20250101000000 is above the Int32 that [version] holds.
    param([AllowNull()][string]$Value)
    $text = ConvertTo-SupersedenceVersionText -Value $Value
    if ($text -notmatch '^\d+(\.\d+){1,3}$') { return $null }
    $parts = @($text.Split('.') | ForEach-Object { [decimal]$_ })
    while ($parts.Count -lt 4) { $parts += [decimal]0 }
    return ,$parts
}

function Compare-SupersedenceVersion {
    # -1, 0 or 1 over all four parts of both sides. Either side unparsable compares as equal.
    param([AllowNull()][string]$A, [AllowNull()][string]$B)
    # A Python installer version (3.15.3150.0) reads as the release (3.15.3) against a version with three numbers of the same release.
    Import-SupersedenceVersionRule
    $rawA = $A; $rawB = $B
    $A = ConvertTo-PythonReleaseVersion -Value $rawA -Others @($rawB)
    $B = ConvertTo-PythonReleaseVersion -Value $rawB -Others @($rawA)
    $partsA = ConvertTo-SupersedenceVersion -Value $A
    $partsB = ConvertTo-SupersedenceVersion -Value $B
    if ($null -eq $partsA -or $null -eq $partsB) { return 0 }
    for ($i = 0; $i -lt 4; $i++) {
        if ($partsA[$i] -lt $partsB[$i]) { return -1 }
        if ($partsA[$i] -gt $partsB[$i]) { return 1 }
    }
    # The same numbers: a pre-release (1.2.3-beta, or alpha, beta, preview or rc after a space) is older than the release (1.2.3).
    Import-SupersedenceVersionRule
    $preA = Test-VersionIsPreRelease -Version $A
    $preB = Test-VersionIsPreRelease -Version $B
    if ($preA -and -not $preB) { return -1 }
    if ($preB -and -not $preA) { return 1 }
    return 0
}

function Select-SupersedenceOldApplication {
    <#
    .SYNOPSIS
        The highest version of the line below the packaged version, among the applications whose title is not the new title.
    .DESCRIPTION
        Only the highest older version is superseded, never a lower one. When that application is retired there is no older
        version to supersede, and the summary says so. A version that cannot be read cannot be ranked: it is skipped and named.
        A pre-release (1.2.3-beta) is older than its release (1.2.3). Returns Old (or $null), Notes and Summary.
    #>
    param([AllowEmptyCollection()][object[]]$Applications = @(), [Parameter(Mandatory)][string]$NewTitle, [Parameter(Mandatory)][string]$NewVersion, [AllowEmptyString()][string]$NewVendor = '')
    $notes = New-Object System.Collections.Generic.List[string]
    $candidates = @()
    foreach ($app in @($Applications)) {
        if ([string]::Equals([string]$app.Title, $NewTitle, [StringComparison]::OrdinalIgnoreCase)) { continue }
        if ($app.PSObject.Properties['VendorMatch'] -and -not [bool]$app.VendorMatch) {
            if ([string]::IsNullOrWhiteSpace($NewVendor)) { $notes.Add(("This application names no vendor, so '{0}' {1} cannot be matched as the older version." -f $app.Title, $app.SoftwareVersion)) }
            else { $notes.Add(("'{0}' {1} has the vendor '{2}', and this application has the vendor '{3}', so it is not the older version." -f $app.Title, $app.SoftwareVersion, $app.Manufacturer, $NewVendor)) }
            continue
        }
        if ($null -eq (ConvertTo-SupersedenceVersion -Value $app.SoftwareVersion)) {
            $notes.Add("The version '$($app.SoftwareVersion)' of '$($app.Title)' cannot be read, so it was skipped."); continue
        }
        if ((Compare-SupersedenceVersion -A $app.SoftwareVersion -B $NewVersion) -ge 0) {
            # A line that already holds a higher or an equal version under another title: the new application is not newer than it.
            $notes.Add("'$($app.Title)' $($app.SoftwareVersion) is not older than $NewVersion and is not superseded.")
            continue
        }
        $candidates += $app
    }
    $result = { param($old, $summaryNotes)
        $summary = if ($null -eq $old) { ('Supersedence: no older version of {0} found; nothing to supersede.' -f $NewTitle) + $(if ($summaryNotes.Count -gt 0) { ' ' + ($summaryNotes -join ' ') } else { '' }) } else { "Old application: $($old.Title) $($old.SoftwareVersion)" }
        [pscustomobject]@{ Old = $old; Notes = @($summaryNotes); Summary = $summary }
    }
    if ($null -eq (ConvertTo-SupersedenceVersion -Value $NewVersion)) { return (& $result $null ([string[]]@("The packaged version '$NewVersion' cannot be read."))) }
    if ($candidates.Count -eq 0) { return (& $result $null $notes) }
    Import-SupersedenceTitleRule
    $allVersions = @($candidates | ForEach-Object { [string]$_.SoftwareVersion }) + @($NewVersion)
    $ordered = @($candidates | Sort-Object -Descending -Property @{ Expression = { Get-VersionOrderKey -Version (ConvertTo-PythonReleaseVersion -Value ([string]$_.SoftwareVersion) -Others $allVersions) } })
    foreach ($other in ($ordered | Select-Object -Skip 1)) { $notes.Add("'$($other.Title)' $($other.SoftwareVersion) is also older and is not superseded by this publish.") }
    if ($ordered[0].IsExpired) {
        $notes.Add("'$($ordered[0].Title)' $($ordered[0].SoftwareVersion) is the highest older version and it is retired, so nothing is superseded.")
        return (& $result $null $notes)
    }
    return (& $result $ordered[0] $notes)
}

function Get-SupersedenceDeploymentTypePair {
    <#
    .SYNOPSIS
        Pairs the deployment types of the new application with those of the old one.
    .DESCRIPTION
        One and one pair directly. With more than one, the pair is made by the suffix of the name that staging writes
        ('<Title> - <Suffix>'). A type with no partner gets a warning and no relation. One architecture is never linked to another.
    #>
    param([Parameter(Mandatory)]$NewApplication, [Parameter(Mandatory)]$OldApplication)
    $pairs = @()
    $warnings = New-Object System.Collections.Generic.List[string]
    $news = @($NewApplication.DeploymentTypes)
    $olds = @($OldApplication.DeploymentTypes)
    if ($olds.Count -eq 0) {
        $warnings.Add("'$($OldApplication.Title)' has no deployment type, so nothing is superseded.")
        return [pscustomobject]@{ Pairs = @(); Warnings = @($warnings) }
    }
    if ($news.Count -eq 1 -and $olds.Count -eq 1) {
        return [pscustomobject]@{ Pairs = @([pscustomobject]@{ New = $news[0]; Old = $olds[0] }); Warnings = @() }
    }
    $suffix = { param($name, $title) if ($name.StartsWith($title + ' - ', [StringComparison]::OrdinalIgnoreCase)) { $name.Substring($title.Length + 3).Trim() } else { $name.Trim() } }
    $unmatched = New-Object System.Collections.ArrayList
    foreach ($o in $olds) { [void]$unmatched.Add($o) }
    foreach ($dt in $news) {
        $wanted = & $suffix ([string]$dt.Name) ([string]$NewApplication.Title)
        $partner = $null
        foreach ($o in $unmatched) { if ([string]::Equals((& $suffix ([string]$o.Name) ([string]$OldApplication.Title)), $wanted, [StringComparison]::OrdinalIgnoreCase)) { $partner = $o; break } }
        if ($null -eq $partner) { $warnings.Add("The deployment type '$($dt.Name)' has no partner in '$($OldApplication.Title)' and supersedes nothing."); continue }
        $unmatched.Remove($partner)
        $pairs += [pscustomobject]@{ New = $dt; Old = $partner }
    }
    foreach ($rest in $unmatched) { $warnings.Add("The deployment type '$($rest.Name)' of '$($OldApplication.Title)' has no partner and is not superseded.") }
    return [pscustomobject]@{ Pairs = @($pairs); Warnings = @($warnings) }
}

# ---- the lookup of the older application (title and vendor, as Check ConfigMgr reads the site) ----

function Get-SupersedenceTitleNotice {
    # The line for an application whose title has no version while supersedence is on for it.
    param([Parameter(Mandatory)][string]$Title)
    return ('{0}: supersedence is on, the version will be added to the title, so a new application is created' -f $Title)
}

function Get-SupersedenceBaseTitle {
    # The title of the application without the version of this release: what Check ConfigMgr searches for.
    param([Parameter(Mandatory)][string]$AppName, [Parameter(Mandatory)][string]$Version)
    try { return (Get-PackagedApplicationName -AppName $AppName -Version $Version -Mode NoVersion) }
    catch { return $AppName }
}

function Test-SupersedenceVersionInTitle {
    # True when the title of the application holds the version of this release.
    param([Parameter(Mandatory)][string]$Title, [Parameter(Mandatory)][string]$Version)
    return [regex]::IsMatch($Title, ('(?<![\w.])v?' + [regex]::Escape($Version) + '(?![\w.])'), 'IgnoreCase')
}

function Import-SupersedenceVersionRule {
    # The pre-release rule lives in the discovery module, as the order key does; a packager child process loads it here.
    if (Get-Command -Name Test-VersionIsPreRelease -ErrorAction SilentlyContinue) { return }
    Import-Module -Name (Join-Path $PSScriptRoot 'AppPackagerDiscovery.psm1') -Global -DisableNameChecking -ErrorAction Stop
}

function Import-SupersedenceTitleRule {
    # The title rule of Check ConfigMgr lives in the discovery module; a packager child process loads it here.
    if (Get-Command -Name Test-MecmApplicationTitle -ErrorAction SilentlyContinue) { return }
    Import-Module -Name (Join-Path $PSScriptRoot 'AppPackagerDiscovery.psm1') -Global -DisableNameChecking -ErrorAction Stop
}

function Get-SupersedenceVendorKey {
    # The vendor text for the compare: letter case, punctuation and a trailing legal suffix (Inc, LLC, Ltd, Corp, Corporation, GmbH, Co, AG, SA, BV) do not count.
    param([AllowNull()][string]$Vendor)
    $text = ([string]$Vendor).ToLowerInvariant() -replace '[^\p{L}\p{N}]+', ' '
    $text = ($text -replace '\s+', ' ').Trim()
    while ($text -match '^(.+?) (inc|incorporated|llc|ltd|limited|corp|corporation|gmbh|co|company|ag|sa|bv|plc)$') { $text = $Matches[1] }
    return $text
}

function Test-SupersedenceCandidateMatch {
    # The rule of the lookup: the title is a packaged title of the base title (the Check ConfigMgr rule) and the vendor is the
    # same vendor. A new application that names no vendor matches nothing, because the vendor cannot be compared.
    param([Parameter(Mandatory)][string]$BaseTitle, [AllowEmptyString()][string]$Vendor, [AllowEmptyString()][string]$Title, [AllowEmptyString()][string]$Manufacturer)
    if (-not (Test-MecmApplicationTitle -CMName $BaseTitle -Title $Title)) { return $false }
    if ([string]::IsNullOrWhiteSpace($Vendor)) { return $false }
    return ((Get-SupersedenceVendorKey -Vendor $Vendor) -eq (Get-SupersedenceVendorKey -Vendor $Manufacturer))
}

function Get-SupersedenceLineApplication {
    <#
    .SYNOPSIS
        The applications of the site that are other versions of this application: the same title without the version and the
        same vendor, with their deployment types. The new application is always listed. Needs the ConfigMgr site drive.
    #>
    param([Parameter(Mandatory)][string]$BaseTitle, [AllowEmptyString()][string]$Vendor = '', [AllowEmptyString()][string]$NewApplicationName = '')
    Import-SupersedenceTitleRule
    $found = @()
    foreach ($candidate in @(Get-CMApplication -Name (Get-MecmApplicationNamePattern -CMName $BaseTitle) -ErrorAction Stop)) {
        $title = [string]$candidate.LocalizedDisplayName
        $isNew = ($title -eq $NewApplicationName)
        $titleOk = ($isNew -or (Test-MecmApplicationTitle -CMName $BaseTitle -Title $title))
        if (-not $titleOk) { continue }
        $vendorOk = ($isNew -or (Test-SupersedenceCandidateMatch -BaseTitle $BaseTitle -Vendor $Vendor -Title $title -Manufacturer ([string]$candidate.Manufacturer)))
        $types = @()
        foreach ($dt in @($(if ($vendorOk) { Get-CMDeploymentType -ApplicationName $title -DisableWildcardHandling -ErrorAction Stop }))) {
            $types += [pscustomobject]@{ CiId = [string]$dt.CI_ID; Name = [string]$dt.LocalizedDisplayName }
        }
        $found += [pscustomobject]@{
            CiId = [string]$candidate.CI_ID; Title = $title; SoftwareVersion = [string]$candidate.SoftwareVersion
            IsExpired = [bool]$candidate.IsExpired; Manufacturer = [string]$candidate.Manufacturer; VendorMatch = $vendorOk; DeploymentTypes = $types
        }
    }
    return $found
}

function Find-SupersedenceOldApplication {
    <#
    .SYNOPSIS
        The older application that a publish would supersede: the highest version below the packaged one among the applications
        of the same title and vendor. Returns Old (or $null), Summary and Notes. Needs the ConfigMgr site drive.
    #>
    param([Parameter(Mandatory)][string]$BaseTitle, [AllowEmptyString()][string]$Vendor = '', [Parameter(Mandatory)][string]$NewApplicationName, [Parameter(Mandatory)][string]$NewVersion)
    $applications = @(Get-SupersedenceLineApplication -BaseTitle $BaseTitle -Vendor $Vendor -NewApplicationName $NewApplicationName)
    $chosen = Select-SupersedenceOldApplication -Applications $applications -NewTitle $NewApplicationName -NewVersion $NewVersion -NewVendor $Vendor
    return [pscustomobject]@{ Old = $chosen.Old; Summary = $chosen.Summary; Notes = @($chosen.Notes); Applications = $applications }
}

function Set-SupersedenceBulkValue {
    <#
    .SYNOPSIS
        The bulk action on the supersedence setting, on plain data. Scope All sets the default and removes the values of single
        applications; Selected writes the value on each selected application; None removes every value of a single application
        and sets the default to the shipped value (Off).
    .DESCRIPTION
        Overrides is the map of application id to its chosen mode ('' for none). Returns the new default, the new map and the
        number of applications whose own value changes.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('All', 'Selected', 'None')][string]$Scope,
        [Parameter(Mandatory)][string]$Value,
        [Parameter(Mandatory)][string]$Default,
        [Parameter(Mandatory)]$Overrides,
        [string[]]$Selected = @()
    )
    $new = [ordered]@{}
    foreach ($key in @($Overrides.Keys)) { $new[$key] = [string]$Overrides[$key] }
    $newDefault = $Default
    switch ($Scope) {
        'All' { $newDefault = $Value; foreach ($key in @($new.Keys)) { $new[$key] = '' } }
        'None' { $newDefault = 'Off'; foreach ($key in @($new.Keys)) { $new[$key] = '' } }
        'Selected' { foreach ($key in @($Selected)) { if ($new.Contains($key)) { $new[$key] = $Value } } }
    }
    $changed = 0
    foreach ($key in @($new.Keys)) { if ([string]$new[$key] -ne [string]$Overrides[$key]) { $changed++ } }
    return [pscustomobject]@{ Default = $newDefault; Overrides = $new; Changed = $changed }
}

function Get-SupersedenceAnswer {
    # The answer to the confirmation: 'Yes' (apply), 'Skip' (do not apply) or '' when nobody was asked. Unattended runs
    # (command line, One Click) are never asked, so the answer is Skip unless the caller gave Yes.
    $answer = [string]$env:APP_PACKAGER_SUPERSEDENCE_ANSWER
    if ($answer -ieq 'Yes') { return 'Yes' }
    return 'Skip'
}

# ---- the supersedence step ----

function Test-SupersedenceRelationExists {
    # True when the deployment type of the new application already supersedes the old deployment type.
    param([string]$ApplicationName, [string]$DeploymentTypeName, [string]$OldDeploymentTypeName)
    try {
        $dt = Get-CMDeploymentType -ApplicationName $ApplicationName -DeploymentTypeName $DeploymentTypeName -DisableWildcardHandling -ErrorAction Stop
        foreach ($relation in @(Get-CMDeploymentTypeSupersedence -InputObject $dt -ErrorAction Stop)) {
            if (($relation | Out-String -Width 4096).Contains($OldDeploymentTypeName)) { return $true }
        }
    }
    catch { $null = $_ }
    return $false
}

function Invoke-SupersedenceStep {
    <#
    .SYNOPSIS
        The supersedence step after a publish: the lookup of the older application (same title and vendor, the
        highest version below this one) and one relation for each pair of deployment types.
    .DESCRIPTION
        A failure never undoes the application: the result says NotApplied and why. Status is NotRun, NoOlderVersion,
        Applied or NotApplied. The relations are read first, and one that exists is not written again. Names and not
        identifiers go to the cmdlet: every save of an application makes a new revision with a new CI_ID. The
        uninstall option of an existing relation is not changed. Needs the ConfigMgr site drive.
    #>
    param(
        [Parameter(Mandatory)][string]$NewApplicationName,
        [Parameter(Mandatory)][string]$NewVersion,
        [AllowEmptyString()][string]$BaseTitle = '',
        [AllowEmptyString()][string]$Vendor = '',
        [Parameter(Mandatory)][string]$Mode
    )
    $result = { param($status, $message, $warnings = @()) [pscustomobject]@{ Status = $status; Message = $message; Warnings = @($warnings); Failure = $(if ($status -eq 'NotApplied') { $message } else { $null }) } }
    if ($Mode -eq 'Off' -or [string]::IsNullOrWhiteSpace($BaseTitle)) { return (& $result 'NotRun' '') }
    try {
        try { $applications = @(Get-SupersedenceLineApplication -BaseTitle $BaseTitle -Vendor $Vendor -NewApplicationName $NewApplicationName) }
        catch { return (& $result 'NotApplied' "the lookup of the older version failed: $($_.Exception.Message)") }
        $chosen = Select-SupersedenceOldApplication -Applications $applications -NewTitle $NewApplicationName -NewVersion $NewVersion -NewVendor $Vendor
        if ($null -eq $chosen.Old) { return (& $result 'NoOlderVersion' $chosen.Summary $chosen.Notes) }
        $current = $applications | Where-Object { [string]::Equals($_.Title, $NewApplicationName, [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
        if (-not $current) { return (& $result 'NotApplied' 'the new application was not found on the site after it was created.' $chosen.Notes) }
        $pairing = Get-SupersedenceDeploymentTypePair -NewApplication $current -OldApplication $chosen.Old
        $warnings = @($chosen.Notes) + @($pairing.Warnings)
        if (@($pairing.Pairs).Count -eq 0) { return (& $result 'NoOlderVersion' "No deployment types to pair with $($chosen.Old.Title)." $warnings) }

        $uninstall = ($Mode -eq 'ReplaceAndUninstall')
        $failures = @()
        foreach ($pair in $pairing.Pairs) {
            $label = '{0} supersedes {1}' -f $pair.New.Name, $pair.Old.Name
            if (Test-SupersedenceRelationExists -ApplicationName $current.Title -DeploymentTypeName $pair.New.Name -OldDeploymentTypeName $pair.Old.Name) {
                Write-Log "Supersedence already exists  : $label"
                continue
            }
            try {
                Set-CMApplicationSupersedence -Name $current.Title -CurrentDeploymentTypeName $pair.New.Name -SupersededApplicationName $chosen.Old.Title -OldDeploymentTypeName $pair.Old.Name -IsUninstall:$uninstall -DisableWildcardHandling -ErrorAction Stop | Out-Null
                Write-Log "Supersedence added           : $label"
            }
            catch {
                $writeError = $_.Exception.Message
                # A relation that is there after a failed write counts as done; no text of the provider decides this.
                if (Test-SupersedenceRelationExists -ApplicationName $current.Title -DeploymentTypeName $pair.New.Name -OldDeploymentTypeName $pair.Old.Name) {
                    Write-Log "Supersedence already exists  : $label"
                }
                else { $failures += ('{0}: {1}' -f $label, $writeError) }
            }
        }
        if ($failures.Count -gt 0) { return (& $result 'NotApplied' $failures[0] $warnings) }
        $text = "$($current.Title) supersedes $($chosen.Old.Title) $($chosen.Old.SoftwareVersion)"
        if ($uninstall) { $text += ' and uninstalls it' }
        return (& $result 'Applied' $text $warnings)
    }
    catch {
        # The application is complete; whatever goes wrong here is reported and never fails the run.
        return (& $result 'NotApplied' $_.Exception.Message)
    }
}

function Get-SupersedenceFallbackApplicationId {
    # A manifest that was staged without a run snapshot has no application identifier; the packager script that is running
    # gives it: catalog:<script name>. $null when no packager script is on the call stack.
    $frame = @(Get-PSCallStack | Where-Object { $_.ScriptName -and $_.ScriptName -match '[\\/]package-[^\\/]+\.ps1$' }) | Select-Object -First 1
    if (-not $frame) { return $null }
    return ('catalog:' + [System.IO.Path]::GetFileNameWithoutExtension([string]$frame.ScriptName))
}

function Resolve-ContentDistribution {
    <#
    .SYNOPSIS
        The content distribution settings of one application: the per-application value first, the site-wide value as fallback.

    .DESCRIPTION
        ContentDistribution is the site-wide section of the preferences. Overrides is DistributionOverrides.Apps, one entry for each
        packager name with DpGroup and TestCollection. An entry value that is empty or missing keeps the site-wide value. The
        switches (AutoDistribute, DeployToTestCollection and the collection options) stay site-wide. The result is a copy.
    #>
    param(
        [AllowNull()]$ContentDistribution,
        [AllowNull()]$Overrides = $null,
        [AllowNull()][string]$ApplicationId = ''
    )
    if ($null -eq $ContentDistribution) { return $null }
    $copy = [ordered]@{}
    foreach ($p in $ContentDistribution.PSObject.Properties) { $copy[$p.Name] = $p.Value }
    $copy['DpGroupSource'] = 'Site'
    $copy['TestCollectionSource'] = 'Site'
    $base = ([string]$ApplicationId -split ':', 2)[-1]
    if ($Overrides -and -not [string]::IsNullOrWhiteSpace($base)) {
        $entry = $null
        if ($Overrides -is [System.Collections.IDictionary]) { if ($Overrides.Contains($base)) { $entry = $Overrides[$base] } }
        elseif ($Overrides.PSObject.Properties[$base]) { $entry = $Overrides.PSObject.Properties[$base].Value }
        if ($entry) {
            $dp = ([string]$(if ($entry -is [System.Collections.IDictionary]) { $entry['DpGroup'] } else { $entry.DpGroup })).Trim()
            $tc = ([string]$(if ($entry -is [System.Collections.IDictionary]) { $entry['TestCollection'] } else { $entry.TestCollection })).Trim()
            if ($dp) { $copy['DPGroupName'] = $dp; $copy['DpGroupSource'] = 'Application' }
            if ($tc) { $copy['TestCollectionName'] = $tc; $copy['TestCollectionSource'] = 'Application' }
        }
    }
    return [pscustomobject]$copy
}

function Invoke-SupersedenceStepAndLog {
    # Runs the supersedence step and writes its result to the log. A failure is a warning, never an error.
    param([Parameter(Mandatory)][string]$ApplicationName, [Parameter(Mandatory)][string]$Version, [Parameter(Mandatory)]$Plan, [AllowEmptyString()][string]$Vendor = '')
    $baseTitle = Get-SupersedenceBaseTitle -AppName $ApplicationName -Version $Version
    $step = Invoke-SupersedenceStep -NewApplicationName $ApplicationName -NewVersion $Version -BaseTitle $baseTitle -Vendor $Vendor -Mode $Plan.Mode
    if ($step.Status -eq 'NotApplied') { Write-Log ('Published, supersedence not applied: {0}' -f $step.Message) -Level WARN }
    elseif ($step.Status -ne 'NotRun') { Write-Log ('Supersedence                 : {0}' -f $step.Message) }
    foreach ($warning in $step.Warnings) { Write-Log ('Supersedence warning         : {0}' -f $warning) -Level WARN }
    return $step
}

# ---- the chain check ----

function Test-SupersedenceMinimumOperator {
    param([string]$Operator)
    return ($Operator -in @('GreaterEquals', 'GreaterThanOrEquals', 'GreaterThanOrEqual'))
}

function Test-SupersedenceExactOperator {
    param([string]$Operator)
    return ($Operator -in @('Equals', 'IsEquals'))
}

function Get-SupersedenceXmlOperator {
    # The operators of the version expressions in one XML text; reads the XML text inside an argument when the elements hold none.
    param([AllowNull()][string]$Xml, [int]$Depth = 0)
    $operators = @()
    if ([string]::IsNullOrWhiteSpace($Xml) -or $Depth -gt 2) { return $operators }
    try { $document = New-Object System.Xml.XmlDocument; $document.LoadXml($Xml) }
    catch [System.Xml.XmlException] { return $operators }
    # The site stores the detection twice (checked on ConfigMgr 5.00.9146): as rule elements of the deployment type, and as XML text
    # inside an argument of the installer. The elements come first; the text is read as a document of its own only when the
    # elements hold no version clause, so one clause is never counted twice.
    foreach ($expression in $document.SelectNodes('//*[local-name()="Expression"]')) {
        $operatorNode = $expression.SelectSingleNode('*[local-name()="Operator"]')
        if ($null -eq $operatorNode -or [string]::IsNullOrWhiteSpace($operatorNode.InnerText)) { continue }
        $isVersion = $false
        foreach ($operand in $expression.SelectNodes('*[local-name()="Operands"]//*[local-name()="SettingReference" or local-name()="ConstantValue"]')) {
            if ($operand.GetAttribute('DataType') -ieq 'Version') { $isVersion = $true }
        }
        if ($isVersion) { $operators += $operatorNode.InnerText.Trim() }
    }
    if ($operators.Count -eq 0) {
        $seen = @{}
        foreach ($holder in $document.SelectNodes('//*[not(*)][contains(., "<EnhancedDetectionMethod")]')) {
            if ($seen.ContainsKey($holder.InnerText)) { continue }
            $seen[$holder.InnerText] = $true
            $operators += @(Get-SupersedenceXmlOperator -Xml $holder.InnerText -Depth ($Depth + 1))
        }
    }
    return $operators
}

function Get-DetectionVersionOperator {
    # The operators of the version clauses of one deployment type, read from its stored XML: every expression whose
    # operand is a setting reference or a constant of the data type Version. A document that cannot be read gives no clause.
    param([AllowNull()][string]$DeploymentTypeXml)
    return @(Get-SupersedenceXmlOperator -Xml $DeploymentTypeXml)
}

function Get-SupersedenceMinimumClause {
    # The version clauses of the new detection that still say "this version or newer" after the rule was written.
    param([Parameter(Mandatory)]$Manifest)
    $found = New-Object System.Collections.Generic.List[string]
    $walk = $null
    $walk = {
        param($d)
        if ($null -eq $d) { return }
        $type = [string](Get-SupersedenceProperty $d 'Type')
        if ($type -eq 'Compound') { foreach ($c in @(Get-SupersedenceProperty $d 'Clauses')) { & $walk $c }; return }
        $propertyType = [string](Get-SupersedenceProperty $d 'PropertyType')
        if ($type -eq 'File') { $isVersion = ([string]::IsNullOrWhiteSpace($propertyType) -or $propertyType -eq 'Version') }
        else { $isVersion = ($type -eq 'RegistryKeyValue' -and ($propertyType -eq 'Version' -or ([string](Get-SupersedenceProperty $d 'ValueName')).IndexOf('Version', [StringComparison]::OrdinalIgnoreCase) -ge 0)) }
        if (-not $isVersion) { return }
        $op = [string](Get-SupersedenceProperty $d 'Operator')
        if ([string]::IsNullOrWhiteSpace($op)) { $op = $(if ($type -eq 'File') { 'GreaterEquals' } else { 'IsEquals' }) }
        if ($op -eq 'GreaterEquals') { $found.Add((Get-SupersedenceClauseDescription -Clause $d)) }
    }
    & $walk (Get-SupersedenceProperty $Manifest 'Detection')
    foreach ($type in @(Get-SupersedenceProperty $Manifest 'DeploymentTypes')) {
        $own = Get-SupersedenceProperty $type 'Detection'
        if ($own) { & $walk $own }
    }
    return @($found)
}

function Get-SupersedenceChainWarning {
    <#
    .SYNOPSIS
        The chain warnings: the detection of the old application against the new one. They warn and never block.
    .DESCRIPTION
        OldDetection is [pscustomobject]@{ Title; Clauses = @([pscustomobject]@{ DeploymentType; Operator }) }.
    #>
    param(
        [Parameter(Mandatory)][string]$NewTitle,
        [Parameter(Mandatory)][ValidateSet('Minimum', 'Exact')][string]$NewRule,
        [Parameter(Mandatory)][string]$Mode,
        [Parameter(Mandatory)]$NewManifest,
        [Parameter(Mandatory)]$OldDetection
    )
    $warnings = @()
    $oldMinimum = @($OldDetection.Clauses | Where-Object { Test-SupersedenceMinimumOperator -Operator $_.Operator })
    $oldExact = @($OldDetection.Clauses | Where-Object { Test-SupersedenceExactOperator -Operator $_.Operator })
    if ($Mode -eq 'ReplaceAndUninstall' -and $NewRule -eq 'Exact') {
        foreach ($clause in $oldMinimum) {
            $warnings += "'$($OldDetection.Title)' ($($clause.DeploymentType)) has a version clause with GreaterEquals, so its uninstall will still be reported as failed after the uninstall. Rewrite its clause to Exact first."
        }
    }
    if ($NewRule -eq 'Minimum' -and $oldExact.Count -gt 0) {
        $warnings += "'$($OldDetection.Title)' has an Exact version clause and '$NewTitle' is published with Minimum, so the chain is inconsistent."
    }
    if ($NewRule -eq 'Exact' -and $oldMinimum.Count -gt 0 -and $Mode -ne 'ReplaceAndUninstall') {
        $warnings += "'$($OldDetection.Title)' has a GreaterEquals version clause and '$NewTitle' is published with Exact, so the chain is inconsistent."
    }
    if ($Mode -eq 'ReplaceAndUninstall') {
        foreach ($clause in @(Get-SupersedenceMinimumClause -Manifest $NewManifest)) {
            $warnings += "'$NewTitle' keeps a GreaterEquals version clause ($clause), so the next uninstall through supersedence will be reported as failed."
        }
    }
    return $warnings
}

function Get-SupersedenceDeploymentTypeXml {
    # The stored XML of each deployment type of an application, from the XML of the application itself (it holds the
    # application and every deployment type; Get-CMDeploymentType returns the XML of the first type for every type).
    # Returns objects with Name and Xml. Needs the ConfigMgr site drive.
    param([Parameter(Mandatory)][string]$ApplicationName)
    $app = Get-CMApplication -Name $ApplicationName -DisableWildcardHandling -ErrorAction Stop
    $document = New-Object System.Xml.XmlDocument
    $document.LoadXml([string]$app.SDMPackageXML)
    $items = @()
    foreach ($node in $document.SelectNodes('/*/*[local-name()="DeploymentType"]')) {
        $title = $node.SelectSingleNode('*[local-name()="Title"]')
        $items += [pscustomobject]@{ Name = $(if ($title) { [string]$title.InnerText } else { '' }); Xml = $node.OuterXml }
    }
    return $items
}

function Invoke-SupersedenceChainCheck {
    # The chain check before a publish: the detection of the old application is read from the site and compared with the
    # new one. It returns warnings and never blocks; a failure to read is itself a warning.
    param(
        [Parameter(Mandatory)][string]$NewTitle, [Parameter(Mandatory)][string]$NewVersion, [Parameter(Mandatory)][string]$BaseTitle, [AllowEmptyString()][string]$Vendor = '',
        [Parameter(Mandatory)][string]$NewRule, [Parameter(Mandatory)][string]$Mode, [Parameter(Mandatory)]$NewManifest
    )
    try {
        $chosen = Select-SupersedenceOldApplication -Applications @(Get-SupersedenceLineApplication -BaseTitle $BaseTitle -Vendor $Vendor -NewApplicationName $NewTitle) -NewTitle $NewTitle -NewVersion $NewVersion
        if ($null -eq $chosen.Old) { return @() }
        $clauses = @()
        foreach ($item in @(Get-SupersedenceDeploymentTypeXml -ApplicationName $chosen.Old.Title)) {
            foreach ($op in @(Get-DetectionVersionOperator -DeploymentTypeXml $item.Xml)) { $clauses += [pscustomobject]@{ DeploymentType = $item.Name; Operator = $op } }
        }
        return @(Get-SupersedenceChainWarning -NewTitle $NewTitle -NewRule $NewRule -Mode $Mode -NewManifest $NewManifest -OldDetection ([pscustomobject]@{ Title = $chosen.Old.Title; Clauses = $clauses }))
    }
    catch { return @("The chain check failed: $($_.Exception.Message)") }
}

# ---------------------------------------------------------------------------
# ConfigMgr application creation from manifest
# ---------------------------------------------------------------------------

function New-SingleDetectionClause {
    <#
    .SYNOPSIS
        Builds a single CM detection clause object from a manifest detection block.
    .DESCRIPTION
        Internal helper for New-MECMApplicationFromManifest. Supports
        RegistryKeyValue, RegistryKey, and File detection types.
        Must be called while the current location is a filesystem drive
        (not the CM PSDrive).
    #>
    param([Parameter(Mandatory)][pscustomobject]$Det)

    $type = if ($Det.Type) { $Det.Type } else { 'RegistryKeyValue' }
    # Hive defaults to HKLM; a per-user manifest names CurrentUser, which
    # only evaluates for an InstallForUser deployment type.
    $hive = if ($Det.PSObject.Properties['Hive'] -and [string]$Det.Hive -match '^(CurrentUser|HKCU)$') { 'CurrentUser' } else { 'LocalMachine' }

    switch ($type) {
        'RegistryKeyValue' {
            $operator = if ($Det.Operator) { $Det.Operator } else { 'IsEquals' }
            $expected = if ($Det.ExpectedValue) { $Det.ExpectedValue } else { $Det.DisplayVersion }
            $valName  = if ($Det.ValueName) { $Det.ValueName } else { 'DisplayVersion' }
            $propType = if ($Det.PropertyType) { $Det.PropertyType } else { 'String' }

            $p = @{
                Hive               = $hive
                KeyName            = $Det.RegistryKeyRelative
                ValueName          = $valName
                PropertyType       = $propType
                Value              = $true
                ExpressionOperator = $operator
                ExpectedValue      = $expected
            }
            if ($null -ne $Det.Is64Bit) { $p['Is64Bit'] = [bool]$Det.Is64Bit }

            return (New-CMDetectionClauseRegistryKeyValue @p)
        }
        'RegistryKey' {
            $p = @{
                Hive      = $hive
                KeyName   = $Det.RegistryKeyRelative
                Existence = $true
            }
            if ($null -ne $Det.Is64Bit) { $p['Is64Bit'] = [bool]$Det.Is64Bit }

            return (New-CMDetectionClauseRegistryKey @p)
        }
        'File' {
            if ($Det.PropertyType -eq 'Existence') {
                $p = @{
                    Path      = $Det.FilePath
                    FileName  = $Det.FileName
                    Existence = $true
                }
            }
            else {
                $op = if ($Det.Operator) { $Det.Operator } else { 'GreaterEquals' }
                $p = @{
                    Path               = $Det.FilePath
                    FileName           = $Det.FileName
                    PropertyType       = $Det.PropertyType
                    Value              = $true
                    ExpressionOperator = $op
                    ExpectedValue      = $Det.ExpectedValue
                }
            }
            if ($null -ne $Det.Is64Bit) { $p['Is64Bit'] = [bool]$Det.Is64Bit }

            return (New-CMDetectionClauseFile @p)
        }
        default { throw "Unsupported detection clause type: $type" }
    }
}

function Test-PsadtLayout {
    <#
    .SYNOPSIS
        Detects the PSADT toolkit generation in a folder and returns the ConfigMgr
        deployment type command lines for it.

    .DESCRIPTION
        v4 layouts carry Invoke-AppDeployToolkit.ps1 at the root (usually with
        Invoke-AppDeployToolkit.exe beside it); v3 layouts carry
        Deploy-Application.exe / Deploy-Application.ps1. The native .exe
        launcher is preferred when present because it hides the PowerShell
        window; otherwise the command line falls back to powershell.exe -File.

        DeployMode is deliberately omitted from the generated command lines by
        default: PSADT runs Interactive when a user session exists and degrades
        to NonInteractive otherwise, which is the close-app/defer behavior that
        justifies wrapping with PSADT at all. Pass -DeployMode to force one.

    .OUTPUTS
        [pscustomobject] Generation ('v3'|'v4'), EntryPoint (file name),
        InstallCommandLine, UninstallCommandLine.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [ValidateSet('', 'Interactive', 'Silent', 'NonInteractive')]
        [string]$DeployMode = ''
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "PSADT toolkit folder not found: $Path"
    }

    $modeSuffix = if ([string]::IsNullOrWhiteSpace($DeployMode)) { '' } else { " -DeployMode $DeployMode" }
    $policy = Resolve-CommonSigningPolicy
    $signed = (Get-PolicyFlag -Policy $policy -Name 'SignDeployment') -or (Get-PolicyFlag -Policy $policy -Name 'RequireDeployment')

    $v4Exe = Join-Path $Path 'Invoke-AppDeployToolkit.exe'
    $v4Ps1 = Join-Path $Path 'Invoke-AppDeployToolkit.ps1'
    $v3Exe = Join-Path $Path 'Deploy-Application.exe'
    $v3Ps1 = Join-Path $Path 'Deploy-Application.ps1'

    # The toolkit's native launchers start PowerShell with their own
    # execution-policy override, which a signed deployment must not carry, so
    # signed mode always enters through the script.
    if (Test-Path -LiteralPath $v4Ps1) {
        if ((Test-Path -LiteralPath $v4Exe) -and -not $signed) {
            $entry = 'Invoke-AppDeployToolkit.exe'
            $prefix = $entry
        }
        else {
            $entry = 'Invoke-AppDeployToolkit.ps1'
            $prefix = Get-DeploymentLauncherCommandLine -ScriptToken $entry -Signed:$signed -ExecutableName 'powershell.exe'
        }
        return [pscustomobject]@{
            Generation           = 'v4'
            EntryPoint           = $entry
            InstallCommandLine   = "$prefix -DeploymentType Install$modeSuffix"
            UninstallCommandLine = "$prefix -DeploymentType Uninstall$modeSuffix"
        }
    }

    if ((Test-Path -LiteralPath $v3Exe) -or (Test-Path -LiteralPath $v3Ps1)) {
        if ((Test-Path -LiteralPath $v3Exe) -and -not $signed) {
            $entry = 'Deploy-Application.exe'
            $prefix = $entry
        }
        elseif (Test-Path -LiteralPath $v3Ps1) {
            $entry = 'Deploy-Application.ps1'
            $prefix = Get-DeploymentLauncherCommandLine -ScriptToken $entry -Signed:$signed -ExecutableName 'powershell.exe'
        }
        else {
            throw "Signed deployment mode needs Deploy-Application.ps1 in '$Path'; the toolkit's .exe launcher applies its own execution-policy override and cannot be the signed entry point."
        }
        return [pscustomobject]@{
            Generation           = 'v3'
            EntryPoint           = $entry
            InstallCommandLine   = "$prefix -DeploymentType `"Install`"$modeSuffix"
            UninstallCommandLine = "$prefix -DeploymentType `"Uninstall`"$modeSuffix"
        }
    }

    throw "No PSADT entry point found in '$Path' (expected Invoke-AppDeployToolkit.ps1 [v4] or Deploy-Application.exe/.ps1 [v3])."
}

function Get-NextPatchVersion {
    <#
    .SYNOPSIS
        Returns the version string with its last dotted numeric component
        incremented by one ('8.0.20' -> '8.0.21').
    .DESCRIPTION
        Used by packagers whose detection accepts the packaged version OR its
        immediate successor, so last month's still-active deployment stops
        reinstalling over an in-place upgrade. Returns $null when the last
        component is not purely numeric (for example preview/rc suffixes), so callers
        can fall back to single-version detection.
    #>
    param([Parameter(Mandatory)][string]$Version)

    # Every dotted component must be purely numeric; '10.0.0-rc.1' splits to a
    # numeric final segment and must not be treated as an incrementable patch.
    $parts = $Version -split '\.'
    $n = 0
    foreach ($p in $parts) {
        if (-not [int]::TryParse($p, [ref]$n)) { return $null }
    }
    $parts[$parts.Count - 1] = [string]([int]$parts[$parts.Count - 1] + 1)
    return ($parts -join '.')
}

function New-ArpEntryDetectionScript {
    <#
    .SYNOPSIS
        Returns a PowerShell detection script that finds a product by its own
        Add/Remove Programs entry and compares its DisplayVersion.
    .DESCRIPTION
        Entry has the shape of a WsusDetection block of type ArpEntry: View
        (32, 64 or Both), DisplayName, or DisplayNamePrefix with an optional
        DisplayNameSuffix, an optional Publisher, WindowsInstaller (true
        keeps to entries that Windows Installer wrote), and Version. The script
        opens each registry view explicitly, so a 32-bit and a 64-bit host
        read the same keys. It writes 'Installed' when an entry matches with a
        DisplayVersion at or above Version, writes nothing otherwise, and
        exits 0. A subkey that cannot be read is skipped; an Uninstall key
        that cannot be listed stops the script with an error, which ConfigMgr
        and Intune report as a failed detection, not as a missing product.
        Versions compare as four numbers, a missing part as zero; a
        DisplayVersion that is not up to four numbers never matches. Names
        and the publisher compare without case.
    #>
    param([Parameter(Mandatory)]$Entry)

    $read = {
        param([string]$Name)
        if ($Entry -is [System.Collections.IDictionary]) {
            if ($Entry.Contains($Name)) { return [string]$Entry[$Name] }
            return ''
        }
        $property = $Entry.PSObject.Properties[$Name]
        if ($property) { return [string]$property.Value }
        return ''
    }
    $quote = { param([string]$Text) "'" + [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($Text) + "'" }

    $type = & $read 'Type'
    if ($type -and $type -ne 'ArpEntry') { throw ("The entry type '{0}' is not ArpEntry." -f $type) }
    $exactName = & $read 'DisplayName'
    $prefix = & $read 'DisplayNamePrefix'
    $suffix = & $read 'DisplayNameSuffix'
    $publisher = & $read 'Publisher'
    $windowsInstaller = ((& $read 'WindowsInstaller') -match '^(true|1)$')
    if (-not $exactName -and -not $prefix) { throw 'The entry names no DisplayName or DisplayNamePrefix, so the script cannot find the Add/Remove Programs entry.' }
    $version = (& $read 'Version').Trim()
    $parts = @($version.Split('.'))
    $number = 0
    if ($version -notmatch '^\d+(\.\d+){0,3}$' -or @($parts | Where-Object { -not [int]::TryParse($_, [ref]$number) }).Count -gt 0) {
        throw ("The entry compares DisplayVersion with '{0}', which is not a version of up to four numbers." -f $version)
    }
    while ($parts.Count -lt 4) { $parts += '0' }
    $viewText = & $read 'View'
    $views = switch -Regex ($viewText) {
        '^32$' { @('Registry32') }
        '^64$' { @('Registry64') }
        '^Both$' { @('Registry32', 'Registry64') }
        default { throw ("The entry view '{0}' is not 32, 64 or Both." -f $viewText) }
    }

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add(('$minimum = [version]''{0}''' -f ($parts -join '.')))
    $lines.Add(('foreach ($view in @({0})) {{' -f (($views | ForEach-Object { '[Microsoft.Win32.RegistryView]::' + $_ }) -join ', ')))
    $lines.Add('    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $view)')
    $lines.Add('    $uninstall = $base.OpenSubKey(''SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'')')
    $lines.Add('    if (-not $uninstall) { continue }')
    $lines.Add('    foreach ($name in $uninstall.GetSubKeyNames()) {')
    $lines.Add('        $key = $null')
    $lines.Add('        try {')
    $lines.Add('            $key = $uninstall.OpenSubKey($name)')
    $lines.Add('            if (-not $key) { continue }')
    $lines.Add('            $displayName = [string]$key.GetValue(''DisplayName'')')
    $lines.Add('            $publisher = [string]$key.GetValue(''Publisher'')')
    $lines.Add('            $displayVersion = [string]$key.GetValue(''DisplayVersion'')')
    $lines.Add('            $windowsInstaller = $key.GetValue(''WindowsInstaller'')')
    $lines.Add('        }')
    $lines.Add('        catch { continue }')
    $lines.Add('        finally { if ($key) { $key.Close() } }')
    if ($exactName) {
        $lines.Add(('        if (-not [string]::Equals($displayName, {0}, [StringComparison]::OrdinalIgnoreCase)) {{ continue }}' -f (& $quote $exactName)))
    }
    else {
        $lines.Add(('        if (-not $displayName.StartsWith({0}, [StringComparison]::OrdinalIgnoreCase)) {{ continue }}' -f (& $quote $prefix)))
        if ($suffix) { $lines.Add(('        if (-not $displayName.EndsWith({0}, [StringComparison]::OrdinalIgnoreCase)) {{ continue }}' -f (& $quote $suffix))) }
    }
    if ($publisher) { $lines.Add(('        if (-not [string]::Equals($publisher, {0}, [StringComparison]::OrdinalIgnoreCase)) {{ continue }}' -f (& $quote $publisher))) }
    if ($windowsInstaller) { $lines.Add('        if ([string]$windowsInstaller -ne ''1'') { continue }') }
    $lines.Add('        $parts = @($displayVersion.Trim().Split(''.''))')
    $lines.Add('        if ($parts.Count -gt 4) { continue }')
    $lines.Add('        $numbers = @(foreach ($part in $parts) { $n = 0; if ([int]::TryParse($part, [ref]$n) -and $n -ge 0) { $n } })')
    $lines.Add('        if ($numbers.Count -ne $parts.Count) { continue }')
    $lines.Add('        while ($numbers.Count -lt 4) { $numbers += 0 }')
    $lines.Add('        if ((New-Object System.Version $numbers[0], $numbers[1], $numbers[2], $numbers[3]) -ge $minimum) { Write-Output ''Installed''; exit 0 }')
    $lines.Add('    }')
    $lines.Add('    $uninstall.Close()')
    $lines.Add('}')
    $lines.Add('exit 0')
    return ($lines -join "`r`n")
}

function Test-MECMApplicationHasDeploymentType {
    param(
        [Parameter(Mandatory)][string]$ApplicationName,
        [Parameter(Mandatory)][string]$DeploymentTypeName
    )

    if (-not (Get-Command -Name Get-CMDeploymentType -ErrorAction SilentlyContinue)) {
        throw "Get-CMDeploymentType is not available; cannot validate existing application '$ApplicationName'."
    }

    try {
        $deploymentTypes = @(Get-CMDeploymentType -ApplicationName $ApplicationName -DeploymentTypeName $DeploymentTypeName -ErrorAction SilentlyContinue)
    }
    catch {
        $deploymentTypes = @()
    }

    if ($deploymentTypes.Count -eq 0) {
        try {
            $deploymentTypes = @(Get-CMDeploymentType -ApplicationName $ApplicationName -ErrorAction SilentlyContinue |
                Where-Object {
                    $_.LocalizedDisplayName -eq $DeploymentTypeName -or
                    $_.DeploymentTypeName -eq $DeploymentTypeName -or
                    $_.Name -eq $DeploymentTypeName
                })
        }
        catch {
            $deploymentTypes = @()
        }
    }

    return ($deploymentTypes.Count -gt 0)
}


function Get-ConditionTemplatesPath {
    return (Join-Path $PSScriptRoot 'condition-templates.json')
}

function Get-DefaultConditionTemplates {
    <#
    .SYNOPSIS
        Returns the built-in condition template document.

    .DESCRIPTION
        Each template maps a stable Id (referenced by requirement specs) to
        a CM global condition. Kind selects the creation cmdlet (BuiltIn is
        never created, only resolved); RuleType selects the requirement
        rule cmdlet the spec value binds through.
    #>
    return [pscustomobject]@{
        SchemaVersion = 1
        Conditions    = @(
            [pscustomobject]@{
                Id                  = 'cpu-arch'
                GlobalConditionName = 'APKG - CPU Architecture'
                Kind                = 'Wql'
                RuleType            = 'CommonValue'
                DataType            = 'Integer'
                Namespace           = 'root\cimv2'
                Class               = 'Win32_Processor'
                Property            = 'Architecture'
                # Win32_OperatingSystem.OSArchitecture returns a localized
                # string; the numeric processor architecture compares the
                # same on every OS language.
                Values              = [pscustomobject]@{ x64 = '9'; ARM64 = '12' }
                Description         = 'Win32_Processor.Architecture (9 = x64, 12 = ARM64).'
            }
            [pscustomobject]@{
                Id                  = 'os-language'
                GlobalConditionName = 'Operating System Language'
                Kind                = 'BuiltIn'
                RuleType            = 'OperatingSystemLanguage'
                # The site ships two conditions under this name; PlatformType
                # 1 is Windows, 2 is Mobile.
                PlatformType        = 1
            }
            [pscustomobject]@{
                Id                  = 'disk-space'
                GlobalConditionName = 'Disk space'
                Kind                = 'BuiltIn'
                RuleType            = 'FreeDiskSpace'
                Operator            = 'GreaterEquals'
                # The free space of the system drive, in MB.
                IntuneScript        = '(Get-CimInstance -ClassName Win32_LogicalDisk -Filter ("DeviceID=''" + $env:SystemDrive + "''")).FreeSpace / 1MB -ge {0}'
                Description         = 'The free disk space of the system drive in MB is at least the value.'
            }
            [pscustomobject]@{
                Id                  = 'memory'
                GlobalConditionName = 'Total physical memory'
                Kind                = 'BuiltIn'
                RuleType            = 'CommonValue'
                Operator            = 'GreaterEquals'
                # The built-in condition compares in MB.
                IntuneScript        = '(Get-CimInstance -ClassName Win32_ComputerSystem).TotalPhysicalMemory / 1MB -ge {0}'
                Description         = 'The total physical memory in MB is at least the value.'
            }
            [pscustomobject]@{
                Id                  = 'os-build'
                GlobalConditionName = 'APKG - OS Build Number'
                Kind                = 'Wql'
                RuleType            = 'CommonValue'
                DataType            = 'Integer'
                Operator            = 'GreaterEquals'
                Namespace           = 'root\cimv2'
                Class               = 'Win32_OperatingSystem'
                Property            = 'BuildNumber'
                Description         = 'Win32_OperatingSystem.BuildNumber is at least the value.'
            }
            [pscustomobject]@{
                Id                  = 'vpn-connected'
                GlobalConditionName = 'APKG - VPN Connected'
                Kind                = 'Script'
                RuleType            = 'Boolean'
                DataType            = 'Boolean'
                AdapterPatterns     = @('Cisco AnyConnect', 'Fortinet', 'Juniper', 'PANGP', 'Zscaler')
                AliasPattern        = 'vpn'
                Description         = 'True when an IP-enabled network adapter description matches a configured VPN client pattern or an interface alias contains the alias pattern.'
            }
        )
    }
}

function Get-ConditionTemplates {
    <#
    .SYNOPSIS
        Returns the condition template document (file override or built-in defaults).

    .DESCRIPTION
        condition-templates.json beside the module overrides the built-in
        defaults when present and parseable; the Deployment Conditions
        options panel writes it. A missing or malformed file falls back to
        defaults so the Package phase never depends on the file existing.
    #>
    $path = Get-ConditionTemplatesPath
    if (Test-Path -LiteralPath $path) {
        try {
            $doc = Get-Content -LiteralPath $path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
            if ($doc -and $doc.Conditions) {
                # A file from an earlier version lacks the newer templates; they come from the defaults.
                $have = @($doc.Conditions | ForEach-Object { [string]$_.Id })
                $missing = @((Get-DefaultConditionTemplates).Conditions | Where-Object { $have -notcontains [string]$_.Id })
                if ($missing.Count -gt 0) { $doc.Conditions = @(@($doc.Conditions) + $missing) }
                return $doc
            }
            Write-Log ("Condition templates file has no Conditions; using built-in defaults: {0}" -f $path) -Level WARN
        }
        catch {
            Write-Log ("Condition templates file unreadable; using built-in defaults: {0}" -f $_.Exception.Message) -Level WARN
        }
    }
    return Get-DefaultConditionTemplates
}

function Save-ConditionTemplates {
    param([Parameter(Mandatory)][pscustomobject]$Templates)
    $path = Get-ConditionTemplatesPath
    $Templates | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $path -Encoding UTF8
    return $path
}

function New-VpnConditionScriptText {
    <#
    .SYNOPSIS
        Builds the client-side detection script for the VPN-connected global condition.

    .DESCRIPTION
        The generated script runs on clients inside the CM agent's
        requirement evaluation, so it must emit exactly one boolean and
        nothing else on the output stream.
    #>
    param(
        [string[]]$AdapterPatterns = @(),
        [string]$AliasPattern = ''
    )

    $quoted = @($AdapterPatterns | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object {
        "'" + (ConvertTo-SingleQuotedContent ([string]$_)) + "'"
    })

    $lines = @(
        ('$patterns = @({0})' -f ($quoted -join ', '))
        '$found = $false'
        'foreach ($adapter in @(Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter "IPEnabled=''True''" -ErrorAction SilentlyContinue)) {'
        '    foreach ($p in $patterns) {'
        '        if ($adapter.Description -like (''*'' + $p + ''*'')) { $found = $true }'
        '    }'
        '}'
    )
    if (-not [string]::IsNullOrWhiteSpace($AliasPattern)) {
        $aliasLike = '*' + (ConvertTo-SingleQuotedContent ([string]$AliasPattern)) + '*'
        $lines += @(
            'if (-not $found) {'
            ('    foreach ($ip in @(Get-CimInstance -ClassName MSFT_NetIPAddress -Namespace ''root/StandardCimv2'' -ErrorAction SilentlyContinue)) {')
            ('        if ($ip.InterfaceAlias -like ''{0}'') {{ $found = $true }}' -f $aliasLike)
            '    }'
            '}'
        )
    }
    $lines += '$found'
    return ($lines -join "`r`n")
}

function ConvertFrom-CMEncodedScriptBody {
    <#
    .SYNOPSIS
        Returns the real bytes of a script body stored by the SMS provider.

    .DESCRIPTION
        A signed script is stored as a plain-text preview followed by an
        encoded block whose base64 payload is the imported file byte for byte;
        an unsigned script is stored as plain text with no such block. The
        signature only verifies against those exact bytes, so a read-back
        comparison decodes the block instead of comparing the preview text.

    .OUTPUTS
        [pscustomobject] Bytes, Text, Encoded.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Body)

    $match = [regex]::Match($Body, '#\s*ENCODEDSCRIPT\s*#.*?script block\s*#(?<payload>[A-Za-z0-9+/=\s]+?)#\s*ENCODEDSCRIPT\s*#', ([System.Text.RegularExpressions.RegexOptions]'Singleline, IgnoreCase'), $script:RegexTimeout)
    if ($match.Success) {
        $payload = ($match.Groups['payload'].Value -replace '\s', '')
        try {
            $bytes = [Convert]::FromBase64String($payload)
            return [pscustomobject]@{
                Bytes   = $bytes
                Text    = [System.Text.Encoding]::UTF8.GetString($bytes)
                Encoded = $true
            }
        }
        catch {
            Write-Log ("A stored script carried an encoded block that is not valid base64: {0}" -f $_.Exception.Message) -Level WARN
        }
    }
    return [pscustomobject]@{
        Bytes   = [System.Text.Encoding]::UTF8.GetBytes($Body)
        Text    = $Body
        Encoded = $false
    }
}

function Get-SdmPackageScriptText {
    <#
    .SYNOPSIS
        Extracts one stored script body from an SDMPackageXML document.

    .DESCRIPTION
        A deployment type's detection script is serialized as an Arg named
        ScriptBody, duplicated under CustomData/DetectionScript; a script
        global condition uses the same Arg. DeploymentTypeName selects the
        DeploymentType element by Title, because an application document holds
        every type's body. Nodes are matched by local name so a namespace
        prefix or schema revision does not silently return nothing.

    .OUTPUTS
        [string] the stored body, or $null when the document carries none.
    #>
    param(
        [AllowNull()][string]$SdmPackageXml,
        [AllowEmptyString()][string]$DeploymentTypeName = ''
    )

    if ([string]::IsNullOrWhiteSpace($SdmPackageXml)) { return $null }
    try {
        $document = [xml]$SdmPackageXml
    }
    catch {
        Write-Log ("Could not parse SDMPackageXML for a script read-back: {0}" -f $_.Exception.Message) -Level WARN
        return $null
    }

    $scope = $document
    if (-not [string]::IsNullOrWhiteSpace($DeploymentTypeName)) {
        $escaped = $DeploymentTypeName.Replace("'", "&apos;")
        $node = $document.SelectSingleNode(("//*[local-name()='DeploymentType'][*[local-name()='Title']='{0}']" -f $escaped))
        if (-not $node) {
            # A document holding exactly one type needs no title match; more
            # than one and the wrong body would be verified silently.
            $all = @($document.SelectNodes("//*[local-name()='DeploymentType']"))
            if ($all.Count -eq 1) { $node = $all[0] }
        }
        if (-not $node) { return $null }
        $scope = $node
    }

    foreach ($xpath in @(
            ".//*[local-name()='Arg'][@Name='ScriptBody']",
            ".//*[local-name()='DetectionScript']",
            ".//*[local-name()='ScriptBody']",
            # A script global condition stores its body in this element.
            ".//*[local-name()='DiscoveryScriptBody']")) {
        $found = $scope.SelectSingleNode($xpath)
        if ($found -and -not [string]::IsNullOrWhiteSpace($found.InnerText)) { return [string]$found.InnerText }
    }
    return $null
}

function Get-CMGlobalConditionScriptText {
    <#
    .SYNOPSIS
        Reads back the script body stored on a CM script global condition.

    .DESCRIPTION
        A cmdlet reporting success is not proof the provider stored what was
        sent, so the created condition is read back before it is used. Returns
        $null when the object carries no readable script, which callers treat
        as "cannot compare" rather than as "empty".
    #>
    param([Parameter(Mandatory)]$GlobalCondition)

    $stored = Get-CMGlobalConditionScriptBody -GlobalCondition $GlobalCondition
    if ($null -eq $stored) { return $null }
    return $stored.Text
}

function Get-CMGlobalConditionScriptBody {
    <#
    .SYNOPSIS
        Reads back the decoded script body stored on a CM script global
        condition.

    .OUTPUTS
        [pscustomobject] Bytes, Text, Encoded; $null when none is readable.
    #>
    param([Parameter(Mandatory)]$GlobalCondition)

    $property = $GlobalCondition.PSObject.Properties['SDMPackageXML']
    if (-not $property -or [string]::IsNullOrWhiteSpace([string]$property.Value)) {
        try {
            $reloaded = Get-CMGlobalCondition -Id ([string]$GlobalCondition.CI_ID) -ErrorAction Stop
            $property = $reloaded.PSObject.Properties['SDMPackageXML']
        }
        catch {
            return $null
        }
    }
    if (-not $property) { return $null }
    $body = Get-SdmPackageScriptText -SdmPackageXml ([string]$property.Value)
    if ($null -eq $body) { return $null }
    return (ConvertFrom-CMEncodedScriptBody -Body $body)
}

function Test-ConditionScriptTextEqual {
    # The site stores an unsigned script body with LF line ends, whatever
    # was sent. A signed script travels as an encoded block and is compared
    # by bytes instead.
    param([AllowEmptyString()][string]$Left, [AllowEmptyString()][string]$Right)
    return (($Left -replace "`r`n", "`n") -ceq ($Right -replace "`r`n", "`n"))
}

function Find-CMGlobalConditionByName {
    <#
    .SYNOPSIS
        The single site condition matching a name for this template, or $null.
    #>
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][pscustomobject]$Template
    )

    # A name can match several site conditions (the stock Operating System
    # Language exists once per PlatformType: 1 = Windows, 2 = Mobile).
    # Passing an array to a requirement rule cmdlet's -InputObject fails,
    # so narrow by the template's PlatformType and require a single match.
    $existing = @(Get-CMGlobalCondition -Name $Name)
    if ($existing.Count -gt 1 -and $Template.PSObject.Properties['PlatformType'] -and $Template.PlatformType) {
        $existing = @($existing | Where-Object { [int]$_.PlatformType -eq [int]$Template.PlatformType })
    }
    if ($existing.Count -gt 1) {
        throw "Global condition name '$Name' matches $($existing.Count) site conditions; add a PlatformType to the '$($Template.Id)' template or rename to a unique condition."
    }
    if ($existing.Count -eq 1) { return $existing[0] }
    return $null
}

function Get-ConditionTemplateScriptText {
    <#
    .SYNOPSIS
        The script body of a Script-kind condition template.

    .DESCRIPTION
        The template's own ScriptText when set, otherwise the generated VPN
        detection script. The ConfigMgr global condition and the Intune
        requirement rule use the same text.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Template)

    if ($Template.PSObject.Properties['ScriptText'] -and $Template.ScriptText) {
        return (@($Template.ScriptText) -join "`r`n")
    }
    return (New-VpnConditionScriptText -AdapterPatterns @($Template.AdapterPatterns) -AliasPattern ([string]$Template.AliasPattern))
}

function Get-ConditionScriptContentIdentity {
    <#
    .SYNOPSIS
        Resolves a script condition template to its final text and identity.

    .DESCRIPTION
        The requirement-script signing switch signs the text that the site will
        store, so the identity is computed from the post-signing bytes. A
        required signature that cannot be produced throws here, before any
        site object is created.

    .OUTPUTS
        [pscustomobject] Text, Bytes, Sha256, Signed, Thumbprint, Status.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Template)

    $scriptText = Get-ConditionTemplateScriptText -Template $Template

    $policy = Resolve-CommonSigningPolicy
    $sign = Get-PolicyFlag -Policy $policy -Name 'SignRequirements'
    $require = Get-PolicyFlag -Policy $policy -Name 'RequireRequirements'
    $status = 'NotRequested'
    $thumbprint = ''
    # The Authenticode hash of a script covers its byte-order mark, so the
    # bytes that were signed are the only bytes that verify: the file is
    # written without a BOM and the signed bytes travel to the site verbatim.
    $scriptBytes = [System.Text.Encoding]::UTF8.GetBytes($scriptText)

    if ($sign -or $require) {
        if (-not (Get-Command -Name Invoke-ScriptSigning -ErrorAction SilentlyContinue)) {
            if ($require) { throw "Requirement script signatures are required but the signing service is not available; reinstall AppPackager." }
        }
        else {
            $temporary = Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName() + '.ps1')
            try {
                [System.IO.File]::WriteAllBytes($temporary, $scriptBytes)
                $result = Invoke-ScriptSigning -Path $temporary -Policy $policy -Category Requirements
                $status = [string]$result.Status
                $thumbprint = [string]$result.Thumbprint
                if (@('SignedAndVerified', 'ExistingSignatureValid') -contains $status) {
                    $scriptBytes = [System.IO.File]::ReadAllBytes($temporary)
                    $scriptText = [System.Text.Encoding]::UTF8.GetString($scriptBytes)
                }
                elseif ($require) {
                    throw ("Requirement script signing is required and did not succeed for condition '{0}': {1} ({2})." -f $Template.GlobalConditionName, $status, $result.Reason)
                }
            }
            finally {
                Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue
            }
        }
    }

    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash($scriptBytes)
    }
    finally {
        $sha.Dispose()
    }
    return [pscustomobject]@{
        Text       = $scriptText
        Bytes      = $scriptBytes
        Sha256     = (($bytes | ForEach-Object { $_.ToString('x2') }) -join '')
        Signed     = (@('SignedAndVerified', 'ExistingSignatureValid') -contains $status)
        Thumbprint = $thumbprint
        Status     = $status
    }
}

function Get-OrCreateGlobalConditionFromTemplate {
    <#
    .SYNOPSIS
        Resolves a condition template to a CM global condition, creating it when absent.

    .DESCRIPTION
        Must be called from the ConfigMgr site drive. Built-in and WQL conditions match
        by name, so an existing site condition of any origin is attached rather
        than duplicated.

        A script condition is a shared site object: changing its body would
        change every application that already references it. A signed or
        changed script therefore never mutates the existing condition; it
        resolves to '<name> (<8 hex of the final text's sha256>)', and the
        condition still referenced by other applications is named in the log.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Template)

    $name = [string]$Template.GlobalConditionName
    if ([string]::IsNullOrWhiteSpace($name)) {
        throw "Condition template '$($Template.Id)' has no GlobalConditionName."
    }

    $kind = [string]$Template.Kind
    if ($kind -ne 'Script') {
        $existing = Find-CMGlobalConditionByName -Name $name -Template $Template
        if ($existing) {
            Write-Log ("Global condition (existing)  : {0}" -f $name)
            return $existing
        }
        switch ($kind) {
            'BuiltIn' {
                throw "Built-in global condition '$name' was not found on the site."
            }
            'Wql' {
                Write-Log ("Global condition (creating)  : {0}" -f $name)
                return New-CMGlobalConditionWqlQuery `
                    -Name $name `
                    -DataType ([string]$Template.DataType) `
                    -Namespace ([string]$Template.Namespace) `
                    -Class ([string]$Template.Class) `
                    -Property ([string]$Template.Property) `
                    -Description ([string]$Template.Description)
            }
            default {
                throw "Condition template '$($Template.Id)' has unsupported Kind '$kind'."
            }
        }
    }

    $identity = Get-ConditionScriptContentIdentity -Template $Template
    $baseCondition = Find-CMGlobalConditionByName -Name $name -Template $Template

    if (-not $identity.Signed) {
        if (-not $baseCondition) {
            Write-Log ("Global condition (creating)  : {0}" -f $name)
            return New-CMScriptGlobalConditionVerified -Name $name -Template $Template -Identity $identity
        }
        $storedText = Get-CMGlobalConditionScriptText -GlobalCondition $baseCondition
        if ($null -eq $storedText -or (Test-ConditionScriptTextEqual -Left $storedText -Right $identity.Text)) {
            Write-Log ("Global condition (existing)  : {0}" -f $name)
            return $baseCondition
        }
    }

    $versionedName = '{0} ({1})' -f $name, $identity.Sha256.Substring(0, 8)
    $versioned = Find-CMGlobalConditionByName -Name $versionedName -Template $Template
    if ($versioned) {
        # The name carries the hash of the script it was created with; the
        # stored script can still have been edited on the site afterwards.
        $storedBody = Get-CMGlobalConditionScriptBody -GlobalCondition $versioned
        $sameScript = $false
        if ($null -ne $storedBody) {
            if ($identity.Signed) { $sameScript = Compare-ByteSequence -Left $storedBody.Bytes -Right ([byte[]]$identity.Bytes) }
            else { $sameScript = Test-ConditionScriptTextEqual -Left ([string]$storedBody.Text) -Right ([string]$identity.Text) }
        }
        if ($null -eq $storedBody -and -not $identity.Signed) {
            Write-Log ("Global condition read-back   : '{0}' stored no readable script body; the site copy could not be compared." -f $versionedName) -Level WARN
        }
        elseif (-not $sameScript) {
            throw ("Global condition '{0}' exists on the site and its stored script is not the script this run built. Delete or rename that condition, then run again." -f $versionedName)
        }
        Write-Log ("Global condition (existing)  : {0}" -f $versionedName)
        return $versioned
    }
    if ($baseCondition) {
        Write-Log ("Global condition unchanged   : '{0}' keeps its current script and its existing application references; this run uses '{1}'." -f $name, $versionedName) -Level WARN
    }
    Write-Log ("Global condition (creating)  : {0}" -f $versionedName)
    return New-CMScriptGlobalConditionVerified -Name $versionedName -Template $Template -Identity $identity
}

function New-CMScriptGlobalConditionVerified {
    <#
    .SYNOPSIS
        Creates a script global condition and verifies what the site stored.

    .DESCRIPTION
        The provider can refuse a write while the cmdlet reports success, and a
        signature that survives locally can still be altered in transport, so
        the stored script is read back and compared, and verified against the
        signing service when the text was signed.
    #>
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][pscustomobject]$Template,
        [Parameter(Mandatory)][pscustomobject]$Identity
    )

    $temporary = ''
    try {
        $parameters = @{
            Name           = $Name
            DataType       = [string]$Template.DataType
            ScriptLanguage = 'PowerShell'
            Description    = [string]$Template.Description
        }
        $signedBytes = $null
        if ($Identity.PSObject.Properties['Bytes'] -and $null -ne $Identity.Bytes) { $signedBytes = [byte[]]$Identity.Bytes }
        if ($Identity.Signed) {
            # The provider refuses a signed script passed as text; only the
            # file parameter set carries a signature through the import, and
            # only the exact signed bytes verify afterwards.
            if ($null -eq $signedBytes) { $signedBytes = [System.Text.Encoding]::UTF8.GetBytes([string]$Identity.Text) }
            $temporary = Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName() + '.ps1')
            [System.IO.File]::WriteAllBytes($temporary, $signedBytes)
            $parameters['FilePath'] = $temporary
        }
        else {
            $parameters['ScriptText'] = $Identity.Text
        }
        $created = New-CMGlobalConditionScript @parameters
    }
    finally {
        if (-not [string]::IsNullOrWhiteSpace($temporary)) {
            Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue
        }
    }

    $stored = Get-CMGlobalConditionScriptBody -GlobalCondition $created
    if ($null -eq $stored) {
        if ($Identity.Signed) {
            throw ("Global condition '{0}' was created but its stored script could not be read back, so the signed script is not verified." -f $Name)
        }
        Write-Log ("Global condition read-back   : '{0}' stored no readable script body; the site copy could not be compared." -f $Name) -Level WARN
        return $created
    }
    if ($Identity.Signed) {
        if (-not (Compare-ByteSequence -Left $stored.Bytes -Right $signedBytes)) {
            throw ("Global condition '{0}' read back different script bytes than were sent; the site did not store the signed script." -f $Name)
        }
        $expectedThumbprint = ''
        if ($Identity.PSObject.Properties['Thumbprint']) { $expectedThumbprint = [string]$Identity.Thumbprint }
        Test-StoredScriptSignature -Bytes $stored.Bytes -Context ("global condition '$Name'") -ExpectedThumbprint $expectedThumbprint
    }
    elseif (-not (Test-ConditionScriptTextEqual -Left ([string]$stored.Text) -Right ([string]$Identity.Text))) {
        throw ("Global condition '{0}' read back different script content than was sent; the site did not store the finalized script." -f $Name)
    }
    Write-Log ("Global condition read-back   : {0} verified" -f $Name)
    return $created
}

function Test-StoredScriptSignature {
    <#
    .SYNOPSIS
        Verifies that read-back script text still carries a valid signature.

    .DESCRIPTION
        A round trip through XML, JSON or a provider write can re-encode a
        signed script and invalidate its signature while leaving the text
        readable, so verification runs on the bytes that came back. The test is
        integrity, not host trust: the build host is not required to trust the
        signer chain, and an untrusted chain says nothing about the endpoint.
        A hash mismatch, a missing signature, or a different signer is fatal.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes,
        [Parameter(Mandatory)][string]$Context,
        [AllowEmptyString()][string]$ExpectedThumbprint = ''
    )

    if (-not (Get-Command -Name Test-ScriptSignatureBytes -ErrorAction SilentlyContinue)) {
        throw ("Signature verification for {0} was requested but the signing service is not available; reinstall AppPackager." -f $Context)
    }
    $verification = Test-ScriptSignatureBytes -Bytes $Bytes
    # An older signing service reports only Valid, which folds trust into the result.
    $intact = if ($verification.PSObject.Properties['SignatureIntact']) { [bool]$verification.SignatureIntact } else { [bool]$verification.Valid }
    if (-not $intact) {
        throw ("The signature on the stored script for {0} did not verify after read-back: {1} ({2})." -f $Context, $verification.Status, $verification.Reason)
    }
    if (-not [string]::IsNullOrWhiteSpace($ExpectedThumbprint) -and
        $verification.Thumbprint -ne $ExpectedThumbprint) {
        throw ("The stored script for {0} is signed by {1}, not by the certificate this build signed with ({2})." -f $Context, $verification.Thumbprint, $ExpectedThumbprint)
    }
    # Chain trust on this host is recorded, never required: under AllSigned the signer
    # must be trusted as a publisher on the client, which is a client configuration.
    $trusted = ($verification.PSObject.Properties['TrustedOnThisHost'] -and $verification.TrustedOnThisHost)
    $trustState = if ($trusted) { 'chain trusted on this host' } else { ("chain not trusted on this host: {0}" -f $verification.Status) }
    Write-Log ("Signature verified           : {0} ({1}); {2}; endpoint publisher trust is a separate client configuration." -f $Context, $verification.Thumbprint, $trustState)
}

function Assert-ScriptSignatureBeforeSend {
    <#
    .SYNOPSIS
        Refuses to send a script that must be signed when its bytes carry no
        intact signature.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes,
        [Parameter(Mandatory)][string]$Context
    )

    if (-not (Get-Command -Name Test-ScriptSignatureBytes -ErrorAction SilentlyContinue)) {
        throw ("A signature check for the {0} was requested but the signing service is not available; reinstall AppPackager." -f $Context)
    }
    $verification = Test-ScriptSignatureBytes -Bytes $Bytes
    $intact = if ($verification.PSObject.Properties['SignatureIntact']) { [bool]$verification.SignatureIntact } else { [bool]$verification.Valid }
    if (-not $intact) {
        throw ("The {0} carries no intact signature ({1}) and was not sent. Re-run the Stage phase with signing enabled." -f $Context, $verification.Status)
    }
}

function Compare-ByteSequence {
    <#
    .SYNOPSIS
        True when two byte arrays are identical in length and content.
    #>
    param(
        [AllowNull()][byte[]]$Left,
        [AllowNull()][byte[]]$Right
    )
    if ($null -eq $Left -or $null -eq $Right) { return $false }
    if ($Left.Length -ne $Right.Length) { return $false }
    for ($i = 0; $i -lt $Left.Length; $i++) {
        if ($Left[$i] -ne $Right[$i]) { return $false }
    }
    return $true
}

function Get-DeploymentTypeRequirementSpecs {
    <#
    .SYNOPSIS
        Collects requirement rule specs for the deployment type being created.

    .DESCRIPTION
        Two sources merge: a manifest Requirements array and the
        APP_PACKAGER_REQUIREMENTS environment JSON the GUI sets per app
        ({ SchemaVersion, Rules: [...] }). Malformed environment JSON
        throws instead of packaging without the rules the operator
        configured.
    #>
    param(
        [pscustomobject]$Manifest,
        [switch]$IgnoreEnvironment
    )

    $specs = @()
    if ($Manifest -and $Manifest.PSObject.Properties['Requirements'] -and $Manifest.Requirements) {
        $specs += @($Manifest.Requirements)
    }

    $envJson = $(if ($IgnoreEnvironment) { $null } else { $env:APP_PACKAGER_REQUIREMENTS })
    if (-not [string]::IsNullOrWhiteSpace($envJson)) {
        try {
            $parsed = $envJson | ConvertFrom-Json -ErrorAction Stop
        }
        catch {
            throw "APP_PACKAGER_REQUIREMENTS is not valid JSON: $($_.Exception.Message)"
        }
        if ($parsed -and $parsed.PSObject.Properties['Rules'] -and $parsed.Rules) {
            $specs += @($parsed.Rules)
        }
    }

    # No comma wrap: an empty array must unroll to zero pipeline objects
    # so callers' @(...) sees Count 0, not a one-element array-of-array.
    return $specs
}

function Get-ConditionTemplateOperator {
    # The comparison of a value template: IsEquals unless the template names another operator.
    param([Parameter(Mandatory)]$Template)
    if ($Template.PSObject.Properties['Operator'] -and -not [string]::IsNullOrWhiteSpace([string]$Template.Operator)) { return [string]$Template.Operator }
    return 'IsEquals'
}

function ConvertTo-RequirementWholeNumber {
    # A requirement value that is compared as a number: a whole number of 1 or more.
    param([Parameter(Mandatory)][string]$ConditionId, [AllowEmptyString()][string]$Value)
    $number = [int64]0
    if (-not [int64]::TryParse(([string]$Value).Trim(), [ref]$number) -or $number -lt 1) {
        throw "Condition '$ConditionId' requires a whole number of 1 or more (got '$Value')."
    }
    return $number
}

function New-DeploymentTypeRequirementRules {
    <#
    .SYNOPSIS
        Builds CM requirement rule objects from condition templates and specs.

    .DESCRIPTION
        Must be called from the ConfigMgr site drive. Unknown condition ids and
        unmapped values throw so a package run never creates a deployment
        type missing rules the operator asked for.

    .OUTPUTS
        Requirement rule array; empty when no specs are configured.
    #>
    param(
        [pscustomobject]$Manifest,
        [switch]$IgnoreEnvironment
    )

    $specs = @(Get-DeploymentTypeRequirementSpecs -Manifest $Manifest -IgnoreEnvironment:$IgnoreEnvironment)
    if ($specs.Count -eq 0) { return @() }

    $doc = Get-ConditionTemplates
    $rules = @()
    foreach ($spec in $specs) {
        $condId = [string]$spec.ConditionId
        $found = @($doc.Conditions | Where-Object { [string]$_.Id -eq $condId })
        if ($found.Count -eq 0) {
            throw "Requirement rule references unknown condition id '$condId'."
        }
        $template = $found[0]
        $gc = Get-OrCreateGlobalConditionFromTemplate -Template $template

        switch ([string]$template.RuleType) {
            'CommonValue' {
                $value1 = [string]$spec.Value
                if ($template.PSObject.Properties['Values'] -and $template.Values) {
                    $mapped = $template.Values.PSObject.Properties[$value1]
                    if (-not $mapped) {
                        $known = (@($template.Values.PSObject.Properties | ForEach-Object { $_.Name }) -join ', ')
                        throw "Condition '$condId' has no mapping for value '$value1' (known: $known)."
                    }
                    $value1 = [string]$mapped.Value
                }
                if ([string]::IsNullOrWhiteSpace($value1)) {
                    throw "Condition '$condId' requires a Value."
                }
                $operator = Get-ConditionTemplateOperator -Template $template
                if ($operator -ne 'IsEquals') { [void](ConvertTo-RequirementWholeNumber -ConditionId $condId -Value $value1) }
                $rules += New-CMRequirementRuleCommonValue -InputObject $gc -RuleOperator $operator -Value1 $value1
            }
            'FreeDiskSpace' {
                $megabytes = ConvertTo-RequirementWholeNumber -ConditionId $condId -Value ([string]$spec.Value)
                $rules += New-CMRequirementRuleFreeDiskSpaceValue -InputObject $gc -PartitionOption System -RuleOperator (Get-ConditionTemplateOperator -Template $template) -Value1 $megabytes
            }
            'OperatingSystemLanguage' {
                $cultures = @()
                foreach ($c in @($spec.Cultures)) {
                    if ([string]::IsNullOrWhiteSpace([string]$c)) { continue }
                    $cultures += [System.Globalization.CultureInfo]::GetCultureInfo([string]$c)
                }
                if ($cultures.Count -eq 0) {
                    throw "Condition '$condId' requires at least one culture code (for example de-DE)."
                }
                $rules += New-CMRequirementRuleOperatingSystemLanguageValue -InputObject $gc -RuleOperator OneOf -Culture $cultures
            }
            'Boolean' {
                # [bool]'false' is $true; Convert.ToBoolean parses the
                # string form and throws on anything else.
                $boolValue = $false
                if ($spec.Value -is [bool]) { $boolValue = $spec.Value }
                else { $boolValue = [System.Convert]::ToBoolean([string]$spec.Value) }
                $rules += New-CMRequirementRuleBooleanValue -InputObject $gc -Value $boolValue
            }
            default {
                throw "Condition '$condId' has unsupported RuleType '$($template.RuleType)'."
            }
        }
        Write-Log ("Requirement rule             : {0} ({1})" -f $condId, $template.GlobalConditionName)
    }

    return $rules
}


function Get-ManifestDeploymentTypeSpecs {
    <#
    .SYNOPSIS
        Resolves a stage manifest into an ordered deployment type spec list.

    .DESCRIPTION
        A manifest without a DeploymentTypes array yields one spec built
        from the base fields (today's single-DT behavior, byte for byte).
        A DeploymentTypes array yields one spec per entry in manifest
        order; CM assigns deployment type priority by creation order and
        the client installs the first deployment type whose requirements
        pass, so authors list the most specific variant first and the
        unconditional fallback last. Entry fields override the base
        manifest field of the same name; ContentSubpath is relative to
        the network content root. On a multi-DT manifest the
        APP_PACKAGER_REQUIREMENTS environment JSON is ignored (per-DT
        Requirements arrays are authoritative) - the caller logs that.

    .OUTPUTS
        [pscustomobject[]] DtName, ContentLocation, InstallCommand,
        UninstallCommand, Detection, RequirementSource, plus behavior
        overrides (PostExecutionBehavior, InstallationBehaviorType,
        LogonRequirementType, RequireUserInteraction).
    #>
    param(
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [Parameter(Mandatory)][string]$NetworkContentPath,
        [Parameter(Mandatory)][string]$AppName
    )

    $entries = @()
    if ($Manifest.PSObject.Properties['DeploymentTypes'] -and $Manifest.DeploymentTypes) {
        $entries = @($Manifest.DeploymentTypes)
    }

    $base = {
        param($Entry, $Field)
        if ($Entry -and $Entry.PSObject.Properties[$Field] -and $null -ne $Entry.$Field -and ('' -ne [string]$Entry.$Field -or $Entry.$Field -is [bool])) { return $Entry.$Field }
        if ($Manifest.PSObject.Properties[$Field]) { return $Manifest.$Field }
        return $null
    }

    if ($entries.Count -eq 0) {
        # RequirementSource $Manifest keeps the single-DT contract: manifest
        # Requirements plus the environment JSON, exactly as before.
        return ,([pscustomobject]@{
            DtName                   = $AppName
            ContentLocation          = $NetworkContentPath
            InstallCommand           = $(if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.InstallCommandLine)) { [string]$Manifest.InstallCommandLine } else { 'install.bat' })
            UninstallCommand         = $(if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.UninstallCommandLine)) { [string]$Manifest.UninstallCommandLine } else { 'uninstall.bat' })
            Detection                = $Manifest.Detection
            RequirementSource        = $Manifest
            Timing                   = $Manifest.Timing
            PostExecutionBehavior    = $Manifest.PostExecutionBehavior
            InstallationBehaviorType = $Manifest.InstallationBehaviorType
            LogonRequirementType     = $Manifest.LogonRequirementType
            RequireUserInteraction   = ($Manifest.RequireUserInteraction -eq $true)
        })
    }

    $specs = @()
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $entries) {
        $suffix = [string]$entry.NameSuffix
        if ([string]::IsNullOrWhiteSpace($suffix)) {
            throw "Every DeploymentTypes entry requires a NameSuffix; the deployment type name becomes '<AppName> - <NameSuffix>'."
        }
        $dtName = "$AppName - $suffix"
        if (-not $seen.Add($dtName)) {
            throw "DeploymentTypes entries produce a duplicate deployment type name '$dtName'."
        }

        $content = $NetworkContentPath
        if (-not [string]::IsNullOrWhiteSpace([string]$entry.ContentSubpath)) {
            $content = Join-Path $NetworkContentPath ([string]$entry.ContentSubpath)
        }

        $detection = & $base $entry 'Detection'
        if (-not $detection) {
            throw "DeploymentTypes entry '$suffix' has no Detection and the manifest has no base Detection."
        }

        # Requirements resolve strictly from the entry: a variant without
        # rules is the unconditional fallback by design, and inheriting the
        # base or environment rules here would gate the fallback by accident.
        # @() over a missing property yields @($null) with one element; the
        # Where-Object keeps a rule-less entry a true unconditional fallback.
        $reqSource = [pscustomobject]@{ Requirements = @(@($entry.Requirements) | Where-Object { $null -ne $_ }) }

        $installOverride = [string](& $base $entry 'InstallCommandLine')
        $uninstallOverride = [string](& $base $entry 'UninstallCommandLine')
        $specs += [pscustomobject]@{
            DtName                   = $dtName
            ContentLocation          = $content
            InstallCommand           = $(if (-not [string]::IsNullOrWhiteSpace($installOverride)) { $installOverride } else { 'install.bat' })
            UninstallCommand         = $(if (-not [string]::IsNullOrWhiteSpace($uninstallOverride)) { $uninstallOverride } else { 'uninstall.bat' })
            Detection                = $detection
            RequirementSource        = $reqSource
            Timing                   = (& $base $entry 'Timing')
            PostExecutionBehavior    = (& $base $entry 'PostExecutionBehavior')
            InstallationBehaviorType = (& $base $entry 'InstallationBehaviorType')
            LogonRequirementType     = (& $base $entry 'LogonRequirementType')
            RequireUserInteraction   = ((& $base $entry 'RequireUserInteraction') -eq $true)
        }
    }
    return $specs
}

function Resolve-DetectionScriptTransport {
    <#
    .SYNOPSIS
        Chooses how a script detection reaches Add-CMScriptDeploymentType.

    .DESCRIPTION
        A finalized detection names a file under the content root; that file
        carries the exact bytes the signature covers, so it is imported with
        -ScriptFile rather than re-serialized text. A file that is not
        reachable from this host is copied byte for byte to a temporary path
        first; re-reading it as text would re-encode it and invalidate the
        signature. A manifest with no ScriptFile keeps today's -ScriptText.

    .OUTPUTS
        [pscustomobject] Transport ('File'|'Text'), Path, TempPath, Text,
        Bytes, Signed.
    #>
    param(
        [Parameter(Mandatory)]$Detection,
        [Parameter(Mandatory)][string]$ContentLocation,
        [AllowEmptyString()][string]$SignatureStatus = ''
    )

    $signed = @('SignedAndVerified', 'ExistingSignatureValid') -contains $SignatureStatus
    $requireSigned = Get-PolicyFlag -Policy (Resolve-CommonSigningPolicy) -Name 'RequireDetection'

    $scriptFile = ''
    if ($Detection.PSObject.Properties['ScriptFile']) { $scriptFile = [string]$Detection.ScriptFile }
    if ([string]::IsNullOrWhiteSpace($scriptFile)) {
        if ($signed) {
            # The provider rejects a signed script supplied as text outright,
            # so a signed detection without a finalized file has no transport.
            throw 'The detection script is signed but the manifest names no Detection.ScriptFile; a signed script cannot be imported as script text. Re-run the Stage phase so the finalized script is written to the content folder.'
        }
        $text = [string]$Detection.ScriptText
        if ($requireSigned) {
            Assert-ScriptSignatureBeforeSend -Bytes ([System.Text.Encoding]::UTF8.GetBytes($text)) -Context 'detection script'
        }
        return [pscustomobject]@{
            Transport = 'Text'; Path = ''; TempPath = ''
            Text      = $text
            Bytes     = [System.Text.Encoding]::UTF8.GetBytes($text)
            Signed    = $signed
        }
    }

    $absolute = $scriptFile
    if (-not [System.IO.Path]::IsPathRooted($absolute)) {
        $absolute = Join-Path $ContentLocation $scriptFile
    }
    # After Connect-CMSite the session sits on the CMSite drive, where a bare
    # UNC path resolves through the CM provider and reports missing files as
    # absent; the FileSystem:: qualifier keeps the check on the filesystem.
    if (-not (Test-Path -LiteralPath ("FileSystem::" + $absolute) -PathType Leaf)) {
        throw ("Detection script '{0}' was not found under the content location '{1}'; re-run the Stage phase." -f $scriptFile, $ContentLocation)
    }
    $bytes = [System.IO.File]::ReadAllBytes($absolute)
    # The status in the manifest is from stage time. The file can have changed
    # since, and these are the bytes the deployment type receives.
    if ($signed -or $requireSigned) { Assert-ScriptSignatureBeforeSend -Bytes $bytes -Context ("detection script '$scriptFile'") }
    # The signature block counts toward the site's script size limit, so the
    # check runs on the finalized bytes rather than the authored text.
    if (Get-Command -Name Get-ConfigMgrDetectionScriptMaxBytes -ErrorAction SilentlyContinue) {
        $maxBytes = [int](Get-ConfigMgrDetectionScriptMaxBytes)
        if ($maxBytes -gt 0 -and $bytes.Length -gt $maxBytes) {
            throw ("The finalized detection script is {0} bytes, above the {1}-byte limit a deployment type accepts; shorten the detector or use a native detection rule." -f $bytes.Length, $maxBytes)
        }
    }

    $temporary = ''
    $importPath = $absolute
    if ($absolute -like '\\*') {
        # The site server reads -ScriptFile from the console host, so a share
        # the console cannot reach is staged locally with identical bytes.
        $temporary = Join-Path ([System.IO.Path]::GetTempPath()) ([System.IO.Path]::GetRandomFileName() + '.ps1')
        [System.IO.File]::WriteAllBytes($temporary, $bytes)
        $importPath = $temporary
    }

    return [pscustomobject]@{
        Transport = 'File'
        Path      = $importPath
        TempPath  = $temporary
        Text      = [System.Text.Encoding]::UTF8.GetString($bytes)
        Bytes     = $bytes
        Signed    = $signed
    }
}

function Get-CMDeploymentTypeDetectionScript {
    <#
    .SYNOPSIS
        Reads back the detection script a deployment type stored.

    .DESCRIPTION
        The read-back reads the application document, not the deployment type
        object: Get-CMDeploymentType returns the first type's SDMPackageXML for
        every type of an application, so a multi-type app would verify the
        wrong body. The stored body is decoded, because a signed script is
        carried as an encoded block rather than as its own text.

    .OUTPUTS
        [pscustomobject] Bytes, Text, Encoded; $null when none is readable.
    #>
    param(
        [Parameter(Mandatory)][string]$ApplicationName,
        [Parameter(Mandatory)][string]$DeploymentTypeName
    )

    try {
        $application = Get-CMApplication -Name $ApplicationName -DisableWildcardHandling -ErrorAction Stop
    }
    catch {
        Write-Log ("Detection read-back unavailable: {0}" -f $_.Exception.Message) -Level WARN
        return $null
    }
    $application = @($application) | Select-Object -First 1
    if (-not $application) { return $null }
    $property = $application.PSObject.Properties['SDMPackageXML']
    if (-not $property) { return $null }

    $body = Get-SdmPackageScriptText -SdmPackageXml ([string]$property.Value) -DeploymentTypeName $DeploymentTypeName
    if ($null -eq $body) { return $null }
    return ConvertFrom-CMEncodedScriptBody -Body $body
}

function Test-StoredDetectionScript {
    <#
    .SYNOPSIS
        Verifies the detection script the site stored against what was sent.

    .DESCRIPTION
        A CM cmdlet reports success without the provider having accepted the
        write, and a signed script can survive import as readable text while
        its signature no longer verifies. A signed detection that does not
        come back intact stops the run rather than deploying a detector the
        client will refuse under AllSigned.
    #>
    param(
        [Parameter(Mandatory)][string]$ApplicationName,
        [Parameter(Mandatory)][string]$DeploymentTypeName,
        [Parameter(Mandatory)][pscustomobject]$Transport,
        [AllowEmptyString()][string]$ExpectedThumbprint = ''
    )

    try {
        $stored = Get-CMDeploymentTypeDetectionScript -ApplicationName $ApplicationName -DeploymentTypeName $DeploymentTypeName
        $require = Get-PolicyFlag -Policy (Resolve-CommonSigningPolicy) -Name 'RequireDetection'
        if ($null -eq $stored) {
            if ($Transport.Signed -or $require) {
                throw ("The detection script stored on deployment type '{0}' could not be read back, so its signature cannot be verified." -f $DeploymentTypeName)
            }
            Write-Log ("Detection read-back          : '{0}' stored no readable script body; not compared." -f $DeploymentTypeName) -Level WARN
            return
        }
        if ($stored.Encoded -or $Transport.Signed) {
            # A signature covers bytes, so a signed import is compared byte for
            # byte rather than through a text normalization.
            if (-not (Compare-ByteSequence -Left $stored.Bytes -Right $Transport.Bytes)) {
                throw ("Deployment type '{0}' read back different detection script bytes than were sent." -f $DeploymentTypeName)
            }
        }
        elseif (([string]$stored.Text).TrimEnd("`r", "`n") -ne ([string]$Transport.Text).TrimEnd("`r", "`n")) {
            throw ("Deployment type '{0}' read back different detection script content than was sent." -f $DeploymentTypeName)
        }
        if ($Transport.Signed -or $require) {
            Test-StoredScriptSignature -Bytes $stored.Bytes -Context ("deployment type '$DeploymentTypeName'") -ExpectedThumbprint $ExpectedThumbprint
        }
        Write-Log ("Detection read-back          : {0} verified" -f $DeploymentTypeName)
    }
    finally {
        if (-not [string]::IsNullOrWhiteSpace([string]$Transport.TempPath)) {
            Remove-Item -LiteralPath $Transport.TempPath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Test-ResolvedDeploymentCommand {
    <#
    .SYNOPSIS
        Re-checks the resolved deployment-type command lines for execution-policy
        relaxation at Package time.

    .DESCRIPTION
        The stage-time launcher check cannot see operator overrides or per-variant
        commands resolved later. This runs the same check over the final commands and
        throws before any site mutation whenever the deployment category is signed or
        the policy requires deployment signatures. Without the signing module the build
        is a legacy unsigned build and nothing is enforced.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Specs,
        $Manifest
    )

    $checker = Get-Command -Name Test-DeploymentLauncherChain -ErrorAction SilentlyContinue
    if (-not $checker) { return $null }

    $policy = $null
    if (Get-Command -Name Get-SigningPolicy -ErrorAction SilentlyContinue) { $policy = Get-SigningPolicy }

    $deploymentStatus = ''
    if ($Manifest -and $Manifest.PSObject.Properties['ScriptSigning'] -and $Manifest.ScriptSigning -and
        $Manifest.ScriptSigning.PSObject.Properties['Deployment'] -and $Manifest.ScriptSigning.Deployment) {
        $deploymentStatus = [string]$Manifest.ScriptSigning.Deployment.Status
    }
    $signed = @('SignedAndVerified', 'ExistingSignatureValid') -contains $deploymentStatus
    $required = [bool]($policy -and ($policy.SignDeployment -or $policy.RequireDeployment))
    if (-not ($signed -or $required)) { return $null }

    # A synthetic manifest carries only the resolved commands: the stage tree was
    # already inspected during finalization and is not re-read here.
    $commandManifest = [pscustomobject]@{
        InstallCommandLine   = ''
        UninstallCommandLine = ''
        DeploymentTypes      = @($Specs | ForEach-Object {
            [pscustomobject]@{
                InstallCommand   = [string]$_.InstallCommand
                UninstallCommand = [string]$_.UninstallCommand
            }
        })
    }
    # Enforcement follows the manifest's own signed state as well as the policy, so a
    # signed build is refused even when the child runs without a policy in scope.
    $effectivePolicy = if ($policy) { $policy } else { [pscustomobject]@{ SignDeployment = $false; RequireDeployment = $false } }
    if ($signed) { $effectivePolicy = [pscustomobject]@{ SignDeployment = $true; RequireDeployment = $true } }

    # The stage root is deliberately a path that cannot exist: only the commands are
    # inspected here, the staged files were covered at finalization time.
    $commandsOnlyRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('ap-commands-only-' + [guid]::NewGuid().ToString('N'))
    return Test-DeploymentLauncherChain -StageRoot $commandsOnlyRoot -Manifest $commandManifest -Policy $effectivePolicy
}

function Get-CMApplicationCurrentCIId {
    # Every saved revision of an application has its own CI_ID, so an object
    # captured before a later Set-CMApplication or deployment type write names
    # a revision that the history cleanup removes.
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][UInt32]$Fallback)

    $current = @(Get-CMApplication -Name $Name -DisableWildcardHandling -ErrorAction SilentlyContinue)
    if ($current.Count -eq 1 -and $current[0].CI_ID) { return [UInt32]$current[0].CI_ID }
    Write-Log ("Application CI_ID            : the final read of '{0}' returned {1} object(s); reporting the CI_ID from before the revision cleanup ({2})." -f $Name, $current.Count, $Fallback) -Level WARN
    return $Fallback
}

function New-MECMApplicationFromManifest {
    <#
    .SYNOPSIS
        Creates a ConfigMgr application with Script deployment type from a stage manifest.

    .DESCRIPTION
        Reads a stage manifest object and creates a ConfigMgr application with a single
        Script deployment type. Supports all detection methods:

          RegistryKeyValue  Single registry value comparison (IsEquals or GreaterEquals)
          RegistryKey       Registry key existence check
          File              File existence or version comparison
          Script            PowerShell script-based detection
          Compound          Multiple clauses joined by AND or OR

        Handles ConfigMgr site connection, duplicate app check, New-CMApplication with
        task-sequence eligibility, detection clause creation, Add-CMScriptDeploymentType
        with gold standard parameters, optional PostExecutionBehavior, and
        revision history cleanup.

        Backward compatible: manifests without a Detection.Type field default
        to RegistryKeyValue; DisplayVersion is accepted as an alias for
        ExpectedValue.

    .OUTPUTS
        [UInt32] CI_ID of the created or already-complete application.
    #>
    param(
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [Parameter(Mandatory)][string]$SiteCode,
        [AllowEmptyString()][string]$Comment = '',
        [Parameter(Mandatory)][string]$NetworkContentPath,
        [int]$EstimatedRuntimeMins = 15,
        [int]$MaximumRuntimeMins = 30,
        # Empty means unset: Resolve-OnExistingBehavior falls through to the
        # environment variable and then to Skip.
        [AllowEmptyString()][string]$OnExisting = ''
    )

    $orig = Get-Location

    # The one place that reads the content on the share: with the setting on, each file is
    # hashed once here, after the copy and before the application is created. Every other
    # check of the share (the copy, the check of the window) compares names and lengths.
    $verifyContent = {
        $hashShare = Get-VerifyShareContentSetting
        if ($hashShare) {
            $contentVerification = Compare-ShareFileHashes -Root $NetworkContentPath -Expected $Manifest.FileHashes
        }
        else {
            $contentVerification = Compare-StageFileLengths -Root $NetworkContentPath -Expected $Manifest.FileHashes
        }
        if ($contentVerification.Skipped) {
            Write-Log ("Package integrity verification : skipped ({0})" -f $contentVerification.Reason) -Level WARN
        }
        elseif (-not $contentVerification.Pass) {
            throw ("Package integrity verification failed: {0}" -f (Format-StageFileHashComparison -Comparison $contentVerification))
        }
        else {
            Write-Log ("Package integrity verified     : {0} file(s){1}" -f $contentVerification.ExpectedCount, $(if ($hashShare) { ' (SHA-256)' } else { '' }))
        }
    }

    $deferredSync = $script:DeferredContentSync
    $script:DeferredContentSync = $null
    if ($deferredSync -and -not [string]::Equals([string]$deferredSync.NetworkContentPath, $NetworkContentPath, [System.StringComparison]::OrdinalIgnoreCase)) {
        $deferredSync = $null
    }
    if (-not $deferredSync) { & $verifyContent }

    # Tracks the operation in flight so the catch block can name the step
    # that failed. CM cmdlet errors (e.g. "Key cannot be null. Parameter
    # name: key") rarely identify their own call site.
    $step = 'initialization'

    try {
        $step = "Connect-CMSite (SiteCode=$SiteCode)"
        if (-not (Connect-CMSite -SiteCode $SiteCode)) {
            throw "ConfigMgr site connection failed."
        }

        $appName = Get-PackagedApplicationName -AppName $Manifest.AppName -Version $Manifest.SoftwareVersion
        if ([string]::IsNullOrWhiteSpace([string]$appName)) {
            throw "Stage manifest AppName is null or empty; cannot create a ConfigMgr application. Re-run the Stage phase and verify the manifest."
        }

        Write-Log ("Manifest fields              : AppName='{0}' Publisher='{1}' SoftwareVersion='{2}' DetectionType='{3}'" -f $appName, $Manifest.Publisher, $Manifest.SoftwareVersion, $Manifest.Detection.Type) -Level DEBUG

        # The signing service records what it achieved per category; a signed
        # detector must be imported and read back as bytes, not as text.
        $detectionSignatureStatus = ''
        $detectionSignatureThumbprint = ''
        if ($Manifest.PSObject.Properties['ScriptSigning'] -and $Manifest.ScriptSigning -and
            $Manifest.ScriptSigning.PSObject.Properties['Detection'] -and $Manifest.ScriptSigning.Detection) {
            $detectionSignatureStatus = [string]$Manifest.ScriptSigning.Detection.Status
            if ($Manifest.ScriptSigning.Detection.PSObject.Properties['Thumbprint']) {
                $detectionSignatureThumbprint = [string]$Manifest.ScriptSigning.Detection.Thumbprint
            }
        }

        # The version rule and the supersedence mode (App Packager Desktop rules). A refused plan creates nothing: it
        # throws before the first write to the site. The plan carries the manifest with the version rule written.
        $step = 'Supersedence plan'
        $supersedenceContentPath = $NetworkContentPath
        $supersedencePlan = Get-SupersedencePlan -Manifest $Manifest -Settings (Get-SupersedenceSettings) -CommandLine (Get-SupersedenceCommandLine) `
            -PublishesToConfigMgr $true -PublishesToIntune $false `
            -MsiProductVersion { param($m) Get-SupersedenceMsiProductVersion -Manifest $m -ContentPath $supersedenceContentPath }.GetNewClosure() `
            -FallbackApplicationId (Get-SupersedenceFallbackApplicationId)
        foreach ($supersedenceLine in $supersedencePlan.Log) { Write-Log $supersedenceLine }
        if ($supersedencePlan.Refusal) { throw $supersedencePlan.Refusal }
        $Manifest = $supersedencePlan.ConfigMgrManifest

        $step = 'Deployment type spec resolution'
        $dtSpecs = @(Get-ManifestDeploymentTypeSpecs -Manifest $Manifest -NetworkContentPath $NetworkContentPath -AppName $appName)
        $contentOptions = Get-DeploymentTypeContentOptions
        Write-Log ("Deployment type content      : fallback={0}, slow network={1}" -f $(if ($contentOptions.ContentFallback) { 'Allow' } else { 'Deny' }), $contentOptions.SlowNetworkDeploymentMode)
        # AutoInstall is application-wide. Every resolved DT must run as
        # system without needing a logged-on user or desktop interaction.
        # Missing overrides use the same defaults as dtParams below.
        $allowTaskSequence = @($dtSpecs | Where-Object {
            ($_.InstallationBehaviorType -and $_.InstallationBehaviorType -ne 'InstallForSystem') -or
            ($_.LogonRequirementType -eq 'OnlyWhenUserLoggedOn') -or
            ($_.RequireUserInteraction -eq $true)
        }).Count -eq 0
        $isMultiDt = ($dtSpecs.Count -gt 1 -or $dtSpecs[0].DtName -ne $appName)
        if ($isMultiDt) {
            Write-Log ("Deployment types (manifest)  : {0}" -f (($dtSpecs | ForEach-Object { $_.DtName }) -join ', '))
            if (-not [string]::IsNullOrWhiteSpace($env:APP_PACKAGER_REQUIREMENTS)) {
                Write-Log "APP_PACKAGER_REQUIREMENTS ignored: a DeploymentTypes manifest carries its own per-deployment-type Requirements." -Level WARN
            }
        }

        # Operator command overrides replace the deployment type commands
        # on single-DT apps; a multi-DT manifest carries per-variant
        # commands, so the flat override is refused rather than applied to
        # every variant.
        $commandOverrides = Get-RequestedCommandOverrides
        if ($commandOverrides) {
            if ($isMultiDt) {
                Write-Log "APP_PACKAGER_COMMANDS ignored: a DeploymentTypes manifest carries per-deployment-type commands." -Level WARN
            }
            else {
                if (-not [string]::IsNullOrWhiteSpace($commandOverrides.Install)) {
                    $dtSpecs[0].InstallCommand = $commandOverrides.Install
                    Write-Log ("Install command (override)   : {0}" -f $commandOverrides.Install)
                }
                if (-not [string]::IsNullOrWhiteSpace($commandOverrides.Uninstall)) {
                    $dtSpecs[0].UninstallCommand = $commandOverrides.Uninstall
                    Write-Log ("Uninstall command (override) : {0}" -f $commandOverrides.Uninstall)
                }
            }
        }

        # Stage-time signing inspected the stage tree; the commands that reach the
        # deployment types can still change here (overrides, per-variant specs), so
        # the resolved command lines are re-checked before the first site write.
        [void](Test-ResolvedDeploymentCommand -Specs $dtSpecs -Manifest $Manifest)

        # Supersedence runs only when it is on for this application, the title holds the version and the run confirmed it.
        # The chain check warns and never blocks.
        $supersedenceVendor = [string]$Manifest.Publisher
        $supersedenceBaseTitle = Get-SupersedenceBaseTitle -AppName $appName -Version ([string]$Manifest.SoftwareVersion)
        $supersedenceActive = ($supersedencePlan.Mode -ne 'Off')
        if ($supersedenceActive -and -not (Test-SupersedenceVersionInTitle -Title $appName -Version ([string]$Manifest.SoftwareVersion))) {
            Write-Log 'Supersedence                 : not applied, the title of the application holds no version, so the older version is the same application' -Level WARN
            $supersedenceActive = $false
        }
        elseif ($supersedenceActive -and (Get-SupersedenceAnswer) -ne 'Yes') {
            Write-Log 'Supersedence                 : skipped (not confirmed for this run)'
            $supersedenceActive = $false
        }
        if ($supersedenceActive) {
            $step = 'Supersedence chain check'
            foreach ($warning in @(Invoke-SupersedenceChainCheck -NewTitle $appName -NewVersion ([string]$Manifest.SoftwareVersion) -BaseTitle $supersedenceBaseTitle -Vendor $supersedenceVendor `
                        -NewRule $supersedencePlan.ConfigMgrRule -Mode $supersedencePlan.Mode -NewManifest $Manifest)) {
                Write-Log ("Chain check                  : {0}" -f $warning) -Level WARN
            }
        }

        $step = "Get-CMApplication duplicate check ('$appName')"
        $existing = Get-CMApplication -Name $appName -DisableWildcardHandling -ErrorAction Stop
        $cmApp = $null
        $replaceDtNames = @()
        $replaceExisting = $false
        if ($existing) {
            $existingApps = @($existing)
            if ($existingApps.Count -gt 1) {
                throw "Multiple existing ConfigMgr applications matched '$appName'; refusing to package until the duplicate names are resolved."
            }
            $cmApp = $existingApps[0]

            $missingDts = @($dtSpecs | Where-Object { -not (Test-MECMApplicationHasDeploymentType -ApplicationName $appName -DeploymentTypeName $_.DtName) })
            $existingVersion = [string]$cmApp.SoftwareVersion

            # All name collisions require a policy, including browser updates
            # using a perpetual (versionless) application name.
            $existingPolicy = Resolve-OnExistingBehavior -Requested $OnExisting
            Write-Log ("On-existing behavior         : {0} (source: {1})" -f $existingPolicy.Behavior, $existingPolicy.Source)
            if ($existingPolicy.Behavior -ne 'Overwrite') {
                if ($existingPolicy.Behavior -eq 'Fail') {
                    throw ("Existing ConfigMgr application '$appName' is already at version $existingVersion and OnExisting=Fail was requested.")
                }

                if ($existingPolicy.Behavior -eq 'Skip') {
                    if ($missingDts.Count -eq 0) {
                        # Repair the old unconditional AutoInstall setting even
                        # when the same-version deployment types are retained.
                        if (-not $allowTaskSequence -and $cmApp.AutoInstall -ne $false) {
                            $step = "Set-CMApplication task-sequence eligibility ('$appName')"
                            Set-CMApplication -Name $appName -AutoInstall $false -ErrorAction Stop | Out-Null
                            Write-Log "Task-sequence install        : disabled (deployment type requires user context or interaction)"
                        }
                        Write-Log "Application already exists    : $appName (v$existingVersion, unchanged)" -Level WARN
                        $model = $cmApp.PSObject.Properties['SDMPackageXML']
                        $replacement = Get-MsixReplacementWarning -Manifest $Manifest -ApplicationName $appName -ApplicationModel $(if ($model) { [string]$model.Value } else { '' })
                        if ($replacement) { Write-Log $replacement -Level WARN }
                        if ($deferredSync) {
                            Write-Log "Network content              : unchanged; this stage differs from the content of the existing application and was not copied" -Level WARN
                        }
                        Write-Log ("Deployment type(s) validated : {0}" -f (($dtSpecs | ForEach-Object { $_.DtName }) -join ', '))
                        # Machine-readable companion to the line above: the GUI
                        # parses it to offer the operator an overwrite re-run.
                        Write-Log ("{0} app='{1}' version='{2}'" -f $script:OnExistingConflictMarker, $appName, $existingVersion)
                        # An idempotent rerun still applies the icon, so a package
                        # created before icon support (or before a pack install)
                        # gains one without a version change.
                        Set-CMApplicationIconFromManifest -Manifest $Manifest -AppName $appName -NetworkContentPath $NetworkContentPath
                        # An idempotent rerun runs the supersedence step again: it reads the relations first and adds the missing ones.
                        if ($supersedenceActive) { [void](Invoke-SupersedenceStepAndLog -ApplicationName $appName -Version ([string]$Manifest.SoftwareVersion) -Plan $supersedencePlan -Vendor $supersedenceVendor) }
                        return (Get-CMApplicationCurrentCIId -Name $appName -Fallback ([UInt32]$cmApp.CI_ID))
                    }
                    throw ("Existing ConfigMgr application '$appName' is missing deployment type(s): {0}. This looks like a partial prior package run; fix or remove the partial app before packaging again." -f (($missingDts | ForEach-Object { $_.DtName }) -join ', '))
                }

            }
            else {
                # Version change on a reused application name (version-less CMName by
                # design): replace every deployment type with the new set pointing at
                # the new content.
                Write-Log "Application already exists    : $appName (v$existingVersion -> v$($Manifest.SoftwareVersion), replacing deployment types, operator choice)" -Level WARN
                $replaceExisting = $true
            }

            # New deployment types are created under staging names first,
            # because a deployed application refuses to remove its last
            # deployment type.
            if ($replaceExisting) {
                $step = "Get-CMDeploymentType inventory ('$appName')"
                $replaceDtNames = @(Get-CMDeploymentType -ApplicationName $appName -ErrorAction Stop | ForEach-Object { [string]$_.LocalizedDisplayName })
                if ($replaceDtNames.Count -eq 0) {
                    Write-Log "Existing app has no deployment type; adding the new set." -Level WARN
                }
            }
        }

        if ($deferredSync) {
            # Connect-CMSite leaves the CM drive current; UNC paths resolve
            # through the CM provider there and Test-Path fails on them.
            $step = "Network content copy ('$NetworkContentPath')"
            Push-Location -LiteralPath $env:SystemRoot
            try {
                Sync-StagedContentToNetwork -LocalContentPath $deferredSync.LocalContentPath -NetworkContentPath $deferredSync.NetworkContentPath -Manifest $deferredSync.Manifest -Exclude $deferredSync.Exclude -NoDefer
                & $verifyContent
            }
            finally { Pop-Location }
        }

        # Requirement rules resolve for every deployment type before any
        # create/replace so a bad spec fails the run without leaving a
        # partial application behind. Rule objects must be built on the CM
        # drive; they survive the later detection-clause drive switch. On a
        # multi-DT manifest the per-entry Requirements are authoritative and
        # the environment JSON is excluded.
        $step = 'Requirement rules'
        foreach ($spec in $dtSpecs) {
            $spec | Add-Member -NotePropertyName RequirementRules -NotePropertyValue @(New-DeploymentTypeRequirementRules -Manifest $spec.RequirementSource -IgnoreEnvironment:$isMultiDt)
        }

        # Clear the incompatible flag before adding replacement user DTs.
        # Preserve an operator's existing setting for compatible system apps.
        if ($cmApp -and -not $allowTaskSequence -and $cmApp.AutoInstall -ne $false) {
            $step = "Set-CMApplication task-sequence eligibility ('$appName')"
            Set-CMApplication -Name $appName -AutoInstall $false -ErrorAction Stop | Out-Null
            Write-Log "Task-sequence install        : disabled (deployment type requires user context or interaction)"
        }

        if (-not $cmApp) {
            Write-Log "Creating ConfigMgr application      : $appName"
            $step = "New-CMApplication ('$appName')"
            $cmAppParams = @{
                Name             = $appName
                Publisher        = $Manifest.Publisher
                SoftwareVersion  = $Manifest.SoftwareVersion
                Description      = $Comment
                AutoInstall      = $allowTaskSequence
                ErrorAction      = 'Stop'
            }
            # Set Software Center display name if provided (omits channel/arch details)
            if ($Manifest.DisplayName) {
                $cmAppParams['LocalizedApplicationName'] = $Manifest.DisplayName
                Write-Log "Software Center name         : $($Manifest.DisplayName)"
            }
            $cmApp = New-CMApplication @cmAppParams

            Write-Log "Application CI_ID            : $($cmApp.CI_ID)"
        }

        # Create every deployment type in spec order: CM assigns priority by
        # creation order and the client installs the first deployment type
        # whose requirements pass, so the most specific variant is listed
        # first and the unconditional fallback last. On a version replace
        # each new deployment type starts under a staging name; the old set
        # is removed and the staged names take the canonical names only
        # after every new deployment type created successfully.
        $stagedRenames = @()
        foreach ($spec in $dtSpecs) {
            $det = $spec.Detection
            $detType = if ($det.Type) { $det.Type } else { 'RegistryKeyValue' }

            $dtName = $spec.DtName
            $dtCreateName = if ($replaceDtNames.Count -gt 0) { "$dtName (staging)" } else { $dtName }
            # Deployment type command lines default to the generated .bat
            # wrappers; manifests may override both (PSADT-wrapped apps point
            # at the toolkit entry, e.g. Invoke-AppDeployToolkit.exe
            # -DeploymentType Install).
            $installCommand = [string]$spec.InstallCommand
            $uninstallCommand = [string]$spec.UninstallCommand
            if ($installCommand -ne 'install.bat') {
                Write-Log "Install command (manifest)   : $installCommand"
            }
            if ($uninstallCommand -ne 'uninstall.bat') {
                Write-Log "Uninstall command (manifest) : $uninstallCommand"
            }

            # The manifest's own timing wins over the caller's parameters: it is
            # the value the operator saved with the profile, and a run that
            # silently used the GUI defaults would misreport install duration
            # and shorten the maintenance-window budget.
            $timing = Resolve-DeploymentTypeTiming -Timing $spec.Timing `
                -DefaultEstimated $EstimatedRuntimeMins -DefaultMaximum $MaximumRuntimeMins `
                -Context ("deployment type '$dtName'")
            if ($timing.Source -eq 'manifest') {
                Write-Log ("Runtime minutes (manifest)   : estimated {0}, maximum {1}" -f $timing.EstimatedRuntimeMins, $timing.MaximumRuntimeMins)
            }

            $dtParams = @{
                ApplicationName           = $appName
                DeploymentTypeName        = $dtCreateName
                ContentLocation           = $spec.ContentLocation
                InstallCommand            = $installCommand
                UninstallCommand          = $uninstallCommand
                InstallationBehaviorType  = 'InstallForSystem'
                LogonRequirementType      = 'WhetherOrNotUserLoggedOn'
                EstimatedRuntimeMins      = $timing.EstimatedRuntimeMins
                MaximumRuntimeMins        = $timing.MaximumRuntimeMins
                ContentFallback           = [bool]$contentOptions.ContentFallback
                SlowNetworkDeploymentMode = [string]$contentOptions.SlowNetworkDeploymentMode
                UserInteractionMode       = 'Hidden'
                ErrorAction               = 'Stop'
            }

            # Manifest field name matches the cmdlet's parameter TYPE
            # (PostExecutionBehavior); the actual parameter name is
            # -RebootBehavior. See Add-CMScriptDeploymentType docs.
            # Default to BasedOnExitCode when the manifest doesn't specify so
            # MSI 3010 "reboot required" exits actually propagate to the CCM
            # client. The cmdlet's own default is NoAction, which silently drops
            # 3010s and breaks install chains that need a reboot between apps.
            if ($spec.PostExecutionBehavior) {
                $dtParams['RebootBehavior'] = $spec.PostExecutionBehavior
            }
            else {
                $dtParams['RebootBehavior'] = 'BasedOnExitCode'
            }

            if ($spec.InstallationBehaviorType) {
                $dtParams['InstallationBehaviorType'] = $spec.InstallationBehaviorType
            }
            if ($spec.LogonRequirementType) {
                $dtParams['LogonRequirementType'] = $spec.LogonRequirementType
            }
            if ($spec.RequireUserInteraction -eq $true) {
                $dtParams['RequireUserInteraction'] = $true
            }

            $detectionTransport = $null
            if ($detType -eq 'Script') {
                # Script-based detection: pass script text, no clause objects needed
                $lang = if ($det.ScriptLanguage) { $det.ScriptLanguage } else { 'PowerShell' }
                $dtParams['ScriptLanguage'] = $lang
                $detectionTransport = Resolve-DetectionScriptTransport -Detection $det -ContentLocation $spec.ContentLocation -SignatureStatus $detectionSignatureStatus
                if ($detectionTransport.Transport -eq 'File') {
                    $dtParams['ScriptFile'] = $detectionTransport.Path
                    Write-Log ("Detection script (file)      : {0}" -f $detectionTransport.Path)
                }
                else {
                    $dtParams['ScriptText'] = $detectionTransport.Text
                }
            }
            else {
                # Clause-based detection: leave CM PSDrive to create clause objects
                # (CM PSDrive context can interfere with parameter binding)
                $step = "New detection clause(s) (type=$detType, dt='$dtName')"
                Set-Location C: -ErrorAction Stop

                if ($detType -eq 'Compound') {
                    $clauses = @()
                    foreach ($c in $det.Clauses) {
                        $clauses += New-SingleDetectionClause -Det $c
                    }
                    $dtParams['AddDetectionClause'] = $clauses

                    $groupSizes = @()
                    if ($det.PSObject.Properties.Name -contains 'GroupSizes' -and $null -ne $det.GroupSizes) {
                        $groupSizes = @($det.GroupSizes | ForEach-Object { [int]$_ })
                    }

                    if ($groupSizes.Count -gt 0) {
                        # (run1 AND ...) OR (run2 AND ...): exactly two contiguous
                        # clause runs. Only the second run is passed to
                        # -GroupDetectionClauses; the cmdlet's left-associative
                        # expression build parenthesizes the first run on its own,
                        # so grouping both runs is impossible (String[] holds one
                        # group) and unnecessary. OR attaches to the first clause
                        # of the second run; clauses inside a run keep AND.
                        if ($groupSizes.Count -ne 2 -or (($groupSizes[0] + $groupSizes[1]) -ne $clauses.Count) -or ($groupSizes -contains 0)) {
                            throw "Detection.GroupSizes must be exactly two non-zero sizes summing to the clause count (got: '$($groupSizes -join ',')' for $($clauses.Count) clauses)."
                        }
                        $secondStart = $groupSizes[0]
                        # A group holds two or more clauses; a one-clause second
                        # run takes the OR connector alone.
                        if ($groupSizes[1] -ge 2) {
                            $dtParams['GroupDetectionClauses'] = @($clauses[$secondStart..($clauses.Count - 1)] | ForEach-Object { $_.Setting.LogicalName })
                        }
                        $dtParams['DetectionClauseConnector'] = @(@{
                            LogicalName = $clauses[$secondStart].Setting.LogicalName
                            Connector   = 'OR'
                        })
                        Write-Log ("Detection expression         : (clauses 1..{0}) OR (clauses {1}..{2})" -f $groupSizes[0], ($secondStart + 1), $clauses.Count)
                    }
                    # OR connector: specify OR for each clause beyond the first
                    # AND is the default and needs no explicit connector
                    elseif ($det.Connector -eq 'Or' -and $clauses.Count -ge 2) {
                        $connectors = @()
                        for ($i = 1; $i -lt $clauses.Count; $i++) {
                            $connectors += @{
                                LogicalName = $clauses[$i].Setting.LogicalName
                                Connector   = 'OR'
                            }
                        }
                        $dtParams['DetectionClauseConnector'] = $connectors
                    }
                }
                else {
                    # Single clause: RegistryKeyValue, RegistryKey, or File
                    $clause = New-SingleDetectionClause -Det $det
                    $dtParams['AddDetectionClause'] = @($clause)
                }

                # Reconnect to CM site for Add-CMScriptDeploymentType
                $step = "Connect-CMSite reconnect (SiteCode=$SiteCode)"
                if (-not (Connect-CMSite -SiteCode $SiteCode)) {
                    throw "ConfigMgr site reconnection failed."
                }
            }

            $requirementRules = @($spec.RequirementRules)
            if ($requirementRules.Count -gt 0) {
                $dtParams['AddRequirement'] = $requirementRules
                Write-Log ("Requirement rules attached   : {0} ('{1}')" -f $requirementRules.Count, $dtName)
            }

            Write-Log ("Deployment type parameters   : {0}" -f (($dtParams.Keys | Sort-Object | ForEach-Object { "{0}='{1}'" -f $_, $dtParams[$_] }) -join ' ')) -Level DEBUG

            Write-Log "Adding Script Deployment Type : $dtCreateName"
            $step = "Add-CMScriptDeploymentType ('$dtCreateName')"
            Add-CMScriptDeploymentType @dtParams | Out-Null

            if ($detectionTransport) {
                $step = "Get-CMDeploymentType detection read-back ('$dtCreateName')"
                Test-StoredDetectionScript -ApplicationName $appName -DeploymentTypeName $dtCreateName `
                    -Transport $detectionTransport -ExpectedThumbprint $detectionSignatureThumbprint
            }

            if ($dtCreateName -ne $dtName) {
                $stagedRenames += [pscustomobject]@{ From = $dtCreateName; To = $dtName }
            }
        }

        foreach ($oldDt in $replaceDtNames) {
            $step = "Remove-CMDeploymentType ('$oldDt')"
            Remove-CMDeploymentType -ApplicationName $appName -DeploymentTypeName $oldDt -Force -ErrorAction Stop
            Write-Log "Removed old deployment type  : $oldDt"
        }
        foreach ($rename in $stagedRenames) {
            $step = "Set-CMDeploymentType rename ('$($rename.From)' -> '$($rename.To)')"
            Set-CMDeploymentType -ApplicationName $appName -DeploymentTypeName $rename.From -NewDeploymentTypeName $rename.To -ErrorAction Stop
            Write-Log "Renamed deployment type      : $($rename.To)"
        }

        if ($existing) {
            $step = "Set-CMApplication version update ('$appName')"
            $setAppParams = @{
                Name            = $appName
                SoftwareVersion = [string]$Manifest.SoftwareVersion
                ErrorAction     = 'Stop'
            }
            if (-not [string]::IsNullOrWhiteSpace($Comment)) { $setAppParams['Description'] = $Comment }
            if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.Publisher)) { $setAppParams['Publisher'] = [string]$Manifest.Publisher }
            Set-CMApplication @setAppParams
            Write-Log "Updated application version  : $($Manifest.SoftwareVersion)"
        }

        $step = "Set-CMApplication icon ('$appName')"
        Set-CMApplicationIconFromManifest -Manifest $Manifest -AppName $appName -NetworkContentPath $NetworkContentPath

        $step = "Remove-CMApplicationRevisionHistory (CI_ID=$($cmApp.CI_ID))"
        Remove-CMApplicationRevisionHistoryByCIId -CI_ID ([UInt32]$cmApp.CI_ID) -KeepLatest 1

        $step = "Get-CMApplication final read ('$appName')"
        $finalCiId = Get-CMApplicationCurrentCIId -Name $appName -Fallback ([UInt32]$cmApp.CI_ID)

        # Optional auto-distribute to a DP group, and optional test-collection
        # deployment after successful distribution. Settings live in
        # AppPackager.preferences.json alongside the GUI. Packagers invoked
        # from the CLI with no prefs file silently skip both steps.
        try {
            $prefsPath = Join-Path $PSScriptRoot '..\AppPackager.preferences.json'
            if (Test-Path -LiteralPath $prefsPath) {
                $prefsRaw = Get-Content -LiteralPath $prefsPath -Raw -Encoding UTF8 -ErrorAction Stop
                if (-not [string]::IsNullOrWhiteSpace($prefsRaw)) {
                    $prefsObj = $prefsRaw | ConvertFrom-Json -ErrorAction Stop
                    $distributionId = $(if ($Manifest.PSObject.Properties['ApplicationId'] -and [string]$Manifest.ApplicationId) { [string]$Manifest.ApplicationId } else { [string](Get-SupersedenceFallbackApplicationId) })
                    $cd = Resolve-ContentDistribution -ContentDistribution $prefsObj.ContentDistribution -Overrides $(if ($prefsObj.PSObject.Properties['DistributionOverrides'] -and $prefsObj.DistributionOverrides) { $prefsObj.DistributionOverrides.Apps } else { $null }) -ApplicationId $distributionId
                    if ($cd -and [bool]$cd.AutoDistribute -and -not [string]::IsNullOrWhiteSpace([string]$cd.DPGroupName)) {
                        $dpGroup = [string]$cd.DPGroupName
                        Write-Log "Distributing content         : DP group '$dpGroup' ($($cd.DpGroupSource))"
                        try {
                            Start-CMContentDistribution -ApplicationName $appName -DistributionPointGroupName $dpGroup -ErrorAction Stop
                            Write-Log "Content distribution         : initiated"
                        } catch {
                            # "already been targeted" is the canonical pattern for a DP group that already holds this app
                            if ($_.Exception.Message -match 'already been targeted|already distributed') {
                                Write-Log "Content distribution         : already targeted (treated as success)"
                            } else {
                                Write-Log "Content distribution failed  : $($_.Exception.Message)" -Level WARN
                            }
                        }

                        # Availability of the test-deployment option is gated in the
                        # GUI (requires auto-distribute + DP group); at runtime the
                        # prefs are taken as-is.
                        $testCollection = if ($null -ne $cd.TestCollectionName) { ([string]$cd.TestCollectionName).Trim() } else { '' }
                        if ($cd.DeployToTestCollection -and -not [string]::IsNullOrWhiteSpace($testCollection)) {
                            try {
                                $isUserCollection = ($cd.PSObject.Properties['TestCollectionIsUser'] -and [bool]$cd.TestCollectionIsUser)
                                $limitingName = if ($isUserCollection) { 'All Users' } else { 'All Systems' }
                                $collection = if ($isUserCollection) { Get-CMUserCollection -Name $testCollection -ErrorAction SilentlyContinue } else { Get-CMDeviceCollection -Name $testCollection -ErrorAction SilentlyContinue }
                                if (-not $collection -and [bool]$cd.CreateTestCollectionIfMissing) {
                                    Write-Log "Creating test collection     : '$testCollection' (direct membership, limited to $limitingName)"
                                    if ($isUserCollection) { New-CMUserCollection -Name $testCollection -LimitingCollectionName $limitingName -ErrorAction Stop | Out-Null }
                                    else { New-CMDeviceCollection -Name $testCollection -LimitingCollectionName $limitingName -ErrorAction Stop | Out-Null }
                                    $collection = if ($isUserCollection) { Get-CMUserCollection -Name $testCollection -ErrorAction SilentlyContinue } else { Get-CMDeviceCollection -Name $testCollection -ErrorAction SilentlyContinue }
                                }
                                if (-not $collection) {
                                    Write-Log "Test deployment skipped      : collection '$testCollection' not found (enable 'Create collection if it does not exist' or create it first)" -Level WARN
                                }
                                else {
                                    Write-Log "Deploying to test collection : '$testCollection' (Available, immediate)"
                                    New-CMApplicationDeployment `
                                        -Name $appName `
                                        -CollectionName $testCollection `
                                        -DeployAction Install `
                                        -DeployPurpose Available `
                                        -AvailableDateTime (Get-Date) `
                                        -ErrorAction Stop | Out-Null
                                    Write-Log "Test deployment              : created"
                                }
                            } catch {
                                if ($_.Exception.Message -match 'already (exists|deployed|been deployed)') {
                                    Write-Log "Test deployment              : already exists (treated as success)"
                                } else {
                                    Write-Log "Test deployment failed       : $($_.Exception.Message)" -Level WARN
                                }
                            }
                        }
                    }
                }
            }
        } catch {
            Write-Log "Could not read prefs for auto-distribute: $($_.Exception.Message)" -Level WARN
        }

        # The supersedence step runs when the application is complete. A failure is reported and never fails the run: the
        # application stays, and the log says "Published, supersedence not applied".
        if ($supersedenceActive) {
            $step = 'Supersedence step'
            [void](Invoke-SupersedenceStepAndLog -ApplicationName $appName -Version ([string]$Manifest.SoftwareVersion) -Plan $supersedencePlan -Vendor $supersedenceVendor)
        }

        Write-Log ""
        Write-Log "Created ConfigMgr application : $appName"

        return $finalCiId
    }
    catch {
        Write-LogErrorRecord -ErrorRecord $_ -Context ("New-MECMApplicationFromManifest failed during step: {0}" -f $step)
        throw
    }
    finally {
        Set-Location $orig -ErrorAction SilentlyContinue
    }
}

# ---------------------------------------------------------------------------
# Intune Win32 content prep
# ---------------------------------------------------------------------------

function Install-IntuneWinAppUtil {
    <#
    .SYNOPSIS
        Downloads IntuneWinAppUtil.exe into a local tool folder.

    .DESCRIPTION
        Fetches the Microsoft Win32 Content Prep Tool from its official
        GitHub repository and verifies the Authenticode signature is Valid
        and Microsoft-signed before the file lands at its final path. A
        download that fails verification is deleted and the function
        throws. The tool is downloaded per workstation on first use and is
        never redistributed with AppPackager.

    .OUTPUTS
        [string] Full path to the verified IntuneWinAppUtil.exe.
    #>
    param(
        [Parameter(Mandatory)][string]$DestinationFolder,
        [string]$DownloadUrl = 'https://github.com/microsoft/Microsoft-Win32-Content-Prep-Tool/raw/master/IntuneWinAppUtil.exe'
    )

    Initialize-Folder -Path $DestinationFolder
    $target = Join-Path $DestinationFolder 'IntuneWinAppUtil.exe'
    $temp   = Join-Path $DestinationFolder ('IntuneWinAppUtil.' + [Guid]::NewGuid().ToString('N') + '.tmp')

    try {
        Invoke-DownloadWithRetry -Url $DownloadUrl -OutFile $temp

        # The signer name must equal Microsoft Corporation. A name that only contains it does not pass.
        $sig = Get-AuthenticodeSignature -LiteralPath $temp
        if ($sig.Status -ne 'Valid') {
            throw ("IntuneWinAppUtil.exe download signature status is '{0}', expected 'Valid'; file discarded." -f $sig.Status)
        }
        $subject = if ($sig.SignerCertificate) { [string]$sig.SignerCertificate.Subject } else { '' }
        if ($subject -notmatch '(?:^|,\s*)O="?Microsoft Corporation"?(?:,|$)') {
            throw ("IntuneWinAppUtil.exe download signer is '{0}', expected a Microsoft Corporation certificate; file discarded." -f $subject)
        }

        Move-Item -LiteralPath $temp -Destination $target -Force
        Write-Log ("IntuneWinAppUtil.exe verified and installed: {0}" -f $target)
        return $target
    }
    finally {
        if (Test-Path -LiteralPath $temp) {
            Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
        }
    }
}

function New-IntuneWinPackage {
    <#
    .SYNOPSIS
        Produces a .intunewin file from a staged content folder.

    .DESCRIPTION
        Runs the Microsoft Win32 Content Prep Tool against ContentFolder
        with SetupFile as the setup reference. The tool writes
        <setup-basename>.intunewin into OutputFolder; when OutputName is
        given the file is renamed to it. OutputFolder must not be the
        content folder itself: stage-manifest hash verification treats any
        file added to staged or network content as an integrity failure.

    .OUTPUTS
        [pscustomobject] IntuneWinPath, SizeBytes, Sha256, ToolExitCode,
        DurationSec.
    #>
    param(
        [Parameter(Mandatory)][string]$ToolPath,
        [Parameter(Mandatory)][string]$ContentFolder,
        [Parameter(Mandatory)][string]$SetupFile,
        [Parameter(Mandatory)][string]$OutputFolder,
        [string]$OutputName = '',
        [int]$TimeoutSec = 900
    )

    if (-not (Test-Path -LiteralPath $ToolPath)) {
        throw "IntuneWinAppUtil.exe not found: $ToolPath"
    }
    if (-not (Test-Path -LiteralPath $ContentFolder)) {
        throw "Content folder not found: $ContentFolder"
    }
    $setupPath = Join-Path $ContentFolder $SetupFile
    if (-not (Test-Path -LiteralPath $setupPath)) {
        throw "Setup file not found in content folder: $setupPath"
    }
    $contentFull = (Resolve-Path -LiteralPath $ContentFolder).ProviderPath.TrimEnd('\')
    Initialize-Folder -Path $OutputFolder
    $outputFull = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath.TrimEnd('\')
    if ($outputFull -ieq $contentFull) {
        throw "OutputFolder must differ from ContentFolder; a .intunewin inside the content folder fails stage hash verification."
    }

    $expected = Join-Path $outputFull ([IO.Path]::GetFileNameWithoutExtension($SetupFile) + '.intunewin')

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName  = $ToolPath
    # -q answers the tool's overwrite prompt; without it a pre-existing
    # output file stalls the run waiting for console input.
    $psi.Arguments = ('-c "{0}" -s "{1}" -o "{2}" -q' -f $contentFull, $setupPath, $outputFull)
    $psi.UseShellExecute        = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError  = $true
    $psi.CreateNoWindow         = $true

    # The tool runs under the admin token, so the file is checked again right before it starts. A path that the operator supplied
    # is refused and left in place.
    [void](Assert-InstallerTrust -Path $ToolPath -ExpectedSigner 'Microsoft Corporation' -RequireSigned -Quiet -NoRemove)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $proc = [System.Diagnostics.Process]::Start($psi)
    # Cancel and closing the window stop the registered children by process id, so the tool does not outlive the run.
    Register-RunChild -Process $proc
    try {
        $stdOutTask = $proc.StandardOutput.ReadToEndAsync()
        $stdErrTask = $proc.StandardError.ReadToEndAsync()
        $waited = Wait-RunChild -Process $proc -TimeoutSeconds $TimeoutSec
        if ($waited -eq 'Cancelled') { throw (New-Object System.OperationCanceledException 'The run was cancelled.') }
        if ($waited -eq 'TimedOut') {
            # The tool starts child processes of its own; the whole tree ends with it.
            Stop-ProcessTreeById -ProcessId $proc.Id
            throw ("IntuneWinAppUtil.exe did not finish within {0}s; process terminated." -f $TimeoutSec)
        }
        $sw.Stop()
        $exitCode = $proc.ExitCode
        $stdOut = [string]$stdOutTask.Result
        $stdErr = [string]$stdErrTask.Result
    }
    finally {
        try { Unregister-RunChild -ProcessId $proc.Id } catch { <# The process id is read once for the registry. #> $null = $_ }
        $proc.Dispose()
    }

    if ($exitCode -ne 0) {
        $tail = @((($stdErr, $stdOut) -join "`n") -split "`r?`n" | Where-Object { $_ } | Select-Object -Last 5) -join ' | '
        throw ("IntuneWinAppUtil.exe exit code {0}: {1}" -f $exitCode, $tail)
    }
    if (-not (Test-Path -LiteralPath $expected)) {
        throw ("IntuneWinAppUtil.exe reported success but the output file is missing: {0}" -f $expected)
    }

    $final = $expected
    if (-not [string]::IsNullOrWhiteSpace($OutputName)) {
        $final = Join-Path $outputFull $OutputName
        Move-Item -LiteralPath $expected -Destination $final -Force
    }

    $item = Get-Item -LiteralPath $final
    return [pscustomobject]@{
        IntuneWinPath = [string]$item.FullName
        SizeBytes     = [long]$item.Length
        Sha256        = (Get-FileHash -LiteralPath $final -Algorithm SHA256).Hash
        ToolExitCode  = [int]$exitCode
        DurationSec   = [int]$sw.Elapsed.TotalSeconds
    }
}

# ---------------------------------------------------------------------------
# Packager preferences
# ---------------------------------------------------------------------------

function Get-PackagerRunOptions {
    <#
    .SYNOPSIS
        Reads the values of this run from APP_PACKAGER_RUN_OPTIONS, or returns $null.

    .DESCRIPTION
        The review before staging sets them for one Stage run: Preferences holds the
        top-level keys of packager-preferences.json that the run changes, and Files maps
        the name of a packager settings file to the path of the copy that this run reads.
        Nothing in the saved files changes.
    #>
    $text = [string]$env:APP_PACKAGER_RUN_OPTIONS
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    try { return ($text | ConvertFrom-Json -ErrorAction Stop) }
    catch {
        Write-Log "APP_PACKAGER_RUN_OPTIONS is not valid JSON and is ignored: $($_.Exception.Message)" -Level WARN
        return $null
    }
}

function Resolve-PackagerRunFile {
    <#
    .SYNOPSIS
        Returns the path of a packager settings file for this run.

    .DESCRIPTION
        Returns the copy that the review before staging made for this run, when there is
        one, otherwise the saved file given as Default.
    #>
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Default
    )
    $run = Get-PackagerRunOptions
    if ($run -and $run.PSObject.Properties['Files'] -and $run.Files -and $run.Files.PSObject.Properties[$Name]) {
        $path = [string]$run.Files.$Name
        if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) {
            Write-Log "Using the values of this run for $Name"
            return $path
        }
    }
    return $Default
}

function Get-PackagerPreferences {
    <#
    .SYNOPSIS
        Reads packager-preferences.json from the Packagers folder.

    .DESCRIPTION
        The keys that the review before staging changed for this run
        (APP_PACKAGER_RUN_OPTIONS) replace the saved ones in the returned object.
    #>
    $prefsPath = Join-Path $PSScriptRoot "packager-preferences.json"
    $prefs = $null
    if (-not (Test-Path -LiteralPath $prefsPath)) {
        Write-Log "Preferences file not found: $prefsPath" -Level WARN
    }
    else {
        $json = Get-Content -LiteralPath $prefsPath -Raw -Encoding UTF8 -ErrorAction Stop
        $prefs = ($json | ConvertFrom-Json)
    }
    $run = Get-PackagerRunOptions
    if ($run -and $run.PSObject.Properties['Preferences'] -and $run.Preferences) {
        if ($null -eq $prefs) { $prefs = [pscustomobject]@{} }
        foreach ($property in $run.Preferences.PSObject.Properties) {
            $prefs | Add-Member -NotePropertyName $property.Name -NotePropertyValue $property.Value -Force
        }
    }
    return $prefs
}

function Get-LocalSourceFolder {
    <#
    .SYNOPSIS
        Returns the local source folder for a packager: the override when
        given, otherwise the folder saved in packager preferences, or ''.
    #>
    param(
        [Parameter(Mandatory)][string]$PackagerName,
        [string]$Override
    )

    if (-not [string]::IsNullOrWhiteSpace($Override)) { return $Override }
    $prefs = Get-PackagerPreferences
    if ($prefs -and $prefs.PSObject.Properties['LocalSourceFolders'] -and $prefs.LocalSourceFolders -and
        $prefs.LocalSourceFolders.PSObject.Properties[$PackagerName]) {
        return [string]$prefs.LocalSourceFolders.$PackagerName
    }
    return ''
}

function Get-InstallerFileVersion {
    <#
    .SYNOPSIS
        The version a dropped installer carries: the ProductVersion property of an
        MSI file, the FileVersion of any other file, or '' when it has none.
    #>
    param([Parameter(Mandatory)][string]$Path)

    if ([System.IO.Path]::GetExtension($Path) -eq '.msi') {
        try { return [string](Get-MsiPropertyMap -MsiPath $Path)['ProductVersion'] }
        catch { return '' }
    }
    return [string][System.Diagnostics.FileVersionInfo]::GetVersionInfo($Path).FileVersion
}

function Resolve-LocalSourceInstaller {
    <#
    .SYNOPSIS
        Returns the highest-version installer matching a file pattern in a
        hybrid packager's local source folder.

    .DESCRIPTION
        A packager whose installer cannot be downloaded by script (a vendor
        sign-in or a bot protection) takes it from a folder the operator fills,
        chosen in Options or at the Stage prompt. Vendors reuse one file name
        across releases, so the file version decides, not the download time
        (the ProductVersion for an MSI file). Throws when no folder is set,
        the folder is missing, or it holds no matching installer; -Hint says
        what the folder must hold and ends every one of those messages.
    #>
    param(
        [Parameter(Mandatory)][string]$PackagerName,
        [Parameter(Mandatory)][string]$Filter,
        [string[]]$Exclude = @(),
        [string]$Override,
        [string]$Hint = ''
    )

    $folder = Get-LocalSourceFolder -PackagerName $PackagerName -Override $Override
    # Every refusal names what the folder must hold, so the operator knows what to put there.
    $what = if ([string]::IsNullOrWhiteSpace($Hint)) { '' } else { " $Hint" }

    if ([string]::IsNullOrWhiteSpace($folder)) {
        throw "No installer source folder is set for $PackagerName. Choose one in Options > Applications > Local Installer Sources, or run Stage from the app to be prompted.$what"
    }
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
        throw "Installer source folder for $PackagerName not found: $folder.$what"
    }

    # -Filter also matches 8.3 short names, so the name is checked again with -like.
    $candidates = @(Get-ChildItem -LiteralPath $folder -Filter $Filter -File -ErrorAction SilentlyContinue |
        Where-Object { $name = $_.Name; $name -like $Filter -and -not @($Exclude | Where-Object { $name -like $_ }) })
    if ($candidates.Count -eq 0) {
        $zipNote = ''
        if (@(Get-ChildItem -LiteralPath $folder -Filter '*.zip' -File -ErrorAction SilentlyContinue).Count -gt 0) {
            $zipNote = ' The folder holds a .zip file. Unzip it and keep the installer in the folder itself; a .zip is not read.'
        }
        throw "No installer matching '$Filter' found in $folder.$what$zipNote"
    }

    Import-SupersedenceTitleRule
    $ranked = foreach ($c in $candidates) {
        # A file that the signature rule refuses (a changed file, a revoked or distrusted chain) is skipped and stays in the
        # folder. A file with a valid signature ranks before an unsigned one, because the version field is set by the file author.
        $trust = $null
        try { $trust = Assert-InstallerTrust -Path $c.FullName -Quiet -NoRemove }
        catch {
            Write-Log ("The file {0} in the installer source folder is refused: {1}" -f $c.Name, $_.Exception.Message) -Level WARN
            continue
        }
        # The version may carry a build label after the number ("10.0.1 (WinBuild...)"); the numbers rank the files.
        $key = Get-VersionOrderKey -Version (Get-InstallerFileVersion -Path $c.FullName) -NumbersOnly
        [pscustomobject]@{ File = $c; Version = $key; Signed = [int]($trust.Status -eq 'Valid') }
    }
    if (@($ranked).Count -eq 0) { throw "No installer matching '$Filter' in $folder passes the signature check.$what" }
    $best = $ranked | Sort-Object -Property @{ Expression = 'Signed'; Descending = $true }, @{ Expression = 'Version'; Descending = $true }, @{ Expression = { $_.File.LastWriteTimeUtc }; Descending = $true } |
        Select-Object -First 1
    return $best.File.FullName
}

# ---------------------------------------------------------------------------
# ODT config XML generation
# ---------------------------------------------------------------------------

function ConvertTo-XmlAttributeValue {
    param([AllowNull()][object]$Value)

    if ($null -eq $Value) { return '' }
    return [System.Security.SecurityElement]::Escape([string]$Value)
}

function Get-OdtGeneratedOption {
    <#
    .SYNOPSIS
        The generated-configuration values of the Microsoft 365 packagers, from the
        M365Options object of the packager preferences, as a hashtable that splats
        into New-OdtConfigXml. A missing object or value keeps the packager default.
    #>
    param([AllowNull()]$Preferences)

    $options = @{
        Languages               = @('en-us')
        OfficeMgmtCom           = $true
        UpdatesEnabled          = $true
        ForceAppShutdown        = $true
        RemoveMsi               = $true
        MigrateArch             = $false
        SharedComputerLicensing = $false
        DeviceBasedLicensing    = $false
    }
    if ($Preferences -and $Preferences.PSObject.Properties['M365Options'] -and $Preferences.M365Options) {
        $stored = $Preferences.M365Options
        foreach ($name in @('OfficeMgmtCom', 'UpdatesEnabled', 'ForceAppShutdown', 'RemoveMsi', 'MigrateArch', 'SharedComputerLicensing', 'DeviceBasedLicensing')) {
            if ($stored.PSObject.Properties[$name] -and $null -ne $stored.$name) { $options[$name] = [bool]$stored.$name }
        }
        if ($stored.PSObject.Properties['Languages'] -and $null -ne $stored.Languages) {
            $codes = @($stored.Languages | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ -match '^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){1,2}$' })
            if ($codes.Count -gt 0) { $options.Languages = $codes }
        }
    }
    return $options
}

function ConvertFrom-OdtConfigText {
    # Reads a configuration.xml text into an XmlDocument. A DOCTYPE and external entities are refused.
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)

    $clean = $Text.TrimStart([char]0xFEFF)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($clean)), $settings)
    try {
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.PreserveWhitespace = $false
        $document.Load($reader)
        return $document
    }
    finally { $reader.Dispose() }
}

function Test-OdtConfigurationXml {
    <#
    .SYNOPSIS
        Checks a configuration.xml for the Microsoft 365 packagers: well-formed XML, a
        Configuration root, and an Add element with at least one Product that has an ID.

    .OUTPUTS
        Valid, Errors (what stops the import), Notes (what the packager changes) and
        ProductIds.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)

    $errors = New-Object System.Collections.Generic.List[string]
    $notes = New-Object System.Collections.Generic.List[string]
    $productIds = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Text)) {
        $errors.Add('The file is empty.')
        return [pscustomobject]@{ Valid = $false; Errors = $errors.ToArray(); Notes = @(); ProductIds = @() }
    }

    $document = $null
    try { $document = ConvertFrom-OdtConfigText -Text $Text }
    catch { $errors.Add('The file is not well-formed XML: ' + $_.Exception.Message) }

    if ($document) {
        $root = $document.DocumentElement
        if ($root.LocalName -cne 'Configuration') { $errors.Add(("The root element is '{0}'. An Office Deployment Tool configuration has the root element Configuration." -f $root.LocalName)) }
        else {
            $add = @($root.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Add' }) | Select-Object -First 1
            if (-not $add) { $errors.Add('The file has no Add element. The packager needs an Add element with at least one Product.') }
            else {
                $products = @($add.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Product' })
                if ($products.Count -eq 0) { $errors.Add('The Add element has no Product element.') }
                foreach ($product in $products) {
                    $id = $product.GetAttribute('ID')
                    if ([string]::IsNullOrWhiteSpace($id)) { $errors.Add('A Product element has no ID attribute.') } else { $productIds.Add($id) }
                }
                $channel = $add.GetAttribute('Channel')
                if ($channel -and $channel -notin @('MonthlyEnterprise', 'Current')) {
                    $notes.Add(("Channel '{0}' is not supported by the packagers. They use the channel from Options." -f $channel))
                }
                $notes.Add('OfficeClientEdition, Version and SourcePath are set by the packager.')
                $notes.Add('Every Microsoft 365 Apps, Project and Visio package uses this file with its Product elements, so list the products that you want in the file.')
                $display = @($root.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Display' }) | Select-Object -First 1
                if (-not $display -or $display.GetAttribute('Level') -cne 'None' -or $display.GetAttribute('AcceptEULA') -cne 'TRUE') {
                    $notes.Add('Display is set to Level None and AcceptEULA TRUE, so that the install is silent.')
                }
            }
        }
    }
    return [pscustomobject]@{ Valid = ($errors.Count -eq 0); Errors = $errors.ToArray(); Notes = $notes.ToArray(); ProductIds = $productIds.ToArray() }
}

function Get-OdtUserConfigInfo {
    <#
    .SYNOPSIS
        The channel and the deploy mode that an imported configuration.xml selects.
        Channel is MonthlyEnterprise or Current, or empty when the file names no
        supported channel. DeployMode is Managed when the Add element has a
        SourcePath and Online when it has none, which is how the Office
        customization tool describes a local source and the CDN.
    #>
    param([Parameter(Mandatory)][string]$Text)

    $document = ConvertFrom-OdtConfigText -Text $Text
    $add = @($document.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Add' }) | Select-Object -First 1
    $channel = ''
    $mode = 'Online'
    if ($add) {
        $value = $add.GetAttribute('Channel')
        if ($value -in @('MonthlyEnterprise', 'Current')) { $channel = $value }
        if ($add.GetAttribute('SourcePath')) { $mode = 'Managed' }
    }
    return [pscustomobject]@{ Channel = $channel; DeployMode = $mode }
}

function Get-OdtUserConfigPath {
    <#
    .SYNOPSIS
        The path of the configuration.xml that Options imported, or '' when the packagers
        generate the configuration. Throws when the preference selects the file and
        the file is gone.
    #>
    param([AllowNull()]$Preferences)

    if (-not $Preferences -or -not $Preferences.PSObject.Properties['M365UseCustomConfig'] -or -not [bool]$Preferences.M365UseCustomConfig) { return '' }
    $path = [string]$Preferences.M365CustomConfigPath
    if ([string]::IsNullOrWhiteSpace($path) -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw 'Options selects your own configuration.xml for Microsoft 365, and the stored file is missing. Import it again in Options, Applications, Microsoft 365 Apps.'
    }
    return $path
}

function ConvertTo-OdtUserConfigXml {
    <#
    .SYNOPSIS
        Turns an imported configuration.xml into the install or download XML of one
        packager. The packager sets OfficeClientEdition, Version and SourcePath and a
        silent Display; every other element and attribute of the file stays.

    .PARAMETER Channel
        The channel to write when the file names none that is supported.
    #>
    param(
        [Parameter(Mandatory)][string]$Text,
        [Parameter(Mandatory)][string]$OfficeClientEdition,
        [string]$Version,
        [string]$SourcePath,
        [ValidateSet('MonthlyEnterprise', 'Current')][string]$Channel = 'MonthlyEnterprise'
    )

    $check = Test-OdtConfigurationXml -Text $Text
    if (-not $check.Valid) { throw ('The imported configuration.xml is not usable: ' + ($check.Errors -join ' ')) }
    $document = ConvertFrom-OdtConfigText -Text $Text
    $root = $document.DocumentElement
    $add = @($root.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Add' }) | Select-Object -First 1

    $add.SetAttribute('OfficeClientEdition', $OfficeClientEdition)
    if ($add.GetAttribute('Channel') -notin @('MonthlyEnterprise', 'Current')) { $add.SetAttribute('Channel', $Channel) }
    if ($Version -and $Version -ne 'Latest') { $add.SetAttribute('Version', $Version) } else { [void]$add.RemoveAttribute('Version') }
    if ($SourcePath) { $add.SetAttribute('SourcePath', $SourcePath) } else { [void]$add.RemoveAttribute('SourcePath') }

    $display = @($root.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.LocalName -ceq 'Display' }) | Select-Object -First 1
    if (-not $display) { $display = $document.CreateElement('Display'); [void]$root.AppendChild($display) }
    $display.SetAttribute('Level', 'None')
    $display.SetAttribute('AcceptEULA', 'TRUE')

    $writerSettings = New-Object System.Xml.XmlWriterSettings
    $writerSettings.OmitXmlDeclaration = $true
    $writerSettings.Indent = $true
    $writerSettings.IndentChars = '  '
    $writerSettings.NewLineChars = "`r`n"
    $writerSettings.NewLineHandling = [System.Xml.NewLineHandling]::Replace
    $builder = New-Object System.Text.StringBuilder
    $writer = [System.Xml.XmlWriter]::Create($builder, $writerSettings)
    try { $document.Save($writer) } finally { $writer.Dispose() }

    # The packagers write the file as ASCII, so characters above U+007F leave as numeric character references.
    $xml = $builder.ToString()
    $ascii = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $xml.Length; $i++) {
        $c = $xml[$i]
        if ([int]$c -lt 128) { [void]$ascii.Append($c) }
        elseif ([char]::IsHighSurrogate($c) -and ($i + 1) -lt $xml.Length) { [void]$ascii.AppendFormat('&#x{0:X};', [char]::ConvertToUtf32($c, $xml[$i + 1])); $i++ }
        else { [void]$ascii.AppendFormat('&#x{0:X};', [int]$c) }
    }
    return $ascii.ToString()
}

function New-OdtConfigXml {
    <#
    .SYNOPSIS
        Generates a full ODT configuration XML string for download or install.

    .DESCRIPTION
        Builds the XML of the Microsoft 365 packagers from the product list, the
        excluded apps and the install behavior values. With UserConfigPath, the
        XML comes from the configuration.xml that Options imported, and the
        packager sets only the edition, the version and the source path.

    .PARAMETER OfficeClientEdition
        Architecture: "32" or "64".

    .PARAMETER Version
        Full M365 version string (for example "16.0.19127.20532").

    .PARAMETER ProductIds
        Array of product IDs (for example @('O365ProPlusRetail') or
        @('O365ProPlusRetail', 'VisioProRetail')).

    .PARAMETER SourcePath
        SourcePath attribute for the Add element. For download: local content
        folder path. For install: ".".

    .PARAMETER Channel
        ODT channel name. Valid values: MonthlyEnterprise, Current.
        Default: MonthlyEnterprise.

    .PARAMETER CompanyName
        Value for the AppSettings Company name. Omit or pass empty to skip
        the AppSettings block entirely.

    .PARAMETER Languages
        Language IDs of each product. The first language sets the shell UI language.

    .PARAMETER MigrateArch
        Writes MigrateArch="TRUE", which changes an installed Office to OfficeClientEdition.
        The ODT default is off.

    .PARAMETER SharedComputerLicensing
        Writes the SharedComputerLicensing property with the value 1. The ODT default is 0.
    #>
    param(
        [Parameter(Mandatory)][string]$OfficeClientEdition,
        [string]$Version,
        [Parameter(Mandatory)][string[]]$ProductIds,
        [string]$SourcePath,
        [ValidateSet('MonthlyEnterprise','Current')]
        [string]$Channel = 'MonthlyEnterprise',
        [string]$CompanyName,
        # ExcludeApp IDs per product (e.g. 'Groove','Lync','Teams'). Pass @() to include everything.
        [string[]]$ExcludeApps = @('Groove','Lync','OneDrive','Teams'),
        [string[]]$Languages = @('en-us'),
        [bool]$OfficeMgmtCom = $true,
        [bool]$UpdatesEnabled = $true,
        [bool]$ForceAppShutdown = $true,
        [bool]$RemoveMsi = $true,
        [bool]$MigrateArch = $false,
        [bool]$SharedComputerLicensing = $false,
        [bool]$DeviceBasedLicensing = $false,
        [string]$UserConfigPath = ''
    )

    if ($UserConfigPath) {
        $userText = [System.IO.File]::ReadAllText($UserConfigPath, [System.Text.Encoding]::UTF8)
        return (ConvertTo-OdtUserConfigXml -Text $userText -OfficeClientEdition $OfficeClientEdition -Version $Version -SourcePath $SourcePath -Channel $Channel)
    }

    $addAttrs = @()
    if ($SourcePath) {
        $addAttrs += 'SourcePath="{0}"' -f (ConvertTo-XmlAttributeValue $SourcePath)
    }
    $addAttrs += 'OfficeClientEdition="{0}"' -f (ConvertTo-XmlAttributeValue $OfficeClientEdition)
    $addAttrs += 'Channel="{0}"' -f (ConvertTo-XmlAttributeValue $Channel)
    if ($OfficeMgmtCom) { $addAttrs += 'OfficeMgmtCOM="TRUE"' }
    if ($Version -and $Version -ne 'Latest') {
        $addAttrs += 'Version="{0}"' -f (ConvertTo-XmlAttributeValue $Version)
    }
    if ($MigrateArch) { $addAttrs += 'MigrateArch="TRUE"' }

    $languageIds = @($Languages | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($languageIds.Count -eq 0) { $languageIds = @('en-us') }

    $lines = @('<Configuration>')
    $lines += '  <Add {0}>' -f ($addAttrs -join ' ')

    foreach ($prodId in $ProductIds) {
        $lines += '    <Product ID="{0}">' -f (ConvertTo-XmlAttributeValue $prodId)
        foreach ($languageId in $languageIds) { $lines += '      <Language ID="{0}" />' -f (ConvertTo-XmlAttributeValue $languageId) }
        foreach ($appId in $ExcludeApps) {
            if (-not [string]::IsNullOrWhiteSpace($appId)) {
                $lines += '      <ExcludeApp ID="{0}" />' -f (ConvertTo-XmlAttributeValue $appId)
            }
        }
        $lines += '    </Product>'
    }

    $lines += '  </Add>'
    if ($SharedComputerLicensing) { $lines += '  <Property Name="SharedComputerLicensing" Value="1" />' }
    if ($ForceAppShutdown) { $lines += '  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />' }
    if ($DeviceBasedLicensing) { $lines += '  <Property Name="DeviceBasedLicensing" Value="1" />' }
    $lines += '  <Updates Enabled="{0}" />' -f $(if ($UpdatesEnabled) { 'TRUE' } else { 'FALSE' })
    if ($RemoveMsi) { $lines += '  <RemoveMSI />' }
    if ($CompanyName) {
        $lines += '  <AppSettings>'
        $lines += '    <Setup Name="Company" Value="{0}" />' -f (ConvertTo-XmlAttributeValue $CompanyName)
        $lines += '  </AppSettings>'
    }
    $lines += '  <Display Level="None" AcceptEULA="TRUE" />'
    $lines += '  <Logging Level="Standard" Path="%programdata%\Appdeploy\Office2016" />'
    $lines += '</Configuration>'

    return ($lines -join "`r`n")
}

# ---------------------------------------------------------------------------
# Java vendor release helpers
# ---------------------------------------------------------------------------

function Get-LatestTemurinRelease {
    <#
    .SYNOPSIS
        Queries the Eclipse Adoptium API for the latest Temurin release.
    .DESCRIPTION
        Returns a hashtable with Version, DownloadUrl, and FileName for the
        latest Temurin JRE or JDK MSI installer. The -LTS suffix is stripped
        from the version string.
    .PARAMETER FeatureVersion
        Major Java version (8, 11, 17, 21, 25).
    .PARAMETER ImageType
        'jre' or 'jdk'.
    .PARAMETER Architecture
        'x64' or 'x86'. Defaults to 'x64'.
    .PARAMETER Quiet
        Suppress log output (for GetLatestVersionOnly mode).
    #>
    param(
        [Parameter(Mandatory)][int]$FeatureVersion,
        [Parameter(Mandatory)][ValidateSet('jre','jdk')][string]$ImageType,
        [ValidateSet('x64','x86')][string]$Architecture = 'x64',
        [switch]$Quiet
    )

    $apiUrl = "https://api.adoptium.net/v3/assets/latest/$FeatureVersion/hotspot?architecture=$Architecture&image_type=$ImageType&os=windows"
    Write-Log "Adoptium API URL             : $apiUrl" -Quiet:$Quiet

    try {
        $json = (& Invoke-QueryCurl -L --fail --silent --show-error $apiUrl) -join ''
        if ($LASTEXITCODE -ne 0) { throw "Failed to query Adoptium API." }

        $data = ConvertFrom-Json $json

        $asset = $data | Where-Object { $_.binary.installer.name -match '\.msi$' } | Select-Object -First 1
        if (-not $asset) { throw "No MSI installer found for Temurin $ImageType $FeatureVersion ($Architecture)." }

        $downloadUrl = $asset.binary.installer.link
        $fileName    = $asset.binary.installer.name
        $rawVersion  = $asset.version.semver
        # The API publishes the SHA-256 of the installer; the download is checked against it.
        Register-DownloadDigest -Url $downloadUrl -Digest ([string]$asset.binary.installer.checksum)

        if ([string]::IsNullOrWhiteSpace($rawVersion)) { throw "version.semver is empty in Adoptium API response." }

        $version = $rawVersion -replace '[\.\-]\d*\.?LTS$', ''

        Write-Log ("Temurin {0} {1} version      : {2}" -f $ImageType, $FeatureVersion, $version) -Quiet:$Quiet

        return @{
            Version     = $version
            DownloadUrl = $downloadUrl
            FileName    = $fileName
        }
    }
    catch {
        Write-Log ("Failed to get Temurin release: {0}" -f $_.Exception.Message) -Level ERROR
        return $null
    }
}


function Get-LatestCorrettoRelease {
    <#
    .SYNOPSIS
        Queries the GitHub API for the latest Amazon Corretto JDK release.
    .DESCRIPTION
        Returns a hashtable with Version (4-part normalized), DownloadUrl, and
        FileName. Corretto uses 5-part versioning; the 5th part (Corretto patch)
        is stripped to produce a 4-part version compatible with the GUI regex
        and the .NET [version] type.
    .PARAMETER FeatureVersion
        Major Java version (8, 11, 17, 21, 25).
    .PARAMETER Architecture
        'x64' or 'x86'. Defaults to 'x64'.
    .PARAMETER Quiet
        Suppress log output (for GetLatestVersionOnly mode).
    #>
    param(
        [Parameter(Mandatory)][int]$FeatureVersion,
        [ValidateSet('x64','x86')][string]$Architecture = 'x64',
        [switch]$Quiet
    )

    $apiUrl = "https://api.github.com/repos/corretto/corretto-$FeatureVersion/releases/latest"
    Write-Log "Corretto GitHub API URL      : $apiUrl" -Quiet:$Quiet

    try {
        $json = (& Invoke-QueryCurl -L --fail --silent --show-error -A "PowerShell" @(Get-GitHubApiCurlArgs) $apiUrl) -join ''
        if ($LASTEXITCODE -ne 0) { throw "Failed to query Corretto GitHub API." }

        $release = ConvertFrom-Json $json

        $tagVersion = $release.tag_name
        if ([string]::IsNullOrWhiteSpace($tagVersion)) { throw "tag_name is empty in Corretto release response." }

        # Construct MSI filename from known pattern
        # v8: amazon-corretto-{TAG}-windows-{ARCH}-jdk.msi
        # v11+: amazon-corretto-{TAG}-windows-{ARCH}.msi
        if ($FeatureVersion -le 8) {
            $fileName = "amazon-corretto-$tagVersion-windows-$Architecture-jdk.msi"
        }
        else {
            $fileName = "amazon-corretto-$tagVersion-windows-$Architecture.msi"
        }
        $downloadUrl = "https://corretto.aws/downloads/resources/$tagVersion/$fileName"
        if (-not $Quiet) {
            # Amazon publishes the SHA-256 of the newest installer at latest_sha256/. It is the digest of this download only
            # when the newest-installer link points at the file that this run downloads; otherwise the check is skipped.
            $published = ''
            try {
                $latestName = "amazon-corretto-$FeatureVersion-$Architecture-windows-jdk.msi"
                $target = (& Invoke-QueryCurl -s --max-time 30 -o NUL -w '%{redirect_url}' "https://corretto.aws/downloads/latest/$latestName") -join ''
                if ($target.Trim() -ieq $downloadUrl) {
                    $sumText = (& Invoke-QueryCurl -L --fail --silent --show-error --max-time 30 "https://corretto.aws/downloads/latest_sha256/$latestName") -join ' '
                    if ($LASTEXITCODE -eq 0 -and $sumText.Trim() -match '^(?<h>[0-9A-Fa-f]{64})\b') { $published = $Matches['h'] }
                }
            }
            catch { $published = '' }
            Register-DownloadDigest -Url $downloadUrl -Digest $published
        }
        # Normalize 5-part version to 4 parts (strip Corretto patch)
        $parts = $tagVersion -split '\.'
        if ($parts.Count -ge 5) {
            $version = ($parts[0..3] -join '.')
        }
        else {
            $version = $tagVersion
        }

        Write-Log ("Corretto {0} raw version     : {1}" -f $FeatureVersion, $tagVersion) -Quiet:$Quiet
        Write-Log ("Corretto {0} normalized      : {1}" -f $FeatureVersion, $version) -Quiet:$Quiet

        return @{
            Version     = $version
            DownloadUrl = $downloadUrl
            FileName    = $fileName
        }
    }
    catch {
        Write-Log ("Failed to get Corretto release: {0}" -f $_.Exception.Message) -Level ERROR
        return $null
    }
}

# ---------------------------------------------------------------------------
# Per-site data
# ---------------------------------------------------------------------------
# The data of one ConfigMgr site is kept in <data root>\sites\<SITE>, the layout of
# docs\reference\site-data-contract.md in the suite repository (Get-SuiteSiteFolder).
# The process works in one site: the start script sets APP_PACKAGER_SITE after it has
# resolved the site and checked the migration. Without that value every function here
# answers with the single-site layout, so a packager that runs alone is unchanged.
# Global data (history, CVE cache, logs, per-application options) never moves.
# The preferences file keeps a copy of the active site's values for readers that run
# outside this process; the site folder is the store.

$script:AppSiteScopedKeys = @(
    'SiteCode', 'ProviderMachineName', 'DiscoverySource', 'FileShareRoot', 'ContentDistribution', 'Wsus', 'DistributionOverrides',
    'DiscoverySqlServer', 'DiscoverySqlInstance', 'DiscoverySqlPort', 'DiscoverySqlDatabase', 'SiteDatabaseSignIn'
)
$script:AppSiteStateKeys = @('LastCmVersion', 'LastCmChecked', 'LastCmSite')
# A name that holds one of these words is a secret, in any case. The shared library (SuiteCommon) and App Packager Desktop carry
# the same list. A name that only this app drops is lost from the shared site file, so a change is made in all three at once.
$script:AppSiteSecretName = 'token|secret|password|passwd|pwd|apikey|api_key|api-key|privatekey|private_key|private-key|accesskey|access_key|access-key|authorization|connectionstring|connection_string|connection-string|credential|protected|webhook'

function Get-AppSiteScopedKey {
    <#
    .SYNOPSIS
        The preference keys that belong to a site. The same names as the settings.json of the site folder.
    #>
    return @($script:AppSiteScopedKeys)
}

function Get-AppSiteName {
    <#
    .SYNOPSIS
        The site folder name this process works in (AB1 or AB1~2), or $null for the single-site layout.
    #>
    $parsed = ConvertFrom-SuiteSiteFolderName -Name ([Environment]::GetEnvironmentVariable('APP_PACKAGER_SITE'))
    if ($parsed) { return $parsed.FolderName }
    return $null
}

function Get-AppSiteFolder {
    <#
    .SYNOPSIS
        Path of the active site folder, or of an area below it. $null for the single-site layout. Creates nothing.
    #>
    param([string]$Area)
    $site = Get-AppSiteName
    if (-not $site) { return $null }
    if ($Area) { return (Get-SuiteSiteFolder -SiteCode $site -Area $Area) }
    return (Get-SuiteSiteFolder -SiteCode $site)
}

function Get-AppSiteJsonObjectSpan {
    # The start index and the length of every object that is the value of a top-level member of a JSON text, for the members
    # that have the name (case is ignored, as the reader of a property does, and a \u escape in a name is read). An empty
    # list when there is none. The scan knows strings and escapes, so a brace or a name inside a string is no structure.
    # Safe in Windows PowerShell 5.1.
    param([AllowNull()][string]$Text, [Parameter(Mandatory)][string]$Name)
    $found = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrEmpty($Text)) { return $found.ToArray() }
    $depth = 0
    $i = 0
    $n = $Text.Length
    while ($i -lt $n) {
        $c = $Text[$i]
        if ($c -eq '"') {
            $start = $i + 1
            $i++
            while ($i -lt $n -and $Text[$i] -ne '"') { if ($Text[$i] -eq '\') { $i++ }; $i++ }
            $token = if ($i -le $n) { $Text.Substring($start, [Math]::Min($i, $n) - $start) } else { '' }
            $i++
            if ($depth -eq 1) {
                if ($token.Contains('\')) { try { $token = [regex]::Unescape($token) } catch { $token = '' } }
                if ($token -ieq $Name) {
                    $j = $i
                    while ($j -lt $n -and [char]::IsWhiteSpace($Text[$j])) { $j++ }
                    if ($j -lt $n -and $Text[$j] -eq ':') {
                        $j++
                        while ($j -lt $n -and [char]::IsWhiteSpace($Text[$j])) { $j++ }
                        if ($j -lt $n -and $Text[$j] -eq '{') {
                            $open = $j
                            $level = 0
                            while ($j -lt $n) {
                                $d = $Text[$j]
                                if ($d -eq '"') { $j++; while ($j -lt $n -and $Text[$j] -ne '"') { if ($Text[$j] -eq '\') { $j++ }; $j++ } }
                                elseif ($d -eq '{') { $level++ }
                                elseif ($d -eq '}') { $level--; if ($level -eq 0) { $found.Add([pscustomobject]@{ Start = $open; Length = $j - $open + 1 }); break } }
                                $j++
                            }
                        }
                    }
                }
            }
            continue
        }
        if ($c -eq '{' -or $c -eq '[') { $depth++ }
        elseif ($c -eq '}' -or $c -eq ']') { $depth-- }
        $i++
    }
    return $found.ToArray()
}

function Resolve-AppSiteSpelling {
    <#
    .SYNOPSIS
        The text of a site file in which the two spellings of the distribution point group name cannot meet.
    .DESCRIPTION
        This app writes DPGroupName and App Packager Desktop writes DpGroupName in ContentDistribution. A file whose
        ContentDistribution holds both is refused by ConvertFrom-Json in Windows PowerShell 5.1 (two names that differ only in
        case), so the whole file would read as missing. When both are there, the spelling of Desktop wins, as it does in Desktop:
        the name of this app moves to DPGroupNameFromPowerShell, which nothing reads. Only the text of the ContentDistribution
        object is looked at: Desktop writes DpGroupName inside DistributionOverrides too, and that is another setting. When only one
        spelling is present, the text stays as it is: a property name is read without regard to case. A text that lacks one of the
        two spellings is returned at once, without a scan.
    #>
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    if ($Text.IndexOf('DPGroupName', [StringComparison]::Ordinal) -lt 0 -or $Text.IndexOf('DpGroupName', [StringComparison]::Ordinal) -lt 0) { return $Text }
    $spans = @(Get-AppSiteJsonObjectSpan -Text $Text -Name 'ContentDistribution')
    # From the last object to the first, so that a rename does not move the start of an earlier one.
    for ($k = $spans.Count - 1; $k -ge 0; $k--) {
        $span = $spans[$k]
        $inner = $Text.Substring($span.Start, $span.Length)
        if ($inner -cmatch '"DpGroupName"\s*:' -and $inner -cmatch '"DPGroupName"\s*:') {
            $inner = [regex]::Replace($inner, '"DPGroupName"(\s*:)', '"DPGroupNameFromPowerShell"$1')
            $Text = $Text.Substring(0, $span.Start) + $inner + $Text.Substring($span.Start + $span.Length)
        }
    }
    return $Text
}

function Test-AppSiteJsonDateKind {
    # $true when ConvertFrom-Json has the parameter DateKind (PowerShell 7.5 and later). A function of its own so that a test
    # can answer for an older host.
    return (Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')
}

function ConvertFrom-AppSiteJToken {
    # A Newtonsoft token as the objects that ConvertFrom-Json gives: an object, a list (as one list) or a value.
    param($Token)
    if ($null -eq $Token) { return $null }
    if ($Token -is [Newtonsoft.Json.Linq.JObject]) {
        $table = [ordered]@{}
        foreach ($property in $Token.Properties()) { $table[[string]$property.Name] = (ConvertFrom-AppSiteJToken -Token $property.Value) }
        return [pscustomobject]$table
    }
    if ($Token -is [Newtonsoft.Json.Linq.JArray]) {
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($child in $Token.Children()) { $items.Add((ConvertFrom-AppSiteJToken -Token $child)) }
        return , $items.ToArray()
    }
    $value = $Token.Value
    if ($value -is [long] -and $value -ge [int]::MinValue -and $value -le [int]::MaxValue) { return [int]$value }
    return $value
}

function ConvertFrom-AppSiteJsonText {
    # The parsed value of a JSON text with every time text kept as text. PowerShell 7.5 and later: ConvertFrom-Json
    # -DateKind String. PowerShell 7.0 to 7.4 turn a time text into a date, so the text is read with Newtonsoft.Json
    # (DateParseHandling None). Windows PowerShell 5.1 keeps the text. Assign the result: a list result must not be
    # wrapped in @().
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)
    if (Test-AppSiteJsonDateKind) { return ($Text | ConvertFrom-Json -ErrorAction Stop -DateKind String) }
    if ($PSVersionTable.PSEdition -eq 'Core') {
        $reader = New-Object Newtonsoft.Json.JsonTextReader((New-Object System.IO.StringReader($Text)))
        try {
            $reader.DateParseHandling = [Newtonsoft.Json.DateParseHandling]::None
            $token = [Newtonsoft.Json.Linq.JToken]::ReadFrom($reader)
        }
        finally { $reader.Close() }
        return (ConvertFrom-AppSiteJToken -Token $token)
    }
    return ($Text | ConvertFrom-Json -ErrorAction Stop)
}

function Read-AppSiteJson {
    # The parsed object, or $null when the file is missing, empty or not JSON.
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    try {
        $text = Resolve-AppSiteSpelling -Text ([IO.File]::ReadAllText($Path))
        if ([string]::IsNullOrWhiteSpace($text)) { return $null }
        # PowerShell 7 turns an ISO text into a date; the contract keeps the text.
        return (ConvertFrom-AppSiteJsonText -Text $text)
    }
    catch { return $null }
}

function Write-AppSiteJson {
    # UTF-8 without a byte order mark, LF. A temp file and a rename: a crash leaves the old file.
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$Object)
    $dir = Split-Path -Path $Path -Parent
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $text = (ConvertTo-Json -InputObject $Object -Depth 12).Replace("`r`n", "`n") + "`n"
    $tmp = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
    [IO.File]::WriteAllBytes($tmp, (New-Object System.Text.UTF8Encoding($false)).GetBytes($text))
    # A replacement that fails is an error: the caller must not report the file as written.
    try { Move-Item -LiteralPath $tmp -Destination $Path -Force -ErrorAction Stop }
    finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } }
}

function ConvertTo-AppSiteOrdered {
    # An ordered copy of the top-level properties of a parsed JSON object. Empty when the value is no object.
    param($Object)
    $copy = [ordered]@{}
    if ($Object -is [pscustomobject]) { foreach ($p in $Object.PSObject.Properties) { $copy[$p.Name] = $p.Value } }
    return $copy
}

function ConvertTo-AppSiteCopy {
    # A deep copy, so that a site file value never shares an object with the live preferences. A list is copied item by
    # item and returned as one list (a one-item list and an empty list keep their form: the pipeline would unwrap them).
    # An object is copied property by property, so that a time text stays text on every host (a JSON round trip turns it
    # into a date on 7.0 to 7.4 and on 5.1, and the date is then written again in the zone of this computer). A date value
    # (not a text) is copied as a text in the round-trip form, in a list and in an object alike.
    # The result of a list is one array. Assign it ($copy = ConvertTo-AppSiteCopy ...). Do not wrap the call in @(): that
    # puts the array into a second array.
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) { return $Value.ToString('o') }
    if ($Value -is [datetimeoffset]) { return $Value.ToString('o') }
    if ($Value -is [string] -or $Value -is [ValueType]) { return $Value }
    if ($Value -is [System.Collections.IList]) {
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($item in $Value) { $items.Add((ConvertTo-AppSiteCopy -Value $item)) }
        return , $items.ToArray()
    }
    if ($Value -is [System.Collections.IDictionary]) {
        $table = [ordered]@{}
        foreach ($key in @($Value.Keys)) { $table[[string]$key] = (ConvertTo-AppSiteCopy -Value $Value[$key]) }
        return [pscustomobject]$table
    }
    if (Test-AppSiteFileObject $Value) {
        $table = [ordered]@{}
        foreach ($property in $Value.PSObject.Properties) { $table[[string]$property.Name] = (ConvertTo-AppSiteCopy -Value $property.Value) }
        return [pscustomobject]$table
    }
    # Any other object goes through JSON.
    return (ConvertFrom-AppSiteJsonText -Text (ConvertTo-Json -InputObject $Value -Depth 12))
}

function Remove-AppSiteOverrideSecret {
    # Drops every secret property from the DistributionOverrides value. The names directly under it are application ids and
    # the names under Apps are package ids: an id is no secret, so the clean starts at the children of each entry.
    param($Overrides)
    if (-not (Test-AppSiteFileObject $Overrides)) { return }
    foreach ($entry in @($Overrides.PSObject.Properties)) {
        if ($entry.Name -ceq 'Apps' -and (Test-AppSiteFileObject $entry.Value)) {
            foreach ($package in @($entry.Value.PSObject.Properties)) { Remove-AppSiteFileSecret -Node $package.Value }
        }
        else { Remove-AppSiteFileSecret -Node $entry.Value }
    }
}

function ConvertTo-AppSiteDistributionOverride {
    <#
    .SYNOPSIS
        The DistributionOverrides value of a site file: the container Apps of this app when it holds an entry, and every
        other name of the stored value, with no secret.
    .DESCRIPTION
        App Packager Desktop reads each name of DistributionOverrides as an application, so an empty Apps would show as one.
        This app keeps its entries in Apps and leaves the container out while it is empty. The names that Desktop wrote
        ($Stored) stay as they are, except a name that is Apps in any case: a property name is read without regard to case,
        so that name belongs to the container of this app and cannot hold a second entry. A site file holds no secret, so the
        finished merge is cleaned. The merge copies nothing: an array, an empty array and a time text of Desktop keep their
        form, and the cleaning changes the objects of $Value and $Stored, which the caller does not use again.
        Returns $null when nothing is left.
    #>
    param($Value, $Stored)
    $result = [ordered]@{}
    if (Test-AppSiteFileObject $Stored) {
        foreach ($p in $Stored.PSObject.Properties) { if ($p.Name -ine 'Apps') { $result[$p.Name] = $p.Value } }
    }
    if ((Test-AppSiteFileObject $Value) -and $Value.PSObject.Properties['Apps']) {
        $apps = $Value.PSObject.Properties['Apps'].Value
        if ((Test-AppSiteFileObject $apps) -and @($apps.PSObject.Properties).Count -gt 0) { $result['Apps'] = $apps }
    }
    $merged = [pscustomobject]$result
    Remove-AppSiteOverrideSecret -Overrides $merged
    if (@($merged.PSObject.Properties).Count -eq 0) { return $null }
    return $merged
}

function Get-AppSiteDatabaseSideFile {
    # The files that a replace, an import or a repair of a settings file leaves beside it.
    param([Parameter(Mandatory)][string]$Path)
    $folder = Split-Path -Path $Path -Parent
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return @() }
    $name = Split-Path -Path $Path -Leaf
    return @(Get-ChildItem -LiteralPath $folder -File -ErrorAction SilentlyContinue | Where-Object {
            $_.Name.StartsWith($name + '.', [StringComparison]::OrdinalIgnoreCase) -and $_.Name -match '\.(tmp|bak)$|\.unreadable-|\.before-import-'
        })
}

function Get-AppSiteDatabaseFileState {
    <#
    .SYNOPSIS
        The site database account that the settings.json of a site holds now.
    .DESCRIPTION
        Problem says why the account is not known: the file cannot be read, its account value has a wrong form, it is
        missing while a copy of it names another account, or no account is named while a password is stored for the
        site. A caller then never uses the signed-in account. Setting is the stored SiteDatabaseSignIn object, or
        $null. Document is the file as this one read saw it. Locked says that the file could not be opened. KeepValue
        says that a save leaves the account of the file as it is.
    #>
    param([Parameter(Mandatory)][string]$SiteName, [bool]$PasswordStored)
    $folder = Get-SuiteSiteFolder -SiteCode $SiteName
    $path = Join-Path $folder 'settings.json'
    $state = [pscustomobject]@{ Problem = ''; Setting = $null; Document = $null; Locked = $false; KeepValue = $false }
    $exists = $false
    for ($try = 0; $try -lt 5; $try++) {
        $exists = Test-Path -LiteralPath $path -PathType Leaf
        if ($exists) {
            $text = $null
            try { $text = [IO.File]::ReadAllText($path); $state.Locked = $false }
            catch { $state.Locked = $true }
            if (-not [string]::IsNullOrWhiteSpace($text)) {
                try { $state.Document = ConvertFrom-AppSiteJsonText -Text (Resolve-AppSiteSpelling -Text $text) }
                catch { $state.Document = $null }
            }
            if ($state.Document -is [System.Management.Automation.PSCustomObject]) { break }
        }
        elseif (@(Get-AppSiteDatabaseSideFile -Path $path).Count -eq 0) { break }
        # A writer that replaces the file holds it for a moment.
        Start-Sleep -Milliseconds 100
    }
    if ($exists) {
        if ($state.Document -isnot [System.Management.Automation.PSCustomObject]) {
            $state.Document = $null
            $state.Problem = 'the settings file of the site is damaged or locked'
            return $state
        }
        if ($state.Document.PSObject.Properties['SiteDatabaseSignIn']) { $state.Setting = $state.Document.SiteDatabaseSignIn }
    }
    else {
        foreach ($file in @(Get-AppSiteDatabaseSideFile -Path $path)) {
            $copy = Read-AppSiteJson -Path $file.FullName
            if ($null -eq $copy -or -not $copy.PSObject.Properties['SiteDatabaseSignIn']) { continue }
            if (Test-SiteDatabaseCopySetting -Setting $copy.SiteDatabaseSignIn) {
                $state.Problem = 'the settings file of the site is missing, and a copy of it names another site database account'
                return $state
            }
        }
    }
    $state.Problem = Get-SiteDatabaseSettingProblem -Setting $state.Setting -ProtectedValueStored $PasswordStored
    if ($state.Problem) { $state.Setting = $null; $state.KeepValue = $true }
    return $state
}

function Test-AppSiteDatabaseAccountLost {
    # True when settings.json of a site is missing and a copy of it names another site database account. A writer
    # that then makes the file must not let it read as the signed-in account.
    param([Parameter(Mandatory)][string]$SiteName)
    $path = Join-Path (Get-SuiteSiteFolder -SiteCode $SiteName) 'settings.json'
    if (Test-Path -LiteralPath $path -PathType Leaf) { return $false }
    return [bool](Get-AppSiteDatabaseFileState -SiteName $SiteName).Problem
}

function Add-AppSiteUnreadableAccount {
    # Names the account of a new settings object as not known, unless the object names one.
    param([Parameter(Mandatory)]$Settings)
    if ($Settings.PSObject.Properties['SiteDatabaseSignIn']) { return }
    $Settings | Add-Member -NotePropertyName 'SiteDatabaseSignIn' -NotePropertyValue ([pscustomobject]@{ Account = (Get-SiteDatabaseUnreadableKind); UserName = '' })
}

function Test-AppSiteDatabasePasswordStored {
    # True when the preferences hold a protected site database password for the site.
    param($Prefs, [string]$SiteName)
    if ($null -eq $Prefs -or -not $Prefs.PSObject.Properties['SiteDatabasePasswordsProtected'] -or $null -eq $Prefs.SiteDatabasePasswordsProtected) { return $false }
    $entry = $Prefs.SiteDatabasePasswordsProtected.PSObject.Properties[$SiteName]
    return [bool]($entry -and [string]$entry.Value)
}

function Get-AppSiteSettings {
    <#
    .SYNOPSIS
        The settings.json of a site as an object, or $null. Reads only.
    #>
    param([Parameter(Mandatory)][string]$SiteName)
    return (Read-AppSiteJson -Path (Join-Path (Get-SuiteSiteFolder -SiteCode $SiteName) 'settings.json'))
}

function Save-AppSiteSettings {
    <#
    .SYNOPSIS
        Writes the site-scoped keys of the preferences into the settings.json of the active site.
    .DESCRIPTION
        Merges by top-level key: a key that another app wrote (ProviderMachine, SiteHygiene) stays. No secret is written.
        Returns $false when the process works in the single-site layout.
    #>
    param([Parameter(Mandatory)]$Prefs)
    $site = Get-AppSiteName
    if (-not $site) { return $false }
    $path = Join-Path (Get-SuiteSiteFolder -SiteCode $site) 'settings.json'
    $lock = Enter-SuiteFileLock -Path $path
    if (-not $lock) { throw "Another program holds settings.json of site $site, so the settings of the site were not saved. Try again." }
    try {
        $database = Get-AppSiteDatabaseFileState -SiteName $site -PasswordStored (Test-AppSiteDatabasePasswordStored -Prefs $Prefs -SiteName $site)
        # A write over a file that another program holds would lose what it holds.
        if ($database.Locked) { throw "Another program holds settings.json of site $site, so the settings of the site were not saved. Try again." }
        # The account is decided from the same read that the merge uses.
        $settings = ConvertTo-AppSiteOrdered -Object $database.Document
        foreach ($key in $script:AppSiteScopedKeys) {
            if ($key -eq 'SiteDatabaseSignIn') {
                # The App Packager .NET app writes the same file. Only a change that the user made here replaces what
                # the file holds, so that an old value in memory cannot put the signed-in account back.
                $mine = $null
                if ($Prefs.PSObject.Properties[$key]) { $mine = $Prefs.$key }
                $account = ''
                $changed = $false
                if ($mine -and $mine.PSObject.Properties['Account']) { $account = [string]$mine.Account }
                if ($mine -and $mine.PSObject.Properties['Changed']) { $changed = [bool]$mine.Changed }
                if (-not $changed) {
                    # A file that cannot say which account the site had never becomes the signed-in account.
                    if ($database.Problem) {
                        # A file that names no account stays as it is: it is refused on the next read, and the .NET app keeps its own meaning.
                        if (-not $database.KeepValue) { $settings[$key] = [pscustomobject]@{ Account = (Get-SiteDatabaseUnreadableKind); UserName = '' } }
                        continue
                    }
                    if ($settings.Contains($key) -or -not $account -or -not (Get-SiteDatabaseAccountKind -Value $account)) { continue }
                }
                elseif (-not $account) { continue }
                $settings[$key] = [pscustomobject]@{ Account = $account; UserName = $(if ($mine.PSObject.Properties['UserName']) { [string]$mine.UserName } else { '' }) }
                continue
            }
            if (-not $Prefs.PSObject.Properties[$key]) { continue }
            $value = ConvertTo-AppSiteCopy -Value $Prefs.$key
            if ($key -ne 'DistributionOverrides') { Remove-AppSiteFileSecret -Node $value }
            if ($key -eq 'DistributionOverrides') {
                $value = ConvertTo-AppSiteDistributionOverride -Value $value -Stored $settings[$key]
                if ($null -eq $value) { $settings.Remove($key); continue }
            }
            $settings[$key] = $value
        }
        $parsed = ConvertFrom-SuiteSiteFolderName -Name $site
        $settings['SiteCode'] = $parsed.SiteCode
        Write-AppSiteJson -Path $path -Object ([pscustomobject]$settings)
    }
    finally { Exit-SuiteFileLock -Lock $lock }
    # The change is on disk. A write that failed keeps the mark for the next save.
    if ($Prefs.PSObject.Properties['SiteDatabaseSignIn'] -and $Prefs.SiteDatabaseSignIn) { $Prefs.SiteDatabaseSignIn.PSObject.Properties.Remove('Changed') }
    return $true
}

function Update-AppSiteIdentity {
    <#
    .SYNOPSIS
        Creates or refreshes the site.json of a site: identity, the SMS Provider list and the last use.
    .DESCRIPTION
        An existing creation time and migratedFrom stay, and the label stays unless -Label gives one. A provider that is
        new goes to the front of the list. The read, the change and the replacement hold the lock of the shared library for
        this file. Throws when another process holds it.
    #>
    param([Parameter(Mandatory)][string]$SiteName, [string]$Provider, [string]$Label)
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SiteName
    if (-not $parsed) { throw "Invalid site folder name: '$SiteName'." }
    $path = Join-Path (Get-SuiteSiteFolder -SiteCode $SiteName) 'site.json'
    $now = [datetime]::UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
    $lock = Enter-SuiteFileLock -Path $path
    if (-not $lock) { throw "Another process holds site.json of site $SiteName. Try again." }
    try {
        $site = ConvertTo-AppSiteOrdered -Object (Read-AppSiteJson -Path $path)
        if ($site['siteCode'] -cne $parsed.SiteCode) {
            $site = [ordered]@{ schemaVersion = 1; siteCode = $parsed.SiteCode; providers = @(); createdUtc = $now; lastUsedUtc = $now }
        }
        $providers = @(@($site['providers']) | Where-Object { $_ })
        $name = ([string]$Provider).Trim()
        if ($name -and ($providers -notcontains $name)) { $providers = @($name) + $providers }
        $site['providers'] = $providers
        $site['lastUsedUtc'] = $now
        if ($Label) { $site['label'] = $Label }
        Write-AppSiteJson -Path $path -Object ([pscustomobject]$site)
    }
    finally { Exit-SuiteFileLock -Lock $lock }
}

function Set-AppActiveSite {
    <#
    .SYNOPSIS
        Writes active-site.json in the data root: the site that the next start of any tool opens.
    #>
    param([Parameter(Mandatory)][string]$SiteName)
    if (-not (Test-SuiteSiteName -Name $SiteName)) { throw "Invalid site folder name: '$SiteName'." }
    $path = Join-Path (Get-SuiteDataRoot) 'active-site.json'
    $current = Read-AppSiteJson -Path $path
    if ($current -and $current.schemaVersion -eq 1 -and [string]$current.siteCode -ceq $SiteName) { return }
    $now = [datetime]::UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
    Write-AppSiteJson -Path $path -Object ([pscustomobject][ordered]@{ schemaVersion = 1; siteCode = $SiteName; changedUtc = $now })
}

function Get-AppSiteList {
    <#
    .SYNOPSIS
        The known sites: one object per valid folder below <data root>\sites, in name order.
    #>
    $root = Join-Path (Get-SuiteDataRoot) 'sites'
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { return @() }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($dir in @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue | Sort-Object Name)) {
        $parsed = ConvertFrom-SuiteSiteFolderName -Name $dir.Name
        if (-not $parsed -or $parsed.FolderName -cne $dir.Name) { continue }
        $site = Read-AppSiteJson -Path (Join-Path $dir.FullName 'site.json')
        $label = ''; $provider = ''
        if ($site) {
            if ($site.label) { $label = [string]$site.label }
            if (@($site.providers).Count -gt 0) { $provider = [string]@($site.providers)[0] }
        }
        $list.Add([pscustomobject]@{ Name = $dir.Name; SiteCode = $parsed.SiteCode; Label = $label; Provider = $provider })
    }
    return $list.ToArray()
}

function Resolve-AppStartupSite {
    <#
    .SYNOPSIS
        The site folder name that a start opens, or $null for the single-site layout.
    .DESCRIPTION
        Order: the explicit site (a command-line value), SUITE_CM_SITECODE, APP_PACKAGER_SITE, active-site.json,
        then the site code that the preferences file saved. A value that is not a valid site name is skipped.
    #>
    param([string]$Explicit, [string]$SavedSiteCode)
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $Explicit
    if ($parsed) { return $parsed.FolderName }
    $active = Get-SuiteActiveSite
    if ($active) { return $active.SiteCode }
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SavedSiteCode
    if ($parsed) { return $parsed.FolderName }
    return $null
}

function Initialize-AppSiteData {
    <#
    .SYNOPSIS
        Makes a site folder ready: the site identity, and the one-time copy of the single-site data.
    .DESCRIPTION
        $LegacySiteCode names the site that the single-site files belong to (the site code of the preferences file
        before the first migration). When $MigrateLegacy is set, Invoke-SuiteSiteMigration copies those files into
        that site's folder: copy, verify the SHA-256, keep the old files. Then every site key that the copy left out
        (the SQL server of Discover, the per-application DP overrides, a key that a conflict kept back) is added from
        $LegacyPrefs. The caller records that the copy ran. Returns Ok, Report and Text. A failed copy returns
        Ok = $false and the caller keeps the single-site layout.
    #>
    param(
        [Parameter(Mandatory)][string]$SiteName,
        [Parameter(Mandatory)][string]$AppRoot,
        [switch]$MigrateLegacy,
        [string]$LegacySiteCode,
        $LegacyPrefs,
        [string]$SuiteRoot,
        [string]$LocalRoot
    )
    $result = [pscustomobject]@{ Ok = $true; Report = $null; Text = '' }
    if (-not (Test-SuiteSiteName -Name $SiteName)) {
        $result.Ok = $false; $result.Text = "Invalid site folder name: '$SiteName'."
        return $result
    }
    try {
        if ($MigrateLegacy -and (Test-SuiteSiteCode -SiteCode $LegacySiteCode)) {
            if (-not $SuiteRoot) { $SuiteRoot = Split-Path -Path $AppRoot -Parent }
            $splat = @{ SuiteRoot = $SuiteRoot; AppPackagerRoot = $AppRoot; SiteCode = $LegacySiteCode }
            if ($LocalRoot) { $splat.LocalRoot = $LocalRoot }
            $legacySite = $LegacySiteCode.ToUpperInvariant()
            $accountLost = Test-AppSiteDatabaseAccountLost -SiteName $legacySite
            $report = Invoke-SuiteSiteMigration @splat
            $result.Report = $report
            $result.Text = Format-SuiteSiteMigrationReport -Report $report
            if ($report.Outcome -eq 'Failed') { $result.Ok = $false; return $result }
            if ($LegacyPrefs) { Add-AppSiteMissingSettings -SiteName $legacySite -Source $LegacyPrefs -AccountLost:$accountLost }
            $legacyFile = Join-Path (Get-SuiteSiteFolder -SiteCode $legacySite) 'settings.json'
            if ($accountLost -and (Test-Path -LiteralPath $legacyFile -PathType Leaf)) {
                $lock = Enter-SuiteFileLock -Path $legacyFile
                if (-not $lock) { throw "Another program holds settings.json of site $legacySite. Try again." }
                try {
                    $written = Read-AppSiteJson -Path $legacyFile
                    if ($written -and -not $written.PSObject.Properties['SiteDatabaseSignIn']) {
                        Add-AppSiteUnreadableAccount -Settings $written
                        Write-AppSiteJson -Path $legacyFile -Object $written
                    }
                }
                finally { Exit-SuiteFileLock -Lock $lock }
            }
        }
        $provider = ''
        $settings = Get-AppSiteSettings -SiteName $SiteName
        if ($settings -and $settings.ProviderMachineName) { $provider = [string]$settings.ProviderMachineName }
        Update-AppSiteIdentity -SiteName $SiteName -Provider $provider
    }
    catch {
        $result.Ok = $false
        $result.Text = $_.Exception.Message
    }
    return $result
}

function Add-AppSiteMissingSettings {
    <#
    .SYNOPSIS
        Adds the site keys that the migration left out of settings.json, from the single-site preferences. Never replaces a key.
        With -AccountLost the preferences do not supply the site database account.
    #>
    param([Parameter(Mandatory)][string]$SiteName, [Parameter(Mandatory)]$Source, [switch]$AccountLost)
    $path = Join-Path (Get-SuiteSiteFolder -SiteCode $SiteName) 'settings.json'
    $lock = Enter-SuiteFileLock -Path $path
    if (-not $lock) { throw "Another program holds settings.json of site $SiteName. Try again." }
    try {
        $settings = ConvertTo-AppSiteOrdered -Object (Read-AppSiteJson -Path $path)
        $added = 0
        foreach ($key in $script:AppSiteScopedKeys) {
            if ($settings.Contains($key) -or -not $Source.PSObject.Properties[$key]) { continue }
            if ($key -eq 'SiteDatabaseSignIn' -and (-not $Source.$key -or -not $Source.$key.PSObject.Properties['Account'] -or -not [string]$Source.$key.Account)) { continue }
            if ($key -eq 'SiteDatabaseSignIn' -and $AccountLost) { continue }
            $value = ConvertTo-AppSiteCopy -Value $Source.$key
            if ($key -ne 'DistributionOverrides') { Remove-AppSiteFileSecret -Node $value }
            if ($key -eq 'DistributionOverrides') {
                $value = ConvertTo-AppSiteDistributionOverride -Value $value -Stored $value
                if ($null -eq $value) { continue }
            }
            $settings[$key] = $value
            $added++
        }
        if (-not $settings.Contains('ProviderMachineName') -and $Source.PSObject.Properties['MECM'] -and $Source.MECM -and $Source.MECM.ServerFQDN) {
            $settings['ProviderMachineName'] = [string]$Source.MECM.ServerFQDN
            $added++
        }
        if ($added -gt 0) { Write-AppSiteJson -Path $path -Object ([pscustomobject]$settings) }
    }
    finally { Exit-SuiteFileLock -Lock $lock }
}

function Merge-AppSiteIntoPreferenceData {
    <#
    .SYNOPSIS
        Replaces the site-scoped keys of parsed preferences data with the values of the active site.
    .DESCRIPTION
        A key that the site has not stored is removed, so the default applies and the values of another
        site never show. The provider comes from ProviderMachineName, then ProviderMachine or SMSProvider
        of the same file, then the first provider of site.json. Returns the data unchanged for the single-site layout.
    #>
    param([Parameter(Mandatory)]$Data)
    $site = Get-AppSiteName
    if (-not $site) { return $Data }
    $settings = Get-AppSiteSettings -SiteName $site
    foreach ($key in $script:AppSiteScopedKeys) {
        if ($Data.PSObject.Properties[$key]) { $Data.PSObject.Properties.Remove($key) }
        if ($settings -and $settings.PSObject.Properties[$key]) { $Data | Add-Member -NotePropertyName $key -NotePropertyValue $settings.$key }
    }
    if ((Get-AppSiteDatabaseFileState -SiteName $site -PasswordStored (Test-AppSiteDatabasePasswordStored -Prefs $Data -SiteName $site)).Problem) {
        $Data | Add-Member -NotePropertyName 'SiteDatabaseSignIn' -NotePropertyValue ([pscustomobject]@{ Account = (Get-SiteDatabaseUnreadableKind); UserName = '' }) -Force
    }
    if ($Data.PSObject.Properties['MECM']) { $Data.PSObject.Properties.Remove('MECM') }
    if (-not $Data.PSObject.Properties['ProviderMachineName']) {
        $provider = ''
        foreach ($alias in 'ProviderMachine', 'SMSProvider') { if (-not $provider -and $settings -and $settings.PSObject.Properties[$alias]) { $provider = [string]$settings.$alias } }
        if (-not $provider) {
            $identity = Read-AppSiteJson -Path (Join-Path (Get-SuiteSiteFolder -SiteCode $site) 'site.json')
            if ($identity -and @($identity.providers).Count -gt 0) { $provider = [string]@($identity.providers)[0] }
        }
        if ($provider) { $Data | Add-Member -NotePropertyName 'ProviderMachineName' -NotePropertyValue $provider }
    }
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $site
    $Data | Add-Member -NotePropertyName 'SiteCode' -NotePropertyValue $parsed.SiteCode -Force
    return $Data
}

# ---------------------------------------------------------------------------
# Site file (Q-112h)
# ---------------------------------------------------------------------------
# One portable zip file with the non-secret settings of one site, the same format that App Packager Desktop writes and reads.
# Three fixed entries: manifest.json (kind, format version, site code, label, SHA-256 and size of the other entries),
# settings.json and scope.json. settings.json holds only the keys below (an allowlist, not a denylist): a secret, a token, a
# credential, the site code value and every record of a site cannot enter it because no item names them. Import never extracts
# to disk: it reads the three entries in memory with a size limit, refuses any other entry name (a path with .., a drive, a
# separator, an absolute path), checks the hash of each entry, the site code rules and the allowlist, and only then writes
# the settings of a site. An existing value is kept unless the caller chooses Replace for the item.

$script:AppSiteFileKind = 'app-packager-site-file'
$script:AppSiteFileVersion = 1
$script:AppSiteFileEntryNames = @('manifest.json', 'settings.json', 'scope.json')
$script:AppSiteFileMaxFileBytes = 1000000
$script:AppSiteFileMaxEntryBytes = 500000
$script:AppSiteFileMaxLabel = 80
$script:AppSiteFileLogName = 'imported-from.json'
$script:AppSiteFileBackupInfix = '.before-import-'
$script:AppSiteFileMaxBackups = 5
# The item ids are the ids of the scope manifest (docs\reference\site-data-contract.md); the keys are the names in settings.json.
$script:AppSiteFileItems = @(
    [pscustomobject]@{ Id = 'apd.content-distribution'; Label = 'Content distribution (distribution point group, test collection)'; Keys = @('ContentDistribution'); Environment = $false }
    [pscustomobject]@{ Id = 'apd.distribution-overrides'; Label = 'Distribution overrides for single applications'; Keys = @('DistributionOverrides'); Environment = $false }
    [pscustomobject]@{ Id = 'apd.destinations'; Label = 'One Click destination flags'; Keys = @('OneClick.Destinations', 'OneClick.DefaultDestinations'); Environment = $false }
    [pscustomobject]@{ Id = 'apd.hygiene-options'; Label = 'Site Hygiene options'; Keys = @('SiteHygiene', 'SiteHygieneLive'); Environment = $false }
    [pscustomobject]@{ Id = 'apd.share-root'; Label = 'File share root'; Keys = @('FileShareRoot'); Environment = $true }
    [pscustomobject]@{ Id = 'apd.wsus'; Label = 'WSUS server settings'; Keys = @('Wsus'); Environment = $true }
    [pscustomobject]@{ Id = 'apd.sql-server'; Label = 'Discovery SQL Server'; Keys = @('DiscoverySqlServer'); Environment = $true }
    [pscustomobject]@{ Id = 'apd.sql-database'; Label = 'Discovery SQL database'; Keys = @('DiscoverySqlDatabase'); Environment = $true }
    [pscustomobject]@{ Id = 'apd.discovery-source'; Label = 'Discover inventory source'; Keys = @('DiscoverySource'); Environment = $false; DefaultKey = 'DiscoverySource'; DefaultValue = 'SqlDatabase' }
    [pscustomobject]@{ Id = 'apd.provider'; Label = 'SMS Provider (server FQDN)'; Keys = @('ProviderMachine'); Environment = $true }
)

function Get-AppSiteFileItem {
    <#
    .SYNOPSIS
        The settings groups that a site file can carry. Environment values are off by default on import.
    #>
    return @($script:AppSiteFileItems)
}

function Test-AppSiteFileObject {
    # True for a parsed JSON object. Windows PowerShell 5.1 answers -is [pscustomobject] for every value, so the type name decides.
    param($Value)
    return ($null -ne $Value) -and ($Value.GetType().FullName -ceq 'System.Management.Automation.PSCustomObject')
}

function Remove-AppSiteFileSecret {
    # Drops every property whose name looks like a secret, at any depth and inside arrays.
    param($Node)
    if (Test-AppSiteFileObject $Node) {
        foreach ($name in @($Node.PSObject.Properties.Name)) {
            if ($name -match $script:AppSiteSecretName) { $Node.PSObject.Properties.Remove($name); continue }
            Remove-AppSiteFileSecret -Node $Node.$name
        }
    }
    elseif ($Node -is [System.Collections.IEnumerable] -and $Node -isnot [string]) {
        foreach ($child in @($Node)) { Remove-AppSiteFileSecret -Node $child }
    }
}

function Get-AppSiteFileValue {
    # The value at a dotted path of a parsed JSON object, or $null.
    param($Object, [Parameter(Mandatory)][string]$Path)
    $node = $Object
    foreach ($part in $Path.Split('.')) {
        if (-not (Test-AppSiteFileObject $node) -or -not $node.PSObject.Properties[$part]) { return $null }
        $node = $node.$part
    }
    return $node
}

function Set-AppSiteFileValue {
    # Sets the value at a dotted path and creates the objects on the way.
    param([Parameter(Mandatory)]$Object, [Parameter(Mandatory)][string]$Path, $Value)
    $parts = $Path.Split('.')
    $node = $Object
    for ($i = 0; $i -lt $parts.Count - 1; $i++) {
        $child = $null
        if ($node.PSObject.Properties[$parts[$i]]) { $child = $node.($parts[$i]) }
        if (-not (Test-AppSiteFileObject $child)) {
            $child = New-Object psobject
            $node | Add-Member -NotePropertyName $parts[$i] -NotePropertyValue $child -Force
        }
        $node = $child
    }
    $node | Add-Member -NotePropertyName $parts[-1] -NotePropertyValue $Value -Force
}

function Test-AppSiteFileEmpty {
    param($Value)
    if ($null -eq $Value) { return $true }
    if ($Value -is [string]) { return [string]::IsNullOrWhiteSpace($Value) }
    if ((Test-AppSiteFileObject $Value)) { return (@($Value.PSObject.Properties).Count -eq 0) }
    if ($Value -is [System.Collections.IEnumerable]) { return (@($Value).Count -eq 0) }
    return $false
}

function ConvertTo-AppSiteFileCanonical {
    # A text for comparing two values: properties sorted, no formatting.
    param($Value)
    if ($null -eq $Value) { return 'null' }
    if ((Test-AppSiteFileObject $Value)) {
        $parts = foreach ($p in @($Value.PSObject.Properties | Sort-Object Name)) { '{0}:{1}' -f $p.Name, (ConvertTo-AppSiteFileCanonical -Value $p.Value) }
        return '{' + (@($parts) -join ',') + '}'
    }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        return '[' + ((@($Value) | ForEach-Object { ConvertTo-AppSiteFileCanonical -Value $_ }) -join ',') + ']'
    }
    if ($Value -is [string]) { return ('"' + $Value + '"') }
    return ([string]$Value).ToLowerInvariant()
}

function Get-AppSiteFileSecretPath {
    # The paths of the properties whose name looks like a secret, at any depth.
    param($Node, [string]$Prefix = '')
    $found = New-Object System.Collections.Generic.List[string]
    if ((Test-AppSiteFileObject $Node)) {
        foreach ($p in @($Node.PSObject.Properties)) {
            if ($p.Name -match $script:AppSiteSecretName) { $found.Add($Prefix + $p.Name); continue }
            foreach ($f in @(Get-AppSiteFileSecretPath -Node $p.Value -Prefix ($Prefix + $p.Name + '.'))) { $found.Add($f) }
        }
    }
    elseif ($Node -is [System.Collections.IEnumerable] -and $Node -isnot [string]) {
        foreach ($child in @($Node)) { foreach ($f in @(Get-AppSiteFileSecretPath -Node $child -Prefix $Prefix)) { $found.Add($f) } }
    }
    return $found.ToArray()
}

function Get-AppSiteFileHash {
    param([Parameter(Mandatory)][byte[]]$Bytes)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return (([BitConverter]::ToString($sha.ComputeHash($Bytes))).Replace('-', '').ToLowerInvariant()) }
    finally { $sha.Dispose() }
}

function Get-AppSiteFileJsonBytes {
    param([Parameter(Mandatory)]$Object)
    $text = (ConvertTo-Json -InputObject $Object -Depth 12).Replace("`r`n", "`n") + "`n"
    return (New-Object System.Text.UTF8Encoding($false)).GetBytes($text)
}

function ConvertFrom-AppSiteFileJson {
    # The parsed JSON object of the bytes, or $null when they are no JSON object.
    param([Parameter(Mandatory)][byte[]]$Bytes)
    try {
        $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($Bytes)
        $parsed = ConvertFrom-AppSiteJsonText -Text $text
        if ((Test-AppSiteFileObject $parsed)) { return $parsed }
        return $null
    }
    catch { return $null }
}

function Get-AppSiteFileText {
    # A text from a file, for a message: control characters out, length limited.
    param($Text)
    $clean = -join (@(([string]$Text).ToCharArray()) | ForEach-Object { if ([char]::IsControl($_)) { '?' } else { $_ } })
    if ($clean.Length -gt 60) { return $clean.Substring(0, 57) + '...' }
    return $clean
}

function ConvertTo-AppSiteFileLabel {
    param([string]$Label)
    $text = (-join (@($Label.ToCharArray()) | Where-Object { -not [char]::IsControl($_) })).Trim()
    if ($text.Length -gt $script:AppSiteFileMaxLabel) { $text = $text.Substring(0, $script:AppSiteFileMaxLabel) }
    return $text
}

function New-AppSiteFileResult {
    param([bool]$Ok, [string]$Reason = '', $Content = $null, [string]$Path = '', [int]$ItemCount = 0)
    return [pscustomobject]@{ Ok = $Ok; Reason = $Reason; Content = $Content; Path = $Path; ItemCount = $ItemCount }
}

function Get-AppSiteFileSuggestedName {
    # site-AB1-20261123.zip
    param([Parameter(Mandatory)][string]$SiteName, [datetime]$UtcNow = [datetime]::UtcNow)
    return ('site-{0}-{1}.zip' -f $SiteName.Replace('~', '-'), $UtcNow.ToString('yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture))
}

function Export-AppSiteFile {
    <#
    .SYNOPSIS
        Writes the site file of a site: only the allowlisted settings, never a secret. Reads the site, changes nothing in it.
    .DESCRIPTION
        The file is built in a temporary file, read back with the import rules, and then moved to Path.
        Returns Ok, Reason, Path, ItemCount.
    #>
    param(
        [Parameter(Mandatory)][string]$SiteName,
        [Parameter(Mandatory)][string]$Path,
        [datetime]$UtcNow = [datetime]::UtcNow
    )
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SiteName
    if (-not $parsed) { return (New-AppSiteFileResult -Ok $false -Reason "'$SiteName' is not a site folder name.") }
    $folder = Get-SuiteSiteFolder -SiteCode $parsed.FolderName
    if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return (New-AppSiteFileResult -Ok $false -Reason "The site $($parsed.FolderName) does not exist.") }
    if ([string]::IsNullOrWhiteSpace($Path)) { return (New-AppSiteFileResult -Ok $false -Reason 'Choose where to save the site file.') }
    $settingsPath = Join-Path $folder 'settings.json'
    $source = $null
    if (Test-Path -LiteralPath $settingsPath -PathType Leaf) {
        $source = Read-AppSiteJson -Path $settingsPath
        if ($null -eq $source) { return (New-AppSiteFileResult -Ok $false -Reason "The settings of site $($parsed.FolderName) cannot be read. Nothing was exported.") }
    }
    # The PowerShell app stores the provider as ProviderMachineName; the file carries ProviderMachine.
    if ($source -and -not (Get-AppSiteFileValue -Object $source -Path 'ProviderMachine') -and $source.PSObject.Properties['ProviderMachineName']) {
        $source | Add-Member -NotePropertyName 'ProviderMachine' -NotePropertyValue $source.ProviderMachineName -Force
    }
    $settings = New-Object psobject
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($item in $script:AppSiteFileItems) {
        $any = $false
        foreach ($key in $item.Keys) {
            if ($key.Split('.')[-1] -match $script:AppSiteSecretName) { continue }
            $value = Get-AppSiteFileValue -Object $source -Path $key
            if ($item.Id -ceq 'apd.discovery-source' -and [string]$value -ine 'AdminService') { continue }
            if ($key -ceq $item.DefaultKey -and [string]$value -ceq [string]$item.DefaultValue) { continue }
            # The source was read from the file just now and is not used again, so a copy is needed only where a value passes on as it is.
            if ($key -ne 'DistributionOverrides') { $value = ConvertTo-AppSiteCopy -Value $value }
            # An empty container Apps is no setting: Desktop would read it as an application. The merge also cleans the secrets.
            if ($key -eq 'DistributionOverrides') { $value = ConvertTo-AppSiteDistributionOverride -Value $value -Stored $value }
            else { Remove-AppSiteFileSecret -Node $value }
            if (Test-AppSiteFileEmpty -Value $value) { continue }
            Set-AppSiteFileValue -Object $settings -Path $key -Value $value
            $any = $true
        }
        if ($any) { $ids.Add($item.Id) }
    }
    $label = ''
    $identity = Read-AppSiteJson -Path (Join-Path $folder 'site.json')
    if ($identity -and $identity.label) { $label = ConvertTo-AppSiteFileLabel -Label ([string]$identity.label) }
    $scopeItems = foreach ($item in $script:AppSiteFileItems) {
        if ($item.Id -ceq 'apd.discovery-source' -and -not ($ids -contains $item.Id)) { continue }
        [ordered]@{ id = $item.Id; keys = @($item.Keys); environmentValue = [bool]$item.Environment; present = [bool]($ids -contains $item.Id) }
    }
    $scope = [ordered]@{ items = @($scopeItems); neverExported = @('apd.site-code', 'apd.sql-sign-in', 'apd.sql-password', 'apd.github-token', 'apd.intune-secret', 'apd.feed-credentials', 'apd.nvd-key', 'apd.check-cm-result', 'apd.inventory', 'apd.site-operations', 'apd.deployments') }
    $settingsBytes = Get-AppSiteFileJsonBytes -Object $settings
    $scopeBytes = Get-AppSiteFileJsonBytes -Object $scope
    $manifest = [ordered]@{
        kind = $script:AppSiteFileKind
        formatVersion = $script:AppSiteFileVersion
        schemaVersion = 1
        siteCode = $parsed.SiteCode
        label = $label
        createdUtc = $UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
        createdBy = 'AppPackager (PowerShell)'
        items = @($ids.ToArray())
        entries = @(
            [ordered]@{ name = 'settings.json'; sha256 = (Get-AppSiteFileHash -Bytes $settingsBytes); bytes = $settingsBytes.Length }
            [ordered]@{ name = 'scope.json'; sha256 = (Get-AppSiteFileHash -Bytes $scopeBytes); bytes = $scopeBytes.Length }
        )
    }
    $manifestBytes = Get-AppSiteFileJsonBytes -Object $manifest

    Add-Type -AssemblyName System.IO.Compression
    $temp = $Path + '.exporting'
    try {
        $dir = Split-Path -Path ([IO.Path]::GetFullPath($Path)) -Parent
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
        $stream = [IO.File]::Open($temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $false)
            try {
                foreach ($e in @(@('manifest.json', $manifestBytes), @('settings.json', $settingsBytes), @('scope.json', $scopeBytes))) {
                    $entry = $zip.CreateEntry($e[0], [System.IO.Compression.CompressionLevel]::Optimal)
                    $out = $entry.Open()
                    try { $out.Write($e[1], 0, $e[1].Length) } finally { $out.Dispose() }
                }
            }
            finally { $zip.Dispose() }
        }
        finally { $stream.Dispose() }
        $check = Read-AppSiteFile -Path $temp
        if (-not $check.Ok) { throw ('The new site file did not verify: ' + $check.Reason) }
        Move-Item -LiteralPath $temp -Destination $Path -Force
        return (New-AppSiteFileResult -Ok $true -Path $Path -ItemCount $ids.Count)
    }
    catch {
        if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
        return (New-AppSiteFileResult -Ok $false -Reason $_.Exception.Message)
    }
}

function Read-AppSiteFile {
    <#
    .SYNOPSIS
        Reads a site file in memory and checks every rule. Writes nothing. A refused file has a Reason that names the rule.
    .DESCRIPTION
        Returns Ok, Reason and Content (SiteCode, Label, CreatedUtc, Settings, SettingsSha256, ItemIds) when Ok.
    #>
    param([Parameter(Mandatory)][string]$Path)
    $refuse = { param($reason) New-AppSiteFileResult -Ok $false -Reason $reason }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return (& $refuse 'The site file does not exist.') }
    $length = (Get-Item -LiteralPath $Path).Length
    if ($length -eq 0) { return (& $refuse 'The site file is empty.') }
    if ($length -gt $script:AppSiteFileMaxFileBytes) { return (& $refuse ('The file is larger than {0} KB. A site file is a few kilobytes; this is not a site file.' -f ($script:AppSiteFileMaxFileBytes / 1000))) }
    Add-Type -AssemblyName System.IO.Compression
    $parts = @{}
    $stream = $null
    $zip = $null
    try {
        try {
            $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
        }
        catch { return (& $refuse 'The file is not a valid zip file.') }
        $entries = @($zip.Entries)
        if ($entries.Count -gt $script:AppSiteFileEntryNames.Count) { return (& $refuse ('The file holds {0} entries; a site file holds exactly {1}.' -f $entries.Count, $script:AppSiteFileEntryNames.Count)) }
        foreach ($entry in $entries) {
            $name = [string]$entry.FullName
            if ($name.Contains('..') -or $name.IndexOfAny([char[]]@('/', '\', ':')) -ge 0 -or $name.StartsWith('~')) {
                return (& $refuse ("The entry name '{0}' is a path, not a plain file name. The file was refused and nothing was written." -f (Get-AppSiteFileText $name)))
            }
            if ($script:AppSiteFileEntryNames -cnotcontains $name) { return (& $refuse ("The entry '{0}' is not part of a site file. The file was refused." -f (Get-AppSiteFileText $name))) }
            if ($parts.ContainsKey($name)) { return (& $refuse ("The entry '{0}' appears twice. The file was refused." -f $name)) }
            if ($entry.Length -gt $script:AppSiteFileMaxEntryBytes) { return (& $refuse ("The entry '{0}' is larger than {1} KB. The file was refused." -f $name, ($script:AppSiteFileMaxEntryBytes / 1000))) }
            # The declared size can lie: read with a hard limit.
            $es = $entry.Open()
            $ms = New-Object System.IO.MemoryStream
            try {
                $buffer = New-Object byte[] 8192
                while (($n = $es.Read($buffer, 0, $buffer.Length)) -gt 0) {
                    if ($ms.Length + $n -gt $script:AppSiteFileMaxEntryBytes) { return (& $refuse ("The entry '{0}' is larger than {1} KB when unpacked. The file was refused." -f $name, ($script:AppSiteFileMaxEntryBytes / 1000))) }
                    $ms.Write($buffer, 0, $n)
                }
                $parts[$name] = $ms.ToArray()
            }
            finally { $es.Dispose(); $ms.Dispose() }
        }
    }
    catch { return (& $refuse 'The file is not a valid zip file.') }
    finally {
        if ($zip) { $zip.Dispose() }
        if ($stream) { $stream.Dispose() }
    }
    foreach ($required in $script:AppSiteFileEntryNames) {
        if (-not $parts.ContainsKey($required)) { return (& $refuse ("The entry '{0}' is missing. This is not a complete site file." -f $required)) }
    }

    $manifest = ConvertFrom-AppSiteFileJson -Bytes $parts['manifest.json']
    if (-not $manifest) { return (& $refuse 'manifest.json is not a JSON object.') }
    if ([string]$manifest.kind -cne $script:AppSiteFileKind) { return (& $refuse 'manifest.json is not the manifest of a site file (kind).') }
    $version = 0
    if (-not $manifest.PSObject.Properties['formatVersion'] -or -not [int]::TryParse([string]$manifest.formatVersion, [ref]$version)) { return (& $refuse 'manifest.json has no format version.') }
    if ($version -gt $script:AppSiteFileVersion) { return (& $refuse ('The file has format version {0}. This version of the application reads version {1}. Update the application.' -f $version, $script:AppSiteFileVersion)) }
    if ($version -lt 1) { return (& $refuse ('The file has format version {0}, which is not valid.' -f $version)) }

    $code = [string]$manifest.siteCode
    if (-not (Test-SuiteSiteCode -SiteCode $code) -or $code -cne $code.ToUpperInvariant()) {
        if ([string]::IsNullOrEmpty($code)) { return (& $refuse 'manifest.json has no site code.') }
        return (& $refuse ("The site code '{0}' in the file is not valid: use exactly three letters or digits, and not a reserved name." -f (Get-AppSiteFileText $code)))
    }

    if (-not $manifest.PSObject.Properties['entries'] -or $manifest.entries -is [string]) { return (& $refuse 'manifest.json lists no entries.') }
    $listed = @{}
    foreach ($e in @($manifest.entries)) {
        if (-not (Test-AppSiteFileObject $e)) { return (& $refuse 'manifest.json has an entry that is not an object.') }
        $en = [string]$e.name
        if (($en -cne 'settings.json' -and $en -cne 'scope.json') -or $listed.ContainsKey($en)) {
            return (& $refuse ("manifest.json lists the entry '{0}', which a site file does not have, or lists an entry twice." -f (Get-AppSiteFileText $en)))
        }
        $bytes = -1L
        if ($e.PSObject.Properties['bytes'] -and $e.bytes -isnot [string] -and $e.bytes -isnot [bool]) { try { $bytes = [long]$e.bytes } catch { $bytes = -1L } }
        $listed[$en] = @{ Hash = ([string]$e.sha256).ToLowerInvariant(); Bytes = $bytes }
    }
    foreach ($name in 'settings.json', 'scope.json') {
        if (-not $listed.ContainsKey($name)) { return (& $refuse ('manifest.json has no hash for {0}.' -f $name)) }
        if ($listed[$name].Hash -notmatch '^[0-9a-f]{64}$') { return (& $refuse ('The hash of {0} in manifest.json is not a SHA-256 value.' -f $name)) }
        if ((Get-AppSiteFileHash -Bytes $parts[$name]) -cne $listed[$name].Hash) { return (& $refuse ('The SHA-256 of {0} does not match manifest.json. The file was changed or damaged and was refused.' -f $name)) }
        if ($listed[$name].Bytes -ne $parts[$name].Length) { return (& $refuse ('The size of {0} does not match manifest.json. The file was refused.' -f $name)) }
    }

    # Allowlist: the settings hold the keys of the items and nothing else, and no secret-like name.
    $raw = ConvertFrom-AppSiteFileJson -Bytes $parts['settings.json']
    if (-not $raw) { return (& $refuse 'settings.json is not a JSON object.') }
    $allowedTop = @($script:AppSiteFileItems | ForEach-Object { $_.Keys } | ForEach-Object { $_.Split('.')[0] } | Select-Object -Unique)
    foreach ($p in @($raw.PSObject.Properties)) {
        if ($allowedTop -cnotcontains $p.Name) { return (& $refuse ('settings.json holds a setting that a site file does not carry ({0}). The file was refused.' -f (Get-AppSiteFileText $p.Name))) }
    }
    $secrets = @(Get-AppSiteFileSecretPath -Node $raw)
    if ($secrets.Count -gt 0) { return (& $refuse ('settings.json holds a value with a secret-like name ({0}). A site file never carries secrets; the file was refused.' -f (Get-AppSiteFileText $secrets[0]))) }
    $clean = New-Object psobject
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($item in $script:AppSiteFileItems) {
        $any = $false
        foreach ($key in $item.Keys) {
            $value = ConvertTo-AppSiteCopy -Value (Get-AppSiteFileValue -Object $raw -Path $key)
            if (Test-AppSiteFileEmpty -Value $value) { continue }
            Set-AppSiteFileValue -Object $clean -Path $key -Value $value
            $any = $true
        }
        if ($any) { $ids.Add($item.Id) }
    }
    if ((ConvertTo-AppSiteFileCanonical -Value $clean) -cne (ConvertTo-AppSiteFileCanonical -Value $raw)) { return (& $refuse 'settings.json holds a setting that a site file does not carry. The file was refused.') }

    $scope = ConvertFrom-AppSiteFileJson -Bytes $parts['scope.json']
    if (-not $scope -or -not $scope.PSObject.Properties['items'] -or $scope.items -is [string]) { return (& $refuse 'scope.json is not a scope manifest.') }
    $known = @($script:AppSiteFileItems | ForEach-Object { $_.Id })
    foreach ($s in @($scope.items)) {
        if (-not (Test-AppSiteFileObject $s) -or $known -cnotcontains [string]$s.id) { return (& $refuse 'scope.json names an item that this version does not know. The file was refused.') }
    }

    $content = [pscustomobject]@{
        SiteCode       = $code
        Label          = (ConvertTo-AppSiteFileLabel -Label ([string]$manifest.label))
        CreatedUtc     = [string]$manifest.createdUtc
        CreatedBy      = (Get-AppSiteFileText $manifest.createdBy)
        Settings       = $clean
        SettingsSha256 = $listed['settings.json'].Hash
        ItemIds        = @($ids.ToArray())
    }
    return (New-AppSiteFileResult -Ok $true -Content $content)
}

function Get-AppSiteFileNewName {
    # The folder name that an import of this file creates: the code, or the first free CODE~N when the code is in use.
    param([Parameter(Mandatory)]$Content)
    return (Get-SuiteFreeSiteFolderName -SiteCode $Content.SiteCode -ExistingNames @(Get-AppSiteList | ForEach-Object { $_.Name }))
}

function New-AppSiteFileImportResult {
    # Positional use after -Site: outcome, reason, rows, created.
    param([string]$Site, [Parameter(Position = 0)][string]$Result, [Parameter(Position = 1)][string]$Reason, [Parameter(Position = 2)]$Rows, [Parameter(Position = 3)][bool]$Created)
    # Windows PowerShell 5.1 fails on @() of a generic list of objects; ToArray() is safe.
    if ($Rows -is [System.Collections.Generic.List[object]]) { $list = $Rows.ToArray() } else { $list = @($Rows) }
    $written = 0
    foreach ($r in $list) { if ($r.Outcome -ceq 'Copied' -or $r.Outcome -ceq 'Replaced') { $written++ } }
    return [pscustomobject]@{ Outcome = $Result; Reason = $Reason; TargetSite = $Site; Created = $Created; Rows = $list; Written = $written }
}

function Invoke-AppSiteFileImport {
    <#
    .SYNOPSIS
        Plans (-DryRun) or runs the import of a read site file into a site folder: an existing site (merge), or the new site name.
    .DESCRIPTION
        Environment values (share, WSUS, SQL, provider) are off unless named in -ItemId. A value that the target already
        holds is kept unless its item is named in -ReplaceId; a replace keeps a verified backup of settings.json. A site that
        does not exist is created only under the name that Get-AppSiteFileNewName gives. The file's site code value is never written.
        Returns Outcome (Done, NothingToDo, Refused, Failed), Reason, TargetSite, Created, Written and Rows.
    #>
    param(
        [Parameter(Mandatory)]$Content,
        [Parameter(Mandatory)][string]$TargetSite,
        [string[]]$ItemId,
        [string[]]$ReplaceId = @(),
        [switch]$DryRun,
        [datetime]$UtcNow = [datetime]::UtcNow
    )
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $TargetSite
    if (-not $parsed -or $parsed.FolderName -cne $TargetSite) { return (New-AppSiteFileImportResult -Site $TargetSite -Result 'Refused' "The target site '$TargetSite' is not a site folder name." @() $false) }
    $folder = Get-SuiteSiteFolder -SiteCode $parsed.FolderName
    $creating = -not (Test-Path -LiteralPath $folder -PathType Container)
    if ($creating -and $TargetSite -cne (Get-AppSiteFileNewName -Content $Content)) {
        return (New-AppSiteFileImportResult -Site $TargetSite -Result 'Refused' "The site $TargetSite does not exist. A new site from this file is named $(Get-AppSiteFileNewName -Content $Content)." @() $false)
    }
    $targetPath = Join-Path $folder 'settings.json'
    $target = $null
    if (-not $creating -and (Test-Path -LiteralPath $targetPath -PathType Leaf)) {
        $target = Read-AppSiteJson -Path $targetPath
        if ($null -eq $target) { return (New-AppSiteFileImportResult -Site $TargetSite -Result 'Refused' "The settings of site $TargetSite cannot be read. Nothing was changed." @() $false) }
    }
    if ($null -eq $target) { $target = New-Object psobject }
    $targetHash = ''
    if (-not $creating -and (Test-Path -LiteralPath $targetPath -PathType Leaf)) { $targetHash = (Get-FileHash -LiteralPath $targetPath -Algorithm SHA256).Hash.ToLowerInvariant() }

    $selected = @($ItemId)
    if (-not $PSBoundParameters.ContainsKey('ItemId')) { $selected = @($script:AppSiteFileItems | Where-Object { -not $_.Environment } | ForEach-Object { $_.Id }) }
    $rows = New-Object System.Collections.Generic.List[object]
    $writes = New-Object System.Collections.Generic.List[object]
    foreach ($item in $script:AppSiteFileItems) {
        $isSelected = $selected -ccontains $item.Id
        $anySource = $false; $anyNew = $false; $anyConflict = $false
        $itemWrites = New-Object System.Collections.Generic.List[object]
        foreach ($key in $item.Keys) {
            $sourceValue = Get-AppSiteFileValue -Object $Content.Settings -Path $key
            if (Test-AppSiteFileEmpty -Value $sourceValue) { continue }
            $anySource = $true
            $writeKey = $key
            $targetValue = Get-AppSiteFileValue -Object $target -Path $key
            if ($key -ceq 'ProviderMachine' -and $target.PSObject.Properties['ProviderMachineName'] -and -not (Test-AppSiteFileEmpty -Value $target.ProviderMachineName)) {
                $writeKey = 'ProviderMachineName'
                $targetValue = $target.ProviderMachineName
            }
            if (Test-AppSiteFileEmpty -Value $targetValue) { $anyNew = $true; $itemWrites.Add(@{ Key = $writeKey; Value = $sourceValue }) }
            elseif ((ConvertTo-AppSiteFileCanonical -Value $targetValue) -ceq (ConvertTo-AppSiteFileCanonical -Value $sourceValue)) { $null = $true }
            else { $anyConflict = $true; $itemWrites.Add(@{ Key = $writeKey; Value = $sourceValue }) }
        }
        $state = 'Same'
        if (-not $anySource) { $state = 'NotInSource' } elseif ($anyConflict) { $state = 'Conflict' } elseif ($anyNew) { $state = 'New' }
        if (-not $isSelected) { $outcome = 'Skipped' }
        elseif ($state -eq 'NotInSource') { $outcome = 'NotInSource' }
        elseif ($state -eq 'Same') { $outcome = 'AlreadyDone' }
        elseif ($state -eq 'Conflict' -and ($ReplaceId -cnotcontains $item.Id)) { $outcome = 'Keep' }
        else {
            foreach ($w in $itemWrites) { $writes.Add([pscustomobject]@{ Key = $w.Key; Value = $w.Value; Replace = ($state -eq 'Conflict') }) }
            if ($state -eq 'Conflict') { $outcome = 'Replace' } else { $outcome = 'Copy' }
        }
        $rows.Add([pscustomobject]@{ Id = $item.Id; Label = $item.Label; Environment = [bool]$item.Environment; State = $state; Outcome = $outcome })
    }
    $pending = @($rows | Where-Object { $_.Outcome -in 'Copy', 'Replace' }).Count
    if ($DryRun) {
        $reason = ''
        if ($pending -eq 0) { $reason = 'Nothing to copy: the ticked items are already in the target, not set in the file, or kept.' }
        $planOutcome = 'NothingToDo'
        if ($pending -gt 0) { $planOutcome = 'Done' }
        return (New-AppSiteFileImportResult -Site $TargetSite -Result $planOutcome $reason $rows $creating)
    }
    if ($pending -eq 0) {
        foreach ($r in $rows) { if ($r.Outcome -ceq 'Keep') { $r.Outcome = 'Kept' } }
        return (New-AppSiteFileImportResult -Site $TargetSite -Result 'NothingToDo' 'Nothing changed: the ticked items are already in the target, not set in the file, or kept.' $rows $false)
    }

    try {
        if ($creating) {
            # The write of site.json creates the folder: after a lock timeout the site is still new, and a retry writes the label.
            Update-AppSiteIdentity -SiteName $parsed.FolderName -Label ([string]$Content.Label)
        }
        $updated = ConvertTo-AppSiteCopy -Value $target
        if ($null -eq $updated) { $updated = New-Object psobject }
        if (Test-AppSiteDatabaseAccountLost -SiteName $parsed.FolderName) { Add-AppSiteUnreadableAccount -Settings $updated }
        foreach ($w in $writes) { Set-AppSiteFileValue -Object $updated -Path $w.Key -Value (ConvertTo-AppSiteCopy -Value $w.Value) }
        if (@($writes | Where-Object { $_.Replace }).Count -gt 0 -and (Test-Path -LiteralPath $targetPath -PathType Leaf)) {
            $stamp = $UtcNow.ToString("yyyyMMdd'T'HHmmss'Z'", [Globalization.CultureInfo]::InvariantCulture)
            $backup = $targetPath + $script:AppSiteFileBackupInfix + $stamp
            for ($n = 2; Test-Path -LiteralPath $backup; $n++) { $backup = $targetPath + $script:AppSiteFileBackupInfix + $stamp + '-' + $n }
            Copy-Item -LiteralPath $targetPath -Destination $backup
            if ((Get-FileHash -LiteralPath $backup -Algorithm SHA256).Hash.ToLowerInvariant() -ne $targetHash) {
                Remove-Item -LiteralPath $backup -Force
                throw 'The backup of the target settings did not match its source.'
            }
            $old = @(Get-ChildItem -LiteralPath $folder -Filter ('settings.json' + $script:AppSiteFileBackupInfix + '*') | Sort-Object Name -Descending | Select-Object -Skip $script:AppSiteFileMaxBackups)
            foreach ($f in $old) { Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue }
        }
        $lock = Enter-SuiteFileLock -Path $targetPath
        if (-not $lock) { throw 'Another program holds the target settings. Try again.' }
        try {
            # The replace goes ahead only while the target file is still the file that was read: another save in between is not overwritten.
            $current = ''
            if (Test-Path -LiteralPath $targetPath -PathType Leaf) { $current = (Get-FileHash -LiteralPath $targetPath -Algorithm SHA256).Hash.ToLowerInvariant() }
            if ($current -ne $targetHash) { throw 'The target settings changed while the import ran.' }
            Write-AppSiteJson -Path $targetPath -Object $updated
        }
        finally { Exit-SuiteFileLock -Lock $lock }
        $check = Read-AppSiteJson -Path $targetPath
        foreach ($w in $writes) {
            if ((ConvertTo-AppSiteFileCanonical -Value (Get-AppSiteFileValue -Object $check -Path $w.Key)) -cne (ConvertTo-AppSiteFileCanonical -Value $w.Value)) {
                throw ('The value of {0} in the target does not match the file after the write.' -f $w.Key)
            }
        }
    }
    catch {
        $failure = $_.Exception.Message
        $failed = @($rows | ForEach-Object { if ($_.Outcome -in 'Copy', 'Replace') { $_.Outcome = 'Failed' }; $_ })
        return (New-AppSiteFileImportResult -Site $TargetSite -Result 'Failed' ($failure + ' The old target settings stay in use; run the import again.') $failed $false)
    }
    foreach ($r in $rows) {
        switch ($r.Outcome) { 'Copy' { $r.Outcome = 'Copied' } 'Replace' { $r.Outcome = 'Replaced' } 'Keep' { $r.Outcome = 'Kept' } }
    }
    $warning = ''
    try {
        $provider = @($writes | Where-Object { $_.Key -in 'ProviderMachine', 'ProviderMachineName' })[0]
        if ($provider -and -not [string]::IsNullOrWhiteSpace([string]$provider.Value)) { Update-AppSiteIdentity -SiteName $parsed.FolderName -Provider ([string]$provider.Value) }
        $logItems = foreach ($r in $rows) { [ordered]@{ id = $r.Id; outcome = $r.Outcome; state = $r.State } }
        Write-AppSiteJson -Path (Join-Path $folder $script:AppSiteFileLogName) -Object ([pscustomobject][ordered]@{
                schemaVersion = 1; sourceSite = $Content.SiteCode; sourceKind = 'file'
                importedUtc = $UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
                sourceSettingsSha256 = $Content.SettingsSha256
                targetSettingsSha256 = (Get-FileHash -LiteralPath $targetPath -Algorithm SHA256).Hash.ToLowerInvariant()
                items = @($logItems)
            })
    }
    catch { $warning = 'The provider list or the log could not be written (' + $_.Exception.Message + ').' }
    return (New-AppSiteFileImportResult -Site $TargetSite -Result 'Done' $warning $rows $creating)
}

function Read-AppSiteState {
    # The ConfigMgr state per packager of the active site: LastCmVersion, LastCmChecked, LastCmSite.
    $folder = Get-AppSiteFolder
    if (-not $folder) { return $null }
    return (Read-AppSiteJson -Path (Join-Path (Join-Path $folder 'state') 'app-state.json'))
}

function Save-AppSiteState {
    # Writes the per-packager ConfigMgr state of the active site. Keys that another app wrote stay.
    param([Parameter(Mandatory)][hashtable]$History)
    $folder = Get-AppSiteFolder
    if (-not $folder) { return }
    $path = Join-Path (Join-Path $folder 'state') 'app-state.json'
    $state = ConvertTo-AppSiteOrdered -Object (Read-AppSiteJson -Path $path)
    foreach ($name in $History.Keys) {
        $entry = $History[$name]
        $fresh = [ordered]@{}
        foreach ($key in $script:AppSiteStateKeys) {
            $value = $null
            if ($entry -is [System.Collections.IDictionary]) { if ($entry.Contains($key)) { $value = $entry[$key] } }
            elseif ($entry -and $entry.PSObject.Properties[$key]) { $value = $entry.$key }
            if ($null -ne $value) { $fresh[$key] = $value }
        }
        if ($fresh.Count -eq 0) { continue }
        $state[[string]$name] = [pscustomobject]$fresh
    }
    Write-AppSiteJson -Path $path -Object ([pscustomobject]$state)
}

# ---------------------------------------------------------------------------
# Packager history (per-app timestamps for batch/scheduled workflow)
# ---------------------------------------------------------------------------
# Storage lives under %LOCALAPPDATA%\AppPackager\app-history.json. It is NEVER
# inside the install folder and is auto-created on first use.
#
# Schema (top level is a dictionary keyed by packager base name, e.g. 'package-chrome'):
# {
#   "package-chrome": {
#     "LastChecked":      "2026-04-19T17:00:00Z",
#     "LastStaged":       "2026-04-19T17:05:00Z",
#     "LastPackaged":     "2026-04-19T17:10:00Z",
#     "LastKnownVersion": "140.0.7339.80",
#     "LastResult":       "Updated",    # Checked | NoChange | Updated | Failed
#     "LastCmChecked":    "2026-04-19T17:00:00Z",
#     "LastCmVersion":    "139.0.7258.66",
#     "VulnSummary":      { ... }       # Get-VulnerabilitySummary of AppPackagerVulnerability.psm1
#   },
#   ...
# }

Export-ModuleMember -Function Get-AppSiteScopedKey, Get-AppSiteName, Get-AppSiteFolder, Get-AppSiteSettings, Save-AppSiteSettings, Update-AppSiteIdentity, Set-AppActiveSite, Get-AppSiteList, Resolve-AppStartupSite, Initialize-AppSiteData, Merge-AppSiteIntoPreferenceData, Get-AppSiteDatabaseFileState, Test-AppSiteDatabasePasswordStored, Get-AppSiteDatabaseSideFile, ConvertTo-AppSiteCopy

function Merge-AppSiteStateIntoHistory {
    # In a site, the ConfigMgr state of a packager comes from the site state file only. A value that the
    # single-site history file still holds belongs to the site that the migration copied it to.
    param([Parameter(Mandatory)][hashtable]$History)
    foreach ($name in @($History.Keys)) {
        $entry = $History[$name]
        if ($entry -and $entry.PSObject -and $entry.PSObject.Properties) {
            foreach ($key in $script:AppSiteStateKeys) { if ($entry.PSObject.Properties[$key]) { $entry.PSObject.Properties.Remove($key) } }
        }
    }
    $state = Read-AppSiteState
    if (-not $state) { return }
    foreach ($p in $state.PSObject.Properties) {
        if (-not $p.Value -or -not $p.Value.PSObject) { continue }
        $entry = $History[$p.Name]
        if (-not $entry) {
            $entry = [pscustomobject]@{ LastChecked = $null; LastStaged = $null; LastPackaged = $null; LastKnownVersion = $null; LastResult = $null }
            $History[$p.Name] = $entry
        }
        foreach ($key in $script:AppSiteStateKeys) {
            if (-not $p.Value.PSObject.Properties[$key]) { continue }
            $value = $p.Value.$key
            if ($key -eq 'LastCmChecked') { $value = Convert-PackagerHistoryTimestampToString -Value $value }
            if ($entry -is [System.Collections.IDictionary]) { $entry[$key] = $value }
            else { $entry | Add-Member -NotePropertyName $key -NotePropertyValue $value -Force }
        }
    }
}

function Get-AppHistoryWithoutSiteState {
    # The history for the global file in a site: the ConfigMgr state goes to the site, and the values that the
    # file already holds stay as they are, because the old files are kept after the migration.
    param([Parameter(Mandatory)][hashtable]$History, [Parameter(Mandatory)][string]$Path)
    $onDisk = Read-AppSiteJson -Path $Path
    $out = [ordered]@{}
    foreach ($name in $History.Keys) {
        $entry = $History[$name]
        $copy = [ordered]@{}
        if ($entry -is [System.Collections.IDictionary]) { foreach ($k in $entry.Keys) { $copy[[string]$k] = $entry[$k] } }
        elseif ($entry -and $entry.PSObject) { foreach ($pp in $entry.PSObject.Properties) { $copy[$pp.Name] = $pp.Value } }
        foreach ($key in $script:AppSiteStateKeys) { $copy.Remove($key) }
        $old = $null
        if ($onDisk -and $onDisk.PSObject.Properties[$name]) { $old = $onDisk.$name }
        if ($old -and $old.PSObject) {
            foreach ($key in $script:AppSiteStateKeys) {
                if (-not $old.PSObject.Properties[$key]) { continue }
                $value = $old.$key
                if ($key -eq 'LastCmChecked') { $value = Convert-PackagerHistoryTimestampToString -Value $value }
                $copy[$key] = $value
            }
        }
        $out[[string]$name] = $copy
    }
    return $out
}

function Get-PackagerHistoryPath {
    <#
    .SYNOPSIS
        Returns the user-profile path where packager history is persisted.
    #>
    $dir = Join-Path $env:LOCALAPPDATA 'AppPackager'
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Join-Path $dir 'app-history.json'
}

function Write-FileBytesAtomic {
    <#
    .SYNOPSIS
        Writes a file through a temp file and a swap, so that a cut write never leaves a short file.
    .DESCRIPTION
        The bytes go to a temp file beside the target. File.Replace then swaps it in. The file that was there stays as
        <name>.bak: the last good copy that Read-JsonFileLastGood reads when the new file cannot be read. A failed swap
        throws and leaves the old file. With NoBackup the file that was there is not kept: use it when that file holds
        a secret in plain text.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][AllowEmptyCollection()][byte[]]$Bytes, [switch]$NoBackup)
    $dir = Split-Path -Path $Path -Parent
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $temp = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
    try {
        [System.IO.File]::WriteAllBytes($temp, $Bytes)
        if (Test-Path -LiteralPath $Path -PathType Leaf) {
            # A null backup name keeps no copy. PowerShell turns $null into an empty text for a string parameter, so the
            # null goes in as [NullString]::Value.
            if ($NoBackup) { [System.IO.File]::Replace($temp, $Path, [NullString]::Value) }
            else { [System.IO.File]::Replace($temp, $Path, ($Path + '.bak')) }
        }
        else { [System.IO.File]::Move($temp, $Path) }
        $temp = $null
    }
    finally { if ($temp -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
}

function Write-TextFileAtomic {
    <#
    .SYNOPSIS
        Writes a text file as UTF-8 with a byte order mark through Write-FileBytesAtomic.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][AllowEmptyString()][string]$Text, [switch]$NoBackup)
    $encoding = New-Object System.Text.UTF8Encoding($true)
    Write-FileBytesAtomic -Path $Path -Bytes ($encoding.GetPreamble() + $encoding.GetBytes($Text)) -NoBackup:$NoBackup
}

function Test-JsonFilePlainSecret {
    <#
    .SYNOPSIS
        Tells if a JSON file holds a value that is not empty in one of the named properties.
    .DESCRIPTION
        A name is a top-level property, or a path with dots to a property of an object (Vulnerability.NvdApiKey). A file
        that is missing or empty gives $false. A file that is not JSON is searched as text for the last name of the path
        with a value, so that a cut copy of a file with a secret is still found.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$Property)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $raw = [System.IO.File]::ReadAllText($Path)
    if ([string]::IsNullOrWhiteSpace($raw)) { return $false }
    $data = $null
    $parsed = $false
    try { $data = $raw | ConvertFrom-Json -ErrorAction Stop; $parsed = $true } catch { $parsed = $false }
    foreach ($name in $Property) {
        $parts = @($name -split '\.')
        if ($parsed) {
            $value = $data
            foreach ($part in $parts) {
                if ($null -eq $value -or $value -is [array] -or $value -is [string] -or -not $value.PSObject.Properties[$part]) { $value = $null; break }
                $value = $value.$part
            }
            if ($null -ne $value -and -not [string]::IsNullOrWhiteSpace([string]$value)) { return $true }
        }
        elseif ($raw -match ('"' + [regex]::Escape($parts[-1]) + '"\s*:\s*"[^"]')) { return $true }
    }
    return $false
}

function Remove-PlainSecretBackup {
    <#
    .SYNOPSIS
        Deletes the last good copy of a settings file (<name>.bak) when it holds a secret in plain text.
    .DESCRIPTION
        Write-TextFileAtomic keeps the file that was there as <name>.bak. When that file held a secret in plain text, the
        copy holds it too. Returns $true when the copy was deleted. A copy that holds no value in the named properties
        stays. A copy that cannot be deleted throws. With OnlyWhenFileReads, the copy also stays when the file itself
        cannot be read as JSON (missing, locked or cut): the copy is then the one that Read-JsonFileLastGood reads.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string[]]$Property, [switch]$OnlyWhenFileReads)
    $backup = $Path + '.bak'
    if ($OnlyWhenFileReads) {
        try { $data = [System.IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop } catch { return $false }
        if ($null -eq $data) { return $false }
    }
    if (-not (Test-JsonFilePlainSecret -Path $backup -Property $Property)) { return $false }
    Remove-Item -LiteralPath $backup -Force -ErrorAction Stop
    return $true
}

function Protect-JsonFilePlainSecret {
    <#
    .SYNOPSIS
        Writes a JSON settings file back with a plain secret protected for the current Windows user.
    .DESCRIPTION
        When the file holds a value in PlainProperty, the file is written again without that property and with the
        protected text in ProtectedProperty. A protected text that this user can read stays as it is. The write keeps no
        copy of the old file. Returns $true when the file was written, $false when it holds no plain secret.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$PlainProperty,
        [Parameter(Mandatory)][string]$ProtectedProperty
    )
    if (-not (Test-JsonFilePlainSecret -Path $Path -Property $PlainProperty)) { return $false }
    # The read and the write happen under the lock of the file, so that a save of another window is not overwritten.
    Invoke-WithFileLock -Path $Path -Script {
        if (-not (Test-JsonFilePlainSecret -Path $Path -Property $PlainProperty)) { return $false }
        $data = [System.IO.File]::ReadAllText($Path) | ConvertFrom-Json -ErrorAction Stop
        $protected = ''
        if ($data.PSObject.Properties[$ProtectedProperty]) { $protected = [string]$data.$ProtectedProperty }
        if ([string]::IsNullOrEmpty((Unprotect-AppPackagerSecret -Protected $protected))) {
            $protected = Protect-AppPackagerSecret -Text ([string]$data.$PlainProperty)
        }
        if ([string]::IsNullOrWhiteSpace($protected)) { throw ('The value of {0} could not be protected.' -f $PlainProperty) }
        $file = [ordered]@{ $ProtectedProperty = $protected }
        foreach ($entry in $data.PSObject.Properties) {
            if ($entry.Name -ne $PlainProperty -and $entry.Name -ne $ProtectedProperty) { $file[$entry.Name] = $entry.Value }
        }
        Write-TextFileAtomic -Path $Path -Text (ConvertTo-Json -InputObject ([pscustomobject]$file) -Depth 8) -NoBackup
        return $true
    }
}

function Get-TrustedSevenZipPath {
    <#
    .SYNOPSIS
        Returns the 7z.exe that a packager may start, or $null when no file passes the check.
    .DESCRIPTION
        The check is the one of Installer Analysis (Find-7ZipPath): the file version is 19.0 or newer, and the signature
        is valid or the file has no signature and is in Program Files. The path that the app detected
        (APP_PACKAGER_SEVENZIP) is tried first, then the 7-Zip folders in Program Files. The PATH is not used. The log
        names each file that is not used, with the reason.
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][AllowNull()][string]$PreferredPath = $env:APP_PACKAGER_SEVENZIP)
    if (-not (Get-Command -Name Find-7ZipPath -ErrorAction SilentlyContinue)) {
        Import-Module -Name (Join-Path $PSScriptRoot '..\Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Global -DisableNameChecking -ErrorAction Stop
    }
    return (Find-7ZipPath -PreferredPath $PreferredPath)
}

function Read-JsonFileLastGood {
    <#
    .SYNOPSIS
        Returns the parsed JSON of a file, or the last good copy when the file cannot be read.
    .DESCRIPTION
        A file that is missing gives $null. A file that is there but empty or not JSON is moved to <name>.corrupt-<time>,
        and <name>.bak (written by Write-TextFileAtomic) is read in its place and put back as the file. When neither reads,
        the result is $null and the corrupt file stays beside the path for a person to look at: the next save does not
        destroy it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    # Busy means that another program holds the file for a moment (a swap in progress): that is not a corrupt file.
    $parse = {
        param($file)
        for ($try = 0; $try -lt 6; $try++) {
            if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return [pscustomobject]@{ Ok = $false; Busy = $false } }
            try { $raw = [System.IO.File]::ReadAllText($file) }
            catch [System.IO.IOException] { Start-Sleep -Milliseconds 50; continue }
            catch [System.UnauthorizedAccessException] { Start-Sleep -Milliseconds 50; continue }
            catch { return [pscustomobject]@{ Ok = $false; Busy = $false } }
            if ([string]::IsNullOrWhiteSpace($raw)) { return [pscustomobject]@{ Ok = $false; Busy = $false } }
            try { return [pscustomobject]@{ Ok = $true; Busy = $false; Value = ($raw | ConvertFrom-Json -ErrorAction Stop) } }
            catch { return [pscustomobject]@{ Ok = $false; Busy = $false } }
        }
        return [pscustomobject]@{ Ok = $false; Busy = $true }
    }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    $main = & $parse $Path
    if ($main.Ok) { return $main.Value }
    if ($main.Busy) {
        # The file stays where it is. The last good copy answers for now.
        $held = & $parse ($Path + '.bak')
        if ($held.Ok) { return $held.Value }
        # An empty answer here would be saved over the file by the next change.
        throw (New-Object System.IO.IOException ('The file {0} is in use by another program. Try again.' -f (Split-Path -Leaf $Path)))
    }
    # The recovery changes files, so it runs under the lock of the file that a save takes. Another window can have saved a
    # good file since the read above: the file is read again under the lock before anything moves.
    $lock = $null
    if (Get-Command -Name Enter-SuiteFileLock -ErrorAction SilentlyContinue) {
        $lock = Enter-SuiteFileLock -Path $Path -TimeoutMs 2000
        if (-not $lock) {
            $held = & $parse ($Path + '.bak')
            if ($held.Ok) { return $held.Value }
            throw (New-Object System.IO.IOException ('The file {0} is in use by another program. Try again.' -f (Split-Path -Leaf $Path)))
        }
    }
    try {
        $again = & $parse $Path
        if ($again.Ok) { return $again.Value }
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
        $aside = '{0}.corrupt-{1}' -f $Path, (Get-Date).ToString('yyyyMMdd-HHmmss')
        $backup = & $parse ($Path + '.bak')
        $moved = $false
        if ($backup.Ok) {
            # The good copy is complete beside the file before the swap, and the swap keeps the unreadable file as $aside:
            # a stop in the middle leaves the old file or the new file, never a missing or short one.
            $temp = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
            try {
                [System.IO.File]::WriteAllBytes($temp, [System.IO.File]::ReadAllBytes($Path + '.bak'))
                [System.IO.File]::Replace($temp, $Path, $aside)
                $temp = $null; $moved = $true
            }
            catch { <# The good copy is read now; the next save writes the file again. #> $null = $_ }
            finally { if ($temp -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
            $asideText = $(if ($moved) { 'The unreadable file is ' + $aside + '.' } else { 'The unreadable file could not be replaced and stays in place.' })
            Write-Log ('{0} could not be read; the last good copy is used. {1}' -f $Path, $asideText) -Level WARN
            return $backup.Value
        }
        try { Move-Item -LiteralPath $Path -Destination $aside -Force -ErrorAction Stop; $moved = $true } catch { $null = $_ }
        $asideText = $(if ($moved) { 'The unreadable file is ' + $aside + '.' } else { 'The unreadable file could not be moved and stays in place.' })
        Write-Log ('{0} could not be read and no good copy exists. {1}' -f $Path, $asideText) -Level WARN
        return $null
    }
    finally { if ($lock) { Exit-SuiteFileLock -Lock $lock } }
}

function Invoke-WithFileLock {
    <#
    .SYNOPSIS
        Runs a script block while this process holds the named lock of one file (Enter-SuiteFileLock), so that two windows
        do not read, change and replace the file at the same time. A lock that is not free in time is an error.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][scriptblock]$Script, [int]$TimeoutMs = 10000)
    $lock = $null
    if (Get-Command -Name Enter-SuiteFileLock -ErrorAction SilentlyContinue) {
        $lock = Enter-SuiteFileLock -Path $Path -TimeoutMs $TimeoutMs
        if (-not $lock) { throw ('Another program holds the file {0}. Try again.' -f (Split-Path -Leaf $Path)) }
    }
    try { & $Script } finally { if ($lock) { Exit-SuiteFileLock -Lock $lock } }
}

function Convert-PackagerHistoryTimestampToString {
    param($Value)

    if ($Value -is [datetime]) {
        return ([datetime]$Value).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    }

    return $Value
}

function Read-PackagerHistory {
    <#
    .SYNOPSIS
        Loads the packager history dictionary. Returns an empty hashtable if
        the file doesn't exist or is unreadable.
    #>
    $path = Get-PackagerHistoryPath
    if (-not (Test-Path -LiteralPath $path)) { return @{} }
    try {
        # A file that is cut or not JSON is set aside and the last good copy is read: an empty table here would be saved over the history.
        $obj  = Read-JsonFileLastGood -Path $path
        if ($null -eq $obj) { return @{} }
        $hash = @{}
        foreach ($p in $obj.PSObject.Properties) {
            $entry = $p.Value
            if ($entry -and $entry.PSObject -and $entry.PSObject.Properties) {
                foreach ($datePropName in @('LastChecked','LastStaged','LastPackaged','LastCmChecked')) {
                    $dateProp = $entry.PSObject.Properties[$datePropName]
                    if ($dateProp) {
                        $dateProp.Value = Convert-PackagerHistoryTimestampToString -Value $dateProp.Value
                    }
                }
            }
            $hash[$p.Name] = $entry
        }
        if (Get-AppSiteName) { Merge-AppSiteStateIntoHistory -History $hash }
        return $hash
    }
    catch [System.IO.IOException] {
        # A file that is in use gives no empty table: a change that starts from one would replace the history.
        throw
    }
    catch {
        Write-Log ("Read-PackagerHistory: could not read {0}: {1}" -f $path, $_.Exception.Message) -Level WARN
        return @{}
    }
}

function Save-PackagerHistory {
    <#
    .SYNOPSIS
        Writes the history dictionary back to disk as UTF-8 JSON.
    .PARAMETER History
        Hashtable keyed by packager base name.
    #>
    param([Parameter(Mandatory)][hashtable]$History)
    $path = Get-PackagerHistoryPath
    try {
        $toWrite = $History
        if (Get-AppSiteName) {
            Save-AppSiteState -History $History
            $toWrite = Get-AppHistoryWithoutSiteState -History $History -Path $path
        }
        $text = ($toWrite | ConvertTo-Json -Depth 6)
        $target = $path
        Invoke-WithFileLock -Path $target -Script { Write-TextFileAtomic -Path $target -Text $text }
    }
    catch {
        Write-Log ("Save-PackagerHistory: could not write {0}: {1}" -f $path, $_.Exception.Message) -Level ERROR
        throw
    }
}

function Update-PackagerHistoryData {
    <#
    .SYNOPSIS
        Changes the history dictionary while this process holds the history lock: read, Change, save.
    .DESCRIPTION
        Change gets the dictionary that Read-PackagerHistory returns and the Arguments hashtable (its values are passed in,
        because a script block that runs from a module does not see the variables of its caller). Two windows, or the run
        and the window, do not replace each other's change. Unlike Update-PackagerHistory it also writes while a run is
        aborted: a Cancel in the middle of a publish has to leave its mark.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][scriptblock]$Change, [hashtable]$Arguments = @{})
    $lock = $null
    if (Get-Command -Name Enter-SuiteFileLock -ErrorAction SilentlyContinue) {
        $lock = Enter-SuiteFileLock -Path (Get-PackagerHistoryPath)
        if (-not $lock) { throw 'Another program holds the history file. Try again.' }
    }
    try {
        $history = Read-PackagerHistory
        [void](& $Change $history $Arguments)
        Save-PackagerHistory -History $history
    }
    finally { if ($lock) { Exit-SuiteFileLock -Lock $lock } }
}

function Get-PackagerHistoryActedVersion {
    <#
    .SYNOPSIS
        The version a history entry shows as done for one kind of run, or ''
        when none is on record.

    .DESCRIPTION
        Checked: the newest version seen. Staged and Packaged: the version a
        completed stage or publish recorded, for the same scope when both
        sides name one. An entry written before these versions were recorded
        counts only when its stage or publish is not older than its latest
        check; otherwise a later check may have seen a newer version and the
        entry cannot say which one was built.
    #>
    param(
        $Entry,
        [Parameter(Mandatory)][ValidateSet('Checked', 'Staged', 'Packaged')][string]$Event,
        [string]$Scope = ''
    )

    if ($null -eq $Entry) { return '' }
    $read = {
        param($name)
        if ($Entry -is [System.Collections.IDictionary]) { if ($Entry.Contains($name)) { return $Entry[$name] }; return $null }
        if ($Entry.PSObject.Properties[$name]) { return $Entry.$name }
        return $null
    }

    $known = [string](& $read 'LastKnownVersion')
    if ($Event -eq 'Checked') { return $known }

    $recorded = [string](& $read "Last${Event}Version")
    if ($recorded) {
        $recordedScope = [string](& $read "Last${Event}Scope")
        if ($Scope -and $recordedScope -and $recordedScope -ne $Scope) { return '' }
        return $recorded
    }

    $when = [string](& $read "Last$Event")
    if (-not $when) { return '' }
    $checked = [string](& $read 'LastChecked')
    if ($checked -and [string]::CompareOrdinal($when, $checked) -lt 0) { return '' }
    return $known
}

function Update-PackagerHistory {
    <#
    .SYNOPSIS
        Records an event against a packager in the history file.
    .PARAMETER PackagerName
        Script base name without extension, for example 'package-chrome'.
    .PARAMETER Event
        What happened: Checked | Staged | Packaged | CmChecked | VulnChecked.
        CmChecked records the version ConfigMgr holds (LastCmVersion,
        LastCmChecked) and leaves LastKnownVersion alone. VulnChecked stores
        the -Data summary as VulnSummary.
    .PARAMETER Version
        Version string associated with the event (the latest version checked,
        staged, or packaged; the ConfigMgr version for CmChecked). Optional
        for non-version events.
    .PARAMETER Result
        Outcome classification used by the summary: Checked | NoChange |
        Updated | Failed. Optional.
    .PARAMETER Data
        VulnChecked: the summary from Get-VulnerabilitySummary, stored as
        VulnSummary. CmChecked: a SiteCode entry, stored as LastCmSite.
        Ignored for other events.
    .PARAMETER Scope
        Staged and Packaged: where the version went (the staging root, or the
        site and share). A later run compares it before it treats that version
        as already done for its own destination.
    #>
    param(
        [Parameter(Mandatory)][string]$PackagerName,
        [Parameter(Mandatory)][ValidateSet('Checked','Staged','Packaged','CmChecked','VulnChecked')][string]$Event,
        [string]$Version,
        [ValidateSet('Checked','NoChange','Updated','Failed')][string]$Result,
        [System.Collections.IDictionary]$Data,
        [string]$Scope = ''
    )
    # A product that Cancel stopped in flight leaves no trace in the history (the run reverts its row).
    if (Test-RunAborted) { return }

    # Two windows, or the background run and the window, do not read, change and replace the file at the same time.
    $historyLock = $null
    if (Get-Command -Name Enter-SuiteFileLock -ErrorAction SilentlyContinue) {
        $historyLock = Enter-SuiteFileLock -Path (Get-PackagerHistoryPath)
        if (-not $historyLock) { throw 'Another program holds the history file. Try again.' }
    }
    try {
        $history = Read-PackagerHistory
        if (-not $history.ContainsKey($PackagerName)) {
            $history[$PackagerName] = [pscustomobject]@{
                LastChecked      = $null
                LastStaged       = $null
                LastPackaged     = $null
                LastKnownVersion = $null
                LastResult       = $null
            }
        }
        $entry = $history[$PackagerName]

        # PSCustomObject from ConvertFrom-Json is read-only for property-set; normalize to hashtable-like.
        if ($entry -isnot [hashtable]) {
            $h = @{}
            foreach ($p in $entry.PSObject.Properties) { $h[$p.Name] = $p.Value }
            $entry = $h
            $history[$PackagerName] = $entry
        }

        $nowUtc = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        switch ($Event) {
            'Checked'     { $entry['LastChecked']  = $nowUtc }
            'Staged'      { $entry['LastStaged']   = $nowUtc }
            'Packaged'    { $entry['LastPackaged'] = $nowUtc }
            'CmChecked'   {
                $entry['LastCmChecked'] = $nowUtc
                $entry['LastCmVersion'] = $(if ($PSBoundParameters.ContainsKey('Version')) { [string]$Version } else { '' })
                if ($Data -and $Data.Contains('SiteCode')) { $entry['LastCmSite'] = [string]$Data['SiteCode'] }
            }
            'VulnChecked' {
                $entry['VulnSummary'] = $(if ($Data) { [pscustomobject]$Data } else { $null })
            }
        }
        if ($Event -notin @('CmChecked', 'VulnChecked') -and $PSBoundParameters.ContainsKey('Version') -and -not [string]::IsNullOrWhiteSpace($Version)) {
            $entry['LastKnownVersion'] = $Version
        }
        # LastKnownVersion is the newest version seen; these two are the versions
        # a stage or a publish actually completed for, which is what decides
        # whether a run still has work to do.
        if ($Event -in @('Staged', 'Packaged') -and -not [string]::IsNullOrWhiteSpace($Version)) {
            $entry["Last${Event}Version"] = $Version
            $entry["Last${Event}Scope"]   = $Scope
        }
        if ($PSBoundParameters.ContainsKey('Result')) {
            $entry['LastResult'] = $Result
        }

        Save-PackagerHistory -History $history
    }
    finally { if ($historyLock) { Exit-SuiteFileLock -Lock $historyLock } }
}


# ---------------------------------------------------------------------------
# Ad-hoc drop intake: analyze a dropped installer, stage it through the
# normal manifest path, optionally graduate it into the packager catalog.
# ---------------------------------------------------------------------------

function Get-InstallerAnalysis {
    <#
    .SYNOPSIS
        Runs the vendored installer analysis over one file and returns the
        deployment-relevant digest.

    .DESCRIPTION
        Orchestrates InstallerAnalysisCommon (vendored at
        ..\Lib\InstallerAnalysisCommon): engine identification by binary
        signature, MSI properties when applicable, package metadata,
        silent-switch prediction, and the aggregated deployment fields.
        Confidence is the roadmap's gate: MSI-derived identity is
        authoritative; everything else is predicted and requires operator
        confirmation before Package.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Returns the aggregate analysis for one installer.')]
    param(
        [Parameter(Mandatory)][string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Installer not found: $Path"
    }
    if (-not (Get-Module -Name InstallerAnalysisCommon)) {
        Import-Module -Name (Join-Path $PSScriptRoot '..\Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Global -DisableNameChecking
    }

    $fileInfo = Get-InstallerFileInfo -Path $Path
    $type     = Get-InstallerType -Path $Path

    $msiProps = $null
    $msiSummary = $null
    if ($type -eq 'MSI') {
        $msiProps   = Get-MsiProperties -MsiPath $Path
        $msiSummary = Get-MsiSummaryInfo -MsiPath $Path
    }
    $pkgMeta  = Get-PackageMetadataFor -Path $Path -InstallerType $type
    $switches = Get-SilentSwitches -InstallerType $type -FilePath $Path -MsiProperties $msiProps -PackageMetadata $pkgMeta
    $fields   = Get-DeploymentFields -FileInfo $fileInfo -MsiProperties $msiProps -Switches $switches `
        -PackageMetadata $pkgMeta -InstallerType $type -MsiSummary $msiSummary

    $productCode = ''
    if ($msiProps -and $msiProps.Contains('ProductCode')) { $productCode = [string]$msiProps['ProductCode'] }

    # Get-SilentSwitches returns full command lines; the wrapper generators
    # want bare arguments, so strip the leading installer filename.
    $installCommand   = if ($switches) { [string]$switches.Install }   else { '' }
    $uninstallCommand = if ($fields -and $fields.SilentUninstallString) { [string]$fields.SilentUninstallString } elseif ($switches) { [string]$switches.Uninstall } else { '' }
    $installArgs = ''
    $uninstallArgs = ''
    if ($type -eq 'MSI') {
        $installArgs   = '/qn /norestart'
        $uninstallArgs = '/qn /norestart'
    }
    else {
        $fileNameEscaped = [regex]::Escape((Split-Path -Leaf $Path))
        if ($installCommand -match ('^"?' + $fileNameEscaped + '"?\s+(?<args>\S.*)$')) {
            $installArgs = $Matches['args'].Trim()
        }
    }

    # Install context and registry placement: an NSIS header names the ARP
    # hive and the 32/64-bit view the script wrote under; other formats
    # fall back to the predicted key's hive prefix.
    $installContext = ''
    $registryHive   = ''
    $registryView   = ''
    $installDir     = ''
    $metaProp = { param($name) if ($pkgMeta -and $pkgMeta.PSObject.Properties[$name]) { [string]$pkgMeta.$name } else { '' } }
    if ($pkgMeta) {
        $installContext = & $metaProp 'InstallContext'
        # Format metadata spells the context in prose ('Per-user');
        # every consumer downstream compares against PerUser/PerMachine.
        if ($installContext -match '^Per-?user$')        { $installContext = 'PerUser' }
        elseif ($installContext -match '^Per-?machine$') { $installContext = 'PerMachine' }
        $registryHive   = & $metaProp 'RegistryHive'
        $registryView   = & $metaProp 'RegistryView'
        $installDir     = & $metaProp 'InstallDirWindows'
    }
    $predictedKey = [string]$fields.UninstallRegistryKey
    if (-not $registryHive -and $predictedKey -match '^(HKLM|HKCU):') { $registryHive = $Matches[1] }
    if (-not $registryView -and $predictedKey -match '(?i)\\WOW6432Node\\') { $registryView = '32' }
    $scriptDerived = ($pkgMeta -and $pkgMeta.PSObject.Properties['HeaderAvailable'] -and $pkgMeta.HeaderAvailable)
    # The manifest decides the context only for an installer whose format
    # says nothing about it: Inno Setup, WiX Burn and BitRock stubs are
    # asInvoker and elevate themselves at run time, and NSIS and Inno
    # headers carry the context outright.
    $manifestDecides = ($type -eq 'Unknown')
    if (-not $installContext) {
        if ($registryHive -eq 'HKCU') { $installContext = 'PerUser' }
        elseif ($manifestDecides -and $fileInfo.PSObject.Properties['RequestedExecutionLevel'] -and $fileInfo.RequestedExecutionLevel -eq 'asInvoker') { $installContext = 'PerUser' }
        elseif ($registryHive -eq 'HKLM' -or $type -eq 'MSI') { $installContext = 'PerMachine' }
    }
    # A convention-predicted HKLM key for an installer that runs without
    # elevation lands under HKCU, where no WOW6432Node redirection applies.
    if ($installContext -eq 'PerUser' -and -not $scriptDerived -and $type -ne 'MSI' -and $predictedKey -match '^HKLM:') {
        $predictedKey = ($predictedKey -replace '^HKLM:', 'HKCU:') -replace '(?i)\\WOW6432Node\\', '\'
        $registryHive = 'HKCU'
        $registryView = ''
    }

    # Install modes: a switchable installer (NSIS with /allusers, Inno Setup
    # with the command-line override) carries one resolved branch per mode;
    # the top-level fields describe the default branch.
    $installModes = @()
    $installMode = ''
    $modeVariants = @{}
    if ($pkgMeta -and $pkgMeta.PSObject.Properties['InstallModes'] -and $pkgMeta.InstallModes) {
        $installModes = @($pkgMeta.InstallModes)
        $installMode = & $metaProp 'InstallMode'
        if ($pkgMeta.PSObject.Properties['ModeVariants'] -and $pkgMeta.ModeVariants) { $modeVariants = $pkgMeta.ModeVariants }
    }
    if (-not $installMode) { $installMode = if ($installContext -eq 'PerMachine') { 'AllUsers' } elseif ($installContext -eq 'PerUser') { 'CurrentUser' } else { '' } }

    # A Velopack setup stub's own PE architecture can differ from the
    # application it carries; the deployment describes the application.
    $architecture = if ($msiSummary -and $msiSummary.Architecture) { [string]$msiSummary.Architecture } else { [string]$fileInfo.Architecture }
    $metaArchitecture = & $metaProp 'Architecture'
    if ($type -eq 'Velopack' -and $metaArchitecture -in @('x86', 'x64', 'arm64')) { $architecture = $metaArchitecture }

    [pscustomobject]@{
        Path                 = (Resolve-Path -LiteralPath $Path).Path
        FileName             = Split-Path -Leaf $Path
        InstallerType        = $type
        AppName              = [string]$fields.DisplayName
        Publisher            = [string]$fields.Vendor
        SoftwareVersion      = [string]$fields.DisplayVersion
        ProductCode          = $productCode
        InstallArgs          = $installArgs
        UninstallArgs        = $uninstallArgs
        InstallCommand       = $installCommand
        UninstallCommand     = $uninstallCommand
        UninstallRegistryKey = $predictedKey
        UninstallRegistryHive = $registryHive
        RegistryView         = $registryView
        InstallDir           = $installDir
        InstallContext       = $installContext
        InstallMode          = $installMode
        InstallModes         = $installModes
        ModeVariants         = $modeVariants
        RequestedExecutionLevel = if ($fileInfo.PSObject.Properties['RequestedExecutionLevel']) { [string]$fileInfo.RequestedExecutionLevel } else { '' }
        Architecture         = $architecture
        Confidence           = if ($type -eq 'MSI') { 'Authoritative' } else { 'Predicted' }
        Switches             = $switches
        Fields               = $fields
        PackageMetadata      = $pkgMeta
    }
}

function Assert-ArpDetectionKey {
    <#
    .SYNOPSIS
        Throws when the staged installer names a different ARP key or registry
        view than the detection clause.
    .DESCRIPTION
        The clause carries a literal key confirmed on a client. A vendor that
        renames the key or moves it between registry views in a later build
        would otherwise stage a rule that can never evaluate true.
    #>
    param(
        [Parameter(Mandatory)][string]$InstallerPath,
        [Parameter(Mandatory)][string]$ExpectedKey,
        [Parameter(Mandatory)][bool]$Is64BitView
    )

    $analysis = Get-InstallerAnalysis -Path $InstallerPath
    $decoded  = [string]$analysis.UninstallRegistryKey
    if ([string]::IsNullOrWhiteSpace($decoded)) {
        Write-Log "Installer header names no ARP key; detection keeps the confirmed literal." -Level WARN
        return
    }

    $relative = $decoded -replace '^HK(LM|CU):\\', ''
    $relative = $relative -replace '(?i)^SOFTWARE\\WOW6432Node\\', 'SOFTWARE\'
    if ($relative -ne $ExpectedKey) {
        throw "Installer registers '$relative' but detection expects '$ExpectedKey'."
    }

    $decodedView = [string]$analysis.RegistryView
    if ($decodedView) {
        $decoded64 = ($decodedView -ne '32')
        if ($decoded64 -ne $Is64BitView) {
            throw "Installer writes its ARP key in the $decodedView-bit view but detection expects the other view."
        }
    }
}

Export-ModuleMember -Function Assert-ArpDetectionKey
function Set-InstallerAnalysisMode {
    <#
    .SYNOPSIS
        Returns a copy of an installer analysis with every mode-dependent
        field taken from one install mode's branch.
    .DESCRIPTION
        Install arguments and command, uninstall command, install folder,
        ARP key with hive and view, and install context all come from the
        branch the installer script resolves for that mode, so a stage built
        from the copy never pairs a per-machine install with a per-user
        uninstall or detection. Throws when the analysis does not offer the
        requested mode.
    #>
    param(
        [Parameter(Mandatory)][PSCustomObject]$Analysis,
        [Parameter(Mandatory)][ValidateSet('CurrentUser', 'AllUsers')][string]$Mode
    )

    $variants = if ($Analysis.PSObject.Properties['ModeVariants'] -and $Analysis.ModeVariants) { $Analysis.ModeVariants } else { @{} }
    if (-not $variants.ContainsKey($Mode)) {
        throw ("Installer '{0}' offers install mode(s) {1}, not {2}." -f $Analysis.FileName, (@($Analysis.InstallModes) -join ', '), $Mode)
    }
    $branch = $variants[$Mode]

    $copy = $Analysis.PSObject.Copy()
    $copy.InstallMode          = $Mode
    $copy.InstallArgs          = [string]$branch.InstallArgs
    $copy.InstallCommand       = ('"' + $Analysis.FileName + '" ' + [string]$branch.InstallArgs).Trim()
    $copy.UninstallCommand     = [string]$branch.SilentUninstallCommand
    $copy.UninstallRegistryKey = [string]$branch.UninstallRegistryKey
    $copy.UninstallRegistryHive = [string]$branch.RegistryHive
    $copy.RegistryView         = [string]$branch.RegistryView
    $copy.InstallDir           = [string]$branch.InstallDirWindows
    $copy.InstallContext       = [string]$branch.InstallContext
    return $copy
}

function New-AdHocStage {
    <#
    .SYNOPSIS
        Stages a dropped installer as a versioned content folder with
        wrappers and a stage manifest - the same shape every packager
        produces, so Package consumes it unchanged.

    .DESCRIPTION
        Layout: <DownloadRoot>\<AppFolder>\<Version>\ holding the installer,
        the install/uninstall wrapper set, and stage-manifest.json with
        SHA256 hashes. Detection is RegistryKeyValue on the ARP key: the
        ProductCode key for an MSI (deterministic), or the analysis-
        predicted uninstall key otherwise (operator-confirmed upstream).
    #>
    param(
        [Parameter(Mandatory)]$Analysis,
        [Parameter(Mandatory)][string]$DownloadRoot,
        [string]$AppName,
        [string]$Publisher,
        [string]$SoftwareVersion,
        [string]$InstallArgs,
        [string]$UninstallArgs,
        [string]$UninstallCommand
    )

    if (-not $AppName)         { $AppName         = [string]$Analysis.AppName }
    if (-not $Publisher)       { $Publisher       = [string]$Analysis.Publisher }
    if (-not $SoftwareVersion) { $SoftwareVersion = [string]$Analysis.SoftwareVersion }
    if (-not $InstallArgs)     { $InstallArgs     = [string]$Analysis.InstallArgs }
    if (-not $PSBoundParameters.ContainsKey('UninstallArgs') -or $null -eq $UninstallArgs) { $UninstallArgs = [string]$Analysis.UninstallArgs }
    if ([string]::IsNullOrWhiteSpace($AppName))         { throw 'Ad-hoc stage requires an application name.' }
    if ([string]::IsNullOrWhiteSpace($SoftwareVersion)) { throw 'Ad-hoc stage requires a version.' }
    if ($Analysis.InstallerType -eq 'MSP') {
        throw 'MSI patches (.msp) are not supported for ad-hoc staging; they apply against an installed base MSI, not as a standalone deployment.'
    }
    if ($Analysis.InstallerType -ne 'MSI' -and [string]::IsNullOrWhiteSpace($InstallArgs)) {
        throw 'Ad-hoc stage requires install arguments for a non-MSI installer.'
    }
    if ([string]::IsNullOrWhiteSpace($Publisher))       { $Publisher = 'Unknown' }

    $installerName = [string]$Analysis.FileName
    # Wrapper .ps1 files are written -Encoding ASCII (deployment targets read
    # them with Windows PowerShell defaults); a non-ASCII filename would be
    # silently mangled inside the wrapper and fail only on target devices.
    if ($installerName -match '[^\x00-\x7F]') {
        throw "Installer filename contains non-ASCII characters; rename the file to plain ASCII before staging: $installerName"
    }

    # Folder-name sanitation: identity fields become path segments. A value
    # that sanitizes to nothing must not silently collapse into the parent
    # folder (Join-Path with '' returns the parent).
    $vendorFolder = ConvertTo-SafePathSegment $Publisher
    $appFolder    = ConvertTo-SafePathSegment $AppName
    $versionFolder = ConvertTo-SafePathSegment $SoftwareVersion
    if ([string]::IsNullOrWhiteSpace($vendorFolder))  { $vendorFolder = 'Unknown' }
    if ([string]::IsNullOrWhiteSpace($appFolder))     { throw "Application name '$AppName' contains no usable path characters." }
    if ([string]::IsNullOrWhiteSpace($versionFolder)) { throw "Version '$SoftwareVersion' contains no usable path characters." }

    $baseRoot = Join-Path (Join-Path $DownloadRoot $vendorFolder) $appFolder
    $stagedPath = Join-Path $baseRoot $versionFolder
    Assert-PathUnderRoot -Path $stagedPath -Root $DownloadRoot
    Initialize-Folder -Path $stagedPath
    $stagedInstaller = Join-Path $stagedPath $installerName
    Copy-Item -LiteralPath $Analysis.Path -Destination $stagedInstaller -Force
    Write-Log "Staged dropped installer     : $stagedInstaller"

    $isMsi = ($Analysis.InstallerType -eq 'MSI')
    # New-ExeWrapperContent interpolates InstallArgs/UninstallArgs into an
    # @() literal, so plain space-separated args become a quoted element list.
    $toArgList = {
        param($s)
        (($s -split '\s+') | Where-Object { $_ } | ForEach-Object { "'" + (ConvertTo-SingleQuotedContent $_) + "'" }) -join ', '
    }
    if ($isMsi) {
        # The wrapper already passes /i, /x, /qn and /norestart; whatever else
        # the operator entered (MSI properties, transforms) rides along.
        $toMsiExtras = {
            param($s)
            @([regex]::Matches([string]$s, '(?:[^\s"]+|"[^"]*")+') | ForEach-Object { $_.Value } |
                Where-Object { $_ -notmatch '^(?i)[/-](qn|qb|qr|qf|q|quiet|passive|norestart|i|x)$' })
        }
        $wrapperContent = New-MsiWrapperContent -MsiFileName $installerName `
            -ExtraInstallArgs (& $toMsiExtras $InstallArgs) `
            -ExtraUninstallArgs (& $toMsiExtras $UninstallArgs)
    }
    else {
        if ([string]::IsNullOrWhiteSpace($UninstallCommand)) { $UninstallCommand = [string]$Analysis.UninstallCommand }
        # Split "path args" into -FilePath and -ArgumentList halves; the path
        # may be quoted (analysis emits '"uninstall.exe" /S').
        $uninstallExe  = $UninstallCommand
        $uninstallTail = $UninstallArgs
        if ($UninstallCommand -match '^\s*"(?<exe>[^"]+)"\s*(?<tail>.*)$' -or
            $UninstallCommand -match '^\s*(?<exe>\S+)\s+(?<tail>.+)$') {
            $uninstallExe = $Matches['exe']
            if ([string]::IsNullOrWhiteSpace($uninstallTail)) { $uninstallTail = $Matches['tail'].Trim() }
        }
        if ([string]::IsNullOrWhiteSpace($uninstallExe)) {
            # Wrapper still ships; the operator-visible manifest carries the
            # gap so the generated uninstall is an explicit no-op, not a lie.
            $uninstallExe = 'cmd.exe'
            $uninstallTail = '/c exit 0'
        }
        $wrapperContent = New-ExeWrapperContent -InstallerFileName $installerName `
            -InstallArgs (& $toArgList $InstallArgs) `
            -UninstallCommand $uninstallExe `
            -UninstallArgs (& $toArgList $uninstallTail)
    }
    Write-ContentWrappers -OutputPath $stagedPath `
        -InstallPs1Content $wrapperContent.Install `
        -UninstallPs1Content $wrapperContent.Uninstall

    $is64 = ([string]$Analysis.Architecture) -notmatch '^(x86|Intel)$'
    $hive = 'LocalMachine'
    if ($isMsi -and $Analysis.ProductCode) {
        $arpRelative = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\' + $Analysis.ProductCode
    }
    else {
        # Analysis predicts a full hive path; the manifest wants the
        # hive-relative form. A WOW6432Node prediction means a 32-bit view.
        $predictedKey = [string]$Analysis.UninstallRegistryKey
        if ($predictedKey -match '^HKCU:') { $hive = 'CurrentUser' }
        $arpRelative = $predictedKey -replace '^HK(LM|CU):\\', ''
        if ($arpRelative -match '(?i)\\?WOW6432Node\\') {
            $arpRelative = $arpRelative -replace '(?i)WOW6432Node\\', ''
            $is64 = $false
        }
        elseif ($Analysis.PSObject.Properties['RegistryView'] -and [string]$Analysis.RegistryView -eq '32') {
            $is64 = $false
        }
        if ([string]::IsNullOrWhiteSpace($arpRelative)) {
            $arpRelative = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\' + $AppName
        }
    }

    # A per-user installer writes under the invoking user's profile and
    # HKCU, so the deployment type must install and detect in the user
    # context; a system-context run would land in the SYSTEM profile and
    # never satisfy an HKCU detection.
    $perUser = ($Analysis.PSObject.Properties['InstallContext'] -and [string]$Analysis.InstallContext -eq 'PerUser') -or ($hive -eq 'CurrentUser')
    if ($perUser -and $hive -ne 'CurrentUser' -and -not $isMsi -and $arpRelative -match '(?i)^SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\') {
        $hive = 'CurrentUser'
    }

    $manifest = @{
        AppName         = $AppName
        Publisher       = $Publisher
        SoftwareVersion = $SoftwareVersion
        InstallerFile   = $installerName
        InstallerType   = if ($isMsi) { 'MSI' } else { 'EXE' }
        DetectedEngine  = [string]$Analysis.InstallerType
        InstallArgs     = $InstallArgs
        UninstallArgs   = $UninstallArgs
        UninstallCommand = if ($isMsi) { '' } else { $UninstallCommand }
        ProductCode     = [string]$Analysis.ProductCode
        # The workbench and the Intune adapter read architecture off the
        # manifest; a BYO app has no packager script header to fall back on.
        Architecture    = $(if ([string]$Analysis.Architecture -match '^(?i)(arm64|aarch64)$') { 'arm64' } elseif ($is64) { 'x64' } else { 'x86' })
        RunningProcess  = @()
        AdHocSource     = [string]$Analysis.Path
        InstallContext  = if ($perUser) { 'PerUser' } else { 'PerMachine' }
        Detection       = @{
            Type                = 'RegistryKeyValue'
            Hive                = $hive
            RegistryKeyRelative = $arpRelative
            ValueName           = 'DisplayVersion'
            DisplayName         = $AppName
            DisplayVersion      = $SoftwareVersion
            Is64Bit             = $is64
        }
    }
    if ($perUser) {
        $manifest['InstallationBehaviorType'] = 'InstallForUser'
        $manifest['LogonRequirementType']     = 'OnlyWhenUserLoggedOn'
    }

    $manifestPath = Join-Path $stagedPath 'stage-manifest.json'
    Write-StageManifest -Path $manifestPath -ManifestData $manifest
    Write-Log ("Install context              : {0}" -f $manifest['InstallContext'])
    Write-Log "Ad-hoc stage complete        : $stagedPath"

    [pscustomobject]@{
        StagedPath   = $stagedPath
        ManifestPath = $manifestPath
        VendorFolder = $vendorFolder
        AppFolder    = $appFolder
    }
}

function Invoke-AdHocPackage {
    <#
    .SYNOPSIS
        Packages an ad-hoc staged folder: copies content to the network
        version folder and creates the ConfigMgr application from the manifest -
        the same path every packager takes.
    #>
    param(
        [Parameter(Mandatory)][string]$StagedPath,
        [Parameter(Mandatory)][string]$VendorFolder,
        [Parameter(Mandatory)][string]$AppFolder,
        [Parameter(Mandatory)][string]$FileServerPath,
        [Parameter(Mandatory)][string]$SiteCode,
        [string]$Comment = '',
        [ValidateSet('Nested', 'Flat')][string]$ContentLayout = 'Nested',
        [int]$EstimatedRuntimeMins = 15,
        [int]$MaximumRuntimeMins = 30
    )

    # The caller may already sit on the site drive (a background runspace that
    # connected before this call). Local and UNC paths resolved through the
    # site provider collapse to a null path, so the manifest read, the network
    # sync and the integrity check all run from the file system.
    $origLocation = Get-Location
    try {
        Set-Location -LiteralPath "$env:SystemDrive\" -ErrorAction Stop

        $manifest = Read-StageManifest -Path (Join-Path $StagedPath 'stage-manifest.json')
        if (-not (Test-NetworkShareAccess -Path $FileServerPath)) {
            throw "Network root path not accessible: $FileServerPath"
        }

        # Version becomes a path segment; strip the same characters the stage
        # sanitized so local and network folder names agree.
        $versionSegment = ConvertTo-SafePathSegment ([string]$manifest.SoftwareVersion)
        if ([string]::IsNullOrWhiteSpace($versionSegment)) {
            throw ("Manifest version '{0}' contains no usable path characters." -f $manifest.SoftwareVersion)
        }
        $networkContentPath = Get-NetworkContentPath -FileServerPath $FileServerPath `
            -VendorFolder $VendorFolder -AppFolder $AppFolder `
            -Version $versionSegment -Layout $ContentLayout
        Initialize-Folder -Path $networkContentPath -NoProtect

        Sync-StagedContentToNetwork -LocalContentPath $StagedPath -NetworkContentPath $networkContentPath -Manifest $manifest
        Write-Log "Ad-hoc content on network    : $networkContentPath"

        return New-MECMApplicationFromManifest `
            -Manifest $manifest `
            -SiteCode $SiteCode `
            -Comment $Comment `
            -NetworkContentPath $networkContentPath `
            -EstimatedRuntimeMins $EstimatedRuntimeMins `
            -MaximumRuntimeMins $MaximumRuntimeMins
    }
    finally {
        Set-Location $origLocation -ErrorAction SilentlyContinue
    }
}

function New-PackagerFromDrop {
    <#
    .SYNOPSIS
        Graduates an analyzed drop into the packager catalog: writes
        Packagers\package-<slug>.ps1 from the matching template with the
        analysis-filled identity values.

    .DESCRIPTION
        Identity, folder segments, and installer filename are baked; the
        download-source resolution stays a TODO by nature - a dropped file
        carries no URL. The generated file satisfies the grid's discovery
        contract immediately (header metadata, GetLatestVersionOnly, phase
        switches) and refuses to overwrite an existing packager.
    #>
    param(
        [Parameter(Mandatory)]$Analysis,
        [Parameter(Mandatory)][string]$PackagersRoot,
        [string]$AppName,
        [string]$Publisher,
        [string]$SoftwareVersion
    )

    if (-not $AppName)         { $AppName         = [string]$Analysis.AppName }
    if (-not $Publisher)       { $Publisher       = [string]$Analysis.Publisher }
    if (-not $SoftwareVersion) { $SoftwareVersion = [string]$Analysis.SoftwareVersion }
    if ([string]::IsNullOrWhiteSpace($AppName)) { throw 'A packager needs an application name.' }

    $isMsi = ($Analysis.InstallerType -eq 'MSI')
    $templateName = if ($isMsi) { 'package-template-msi.ps1' } else { 'package-template-exe.ps1' }
    $templatePath = Join-Path (Split-Path $PackagersRoot -Parent) (Join-Path 'Samples' $templateName)
    if (-not (Test-Path -LiteralPath $templatePath)) { throw "Template not found: $templatePath" }

    $slug = (($AppName.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-'))
    $target = Join-Path $PackagersRoot ("package-{0}.ps1" -f $slug)
    if (Test-Path -LiteralPath $target) { throw "Packager already exists: $target" }

    $vendorFolder = ConvertTo-SafePathSegment $Publisher
    if ([string]::IsNullOrWhiteSpace($vendorFolder)) { $vendorFolder = 'Unknown' }
    $appFolder    = ConvertTo-SafePathSegment $AppName
    if ([string]::IsNullOrWhiteSpace($appFolder)) { throw "Application name '$AppName' contains no usable path characters." }

    # Identity values originate in the dropped file's own version resource /
    # MSI tables: untrusted text. Substitutions into live double-quoted
    # literals must neutralize `, $, and every character PowerShell reads as a
    # double quote (the typographic quotes U+201C to U+201F included) or the
    # resource string executes as code the next time the generated packager
    # runs; substitutions into the doc comment must not carry a comment
    # terminator. Line breaks are flattened so a value stays on its own line.
    $escapeDq = {
        param($s)
        $flat = [string]$s -replace '[\r\n\u0085\u2028\u2029]+', ' '
        (($flat -replace '`', '``') -replace '\$', '`$') -replace '(["\u201C\u201D\u201E\u201F])', '`$1'
    }
    $escapeComment = { param($s) ([string]$s -replace '[\r\n\u0085\u2028\u2029]+', ' ') -replace '#>', '# >' }
    $appNameDq   = & $escapeDq $AppName
    $publisherDq = & $escapeDq $Publisher
    $appNameCmt   = & $escapeComment $AppName
    $publisherCmt = & $escapeComment $Publisher

    # Literal String.Replace throughout: values may contain characters regex
    # replacement strings would reinterpret.
    $c = Get-Content -LiteralPath $templatePath -Raw
    $c = $c.Replace('Vendor: TODO', "Vendor: $publisherCmt")
    $c = $c.Replace('App: TODO', "App: $appNameCmt")
    $c = $c.Replace('CMName: TODO', "CMName: $appNameCmt")
    $c = $c.Replace('$VendorFolder = "TODO"', ('$VendorFolder = "{0}"' -f (& $escapeDq $vendorFolder)))
    $c = $c.Replace('$AppFolder    = "TODO"', ('$AppFolder    = "{0}"' -f (& $escapeDq $appFolder)))
    $c = $c.Replace('Packages TODO (x64)', "Packages $appNameCmt")
    $c = $c.Replace('"TODO - STAGE phase"', ('"{0} - STAGE phase"' -f $appNameDq))
    $c = $c.Replace('"TODO - PACKAGE phase"', ('"{0} - PACKAGE phase"' -f $appNameDq))
    $c = $c.Replace('"TODO Auto-Packager starting"', ('"{0} Auto-Packager starting"' -f $appNameDq))
    if ($isMsi) {
        $c = $c.Replace('$MsiFileName      = "TODO-installer.msi"', ('$MsiFileName      = "{0}"' -f (& $escapeDq $Analysis.FileName)))
    }
    else {
        $c = $c.Replace('AppName          = "TODO"', ('AppName          = "{0}"' -f $appNameDq))
        $c = $c.Replace('Publisher        = "TODO"', ('Publisher        = "{0}"' -f $publisherDq))
        if (-not [string]::IsNullOrWhiteSpace([string]$Analysis.InstallArgs)) {
            $c = $c.Replace('$installArgs   = "/S"', ('$installArgs   = "{0}"' -f (& $escapeDq $Analysis.InstallArgs)))
        }
        # An uninstall command the analysis resolved to a real path ("<path>"
        # /S) fills the uninstall pair; a bare placeholder stays a TODO.
        $uninstallCommand = [string]$Analysis.UninstallCommand
        if ($uninstallCommand -match '^\s*"(?<path>[^"]+)"\s*(?<args>.*)$' -and $Matches['path'] -match '[\\%]') {
            $c = $c.Replace('$uninstallCmd  = "C:\Program Files\TODO\uninstall.exe /S"      # TODO: confirm uninstall path',
                            ('$uninstallCmd  = "{0}"' -f (& $escapeDq $Matches['path'])))
            $c = $c.Replace('$uninstallArgs = ""', ('$uninstallArgs = "{0}"' -f (& $escapeDq $Matches['args'].Trim())))
        }
        if ($Analysis.PSObject.Properties['InstallDir'] -and [string]$Analysis.InstallDir -match '^(%[^%]+%|[A-Za-z]:\\)') {
            $c = $c.Replace('$detectionPath = "C:\Program Files\TODO"', ('$detectionPath = "{0}"' -f (& $escapeDq $Analysis.InstallDir)))
        }
        if ($Analysis.PSObject.Properties['InstallContext'] -and [string]$Analysis.InstallContext -eq 'PerUser') {
            $c = $c.Replace('InstallationBehaviorType = "InstallForSystem"', 'InstallationBehaviorType = "InstallForUser"')
            $c = $c.Replace('LogonRequirementType     = "WhetherOrNotUserLoggedOn"', 'LogonRequirementType     = "OnlyWhenUserLoggedOn"')
        }
    }

    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($c, [ref]$null, [ref]$parseErrors)
    if ($parseErrors.Count -gt 0) {
        throw ("Generated packager does not parse ({0}); refusing to write it. First error: {1}" -f $parseErrors.Count, $parseErrors[0].Message)
    }

    Set-Content -LiteralPath $target -Value $c -Encoding UTF8
    Write-Log "Packager written             : $target (download source is a TODO; identity and folders are filled)"
    return $target
}


# ---------------------------------------------------------------------------
# Module export (belt-and-suspenders with .psd1 FunctionsToExport)
# ---------------------------------------------------------------------------

Export-ModuleMember -Function *

function Get-RequestedPackagerVariants {
    <#
    .SYNOPSIS
        Parses the APP_PACKAGER_VARIANTS environment JSON the GUI sets for
        a SupportsVariants packager.

    .DESCRIPTION
        Returns $null when no variant split is requested. Malformed JSON
        throws instead of silently packaging without the operator's split.

    .OUTPUTS
        [pscustomobject] Split ('Architecture' | 'Language' | 'Network')
        and Languages (culture codes; only meaningful for a Language
        split), or $null.
    #>
    $envJson = $env:APP_PACKAGER_VARIANTS
    if ([string]::IsNullOrWhiteSpace($envJson)) { return $null }
    try {
        $parsed = $envJson | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw "APP_PACKAGER_VARIANTS is not valid JSON: $($_.Exception.Message)"
    }
    $split = [string]$parsed.Split
    if ($split -notin @('Architecture', 'Language', 'Network')) {
        throw "APP_PACKAGER_VARIANTS Split must be Architecture, Language, or Network (got '$split')."
    }
    $languages = @()
    if ($parsed.PSObject.Properties['Languages'] -and $parsed.Languages) {
        $languages = @($parsed.Languages | ForEach-Object { [string]$_ } | Where-Object { $_ })
    }
    if ($split -eq 'Language' -and $languages.Count -eq 0) {
        throw 'APP_PACKAGER_VARIANTS requests a Language split with no Languages.'
    }
    return [pscustomobject]@{ Split = $split; Languages = $languages }
}

Export-ModuleMember -Function Get-RequestedPackagerVariants

function Get-RequestedCommandOverrides {
    <#
    .SYNOPSIS
        Parses the APP_PACKAGER_COMMANDS environment JSON the GUI sets
        when the operator overrides an app's install or uninstall command.

    .DESCRIPTION
        Returns $null when no override is configured. Malformed JSON or an
        override with neither command throws instead of silently packaging
        with the wrong commands.

    .OUTPUTS
        [pscustomobject] Install and Uninstall (either may be empty), or
        $null.
    #>
    $envJson = $env:APP_PACKAGER_COMMANDS
    if ([string]::IsNullOrWhiteSpace($envJson)) { return $null }
    try {
        $parsed = $envJson | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw "APP_PACKAGER_COMMANDS is not valid JSON: $($_.Exception.Message)"
    }
    $install = [string]$parsed.Install
    $uninstall = [string]$parsed.Uninstall
    if ([string]::IsNullOrWhiteSpace($install) -and [string]::IsNullOrWhiteSpace($uninstall)) {
        throw 'APP_PACKAGER_COMMANDS carries neither an Install nor an Uninstall command.'
    }
    return [pscustomobject]@{ Install = $install.Trim(); Uninstall = $uninstall.Trim() }
}

Export-ModuleMember -Function Get-RequestedCommandOverrides

function Get-RequestedInstallMode {
    <#
    .SYNOPSIS
        Reads the APP_PACKAGER_INSTALL_MODE environment value the GUI sets for
        a SupportsInstallModes packager.

    .DESCRIPTION
        Returns 'CurrentUser' or 'AllUsers', or $null when no mode is
        requested. Any other value throws instead of staging the packager's
        default mode against the operator's choice.
    #>
    $value = [string]$env:APP_PACKAGER_INSTALL_MODE
    if ([string]::IsNullOrWhiteSpace($value)) { return $null }
    $value = $value.Trim()
    if ($value -notin @('CurrentUser', 'AllUsers')) {
        throw "APP_PACKAGER_INSTALL_MODE must be CurrentUser or AllUsers (got '$value')."
    }
    return $value
}

Export-ModuleMember -Function Get-RequestedInstallMode

function Get-RequestedInstallerType {
    <#
    .SYNOPSIS
        Reads the APP_PACKAGER_INSTALLER_TYPE environment value the GUI sets for a SupportsInstallerTypes packager.

    .DESCRIPTION
        Returns 'EXE' or 'MSI', or $null when no type is requested (the packager default applies). Any other value throws instead of
        staging the packager's default type against the operator's choice.
    #>
    $value = [string]$env:APP_PACKAGER_INSTALLER_TYPE
    if ([string]::IsNullOrWhiteSpace($value)) { return $null }
    $value = $value.Trim().ToUpperInvariant()
    if ($value -notin @('EXE', 'MSI')) {
        throw "APP_PACKAGER_INSTALLER_TYPE must be EXE or MSI (got '$value')."
    }
    return $value
}

Export-ModuleMember -Function Get-RequestedInstallerType

function Set-StageManifestInstallMode {
    <#
    .SYNOPSIS
        Rewrites a stage manifest and its wrappers for the requested install
        mode of an installer that accepts a mode switch.

    .DESCRIPTION
        Reads the staged installer with Get-InstallerAnalysis and takes the
        requested mode's branch: install arguments gain that mode's switch
        (the other mode's switch is removed), the uninstall command moves to
        that branch's uninstaller path, registry detection follows the
        branch's hive and view, per-user file detection becomes HKCU uninstall
        version detection, system file detection follows its folder, and a per-user branch sets
        InstallationBehaviorType InstallForUser. Wrappers in the standard
        New-ExeWrapperContent shape are regenerated; other wrappers only
        have the switch token replaced. Throws when the installer does not
        offer the requested mode, so a package never ships in a mode the
        operator did not choose.

    .OUTPUTS
        $true when the manifest was rewritten.
    #>
    param(
        [Parameter(Mandatory)][string]$StageRoot,
        [Parameter(Mandatory)][hashtable]$ManifestData,
        [Parameter(Mandatory)][ValidateSet('CurrentUser', 'AllUsers')][string]$Mode
    )

    if ([string]$ManifestData['InstallerType'] -ne 'EXE') {
        Write-Log "Install mode $Mode requested; only EXE installers carry a mode switch, manifest left unchanged." -Level WARN
        return $false
    }
    $installerName = [string]$ManifestData['InstallerFile']
    $installerPath = Join-Path $StageRoot $installerName
    if ([string]::IsNullOrWhiteSpace($installerName) -or -not (Test-Path -LiteralPath $installerPath -PathType Leaf)) {
        throw "Install mode $Mode requested but the staged installer '$installerName' was not found under $StageRoot."
    }

    $analysis = Get-InstallerAnalysis -Path $installerPath
    $modes = @($analysis.InstallModes)
    if ($modes -notcontains $Mode) {
        $offered = if ($modes.Count -gt 0) { $modes -join ', ' } else { 'no mode switch' }
        throw "Install mode $Mode requested but $installerName offers $offered."
    }
    $branch = Set-InstallerAnalysisMode -Analysis $analysis -Mode $Mode
    $meta = $analysis.PackageMetadata
    $switchFor = @{ AllUsers = [string]$meta.AllUsersSwitch; CurrentUser = [string]$meta.CurrentUserSwitch }
    $wanted = $switchFor[$Mode]
    $knownSwitches = @($switchFor.Values | Where-Object { $_ })
    $isNsis = ([string]$analysis.InstallerType -eq 'NSIS')

    # Token-level swap keeps every other argument the packager authored.
    $swapSwitch = {
        param([string]$arguments, [bool]$append)
        $tokens = @(($arguments -split '\s+') | Where-Object { $_ -and ($knownSwitches -notcontains $_) })
        if ($append -and $wanted) { $tokens += $wanted }
        return ($tokens -join ' ')
    }
    $originalInstallArgs = [string]$ManifestData['InstallArgs']
    $originalUninstallArgs = [string]$ManifestData['UninstallArgs']
    $ManifestData['InstallArgs'] = & $swapSwitch $originalInstallArgs $true
    # NSIS uninstallers take the same switch; an Inno Setup uninstaller reads its mode from the install.
    $ManifestData['UninstallArgs'] = & $swapSwitch $originalUninstallArgs $isNsis

    $originalUninstallCommand = [string]$ManifestData['UninstallCommand']
    $branchUninstall = [string]$branch.UninstallCommand
    $newUninstallCommand = $originalUninstallCommand
    if ($branchUninstall -match '^\s*"([^"]+)"' -or $branchUninstall -match '^\s*(\S+\.exe)') {
        $newUninstallCommand = $Matches[1]
        $ManifestData['UninstallCommand'] = $newUninstallCommand
    }

    $folderFor = @{}
    foreach ($m in @('AllUsers', 'CurrentUser')) {
        if ($analysis.ModeVariants -and $analysis.ModeVariants[$m] -and $analysis.ModeVariants[$m].InstallDirWindows) {
            $folderFor[$m] = [string]$analysis.ModeVariants[$m].InstallDirWindows
        }
    }
    $otherMode = if ($Mode -eq 'AllUsers') { 'CurrentUser' } else { 'AllUsers' }

    $det = $ManifestData['Detection']
    if ($det -is [hashtable]) {
        $detType = [string]$det['Type']
        switch -Regex ($detType) {
            '^RegistryKey(Value)?$' {
                $hive = [string]$branch.UninstallRegistryHive
                if ($hive -eq 'HKCU') {
                    $det['Hive'] = 'CurrentUser'
                }
                else {
                    $det['Hive'] = 'LocalMachine'
                    $det['Is64Bit'] = ([string]$branch.RegistryView -ne '32')
                }
                $branchKey = [string]$branch.UninstallRegistryKey
                if ($branchKey -and $branchKey -notmatch '[\$\{]') {
                    $relative = ($branchKey -replace '^HK(LM|CU):\\', '') -replace '(?i)^Software\\WOW6432Node\\', 'SOFTWARE\'
                    $current = [string]$det['RegistryKeyRelative']
                    if ($current -and ($current -replace '(?i)^Software\\WOW6432Node\\', 'SOFTWARE\') -ine $relative) {
                        $det['RegistryKeyRelative'] = $relative
                    }
                }
            }
            '^File$' {
                if ([string]$branch.InstallContext -eq 'PerUser') {
                    # Do not resolve a profile path in the packaging or SYSTEM context.
                    # Use only a concrete uninstall key supplied by installer analysis.
                    $userKey = [string]$branch.UninstallRegistryKey
                    $keySuffix = $userKey -replace '^HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\', ''
                    $unresolved = $keySuffix -replace '\{[0-9a-fA-F-]{36}\}', ''
                    if ([string]$branch.UninstallRegistryHive -ne 'HKCU' -or
                        $keySuffix -eq $userKey -or [string]::IsNullOrWhiteSpace($keySuffix) -or
                        $unresolved -match '[\$\{\}\*\?%]' -or
                        [string]::IsNullOrWhiteSpace([string]$ManifestData['SoftwareVersion'])) {
                        throw "Cannot create user detection for ${installerName}: installer analysis did not provide a concrete HKCU uninstall key and application version."
                    }
                    $ManifestData['Detection'] = @{
                        Type = 'RegistryKeyValue'
                        Hive = 'CurrentUser'
                        RegistryKeyRelative = ($userKey -replace '^HKCU:\\', '')
                        ValueName = 'DisplayVersion'
                        PropertyType = 'Version'
                        Operator = 'GreaterEquals'
                        ExpectedValue = [string]$ManifestData['SoftwareVersion']
                        Is64Bit = $false
                    }
                    break
                }
                $filePath = [string]$det['FilePath']
                $mapped = $false
                if ($filePath -and $folderFor[$Mode] -and $folderFor[$otherMode]) {
                    $otherExpanded = [Environment]::ExpandEnvironmentVariables($folderFor[$otherMode]).TrimEnd('\')
                    $otherRaw = $folderFor[$otherMode].TrimEnd('\')
                    foreach ($prefix in @($otherExpanded, $otherRaw)) {
                        if ($filePath.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                            $det['FilePath'] = $folderFor[$Mode].TrimEnd('\') + $filePath.Substring($prefix.Length)
                            $mapped = $true
                            break
                        }
                    }
                    if (-not $mapped) {
                        $thisExpanded = [Environment]::ExpandEnvironmentVariables($folderFor[$Mode]).TrimEnd('\')
                        if ($filePath.StartsWith($thisExpanded, [System.StringComparison]::OrdinalIgnoreCase) -or $filePath.StartsWith($folderFor[$Mode].TrimEnd('\'), [System.StringComparison]::OrdinalIgnoreCase)) { $mapped = $true }
                    }
                }
                if (-not $mapped) {
                    Write-Log ("File detection path '{0}' is not under either install folder; left unchanged for mode {1}." -f $filePath, $Mode) -Level WARN
                }
            }
            default {
                Write-Log "Detection type '$detType' is not adjusted for install mode $Mode; review it before deploying." -Level WARN
            }
        }
    }

    $perUser = ([string]$branch.InstallContext -eq 'PerUser')
    if ($perUser) {
        $ManifestData['InstallationBehaviorType'] = 'InstallForUser'
        $ManifestData['LogonRequirementType']     = 'OnlyWhenUserLoggedOn'
    }
    else {
        $ManifestData['InstallationBehaviorType'] = 'InstallForSystem'
        if ($ManifestData.ContainsKey('LogonRequirementType')) { $ManifestData.Remove('LogonRequirementType') }
    }
    $ManifestData['InstallMode']    = $Mode
    $ManifestData['InstallContext'] = [string]$branch.InstallContext

    # Wrappers: regenerate the standard shape; otherwise swap the switch token in place.
    $installPs1   = Join-Path $StageRoot 'install.ps1'
    $uninstallPs1 = Join-Path $StageRoot 'uninstall.ps1'
    $standardInstall   = '^\$exePath = Join-Path \$PSScriptRoot ''.*''\r?\n\$proc = Start-Process -FilePath \$exePath -ArgumentList @\(.*\) -Wait -PassThru -NoNewWindow\r?\nexit \$proc\.ExitCode\s*$'
    $standardUninstall = '^\$uninstallPath = \[Environment\]::ExpandEnvironmentVariables\(''.*''\)\r?\n\$proc = Start-Process -FilePath \$uninstallPath( -ArgumentList @\(.*\))? -Wait -PassThru -NoNewWindow\r?\nexit \$proc\.ExitCode\s*$'
    $installText   = if (Test-Path -LiteralPath $installPs1)   { [IO.File]::ReadAllText($installPs1) }   else { '' }
    $uninstallText = if (Test-Path -LiteralPath $uninstallPs1) { [IO.File]::ReadAllText($uninstallPs1) } else { '' }
    $quote = { param([string]$s) "'" + (ConvertTo-SingleQuotedContent $s) + "'" }
    if ((Remove-StartProcessFailFast $installText) -match $standardInstall -and (Remove-StartProcessFailFast $uninstallText) -match $standardUninstall) {
        $wrappers = New-ExeWrapperContent -InstallerFileName $installerName `
            -InstallArgs (& $quote ([string]$ManifestData['InstallArgs'])) `
            -UninstallCommand $newUninstallCommand `
            -UninstallArgs $(if ([string]$ManifestData['UninstallArgs']) { & $quote ([string]$ManifestData['UninstallArgs']) } else { '' })
        $installBat = Join-Path $StageRoot 'install.bat'
        $uninstallBat = Join-Path $StageRoot 'uninstall.bat'
        $batCode = { param([string]$path) if (Test-Path -LiteralPath $path) { $m = [regex]::Match([IO.File]::ReadAllText($path), 'EQU 0 exit /b (\S+)'); if ($m.Success) { return $m.Groups[1].Value } }; return '%ERRORLEVEL%' }
        Write-ContentWrappers -OutputPath $StageRoot -InstallPs1Content $wrappers.Install -UninstallPs1Content $wrappers.Uninstall `
            -InstallBatExitCode (& $batCode $installBat) -UninstallBatExitCode (& $batCode $uninstallBat)
    }
    else {
        foreach ($entry in @(@{ Path = $installPs1; Text = $installText }, @{ Path = $uninstallPs1; Text = $uninstallText })) {
            if (-not $entry.Text) { continue }
            $updated = $entry.Text
            foreach ($known in $knownSwitches) {
                if ($known -ine $wanted) { $updated = [regex]::Replace($updated, '(?i)' + [regex]::Escape($known), $wanted) }
            }
            if ($updated -ne $entry.Text) { [IO.File]::WriteAllText($entry.Path, $updated, [System.Text.Encoding]::ASCII) }
        }
        if ($newUninstallCommand -ne $originalUninstallCommand) {
            Write-Log ("Uninstall wrapper is packager-authored; it still targets '{0}' while mode {1} uninstalls through '{2}'." -f $originalUninstallCommand, $Mode, $newUninstallCommand) -Level WARN
        }
    }

    Write-Log ("Install mode applied         : {0} ({1})" -f $Mode, $(if ($wanted) { $wanted } else { 'installer default' }))
    Write-Log ("Install args (mode)          : {0}" -f $ManifestData['InstallArgs'])
    if ($newUninstallCommand) { Write-Log ("Uninstall command (mode)     : {0} {1}" -f $newUninstallCommand, $ManifestData['UninstallArgs']) }
    Write-Log ("Install context (mode)       : {0}" -f $ManifestData['InstallContext'])
    return $true
}

Export-ModuleMember -Function Set-StageManifestInstallMode

# Prefix of the machine-readable line emitted when a same-version existing
# application is skipped. The GUI matches on this to offer an overwrite re-run.
$script:OnExistingConflictMarker = '[APP_PACKAGER_CONFLICT] existing-same-version'

function Get-OnExistingConflictMarker {
    <#
    .SYNOPSIS
        Returns the marker prefix that flags a skipped same-version
        existing application in packager output.
    #>
    return $script:OnExistingConflictMarker
}

function Resolve-OnExistingBehavior {
    <#
    .SYNOPSIS
        Resolves what to do when an application of the same name
        already exists in the site.

    .DESCRIPTION
        Precedence is explicit parameter, then the APP_PACKAGER_ON_EXISTING
        environment variable, then Skip. An unrecognized value throws rather
        than falling back, so a typo cannot silently package under the wrong
        behavior.

    .OUTPUTS
        [pscustomobject] Behavior ('Skip', 'Overwrite' or 'Fail') and Source.
    #>
    param([AllowEmptyString()][string]$Requested = '')

    $valid = @('Skip', 'Overwrite', 'Fail')

    $value = [string]$Requested
    $source = 'parameter'
    if ([string]::IsNullOrWhiteSpace($value)) {
        $value = [string]$env:APP_PACKAGER_ON_EXISTING
        $source = 'APP_PACKAGER_ON_EXISTING'
    }
    if ([string]::IsNullOrWhiteSpace($value)) {
        return [pscustomobject]@{ Behavior = 'Skip'; Source = 'default' }
    }

    $trimmed = $value.Trim()
    $match = @($valid | Where-Object { $_ -eq $trimmed })
    if ($match.Count -ne 1) {
        throw ("OnExisting value '{0}' from {1} is not one of: {2}." -f $trimmed, $source, ($valid -join ', '))
    }
    return [pscustomobject]@{ Behavior = [string]$match[0]; Source = $source }
}

Export-ModuleMember -Function Resolve-OnExistingBehavior, Get-OnExistingConflictMarker

function Get-DeploymentTypeContentOptions {
    <#
    .SYNOPSIS
        Resolves the content options applied to each ConfigMgr deployment type.
    .DESCRIPTION
        APP_PACKAGER_DT_CONTENT_FALLBACK ('Allow' or 'Deny') maps to
        -ContentFallback. APP_PACKAGER_DT_SLOW_NETWORK_MODE ('Download' or
        'DoNothing') maps to -SlowNetworkDeploymentMode. A missing or
        unrecognized value resolves to Allow and Download.
    #>
    [CmdletBinding()]
    param()

    $fallback = $true
    $fallbackRaw = ([string]$env:APP_PACKAGER_DT_CONTENT_FALLBACK).Trim()
    if ($fallbackRaw -ieq 'Deny') { $fallback = $false }
    elseif ($fallbackRaw -and $fallbackRaw -ine 'Allow') {
        Write-Log ("APP_PACKAGER_DT_CONTENT_FALLBACK '{0}' is not Allow or Deny; using Allow." -f $fallbackRaw) -Level WARN
    }

    $mode = 'Download'
    $modeRaw = ([string]$env:APP_PACKAGER_DT_SLOW_NETWORK_MODE).Trim()
    if ($modeRaw -ieq 'DoNothing') { $mode = 'DoNothing' }
    elseif ($modeRaw -and $modeRaw -ine 'Download') {
        Write-Log ("APP_PACKAGER_DT_SLOW_NETWORK_MODE '{0}' is not Download or DoNothing; using Download." -f $modeRaw) -Level WARN
    }

    return [pscustomobject]@{ ContentFallback = $fallback; SlowNetworkDeploymentMode = $mode }
}

function Get-CheckResultSummaryLine {
    <#
    .SYNOPSIS
        The one log line that closes Check Latest or Check ConfigMgr: how many of the checked products need an update.
    .DESCRIPTION
        A product needs an update when its status starts with 'Update available'. This is the rule of Select-OnlyUpdateAvailable,
        which selects those products after Check ConfigMgr. A product whose check failed has the status 'Error'; it is not
        counted as needing an update and is named in the line. Pass -SelectedCount when the check selects the products; leave
        it out when the check selects nothing.
    #>
    param(
        [Parameter(Mandatory)][string]$Check,
        [AllowEmptyCollection()][AllowNull()][object[]]$Rows = @(),
        [AllowNull()][Nullable[int]]$SelectedCount = $null
    )
    $checked = @($Rows | Where-Object { $_ })
    $eligible = @($checked | Where-Object { [string]$_.Status -like 'Update available*' }).Count
    $failed = @($checked | Where-Object { [string]$_.Status -eq 'Error' }).Count
    $products = $(if ($checked.Count -eq 1) { 'product' } else { 'products' })
    $verb = $(if ($eligible -eq 1 -or $checked.Count -eq 1) { 'needs' } else { 'need' })
    $line = '{0} finished: {1} of {2} {3} {4} an update' -f $Check, $eligible, $checked.Count, $products, $verb
    if ($null -ne $SelectedCount) { $line += '; {0} selected' -f $SelectedCount }
    if ($failed -gt 0) { $line += '; {0} {1} failed' -f $failed, $(if ($failed -eq 1) { 'check' } else { 'checks' }) }
    return ($line + '.')
}
Export-ModuleMember -Function Get-CheckResultSummaryLine

# ---------------------------------------------------------------------------
# The result file of Check ConfigMgr. App Packager Desktop writes the same format, so the Update rollout view of
# Deployment Helper reads either one. CheckConfigMgrResult.csv (UTF-8 with a byte order mark, CRLF, every field in quotes,
# a header row) and the twin CheckConfigMgrResult.json (an array of objects with the same names) are overwritten after each
# run, in %LOCALAPPDATA%\AppPackager. Only a row with a usable answer is in the file: not Error, Cancelled, a row
# that has no vendor version, or a row that was never checked.
# ---------------------------------------------------------------------------
$script:CheckConfigMgrResultColumns = @('Application', 'Vendor', 'CMName', 'InstalledSoftwareName', 'Architecture', 'ConfigMgrVersion', 'LatestVersion', 'Status', 'Source', 'CheckedAtUtc')

function Get-CheckConfigMgrResultFolder {
    <#
    .SYNOPSIS
        The folder of the fixed result file: results of the active site folder, else %LOCALAPPDATA%\AppPackager.
    #>
    $site = Get-AppSiteFolder -Area 'results'
    if ($site) { return $site }
    Join-Path $env:LOCALAPPDATA 'AppPackager'
}

function ConvertTo-CheckConfigMgrResultRow {
    <#
    .SYNOPSIS
        Maps the grid rows of a Check ConfigMgr run to the rows of the result file.
    .DESCRIPTION
        Status: 'Update available' (with or without a CVE count) is UpdateAvailable, 'Up to date' and 'Current newer' are UpToDate,
        'Not found in ConfigMgr' is NotFound. A row with any other status is left out.
        InstalledSoftwareName is the ArpName of the packager (Add/Remove Programs display-name wildcards, joined with ' | ').
        Architecture is x86, x64 or arm64: the ArpArch of the packager, else a (x86), (x64) or (ARM64) mark in the application name, else x64.
    #>
    param(
        [AllowEmptyCollection()][AllowNull()][object[]]$Rows = @(),
        [datetime]$CheckedAtUtc = [datetime]::UtcNow
    )
    $stamp = $CheckedAtUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [System.Globalization.CultureInfo]::InvariantCulture)
    foreach ($row in @($Rows | Where-Object { $_ })) {
        $gridStatus = [string]$row.Status
        $status = $(if ($gridStatus -like 'Update available*') { 'UpdateAvailable' }
            elseif ($gridStatus -in @('Up to date', 'Current newer')) { 'UpToDate' }
            elseif ($gridStatus -eq 'Not found in ConfigMgr') { 'NotFound' }
            else { $null })
        if (-not $status) { continue }
        $arpNames = @(([string]$row.ArpName) -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ine 'none' })
        $arch = ([string]$row.ArpArch).Trim().ToLowerInvariant()
        if ($arch -notin @('x86', 'x64', 'arm64')) {
            $arch = $(if ([string]$row.Application -match '\((x86|x64|arm64)\)') { $Matches[1].ToLowerInvariant() } else { 'x64' })
        }
        [ordered]@{
            Application           = [string]$row.Application
            Vendor                = [string]$row.Vendor
            CMName                = [string]$row.CMName
            InstalledSoftwareName = ($arpNames -join ' | ')
            Architecture          = $arch
            ConfigMgrVersion      = [string]$row.CurrentVersion
            LatestVersion         = [string]$row.LatestVersion
            Status                = $status
            Source                = 'AppPackager'
            CheckedAtUtc          = $stamp
        }
    }
}

function Export-CheckConfigMgrResult {
    <#
    .SYNOPSIS
        Writes result rows (from ConvertTo-CheckConfigMgrResultRow) to a CSV or a JSON file; the extension chooses the format.
    .DESCRIPTION
        -OnlyUpdatesAvailable keeps the UpdateAvailable rows. The file is written beside the target and moved over it.
        Returns the path and the count of rows written.
    #>
    param(
        [AllowEmptyCollection()][AllowNull()][object[]]$Result = @(),
        [Parameter(Mandatory)][string]$Path,
        [switch]$OnlyUpdatesAvailable
    )
    $rows = @($Result | Where-Object { $_ -and (-not $OnlyUpdatesAvailable -or [string]$_.Status -eq 'UpdateAvailable') })
    $folder = Split-Path -Parent $Path
    if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    if ($Path -like '*.json') {
        $text = $(if ($rows.Count -eq 0) { '[]' } else { ConvertTo-Json -InputObject @($rows | ForEach-Object { [pscustomobject]$_ }) -Depth 3 })
    }
    else {
        $quote = { param($v) '"' + ([string]$v).Replace('"', '""') + '"' }
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add((($script:CheckConfigMgrResultColumns | ForEach-Object { & $quote $_ }) -join ','))
        foreach ($r in $rows) { $lines.Add((($script:CheckConfigMgrResultColumns | ForEach-Object { & $quote $r[$_] }) -join ',')) }
        $text = ($lines -join "`r`n") + "`r`n"
    }
    $temp = $Path + '.tmp'
    [System.IO.File]::WriteAllText($temp, $text, (New-Object System.Text.UTF8Encoding($true)))
    Move-Item -LiteralPath $temp -Destination $Path -Force
    [pscustomobject]@{ Path = $Path; Count = $rows.Count }
}

function Write-CheckConfigMgrResultDefault {
    <#
    .SYNOPSIS
        Writes CheckConfigMgrResult.csv and CheckConfigMgrResult.json in the app data folder, over the previous run.
    #>
    param(
        [AllowEmptyCollection()][AllowNull()][object[]]$Result = @(),
        [string]$Folder = (Get-CheckConfigMgrResultFolder)
    )
    [void](Export-CheckConfigMgrResult -Result $Result -Path (Join-Path $Folder 'CheckConfigMgrResult.json'))
    Export-CheckConfigMgrResult -Result $Result -Path (Join-Path $Folder 'CheckConfigMgrResult.csv')
}
Export-ModuleMember -Function Get-CheckConfigMgrResultFolder, ConvertTo-CheckConfigMgrResultRow, Export-CheckConfigMgrResult, Write-CheckConfigMgrResultDefault

# ---------------------------------------------------------------------------
# Cancel for every run (Q-69). The window sets one run state for the run that is active. The state is kept in the
# application domain, so the background runspace and the window thread see the same object. Every child process that
# a run starts is registered by its process id; Cancel and closing the window stop those processes and no others
# (vault: testing-policy, "Process rules on a lab VM").
# ---------------------------------------------------------------------------
function Set-RunState {
    <#
    .SYNOPSIS
        Makes a state the state of the run that is active, or clears it with $null. The state is a synchronized hashtable
        with CancelRequested, Aborted, Done counts and so on.
    #>
    [CmdletBinding()]
    param([AllowNull()]$State)
    [AppDomain]::CurrentDomain.SetData('AppPackager.RunState', $State)
}

function Get-RunState {
    [CmdletBinding()]
    param()
    return [AppDomain]::CurrentDomain.GetData('AppPackager.RunState')
}

function Test-RunCancelRequested {
    [CmdletBinding()]
    param()
    $state = Get-RunState
    return [bool]($state -and [bool]$state['CancelRequested'])
}

function Test-RunAborted {
    # True when a child process of the active run was stopped because of Cancel.
    [CmdletBinding()]
    param()
    $state = Get-RunState
    return [bool]($state -and [bool]$state['Aborted'])
}

function Set-RunAborted {
    [CmdletBinding()]
    param()
    $state = Get-RunState
    if ($state) { $state['Aborted'] = $true }
}

function Get-RunChildRegistry {
    [CmdletBinding()]
    param()
    $registry = [AppDomain]::CurrentDomain.GetData('AppPackager.RunChildren')
    if (-not $registry) {
        $registry = New-Object 'System.Collections.Concurrent.ConcurrentDictionary[int,long]'
        [AppDomain]::CurrentDomain.SetData('AppPackager.RunChildren', $registry)
    }
    return , $registry
}

function Register-RunChild {
    # Records a process that the run started: its id and its start time (the start time tells a reused id apart).
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Diagnostics.Process]$Process)
    $ticks = 0L
    try { $ticks = $Process.StartTime.Ticks } catch { $ticks = 0L }
    $registry = Get-RunChildRegistry
    $registry[[int]$Process.Id] = $ticks
}

function Unregister-RunChild {
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$ProcessId)
    $ignored = 0L
    [void](Get-RunChildRegistry).TryRemove($ProcessId, [ref]$ignored)
}

function Stop-ProcessTreeById {
    <#
    .SYNOPSIS
        Stops one process and the processes it started, by process id. Returns nothing.
    .DESCRIPTION
        An open handle to the process is held for the whole stop. Windows does not give the id to another process while a
        handle is open, so taskkill and Kill reach the same process. A process that cannot be opened is left alone.
        taskkill /T leaves out a process that is older than the parent whose id it names.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$ProcessId)
    $p = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if (-not $p) { return }
    try {
        if (-not $p.Handle) { return }
        try { & taskkill.exe /PID $ProcessId /T /F 2>&1 | Out-Null } catch { <# Stopping the tree is best-effort; Kill follows. #> $null = $_ }
        try { $p.Kill() } catch { <# The process may have ended already. #> $null = $_ }
    }
    finally { $p.Dispose() }
}

function Stop-RunChildren {
    <#
    .SYNOPSIS
        Stops every process that the active run registered, by process id and only when its start time still matches.
        Returns the number of processes that were stopped.
    #>
    [CmdletBinding()]
    param()
    $stopped = 0
    $registry = Get-RunChildRegistry
    foreach ($entry in @($registry.ToArray())) {
        $p = Get-Process -Id $entry.Key -ErrorAction SilentlyContinue
        if ($p) {
            try {
                # The handle is opened before the start time is read and stays open until the stop is done, so the id
                # cannot move to another process between the check and the stop. An unknown start time matches nothing.
                $same = $false
                try { $same = [bool]$p.Handle -and $entry.Value -ne 0L -and $p.StartTime.Ticks -eq $entry.Value } catch { $same = $false }
                if ($same) { Stop-ProcessTreeById -ProcessId $entry.Key; $stopped++ }
            }
            finally { $p.Dispose() }
        }
        $gone = 0L
        [void]$registry.TryRemove($entry.Key, [ref]$gone)
    }
    return $stopped
}

function Wait-RunChild {
    <#
    .SYNOPSIS
        Waits for a child process of the run, and ends it within a fraction of a second when the run is cancelled.
    .DESCRIPTION
        Returns Exited, TimedOut or Cancelled. On Cancelled the process and the processes it started are stopped by id and
        the run state says Aborted. A process that was stopped from outside because of Cancel (the Cancel button stops the
        registered children at once) also counts as Cancelled when it ends with a failure.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Diagnostics.Process]$Process,
        [int]$TimeoutSeconds = 30,
        [int]$PollMilliseconds = 100
    )
    $start = [DateTime]::UtcNow
    while ($true) {
        if (Test-RunCancelRequested) {
            if (-not $Process.HasExited) { Stop-ProcessTreeById -ProcessId $Process.Id; [void]$Process.WaitForExit(3000) }
            Set-RunAborted
            return 'Cancelled'
        }
        if ($Process.WaitForExit($PollMilliseconds)) {
            if ((Test-RunCancelRequested) -and $Process.ExitCode -ne 0) { Set-RunAborted; return 'Cancelled' }
            return 'Exited'
        }
        if ($TimeoutSeconds -gt 0 -and ([DateTime]::UtcNow - $start).TotalSeconds -gt $TimeoutSeconds) { return 'TimedOut' }
    }
}

function Get-CancelledSummaryLine {
    # The line that the status and the log show when a run was cancelled: how many products were done.
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Done, [Parameter(Mandatory)][int]$Total)
    return ('Cancelled: {0} of {1} {2} done.' -f $Done, $Total, $(if ($Total -eq 1) { 'product' } else { 'products' }))
}
function Get-RunCancelledLine {
    <#
    .SYNOPSIS
        The line that the log and the status show when a run was cancelled, named for the run: "Check ConfigMgr cancelled: 3 of 107 products checked."
    .DESCRIPTION
        The four checks (Check ConfigMgr, Check Latest, Check CVEs) count the products checked. One Click and the other runs count the products done.
        A cancelled run logs this line and no line that says the run finished.
    #>
    [CmdletBinding()]
    param([string]$Operation = '', [Parameter(Mandatory)][int]$Done, [Parameter(Mandatory)][int]$Total)
    $products = $(if ($Total -eq 1) { 'product' } else { 'products' })
    switch ($Operation) {
        'CheckConfigMgr' { return ('Check ConfigMgr cancelled: {0} of {1} {2} checked.' -f $Done, $Total, $products) }
        'CheckLatest'    { return ('Check Latest cancelled: {0} of {1} {2} checked.' -f $Done, $Total, $products) }
        'CheckCve'       { return ('Check CVEs cancelled: {0} of {1} {2} checked.' -f $Done, $Total, $products) }
        { $_ -in @('OneClick', 'FullRun') } { return ('One Click cancelled: {0} of {1} {2} done.' -f $Done, $Total, $products) }
        'DropIntake'     { return ('Cancelled: {0} of {1} {2} analyzed. Nothing was staged or packaged.' -f $Done, $Total, $(if ($Total -eq 1) { 'installer' } else { 'installers' })) }
        default          { return (Get-CancelledSummaryLine -Done $Done -Total $Total) }
    }
}
Export-ModuleMember -Function Set-RunState, Get-RunState, Test-RunCancelRequested, Test-RunAborted, Set-RunAborted, Register-RunChild, Unregister-RunChild, Stop-ProcessTreeById, Stop-RunChildren, Wait-RunChild, Get-CancelledSummaryLine, Get-RunCancelledLine
Export-ModuleMember -Function Get-DeploymentTypeContentOptions

# ---------------------------------------------------------------------------
# Intune Win32 publishing (Graph)
# ---------------------------------------------------------------------------

function Get-IntuneWinEncryptionInfo {
    <#
    .SYNOPSIS
        Reads the metadata and encryption info from a .intunewin file.

    .DESCRIPTION
        A .intunewin file is a zip whose IntuneWinPackage/Metadata/Detection.xml
        carries the fields the Graph commit action needs (fileEncryptionInfo)
        plus the setup file name and unencrypted size. The encrypted payload
        itself is IntuneWinPackage/Contents/IntunePackage.intunewin.

    .OUTPUTS
        [pscustomobject] Name, FileName, SetupFile, UnencryptedContentSize,
        EncryptionKey, MacKey, InitializationVector, Mac, ProfileIdentifier,
        FileDigest, FileDigestAlgorithm.
    #>
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) { throw "IntuneWin file not found: $Path" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.Entries | Where-Object { $_.FullName -eq 'IntuneWinPackage/Metadata/Detection.xml' } | Select-Object -First 1
        if (-not $entry) { throw "Detection.xml not found inside $Path; not a valid .intunewin package." }
        $reader = New-Object System.IO.StreamReader($entry.Open())
        try { $doc = ConvertTo-SafeXml -Text (Read-BoundedText -Reader $reader) } finally { $reader.Dispose() }

        $info = $doc.ApplicationInfo
        $enc = $info.EncryptionInfo
        if (-not $enc) { throw "Detection.xml carries no EncryptionInfo; the package cannot be committed." }

        return [pscustomobject]@{
            Name                   = [string]$info.Name
            FileName               = [string]$info.FileName
            SetupFile              = [string]$info.SetupFile
            UnencryptedContentSize = [long]$info.UnencryptedContentSize
            EncryptionKey          = [string]$enc.EncryptionKey
            MacKey                 = [string]$enc.MacKey
            InitializationVector   = [string]$enc.InitializationVector
            Mac                    = [string]$enc.Mac
            ProfileIdentifier      = [string]$enc.ProfileIdentifier
            FileDigest             = [string]$enc.FileDigest
            FileDigestAlgorithm    = [string]$enc.FileDigestAlgorithm
        }
    }
    finally { $zip.Dispose() }
}

function Export-IntuneWinPayload {
    <#
    .SYNOPSIS
        Extracts the encrypted payload from a .intunewin file.

    .DESCRIPTION
        The bytes uploaded to Azure Storage are the inner encrypted
        IntunePackage.intunewin, not the outer zip.

    .OUTPUTS
        [pscustomobject] Path and Size of the extracted payload.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Destination
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.Entries | Where-Object { $_.FullName -eq 'IntuneWinPackage/Contents/IntunePackage.intunewin' } | Select-Object -First 1
        if (-not $entry) { throw "Encrypted payload not found inside $Path; not a valid .intunewin package." }
        [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $Destination, $true)
        return [pscustomobject]@{ Path = $Destination; Size = (Get-Item -LiteralPath $Destination).Length }
    }
    finally { $zip.Dispose() }
}

function Get-IntuneCloudEndpoints {
    <#
    .SYNOPSIS
        Returns the Entra authority and Microsoft Graph endpoints for a Microsoft cloud.
    #>
    param(
        [ValidateSet('Commercial', 'USGov', 'USGovDoD')][string]$Cloud = 'Commercial'
    )

    switch ($Cloud) {
        'USGov' {
            $canonicalCloud = 'USGov'
            $authorityHost = 'https://login.microsoftonline.us'
            $graphHost = 'https://graph.microsoft.us'
        }
        'USGovDoD' {
            $canonicalCloud = 'USGovDoD'
            $authorityHost = 'https://login.microsoftonline.us'
            $graphHost = 'https://dod-graph.microsoft.us'
        }
        default {
            $canonicalCloud = 'Commercial'
            $authorityHost = 'https://login.microsoftonline.com'
            $graphHost = 'https://graph.microsoft.com'
        }
    }

    return [pscustomobject]@{
        Cloud         = $canonicalCloud
        AuthorityHost = $authorityHost
        GraphHost     = $graphHost
        GraphV1Base   = "$graphHost/v1.0"
        GraphBetaBase = "$graphHost/beta"
        GraphScope    = "$graphHost/.default"
    }
}

function Get-MsGraphToken {
    <#
    .SYNOPSIS
        Acquires an app-only Graph token through the client-credentials flow.

    .DESCRIPTION
        ClientSecret is a SecureString or a text. The app passes a SecureString; the plain text exists only in the body of the
        token request.
    #>
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][object]$ClientSecret,
        [ValidateSet('Commercial', 'USGov', 'USGovDoD')][string]$Cloud = 'Commercial'
    )

    $endpoints = Get-IntuneCloudEndpoints -Cloud $Cloud
    $resp = Invoke-RestMethod -Method Post -Uri "$($endpoints.AuthorityHost)/$TenantId/oauth2/v2.0/token" -Body @{
        grant_type    = 'client_credentials'
        client_id     = $ClientId
        client_secret = (ConvertFrom-SecretParameter -Secret $ClientSecret -Name 'ClientSecret')
        scope         = $endpoints.GraphScope
    } -ErrorAction Stop
    if (-not $resp.access_token) { throw 'Token endpoint returned no access_token.' }
    return [string]$resp.access_token
}

function Invoke-GraphJson {
    <#
    .SYNOPSIS
        One Graph REST call. Central so retries and tests hang off one seam.
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST', 'PATCH', 'DELETE')][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][string]$Token,
        $Body = $null
    )

    $params = @{
        Method      = $Method
        Uri         = $Uri
        Headers     = @{ Authorization = "Bearer $Token" }
        ContentType = 'application/json'
        ErrorAction = 'Stop'
    }
    if ($null -ne $Body) { $params['Body'] = ($Body | ConvertTo-Json -Depth 12) }
    return Invoke-RestMethod @params
}

function Invoke-AzureBlobUpload {
    <#
    .SYNOPSIS
        Uploads a file to an Azure block-blob SAS URI in chunks.

    .DESCRIPTION
        Standard block-blob protocol: PUT each chunk to
        <uri>&comp=block&blockid=<base64 id>, then PUT the ordered block
        list to <uri>&comp=blocklist. 6 MiB chunks keep each request under
        proxy limits without ballooning the block count.
    #>
    param(
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][string]$FilePath,
        [int]$ChunkSizeMB = 6
    )

    $chunkSize = $ChunkSizeMB * 1MB
    $stream = [System.IO.File]::OpenRead($FilePath)
    $blockIds = New-Object System.Collections.Generic.List[string]
    try {
        $buffer = New-Object byte[] $chunkSize
        $index = 0
        while (($read = $stream.Read($buffer, 0, $chunkSize)) -gt 0) {
            $blockId = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes(('block-{0:D6}' -f $index)))
            $blockIds.Add($blockId)
            # Only a [byte[]] body goes out raw; an if-expression or a range index
            # yields an Object[] that Invoke-RestMethod serializes as decimal text.
            [byte[]]$chunk = New-Object byte[] $read
            [Array]::Copy($buffer, $chunk, $read)
            $blockUri = '{0}&comp=block&blockid={1}' -f $Uri, [uri]::EscapeDataString($blockId)
            Invoke-RestMethod -Method Put -Uri $blockUri -Body $chunk -Headers @{ 'x-ms-blob-type' = 'BlockBlob' } -ContentType 'application/octet-stream' -ErrorAction Stop | Out-Null
            $index++
        }
        $blockListXml = '<?xml version="1.0" encoding="utf-8"?><BlockList>' + (($blockIds | ForEach-Object { "<Latest>$_</Latest>" }) -join '') + '</BlockList>'
        Invoke-RestMethod -Method Put -Uri ('{0}&comp=blocklist' -f $Uri) -Body $blockListXml -ContentType 'text/plain; charset=iso-8859-1' -ErrorAction Stop | Out-Null
        Write-Log ("Uploaded payload             : {0} block(s)" -f $blockIds.Count)
    }
    finally { $stream.Dispose() }
}

function New-IntuneRegistryValueScriptRule {
    <#
    .SYNOPSIS
        Builds a Graph PowerShell-script detection rule that applies a prefix,
        suffix, or substring comparison to a registry value.

    .DESCRIPTION
        Graph registry rules offer equality and ordering operators only, so a
        BeginsWith/EndsWith/Contains detection keeps its meaning through a
        script that reads the value from the requested registry view and
        exits 0 with output when the comparison holds.
    #>
    param(
        [Parameter(Mandatory)][string]$HiveRoot,
        [Parameter(Mandatory)][string]$KeyPath,
        [Parameter(Mandatory)][string]$ValueName,
        [Parameter(Mandatory)][string]$Expected,
        [Parameter(Mandatory)][ValidateSet('BeginsWith', 'EndsWith', 'Contains')][string]$Operator,
        [bool]$Is64Bit = $true
    )

    $hive = if ($HiveRoot -like 'HKEY_CURRENT_USER*') { 'CurrentUser' } else { 'LocalMachine' }
    $view = if ($Is64Bit) { 'Registry64' } else { 'Registry32' }
    $quote = { param($s) "'" + (ConvertTo-SingleQuotedContent ([string]$s)) + "'" }
    # String.Contains(string, StringComparison) is absent from .NET Framework,
    # which the client-side Windows PowerShell runs the script under.
    $test = switch ($Operator) {
        'BeginsWith' { '$value.StartsWith({0}, [System.StringComparison]::OrdinalIgnoreCase)' -f (& $quote $Expected) }
        'EndsWith'   { '$value.EndsWith({0}, [System.StringComparison]::OrdinalIgnoreCase)' -f (& $quote $Expected) }
        'Contains'   { '$value.IndexOf({0}, [System.StringComparison]::OrdinalIgnoreCase) -ge 0' -f (& $quote $Expected) }
    }
    $lines = @(
        ('$base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::{0}, [Microsoft.Win32.RegistryView]::{1})' -f $hive, $view),
        ('$key = $base.OpenSubKey({0})' -f (& $quote $KeyPath)),
        'if ($key) {',
        ('    $value = [string]$key.GetValue({0})' -f (& $quote $ValueName)),
        ('    if ({0}) {{ Write-Output ''Detected''; exit 0 }}' -f $test),
        '}',
        'exit 1'
    )

    return ($lines -join "`r`n")
}

function Get-IntuneScriptRuleSettings {
    <#
    .SYNOPSIS
        Resolves enforceSignatureCheck and runAs32Bit for a script rule.

    .DESCRIPTION
        Signature enforcement only asks the client to verify; it never signs.
        It is set when the detection category produced a valid
        signature, or when policy requires one - and a required signature that
        was not produced stops the publish instead of shipping an unenforced
        rule. Script host bitness comes from the definition, not a constant.

    .OUTPUTS
        [pscustomobject] EnforceSignatureCheck, RunAs32Bit.
    #>
    param([Parameter(Mandatory)]$Manifest)

    $status = ''
    if ($Manifest.PSObject.Properties['ScriptSigning'] -and $Manifest.ScriptSigning -and
        $Manifest.ScriptSigning.PSObject.Properties['Detection'] -and $Manifest.ScriptSigning.Detection) {
        $status = [string]$Manifest.ScriptSigning.Detection.Status
    }
    $signed = @('SignedAndVerified', 'ExistingSignatureValid') -contains $status
    $require = Get-PolicyFlag -Policy (Resolve-CommonSigningPolicy) -Name 'RequireDetection'
    if ($require -and -not $signed) {
        throw ("Valid detection script signatures are required, but the staged detection reports status '{0}'; re-stage with signing enabled before publishing to Intune." -f $(if ($status) { $status } else { 'none' }))
    }

    $runAs32Bit = $false
    if ($Manifest.PSObject.Properties['Execution'] -and $Manifest.Execution -and
        $Manifest.Execution.PSObject.Properties['ScriptHost']) {
        $runAs32Bit = ([string]$Manifest.Execution.ScriptHost -eq 'x86')
    }

    return [pscustomobject]@{
        EnforceSignatureCheck = ($signed -or $require)
        RunAs32Bit            = $runAs32Bit
    }
}

function New-IntuneDetectionScriptRule {
    <#
    .SYNOPSIS
        Builds a Graph PowerShell script detection rule from script content.

    .DESCRIPTION
        A finalized detection names a file whose bytes the signature covers;
        scriptContent carries those exact bytes so the signature survives the
        transport. Text is only encoded directly when no such file exists.
    #>
    param(
        [Parameter(Mandatory)]$Manifest,
        [AllowEmptyString()][string]$ScriptText = '',
        [AllowEmptyString()][string]$ScriptFile = ''
    )

    $settings = Get-IntuneScriptRuleSettings -Manifest $Manifest
    $content = $null
    if (-not [string]::IsNullOrWhiteSpace($ScriptFile) -and (Get-Command -Name Get-SignedScriptRepresentation -ErrorAction SilentlyContinue)) {
        $representation = Get-SignedScriptRepresentation -Path $ScriptFile
        $content = [string]$representation.Base64
    }
    if ([string]::IsNullOrWhiteSpace($content)) {
        $content = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($ScriptText))
    }
    # The client verifies the bytes in scriptContent, not the status the
    # manifest recorded at stage time.
    if ($settings.EnforceSignatureCheck) {
        Assert-ScriptSignatureBeforeSend -Bytes ([Convert]::FromBase64String($content)) -Context 'Intune detection script'
    }

    return @{
        '@odata.type'         = '#microsoft.graph.win32LobAppPowerShellScriptRule'
        ruleType              = 'detection'
        enforceSignatureCheck = $settings.EnforceSignatureCheck
        runAs32Bit            = $settings.RunAs32Bit
        scriptContent         = $content
        operationType         = 'notConfigured'
        operator              = 'notConfigured'
    }
}

function ConvertTo-IntuneWin32Rules {
    <#
    .SYNOPSIS
        Maps a stage manifest Detection onto Graph win32LobApp rules.

    .DESCRIPTION
        Field names per the v1.0 win32LobApp*Rule resources. RegistryKeyValue
        compares DisplayVersion-style strings with a version operation when
        the expected value parses as a version, string equality otherwise.
        Operators map one to one where Graph has an equivalent; any other
        operator is refused. A prefix, suffix, or substring operator has no
        native Graph equivalent: it becomes a generated script rule only when
        the profile set Detection.IntuneScriptConversion, because turning a
        validated native detector into a script silently is the behavior the
        catalog policy forbids. Compound detections map clause-per-rule (Graph
        ANDs all detection rules; OR-connected compounds are refused rather
        than silently narrowed).
    #>
    param(
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [AllowNull()][pscustomobject]$Profile
    )

    $det = $Manifest.Detection
    $scriptConversionAllowed = $false
    if ($det -and $det.PSObject.Properties['IntuneScriptConversion']) {
        $scriptConversionAllowed = ($det.IntuneScriptConversion -eq $true)
    }
    if (-not $scriptConversionAllowed -and $Profile -and $Profile.PSObject.Properties['Detection'] -and $Profile.Detection) {
        $scriptConversionAllowed = ($Profile.Detection.IntuneScriptConversion -eq $true)
    }
    $type = if ($det.Type) { [string]$det.Type } else { 'RegistryKeyValue' }

    $hiveRoot = { param($d) if ($d.PSObject.Properties['Hive'] -and [string]$d.Hive -match '^(CurrentUser|HKCU)$') { 'HKEY_CURRENT_USER\' } else { 'HKEY_LOCAL_MACHINE\' } }
    $operatorMap = @{
        IsEquals      = 'equal'
        NotEquals     = 'notEqual'
        GreaterThan   = 'greaterThan'
        GreaterEquals = 'greaterThanOrEqual'
        LessThan      = 'lessThan'
        LessEquals    = 'lessThanOrEqual'
    }
    $scriptOperators = @('BeginsWith', 'EndsWith', 'Contains')
    $mapOperator = {
        param($name, $context)
        if ($operatorMap.ContainsKey($name)) { return $operatorMap[$name] }
        throw "Detection operator '$name' ($context) has no Intune rule mapping."
    }
    $mapOne = {
        param($d, $dType)
        switch ($dType) {
            'RegistryKeyValue' {
                $expected = if ($d.ExpectedValue) { [string]$d.ExpectedValue } else { [string]$d.DisplayVersion }
                $valName = if ($d.ValueName) { [string]$d.ValueName } else { 'DisplayVersion' }
                # Missing operators default the way the ConfigMgr clause builder does.
                $opName = if ($d.Operator) { [string]$d.Operator } else { 'IsEquals' }
                if ($scriptOperators -contains $opName) {
                    if (-not $scriptConversionAllowed) {
                        throw ("Detection operator '{0}' on registry value '{1}' has no native Intune rule; converting it to a PowerShell detection script is an explicit profile choice (Detection.IntuneScriptConversion). Set it in the workbench, or publish this application to ConfigMgr only." -f $opName, $valName)
                    }
                    $generated = New-IntuneRegistryValueScriptRule -HiveRoot (& $hiveRoot $d) -KeyPath ([string]$d.RegistryKeyRelative) `
                        -ValueName $valName -Expected $expected -Operator $opName -Is64Bit ([bool]$d.Is64Bit)
                    return (New-IntuneDetectionScriptRule -Manifest $Manifest -ScriptText $generated)
                }
                $ver = $null
                $opType = if ([version]::TryParse($expected, [ref]$ver)) { 'version' } else { 'string' }
                $op = & $mapOperator $opName 'registry value'
                @{
                    '@odata.type'        = '#microsoft.graph.win32LobAppRegistryRule'
                    ruleType             = 'detection'
                    check32BitOn64System = (-not [bool]$d.Is64Bit)
                    keyPath              = ((& $hiveRoot $d) + ([string]$d.RegistryKeyRelative))
                    valueName            = $valName
                    operationType        = $opType
                    operator             = $op
                    comparisonValue      = $expected
                }
            }
            'RegistryKey' {
                @{
                    '@odata.type'        = '#microsoft.graph.win32LobAppRegistryRule'
                    ruleType             = 'detection'
                    check32BitOn64System = (-not [bool]$d.Is64Bit)
                    keyPath              = ((& $hiveRoot $d) + ([string]$d.RegistryKeyRelative))
                    valueName            = $null
                    operationType        = 'exists'
                    operator             = 'notConfigured'
                    comparisonValue      = $null
                }
            }
            'File' {
                $propType = [string]$d.PropertyType
                if ($propType -eq 'Version') {
                    $opName = if ($d.Operator) { [string]$d.Operator } else { 'GreaterEquals' }
                    $op = & $mapOperator $opName 'file version'
                    @{
                        '@odata.type'        = '#microsoft.graph.win32LobAppFileSystemRule'
                        ruleType             = 'detection'
                        path                 = [string]$d.FilePath
                        fileOrFolderName     = [string]$d.FileName
                        check32BitOn64System = (-not [bool]$d.Is64Bit)
                        operationType        = 'version'
                        operator             = $op
                        comparisonValue      = [string]$d.ExpectedValue
                    }
                }
                else {
                    @{
                        '@odata.type'        = '#microsoft.graph.win32LobAppFileSystemRule'
                        ruleType             = 'detection'
                        path                 = [string]$d.FilePath
                        fileOrFolderName     = [string]$d.FileName
                        check32BitOn64System = (-not [bool]$d.Is64Bit)
                        operationType        = 'exists'
                        operator             = 'notConfigured'
                        comparisonValue      = $null
                    }
                }
            }
            'Script' {
                $scriptFile = ''
                if ($d.PSObject.Properties['ScriptFile'] -and -not [string]::IsNullOrWhiteSpace([string]$d.ScriptFile)) {
                    $scriptFile = [string]$d.ScriptFile
                    if (-not [System.IO.Path]::IsPathRooted($scriptFile) -and $Manifest.PSObject.Properties['ContentRoot']) {
                        $scriptFile = Join-Path ([string]$Manifest.ContentRoot) $scriptFile
                    }
                    # Re-encoding the manifest text would only reproduce the signed bytes for
                    # an ASCII or BOM-less UTF-8 original, so a named-but-missing file is fatal
                    # rather than a silent fallback.
                    if (-not (Test-Path -LiteralPath ("FileSystem::" + $scriptFile) -PathType Leaf)) {
                        throw ("The manifest names detection script file '{0}' but it is missing under the content root; re-run the Stage phase so the finalized script is written before publishing." -f [string]$d.ScriptFile)
                    }
                }
                New-IntuneDetectionScriptRule -Manifest $Manifest -ScriptText ([string]$d.ScriptText) -ScriptFile $scriptFile
            }
            default { throw "Detection type '$dType' has no Intune rule mapping." }
        }
    }

    if ($type -eq 'Compound') {
        if ([string]$det.Connector -eq 'Or' -or ($det.PSObject.Properties['GroupSizes'] -and $det.GroupSizes)) {
            throw 'OR-connected compound detections cannot map to Intune rules (Graph ANDs all detection rules); use a Script detection for this app.'
        }
        $rules = @($det.Clauses | ForEach-Object { & $mapOne $_ ([string]$_.Type) })
        if ($rules.Count -gt 1 -and ($rules | Where-Object { $_['@odata.type'] -eq '#microsoft.graph.win32LobAppPowerShellScriptRule' })) {
            throw 'A prefix, suffix, or substring clause maps to a script rule, which this mapping does not combine with other clauses; use a Script detection for this app.'
        }
        return $rules
    }
    return @(& $mapOne $det $type)
}

function Test-IntuneManifestHasRules {
    <#
    .SYNOPSIS
        True when the manifest carries finished Graph rules.
    .DESCRIPTION
        A manifest converted from a ConfigMgr application holds IntuneRules:
        the detection and requirement rules already in Graph form, so the
        publisher sends them as they are.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Manifest)
    return ($Manifest.PSObject.Properties['IntuneRules'] -and @($Manifest.IntuneRules).Count -gt 0)
}

function ConvertFrom-RequirementsJson {
    <#
    .SYNOPSIS
        The requirement specs in the APP_PACKAGER_REQUIREMENTS JSON of a run.

    .DESCRIPTION
        The JSON is { SchemaVersion, Rules: [...] }, which the main window sets
        from the saved deployment conditions of an application. Malformed JSON
        throws instead of publishing without the rules the operator configured.
    #>
    param([AllowEmptyString()][string]$Json = '')

    if ([string]::IsNullOrWhiteSpace($Json)) { return @() }
    try { $parsed = $Json | ConvertFrom-Json -ErrorAction Stop }
    catch { throw "APP_PACKAGER_REQUIREMENTS is not valid JSON: $($_.Exception.Message)" }
    if ($parsed -and $parsed.PSObject.Properties['Rules'] -and $parsed.Rules) { return @($parsed.Rules) }
    return @()
}

function Get-IntuneRequirementDropKey {
    <#
    .SYNOPSIS
        The key that names one requirement rule of one application in Intune.AcceptedRequirementDrops.

    .DESCRIPTION
        The identity tag of the application in Intune (the tag that finds the
        app again on the next publish), a bar and the condition id. It does not
        change with the version.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Manifest, [AllowEmptyString()][string]$ConditionId = '')

    return ('{0}|{1}' -f (Get-IntuneIdentityTag -Manifest $Manifest), $ConditionId)
}

function Get-IntuneRequirementSpecs {
    <#
    .SYNOPSIS
        The requirement specs that the Intune publish of a manifest applies.

    .DESCRIPTION
        The same two sources as the ConfigMgr publish
        (Get-DeploymentTypeRequirementSpecs): the Requirements array of the
        manifest and the specs the run applies beside it (the saved deployment
        conditions). A spec that repeats an earlier one is applied once.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Manifest, [AllowNull()][object[]]$Extra = @())

    $specs = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $sources = @()
    if ($Manifest.PSObject.Properties['Requirements'] -and $Manifest.Requirements) { $sources += @($Manifest.Requirements) }
    if ($Extra) { $sources += @($Extra) }
    foreach ($spec in $sources) {
        if ($null -eq $spec) { continue }
        $value = $(if ($spec -is [System.Collections.IDictionary]) { $spec['Value'] } else { $spec.Value })
        $cultures = $(if ($spec -is [System.Collections.IDictionary]) { $spec['Cultures'] } else { $spec.Cultures })
        $identity = '{0}|{1}|{2}' -f [string]$(if ($spec -is [System.Collections.IDictionary]) { $spec['ConditionId'] } else { $spec.ConditionId }), [string]$value, (@($cultures) -join ',')
        if ($seen.Add($identity)) { $specs.Add($spec) }
    }
    return @($specs.ToArray())
}

function Get-IntuneRequirementScriptPlan {
    <#
    .SYNOPSIS
        Binds one requirement spec to its condition template and writes the check script.

    .DESCRIPTION
        Graph has no rule for a WMI value, an operating system language or a
        custom condition, so each becomes a PowerShell requirement rule that
        prints True or False and passes on the expected output. The binding is
        the one of the ConfigMgr publish: an unknown value or a missing value
        fails here too. A spec that cannot become such a script throws; the
        caller records the message as the gap.

    .OUTPUTS
        [pscustomobject] Template, Script, Expected, IsScriptCondition.
    #>
    param([Parameter(Mandatory)]$Spec, [Parameter(Mandatory)]$Templates)

    $read = { param($Object, $Name) if ($Object -is [System.Collections.IDictionary]) { if ($Object.Contains($Name)) { $Object[$Name] } else { $null } } elseif ($Object.PSObject.Properties[$Name]) { $Object.$Name } else { $null } }
    $quote = { param($Text) "'" + ([string]$Text -replace "'", "''") + "'" }

    $id = [string](& $read $Spec 'ConditionId')
    $template = @($Templates.Conditions | Where-Object { [string]$_.Id -eq $id } | Select-Object -First 1)[0]
    if (-not $template) {
        throw ("The requirement names the condition '{0}', which is not in the condition templates." -f $id)
    }
    if ([string]::IsNullOrWhiteSpace([string]$template.GlobalConditionName)) {
        throw ("Condition template '{0}' has no GlobalConditionName." -f $template.Id)
    }

    $ruleType = [string]$template.RuleType
    $kind = [string]$template.Kind
    $rawValue = & $read $Spec 'Value'
    $value = $null
    $cultures = @()
    $boolValue = $false
    switch ($ruleType) {
        'CommonValue' {
            $value = $(if ($null -eq $rawValue) { $null } else { [string]$rawValue })
            $mapping = @()
            if ($template.PSObject.Properties['Values'] -and $template.Values) { $mapping = @($template.Values.PSObject.Properties) }
            if ($mapping.Count -gt 0) {
                $mapped = $template.Values.PSObject.Properties[[string]$value]
                if (-not $mapped) {
                    throw ("Condition '{0}' has no mapping for value '{1}' (known: {2})." -f $id, $value, (($mapping | ForEach-Object { $_.Name }) -join ', '))
                }
                $value = [string]$mapped.Value
            }
            if ([string]::IsNullOrWhiteSpace($value)) { throw ("Condition '{0}' requires a Value." -f $id) }
        }
        'OperatingSystemLanguage' {
            foreach ($culture in @(& $read $Spec 'Cultures')) {
                if ([string]::IsNullOrWhiteSpace([string]$culture)) { continue }
                # A name that is not a language tag is a gap on every host; a newer .NET accepts some unknown names.
                if ([string]$culture -cnotmatch '^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,3}$') { throw ("The culture code '{0}' is not valid (for example de-DE)." -f $culture) }
                $cultures += [System.Globalization.CultureInfo]::GetCultureInfo([string]$culture).Name
            }
            if ($cultures.Count -eq 0) { throw ("Condition '{0}' requires at least one culture code (for example de-DE)." -f $id) }
        }
        'Boolean' {
            if ($rawValue -is [bool]) { $boolValue = $rawValue }
            else {
                $text = $(if ($null -eq $rawValue) { '' } else { [string]$rawValue })
                $parsed = $false
                if (-not [bool]::TryParse($text, [ref]$parsed)) { throw ("Condition '{0}' requires a boolean Value (got '{1}')." -f $id, $text) }
                $boolValue = $parsed
            }
        }
        'FreeDiskSpace' {
            $value = [string](ConvertTo-RequirementWholeNumber -ConditionId $id -Value $(if ($null -eq $rawValue) { '' } else { [string]$rawValue }))
        }
        default { throw ("Condition '{0}' has unsupported RuleType '{1}'." -f $id, $ruleType) }
    }
    if ($ruleType -ceq 'CommonValue' -and (Get-ConditionTemplateOperator -Template $template) -ne 'IsEquals') {
        $value = [string](ConvertTo-RequirementWholeNumber -ConditionId $id -Value $value)
    }

    $checkScript = $null
    $expected = $true
    if ($template.PSObject.Properties['IntuneScript'] -and -not [string]::IsNullOrWhiteSpace([string]$template.IntuneScript) -and $ruleType -in 'CommonValue', 'FreeDiskSpace') {
        # A built-in condition with a number: the check script reads the same value that the ConfigMgr condition reads. The value is a validated whole number.
        $checkScript = @('$ErrorActionPreference = ''SilentlyContinue''', ('Write-Output ([bool]({0}))' -f ([string]$template.IntuneScript -f $value))) -join "`r`n"
    }
    elseif ($ruleType -ceq 'CommonValue' -and $kind -ceq 'Wql' -and (Get-ConditionTemplateOperator -Template $template) -eq 'GreaterEquals') {
        if ([string]$template.Property -cnotmatch '^[A-Za-z0-9_]+$') { throw ("The WMI property name '{0}' is not a plain name." -f $template.Property) }
        $checkScript = @(
            '$ErrorActionPreference = ''SilentlyContinue'''
            ('$values = @(Get-CimInstance -Namespace {0} -ClassName {1} | ForEach-Object {{ [int64]$_.{2} }})' -f (& $quote $template.Namespace), (& $quote $template.Class), $template.Property)
            ('Write-Output (@($values | Where-Object {{ $_ -ge {0} }}).Count -gt 0)' -f $value)
        ) -join "`r`n"
    }
    elseif ($ruleType -ceq 'CommonValue' -and $kind -ceq 'Wql') {
        if ([string]::IsNullOrWhiteSpace([string]$template.Namespace) -or [string]::IsNullOrWhiteSpace([string]$template.Class) -or [string]::IsNullOrWhiteSpace([string]$template.Property)) {
            throw ("The condition '{0}' names no WMI namespace, class and property." -f $template.Id)
        }
        # A WMI property name goes into the script as code, so it must be a plain name.
        if ([string]$template.Property -cnotmatch '^[A-Za-z0-9_]+$') { throw ("The WMI property name '{0}' is not a plain name." -f $template.Property) }
        # True when some row of the WMI class has the value; the ConfigMgr rule compares with IsEquals.
        $checkScript = @(
            '$ErrorActionPreference = ''SilentlyContinue'''
            ('$values = @(Get-CimInstance -Namespace {0} -ClassName {1} | ForEach-Object {{ [string]$_.{2} }})' -f (& $quote $template.Namespace), (& $quote $template.Class), $template.Property)
            ('Write-Output ($values -contains {0})' -f (& $quote $value))
        ) -join "`r`n"
    }
    elseif ($ruleType -ceq 'OperatingSystemLanguage' -and $kind -ceq 'BuiltIn') {
        # True when the installed UI language of the operating system is one of the cultures.
        $checkScript = @(
            ('$cultures = @({0})' -f ((@($cultures) | ForEach-Object { & $quote $_ }) -join ', '))
            '$name = [System.Globalization.CultureInfo]::InstalledUICulture.Name'
            'Write-Output ($cultures -contains $name)'
        ) -join "`r`n"
    }
    elseif ($ruleType -ceq 'Boolean' -and $kind -ceq 'Script') {
        $checkScript = Get-ConditionTemplateScriptText -Template $template
        $expected = $boolValue
    }
    else {
        throw ("The condition '{0}' ({1} condition with the rule type {2}) has no Intune requirement rule." -f $template.Id, $kind, $ruleType)
    }

    return [pscustomobject]@{
        Template          = $template
        Script            = $checkScript
        Expected          = $expected
        IsScriptCondition = ($kind -ceq 'Script')
    }
}

function ConvertTo-IntuneRequirementRules {
    <#
    .SYNOPSIS
        Turns ConfigMgr requirement specs into Intune requirement rules.

    .DESCRIPTION
        Each spec becomes a win32LobAppPowerShellScriptRule of rule type
        requirement, or a gap: the message that says why no Intune rule exists.
        A gap never throws. With -SignScripts, a script condition follows the
        signing policy of the requirement category like the ConfigMgr global
        condition does; a required signature that is not produced throws,
        because no accepted drop covers it. The scripts that this module writes
        itself (WMI value, language) are never signed.

    .OUTPUTS
        [pscustomobject[]] Spec, Rule (hashtable or $null), Gap, Translated.
    #>
    param(
        [AllowNull()][object[]]$Specs = @(),
        [Parameter(Mandatory)]$Templates,
        [switch]$SignScripts
    )

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($spec in @($Specs)) {
        if ($null -eq $spec) { continue }
        $plan = $null
        $gap = $null
        try { $plan = Get-IntuneRequirementScriptPlan -Spec $spec -Templates $Templates }
        catch { $gap = [string]$_.Exception.Message }
        if ($null -eq $plan) {
            $result.Add([pscustomobject]@{ Spec = $spec; Rule = $null; Gap = $gap; Translated = $false })
            continue
        }

        $template = $plan.Template
        $content = [System.Text.Encoding]::UTF8.GetBytes([string]$plan.Script)
        $enforce = $false
        if ($SignScripts -and $plan.IsScriptCondition) {
            $policy = Resolve-CommonSigningPolicy
            $require = [bool](Get-PolicyFlag -Policy $policy -Name 'RequireRequirements')
            if ($require -or (Get-PolicyFlag -Policy $policy -Name 'SignRequirements')) {
                $identity = Get-ConditionScriptContentIdentity -Template $template
                $content = [byte[]]$identity.Bytes
                $enforce = ($require -and [bool]$identity.Signed)
            }
        }
        $name = $(if ([string]::IsNullOrWhiteSpace([string]$template.GlobalConditionName)) { [string]$template.Id } else { [string]$template.GlobalConditionName })
        if ($name.Length -gt 100) { $name = $name.Substring(0, 100) }
        $rule = @{
            '@odata.type'         = '#microsoft.graph.win32LobAppPowerShellScriptRule'
            ruleType              = 'requirement'
            displayName           = $name
            enforceSignatureCheck = $enforce
            runAs32Bit            = $false
            runAsAccount          = 'system'
            scriptContent         = [Convert]::ToBase64String($content)
            operationType         = 'string'
            operator              = 'equal'
            comparisonValue       = $(if ($plan.Expected) { 'True' } else { 'False' })
        }
        $result.Add([pscustomobject]@{ Spec = $spec; Rule = $rule; Gap = $null; Translated = $true })
    }
    return @($result.ToArray())
}

function Get-IntuneCompatibilityFindings {
    <#
    .SYNOPSIS
        Reports what an Intune publish of this manifest would and would not do.

    .DESCRIPTION
        The review pane and the publisher both read this list, so a blocking
        gap is visible before any Graph mutation instead of surfacing as a
        half-created app. Severity Blocking refuses the target; Review needs an
        operator decision; Info records a capability the adapter does not carry.

        Each ConfigMgr requirement of the application is translated to an Intune
        requirement rule (ConvertTo-IntuneRequirementRules). A requirement with
        no Intune rule is a Blocking finding, RequirementNotTranslatable, unless
        its drop is in AcceptedDrops (the Intune.AcceptedRequirementDrops
        setting); then it is a Review finding, RequirementDropped. Building the
        list never signs a script.

    .PARAMETER Requirements
        Requirement specs that the run applies beside the Requirements array of
        the manifest (the saved deployment conditions).

    .PARAMETER AcceptedDrops
        Keys (Get-IntuneRequirementDropKey) of the rules that may be left out of the app.

    .PARAMETER Templates
        The condition templates that the specs bind to; the saved or built-in ones when omitted.

    .OUTPUTS
        [pscustomobject[]] Severity, Code, Message, DropKey, CanAcceptDrop.
    #>
    param(
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [AllowNull()][object[]]$Requirements = @(),
        [AllowNull()][string[]]$AcceptedDrops = @(),
        [AllowNull()]$Templates = $null
    )

    $findings = New-Object System.Collections.Generic.List[object]
    $add = {
        param($Severity, $Code, $Message, $DropKey)
        $findings.Add([pscustomobject]@{
                Severity      = $Severity
                Code          = $Code
                Message       = $Message
                DropKey       = $(if ($DropKey) { [string]$DropKey } else { $null })
                CanAcceptDrop = [bool]($DropKey -and $Severity -eq 'Blocking')
            })
    }

    # Multi-DT means the same thing here as in Get-ManifestDeploymentTypeSpecs: more than one
    # entry, or a single entry whose name differs from the application. A one-entry manifest
    # named after the app is a plain single deployment type and publishes normally.
    $isMultiDt = $false
    if ($Manifest.PSObject.Properties['DeploymentTypes'] -and @($Manifest.DeploymentTypes).Count -gt 0) {
        $specAppName = [string]$Manifest.AppName
        try {
            $specs = @(Get-ManifestDeploymentTypeSpecs -Manifest $Manifest -NetworkContentPath '.' -AppName $specAppName)
            $isMultiDt = ($specs.Count -gt 1 -or $specs[0].DtName -ne $specAppName)
        }
        catch {
            # A findings pass never throws: an unresolvable variant set is reported as blocking.
            $isMultiDt = $true
        }
    }
    if ($isMultiDt) {
        & $add 'Blocking' 'MultipleDeploymentTypes' 'This application has deployment-type variants. Intune has no equivalent priority and fallback model, so the variant set cannot be published as one Win32 app.'
    }
    if ($Manifest.RequireUserInteraction -eq $true) {
        & $add 'Blocking' 'InteractiveInstall' 'This deployment type allows the user to interact with the installation. Intune runs Win32 installs silently, so an interactive profile cannot be published.'
    }

    # A manifest built from an existing ConfigMgr application carries finished
    # Graph rules (IntuneRules); there is no detection block to map.
    if (Test-IntuneManifestHasRules -Manifest $Manifest) {
        $finishedRules = @($Manifest.IntuneRules | Where-Object { $_ })
        if (@($finishedRules | Where-Object { [string]$_.ruleType -eq 'detection' }).Count -eq 0) {
            & $add 'Blocking' 'DetectionMissing' 'The finished Intune rules hold no detection rule, so Intune could not tell whether the app is installed.'
        }
        # The finished script rules are not signed. A policy that requires signed
        # detection or requirement scripts refuses them before any Graph call.
        $signingPolicy = Resolve-CommonSigningPolicy
        foreach ($finishedRule in $finishedRules) {
            if ([string]$finishedRule.'@odata.type' -ne '#microsoft.graph.win32LobAppPowerShellScriptRule') { continue }
            $requiredFlag = $(if ([string]$finishedRule.ruleType -eq 'detection') { 'RequireDetection' } else { 'RequireRequirements' })
            if (Get-PolicyFlag -Policy $signingPolicy -Name $requiredFlag) {
                & $add 'Blocking' 'ConvertedScriptNotSigned' ("The signing policy requires signed {0} scripts. The converted {0} script is not signed." -f [string]$finishedRule.ruleType)
            }
        }
    }
    else {
        try {
            [void](ConvertTo-IntuneWin32Rules -Manifest $Manifest)
        }
        catch {
            & $add 'Blocking' 'DetectionNotMappable' $_.Exception.Message
        }
    }

    # A manifest with finished Graph rules carries its requirements in them.
    if (-not (Test-IntuneManifestHasRules -Manifest $Manifest)) {
        $requirementSpecs = @(Get-IntuneRequirementSpecs -Manifest $Manifest -Extra $Requirements)
        if ($requirementSpecs.Count -gt 0) {
            if ($null -eq $Templates) { $Templates = Get-ConditionTemplates }
            foreach ($translation in @(ConvertTo-IntuneRequirementRules -Specs $requirementSpecs -Templates $Templates)) {
                $conditionId = [string]$(if ($translation.Spec -is [System.Collections.IDictionary]) { $translation.Spec['ConditionId'] } else { $translation.Spec.ConditionId })
                $dropKey = Get-IntuneRequirementDropKey -Manifest $Manifest -ConditionId $conditionId
                if ($translation.Translated) {
                    & $add 'Info' 'RequirementTranslated' ("The requirement '{0}' is published as a PowerShell requirement rule." -f $conditionId)
                }
                elseif (@($AcceptedDrops) -contains $dropKey) {
                    & $add 'Review' 'RequirementDropped' ("The requirement '{0}' has no Intune rule ({1}) and its drop is accepted for this application, so the published app is not gated by it." -f $conditionId, $translation.Gap)
                }
                else {
                    & $add 'Blocking' 'RequirementNotTranslatable' ("The requirement '{0}' has no Intune rule: {1} The app would install on devices that ConfigMgr skips. Remove the requirement, or accept its drop by adding this entry to the setting Intune.AcceptedRequirementDrops: {2}" -f $conditionId, $translation.Gap, $dropKey) $dropKey
                }
            }
        }
    }

    $architecture = [string]$Manifest.Architecture
    if ($Manifest.PSObject.Properties['IntuneAllowedArchitectures'] -and -not [string]::IsNullOrWhiteSpace([string]$Manifest.IntuneAllowedArchitectures)) {
        $unknownArchitectures = @(([string]$Manifest.IntuneAllowedArchitectures -split ',') | Where-Object { @('x86', 'x64', 'arm64') -notcontains $_.Trim() })
        if ($unknownArchitectures.Count -gt 0) {
            & $add 'Blocking' 'ArchitectureUnsupported' ("Architecture '{0}' has no allowedArchitectures value in the Graph v1.0 Win32 app resource (x86, x64, arm64)." -f ($unknownArchitectures -join ', '))
        }
    }
    elseif ([string]::IsNullOrWhiteSpace($architecture)) {
        & $add 'Review' 'ArchitectureUnresolved' 'The manifest declares no architecture, so the published app keeps the publisher default rather than a value resolved from the installer.'
    }
    elseif (@('x86', 'x64', 'arm64') -notcontains (Get-IntuneAllowedArchitecture -Architecture $architecture)) {
        & $add 'Blocking' 'ArchitectureUnsupported' ("Architecture '{0}' has no allowedArchitectures value in the Graph v1.0 Win32 app resource (x86, x64, arm64)." -f $architecture)
    }

    $timing = $Manifest.Timing
    if ($timing) {
        & $add 'Info' 'TimingNotApplied' 'Estimated and maximum runtime minutes are recorded in the build but not sent to Intune: the Graph v1.0 install-experience resource has no runtime property (Timing.IntuneApplied = false).'
    }
    if ([string]::IsNullOrWhiteSpace([string]$Manifest.SetupFile)) {
        & $add 'Info' 'SetupFileFromPackage' 'The manifest names no setup file, so the setup reference comes from the .intunewin package metadata.'
    }

    return @($findings.ToArray())
}

function Get-IntuneAllowedArchitecture {
    <#
    .SYNOPSIS
        Maps a manifest architecture onto a Graph windowsArchitecture value.

    .DESCRIPTION
        The v1.0 win32LobApp resource documents null, x86, x64 and arm64 for
        allowedArchitectures. Setting allowedArchitectures sets
        applicableArchitectures to none, so only one of the two is sent.
    #>
    param([AllowEmptyString()][string]$Architecture)

    switch -Regex ([string]$Architecture) {
        '^(?i)(x64|amd64|64|64-bit|x86_64)$' { return 'x64' }
        '^(?i)(x86|intel|32|32-bit)$'        { return 'x86' }
        '^(?i)(arm64|aarch64)$'              { return 'arm64' }
        default                              { return '' }
    }
}

function Get-IntuneIdentityTag {
    <#
    .SYNOPSIS
        The notes value that identifies an Intune app as this build's target.

    .DESCRIPTION
        'AppPackager:<ApplicationId>/<ProfileId>'. A manifest staged before the
        workbench carries neither id; it falls back to the packager-default
        profile of an application key derived from the title, which keeps a
        legacy app matchable without claiming an identity it never had.
    #>
    param([Parameter(Mandatory)][pscustomobject]$Manifest)

    $applicationId = [string]$Manifest.ApplicationId
    if ([string]::IsNullOrWhiteSpace($applicationId)) {
        $applicationId = 'legacy:' + (([string]$Manifest.AppName) -replace '[^\w.-]', '-')
    }
    $profileId = [string]$Manifest.ProfileId
    if ([string]::IsNullOrWhiteSpace($profileId)) { $profileId = 'default' }
    return ('AppPackager:{0}/{1}' -f $applicationId, $profileId)
}

function Get-IntuneNotesIdentityTags {
    # The identity tags in an app's notes: each line that is an AppPackager
    # tag and nothing else.
    param([AllowEmptyString()][string]$Notes)
    if ([string]::IsNullOrWhiteSpace($Notes)) { return @() }
    # An application id can carry a space (a custom packager's file name).
    return @($Notes -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^AppPackager:.+/.+$' })
}

# ---- supersedence of an Intune Win32 app (display name and publisher) ----

# The single beta exception (owner, Q-94b). Microsoft Graph v1.0 has no resource for app relationships: mobileAppSupersedence and
# the updateRelationships action exist only in /beta. Only the read of the relationships of the new app and the updateRelationships
# call use this base. Every other Graph call of the app uses v1.0. Beta can change without notice.
$script:IntuneRelationshipGraphBase = 'https://graph.microsoft.com/beta'

function Get-IntuneSupersedenceApplication {
    <#
    .SYNOPSIS
        The Win32 apps of the tenant that are other versions of this application: the same publisher and a display name that is a
        packaged title of the base title (the rule of Check ConfigMgr). Shaped for Select-SupersedenceOldApplication.
    #>
    param(
        [Parameter(Mandatory)][string]$Token, [Parameter(Mandatory)][string]$BaseTitle, [AllowEmptyString()][string]$Publisher = '',
        [string]$GraphBase = '',
        [ValidateSet('Commercial', 'USGov', 'USGovDoD')][string]$Cloud = 'Commercial'
    )
    if ([string]::IsNullOrWhiteSpace($GraphBase)) { $GraphBase = (Get-IntuneCloudEndpoints -Cloud $Cloud).GraphV1Base }
    Import-SupersedenceTitleRule
    $found = @()
    $uri = "$GraphBase/deviceAppManagement/mobileApps?`$filter=isof('microsoft.graph.win32LobApp')"
    while ($uri) {
        $page = Invoke-GraphJson -Method GET -Uri $uri -Token $Token
        foreach ($app in @($page.value)) {
            if ([string]$app.'@odata.type' -ne '#microsoft.graph.win32LobApp') { continue }
            if ([string]::IsNullOrWhiteSpace($Publisher) -or (Get-SupersedenceVendorKey -Vendor $Publisher) -ne (Get-SupersedenceVendorKey -Vendor ([string]$app.publisher))) { continue }
            if (-not (Test-MecmApplicationTitle -CMName $BaseTitle -Title ([string]$app.displayName))) { continue }
            $found += [pscustomobject]@{ Id = [string]$app.id; Title = [string]$app.displayName; SoftwareVersion = [string]$app.displayVersion; IsExpired = $false }
        }
        $uri = [string]$page.'@odata.nextLink'
    }
    return $found
}

function Get-IntuneSupersedenceBody {
    <#
    .SYNOPSIS
        The body of updateRelationships: the relationships the app already has, and the supersedence of the older app.
    .DESCRIPTION
        updateRelationships replaces every relationship of the app, so the dependencies and the supersedences that exist are
        sent again. Replace and uninstall is the Intune type replace; Replace is the type update.
    #>
    param([AllowNull()][object[]]$Existing = @(), [Parameter(Mandatory)][string]$OldAppId, [Parameter(Mandatory)][string]$Mode)
    $type = $(if ($Mode -eq 'ReplaceAndUninstall') { 'replace' } else { 'update' })
    $relationships = @()
    foreach ($rel in @($Existing)) {
        if ($null -eq $rel -or [string]$rel.targetType -ne 'child') { continue }
        $kind = [string]$rel.'@odata.type'
        if ($kind -eq '#microsoft.graph.mobileAppSupersedence') {
            if ([string]$rel.targetId -eq $OldAppId) { continue }
            $relationships += [ordered]@{ '@odata.type' = $kind; targetId = [string]$rel.targetId; supersedenceType = [string]$rel.supersedenceType }
        }
        elseif ($kind -eq '#microsoft.graph.mobileAppDependency') {
            $relationships += [ordered]@{ '@odata.type' = $kind; targetId = [string]$rel.targetId; dependencyType = [string]$rel.dependencyType }
        }
    }
    $relationships += [ordered]@{ '@odata.type' = '#microsoft.graph.mobileAppSupersedence'; targetId = $OldAppId; supersedenceType = $type }
    return @{ relationships = @($relationships) }
}

function Invoke-IntuneSupersedenceStep {
    <#
    .SYNOPSIS
        The supersedence step of an Intune publish: the older app (same publisher and title, the highest version below this one)
        and one relationship from the new app to it. Never throws; the result is NotRun, NoOlderVersion, Applied or NotApplied.
        The lookup of the older app uses v1.0. The relationship read and write use the beta base (the single beta exception).
    #>
    param(
        [Parameter(Mandatory)][string]$Token, [Parameter(Mandatory)][string]$AppId, [Parameter(Mandatory)][string]$NewTitle,
        [Parameter(Mandatory)][string]$NewVersion, [AllowEmptyString()][string]$Publisher = '', [Parameter(Mandatory)][string]$Mode,
        [string]$GraphBase = '', [string]$RelationshipGraphBase = '',
        [ValidateSet('Commercial', 'USGov', 'USGovDoD')][string]$Cloud = 'Commercial'
    )
    $result = { param($status, $message) [pscustomobject]@{ Status = $status; Message = $message; Warnings = @(); Failure = $(if ($status -eq 'NotApplied') { $message } else { $null }) } }
    if ($Mode -eq 'Off') { return (& $result 'NotRun' '') }
    $endpoints = Get-IntuneCloudEndpoints -Cloud $Cloud
    if ([string]::IsNullOrWhiteSpace($GraphBase)) { $GraphBase = $endpoints.GraphV1Base }
    if ([string]::IsNullOrWhiteSpace($RelationshipGraphBase)) {
        $RelationshipGraphBase = $(if ($Cloud -eq 'Commercial') { $script:IntuneRelationshipGraphBase } else { $endpoints.GraphBetaBase })
    }
    try {
        if ([string]::IsNullOrWhiteSpace($Publisher)) { return (& $result 'NoOlderVersion' ('Supersedence: no older version of {0} found; this app names no publisher, so no app can be matched as the older version.' -f $NewTitle)) }
        $baseTitle = Get-SupersedenceBaseTitle -AppName $NewTitle -Version $NewVersion
        $apps = @(Get-IntuneSupersedenceApplication -Token $Token -BaseTitle $baseTitle -Publisher $Publisher -GraphBase $GraphBase -Cloud $Cloud)
        $chosen = Select-SupersedenceOldApplication -Applications @($apps | Where-Object { $_.Id -ne $AppId }) -NewTitle $NewTitle -NewVersion $NewVersion
        if ($null -eq $chosen.Old) { return (& $result 'NoOlderVersion' $chosen.Summary) }
        $existing = @((Invoke-GraphJson -Method GET -Uri "$RelationshipGraphBase/deviceAppManagement/mobileApps/$AppId/relationships" -Token $Token).value)
        $already = @($existing | Where-Object { [string]$_.'@odata.type' -eq '#microsoft.graph.mobileAppSupersedence' -and [string]$_.targetId -eq [string]$chosen.Old.Id -and [string]$_.targetType -eq 'child' })
        if ($already.Count -gt 0) { return (& $result 'Applied' ("{0} already supersedes {1} {2}" -f $NewTitle, $chosen.Old.Title, $chosen.Old.SoftwareVersion)) }
        $body = Get-IntuneSupersedenceBody -Existing $existing -OldAppId ([string]$chosen.Old.Id) -Mode $Mode
        [void](Invoke-GraphJson -Method POST -Uri "$RelationshipGraphBase/deviceAppManagement/mobileApps/$AppId/updateRelationships" -Token $Token -Body $body)
        return (& $result 'Applied' ("{0} supersedes {1} {2}{3}" -f $NewTitle, $chosen.Old.Title, $chosen.Old.SoftwareVersion, $(if ($Mode -eq 'ReplaceAndUninstall') { ' and uninstalls it' } else { '' })))
    }
    catch { return (& $result 'NotApplied' ("The Intune app is published. The supersedence relationship was not created: {0}" -f $_.Exception.Message)) }
}

function Publish-IntuneWin32App {
    <#
    .SYNOPSIS
        Publishes a packaged .intunewin as an Intune Win32 app through Graph.

    .DESCRIPTION
        The complete v1.0 flow: create the win32LobApp (metadata, commands,
        detection rules from the stage manifest), create a content version
        and file entry, wait for the Azure Storage URI, upload the encrypted
        payload in blocks, commit with the package's fileEncryptionInfo,
        wait for commit, and patch committedContentVersion. A repeat publish
        sends the new metadata in that final patch, after the content is
        committed. Assignment is left to the operator in the Intune console.

        Requires an Entra app registration with application permission
        DeviceManagementApps.ReadWrite.All (admin-consented).

        IconPath sets largeIcon on the app entity as a mimeContent. Left empty
        it falls back to the manifest's Icon name resolved beside the
        .intunewin; an unresolvable icon leaves the property unset.

    .OUTPUTS
        [string] The created mobile app id.
    #>
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ClientId,
        # A SecureString or a text; it goes to Get-MsGraphToken as it is.
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][object]$ClientSecret,
        [Parameter(Mandatory)][string]$IntuneWinPath,
        [Parameter(Mandatory)][pscustomobject]$Manifest,
        [AllowEmptyString()][string]$Description = '',
        [string]$MinimumSupportedWindowsRelease = 'Windows10_21H2',
        [ValidateSet('x86', 'x64', 'arm64')][string]$Architecture = 'x64',
        [ValidateSet('Commercial', 'USGov', 'USGovDoD')][string]$Cloud = 'Commercial',
        [string]$GraphBase = '',
        [int]$PollTimeoutSec = 600,
        [AllowEmptyString()][string]$IconPath = '',
        # Requirement specs the run applies beside the manifest's own (the saved deployment conditions).
        [AllowNull()][object[]]$Requirements = @(),
        # Intune.AcceptedRequirementDrops: the requirements that may be left out of the app.
        [AllowNull()][string[]]$AcceptedRequirementDrops = @(),
        [AllowNull()]$ConditionTemplates = $null
    )

    if ([string]::IsNullOrWhiteSpace($GraphBase)) { $GraphBase = (Get-IntuneCloudEndpoints -Cloud $Cloud).GraphV1Base }

    $meta = Get-IntuneWinEncryptionInfo -Path $IntuneWinPath

    # Compatibility is decided before the first Graph mutation: a blocking gap
    # must not leave a half-created app behind in the tenant.
    $findings = @(Get-IntuneCompatibilityFindings -Manifest $Manifest -Requirements $Requirements -AcceptedDrops $AcceptedRequirementDrops -Templates $ConditionTemplates)
    foreach ($finding in $findings) {
        $level = if ($finding.Severity -eq 'Info') { 'INFO' } else { 'WARN' }
        Write-Log ("Intune compatibility         : [{0}] {1} - {2}" -f $finding.Severity, $finding.Code, $finding.Message) -Level $level
    }
    $blocking = @($findings | Where-Object { $_.Severity -eq 'Blocking' })
    if ($blocking.Count -gt 0) {
        throw ("This application cannot be published to Intune: {0}" -f (($blocking | ForEach-Object { "$($_.Code): $($_.Message)" }) -join ' | '))
    }

    $rules = @()
    if (Test-IntuneManifestHasRules -Manifest $Manifest) { $rules = @($Manifest.IntuneRules) }
    else {
        $rules = @(ConvertTo-IntuneWin32Rules -Manifest $Manifest)
        # The requirement rules follow the detection rules. A rule with no Intune form is left out
        # only when its drop was accepted; the findings above already refused every other one, and
        # this check holds for a caller that passes its own findings.
        $requirementSpecs = @(Get-IntuneRequirementSpecs -Manifest $Manifest -Extra $Requirements)
        if ($requirementSpecs.Count -gt 0) {
            $templates = $(if ($null -ne $ConditionTemplates) { $ConditionTemplates } else { Get-ConditionTemplates })
            foreach ($translation in @(ConvertTo-IntuneRequirementRules -Specs $requirementSpecs -Templates $templates -SignScripts)) {
                $conditionId = [string]$(if ($translation.Spec -is [System.Collections.IDictionary]) { $translation.Spec['ConditionId'] } else { $translation.Spec.ConditionId })
                if ($translation.Translated) { $rules += $translation.Rule }
                elseif (@($AcceptedRequirementDrops) -notcontains (Get-IntuneRequirementDropKey -Manifest $Manifest -ConditionId $conditionId)) {
                    throw ("The requirement '{0}' has no Intune rule: {1}" -f $conditionId, $translation.Gap)
                }
            }
        }
    }

    $installCommand = if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.InstallCommandLine)) { [string]$Manifest.InstallCommandLine } else { 'install.bat' }
    $uninstallCommand = if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.UninstallCommandLine)) { [string]$Manifest.UninstallCommandLine } else { 'uninstall.bat' }
    # The real entry the package runs; the prep tool's own setup reference is
    # only correct for the generic install.bat layout.
    $setupFilePath = if (-not [string]::IsNullOrWhiteSpace([string]$Manifest.SetupFile)) { [string]$Manifest.SetupFile } else { [string]$meta.SetupFile }

    # Display names are not identity: two profiles of one application can carry
    # the same title, and a renamed profile must not adopt a different app.
    $identityTag = Get-IntuneIdentityTag -Manifest $Manifest

    # The definition's architecture wins over the caller's default; an
    # unmappable value was already refused by the compatibility findings.
    $resolvedArchitecture = Get-IntuneAllowedArchitecture -Architecture ([string]$Manifest.Architecture)
    if ([string]::IsNullOrWhiteSpace($resolvedArchitecture)) { $resolvedArchitecture = $Architecture }
    # A converted ConfigMgr application names the architecture set itself.
    if ($Manifest.PSObject.Properties['IntuneAllowedArchitectures'] -and -not [string]::IsNullOrWhiteSpace([string]$Manifest.IntuneAllowedArchitectures)) {
        $resolvedArchitecture = (([string]$Manifest.IntuneAllowedArchitectures -split ',') | ForEach-Object { $_.Trim() }) -join ','
    }

    $token = Get-MsGraphToken -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -Cloud $Cloud

    # Repeat publishes update the existing app (new content version on the
    # same app identity) instead of stacking duplicates in the console.
    # Identity first: an app renamed in the tenant keeps its tag but no longer matches a
    # display-name filter, and `notes` is not a filterable property, so the Win32 apps are
    # listed and matched here.
    $tagged = @()
    $uri = "$GraphBase/deviceAppManagement/mobileApps?`$filter=isof('microsoft.graph.win32LobApp')"
    while ($uri) {
        $page = Invoke-GraphJson -Method GET -Uri $uri -Token $token
        $tagged += @($page.value | Where-Object {
            $_.'@odata.type' -eq '#microsoft.graph.win32LobApp' -and (Get-IntuneNotesIdentityTags -Notes ([string]$_.notes)) -contains $identityTag
        })
        $uri = [string]$page.'@odata.nextLink'
    }
    if ($tagged.Count -gt 1) {
        throw ("Multiple Intune apps carry the identity tag '{0}' (ids: {1}); resolve the duplicates before publishing." -f $identityTag, (($tagged | ForEach-Object { [string]$_.id }) -join ', '))
    }

    $existingApp = $null
    if ($tagged.Count -eq 1) {
        $existingApp = $tagged[0]
    }
    else {
        $filterName = ([string]$Manifest.AppName) -replace "'", "''"
        $existing = Invoke-GraphJson -Method GET -Uri ("$GraphBase/deviceAppManagement/mobileApps?`$filter=displayName eq '$filterName'") -Token $token
        # An app that carries the tag of another application or profile is
        # that build's target; a shared display name does not make it this one.
        $candidates = @($existing.value | Where-Object {
            # A legacy tag is derived from the title, not from an application
            # identity, so an app that carries only that tag can be adopted.
            $_.'@odata.type' -eq '#microsoft.graph.win32LobApp' -and
            @(Get-IntuneNotesIdentityTags -Notes ([string]$_.notes) | Where-Object { $_ -notlike 'AppPackager:legacy:*' }).Count -eq 0
        })
        if ($candidates.Count -gt 1) {
            throw ("Multiple Intune apps are named '{0}' and none carries this application's identity tag (ids: {1}); rename or tag the intended app before publishing." -f $Manifest.AppName, (($candidates | ForEach-Object { [string]$_.id }) -join ', '))
        }
        $existingApp = @($candidates) | Select-Object -First 1
    }

    $appBody = @{
        '@odata.type'                  = '#microsoft.graph.win32LobApp'
        displayName                    = [string]$Manifest.AppName
        description                    = $(if ($Description) { $Description } else { [string]$Manifest.AppName })
        publisher                      = [string]$Manifest.Publisher
        fileName                       = (Split-Path -Leaf $IntuneWinPath)
        setupFilePath                  = $setupFilePath
        installCommandLine             = $installCommand
        uninstallCommandLine           = $uninstallCommand
        notes                          = $identityTag
        # Graph sets applicableArchitectures to none when allowedArchitectures
        # carries a value, so only the newer property is sent.
        allowedArchitectures           = $resolvedArchitecture
        minimumSupportedWindowsRelease = $MinimumSupportedWindowsRelease
        installExperience              = @{
            # A manifest that installs for the user (per-user installer, HKCU
            # registration) runs in the user context in Intune as well.
            runAsAccount          = $(if ([string]$Manifest.InstallationBehaviorType -eq 'InstallForUser') { 'user' } else { 'system' })
            deviceRestartBehavior = 'basedOnReturnCode'
        }
        rules                          = $rules
        returnCodes                    = @(
            @{ returnCode = 0;    type = 'success' }
            @{ returnCode = 1707; type = 'success' }
            @{ returnCode = 3010; type = 'softReboot' }
            @{ returnCode = 1641; type = 'hardReboot' }
            @{ returnCode = 1618; type = 'retry' }
        )
    }
    # A converted ConfigMgr application keeps its own return codes, restart
    # behavior and minimum hardware values (Graph v1.0 properties).
    if ($Manifest.PSObject.Properties['IntuneReturnCodes'] -and @($Manifest.IntuneReturnCodes).Count -gt 0) {
        $appBody['returnCodes'] = @($Manifest.IntuneReturnCodes | ForEach-Object { @{ returnCode = [int]$_.returnCode; type = [string]$_.type } })
    }
    if ($Manifest.PSObject.Properties['IntuneRestartBehavior'] -and -not [string]::IsNullOrWhiteSpace([string]$Manifest.IntuneRestartBehavior)) {
        $appBody['installExperience']['deviceRestartBehavior'] = [string]$Manifest.IntuneRestartBehavior
    }
    if ($Manifest.PSObject.Properties['IntuneMinimums'] -and $Manifest.IntuneMinimums) {
        $minimumPairs = @()
        if ($Manifest.IntuneMinimums -is [System.Collections.IDictionary]) { $minimumPairs = @($Manifest.IntuneMinimums.GetEnumerator() | ForEach-Object { [pscustomobject]@{ Name = [string]$_.Key; Value = $_.Value } }) }
        else { $minimumPairs = @($Manifest.IntuneMinimums.PSObject.Properties | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Value = $_.Value } }) }
        foreach ($minimum in $minimumPairs) {
            if (@('MinimumMemoryInMB', 'MinimumNumberOfProcessors', 'MinimumCpuSpeedInMHz', 'MinimumFreeDiskSpaceInMB') -contains $minimum.Name) {
                $appBody[$minimum.Name.Substring(0, 1).ToLowerInvariant() + $minimum.Name.Substring(1)] = [int]$minimum.Value
            }
        }
    }

    # "Any Windows architecture" has a documented value only on
    # applicableArchitectures (a combination of x86 and x64); allowedArchitectures
    # takes one architecture. A converted application that ran on both sends the
    # documented property.
    if ($Manifest.PSObject.Properties['IntuneAllowedArchitectures'] -and -not [string]::IsNullOrWhiteSpace([string]$Manifest.IntuneAllowedArchitectures)) {
        $architectureSet = @($resolvedArchitecture -split ',' | ForEach-Object { $_.Trim() } | Sort-Object -Unique)
        if ($architectureSet.Count -eq 2 -and $architectureSet -contains 'x86' -and $architectureSet -contains 'x64') {
            $appBody.Remove('allowedArchitectures')
            $appBody['applicableArchitectures'] = 'x86,x64'
        }
    }

    # largeIcon is a mimeContent (type + base64 bytes) on the app entity, not a
    # separate upload. An unresolvable icon leaves the property unset rather
    # than failing the publish.
    $resolvedIconPath = $IconPath
    # A custom icon chosen in the workbench outranks the packager's extracted
    # or icon-pack image, which a later pack refresh would otherwise restore.
    if ([string]::IsNullOrWhiteSpace($resolvedIconPath) -and
        ($Manifest.PSObject.Properties.Name -contains 'CustomIcon') -and
        -not [string]::IsNullOrWhiteSpace([string]$Manifest.CustomIcon)) {
        $resolvedIconPath = Join-Path (Split-Path -Path $IntuneWinPath -Parent) ([string]$Manifest.CustomIcon)
    }
    if ([string]::IsNullOrWhiteSpace($resolvedIconPath) -and
        ($Manifest.PSObject.Properties.Name -contains 'Icon') -and
        -not [string]::IsNullOrWhiteSpace([string]$Manifest.Icon)) {
        $resolvedIconPath = Join-Path (Split-Path -Path $IntuneWinPath -Parent) ([string]$Manifest.Icon)
    }
    if (-not [string]::IsNullOrWhiteSpace($resolvedIconPath)) {
        $largeIcon = Get-IconMimeContent -Path $resolvedIconPath
        if ($largeIcon) {
            $appBody['largeIcon'] = $largeIcon
            Write-Log ("Intune app icon              : {0} ({1})" -f (Split-Path -Leaf $resolvedIconPath), $largeIcon.type)
        }
        else {
            Write-Log ("Intune app icon not applied  : {0}" -f $resolvedIconPath) -Level WARN
        }
    }

    if ($existingApp) {
        # Notes can hold operator text. The tag is added on its own first
        # line when the app is adopted, and the notes stay as they are once
        # they carry the tag.
        $existingNotes = [string]$existingApp.notes
        if ((Get-IntuneNotesIdentityTags -Notes $existingNotes) -contains $identityTag) { $appBody['notes'] = $existingNotes }
        else {
            # A legacy tag is replaced by the identity tag; other text stays.
            $kept = @($existingNotes -split "`r?`n" | Where-Object { $_.Trim() -notlike 'AppPackager:legacy:*' }) -join "`r`n"
            if (-not [string]::IsNullOrWhiteSpace($kept)) { $appBody['notes'] = $identityTag + "`r`n" + $kept.Trim() }
        }
        $appId = [string]$existingApp.id
        # The detection rules, commands and setup file describe the new content,
        # so they reach the app in the same request that commits that content.
        # A failed upload leaves the app as it was.
        Write-Log ("Updating Intune Win32 app    : {0} (app id {1})" -f $Manifest.AppName, $appId)
    }
    else {
        Write-Log ("Creating Intune Win32 app    : {0}" -f $Manifest.AppName)
        $app = Invoke-GraphJson -Method POST -Uri "$GraphBase/deviceAppManagement/mobileApps" -Token $token -Body $appBody
        $appId = [string]$app.id
        Write-Log ("Intune app id                : {0}" -f $appId)
    }

    $lobBase = "$GraphBase/deviceAppManagement/mobileApps/$appId/microsoft.graph.win32LobApp"
    $content = Invoke-GraphJson -Method POST -Uri "$lobBase/contentVersions" -Token $token -Body @{}
    $contentId = [string]$content.id

    $payload = Export-IntuneWinPayload -Path $IntuneWinPath -Destination ([System.IO.Path]::GetTempFileName())
    try {
        $fileBody = @{
            '@odata.type' = '#microsoft.graph.mobileAppContentFile'
            name          = $meta.FileName
            size          = [long]$meta.UnencryptedContentSize
            sizeEncrypted = [long]$payload.Size
            manifest      = $null
            isDependency  = $false
        }
        $file = Invoke-GraphJson -Method POST -Uri "$lobBase/contentVersions/$contentId/files" -Token $token -Body $fileBody
        $fileId = [string]$file.id
        $fileUri = "$lobBase/contentVersions/$contentId/files/$fileId"

        $deadline = (Get-Date).AddSeconds($PollTimeoutSec)
        do {
            Start-Sleep -Seconds 3
            $file = Invoke-GraphJson -Method GET -Uri $fileUri -Token $token
            if ([string]$file.uploadState -match 'Failed|TimedOut') { throw "Azure storage URI request failed: $($file.uploadState)" }
        } until ($file.azureStorageUri -or (Get-Date) -gt $deadline)
        if (-not $file.azureStorageUri) { throw 'Timed out waiting for the Azure storage upload URI.' }

        Write-Log "Uploading encrypted payload  : $([math]::Round($payload.Size / 1MB, 1)) MB"
        Invoke-AzureBlobUpload -Uri ([string]$file.azureStorageUri) -FilePath $payload.Path

        $commitBody = @{
            fileEncryptionInfo = @{
                encryptionKey        = $meta.EncryptionKey
                macKey               = $meta.MacKey
                initializationVector = $meta.InitializationVector
                mac                  = $meta.Mac
                profileIdentifier    = $meta.ProfileIdentifier
                fileDigest           = $meta.FileDigest
                fileDigestAlgorithm  = $meta.FileDigestAlgorithm
            }
        }
        Invoke-GraphJson -Method POST -Uri "$fileUri/commit" -Token $token -Body $commitBody | Out-Null

        $deadline = (Get-Date).AddSeconds($PollTimeoutSec)
        do {
            Start-Sleep -Seconds 5
            $file = Invoke-GraphJson -Method GET -Uri $fileUri -Token $token
            if ([string]$file.uploadState -match 'commitFileFailed|commitFileTimedOut') { throw "Content commit failed: $($file.uploadState)" }
        } until ([string]$file.uploadState -eq 'commitFileSuccess' -or (Get-Date) -gt $deadline)
        if ([string]$file.uploadState -ne 'commitFileSuccess') { throw "Timed out waiting for content commit (last state: $($file.uploadState))." }

        $finalBody = @{
            '@odata.type'           = '#microsoft.graph.win32LobApp'
            committedContentVersion = $contentId
        }
        if ($existingApp) {
            foreach ($key in @($appBody.Keys)) { $finalBody[$key] = $appBody[$key] }
        }
        Invoke-GraphJson -Method PATCH -Uri "$GraphBase/deviceAppManagement/mobileApps/$appId" -Token $token -Body $finalBody | Out-Null

        Write-Log ("Published to Intune          : {0} (app id {1})" -f $Manifest.AppName, $appId)
        return $appId
    }
    finally {
        Remove-Item -LiteralPath $payload.Path -Force -ErrorAction SilentlyContinue
    }
}

Export-ModuleMember -Function Get-IntuneWinEncryptionInfo, Export-IntuneWinPayload, Get-IntuneCloudEndpoints, Get-MsGraphToken, Invoke-GraphJson, Invoke-AzureBlobUpload, ConvertTo-IntuneWin32Rules, Publish-IntuneWin32App, Get-IntuneSupersedenceApplication, Get-IntuneSupersedenceBody, Invoke-IntuneSupersedenceStep, Get-IntuneCompatibilityFindings, ConvertTo-IntuneRequirementRules, ConvertFrom-RequirementsJson, Get-IntuneRequirementSpecs, Get-IntuneRequirementDropKey, Get-IntuneAllowedArchitecture, Get-IntuneIdentityTag, Get-IntuneScriptRuleSettings, New-IntuneDetectionScriptRule
