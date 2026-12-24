<#
.SYNOPSIS
    Shared core module for the Configuration Manager tool suite.

.DESCRIPTION
    Vendored into each consumer tool at Lib\SuiteCommon\ by
    sync-suitecommon.ps1. Provides:
      - Structured logging (Initialize-Logging, Write-Log, Write-LogErrorRecord)
      - ConfigMgr site connection management (Connect-CMSite, Disconnect-CMSite,
        Test-CMConnection, Get-CMConnectionInfo)
      - Flat JSON settings persistence (Read-SuiteSettings, Save-SuiteSettings)

    Consumers never edit the vendored copy; changes flow through the
    app-packager-suite repository and synchronize again.

.EXAMPLE
    # Top of a consumer tool module (Module\<Tool>Common.psm1):
    if (-not (Get-Module SuiteCommon)) {
        Import-Module (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Global -DisableNameChecking
    }
#>

# ---------------------------------------------------------------------------
# Module-scoped state
# ---------------------------------------------------------------------------

$script:__SuiteLogPath         = $null
$script:__SuiteVerbose         = $false
$script:OriginalLocation       = $null
$script:SuiteErrorTextType     = $null
$script:ConnectedSiteCode      = $null
$script:ConnectedSMSProvider   = $null
$script:ConnectedAt            = $null

# ---------------------------------------------------------------------------
# Host environment
# ---------------------------------------------------------------------------

function Repair-WindowsPowerShellModulePath {
    <#
    .SYNOPSIS
        Removes PowerShell 7 module directories from the process PSModulePath.

    .DESCRIPTION
        A Windows PowerShell process launched from PowerShell 7 inherits the
        7.x module directories ahead of the 5.1 ones. The launching runspace
        copes, but every runspace opened later in the process and every child
        powershell.exe autoloads Microsoft.PowerShell.Utility from the 7.x
        manifest, which carries no Get-FileHash or ConvertFrom-Json under
        5.1. The process environment is rewritten once, so anything created
        afterwards inherits the 5.1 roots. Runs at module load; safe to call
        again. A portable PowerShell 7 (unpacked to any folder) is found by the
        pwsh.exe beside its Modules folder, so its folder goes too.

    .OUTPUTS
        [bool] True when the path changed.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Process-environment hygiene at startup; no user-visible state to confirm.')]
    param()

    # The inheritance problem exists only in a Windows PowerShell process;
    # under PowerShell 7 the 7.x roots are the host's own and must stay.
    if ($PSVersionTable.PSEdition -eq 'Core') { return $false }
    $current = [string]$env:PSModulePath
    $winPsModules = Join-Path $PSHOME 'Modules'
    # A PowerShell 7 that was unpacked to another folder (a portable copy) keeps its own Modules folder on the
    # inherited path. Such a folder is found by the pwsh.exe beside it.
    $roots = @($current -split ';' | Where-Object {
            $_ -and $_ -notmatch '(?i)[\\/]PowerShell[\\/](7[\\/]|Modules)|microsoft\.powershell_' -and
            -not (Test-Path -LiteralPath ($_.TrimEnd('\', '/') + '\..\pwsh.exe') -ErrorAction SilentlyContinue)
        })
    if ($roots -notcontains $winPsModules) { $roots = @($winPsModules) + $roots }
    $repaired = ($roots -join ';')
    if ($repaired -eq $current) { return $false }
    $env:PSModulePath = $repaired
    return $true
}

# Import-time repair: consumers import this module before opening any
# background runspace or child process.
[void](Repair-WindowsPowerShellModulePath)

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

function Initialize-Logging {
    <#
    .SYNOPSIS
        Sets the log file path and verbose behavior for Write-Log.

    .DESCRIPTION
        -Attach appends to an existing file instead of writing a fresh
        header (used by background runspaces that share the shell's log).
        Verbose diagnostics: the explicit switch wins; otherwise the
        SUITE_VERBOSE environment variable enables DEBUG console output
        unless it holds an explicit off value (0/false/no).
    #>
    param(
        [string]$LogPath,
        [switch]$Attach,
        [switch]$VerboseLogging
    )

    # A whitespace-only path reaches Set-Content as a filename Windows strips
    # to nothing and throws DirectoryNotFoundException; treat it as no path.
    if (-not [string]::IsNullOrWhiteSpace($LogPath)) { $LogPath = $LogPath.Trim() } else { $LogPath = $null }

    $script:__SuiteLogPath = $LogPath

    $envVerbose = $env:SUITE_VERBOSE
    $script:__SuiteVerbose = [bool]$VerboseLogging -or
        (-not [string]::IsNullOrWhiteSpace($envVerbose) -and $envVerbose -notin @('0', 'false', 'no'))

    if ($LogPath) {
        $parentDir = Split-Path -Path $LogPath -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
        }

        if (-not $Attach) {
            $header = "[{0}] [INFO ] === Log initialized ===" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            Set-Content -LiteralPath $LogPath -Value $header -Encoding UTF8
        }
    }

    if ($script:__SuiteVerbose) {
        Write-Log "Verbose logging enabled (DEBUG lines on console and in log file)." -Level DEBUG
    }
}

function Write-Log {
    <#
    .SYNOPSIS
        Writes a timestamped, severity-tagged log message.

    .DESCRIPTION
        INFO  -> Write-Host (stdout)
        WARN  -> Write-Host (stdout)
        ERROR -> Write-Host (stdout) + $host.UI.WriteErrorLine (stderr)
        DEBUG -> log file always; console only when verbose logging is
                 enabled (Initialize-Logging -VerboseLogging or the
                 SUITE_VERBOSE environment variable).

        -Quiet suppresses all console output but still writes to the log file.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification='Write-Log is the single console-surfacing path; Write-Host is the deliberate contract so lines reach both the host and the file log.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification='Write-Log is the suite-wide logging contract on Windows PowerShell 5.1, which ships no Write-Log.')]
    param(
        [AllowEmptyString()]
        [Parameter(Mandatory, Position = 0)]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR', 'DEBUG')]
        [string]$Level = 'INFO',

        [switch]$Quiet
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $formatted = "[{0}] [{1,-5}] {2}" -f $timestamp, $Level, $Message

    $suppressConsole = $Quiet -or ($Level -eq 'DEBUG' -and -not $script:__SuiteVerbose)

    if (-not $suppressConsole) {
        Write-Host $formatted

        if ($Level -eq 'ERROR') {
            $host.UI.WriteErrorLine($formatted)
        }
    }

    if ($script:__SuiteLogPath) {
        # Concurrent writers (a background runspace sharing the shell's log
        # via -Attach) collide on the per-line open/close and the sharing
        # violation silently drops the line - measured at 35-86% loss under
        # contention. A named mutex keyed on the path serializes every
        # SuiteCommon writer in the session; the retry loop still covers
        # non-SuiteCommon writers holding the file.
        $mutexName = 'SuiteCommonLog_' + ($script:__SuiteLogPath.ToLowerInvariant() -replace '[\\/:]', '_')
        $mutex = $null
        $owned = $false
        try {
            $mutex = New-Object System.Threading.Mutex($false, $mutexName)
            try { $owned = $mutex.WaitOne(2000) }
            catch [System.Threading.AbandonedMutexException] { $owned = $true }
            for ($attempt = 1; $attempt -le 3; $attempt++) {
                try {
                    Add-Content -LiteralPath $script:__SuiteLogPath -Value $formatted -Encoding UTF8 -ErrorAction Stop
                    break
                }
                catch {
                    if ($attempt -lt 3) { Start-Sleep -Milliseconds 5 }
                }
            }
        }
        catch { $null = $_ }
        finally {
            if ($mutex) {
                if ($owned) { try { $mutex.ReleaseMutex() } catch { $null = $_ } }
                $mutex.Dispose()
            }
        }
    }
}

function Write-LogErrorRecord {
    <#
    .SYNOPSIS
        Logs full diagnostics for an ErrorRecord: exception chain, error id,
        failing file/line/statement, and the script stack trace.

    .DESCRIPTION
        Designed for catch blocks. The InvocationInfo position and
        ScriptStackTrace identify the exact line that threw, which a bare
        $_.Exception.Message never reveals.

    .PARAMETER Level
        Log level for the diagnostic lines. Default ERROR. Pass DEBUG when
        the caller already emits its own single ERROR summary line and the
        detail should only land in the log file.
    #>
    param(
        [Parameter(Mandatory)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord,

        [string]$Context = '',

        [ValidateSet('ERROR', 'WARN', 'DEBUG')]
        [string]$Level = 'ERROR'
    )

    if ($Context) {
        Write-Log ("Failure context              : {0}" -f $Context) -Level $Level
    }

    $ex = $ErrorRecord.Exception
    if ($ex) {
        Write-Log ("Exception                    : {0}: {1}" -f $ex.GetType().FullName, $ex.Message) -Level $Level
        $inner = $ex.InnerException
        while ($inner) {
            Write-Log ("Inner exception              : {0}: {1}" -f $inner.GetType().FullName, $inner.Message) -Level $Level
            $inner = $inner.InnerException
        }
    }

    Write-Log ("FullyQualifiedErrorId        : {0}" -f $ErrorRecord.FullyQualifiedErrorId) -Level $Level

    $ii = $ErrorRecord.InvocationInfo
    if ($ii) {
        if ($ii.ScriptName) {
            Write-Log ("Failing location             : {0}:{1}" -f $ii.ScriptName, $ii.ScriptLineNumber) -Level $Level
        }
        if ($ii.Line) {
            Write-Log ("Failing statement            : {0}" -f $ii.Line.Trim()) -Level $Level
        }
    }

    if ($ErrorRecord.ScriptStackTrace) {
        foreach ($frame in ($ErrorRecord.ScriptStackTrace -split "`r?`n")) {
            Write-Log ("Stack                        : {0}" -f $frame) -Level $Level
        }
    }
}

# ---------------------------------------------------------------------------
# CM Connection
# ---------------------------------------------------------------------------

function Resolve-ConfigurationManagerModulePath {
    <#
    .SYNOPSIS
        Locates ConfigurationManager.psd1 from the console install.

    .DESCRIPTION
        SMS_ADMIN_UI_PATH points at ...\AdminConsole\bin\i386; the module
        manifest lives at ...\AdminConsole\bin\ConfigurationManager.psd1.
        Split-Path gives a normalized parent: a literal '..' in the module
        path breaks the CM manifest's relative resolution of its nested
        submodules, and the first Get-CM* autoload then fails with
        "module could not be loaded".
    #>
    $candidates = @()

    if ($env:SMS_ADMIN_UI_PATH) {
        $candidates += (Join-Path (Split-Path -Parent $env:SMS_ADMIN_UI_PATH) 'ConfigurationManager.psd1')
    }

    $candidates += @(
        'C:\Program Files (x86)\Microsoft Configuration Manager\AdminConsole\bin\ConfigurationManager.psd1',
        'C:\Program Files\Microsoft Configuration Manager\AdminConsole\bin\ConfigurationManager.psd1',
        'C:\Program Files (x86)\Microsoft Endpoint Manager\AdminConsole\bin\ConfigurationManager.psd1',
        'C:\Program Files\Microsoft Endpoint Manager\AdminConsole\bin\ConfigurationManager.psd1'
    )

    foreach ($candidate in ($candidates | Where-Object { $_ } | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $candidate) { return $candidate }
    }

    return $null
}

function Resolve-SuiteHostName {
    # The full DNS name of a computer name, or $null when the lookup fails.
    param([Parameter(Mandatory)][string]$Name)
    try { return [string][System.Net.Dns]::GetHostEntry($Name).HostName }
    catch { return $null }
}

function Test-SuiteCMDriveRoot {
    # True when the root of a site drive names the provider: the same text, or one side in the short form that DNS
    # resolves to the full name on the other side. The same first label does not prove the same host: the DNS suffix
    # of this computer can complete the short name with another domain. A failed lookup is not a match.
    param([AllowEmptyString()][string]$Root, [AllowEmptyString()][string]$Provider)
    $have = $Root.Trim().TrimEnd('\')
    $want = $Provider.Trim().TrimEnd('\')
    if ($have -eq $want) { return $true }
    if ($have.Contains('.') -eq $want.Contains('.') -or ($have -split '\.')[0] -ne ($want -split '\.')[0]) { return $false }
    if ($have.Contains('.')) { $full = $have; $short = $want } else { $full = $want; $short = $have }
    $resolved = Resolve-SuiteHostName -Name $short
    return [bool]($resolved -and $resolved.TrimEnd('.') -eq $full.TrimEnd('.'))
}

function Test-SuiteCMDriveProvider {
    <#
    .SYNOPSIS
        True when an open site drive can serve the provider that is asked for.
    .DESCRIPTION
        The root of the drive in the same text passes. The other name form (short or full) passes only when DNS completes
        the short name to the full name and the connection of the drive is to that computer: an open drive keeps its
        connection when DNS changes. A drive that does not show its server does not pass in the other form.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Drive, [AllowEmptyString()][string]$Provider)
    $root = [string]$Drive.Root
    if (-not (Test-SuiteCMDriveRoot -Root $root -Provider $Provider)) { return $false }
    $have = $root.Trim().TrimEnd('\')
    $want = $Provider.Trim().TrimEnd('\')
    if ($have -eq $want) { return $true }
    $full = $(if ($have.Contains('.')) { $have } else { $want }).TrimEnd('.')
    $connected = ''
    try { $connected = ([string]$Drive.Connection.NamedValueDictionary['ProviderMachineName']).TrimEnd('.') }
    catch { Write-Verbose ('The drive does not show its server: {0}' -f $_.Exception.Message) }
    return ($connected -eq $full)
}

function Connect-CMSite {
    <#
    .SYNOPSIS
        Imports the ConfigurationManager module, ensures the site PSDrive,
        and sets location onto it.

    .DESCRIPTION
        The PSDrive is created with -Scope Global: a drive created inside
        this module's session state is invisible to callers and to sibling
        tool modules resolving the CMSite location (current location is
        runspace-shared; drive visibility is session-state-scoped). An
        existing drive that fails Set-Location (provider restart) is torn
        down and rebuilt from the provider. A drive that names the provider
        in the other name form (short or full) stays only when DNS resolves
        the short name to the full name and the connection of the drive is to
        that computer; otherwise the drive is created again with the requested
        provider. With the site verification, a connection to another site than
        the one asked for is refused. The connect log line names the server of
        the drive. Saves the original location for Disconnect-CMSite.
        Returns $true on success, $false on failure.

        An error that the module writes while it loads does not fail the
        call when the ConfigMgr cmdlets are there after the import.

    .PARAMETER SMSProvider
        SMS Provider computer. Optional: falls back to the SUITE_CM_PROVIDER
        environment variable, then to an existing drive's root.
    #>
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [Alias('ProviderMachineName')][string]$SMSProvider = '',
        [string]$CMModulePath = '',
        [switch]$SkipSiteVerification
    )

    # A drive name is used as it is: a wildcard here would reach other drives of the session.
    if ($SiteCode -notmatch '\A[A-Za-z0-9]{3}\z') {
        Write-Log "'$SiteCode' is not a site code. A site code has three letters or digits." -Level ERROR
        return $false
    }

    # Capture only on a fresh connect: a reconnect/site-switch without an
    # intervening Disconnect-CMSite would otherwise overwrite the saved
    # location with the previous site's drive and lose the real origin.
    if (-not $script:ConnectedSiteCode) {
        $script:OriginalLocation = Get-Location
    }

    if (-not (Get-Module ConfigurationManager -ErrorAction SilentlyContinue)) {
        $resolved = if (-not [string]::IsNullOrWhiteSpace($CMModulePath)) { $CMModulePath } else { Resolve-ConfigurationManagerModulePath }

        if (-not $resolved -or -not (Test-Path -LiteralPath $resolved)) {
            Write-Log "ConfigurationManager module not found. Make sure that the Configuration Manager console is installed." -Level ERROR
            return $false
        }

        $importErrors = @()
        try {
            # The module makes a site drive for each entry of the console's recent list while it loads. Two entries of
            # one site (full and short server name) give "A drive with the name '<code>' already exists", and that
            # error must not stop the import. The cmdlets decide.
            # -Global: this import runs in SuiteCommon's session state; without
            # it the CM cmdlets are visible only inside SuiteCommon, and every
            # consumer tool module's own Get-CM* calls fail with "term not
            # recognized" - the same visibility rule that forces -Scope Global
            # on the PSDrive below.
            Import-Module $resolved -Force -DisableNameChecking -Global -ErrorAction SilentlyContinue -ErrorVariable importErrors
        }
        catch {
            Write-Log "Failed to import ConfigurationManager module: $_" -Level ERROR
            return $false
        }
        if (-not (Get-Command -Name Get-CMSite -ErrorAction SilentlyContinue)) {
            Write-Log ("Failed to import ConfigurationManager module from {0}: {1}" -f $resolved, (@($importErrors) -join '; ')) -Level ERROR
            return $false
        }
        Write-Log "Imported ConfigurationManager module from $resolved"
        if (@($importErrors).Count -gt 0) {
            # A second saved connection of the site code leaves the drive of the first one: name its server.
            $note = ''
            $loaded = Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue
            if ($loaded -and [string]$loaded.Root) { $note = " The drive ${SiteCode}: points at '$($loaded.Root)'." }
            Write-Log ("The ConfigurationManager module reported while it loaded: {0}{1}" -f (@($importErrors) -join '; '), $note) -Level WARN
        }
    }

    $provider = $SMSProvider
    if ([string]::IsNullOrWhiteSpace($provider) -and -not [string]::IsNullOrWhiteSpace($env:SUITE_CM_PROVIDER)) {
        $provider = $env:SUITE_CM_PROVIDER.Trim()
    }

    # The CM module auto-creates the site PSDrive on import when the install
    # baked in DefaultSiteServerName. Only fall back to New-PSDrive when the
    # drive truly is not registered yet -- creating it while the CM module
    # is still half-initialized races the module's own provider setup and
    # surfaces as the Get-CM* autoload failure.
    $siteDrive = Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue

    if ($siteDrive -and -not [string]::IsNullOrWhiteSpace($provider) -and -not (Test-SuiteCMDriveProvider -Drive $siteDrive -Provider $provider)) {
        # Same site code bound to a different SMS Provider (the provider was
        # changed in a tool's options): rebind to the requested one. Stepping
        # off the drive first is mandatory - the drive you are located in
        # cannot be removed.
        Write-Log "PSDrive ${SiteCode}: points at '$($siteDrive.Root)', not '$provider' -- recreating." -Level WARN
        try { Set-Location -LiteralPath "$env:SystemDrive\" -ErrorAction SilentlyContinue } catch { $null = $_ }
        Remove-PSDrive -Name $SiteCode -PSProvider CMSite -Force -ErrorAction SilentlyContinue
        $siteDrive = $null
    }

    if ($siteDrive) {
        try {
            Set-Location "${SiteCode}:" -ErrorAction Stop
        }
        catch {
            # Entering an existing drive fails when its provider connection
            # is gone (e.g. provider restart). Tear it down and rebuild.
            Write-Log ("Set-Location {0}: failed on existing drive ({1}); recreating it." -f $SiteCode, $_.Exception.Message) -Level WARN
            if ([string]::IsNullOrWhiteSpace($provider)) { $provider = [string]$siteDrive.Root }
            try { Set-Location -LiteralPath "$env:SystemDrive\" -ErrorAction SilentlyContinue } catch { $null = $_ }
            Remove-PSDrive -Name $SiteCode -PSProvider CMSite -Force -ErrorAction SilentlyContinue
            $siteDrive = $null
        }
    }

    if (-not $siteDrive) {
        if ([string]::IsNullOrWhiteSpace($provider)) {
            Write-Log "No CMSite drive '$SiteCode' exists and no SMS Provider computer was given (parameter or SUITE_CM_PROVIDER)." -Level ERROR
            return $false
        }

        try {
            New-PSDrive -Name $SiteCode -PSProvider CMSite -Root $provider -Scope Global -ErrorAction Stop | Out-Null
            Write-Log "Created PSDrive for site $SiteCode -> $provider"
        }
        catch {
            Write-Log "Failed to create PSDrive for site $SiteCode : $_" -Level ERROR
            return $false
        }

        try {
            Set-Location "${SiteCode}:" -ErrorAction Stop
        }
        catch {
            Write-Log "Failed to enter site drive $SiteCode : $_" -Level ERROR
            return $false
        }
    }

    # With no provider configured, the drive decides the server. The connect line names it.
    $drive = Get-PSDrive -Name $SiteCode -PSProvider CMSite -ErrorAction SilentlyContinue
    $server = if ($drive -and [string]$drive.Root) { [string]$drive.Root } else { $provider }

    if (-not $SkipSiteVerification) {
        try {
            $site = Get-CMSite -SiteCode $SiteCode -ErrorAction Stop
        }
        catch {
            Write-Log "Failed to connect to site $SiteCode : $_" -Level ERROR
            return $false
        }
        # The name of a drive does not choose the site: the connection is to the site of the SMS Provider, and a server
        # of a central administration site also returns the record of a child site.
        $connected = ''
        try {
            $identity = @(Invoke-CMWmiQuery -Query 'SELECT * FROM SMS_Identification' -WhatIf:$false -Confirm:$false -ErrorAction Stop)
            if ($identity.Count -gt 0) { $connected = [string]$identity[0].ThisSiteCode }
        }
        catch { Write-Log "The site of the connection to $server was not read: $_" -Level WARN }
        if ($connected -and $connected -ne $SiteCode) {
            Write-Log "The site code asked for is $SiteCode, but the connection to $server is to site $connected." -Level ERROR
            return $false
        }
        Write-Log "Connected to site $SiteCode ($($site.SiteName)) on $server"
    }
    else {
        Write-Log "Connected to ConfigMgr site: $SiteCode on $server"
    }

    if ([string]::IsNullOrWhiteSpace($provider) -and $drive) { $provider = [string]$drive.Root }

    # Verbose-only sanity check: a drive named for the wrong site code
    # connects fine but every subsequent CM cmdlet dies with "Key cannot
    # be null. Parameter name: key". Surface the mismatch here so the log
    # explains the failure instead of the cmdlet's opaque message.
    if ($script:__SuiteVerbose -and -not [string]::IsNullOrWhiteSpace($provider)) {
        try {
            $check = Test-CMSiteCodeMatchesProvider -SiteCode $SiteCode -ProviderMachineName $provider
            if ($check -and -not $check.Match) {
                Write-Log ("Site code mismatch: drive is named '{0}' but provider {1} serves site code(s) {2}. CM cmdlets typically fail with 'Key cannot be null. Parameter name: key' in this state - correct the configured site code." -f $SiteCode, $provider, ($check.SiteCodes -join ', ')) -Level WARN
            }
            elseif ($check) {
                Write-Log ("Provider confirms site code  : {0} on {1}" -f $SiteCode, $provider) -Level DEBUG
            }
        } catch { $null = $_ }
    }

    $script:ConnectedSiteCode    = $SiteCode
    $script:ConnectedSMSProvider = $provider
    $script:ConnectedAt          = Get-Date
    return $true
}

function Disconnect-CMSite {
    <#
    .SYNOPSIS
        Restores the original location saved by Connect-CMSite and clears
        the recorded connection.
    #>
    if ($script:OriginalLocation) {
        try { Set-Location $script:OriginalLocation -ErrorAction SilentlyContinue } catch { $null = $_ }
    }
    $script:ConnectedSiteCode    = $null
    $script:ConnectedSMSProvider = $null
    $script:ConnectedAt          = $null
    Write-Log "Disconnected from ConfigMgr site"
}

function Test-CMConnection {
    <#
    .SYNOPSIS
        Returns $true if currently connected to a ConfigMgr site.
    #>
    if (-not $script:ConnectedSiteCode) { return $false }

    try {
        $drive = Get-PSDrive -Name $script:ConnectedSiteCode -PSProvider CMSite -ErrorAction Stop
        return ($null -ne $drive)
    }
    catch {
        return $false
    }
}

function Get-CMConnectionInfo {
    <#
    .SYNOPSIS
        Returns the recorded connection (SiteCode, SMSProvider, ConnectedAt)
        or $null when not connected.

    .DESCRIPTION
        Consumers that need the connected site code or provider for their
        own CIM/WMI queries read it here instead of reaching into module
        state that a module split would hide from them.
    #>
    if (-not $script:ConnectedSiteCode) { return $null }

    return [pscustomobject]@{
        SiteCode    = $script:ConnectedSiteCode
        SMSProvider = $script:ConnectedSMSProvider
        ConnectedAt = $script:ConnectedAt
    }
}

function Test-CMSiteCodeMatchesProvider {
    <#
    .SYNOPSIS
        Asks the SMS Provider which site code(s) it serves.

    .DESCRIPTION
        Queries root\sms:SMS_ProviderLocation on the SMS Provider computer. A
        CMSite PSDrive whose NAME does not match a real site code on its
        Root server connects fine, but every subsequent CM cmdlet fails
        with "Key cannot be null. Parameter name: key". Returns $null when
        the query itself fails (offline provider, no WMI rights).
    #>
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [Parameter(Mandatory)][string]$ProviderMachineName
    )

    try {
        $locations = @(Get-CimInstance -ComputerName $ProviderMachineName -Namespace 'root\sms' -ClassName 'SMS_ProviderLocation' -ErrorAction Stop)
        $codes = @($locations | ForEach-Object { [string]$_.SiteCode } | Where-Object { $_ } | Select-Object -Unique)
        if ($codes.Count -eq 0) { return $null }

        return [pscustomobject]@{
            Match     = ($codes -contains $SiteCode)
            SiteCodes = $codes
        }
    }
    catch {
        Write-Log ("Provider site-code query failed for {0}: {1}" -f $ProviderMachineName, $_.Exception.Message) -Level DEBUG
        return $null
    }
}

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------

function Read-SuiteTextFile {
    # The text of a small file. Throws when the file is over the size limit, so that a caller with a catch treats a
    # huge file like an unreadable one and never loads it into memory.
    param([Parameter(Mandatory)][string]$Path, [long]$MaxBytes = 5242880)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    $info = New-Object System.IO.FileInfo($full)
    if ($info.Length -gt $MaxBytes) { throw ('The file {0} is over the size limit of {1} bytes.' -f $info.Name, $MaxBytes) }
    return [System.IO.File]::ReadAllText($full, [System.Text.Encoding]::UTF8)
}

function Read-SuiteSettings {
    <#
    .SYNOPSIS
        Reads a flat JSON settings file over a defaults hashtable.

    .DESCRIPTION
        Returns a hashtable seeded from Defaults; any top-level key present
        in both the file and Defaults overwrites the default. Keys in the
        file that Defaults does not declare are ignored, so stale settings
        cannot smuggle unexpected state into a tool. A missing or
        unreadable file returns the defaults unchanged.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Reads the full settings hashtable by design.')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][hashtable]$Defaults
    )

    # Never use .Keys / .Values / .Count on a settings hashtable: a setting
    # with that name makes the dot access return the setting's value, not the
    # collection. GetEnumerator() and the indexer are not shadowed.
    $settings = @{}
    foreach ($entry in $Defaults.GetEnumerator()) { $settings[$entry.Key] = $entry.Value }

    if (Test-Path -LiteralPath $Path) {
        try {
            # -Encoding UTF8: on 5.1 the default decoder mangles non-ASCII in
            # BOM-less UTF-8 files (hand-edited settings) without any error.
            $loaded = Read-SuiteTextFile -Path $Path | ConvertFrom-Json -ErrorAction Stop
            # PSObject.Properties reads only real JSON properties. A dot access
            # such as $loaded.Count returns 1 on PowerShell 7 when the file has
            # no such property.
            foreach ($k in @($Defaults.GetEnumerator() | ForEach-Object { $_.Key })) {
                $prop = $loaded.PSObject.Properties[$k]
                if ($prop -and $null -ne $prop.Value) { $settings[$k] = $prop.Value }
            }
        } catch { $null = $_ }
    }

    return $settings
}

function Save-SuiteSettings {
    <#
    .SYNOPSIS
        Writes a settings hashtable to a JSON file. Returns $true on
        success, $false on failure (failure is logged, never thrown -
        losing a preference write must not take the tool down).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Writes the full settings hashtable by design.')]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][hashtable]$Settings,
        [int]$Depth = 5
    )

    $tempPath = $null
    $lock = $null
    try {
        $parentDir = Split-Path -Path $Path -Parent
        if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
            New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null
        }
        # Write the new text to a temp file in the same folder, then swap it in.
        # A crash or a full disk during the write leaves the old file whole,
        # where a direct Set-Content onto the target leaves a truncated one.
        # The temp file shares the volume, so the swap is one file system call.
        $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        # Two processes of the suite can save the same file. The lock makes the second wait for the swap of the first. A
        # lock that stays held (a hung process) does not stop the save: the swap itself stays whole.
        $lock = Enter-SuiteFileLock -Path $fullPath -TimeoutMs 5000
        $json = $Settings | ConvertTo-Json -Depth $Depth
        $tempPath = '{0}.{1}.tmp' -f $fullPath, [guid]::NewGuid().ToString('N')
        # -ErrorAction Stop: Set-Content fails non-terminating by default,
        # which would skip the catch and report success on a failed write.
        Set-Content -LiteralPath $tempPath -Value $json -Encoding UTF8 -ErrorAction Stop
        if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
            # [NullString]::Value: a PowerShell $null becomes an empty string here, and File.Replace rejects it as a path.
            [System.IO.File]::Replace($tempPath, $fullPath, [NullString]::Value)
        }
        else {
            [System.IO.File]::Move($tempPath, $fullPath)
        }
        $tempPath = $null
        return $true
    }
    catch {
        Write-Log ("Failed to save settings to {0}: {1}" -f $Path, $_.Exception.Message) -Level WARN -Quiet
        return $false
    }
    finally {
        if ($tempPath -and (Test-Path -LiteralPath $tempPath)) { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
        Exit-SuiteFileLock -Lock $lock
    }
}

# ---------------------------------------------------------------------------
# Module identity
# ---------------------------------------------------------------------------

#region Site data contract (Q-112b)
# Paths and names of the per-site data layout. See docs\reference\site-data-contract.md.
# Nothing here creates, reads or writes a folder except Get-SuiteActiveSite (read only).
# No app calls these functions yet.

$script:SuiteReservedSiteCodes = @('AUX', 'CON', 'ENV', 'NUL', 'PRN', 'SMS')

function Test-SuiteSiteCode {
    <#
    .SYNOPSIS
        True when the value is a valid ConfigMgr site code for a folder name.
    .DESCRIPTION
        Three characters A-Z or 0-9, either case, no spaces. The names that Windows and
        ConfigMgr reserve (AUX, CON, ENV, NUL, PRN, SMS) are refused.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()][AllowEmptyString()][string]$SiteCode)
    if ([string]::IsNullOrEmpty($SiteCode)) { return $false }
    if ($SiteCode -notmatch '^[A-Za-z0-9]{3}$') { return $false }
    return ($script:SuiteReservedSiteCodes -notcontains $SiteCode.ToUpperInvariant())
}

function ConvertFrom-SuiteSiteFolderName {
    <#
    .SYNOPSIS
        Splits a site folder name (AB1 or AB1~2) into its site code and ordinal. Returns $null when invalid.
    #>
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyString()][string]$Name)
    if ([string]::IsNullOrEmpty($Name)) { return $null }
    $m = [regex]::Match($Name, '^([A-Za-z0-9]{3})(?:~([2-9]|[1-9][0-9]+))?$')
    if (-not $m.Success) { return $null }
    if (-not (Test-SuiteSiteCode -SiteCode $m.Groups[1].Value)) { return $null }
    $code = $m.Groups[1].Value.ToUpperInvariant()
    $ordinal = 1
    if ($m.Groups[2].Success) { $ordinal = [int]$m.Groups[2].Value }
    $folder = $code
    if ($ordinal -gt 1) { $folder = '{0}~{1}' -f $code, $ordinal }
    return [pscustomobject]@{ SiteCode = $code; Ordinal = $ordinal; FolderName = $folder }
}

function Test-SuiteSiteName {
    <#
    .SYNOPSIS
        True when the value is a valid site folder name: a site code, or a site code with ~N (N 2 or more) for a reused code.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()][AllowEmptyString()][string]$Name)
    return ($null -ne (ConvertFrom-SuiteSiteFolderName -Name $Name))
}

function Test-SuiteSitePathSegment {
    # A tool or area segment: lower case letters, digits and hyphens, not starting with a hyphen.
    param([AllowNull()][AllowEmptyString()][string]$Value)
    return (-not [string]::IsNullOrEmpty($Value)) -and ($Value -cmatch '^[a-z0-9][a-z0-9-]*$')
}

function Get-SuiteFreeSiteFolderName {
    <#
    .SYNOPSIS
        Returns the first free folder name for a site code: AB1, then AB1~2, AB1~3 and so on.
    .DESCRIPTION
        Used when a code is reused by a different environment. Names compare without regard to case.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [string[]]$ExistingNames = @()
    )
    if (-not (Test-SuiteSiteCode -SiteCode $SiteCode)) { throw "Invalid site code: '$SiteCode'." }
    $code = $SiteCode.ToUpperInvariant()
    $taken = @{}
    foreach ($n in @($ExistingNames)) { if ($n) { $taken[$n.ToUpperInvariant()] = $true } }
    if (-not $taken.ContainsKey($code)) { return $code }
    $i = 2
    while ($taken.ContainsKey(('{0}~{1}' -f $code, $i))) { $i++ }
    return ('{0}~{1}' -f $code, $i)
}

function Get-SuiteDataRoot {
    <#
    .SYNOPSIS
        Returns the per-user data root of the site layout. Creates nothing.
    .DESCRIPTION
        APP_PACKAGER_DATA_ROOT, when set, is a container: the root is <value>\Users\<SID>
        (an already scoped value is kept). Without it the root is %LOCALAPPDATA%\AppPackagerData.
        A root under Program Files is refused.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([string]$DataRootOverride)
    $override = $DataRootOverride
    if ([string]::IsNullOrWhiteSpace($override)) { $override = [Environment]::GetEnvironmentVariable('APP_PACKAGER_DATA_ROOT') }
    if (-not [string]::IsNullOrWhiteSpace($override)) {
        $full = [IO.Path]::GetFullPath($override.Trim()).TrimEnd('\', '/')
        $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $parent = Split-Path -Path $full -Parent
        $alreadyScoped = ((Split-Path -Path $full -Leaf) -eq $sid) -and $parent -and ((Split-Path -Path $parent -Leaf) -eq 'Users')
        if ($alreadyScoped) { $root = $full } else { $root = Join-Path (Join-Path $full 'Users') $sid }
    }
    else {
        $local = [Environment]::GetFolderPath('LocalApplicationData')
        if ([string]::IsNullOrWhiteSpace($local)) { throw 'The LocalApplicationData folder could not be resolved.' }
        $root = Join-Path $local 'AppPackagerData'
    }
    foreach ($pf in @([Environment]::GetFolderPath('ProgramFiles'), [Environment]::GetFolderPath('ProgramFilesX86'))) {
        if ([string]::IsNullOrWhiteSpace($pf)) { continue }
        $p = $pf.TrimEnd('\', '/')
        if ($root.Equals($p, [StringComparison]::OrdinalIgnoreCase) -or $root.StartsWith($p + '\', [StringComparison]::OrdinalIgnoreCase)) {
            throw 'User data cannot be stored under Program Files.'
        }
    }
    return $root
}

function Get-SuiteSiteFolder {
    <#
    .SYNOPSIS
        Returns the path of a site folder, <DataRoot>\sites\<FOLDER>, with an optional tool or area below it. Creates nothing.
    .DESCRIPTION
        -SiteCode takes a folder name (AB1 or AB1~2). -Tool gives tools\<tool>. -Area gives a relative path
        of lower case segments (for example deployments or pivots\sessions). -Tool and -Area are exclusive.
        An invalid value throws.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [string]$Tool,
        [string]$Area,
        [string]$DataRoot
    )
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SiteCode
    if (-not $parsed) { throw "Invalid site folder name: '$SiteCode'." }
    if ($Tool -and $Area) { throw 'Use -Tool or -Area, not both.' }
    if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
    $path = Join-Path (Join-Path $DataRoot 'sites') $parsed.FolderName
    if ($Tool) {
        if (-not (Test-SuiteSitePathSegment -Value $Tool)) { throw "Invalid tool name: '$Tool'." }
        $path = Join-Path (Join-Path $path 'tools') $Tool
    }
    elseif ($Area) {
        foreach ($seg in $Area.Split('\')) {
            if (-not (Test-SuiteSitePathSegment -Value $seg)) { throw "Invalid area: '$Area'." }
        }
        $path = Join-Path $path $Area
    }
    return $path
}

function Get-SuiteActiveSite {
    <#
    .SYNOPSIS
        Returns the active site as @{ SiteCode; Source } or $null. Reads only.
    .DESCRIPTION
        Order: SUITE_CM_SITECODE, APP_PACKAGER_SITE, then active-site.json in the data root.
        A value that is not a valid site folder name is skipped. Nothing is written. -IgnoreEnvironment reads the file only:
        a tool uses it to see that the launcher changed the site after the tool started.
    #>
    [CmdletBinding()]
    param([string]$DataRoot, [switch]$IgnoreEnvironment)
    if (-not $IgnoreEnvironment) {
        foreach ($name in 'SUITE_CM_SITECODE', 'APP_PACKAGER_SITE') {
            $v = [Environment]::GetEnvironmentVariable($name)
            $parsed = ConvertFrom-SuiteSiteFolderName -Name $v
            if ($parsed) { return [pscustomobject]@{ SiteCode = $parsed.FolderName; Source = $name } }
        }
    }
    try {
        if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
        $file = Join-Path $DataRoot 'active-site.json'
        if (-not (Test-Path -LiteralPath $file -PathType Leaf)) { return $null }
        $json = Read-SuiteTextFile -Path $file -MaxBytes 1048576 | ConvertFrom-Json -ErrorAction Stop
        if ($json.schemaVersion -ne 1) { return $null }
        $parsed = ConvertFrom-SuiteSiteFolderName -Name ([string]$json.siteCode)
        if ($parsed) { return [pscustomobject]@{ SiteCode = $parsed.FolderName; Source = 'active-site.json' } }
    }
    catch { Write-Verbose "active-site.json not usable: $($_.Exception.Message)" }
    return $null
}
#endregion

#region Site context for the launcher and the tools (Q-112f)
# The launcher writes active-site.json. Each tool resolves its site at start (Resolve-SuiteToolSite), keeps its
# site-scoped prefs and data under sites\<SITE>\tools\<tool>, and keeps its global prefs beside the script.

function Write-SuiteSiteJsonFile {
    # Writes an object as JSON through a temp file and a swap. Returns $true or $false. Never throws.
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$Object)
    $temp = $null
    try {
        $dir = Split-Path -Path $Path -Parent
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop) }
        $bytes = ConvertTo-SuiteMigrationJsonBytes -Object $Object
        $temp = '{0}.{1}.tmp' -f $Path, [guid]::NewGuid().ToString('N')
        [IO.File]::WriteAllBytes($temp, $bytes)
        if (Test-Path -LiteralPath $Path -PathType Leaf) { [IO.File]::Replace($temp, $Path, [NullString]::Value) }
        else { [IO.File]::Move($temp, $Path) }
        $temp = $null
        return $true
    }
    catch { Write-Verbose ('The file {0} was not written: {1}' -f $Path, $_.Exception.Message); return $false }
    finally { if ($temp -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
}

function Enter-SuiteFileLock {
    # A named mutex for one file, so that two processes do not read, change and replace it at the same time. Returns the
    # held mutex, or $null when it is not free in time. Exit-SuiteFileLock releases it, on the same thread.
    param([Parameter(Mandatory)][string]$Path, [int]$TimeoutMs = 10000)
    $mutex = $null
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $hash = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([IO.Path]::GetFullPath($Path).ToLowerInvariant()))) }
        finally { $sha.Dispose() }
        $mutex = New-Object System.Threading.Mutex($false, ('Global\AppPackagerSuiteFile-' + $hash.Replace('-', '').Substring(0, 24)))
        try { if ($mutex.WaitOne($TimeoutMs)) { return $mutex } }
        catch [System.Threading.AbandonedMutexException] { return $mutex }
    }
    catch { Write-Verbose ('No lock for {0}: {1}' -f $Path, $_.Exception.Message) }
    if ($mutex) { $mutex.Dispose() }
    return $null
}

function Exit-SuiteFileLock {
    param($Lock)
    if ($Lock) { try { $Lock.ReleaseMutex() } finally { $Lock.Dispose() } }
}

function Get-SuiteSiteList {
    <#
    .SYNOPSIS
        Lists the site folders in the data root. Reads only.
    .DESCRIPTION
        One object per valid folder name under sites\: FolderName, SiteCode, Ordinal, Label, Providers, LastUsedUtc. A
        folder with no readable site.json still shows, with empty fields. The list is sorted by folder name.
    #>
    [CmdletBinding()]
    param([string]$DataRoot)
    if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
    $sites = Join-Path $DataRoot 'sites'
    if (-not (Test-Path -LiteralPath $sites -PathType Container)) { return @() }
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($d in @(Get-ChildItem -LiteralPath $sites -Directory -Force -ErrorAction SilentlyContinue)) {
        $parsed = ConvertFrom-SuiteSiteFolderName -Name $d.Name
        if (-not $parsed -or $parsed.FolderName -cne $d.Name) { continue }
        $j = Read-SuiteMigrationJson -Path (Join-Path $d.FullName 'site.json')
        $providers = @()
        $label = ''
        $used = ''
        if ($j -and $j.schemaVersion -eq 1) {
            if ($j.providers) { $providers = @($j.providers | ForEach-Object { [string]$_ } | Where-Object { $_ }) }
            if ($j.label) { $label = [string]$j.label }
            if ($j.lastUsedUtc) { $used = [string]$j.lastUsedUtc }
        }
        $rows.Add([pscustomobject]@{ FolderName = $parsed.FolderName; SiteCode = $parsed.SiteCode; Ordinal = $parsed.Ordinal; Label = $label; Providers = $providers; LastUsedUtc = $used })
    }
    return @($rows.ToArray() | Sort-Object FolderName)
}

function Set-SuiteSiteIdentity {
    <#
    .SYNOPSIS
        Creates sites\<SITE>\site.json, or updates it: the provider moves to the front of the list and lastUsedUtc is set.
    .DESCRIPTION
        -SiteCode takes a folder name (AB1 or AB1~2). Returns the folder name, or $null when the name is invalid or the file
        could not be written or another process holds the file. An existing site.json with another schemaVersion is left
        as it is.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes one small JSON file in the per-user data root.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [string]$Provider,
        [string]$Label,
        [string]$DataRoot,
        [datetime]$NowUtc
    )
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SiteCode
    if (-not $parsed) { return $null }
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $now = $NowUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
    $folder = Get-SuiteSiteFolder -SiteCode $parsed.FolderName -DataRoot $DataRoot
    $path = Join-Path $folder 'site.json'
    # Read, merge and replace are one step for every process that writes this file.
    $lock = Enter-SuiteFileLock -Path $path
    if (-not $lock) { return $null }
    try {
        $existing = Read-SuiteMigrationJson -Path $path
        if (-not $existing -and (Test-Path -LiteralPath $path)) { return $null }
        $providers = New-Object System.Collections.Generic.List[string]
        $created = $now
        $migratedFrom = ''
        $labelText = ''
        if ($existing) {
            if ($existing.schemaVersion -ne 1) { return $parsed.FolderName }
            if ($existing.createdUtc) { $created = [string]$existing.createdUtc }
            if ($existing.migratedFrom) { $migratedFrom = [string]$existing.migratedFrom }
            if ($existing.label) { $labelText = [string]$existing.label }
            foreach ($p in @($existing.providers)) { if ($p) { $providers.Add([string]$p) } }
        }
        if ($Label) { $labelText = $Label.Trim() }
        $p = ([string]$Provider).Trim()
        if ($p) {
            for ($i = $providers.Count - 1; $i -ge 0; $i--) { if ($providers[$i].Equals($p, [StringComparison]::OrdinalIgnoreCase)) { $providers.RemoveAt($i) } }
            $providers.Insert(0, $p)
        }
        $node = [ordered]@{ schemaVersion = 1; siteCode = $parsed.SiteCode }
        if ($labelText) { $node['label'] = $labelText }
        $node['providers'] = @($providers.ToArray())
        $node['createdUtc'] = $created
        $node['lastUsedUtc'] = $now
        if ($migratedFrom) { $node['migratedFrom'] = $migratedFrom }
        if (-not (Write-SuiteSiteJsonFile -Path $path -Object $node)) { return $null }
        return $parsed.FolderName
    }
    finally { Exit-SuiteFileLock -Lock $lock }
}

function Set-SuiteActiveSite {
    <#
    .SYNOPSIS
        Writes active-site.json in the data root. Returns $true when the file was written.
    .DESCRIPTION
        -SiteCode takes a folder name (AB1 or AB1~2). The launcher calls this when the user changes the site. Open tools
        keep the site they started with and show a note.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes one small JSON file in the per-user data root.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SiteCode, [string]$DataRoot, [datetime]$NowUtc)
    $parsed = ConvertFrom-SuiteSiteFolderName -Name $SiteCode
    if (-not $parsed) { return $false }
    if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $now = $NowUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)
    $node = [ordered]@{ schemaVersion = 1; siteCode = $parsed.FolderName; changedUtc = $now }
    return (Write-SuiteSiteJsonFile -Path (Join-Path $DataRoot 'active-site.json') -Object $node)
}

function Resolve-SuiteToolSite {
    <#
    .SYNOPSIS
        Resolves the site of a suite tool at start and migrates that tool's old data into the site folder once.
    .DESCRIPTION
        Site: SUITE_CM_SITECODE, then APP_PACKAGER_SITE, then active-site.json (Get-SuiteActiveSite), then the SiteCode
        in the tool's own old prefs file. With no site the result has Active = $false and the tool keeps its old paths.
        With a site, the first start of the tool for that site copies the tool's old site data into
        sites\<SITE>\tools\<tool> (Invoke-SuiteSiteMigration -Tool: copy, verify the SHA-256, keep the old files) and writes
        tools\<tool>\migrated.json. A later start skips the copy. With an open conflict or a linked path there is no
        tools\<tool>\migrated.json, and a later start tries again: it copies only what no earlier start copied. A site
        that reuses a code (AB1~2) gets no copy.
        Returns Active, Tool, SiteFolder, SiteCode, Provider, Source, SiteRoot, ToolFolder, DataRoot, Migration, Reason.
    .PARAMETER Tool
        The tool folder name, for example site-hygiene.
    .PARAMETER ToolRoot
        The tool folder (the script folder). Its parent is the suite root that holds the other tools.
    .PARAMETER LegacyPrefsPath
        The tool's prefs file beside the script. Its SiteCode is the last source when nothing else names a site.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Tool,
        [Parameter(Mandatory)][string]$ToolRoot,
        [string]$LegacyPrefsPath,
        [string]$DataRoot,
        [string]$LocalRoot,
        [string]$SuiteRoot,
        [switch]$NoMigration,
        [switch]$IgnoreEnvironment
    )
    $none = [pscustomobject]@{ Active = $false; Tool = $Tool; SiteFolder = ''; SiteCode = ''; Provider = ''; Source = ''; SiteRoot = ''; ToolFolder = ''; DataRoot = ''; Migration = ''; Reason = '' }
    try {
        if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
        if (-not $SuiteRoot) { $SuiteRoot = Split-Path -Path $ToolRoot.TrimEnd('\', '/') -Parent }
        $source = ''
        $folderName = ''
        $active = Get-SuiteActiveSite -DataRoot $DataRoot -IgnoreEnvironment:$IgnoreEnvironment
        if ($active) { $folderName = $active.SiteCode; $source = $active.Source }
        elseif ($LegacyPrefsPath) {
            $p = Read-SuiteMigrationJson -Path $LegacyPrefsPath
            if ($p -and $p.SiteCode -and (Test-SuiteSiteCode -SiteCode ([string]$p.SiteCode))) { $folderName = ([string]$p.SiteCode).ToUpperInvariant(); $source = 'prefs' }
        }
        if (-not $folderName) { $none.Reason = 'No site is chosen. Choose a site in the AppPackager Suite launcher.'; return $none }
        $parsed = ConvertFrom-SuiteSiteFolderName -Name $folderName
        $siteRoot = Get-SuiteSiteFolder -SiteCode $parsed.FolderName -DataRoot $DataRoot
        $toolFolder = Get-SuiteSiteFolder -SiteCode $parsed.FolderName -Tool $Tool -DataRoot $DataRoot
        $migration = ''
        $marker = Join-Path $toolFolder 'migrated.json'
        if ($NoMigration) { $migration = 'skipped' }
        elseif (Test-Path -LiteralPath $marker -PathType Leaf) { $migration = 'done earlier' }
        elseif ($parsed.Ordinal -gt 1) { $migration = 'not needed (reused site code)' }
        else {
            $args2 = @{ SuiteRoot = $SuiteRoot; DataRoot = $DataRoot; SiteCode = $parsed.SiteCode; Tool = $Tool }
            if ($LocalRoot) { $args2['LocalRoot'] = $LocalRoot }
            # Several tools can start together. One copy runs at a time per data root.
            $mutexName = 'Global\AppPackagerSuiteSiteMigration-' + [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($DataRoot.ToLowerInvariant()))).Replace('-', '').Substring(0, 24)
            $mutex = New-Object System.Threading.Mutex($false, $mutexName)
            $held = $false
            try {
                try { $held = $mutex.WaitOne([TimeSpan]::FromSeconds(60)) } catch [System.Threading.AbandonedMutexException] { $held = $true }
                if (-not $held) { $none.Reason = 'Another start is copying the old data. This tool uses its old data location for this session.'; return $none }
                if (Test-Path -LiteralPath $marker -PathType Leaf) { $report = [pscustomobject]@{ Outcome = 'done earlier'; Items = @() } }
                else {
                    try { $report = Invoke-SuiteSiteMigration @args2 }
                    catch { $report = [pscustomobject]@{ Outcome = 'Failed'; Items = @(); Error = $_.Exception.Message } }
                }
            }
            finally { if ($held) { $mutex.ReleaseMutex() }; $mutex.Dispose() }
            $migration = [string]$report.Outcome
            if ($report.Outcome -eq 'Failed') {
                $none.Migration = 'Failed'
                $none.Reason = 'The copy of the old data into the site folder failed. This tool uses its old data location for this session. ' + [string]$report.Error
                return $none
            }
            # A conflict or a linked path can be solved by the user, so a later start tries again. Data of another site
            # stays blocked for this folder, and a second copy would bring back files that the user removed.
            $open = @($report.Items | Where-Object { $_.Status -eq 'Conflict' -or ($_.Status -eq 'Blocked' -and $_.Detail -like '*junction or symbolic link') }).Count
            if ($report.Outcome -ne 'done earlier' -and $report.Outcome -ne 'NothingMigrated' -and $open -eq 0) {
                $copied = @($report.Items | Where-Object { $_.Status -eq 'Copied' }).Count
                $node = [ordered]@{ schemaVersion = 1; tool = $Tool; siteCode = $parsed.FolderName; outcome = $report.Outcome; copiedItems = $copied; doneUtc = [datetime]::UtcNow.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture) }
                [void](Write-SuiteSiteJsonFile -Path $marker -Object $node)
            }
        }
        $provider = ''
        $sj = Read-SuiteMigrationJson -Path (Join-Path $siteRoot 'site.json')
        if ($sj -and $sj.schemaVersion -eq 1 -and $sj.providers) { $provider = [string](@($sj.providers)[0]) }
        if (-not $provider) {
            $tp = Read-SuiteMigrationJson -Path (Join-Path $toolFolder 'prefs.json')
            if ($tp -and $tp.SMSProvider) { $provider = [string]$tp.SMSProvider }
        }
        return [pscustomobject]@{ Active = $true; Tool = $Tool; SiteFolder = $parsed.FolderName; SiteCode = $parsed.SiteCode; Provider = $provider; Source = $source; SiteRoot = $siteRoot; ToolFolder = $toolFolder; DataRoot = $DataRoot; Migration = $migration; Reason = '' }
    }
    catch {
        $none.Reason = 'The site could not be resolved: ' + $_.Exception.Message
        return $none
    }
}

function Resolve-SuiteToolPath {
    <#
    .SYNOPSIS
        Returns the path of a tool store: below the site's tool folder when a site is active, else the old path.
    .PARAMETER Name
        A path relative to sites\<SITE>\tools\<tool>, for example reports or rings\runs or lastscan.json.
    .PARAMETER Create
        Create the folder (or, with -File, the parent folder) of the site path.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]$Site,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$LegacyPath,
        [switch]$File,
        [switch]$Create
    )
    if (-not $Site -or -not $Site.Active) { return $LegacyPath }
    foreach ($seg in $Name.Split('\', [StringSplitOptions]::RemoveEmptyEntries)) {
        if ($seg -eq '..' -or $seg -eq '.' -or $seg.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0) { throw "Invalid store name: '$Name'." }
    }
    $path = Join-Path $Site.ToolFolder $Name
    if ($Create) {
        $dir = $path
        if ($File) { $dir = Split-Path -Path $path -Parent }
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    }
    return $path
}

function ConvertTo-SuiteSettingsTable {
    # The top-level properties of a JSON file as a hashtable. An empty table when the file is missing or not valid.
    param([Parameter(Mandatory)][string]$Path)
    $table = @{}
    $j = Read-SuiteMigrationJson -Path $Path
    if ($j -is [pscustomobject]) { foreach ($p in $j.PSObject.Properties) { $table[$p.Name] = $p.Value } }
    return $table
}

function Read-SuiteToolPrefs {
    <#
    .SYNOPSIS
        Reads the prefs of a tool: global keys from the old prefs file, site keys from the site's tool prefs.json.
    .DESCRIPTION
        With no active site this is Read-SuiteSettings on the old file. With a site, each key in -SiteKeys comes from
        sites\<SITE>\tools\<tool>\prefs.json, or from the default when the site file has none, so the values of another site
        never carry over. SiteCode is the site's code. An empty SMSProvider takes the provider in site.json.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Reads the full prefs hashtable by design.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][hashtable]$Defaults,
        [Parameter(Mandatory)]$Site,
        [string[]]$SiteKeys = @('SiteCode', 'SMSProvider')
    )
    $prefs = Read-SuiteSettings -Path $Path -Defaults $Defaults
    if (-not $Site -or -not $Site.Active) { return $prefs }
    $siteDefaults = @{}
    foreach ($k in $SiteKeys) { if ($Defaults.ContainsKey($k)) { $siteDefaults[$k] = $Defaults[$k] } }
    $fromSite = Read-SuiteSettings -Path (Join-Path $Site.ToolFolder 'prefs.json') -Defaults $siteDefaults
    foreach ($k in $siteDefaults.Keys) { $prefs[$k] = $fromSite[$k] }
    if ($SiteKeys -contains 'SiteCode') { $prefs['SiteCode'] = $Site.SiteCode }
    if (($SiteKeys -contains 'SMSProvider') -and [string]::IsNullOrWhiteSpace([string]$prefs['SMSProvider']) -and $Site.Provider) { $prefs['SMSProvider'] = $Site.Provider }
    return $prefs
}

function Save-SuiteToolPrefs {
    <#
    .SYNOPSIS
        Saves the prefs of a tool: site keys to the site's tool prefs.json, the other keys to the old prefs file.
    .DESCRIPTION
        With no active site this is Save-SuiteSettings on the old file. With a site, the site keys go to
        sites\<SITE>\tools\<tool>\prefs.json (other keys already in that file stay), a changed SMSProvider also moves to the
        front of the provider list in site.json, and the old file gets the global keys only. Site keys that the old file
        already holds keep their old value, because the old file stays for one release. SiteCode is never changed here: the
        site is chosen in the launcher. Returns $true when every file was written.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Writes the full prefs hashtable by design.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes two small JSON prefs files.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][hashtable]$Settings,
        [Parameter(Mandatory)]$Site,
        [string[]]$SiteKeys = @('SiteCode', 'SMSProvider')
    )
    if (-not $Site -or -not $Site.Active) { return (Save-SuiteSettings -Path $Path -Settings $Settings) }
    $sitePath = Join-Path $Site.ToolFolder 'prefs.json'
    # The read, the change and the swap of one file run under the lock of that file, so that two tools do not lose each other's keys.
    $lock = Enter-SuiteFileLock -Path $sitePath -TimeoutMs 5000
    try {
        $siteTable = ConvertTo-SuiteSettingsTable -Path $sitePath
        foreach ($k in $SiteKeys) {
            if ($k -eq 'SiteCode') { $siteTable[$k] = $Site.SiteCode; continue }
            if ($Settings.ContainsKey($k)) { $siteTable[$k] = $Settings[$k] }
        }
        $okSite = Save-SuiteSettings -Path $sitePath -Settings $siteTable
    }
    finally { Exit-SuiteFileLock -Lock $lock }
    $okIdentity = $true
    if ($okSite -and ($SiteKeys -contains 'SMSProvider') -and $Settings.ContainsKey('SMSProvider') -and -not [string]::IsNullOrWhiteSpace([string]$Settings['SMSProvider'])) {
        $current = ''
        $sj = Read-SuiteMigrationJson -Path (Join-Path $Site.SiteRoot 'site.json')
        if ($sj -and $sj.providers) { $current = [string](@($sj.providers)[0]) }
        if (-not $current.Equals(([string]$Settings['SMSProvider']).Trim(), [StringComparison]::OrdinalIgnoreCase)) {
            # site.json decides whether this runs, so a save after a failed update tries again.
            $okIdentity = [bool](Set-SuiteSiteIdentity -SiteCode $Site.SiteFolder -Provider ([string]$Settings['SMSProvider']) -DataRoot $Site.DataRoot)
        }
    }
    $lockLegacy = Enter-SuiteFileLock -Path $Path -TimeoutMs 5000
    try {
        $legacy = ConvertTo-SuiteSettingsTable -Path $Path
        foreach ($e in @($Settings.GetEnumerator())) { if ($SiteKeys -notcontains $e.Key) { $legacy[$e.Key] = $e.Value } }
        $okLegacy = Save-SuiteSettings -Path $Path -Settings $legacy
    }
    finally { Exit-SuiteFileLock -Lock $lockLegacy }
    return ($okSite -and $okIdentity -and $okLegacy)
}

function Set-SuiteFooterNote {
    <#
    .SYNOPSIS
        Adds a note after the site text in the footer, or clears it with an empty text.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window text only.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [string]$Text)
    $site = $Window.FindName($script:FooterSiteName)
    if ($null -eq $site) { return }
    $state = $site.Tag
    if ($state -isnot [hashtable]) { $state = @{ Base = [string]$site.Text; Note = '' } }
    $state['Note'] = [string]$Text
    $site.Tag = $state
    $sep = [string][char]0x00B7
    if ($state['Note']) { $site.Text = ('{0} {1} {2}' -f $state['Base'], $sep, $state['Note']); $site.ToolTip = $state['Note'] }
    else { $site.Text = [string]$state['Base']; $site.ToolTip = $null }
}

function Start-SuiteSiteWatch {
    <#
    .SYNOPSIS
        Watches active-site.json while a tool window is open and shows a footer note when the site changed.
    .DESCRIPTION
        A tool keeps the site it started with. When the launcher writes another site, the footer says so and says to
        restart the tool. Returns the timer, or $null when no site is active. The timer stops when the window closes.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [Parameter(Mandatory)]$Site, [int]$IntervalSeconds = 5)
    if (-not $Site -or -not $Site.Active) { return $null }
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromSeconds($IntervalSeconds)
    $started = $Site.SiteFolder
    $dataRoot = $Site.DataRoot
    $win = $Window
    $watch = @{ Shown = '' }
    $timer.Add_Tick({
        try {
            $now = Get-SuiteActiveSite -DataRoot $dataRoot -IgnoreEnvironment
            $target = ''
            if ($now -and $now.SiteCode -cne $started) { $target = $now.SiteCode }
            if ($target -ne $watch.Shown) {
                $watch.Shown = $target
                if ($target) { Set-SuiteFooterNote -Window $win -Text ('The launcher now uses site {0}. This window keeps site {1} until you restart it.' -f $target, $started) }
                else { Set-SuiteFooterNote -Window $win -Text '' }
            }
        }
        catch { Write-Verbose ('The site watch failed: {0}' -f $_.Exception.Message) }
    }.GetNewClosure())
    $Window.Add_Closed({ $timer.Stop() }.GetNewClosure())
    $timer.Start()
    return $timer
}
#endregion

#region Handoff files (H-1)
# One small file per handoff kind in sites\<SITE>\handoff\<kind>.json. One producer writes it, one consumer reads it.
# See docs\reference\handoff-contract.md. The header fields (Producer, CreatedUtc, Site and the schema version and kind)
# let a consumer show the source and the age of the data and refuse a file that it does not know.

$script:SuiteHandoffForbiddenNames = 'token|secret|password|passwd|pwd|apikey|api_key|api-key|privatekey|private_key|private-key|accesskey|access_key|access-key|authorization|connectionstring|connection_string|connection-string|credential|webhook'
$script:SuiteHandoffTooDeep = '(nesting deeper than 12 levels)'

function Get-SuiteHandoffPath {
    <#
    .SYNOPSIS
        Returns the path of the handoff file of a kind for a site: <site folder>\handoff\<kind>.json. Creates nothing.
    .PARAMETER SiteCode
        The site folder name (AB1 or AB1~2).
    .PARAMETER Kind
        The handoff kind, lower case letters, digits and hyphens, for example ring-plan.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [Parameter(Mandatory)][string]$Kind,
        [string]$DataRoot
    )
    if (-not (Test-SuiteSitePathSegment -Value $Kind)) { throw "Invalid handoff kind: '$Kind'." }
    # con.json, nul.json and the like are Windows device names, not files.
    if ($Kind -match '^(con|prn|aux|nul|com[0-9]|lpt[0-9])$') { throw "Invalid handoff kind: '$Kind'." }
    $args2 = @{ SiteCode = $SiteCode; Area = 'handoff' }
    if ($DataRoot) { $args2['DataRoot'] = $DataRoot }
    # One native full path: a relative or PSDrive DataRoot resolves the same way for the PowerShell cmdlets and for System.IO.
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath((Join-Path (Get-SuiteSiteFolder @args2) ($Kind + '.json')))
}

function Find-SuiteHandoffForbiddenName {
    # Returns the first property name in a parsed JSON tree that names a secret, else $null. A subtree that nests deeper
    # than 12 levels is not scanned, so it returns SuiteHandoffTooDeep: the caller refuses the text.
    param($Node, [int]$Depth = 0)
    if ($null -eq $Node) { return $null }
    if ($Node -is [string] -or $Node -is [ValueType]) { return $null }
    if ($Depth -gt 12) { return $script:SuiteHandoffTooDeep }
    if ($Node -is [System.Collections.IEnumerable]) {
        foreach ($item in $Node) {
            $hit = Find-SuiteHandoffForbiddenName -Node $item -Depth ($Depth + 1)
            if ($hit) { return $hit }
        }
        return $null
    }
    foreach ($p in $Node.PSObject.Properties) {
        if ($p.Name -match $script:SuiteHandoffForbiddenNames) { return $p.Name }
        $hit = Find-SuiteHandoffForbiddenName -Node $p.Value -Depth ($Depth + 1)
        if ($hit) { return $hit }
    }
    return $null
}

function Test-SuiteJsonRootObject {
    # True when the JSON text starts with an object. ConvertFrom-Json on PowerShell 7 turns a one-element array into its
    # element, so the shape of the root is read from the text before the parse result is used.
    param([AllowEmptyString()][string]$Text)
    return $Text.TrimStart([char]0xFEFF, ' ', "`t", "`r", "`n").StartsWith('{', [StringComparison]::Ordinal)
}

function Write-SuiteHandoff {
    <#
    .SYNOPSIS
        Writes the JSON text of a handoff file for a site, through a temp file and a swap. Returns Ok, Path and Message. Never throws.
    .DESCRIPTION
        The text must be a JSON object. The writer refuses text that has a property whose name holds token, secret, password,
        passwd, pwd, apikey, privatekey, accesskey, authorization, connectionstring, credential or webhook.
        A _ or - between the words of api key, private key, access key and connection string also counts.
        The file is UTF-8 with no byte order mark. The previous file stays whole when the write fails. The file is overwritten at each run: one file per kind, no history.
    #>
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes one handoff file through a temp file; the caller names the file.')]
    param(
        [Parameter(Mandatory)][string]$SiteCode,
        [Parameter(Mandatory)][string]$Kind,
        [Parameter(Mandatory)][string]$Json,
        [string]$DataRoot
    )
    $result = [pscustomobject]@{ Ok = $false; Path = ''; Message = '' }
    $temp = $null
    try {
        $path = Get-SuiteHandoffPath -SiteCode $SiteCode -Kind $Kind -DataRoot $DataRoot
        $result.Path = $path
        $parsed = $Json | ConvertFrom-Json -ErrorAction Stop
        if ($null -eq $parsed -or $parsed -is [System.Array] -or $parsed -is [string] -or $parsed -is [ValueType] -or -not (Test-SuiteJsonRootObject -Text $Json)) { $result.Message = 'The handoff text is not a JSON object.'; return $result }
        $bad = Find-SuiteHandoffForbiddenName -Node $parsed
        if ($bad -eq $script:SuiteHandoffTooDeep) { $result.Message = 'The handoff text nests deeper than 12 levels, so it cannot be checked for secrets. Nothing was written.'; return $result }
        if ($bad) { $result.Message = "The handoff text has the property '$bad', which may hold a secret. Nothing was written."; return $result }
        $dir = Split-Path -Path $path -Parent
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force -ErrorAction Stop) }
        $temp = '{0}.{1}.tmp' -f $path, [guid]::NewGuid().ToString('N')
        [IO.File]::WriteAllBytes($temp, (New-Object System.Text.UTF8Encoding($false)).GetBytes($Json))
        if (Test-Path -LiteralPath $path -PathType Leaf) { [IO.File]::Replace($temp, $path, [NullString]::Value) }
        else { [IO.File]::Move($temp, $path) }
        $temp = $null
        $result.Ok = $true
        $result.Message = 'Written.'
    }
    catch { $result.Message = $_.Exception.Message }
    finally { if ($temp -and (Test-Path -LiteralPath $temp)) { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue } }
    return $result
}

function ConvertTo-SuiteStaleHours {
    <#
    .SYNOPSIS
        Turns the stale limit of the user (a number and the unit hours or days) into hours. A value that is not valid gives the default (72 hours).
    #>
    [CmdletBinding()]
    [OutputType([double])]
    param($Value, [string]$Unit = 'days', [double]$Default = 72)
    $n = 0
    if (-not [int]::TryParse(([string]$Value).Trim(), [ref]$n)) { return $Default }
    if ($n -lt 1 -or $n -gt 9999) { return $Default }
    switch (([string]$Unit).Trim().ToLowerInvariant()) {
        'hours' { return [double]$n }
        'days'  { return [double]($n * 24) }
        default { return $Default }
    }
}

function Format-SuiteAge {
    <#
    .SYNOPSIS
        Returns the age as text: "under 1 minute old", "5 minutes old", "3 hours old", "2 days old". A negative age gives "dated in the future".
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][timespan]$Age)
    if ($Age.TotalSeconds -lt -60) { return 'dated in the future' }
    $minutes = [math]::Floor($Age.TotalMinutes)
    if ($minutes -lt 1) { return 'under 1 minute old' }
    if ($minutes -lt 60) { return ('{0} minute{1} old' -f $minutes, $(if ($minutes -eq 1) { '' } else { 's' })) }
    $hours = [math]::Floor($Age.TotalHours)
    if ($hours -lt 48) { return ('{0} hour{1} old' -f $hours, $(if ($hours -eq 1) { '' } else { 's' })) }
    $days = [math]::Floor($Age.TotalDays)
    return ('{0} days old' -f $days)
}

function Get-SuiteDataAge {
    <#
    .SYNOPSIS
        Returns the age of data created at a UTC time: Age, AgeText, IsStale (older than the limit, or dated in the future) and IsFuture.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][datetime]$CreatedUtc,
        [double]$StaleAfterHours = 72,
        [datetime]$NowUtc
    )
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $age = $NowUtc.ToUniversalTime() - $CreatedUtc.ToUniversalTime()
    $future = $age.TotalSeconds -lt -60
    return [pscustomobject]@{
        Age      = $age
        AgeText  = (Format-SuiteAge -Age $age)
        IsStale  = ($future -or $age.TotalHours -gt $StaleAfterHours)
        IsFuture = $future
    }
}

function ConvertFrom-SuiteHandoffJson {
    # Parses JSON text. PowerShell 7 turns an ISO date string into a [datetime]. -DateKind String (7.5 and later) keeps the text.
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Text)
    if ($null -eq $script:SuiteJsonHasDateKind) { $script:SuiteJsonHasDateKind = [bool](Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind') }
    if ($script:SuiteJsonHasDateKind) { return ($Text | ConvertFrom-Json -DateKind String -ErrorAction Stop) }
    return ($Text | ConvertFrom-Json -ErrorAction Stop)
}

function ConvertFrom-SuiteUtcText {
    # Parses yyyy-MM-ddTHH:mm:ssZ. Returns a UTC [datetime] or $null. A [datetime] value (PowerShell 7 parsed it) counts when its kind is known.
    param($Value)
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [DateTimeKind]::Unspecified) { return $null }
        return $Value.ToUniversalTime()
    }
    $Text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $d = [datetime]::MinValue
    $styles = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
    if ([datetime]::TryParseExact($Text.Trim(), "yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$d)) { return $d }
    return $null
}

function Read-SuiteHandoff {
    <#
    .SYNOPSIS
        Reads and checks a handoff file. Returns the header fields, the age and the parsed data. Never throws.
    .DESCRIPTION
        Status is Ok, Missing, Unreadable, Malformed, WrongKind, TooNew or NoDate. Only Ok carries Data. A file with a
        schema version above -KnownSchemaVersion is refused (TooNew) and the message names the file and both versions.
        A file with no valid CreatedUtc is refused (NoDate): its age is not known, so it is not trusted.
        A stale file is flagged (IsStale) and not refused. A file for another site than -ActiveSite is flagged (SiteMismatch).
        The header is read by name without regard to case: schemaVersion or SchemaVersion, kind or Format, producer or Producer
        (name, version), createdUtc or CreatedUtc, and site.siteCode, Site.SiteCode or UpdatePlanner.SiteCode.
    .PARAMETER ExpectedKind
        The kind or format text that the file must carry, for example SuiteRingPlan.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$ExpectedKind,
        [int]$KnownSchemaVersion = 1,
        [double]$StaleAfterHours = 72,
        [string]$ActiveSite,
        [datetime]$NowUtc
    )
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $r = [pscustomobject]@{
        Status = 'Missing'; Message = ''; Path = $Path; FileName = (Split-Path -Path $Path -Leaf)
        Kind = ''; SchemaVersion = 0; ProducerName = ''; ProducerVersion = ''; SiteCode = ''
        CreatedUtc = $null; Age = $null; AgeText = ''; IsStale = $false; SiteMismatch = $false; Data = $null
    }
    # One native full path for the check and the read: Test-Path uses the location of the runspace, System.IO the one of the process.
    $fullPath = $Path
    try { $fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) } catch { $null = $_ }
    if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) { $r.Message = ('The file {0} does not exist.' -f $r.FileName); return $r }
    try { $raw = Read-SuiteTextFile -Path $fullPath -MaxBytes 20971520 }
    catch { $r.Status = 'Unreadable'; $r.Message = ('The file {0} could not be read.' -f $r.FileName); return $r }
    try { $data = ConvertFrom-SuiteHandoffJson -Text $raw }
    catch { $r.Status = 'Malformed'; $r.Message = ('The file {0} is not valid JSON.' -f $r.FileName); return $r }
    if ($null -eq $data -or $data -is [System.Array] -or $data -is [string] -or $data -is [ValueType] -or -not (Test-SuiteJsonRootObject -Text $raw)) {
        $r.Status = 'Malformed'; $r.Message = ('The file {0} is not a JSON object.' -f $r.FileName); return $r
    }
    $kind = ''
    foreach ($n in 'kind', 'Format') { $p = $data.PSObject.Properties[$n]; if ($p -and $p.Value) { $kind = [string]$p.Value; break } }
    $r.Kind = $kind
    $ver = 0
    $verShown = $null
    foreach ($n in 'schemaVersion', 'SchemaVersion') {
        $p = $data.PSObject.Properties[$n]
        if ($p -and $null -ne $p.Value) {
            $verText = ([string]$p.Value).Trim()
            # A whole number above Int32 is a newer schema, not a missing one.
            if (-not [int]::TryParse($verText, [ref]$ver) -and $verText -match '^[0-9]+$') { $ver = [int]::MaxValue; $verShown = $verText }
            break
        }
    }
    $r.SchemaVersion = $ver
    $prod = $null
    foreach ($n in 'producer', 'Producer') { $p = $data.PSObject.Properties[$n]; if ($p -and $p.Value) { $prod = $p.Value; break } }
    if ($prod) {
        $pn = $prod.PSObject.Properties['name']; if ($pn) { $r.ProducerName = [string]$pn.Value }
        $pv = $prod.PSObject.Properties['version']; if ($pv) { $r.ProducerVersion = [string]$pv.Value }
    }
    $siteCode = ''
    foreach ($pair in @(@('site', 'siteCode'), @('Site', 'SiteCode'), @('UpdatePlanner', 'SiteCode'))) {
        $holder = $data.PSObject.Properties[$pair[0]]
        if ($holder -and $holder.Value) { $sp = $holder.Value.PSObject.Properties[$pair[1]]; if ($sp -and $sp.Value) { $siteCode = ([string]$sp.Value).ToUpperInvariant(); break } }
    }
    $r.SiteCode = $siteCode
    if ($ExpectedKind -and $kind -ne $ExpectedKind) {
        $r.Status = 'WrongKind'
        $r.Message = ('The file {0} has the kind ''{1}'' and not ''{2}''.' -f $r.FileName, $kind, $ExpectedKind)
        return $r
    }
    if ($ver -gt $KnownSchemaVersion) {
        $r.Status = 'TooNew'
        $r.Message = ('The file {0} has schema version {1}. This tool knows version {2}. Update this tool to read it.' -f $r.FileName, $(if ($verShown) { $verShown } else { $ver }), $KnownSchemaVersion)
        return $r
    }
    if ($ver -lt 1) {
        $r.Status = 'Malformed'
        $r.Message = ('The file {0} has no schema version.' -f $r.FileName)
        return $r
    }
    $created = $null
    foreach ($n in 'createdUtc', 'CreatedUtc') {
        $p = $data.PSObject.Properties[$n]
        # Only a text or a date counts: an array would otherwise be cast to its element text.
        if ($p -and $p.Value) { if ($p.Value -is [string] -or $p.Value -is [datetime]) { $created = ConvertFrom-SuiteUtcText -Value $p.Value }; break }
    }
    if ($null -eq $created) {
        $r.Status = 'NoDate'
        $r.Message = ('The file {0} has no valid creation time, so its age is not known.' -f $r.FileName)
        return $r
    }
    $age = Get-SuiteDataAge -CreatedUtc $created -StaleAfterHours $StaleAfterHours -NowUtc $NowUtc
    $r.CreatedUtc = $created
    $r.Age = $age.Age
    $r.AgeText = $age.AgeText
    $r.IsStale = $age.IsStale
    if ($ActiveSite -and $siteCode) {
        $parsedActive = ConvertFrom-SuiteSiteFolderName -Name $ActiveSite
        $activeCode = if ($parsedActive) { $parsedActive.SiteCode } else { $ActiveSite.ToUpperInvariant() }
        $r.SiteMismatch = ($activeCode -ne $siteCode)
    }
    $r.Status = 'Ok'
    $r.Message = 'Ok'
    $r.Data = $data
    return $r
}
#endregion

function Get-SuiteCommonVersion {
    <#
    .SYNOPSIS
        Returns this vendored copy's ModuleVersion string.
    #>
    $psd1 = Join-Path $PSScriptRoot 'SuiteCommon.psd1'
    try {
        return [string](Import-PowerShellDataFile -LiteralPath $psd1).ModuleVersion
    }
    catch {
        return ''
    }
}

# =============================================================================
# Window chrome: native title-bar drag + window-state persistence
# =============================================================================
# Hook delegates and their windows are keyed by HWND so multiple windows
# (main shell + modal dialogs) can hold hooks concurrently. The delegate
# and window references must stay rooted here for the window's lifetime;
# Remove-NativeTitleBarHitTestHook (wired via Add_Closed) is what prevents
# a per-window leak.
$script:TitleBarHitTestHooks   = @{}
$script:TitleBarHitTestWindows = @{}
# One mouse, one pending title-bar drag: the window and the press point.
$script:TitleBarDragPending    = $null

function Get-TitleBarDragHeight {
    param([MahApps.Metro.Controls.MetroWindow]$Window)
    try {
        $h = [double]$Window.TitleBarHeight
        if ($h -gt 0 -and -not [double]::IsNaN($h)) { return $h }
    } catch { $null = $_ }
    return 30.0
}

function Get-InputAncestors {
    param([System.Windows.DependencyObject]$Start)
    $cur = $Start
    while ($cur) {
        $cur
        $parent = $null
        if ($cur -is [System.Windows.Media.Visual] -or $cur -is [System.Windows.Media.Media3D.Visual3D]) {
            try { $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($cur) } catch { $parent = $null }
        }
        if (-not $parent -and $cur -is [System.Windows.FrameworkElement]) { $parent = $cur.Parent }
        if (-not $parent -and $cur -is [System.Windows.FrameworkContentElement]) { $parent = $cur.Parent }
        if (-not $parent -and $cur -is [System.Windows.ContentElement]) {
            try { $parent = [System.Windows.ContentOperations]::GetParent($cur) } catch { $parent = $null }
        }
        $cur = $parent
    }
}

function Test-IsWindowCommandPoint {
    param([MahApps.Metro.Controls.MetroWindow]$Window, [System.Windows.Point]$Point)
    try {
        [void]$Window.ApplyTemplate()
        $commands = $Window.Template.FindName('PART_WindowButtonCommands', $Window)
        if ($commands -and $commands.IsVisible -and $commands.ActualWidth -gt 0 -and $commands.ActualHeight -gt 0) {
            $origin = $commands.TransformToAncestor($Window).Transform([System.Windows.Point]::new(0, 0))
            if ($Point.X -ge $origin.X -and $Point.X -le ($origin.X + $commands.ActualWidth) -and
                $Point.Y -ge $origin.Y -and $Point.Y -le ($origin.Y + $commands.ActualHeight)) {
                return $true
            }
        }
    } catch { $null = $_ }
    # Template lookup can fail before the first layout pass. Keep the
    # right-side caption buttons available with a conservative fallback.
    return ($Window.ActualWidth -gt 150 -and $Point.X -ge ($Window.ActualWidth - 150))
}

function Add-NativeTitleBarHitTestHook {
    param([MahApps.Metro.Controls.MetroWindow]$Window)
    try {
        $helper = [System.Windows.Interop.WindowInteropHelper]::new($Window)
        $source = [System.Windows.Interop.HwndSource]::FromHwnd($helper.Handle)
        if (-not $source) { return }
        $key = $helper.Handle.ToInt64().ToString()
        if ($script:TitleBarHitTestHooks.ContainsKey($key)) { return }
        $script:TitleBarHitTestWindows[$key] = $Window
        $hook = [System.Windows.Interop.HwndSourceHook]{
            param([IntPtr]$hwnd, [int]$msg, [IntPtr]$wParam, [IntPtr]$lParam, [ref]$handled)
            $WM_NCHITTEST = 0x0084; $WM_NCLBUTTONDBLCLK = 0x00A3; $HTCAPTION = 2
            if ($msg -eq $WM_NCLBUTTONDBLCLK) {
                # Our HTCAPTION answer routes the double-click here as a
                # non-client message; nothing else toggles the window state.
                try {
                    if ($wParam.ToInt64() -ne $HTCAPTION) { return [IntPtr]::Zero }
                    $target = $script:TitleBarHitTestWindows[$hwnd.ToInt64().ToString()]
                    if ($target -and (Switch-WindowMaximized -Window $target)) { $handled.Value = $true }
                } catch { $null = $_ }
                return [IntPtr]::Zero
            }
            if ($msg -ne $WM_NCHITTEST) { return [IntPtr]::Zero }
            try {
                $target = $script:TitleBarHitTestWindows[$hwnd.ToInt64().ToString()]
                if (-not $target) { return [IntPtr]::Zero }
                $raw = $lParam.ToInt64()
                $screenX = [int]($raw -band 0xffff); if ($screenX -ge 0x8000) { $screenX -= 0x10000 }
                $screenY = [int](($raw -shr 16) -band 0xffff); if ($screenY -ge 0x8000) { $screenY -= 0x10000 }
                $pt = $target.PointFromScreen([System.Windows.Point]::new($screenX, $screenY))
                $titleBarH = Get-TitleBarDragHeight -Window $target
                if ($pt.X -lt 0 -or $pt.X -gt $target.ActualWidth) { return [IntPtr]::Zero }
                if ($pt.Y -lt 4 -or $pt.Y -gt $titleBarH) { return [IntPtr]::Zero }
                if (Test-IsWindowCommandPoint -Window $target -Point $pt) { return [IntPtr]::Zero }
                $handled.Value = $true
                return [IntPtr]$HTCAPTION
            } catch { return [IntPtr]::Zero }
        }
        $script:TitleBarHitTestHooks[$key] = $hook
        $source.AddHook($hook)
    } catch {
        # A silent failure here leaves the window undraggable with no trace;
        # the log line is the only signal an installation problem exists.
        try { Write-Log -Message ("Title-bar native hit-test hook failed: {0}" -f $_.Exception.Message) -Level WARN } catch { $null = $_ }
    }
}

function Remove-NativeTitleBarHitTestHook {
    param([MahApps.Metro.Controls.MetroWindow]$Window)
    try {
        $helper = [System.Windows.Interop.WindowInteropHelper]::new($Window)
        $key = $helper.Handle.ToInt64().ToString()
        if ($key -ne '0' -and $script:TitleBarHitTestHooks.ContainsKey($key)) {
            $source = [System.Windows.Interop.HwndSource]::FromHwnd($helper.Handle)
            if ($source) { $source.RemoveHook($script:TitleBarHitTestHooks[$key]) }
            $script:TitleBarHitTestHooks.Remove($key)
            $script:TitleBarHitTestWindows.Remove($key)
            return
        }
        # By the time Closed fires the HWND is destroyed and Handle reads
        # zero, so the key lookup above cannot match. Without this
        # reference-based sweep every hooked window's delegate and window
        # object stay rooted for the process lifetime.
        $stale = @($script:TitleBarHitTestWindows.Keys | Where-Object {
            [object]::ReferenceEquals($script:TitleBarHitTestWindows[$_], $Window)
        })
        foreach ($k in $stale) {
            $script:TitleBarHitTestHooks.Remove($k)
            $script:TitleBarHitTestWindows.Remove($k)
        }
    } catch { $null = $_ }
}

function Switch-WindowMaximized {
    <#
    .SYNOPSIS
        Toggles a window between Maximized and Normal. Returns $true when
        the state changed; $false for a window whose ResizeMode forbids
        maximizing.
    #>
    param([Parameter(Mandatory)][System.Windows.Window]$Window)
    if ($Window.ResizeMode -ne [System.Windows.ResizeMode]::CanResize -and
        $Window.ResizeMode -ne [System.Windows.ResizeMode]::CanResizeWithGrip) { return $false }
    if ($Window.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $Window.WindowState = [System.Windows.WindowState]::Normal
    }
    else {
        $Window.WindowState = [System.Windows.WindowState]::Maximized
    }
    return $true
}

function Install-TitleBarDragFallback {
    param([MahApps.Metro.Controls.MetroWindow]$Window)
    $Window.Add_SourceInitialized({ param($s, $e) Add-NativeTitleBarHitTestHook -Window $s })
    # Without the Closed teardown every hooked window leaks its delegate and
    # a strong window reference for the process lifetime.
    $Window.Add_Closed({ param($s, $e) Remove-NativeTitleBarHitTestHook -Window $s })
    $Window.Add_PreviewMouseLeftButtonDown({
        param($s, $e)
        try {
            $titleBarH = Get-TitleBarDragHeight -Window $s
            $pos = $e.GetPosition($s)
            if ($pos.Y -lt 4 -or $pos.Y -gt $titleBarH) { return }
            if (Test-IsWindowCommandPoint -Window $s -Point $pos) { return }
            foreach ($ancestor in Get-InputAncestors -Start ($e.OriginalSource -as [System.Windows.DependencyObject])) {
                if ($ancestor -is [System.Windows.Controls.Primitives.ButtonBase]) { return }
            }
            if ($e.ClickCount -ge 2) {
                $script:TitleBarDragPending = $null
                if (Switch-WindowMaximized -Window $s) { $e.Handled = $true }
                return
            }
            # DragMove runs the native move loop, which consumes the button-up;
            # WPF then filters the next button-down as a repeat and the second
            # click of a double-click is lost. The drag therefore starts on the
            # first mouse move past the system drag distance, never on the click.
            $script:TitleBarDragPending = @{ Window = $s; Start = $pos }
            $e.Handled = $true
        } catch { $null = $_ }
    })
    $Window.Add_PreviewMouseMove({
        param($s, $e)
        try {
            $pending = $script:TitleBarDragPending
            if (-not $pending -or -not [object]::ReferenceEquals($pending.Window, $s)) { return }
            if ($e.LeftButton -ne [System.Windows.Input.MouseButtonState]::Pressed) {
                $script:TitleBarDragPending = $null
                return
            }
            $pos = $e.GetPosition($s)
            if ([Math]::Abs($pos.X - $pending.Start.X) -lt [System.Windows.SystemParameters]::MinimumHorizontalDragDistance -and
                [Math]::Abs($pos.Y - $pending.Start.Y) -lt [System.Windows.SystemParameters]::MinimumVerticalDragDistance) { return }
            $script:TitleBarDragPending = $null
            if ($s.WindowState -eq [System.Windows.WindowState]::Maximized) { return }
            $s.DragMove()
            $e.Handled = $true
        } catch { $script:TitleBarDragPending = $null }
    })
    $Window.Add_PreviewMouseLeftButtonUp({ param($s, $e) $script:TitleBarDragPending = $null })
}

function Save-WindowState {
    param(
        [Parameter(Mandatory)]$Window,
        [Parameter(Mandatory)][string]$Path,
        [hashtable]$ExtraState
    )
    try {
        $state = @{}
        # RestoreBounds, not Left/Width, when not Normal: a maximized close
        # would otherwise persist full-screen extents as normal geometry.
        if ($Window.WindowState -eq [System.Windows.WindowState]::Normal) {
            $raw = @([double]$Window.Left, [double]$Window.Top, [double]$Window.Width, [double]$Window.Height)
        }
        else {
            $rb = $Window.RestoreBounds
            $raw = @([double]$rb.Left, [double]$rb.Top, [double]$rb.Width, [double]$rb.Height)
        }
        # A never-shown window reads NaN (or an Empty rect's infinities);
        # casting those to [int] throws inside the caller's Closing handler.
        # Nothing meaningful exists to persist, so skip the save entirely.
        foreach ($v in $raw) {
            if ([double]::IsNaN($v) -or [double]::IsInfinity($v)) { return }
        }
        $state.Left   = [int]$raw[0]
        $state.Top    = [int]$raw[1]
        $state.Width  = [int]$raw[2]
        $state.Height = [int]$raw[3]
        $state.Maximized = ($Window.WindowState -eq [System.Windows.WindowState]::Maximized)
        if ($ExtraState) {
            foreach ($k in $ExtraState.Keys) { $state[$k] = $ExtraState[$k] }
        }
        # A temp file and a swap, under the lock of the file: a close that is cut short leaves the old state, never a short file.
        $fullStatePath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        $lock = Enter-SuiteFileLock -Path $fullStatePath -TimeoutMs 2000
        try { [void](Write-SuiteSiteJsonFile -Path $fullStatePath -Object ([pscustomobject]$state)) }
        finally { Exit-SuiteFileLock -Lock $lock }
    } catch { $null = $_ }
}

function Restore-WindowState {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Reads the JSON state file and applies geometry; idempotent.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Restore is intentional and reads as a single action.')]
    param(
        [Parameter(Mandatory)]$Window,
        [Parameter(Mandatory)][string]$Path,
        [scriptblock]$OnStateLoaded
    )
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try {
        $s = Read-SuiteTextFile -Path $Path -MaxBytes 1048576 | ConvertFrom-Json -ErrorAction Stop

        # Schema bridge: WinForms-era files used X / Y; WPF uses Left / Top.
        # Legacy files would otherwise snap the window to (0,0) at MinSize.
        $left = if ($null -ne $s.Left) { [int]$s.Left } elseif ($null -ne $s.X) { [int]$s.X } else { $null }
        $top  = if ($null -ne $s.Top)  { [int]$s.Top  } elseif ($null -ne $s.Y) { [int]$s.Y } else { $null }
        $w    = if ($null -ne $s.Width)  { [int]$s.Width  } else { $null }
        $h    = if ($null -ne $s.Height) { [int]$s.Height } else { $null }

        if ($null -ne $left -and $null -ne $top -and $null -ne $w -and $null -ne $h) {
            # A saved position off every connected screen is clamped into the
            # nearest monitor's working area. Discarding the whole geometry
            # instead loses a still-valid window size whenever a monitor
            # detaches between sessions.
            Add-Type -AssemblyName System.Windows.Forms, System.Drawing -ErrorAction SilentlyContinue
            $screen = [System.Windows.Forms.Screen]::FromPoint([System.Drawing.Point]::new($left, $top))
            $bounds = $screen.WorkingArea
            $left = [Math]::Max($bounds.X, [Math]::Min($left, $bounds.Right - 200))
            $top  = [Math]::Max($bounds.Y, [Math]::Min($top,  $bounds.Bottom - 100))
            $Window.Left   = $left
            $Window.Top    = $top
            $Window.Width  = [Math]::Max($Window.MinWidth,  $w)
            $Window.Height = [Math]::Max($Window.MinHeight, $h)
        }
        # Geometry is applied even when maximizing: it becomes the window's
        # normal bounds, so un-maximizing returns to the saved size instead
        # of the XAML defaults.
        if ($s.Maximized) {
            $Window.WindowState = [System.Windows.WindowState]::Maximized
        }

        if ($OnStateLoaded) { & $OnStateLoaded $s }
    } catch { $null = $_ }
}

# =============================================================================
# Theming: shared palette + title bar, sidebar, action button, dialog setters
# =============================================================================
$script:SuiteTheme = $null

function Initialize-SuiteTheme {
    <#
    .SYNOPSIS
        Stores the per-shell theming context the Update-*/Set-* theme
        functions read when their optional parameters are omitted.

    .DESCRIPTION
        IsDarkGetter and ActiveViewGetter are scriptblocks created in the
        shell's scope; they are invoked (not dot-sourced) so they evaluate
        against the shell's own state ($global:Prefs, a toggle control,
        $script:ActiveView) without this module naming those variables.
        Brushes defaults to the suite's standard palette; pass -Brushes to
        override individual entries only.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Stores module-scope theming context only.')]
    param(
        [Parameter(Mandatory)]$Window,
        [Parameter(Mandatory)][scriptblock]$IsDarkGetter,
        [scriptblock]$ActiveViewGetter,
        [array]$ViewButtons,
        $OptionsButton,
        $LogLabel,
        [array]$WorkflowButtons,
        [array]$OptionsButtons,
        [ValidateSet('Fill','Border')][string]$ActiveMode = 'Fill',
        [hashtable]$Brushes
    )
    $bc = [System.Windows.Media.BrushConverter]::new()
    $b = @{
        TitleBarActive    = $bc.ConvertFrom('#0078D4')
        TitleBarInactive  = $bc.ConvertFrom('#4BA3E0')
        TitleBarInactiveText = $bc.ConvertFrom('#333333')
        DarkTitleBarInactive = $bc.ConvertFrom('#6B6B6B')
        DarkButtonBg      = $bc.ConvertFrom('#1E1E1E')
        DarkButtonBorder  = $bc.ConvertFrom('#8C8C8C')
        DarkActiveBg      = $bc.ConvertFrom('#3A3A3A')
        DarkActiveBorder  = $bc.ConvertFrom('#F9F9F9')
        LightWfBg         = $bc.ConvertFrom('#0078D4')
        LightWfBorder     = $bc.ConvertFrom('#006CBE')
        LightActiveBg     = $bc.ConvertFrom('#005A9E')
        LightActiveBorder = $bc.ConvertFrom('#FFFFFF')
        LightOptBg        = $bc.ConvertFrom('#0078D4')
        LightOptBorder    = $bc.ConvertFrom('#006CBE')
        LogLabelDark      = $bc.ConvertFrom('#B0B0B0')
        LogLabelLight     = $bc.ConvertFrom('#595959')
        OnBlue            = $bc.ConvertFrom('#FFFFFF')
        AccentHoverLight  = $bc.ConvertFrom('#006CBE')
        AccentPressedLight = $bc.ConvertFrom('#005A9E')
        AccentHoverDark   = $bc.ConvertFrom('#5E6F80')
        AccentPressedDark = $bc.ConvertFrom('#53626F')
        NeutralHoverLight = $bc.ConvertFrom('#E6E6E6')
        NeutralPressedLight = $bc.ConvertFrom('#CFCFCF')
        NeutralHoverDark  = $bc.ConvertFrom('#3A3A3A')
        NeutralPressedDark = $bc.ConvertFrom('#4A4A4A')
    }
    if ($Brushes) { foreach ($k in $Brushes.Keys) { $b[$k] = $Brushes[$k] } }
    $script:SuiteTheme = @{
        Window           = $Window
        IsDarkGetter     = $IsDarkGetter
        ActiveViewGetter = $ActiveViewGetter
        ViewButtons      = $ViewButtons
        OptionsButton    = $OptionsButton
        LogLabel         = $LogLabel
        WorkflowButtons  = $WorkflowButtons
        OptionsButtons   = $OptionsButtons
        ActiveMode       = $ActiveMode
        Brushes          = $b
    }
}

function Get-SuiteThemeContext {
    if (-not $script:SuiteTheme) {
        throw 'Initialize-SuiteTheme has not been called; the theme context is empty.'
    }
    return $script:SuiteTheme
}

function Update-TitleBarBrushes {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only; no external state.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Sets both the WindowTitleBrush and NonActiveWindowTitleBrush per theme.')]
    param(
        $Window,
        [Nullable[bool]]$IsDark
    )
    $ctx = Get-SuiteThemeContext
    if ($null -eq $Window) { $Window = $ctx.Window }
    if ($null -eq $IsDark) { $IsDark = [bool](& $ctx.IsDarkGetter) }
    if ($IsDark) {
        # Clearing lets the dark MahApps theme supply its own brushes.
        $Window.ClearValue([MahApps.Metro.Controls.MetroWindow]::WindowTitleBrushProperty)
        # The MahApps inactive brush (#808080) is 3.9:1 under white text. A fixed gray of 5.3:1 replaces it.
        $Window.NonActiveWindowTitleBrush = $ctx.Brushes.DarkTitleBarInactive
    } else {
        $Window.WindowTitleBrush          = $ctx.Brushes.TitleBarActive
        $Window.NonActiveWindowTitleBrush = $ctx.Brushes.TitleBarInactive
    }
    Register-SuiteTitleForeground -Window $Window -IsDark $IsDark
    Set-SuiteAccentButtonResource -Window $Window -IsDark $IsDark
}

function Set-SuiteAccentButtonResource {
    <#
    .SYNOPSIS
        Gives a window the explicit hover and pressed brushes of the accent button, and the template that uses them.
    .DESCRIPTION
        The MahApps accent button turns black (light theme) or white (dark theme) when pressed. A style that sets
        Template to {DynamicResource SuiteAccentButtonTemplate} keeps the fill blue in every state: hover is one
        darker step, pressed one more, white bold text stays at 4.5:1 or more. The brushes follow the theme and
        change when the theme changes, because the template reads them with DynamicResource.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Adds resources to one window only.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [Nullable[bool]]$IsDark)
    if ($Window -isnot [System.Windows.FrameworkElement]) { return }
    $ctx = Get-SuiteThemeContext
    $dark = if ($null -ne $IsDark) { [bool]$IsDark } else { [bool](& $ctx.IsDarkGetter) }
    if (-not $Window.Resources.Contains('SuiteAccentButtonTemplate')) {
        $xaml = @'
<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="Button">
    <Border x:Name="Bd"
            Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
            BorderThickness="{TemplateBinding BorderThickness}" SnapsToDevicePixels="True">
        <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}"
                          VerticalAlignment="{TemplateBinding VerticalContentAlignment}"
                          Margin="{TemplateBinding Padding}" RecognizesAccessKey="True" SnapsToDevicePixels="True"/>
    </Border>
    <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True">
            <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SuiteAccentHover}"/>
        </Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True">
            <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.ThemeForeground}"/>
        </Trigger>
        <Trigger Property="IsPressed" Value="True">
            <Setter TargetName="Bd" Property="Background" Value="{DynamicResource SuiteAccentPressed}"/>
        </Trigger>
        <Trigger Property="IsEnabled" Value="False">
            <Setter TargetName="Bd" Property="Opacity" Value="0.5"/>
        </Trigger>
    </ControlTemplate.Triggers>
</ControlTemplate>
'@
        $Window.Resources['SuiteAccentButtonTemplate'] = [System.Windows.Markup.XamlReader]::Parse($xaml)
    }
    if (-not $Window.Resources.Contains('SuiteNeutralButtonTemplate')) {
        # The same template for the normal button: its own fill and border stay, hover and pressed move one step in the neutral family.
        $neutral = $xaml.Replace('SuiteAccentHover', 'SuiteNeutralHover').Replace('SuiteAccentPressed', 'SuiteNeutralPressed')
        $Window.Resources['SuiteNeutralButtonTemplate'] = [System.Windows.Markup.XamlReader]::Parse($neutral)
    }
    $Window.Resources['SuiteNeutralHover'] = $(if ($dark) { $ctx.Brushes.NeutralHoverDark } else { $ctx.Brushes.NeutralHoverLight })
    $Window.Resources['SuiteNeutralPressed'] = $(if ($dark) { $ctx.Brushes.NeutralPressedDark } else { $ctx.Brushes.NeutralPressedLight })
    $hover = if ($dark) { $ctx.Brushes.AccentHoverDark } else { $ctx.Brushes.AccentHoverLight }
    $pressed = if ($dark) { $ctx.Brushes.AccentPressedDark } else { $ctx.Brushes.AccentPressedLight }
    $Window.Resources['SuiteAccentHover'] = $hover
    $Window.Resources['SuiteAccentPressed'] = $pressed
}

function Set-SuiteTitleForeground {
    <#
    .SYNOPSIS
        Sets the caption text of a MetroWindow for its state: light theme, inactive: dark gray on the light blue bar;
        every other state keeps the library text (white on the active blue bar and on the dark bars).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only; no external state.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [Nullable[bool]]$IsDark)
    $ctx = Get-SuiteThemeContext
    $dark = if ($null -ne $IsDark) { [bool]$IsDark } else { [bool](& $ctx.IsDarkGetter) }
    if (-not $dark -and -not $Window.IsActive) {
        $Window.TitleForeground = $ctx.Brushes.TitleBarInactiveText
    } else {
        $Window.ClearValue([MahApps.Metro.Controls.MetroWindow]::TitleForegroundProperty)
    }
}

function Register-SuiteTitleForeground {
    <#
    .SYNOPSIS
        Gives a MetroWindow the caption text of its state now and whenever it is activated or deactivated.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only; no external state.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [Nullable[bool]]$IsDark)
    if (-not $Window.Resources.Contains('SuiteTitleForegroundHooked')) {
        $Window.Resources['SuiteTitleForegroundHooked'] = $true
        $Window.Add_Activated({ param($sender, $e) try { Set-SuiteTitleForeground -Window $sender } catch { $null = $_ } })
        $Window.Add_Deactivated({ param($sender, $e) try { Set-SuiteTitleForeground -Window $sender } catch { $null = $_ } })
    }
    Set-SuiteTitleForeground -Window $Window -IsDark $IsDark
}

# Light theme paints buttons blue. A plain MahApps Square button keeps the dark
# theme text brush there, so the text is black on blue. Every blue-background
# control gets white text (OnBlue) in light mode and its own brush back in dark mode.
function Set-ThemeForeground {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only.')]
    param($Control, [bool]$IsDark, $OnBlue)
    if ($null -eq $Control -or -not $Control.PSObject.Properties['Foreground']) { return }
    if ($IsDark) {
        if ($Control -is [System.Windows.DependencyObject]) { $Control.ClearValue([System.Windows.Controls.Control]::ForegroundProperty) }
        else { $Control.Foreground = $null }
    }
    else { $Control.Foreground = $OnBlue }
}

# Field titles are bold; field values stay in the normal body style. The site
# code and the SMS provider (site server) titles are 14 pt bold. The same in
# light and dark mode: a theme changes colors only, never font size, weight,
# style or decoration. The title of a box is the TextBlock or Label next to it:
# the left neighbour in a Grid row (or the cell above), or the previous child
# of a StackPanel or DockPanel.
$script:ConnectionBoxNames = @('txtSiteCode', 'txtSmsProvider', 'txtProvider', 'txtSiteServer', 'txtWizSiteCode', 'txtWizProvider')
$script:FieldTitleFontSize = 14.0

function Find-FieldTitle {
    param($Box)
    $parent = $null
    try { $parent = $Box.Parent } catch { $parent = $null }
    if ($null -eq $parent) { return $null }
    $isTitle = { param($c) ($c -is [System.Windows.Controls.TextBlock]) -or ($c -is [System.Windows.Controls.Label]) }
    if ($parent -is [System.Windows.Controls.Grid]) {
        $row = [System.Windows.Controls.Grid]::GetRow($Box); $col = [System.Windows.Controls.Grid]::GetColumn($Box)
        $cands = @()
        foreach ($c in $parent.Children) {
            if ($c -eq $Box -or -not (& $isTitle $c)) { continue }
            $r = [System.Windows.Controls.Grid]::GetRow($c); $k = [System.Windows.Controls.Grid]::GetColumn($c)
            if ($r -eq $row -and $k -lt $col) { $cands += [pscustomobject]@{ E = $c; D = ($col - $k) } }
            elseif ($k -eq $col -and $r -lt $row) { $cands += [pscustomobject]@{ E = $c; D = 100 + ($row - $r) } }
        }
        if ($cands.Count) { return ($cands | Sort-Object D | Select-Object -First 1).E }
        return $null
    }
    if ($parent -is [System.Windows.Controls.Panel]) {
        $prev = $null
        foreach ($c in $parent.Children) { if ($c -eq $Box) { break }; $prev = $c }
        if ($null -ne $prev -and (& $isTitle $prev)) { return $prev }
    }
    return $null
}

function Set-ConnectionTextTheme {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window font properties only.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'IsDark', Justification='Kept so every theme helper takes the same arguments; fonts do not depend on the theme.')]
    param($Window, [bool]$IsDark)
    if ($null -eq $Window -or -not $Window.PSObject.Methods['FindName']) { return }
    foreach ($name in $script:ConnectionBoxNames) {
        $box = $null
        try { $box = $Window.FindName($name) } catch { $box = $null }
        if ($null -eq $box) { continue }
        $title = Find-FieldTitle -Box $box
        if ($null -eq $title) { continue }
        $title.FontSize   = [Math]::Max([double]$title.FontSize, $script:FieldTitleFontSize)
        $title.FontWeight = [System.Windows.FontWeights]::Bold
    }
}

# Footer. One shared style for all footer text in every app, in light and dark:
# the same font family, size, weight, style and decoration. A theme changes
# colors only, through the MahApps text brush. The footer shows the status text
# on the left and the site connection on the right: "Site MCM [middle dot] cm01.contoso.com".
# The connection is read-only text. A click may open Options at the connection fields.
$script:FooterSiteName = 'txtFooterSite'

function Get-SuiteFooterStyle {
    [CmdletBinding()]
    param()
    [pscustomobject]@{
        FontFamily     = 'Segoe UI'
        FontSize       = 11.0
        FontWeight     = 'Normal'
        FontStyle      = 'Normal'
        TextDecoration = 'None'
        Foreground     = 'MahApps.Brushes.Text'
    }
}

function Format-SuiteFooterSite {
    [CmdletBinding()]
    [OutputType([string])]
    param([string]$SiteCode, [string]$SiteServer)
    $code = ([string]$SiteCode).Trim()
    $server = ([string]$SiteServer).Trim()
    $sep = [string][char]0x00B7
    if (-not $code -and -not $server) { return 'Site not set' }
    if (-not $code) { return ('Site not set {0} {1}' -f $sep, $server) }
    if (-not $server) { return ('Site {0} {1} server not set' -f $code, $sep) }
    return ('Site {0} {1} {2}' -f $code, $sep, $server)
}

function Set-SuiteFooterFont {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window font properties only.')]
    param($Element)
    if ($null -eq $Element) { return }
    $s = Get-SuiteFooterStyle
    $Element.FontFamily = New-Object System.Windows.Media.FontFamily($s.FontFamily)
    $Element.FontSize   = [double]$s.FontSize
    $Element.FontWeight = [System.Windows.FontWeights]::($s.FontWeight)
    $Element.FontStyle  = [System.Windows.FontStyles]::($s.FontStyle)
    if ($Element -is [System.Windows.Controls.TextBlock]) {
        $Element.TextDecorations = $null
        $Element.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
    }
    $Element.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $s.Foreground)
}

# Puts the site connection text at the right end of the status bar and gives the
# status text and the connection text the same footer style. The status bar is
# the Border that holds the status TextBlock. Call it once after the window loads.
function Initialize-SuiteFooter {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Window,
        [string]$StatusName = 'txtStatus',
        [scriptblock]$OnOpenOptions
    )
    $status = $Window.FindName($StatusName)
    if ($null -eq $status) { return $null }
    Set-SuiteFooterFont $status
    $existing = $Window.FindName($script:FooterSiteName)
    if ($null -ne $existing) { Set-SuiteFooterFont $existing; return $existing }
    $bar = $status.Parent
    $isBorder = ($bar -is [System.Windows.Controls.Border])
    $isDock = ($bar -is [System.Windows.Controls.DockPanel])
    if (-not $isBorder -and -not $isDock) {
        $kind = if ($bar) { $bar.GetType().Name } else { 'nothing' }
        throw ('Initialize-SuiteFooter: the status text must sit in a Border or a DockPanel, not in {0}.' -f $kind)
    }

    $site = New-Object System.Windows.Controls.TextBlock
    $site.Text = (Format-SuiteFooterSite -SiteCode '' -SiteServer '')
    $site.Margin = [System.Windows.Thickness]::new(12, 0, 0, 0)
    $site.VerticalAlignment = 'Center'
    $site.HorizontalAlignment = 'Right'
    $site.ToolTip = 'Site code and site server. Open Options to change them.'
    [System.Windows.Automation.AutomationProperties]::SetName($site, 'Site Connection')
    if ($OnOpenOptions) {
        $handler = $OnOpenOptions
        $open = {
            try { & $handler } catch { Write-Verbose ('The footer click failed: {0}' -f $_.Exception.Message) }
        }.GetNewClosure()
        $site.Cursor = [System.Windows.Input.Cursors]::Hand
        $site.Focusable = $true
        $site.Add_MouseLeftButtonUp({ & $open }.GetNewClosure())
        $site.Add_KeyUp({ param($sender, $e) if ($e.Key -eq 'Enter' -or $e.Key -eq 'Space') { & $open } }.GetNewClosure())
    }

    if ($isDock) {
        [System.Windows.Controls.DockPanel]::SetDock($site, [System.Windows.Controls.Dock]::Right)
        $bar.Children.Insert($bar.Children.IndexOf($status), $site)
    }
    else {
        $grid = New-Object System.Windows.Controls.Grid
        $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star)
        $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = [System.Windows.GridLength]::Auto
        [void]$grid.ColumnDefinitions.Add($c0); [void]$grid.ColumnDefinitions.Add($c1)
        $bar.Child = $null
        [void]$grid.Children.Add($status)
        [System.Windows.Controls.Grid]::SetColumn($site, 1)
        [void]$grid.Children.Add($site)
        $bar.Child = $grid
    }
    $site.Name = $script:FooterSiteName
    try { $Window.RegisterName($script:FooterSiteName, $site) }
    catch { Write-Verbose ('The footer name was not registered: {0}' -f $_.Exception.Message) }
    $status.VerticalAlignment = 'Center'
    Set-SuiteFooterFont $site
    return $site
}

function Update-SuiteFooter {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window text only.')]
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [string]$SiteCode, [string]$SiteServer)
    $site = $Window.FindName($script:FooterSiteName)
    if ($null -eq $site) { return }
    $base = Format-SuiteFooterSite -SiteCode $SiteCode -SiteServer $SiteServer
    $note = ''
    if ($site.Tag -is [hashtable] -and $site.Tag['Note']) { $note = [string]$site.Tag['Note'] }
    $site.Tag = @{ Base = $base; Note = $note }
    if ($note) { $site.Text = ('{0} {1} {2}' -f $base, [string][char]0x00B7, $note) } else { $site.Text = $base }
}

# Implicit styles that every suite window takes in both themes. A text box and a combo box show a Gray2 border: the
# MahApps light border (#CCCCCC) is 1.6:1 on white and a border needs 3:1 (Gray2 is 4.0:1 light, 3.8:1 dark). A column
# header in a disabled grid shows the gray text of the other disabled controls. The styles are built in code from the
# MahApps styles of the window, once per window. A window that has an implicit style of its own for the type keeps it.
# True when the dictionary, or a dictionary merged into it that does not come from MahApps or ControlzEx, holds the key.
function Test-SuiteOwnResource {
    param($Dictionary, $Key)
    if ($null -eq $Dictionary) { return $false }
    if (@($Dictionary.Keys) -contains $Key) { return $true }
    foreach ($m in $Dictionary.MergedDictionaries) {
        $src = [string]$m.Source
        if ($src -match 'MahApps\.Metro|ControlzEx') { continue }
        if (Test-SuiteOwnResource -Dictionary $m -Key $Key) { return $true }
    }
    return $false
}

function Add-SuiteImplicitStyle {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Adds styles to the resources of one window only.')]
    param($Window)
    if ($null -eq $Window -or $Window -isnot [System.Windows.FrameworkElement]) { return }
    $ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"'
    # A dynamic resource reference needs the XAML reader: a setter made in code would keep the markup extension as its value.
    $defs = @(
        @{ Type = [System.Windows.Controls.TextBox]; Base = 'MahApps.Styles.TextBox'; Xaml = "<Style $ns TargetType=`"TextBox`"><Setter Property=`"BorderBrush`" Value=`"{DynamicResource MahApps.Brushes.Gray2}`"/></Style>" }
        @{ Type = [System.Windows.Controls.ComboBox]; Base = 'MahApps.Styles.ComboBox'; Xaml = "<Style $ns TargetType=`"ComboBox`"><Setter Property=`"BorderBrush`" Value=`"{DynamicResource MahApps.Brushes.Gray2}`"/></Style>" }
        @{ Type = [System.Windows.Controls.Primitives.DataGridColumnHeader]; Base = 'MahApps.Styles.DataGridColumnHeader'; Xaml = "<Style $ns TargetType=`"DataGridColumnHeader`"><Style.Triggers><Trigger Property=`"IsEnabled`" Value=`"False`"><Setter Property=`"Foreground`" Value=`"{DynamicResource MahApps.Brushes.Gray.MouseOver}`"/></Trigger></Style.Triggers></Style>" }
    )
    foreach ($d in $defs) {
        # A window that has an implicit style of its own for the type, in its dictionary or in a merged one that does not
        # come from MahApps, keeps it.
        if (Test-SuiteOwnResource -Dictionary $Window.Resources -Key $d.Type) { continue }
        $base = $Window.TryFindResource($d.Base)
        if ($base -isnot [System.Windows.Style]) { continue }
        $style = [System.Windows.Markup.XamlReader]::Parse($d.Xaml)
        $style.BasedOn = $base
        $Window.Resources.Add($d.Type, $style)
    }
}

function Update-SidebarButtonTheme {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only.')]
    param(
        [Nullable[bool]]$IsDark,
        [string]$ActiveView
    )
    $ctx = Get-SuiteThemeContext
    if ($null -eq $IsDark) { $IsDark = [bool](& $ctx.IsDarkGetter) }
    if (-not $ActiveView -and $ctx.ActiveViewGetter) { $ActiveView = [string](& $ctx.ActiveViewGetter) }
    $b = $ctx.Brushes
    $thickness = [System.Windows.Thickness]::new(1)

    if ($ctx.ActiveMode -eq 'Border') {
        # Active-state visual is BorderBrush color only; thickness stays 1px.
        $bg           = if ($IsDark) { $b.DarkButtonBg }     else { $b.LightWfBg }
        $border       = if ($IsDark) { $b.DarkButtonBorder } else { $b.LightWfBorder }
        $activeBorder = if ($IsDark) { $b.DarkActiveBorder } else { $b.LightActiveBorder }
        foreach ($v in $ctx.ViewButtons) {
            if (-not $v.Button) { continue }
            $v.Button.Background      = $bg
            $v.Button.BorderBrush     = if ($v.Name -eq $ActiveView) { $activeBorder } else { $border }
            $v.Button.BorderThickness = $thickness
            Set-ThemeForeground -Control $v.Button -IsDark $IsDark -OnBlue $b.OnBlue
        }
        $idleBg = $bg
    }
    else {
        $idleBg   = if ($IsDark) { $b.DarkButtonBg }     else { $b.LightWfBg }
        $activeBg = if ($IsDark) { $b.DarkActiveBg }     else { $b.LightActiveBg }
        $border   = if ($IsDark) { $b.DarkButtonBorder } else { $b.LightWfBorder }
        foreach ($v in $ctx.ViewButtons) {
            if (-not $v.Button) { continue }
            $isActive = ($v.Name -eq $ActiveView)
            $v.Button.Background      = if ($isActive) { $activeBg } else { $idleBg }
            $v.Button.BorderBrush     = $border
            $v.Button.BorderThickness = $thickness
            Set-ThemeForeground -Control $v.Button -IsDark $IsDark -OnBlue $b.OnBlue
        }
    }
    if ($ctx.OptionsButton) {
        $ctx.OptionsButton.Background      = $idleBg
        $ctx.OptionsButton.BorderBrush     = $border
        $ctx.OptionsButton.BorderThickness = $thickness
        Set-ThemeForeground -Control $ctx.OptionsButton -IsDark $IsDark -OnBlue $b.OnBlue
    }
    if ($ctx.LogLabel) {
        $ctx.LogLabel.Foreground = if ($IsDark) { $b.LogLabelDark } else { $b.LogLabelLight }
    }
    Add-SuiteImplicitStyle -Window $ctx.Window
    Set-ConnectionTextTheme -Window $ctx.Window -IsDark $IsDark
}

function Set-ButtonTheme {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates in-window brush properties only.')]
    param([Nullable[bool]]$IsDark)
    $ctx = Get-SuiteThemeContext
    if ($null -eq $IsDark) { $IsDark = [bool](& $ctx.IsDarkGetter) }
    $b = $ctx.Brushes
    if ($IsDark) {
        foreach ($btn in @($ctx.WorkflowButtons)) { $btn.Background = $b.DarkButtonBg; $btn.BorderBrush = $b.DarkButtonBorder; Set-ThemeForeground -Control $btn -IsDark $true -OnBlue $b.OnBlue }
        foreach ($btn in @($ctx.OptionsButtons))  { $btn.Background = $b.DarkButtonBg; $btn.BorderBrush = $b.DarkButtonBorder; Set-ThemeForeground -Control $btn -IsDark $true -OnBlue $b.OnBlue }
        if ($ctx.LogLabel) { $ctx.LogLabel.Foreground = $b.LogLabelDark }
    }
    else {
        foreach ($btn in @($ctx.WorkflowButtons)) { $btn.Background = $b.LightWfBg;  $btn.BorderBrush = $b.LightWfBorder; Set-ThemeForeground -Control $btn -IsDark $false -OnBlue $b.OnBlue }
        foreach ($btn in @($ctx.OptionsButtons))  { $btn.Background = $b.LightOptBg; $btn.BorderBrush = $b.LightOptBorder; Set-ThemeForeground -Control $btn -IsDark $false -OnBlue $b.OnBlue }
        if ($ctx.LogLabel) { $ctx.LogLabel.Foreground = $b.LogLabelLight }
    }
    Add-SuiteImplicitStyle -Window $ctx.Window
    Set-ConnectionTextTheme -Window $ctx.Window -IsDark $IsDark
}

function Set-DialogTheme {
    param(
        [Parameter(Mandatory)][System.Windows.Window]$Dialog,
        [Nullable[bool]]$IsDark
    )
    $ctx = Get-SuiteThemeContext
    if ($null -eq $IsDark) { $IsDark = [bool](& $ctx.IsDarkGetter) }
    Add-SuiteImplicitStyle -Window $Dialog
    if ($IsDark) {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($Dialog, 'Dark.Steel')
        $Dialog.NonActiveWindowTitleBrush = $ctx.Brushes.DarkTitleBarInactive
    }
    else {
        [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($Dialog, 'Light.Blue')
        $Dialog.WindowTitleBrush          = $ctx.Brushes.TitleBarActive
        $Dialog.NonActiveWindowTitleBrush = $ctx.Brushes.TitleBarInactive
    }
    Register-SuiteTitleForeground -Window $Dialog -IsDark $IsDark
    Set-SuiteAccentButtonResource -Window $Dialog -IsDark $IsDark
}

# =============================================================================
# Themed dialogs
# =============================================================================
$script:ThemedMessageResult = $null

function Show-ThemedMessage {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Shows a modal MetroWindow and returns the chosen string; mutates no external state.')]
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('OK','OKCancel','YesNo')][string]$Buttons = 'OK',
        [ValidateSet('None','Info','Warn','Warning','Error','Question')][string]$Icon = 'None'
    )

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Message"
    SizeToContent="Height"
    Width="460" MinHeight="160"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    ResizeMode="NoResize"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!-- The one button style of the dialog, the same as ThemedButtonStyle of the apps: the neutral template, the theme
                 text color, no color literal. Every dialog button takes it or a style that is based on it. -->
            <Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.ThemeForeground}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="HorizontalContentAlignment" Value="Center"/>
                <Setter Property="VerticalContentAlignment" Value="Center"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="20,18,20,14">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="Auto"/>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="txtIcon" Grid.Row="0" Grid.Column="0" FontSize="20" VerticalAlignment="Top" Margin="0,0,14,0"/>
        <TextBlock x:Name="txtMsg"  Grid.Row="0" Grid.Column="1" FontSize="13" TextWrapping="Wrap" VerticalAlignment="Center"/>
        <StackPanel Grid.Row="1" Grid.Column="0" Grid.ColumnSpan="2" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,18,0,0">
            <Button x:Name="btnPrimary"   ToolTip="Confirm and close this dialog." IsDefault="True" Style="{StaticResource DialogAccentButton}"/>
            <Button x:Name="btnSecondary" ToolTip="Close this dialog without the main action." IsCancel="True" Visibility="Collapsed" Margin="0" Style="{StaticResource DialogButton}"/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@

    [xml]$xml = $dlgXaml
    $xmlReader = New-Object System.Xml.XmlNodeReader $xml
    $dlg = [System.Windows.Markup.XamlReader]::Load($xmlReader)
    Install-TitleBarDragFallback -Window $dlg

    $theme = [ControlzEx.Theming.ThemeManager]::Current.DetectTheme($Owner)
    if ($theme) { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($dlg, $theme) }
    $dlg.Owner = $Owner
    # Inactive brushes copy from the owner's own inactive properties; copying
    # the active ones renders the wrong title bar whenever the dialog loses
    # focus while the owner is in a different active/inactive state.
    try {
        $dlg.WindowTitleBrush          = $Owner.WindowTitleBrush
        $dlg.NonActiveWindowTitleBrush = $Owner.NonActiveWindowTitleBrush
        $dlg.GlowBrush                 = $Owner.GlowBrush
        $dlg.NonActiveGlowBrush        = $Owner.NonActiveGlowBrush
    } catch { $null = $_ }
    # The caption text of the window state and the button templates of the dialog styles (safe before the theme is initialized).
    try { Register-SuiteTitleForeground -Window $dlg; Set-SuiteAccentButtonResource -Window $dlg } catch { $null = $_ }

    $dlg.Title   = $Title
    $txtIcon     = $dlg.FindName('txtIcon')
    $txtMsg      = $dlg.FindName('txtMsg')
    $btn1        = $dlg.FindName('btnPrimary')
    $btn2        = $dlg.FindName('btnSecondary')
    $txtMsg.Text = $Message

    # Glyph-only state (no red/green); inherits ThemeForeground for AAA
    # contrast on both themes.
    $glyph = switch ($Icon) {
        'Info'     { [char]0x2139 }
        'Warn'     { [char]0x26A0 }
        'Warning'  { [char]0x26A0 }
        'Error'    { [char]0x2716 }
        'Question' { [char]0x003F }
        default    { '' }
    }
    $txtIcon.Text = [string]$glyph

    switch ($Buttons) {
        'OK' {
            $btn1.Content = 'OK'
            $btn2.Visibility = [System.Windows.Visibility]::Collapsed
        }
        'OKCancel' {
            $btn1.Content = 'OK'
            $btn2.Content = 'Cancel'
            $btn2.Visibility = [System.Windows.Visibility]::Visible
        }
        'YesNo' {
            $btn1.Content = 'Yes'
            $btn2.Content = 'No'
            $btn2.Visibility = [System.Windows.Visibility]::Visible
        }
    }

    $script:ThemedMessageResult = switch ($Buttons) { 'YesNo' { 'No' } default { 'Cancel' } }

    # A collapsed IsCancel button never registers its access key, so Escape
    # is dead on OK-only dialogs without this handler.
    $dlg.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq [System.Windows.Input.Key]::Escape) {
            $e.Handled = $true
            $s.Close()
        }
    })

    # No GetNewClosure -- Show-ThemedMessage is still on the stack blocked on
    # ShowDialog, so $script: writes to $ThemedMessageResult reach this
    # module's script scope naturally. GetNewClosure would silently drop them.
    $btn1.Add_Click({
        $script:ThemedMessageResult = switch ($Buttons) { 'YesNo' { 'Yes' } default { 'OK' } }
        $dlg.Close()
    })
    $btn2.Add_Click({
        $script:ThemedMessageResult = switch ($Buttons) { 'YesNo' { 'No' } default { 'Cancel' } }
        $dlg.Close()
    })

    [void]$dlg.ShowDialog()
    return $script:ThemedMessageResult
}

function Show-ConfirmDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string]$Message,
        [Parameter(Mandatory)]$Owner
    )
    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="" Width="480" SizeToContent="Height" MinWidth="380"
    WindowStartupLocation="CenterOwner" TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1" ResizeMode="NoResize" ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!-- The one button style of the dialog, the same as ThemedButtonStyle of the apps: the neutral template, the theme
                 text color, no color literal. Every dialog button takes it or a style that is based on it. -->
            <Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.ThemeForeground}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="HorizontalContentAlignment" Value="Center"/>
                <Setter Property="VerticalContentAlignment" Value="Center"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="txtMsg" Grid.Row="0" TextWrapping="Wrap" FontSize="13" Margin="0,8,0,16"/>
        <StackPanel Grid.Row="1" Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="btnYes" ToolTip="Confirm the action and close the dialog." Content="Yes" Style="{StaticResource DialogAccentButton}" IsDefault="True"/>
            <Button x:Name="btnNo"  ToolTip="Do not confirm and close the dialog." Content="No"  Style="{StaticResource DialogButton}"        IsCancel="True"/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $Owner
    $dlg.Title = $Title
    Install-TitleBarDragFallback -Window $dlg
    # Owner-driven theming, same as Show-ThemedMessage: this dialog stays
    # safe to call before Initialize-SuiteTheme has run.
    $theme = [ControlzEx.Theming.ThemeManager]::Current.DetectTheme($Owner)
    if ($theme) { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($dlg, $theme) }
    try {
        $dlg.WindowTitleBrush          = $Owner.WindowTitleBrush
        $dlg.NonActiveWindowTitleBrush = $Owner.NonActiveWindowTitleBrush
        $dlg.GlowBrush                 = $Owner.GlowBrush
        $dlg.NonActiveGlowBrush        = $Owner.NonActiveGlowBrush
    } catch { $null = $_ }
    # The caption text of the window state and the button templates of the dialog styles (safe before the theme is initialized).
    try { Register-SuiteTitleForeground -Window $dlg; Set-SuiteAccentButtonResource -Window $dlg } catch { $null = $_ }
    $dlg.FindName('txtMsg').Text = $Message
    $dlg.FindName('btnYes').Add_Click({ $dlg.DialogResult = $true;  $dlg.Close() })
    $dlg.FindName('btnNo').Add_Click({  $dlg.DialogResult = $false; $dlg.Close() })
    return [bool]$dlg.ShowDialog()
}


# =============================================================================
# Background work: runspace lifecycle helpers
# =============================================================================
# Explicit-argument by design: the shells keep their own $script:Bg* state
# (their scan/refresh wiring reads it directly, 30-80 sites per shell);
# only the lifecycle logic lives here.

function New-SuiteBgRunspace {
    <#
    .SYNOPSIS
        Creates and opens the STA background runspace, pre-importing the
        tool module and attaching its logging.
    #>
    param(
        [Parameter(Mandatory)][string]$ModulePath,
        [string]$LogPath
    )
    # The new runspace reads PSModulePath from the process environment.
    [void](Repair-WindowsPowerShellModulePath)
    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $initPS = [powershell]::Create()
    $initPS.Runspace = $rs
    [void]$initPS.AddScript({
        param($ModulePath, $LogPath)
        Import-Module -Name $ModulePath -Force -DisableNameChecking
        if ($LogPath) { Initialize-Logging -LogPath $LogPath -Attach }
    }).AddArgument($ModulePath).AddArgument($LogPath)
    [void]$initPS.Invoke()
    # A failed bootstrap (bad module path, import error) otherwise surfaces
    # much later as an unrelated "term not recognized" from the first
    # background operation; name the real cause here and hand back nothing
    # rather than a runspace whose every operation would fail.
    if ($initPS.HadErrors) {
        $messages = @($initPS.Streams.Error | ForEach-Object { $_.ToString() } | Select-Object -Unique)
        $detail = if ($messages.Count -gt 0) { $messages -join '; ' } else { 'Unknown initialization error' }
        Write-Log ("Background runspace initialization failed (module: {0}): {1}" -f $ModulePath, $detail) -Level ERROR
        $initPS.Dispose()
        try { $rs.Close() } catch { $null = $_ }
        try { $rs.Dispose() } catch { $null = $_ }
        throw "Background runspace initialization failed for '$ModulePath': $detail"
    }
    $initPS.Dispose()
    return $rs
}

function Stop-SuiteBgWork {
    <#
    .SYNOPSIS
        Non-blocking teardown of an in-flight background pipeline.

    .DESCRIPTION
        BeginStop, not Stop: a synchronous Stop() blocks the UI thread for
        as long as the pipeline is stuck inside a CM/CIM call against an
        unresponsive provider. The stopping pipeline is parked in the
        graveyard and reaped on a later pass once it has stopped.
        Returns the surviving graveyard; wrap the result in @() at the
        call site (an emptied graveyard returns nothing).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing.')]
    param(
        $PowerShell,
        $Timer,
        [array]$Graveyard = @(),
        $Handle,
        [switch]$Discard
    )
    # -Handle is the object of Start-SuiteBgWork. With -Discard the cancel flag is set (the worker stops before its next
    # read), no more item or completion callback runs, and the pipeline is stopped without blocking the UI thread.
    if ($Handle) {
        $Handle.Discarded = [bool]$Discard
        try { $Handle.State['Cancel'] = $true } catch { $null = $_ }
        try { $Handle.State['Queue'].Clear() } catch { $null = $_ }
        if (-not $PowerShell) { $PowerShell = $Handle.PowerShell }
        if (-not $Timer) { $Timer = $Handle.Timer }
    }
    if ($Timer) { try { $Timer.Stop() } catch { $null = $_ } }
    $yard = @($Graveyard)
    if ($PowerShell) {
        $never = $false
        try { $never = ([string]$PowerShell.InvocationStateInfo.State -eq 'NotStarted') } catch { $null = $_ }
        if ($never) {
            # A pipeline that never began has nothing to stop: it is disposed at once and never parked.
            try { $PowerShell.Dispose() } catch { $null = $_ }
        }
        else {
            try { [void]$PowerShell.BeginStop($null, $null) } catch { $null = $_ }
            $yard += ,$PowerShell
        }
    }
    $kept = @($yard | Where-Object {
        # NotStarted: a pipeline that never began can be disposed at once.
        if ($_.InvocationStateInfo.State -in @('Stopped', 'Completed', 'Failed', 'NotStarted')) {
            try { $_.Dispose() } catch { $null = $_ }
            $false
        }
        else { $true }
    })
    return $kept
}

function Close-SuiteBgRunspace {
    <#
    .SYNOPSIS
        Closes the background runspace. Does not wait for the close to finish.

    .DESCRIPTION
        Close() runs on a thread pool thread: on the UI thread it waits for a still-stopping pipeline and freezes
        shutdown for as long as that pipeline is stuck. Do not use CloseAsync(). It does not end the thread of a
        ReuseThread runspace, which only Close() and Dispose() end. In PowerShell 7 that foreground thread keeps the
        process alive after the script ends, and a later runspace pool timer (15 minutes) can then crash it.

        The function waits at most 2 seconds for the runspace to leave Opened. Close() leaves that state before it waits for
        a pipeline, so the function returns with a state other than Opened and a caller that reuses an Opened runspace
        does not take it. When the thread pool starts the close later than 2 seconds, the function returns while the state
        is still Opened.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Tears down ephemeral runspace plumbing.')]
    param($Runspace)
    if (-not $Runspace) { return }
    try {
        # A delegate and not a script block: a thread pool thread has no runspace to run one. The task keeps an exception.
        $close = [System.Delegate]::CreateDelegate([System.Action], $Runspace, 'Close')
        [void][System.Threading.Tasks.Task]::Run([System.Action]$close)
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        while ($Runspace.RunspaceStateInfo.State -eq 'Opened' -and $clock.ElapsedMilliseconds -lt 2000) { [System.Threading.Thread]::Sleep(5) }
    }
    catch { $null = $_ }
}

# =============================================================================
# Loading robustness (Q-47): retry, member chunks, background work with cancel
# =============================================================================

function Test-SuiteTransientFault {
    <#
    .SYNOPSIS
        True when an error looks like a network or provider hiccup that a retry can cure.
    .DESCRIPTION
        Timeouts, a lost connection, an unreachable RPC server or WinRM endpoint count.
        A bad query, a missing object, denied access and a cancel do not.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$ErrorRecord)
    $ex = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    $text = ''
    for ($e = $ex; $e; $e = $e.InnerException) { $text += ' ' + $e.GetType().Name + ' ' + $e.Message }
    if ($text -match 'OperationCanceled|PipelineStopped') { return $false }
    return [bool]($text -match '(?i)timed? ?out|timeout|RPC server|0x800706B[AE]|0x80041032|0x800704C[0-9A-F]|temporarily|unavailable|connection (was )?(closed|reset|lost|forcibly|refused)|network (path|name|error)|WinRM cannot|cannot connect|transport|socket|name could not be resolved|server too busy|too many requests|The specified network|provider load failure|shutting down|quota violation|0x80041013|0x80041033|0x8004106C')
}

function Invoke-SuiteCMRead {
    <#
    .SYNOPSIS
        Runs a Configuration Manager read and retries it for transient faults only.
    .DESCRIPTION
        Up to MaxAttempts attempts, with DelaySeconds between them (2 s, then 6 s). Each failed attempt is logged.
        A fault that is not transient is not retried. When the attempts are used up, the error is thrown, or, when
        -Notes is given, one note is added to it and Default is returned, so that the rest of a load still shows.
        -Cancel is a hashtable with a Cancel key: when the key is true, the call stops with an OperationCanceledException.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Runs a read only; changes nothing.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [string]$Description = 'Configuration Manager read',
        [int]$MaxAttempts = 3,
        [int[]]$DelaySeconds = @(2, 6),
        [scriptblock]$IsTransient = { param($er) Test-SuiteTransientFault -ErrorRecord $er },
        [System.Collections.IDictionary]$Cancel,
        [System.Collections.IList]$Notes,
        $Default = $null
    )
    for ($attempt = 1; ; $attempt++) {
        if ($Cancel -and $Cancel['Cancel']) { throw (New-Object System.OperationCanceledException("$Description was cancelled.")) }
        try {
            $result = & $ScriptBlock
            return $result
        }
        catch {
            $err = $_
            if ($err.Exception -is [System.OperationCanceledException]) { throw }
            $transient = [bool](& $IsTransient $err)
            if ($transient -and $attempt -lt $MaxAttempts) {
                $delay = if ($DelaySeconds.Count -gt 0) { $DelaySeconds[[Math]::Min($attempt - 1, $DelaySeconds.Count - 1)] } else { 0 }
                Write-Log ("{0}: attempt {1} of {2} failed ({3}); trying again in {4} s." -f $Description, $attempt, $MaxAttempts, $err.Exception.Message, $delay) -Level WARN
                $until = (Get-Date).AddSeconds($delay)
                while ((Get-Date) -lt $until) {
                    if ($Cancel -and $Cancel['Cancel']) { throw (New-Object System.OperationCanceledException("$Description was cancelled.")) }
                    Start-Sleep -Milliseconds 200
                }
                continue
            }
            $message = '{0} failed after {1} attempt(s): {2}' -f $Description, $attempt, $err.Exception.Message
            Write-Log $message -Level WARN
            if ($null -ne $Notes) { [void]$Notes.Add($message); return $Default }
            throw
        }
    }
}

function Get-SuiteCMWqlReader {
    # The default reader of the member helpers: one WQL query against the SMS Provider of the connected site.
    [CmdletBinding()]
    param([string]$ComputerName, [string]$Namespace, [int]$TimeoutSeconds = 120)
    if (-not $ComputerName -or -not $Namespace) {
        $info = Get-CMConnectionInfo
        if (-not $info) { throw 'Not connected to a site: give -ComputerName and -Namespace, or connect first.' }
        if (-not $ComputerName) { $ComputerName = $info.SMSProvider }
        if (-not $Namespace) { $Namespace = 'root\sms\site_' + $info.SiteCode }
    }
    # On the provider computer itself (localhost or .) the read goes without -ComputerName, so no remote logon is needed.
    if ($ComputerName -in 'localhost', '.') {
        return { param($Query) Get-CimInstance -Namespace $Namespace -Query $Query -OperationTimeoutSec $TimeoutSeconds -ErrorAction Stop }.GetNewClosure()
    }
    return { param($Query) Get-CimInstance -ComputerName $ComputerName -Namespace $Namespace -Query $Query -OperationTimeoutSec $TimeoutSeconds -ErrorAction Stop }.GetNewClosure()
}

function Test-SuiteCollectionId {
    param([string]$CollectionId)
    return [bool]($CollectionId -match '^[A-Za-z0-9]{8}$')
}

function Get-SuiteCollectionMemberPlan {
    <#
    .SYNOPSIS
        Reads only the ResourceIDs of a collection and cuts them into ResourceID ranges of ChunkSize members each.
    .DESCRIPTION
        One light read (one column) gives the exact boundaries, so each range returns ChunkSize rows whatever the
        spread of the IDs is. Returns Total and Ranges (From, To, Count).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [int]$ChunkSize = 2000,
        [scriptblock]$Reader
    )
    if (-not (Test-SuiteCollectionId $CollectionId)) { throw "Not a collection ID: '$CollectionId'." }
    if ($ChunkSize -lt 1) { throw 'ChunkSize must be at least 1.' }
    if (-not $Reader) { $Reader = Get-SuiteCMWqlReader }
    $rows = @(& $Reader ('SELECT ResourceID FROM SMS_CM_RES_COLL_{0}' -f $CollectionId))
    $ids = New-Object 'long[]' $rows.Count
    for ($i = 0; $i -lt $rows.Count; $i++) { $ids[$i] = [long]$rows[$i].ResourceID }
    [Array]::Sort($ids)
    $ranges = New-Object System.Collections.Generic.List[object]
    for ($start = 0; $start -lt $ids.Length; $start += $ChunkSize) {
        $end = [Math]::Min($start + $ChunkSize, $ids.Length) - 1
        $ranges.Add([pscustomobject]@{ From = $ids[$start]; To = $ids[$end]; Count = ($end - $start + 1) })
    }
    return [pscustomobject]@{ CollectionId = $CollectionId; Total = $ids.Length; Ranges = $ranges.ToArray() }
}

function Get-SuiteCollectionMemberChunk {
    <#
    .SYNOPSIS
        Reads the members of one ResourceID range of a collection, with only the columns that the grids show.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$CollectionId,
        [Parameter(Mandatory)][long]$FromResourceId,
        [Parameter(Mandatory)][long]$ToResourceId,
        [scriptblock]$Reader
    )
    if (-not (Test-SuiteCollectionId $CollectionId)) { throw "Not a collection ID: '$CollectionId'." }
    if (-not $Reader) { $Reader = Get-SuiteCMWqlReader }
    $query = 'SELECT ResourceID, Name, Domain, IsClient, IsActive FROM SMS_CM_RES_COLL_{0} WHERE ResourceID >= {1} AND ResourceID <= {2}' -f $CollectionId, $FromResourceId, $ToResourceId
    foreach ($m in @(& $Reader $query)) {
        [pscustomobject]@{ Name = $m.Name; ResourceID = $m.ResourceID; Domain = $m.Domain; IsClient = $m.IsClient; IsActive = $m.IsActive }
    }
}

function Read-SuiteCollectionMember {
    <#
    .SYNOPSIS
        Worker for a member load. Runs in the background runspace and fills State.Queue with one array per chunk.
    .DESCRIPTION
        State is the hashtable of Start-SuiteBgWork (Queue, Cancel, Notes, Progress). Every read goes through
        Invoke-SuiteCMRead: a transient fault is retried; a chunk that still fails adds one note and the load goes on
        with the next chunk, so the grid keeps the partial data. The cancel flag is read before every chunk.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Collections.IDictionary]$State,
        [Parameter(Mandatory)][string]$CollectionId,
        [int]$ChunkSize = 2000,
        [scriptblock]$Reader,
        [int[]]$DelaySeconds = @(2, 6),
        [string]$ComputerName,
        [string]$Namespace
    )
    # A fresh background runspace has no connection record: the shell passes the provider and the namespace.
    if (-not $Reader) { $Reader = Get-SuiteCMWqlReader -ComputerName $ComputerName -Namespace $Namespace }
    $plan = Invoke-SuiteCMRead -Description "Member IDs of $CollectionId" -Cancel $State -DelaySeconds $DelaySeconds -ScriptBlock {
        Get-SuiteCollectionMemberPlan -CollectionId $CollectionId -ChunkSize $ChunkSize -Reader $Reader
    }
    $State['Total'] = $plan.Total
    $loaded = 0
    foreach ($range in $plan.Ranges) {
        if ($State['Cancel']) { throw (New-Object System.OperationCanceledException("The member load of $CollectionId was cancelled.")) }
        $rows = @(Invoke-SuiteCMRead -Description ("Members {0}-{1} of {2}" -f $range.From, $range.To, $CollectionId) -Cancel $State -DelaySeconds $DelaySeconds -Notes $State['Notes'] -Default @() -ScriptBlock {
                Get-SuiteCollectionMemberChunk -CollectionId $CollectionId -FromResourceId $range.From -ToResourceId $range.To -Reader $Reader
            })
        $loaded += $rows.Count
        $State['Loaded'] = $loaded
        $State['Progress'] = 'Loaded {0} of {1} members' -f $loaded, $plan.Total
        if ($rows.Count -gt 0) { $State['Queue'].Enqueue($rows) }
    }
}

function Start-SuiteBgWork {
    <#
    .SYNOPSIS
        Runs a script in the background runspace and hands its output to the UI thread in pieces.
    .DESCRIPTION
        ScriptBlock gets the shared State hashtable first, then ArgumentList. It runs in the runspace, so it cannot use
        variables of the caller (it is passed as text). State has Queue (items for OnItem), Notes, Progress, Cancel,
        Done and Error. A timer on the UI thread calls Receive-SuiteBgWork: OnItem runs for each queued item (at most
        MaxItemsPerTick per tick), OnDone runs once when the work has ended and the queue is empty. No Configuration
        Manager call runs on the UI thread. Stop it with Stop-SuiteBgWork -Handle $h -Discard.
        Pass -NoTimer to drive Receive-SuiteBgWork yourself (tests).
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Starts ephemeral background plumbing only.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Runspace,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [scriptblock]$OnItem,
        [scriptblock]$OnDone,
        [int]$IntervalMs = 100,
        [int]$MaxItemsPerTick = 4,
        [string]$InitialProgress = '',
        [switch]$NoTimer
    )
    $state = [hashtable]::Synchronized(@{
            Queue    = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue))
            Notes    = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
            Progress = $InitialProgress
            Cancel   = $false
            Done     = $false
            Error    = $null
            Gate     = New-Object object
            Total    = 0
            Loaded   = 0
        })
    $ps = [powershell]::Create()
    $ps.Runspace = $Runspace
    [void]$ps.AddScript({
            param($State, $ScriptText, $Arguments)
            try { & ([scriptblock]::Create($ScriptText)) $State @Arguments }
            catch { if ($_.Exception -isnot [System.OperationCanceledException]) { $State['Error'] = $_.Exception.Message } else { $State['Cancelled'] = $true } }
            finally { $State['Done'] = $true }
        }).AddArgument($state).AddArgument($ScriptBlock.ToString()).AddArgument($ArgumentList)
    $handle = [pscustomobject]@{
        State = $state; PowerShell = $ps; Async = $null; Timer = $null; OnItem = $OnItem; OnDone = $OnDone
        MaxItemsPerTick = $MaxItemsPerTick; Finished = $false; Discarded = $false
    }
    $handle.Async = $ps.BeginInvoke()
    if (-not $NoTimer) {
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds($IntervalMs)
        $timer.Tag = $handle
        $timer.Add_Tick({ Receive-SuiteBgWork -Handle $this.Tag })
        $handle.Timer = $timer
        $timer.Start()
    }
    return $handle
}

function Receive-SuiteBgWork {
    <#
    .SYNOPSIS
        One tick of a Start-SuiteBgWork handle: passes queued items to OnItem, and calls OnDone at the end.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Handle)
    if ($Handle.Finished -or $Handle.Discarded) { return $true }
    $state = $Handle.State
    $count = 0
    while ($count -lt $Handle.MaxItemsPerTick -and $state['Queue'].Count -gt 0 -and -not $Handle.Discarded) {
        $item = $state['Queue'].Dequeue()
        $count++
        if ($Handle.OnItem) { try { & $Handle.OnItem $item $state } catch { Write-Log ("Background work item failed: {0}" -f $_.Exception.Message) -Level WARN } }
    }
    if ($Handle.Discarded) { return $true }
    if ($state['Done'] -and $state['Queue'].Count -eq 0) {
        $Handle.Finished = $true
        if ($Handle.Timer) { try { $Handle.Timer.Stop() } catch { $null = $_ } }
        try { [void]$Handle.PowerShell.EndInvoke($Handle.Async) } catch { $null = $_ }
        # A non-terminating error (Write-Error, or a cmdlet under -ErrorAction Continue) does not reach the catch of the
        # worker and does not stop it. The worker policy is not changed: the work runs on, and the first error and the
        # count are kept here, so that the caller can report them with the result that was set before.
        try {
            $streamed = @($Handle.PowerShell.Streams.Error)
            $state['StreamErrorCount'] = $streamed.Count
            if ($streamed.Count -gt 0) { $state['StreamError'] = $streamed[0] }
        }
        catch { $null = $_ }
        try { $Handle.PowerShell.Dispose() } catch { $null = $_ }
        if ($Handle.OnDone) { try { & $Handle.OnDone $state } catch { Write-Log ("Background work completion failed: {0}" -f $_.Exception.Message) -Level WARN } }
        return $true
    }
    return $false
}

# =============================================================================
# Write actions off the UI thread: one modal progress dialog with Cancel
# =============================================================================
$script:SuiteUiWorkContext = $null
# Pipelines of abandoned read-only work: disposed on a later call, after they reach a terminal state (Stop-SuiteBgWork).
$script:SuiteUiWorkYard = @()

function Add-SuiteWorkItem {
    <#
    .SYNOPSIS
        Called in the background runspace: hands one item (for example a log line) to the UI thread.
    .DESCRIPTION
        A $null State is allowed, so that the same function runs in a test without a window.
    #>
    [CmdletBinding()]
    param($State, [Parameter(Mandatory)]$Item)
    if ($State -and $State['Queue']) { $State['Queue'].Enqueue($Item) }
}

function Test-SuiteWorkCancel {
    <#
    .SYNOPSIS
        True when the user selected Cancel. A worker reads it between two steps, never inside a write.
    #>
    [CmdletBinding()]
    param($State)
    return [bool]($State -and $State['Cancel'])
}

function Get-SuiteUiWorkScript {
    # The script that runs in the background runspace. It connects the runspace to the site (the CM drive and the
    # connection record exist per runspace), then runs the work of the caller.
    return {
        param($State, $SiteCode, $SMSProvider, $WorkText, $WorkArguments)
        # The error preference of the worker is not changed. A cmdlet that writes an error without throwing does not stop
        # the work: Receive-SuiteBgWork keeps the error and Invoke-SuiteUiWork reports it with the partial result.
        $gate = $State['Gate']
        if (-not $gate) { $gate = New-Object object }
        try {
            # A Cancel that came before the worker started needs no connection to the site.
            if ($State['Cancel']) { throw (New-Object System.OperationCanceledException('Cancelled before the connection.')) }
            # A blank provider is allowed: Connect-CMSite resolves it (SUITE_CM_PROVIDER or the drive).
            if ($SiteCode) {
                $info = Get-CMConnectionInfo
                # An open connection is reused only for the provider that Connect-CMSite takes now: the value of the call,
                # else SUITE_CM_PROVIDER. With neither, any provider of the site stays.
                $wanted = [string]$SMSProvider
                if ([string]::IsNullOrWhiteSpace($wanted)) { $wanted = ([string]$env:SUITE_CM_PROVIDER).Trim() }
                if ($info -and ($info.SiteCode -ne $SiteCode -or ($wanted -and $info.SMSProvider -ne $wanted))) { Disconnect-CMSite }
                # A worker of an earlier call can have left the site drive: a cached connection is reused only on that drive.
                $here = Get-Location
                $onSiteDrive = [bool]($here -and $here.Drive -and $here.Drive.Name -eq $SiteCode)
                # The drive decides the server of every cmdlet, whatever the connection record says.
                $served = [bool](-not $wanted -or ($onSiteDrive -and (Test-SuiteCMDriveProvider -Drive $here.Drive -Provider $wanted)))
                if (-not (Test-CMConnection) -or -not $onSiteDrive -or -not $served) {
                    $step = $State['Progress']
                    $State['Progress'] = "Connecting to site $SiteCode..."
                    # Nothing has changed on the site during the connection, so a Cancel in this phase drops the work at
                    # once (Request-SuiteUiWorkCancel). The phase flag and the Cancel flag are read under one lock, so that
                    # Cancel and the end of the connection cannot both win: when the UI thread has decided to drop the
                    # work (Dropped), the worker never goes on to the work, and when the connection has ended, the UI
                    # thread sees no phase and takes the write branch.
                    [System.Threading.Monitor]::Enter($gate)
                    try {
                        if ($State['Cancel']) { throw (New-Object System.OperationCanceledException('Cancelled before the connection.')) }
                        $State['Connecting'] = $true
                    }
                    finally { [System.Threading.Monitor]::Exit($gate) }
                    try {
                        # Named with its module: a tool module can export a Connect-CMSite of its own into this runspace.
                        if (-not (SuiteCommon\Connect-CMSite -SiteCode $SiteCode -SMSProvider $SMSProvider)) {
                            $State['ConnectFailed'] = $true
                            throw "Could not connect to site $SiteCode (provider $SMSProvider)."
                        }
                    }
                    finally {
                        [System.Threading.Monitor]::Enter($gate)
                        try { $State['Connecting'] = $false }
                        finally { [System.Threading.Monitor]::Exit($gate) }
                    }
                    if ($State['Dropped']) { throw (New-Object System.OperationCanceledException('Dropped during the connection.')) }
                    $State['Progress'] = $step
                }
            }
            if ($State['Cancel']) { throw (New-Object System.OperationCanceledException('Cancelled before the first step.')) }
            & ([scriptblock]::Create($WorkText)) $State @WorkArguments
        }
        catch {
            if ($_.Exception -isnot [System.OperationCanceledException]) { $State['ErrorRecord'] = $_ }
            throw
        }
    }
}

function Test-SuiteUiWorkActive {
    <#
    .SYNOPSIS
        True while the work dialog of Invoke-SuiteUiWork is open. A window does not close then.
    #>
    [CmdletBinding()]
    param()
    return [bool]($script:SuiteUiWorkContext -and -not $script:SuiteUiWorkContext.Finished)
}

function Request-SuiteUiWorkCancel {
    # Cancel of the open work dialog. A write is never stopped in the middle: the flag is set and the worker stops
    # before its next step. Read-only work, and a write that is still connecting to the site (nothing has changed yet),
    # is dropped at once (BeginStop; no process is stopped).
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='The Cancel button of the work dialog.')]
    param([switch]$FromClosing)
    $ctx = $script:SuiteUiWorkContext
    if (-not $ctx -or $ctx.Finished) { return }
    $ctx.CancelRequested = $true
    try { $ctx.Handle.State['Cancel'] = $true } catch { $null = $_ }
    # The phase is read under the lock of the worker. When it is Connecting, Dropped is set in the same lock, so the
    # worker cannot go on to the work after the connection, whatever BeginStop does later.
    $drop = [bool]$ctx.ReadOnly
    if (-not $drop) {
        $gate = $null
        try { $gate = $ctx.Handle.State['Gate'] } catch { $null = $_ }
        if ($gate) {
            [System.Threading.Monitor]::Enter($gate)
            try {
                if ($ctx.Handle.State['Connecting']) { $ctx.Handle.State['Dropped'] = $true; $drop = $true }
            }
            finally { [System.Threading.Monitor]::Exit($gate) }
        }
    }
    if ($drop) {
        $ctx.Abandoned = $true
        $ctx.NoSiteChange = $true
        $ctx.Finished = $true
        # Stops the timer, sets Discarded and begins the stop without waiting. The pipeline is disposed on a later call.
        $script:SuiteUiWorkYard = @(Stop-SuiteBgWork -Handle $ctx.Handle -Discard -Graveyard $script:SuiteUiWorkYard)
        # The stopping pipeline can still hold the runspace, so the runspace is closed. The caller makes a new one.
        Close-SuiteBgRunspace -Runspace $ctx.Runspace
        if (-not $FromClosing) { $ctx.Dialog.Close() }
    }
    else {
        $ctx.Button.IsEnabled = $false
        $ctx.Note.Text = 'Cancel requested. The step that runs now finishes first. No further step starts.'
        $ctx.Note.Visibility = [System.Windows.Visibility]::Visible
    }
}

function Get-SuiteErrorText {
    <#
    .SYNOPSIS
        Returns the text of a Windows, Windows Installer, Windows Update or Configuration Manager error code.

    .DESCRIPTION
        The text comes from SrsResources.dll of the Configuration Manager console. A computer without the
        console gets the Windows text for a Windows error code. The result is empty for 0, for a value that
        is not a number and for a code that has no known text, so a caller adds the text only when there is one.

        Use it for error codes only. An exit code of a program that is not an installer (curl, 7-Zip, a
        script) has its own meaning, and this text would be wrong for it.

    .PARAMETER Code
        The error code: a signed or unsigned 32-bit number, or a text such as '0x87D00324' or '-2016410844'.

    .EXAMPLE
        Get-SuiteErrorText -Code '0x87D00324'

        # The application was not detected after installation completed.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)][AllowNull()][AllowEmptyString()][object]$Code
    )

    $text = ([string]$Code).Trim()
    [long]$number = 0
    if ($text -match '^0[xX]([0-9A-Fa-f]{1,8})\z') {
        $number = [System.Convert]::ToInt64($Matches[1], 16)
    } elseif (-not [long]::TryParse($text, [ref]$number)) {
        return ''
    }
    if ($number -eq 0 -or $number -lt [int]::MinValue -or $number -gt [uint32]::MaxValue) { return '' }
    # The library and Windows take the signed form of a 32-bit code.
    if ($number -gt [int]::MaxValue) { $number -= 4294967296 }

    $message = ''
    if ($null -eq $script:SuiteErrorTextType) {
        $script:SuiteErrorTextType = $false
        try {
            # The resolver also finds a console that SMS_ADMIN_UI_PATH does not name. The library is beside the module.
            $module = Resolve-ConfigurationManagerModulePath
            if ($module) {
                $library = Join-Path -Path (Split-Path -Path $module -Parent) -ChildPath 'SrsResources.dll'
                if (Test-Path -LiteralPath $library -PathType Leaf) {
                    $type = [System.Reflection.Assembly]::LoadFrom($library).GetType('SrsResources.Localization')
                    if ($type) { $script:SuiteErrorTextType = $type }
                }
            }
        } catch {
            Write-Debug -Message $_.Exception.Message
        }
    }
    if ($script:SuiteErrorTextType) {
        try {
            $message = ([string]$script:SuiteErrorTextType::GetErrorMessage([string]$number, 'en-US')).Trim()
        } catch {
            Write-Debug -Message $_.Exception.Message
        }
        # The texts that the library gives when it does not know the code.
        if ($message -match '^Unknown Error \(' -or $message -match '^Script execution failed with error code ') { $message = '' }
    }

    if (-not $message) {
        # A Windows error code, or the same code as an HRESULT (0x8007nnnn).
        $win32 = 0
        if ($number -gt 0 -and $number -le 65535) {
            $win32 = [int]$number
        } elseif ($number -ge -2147024896 -and $number -le -2146959361) {
            # 0x80070000 to 0x8007FFFF as signed numbers.
            $win32 = [int]($number + 2147024896)
        }
        if ($win32 -gt 0) {
            $message = ([System.ComponentModel.Win32Exception]$win32).Message.Trim()
            if ($message -match '^Unknown error') { $message = '' }
        }
    }
    return $message
}

function Get-SuiteStreamErrorText {
    # The text of an error that the work wrote without throwing. It is never empty: an error with an empty message
    # falls back to the text of the record, then to a fixed text, so that `if ($result.Error)` stays true.
    param($ErrorRecord)
    $text = ''
    try { $text = [string]$ErrorRecord.Exception.Message } catch { $null = $_ }
    if ([string]::IsNullOrWhiteSpace($text)) { try { $text = [string]$ErrorRecord } catch { $null = $_ } }
    if ([string]::IsNullOrWhiteSpace($text)) { $text = 'The action wrote an error.' }
    return $text
}

function Invoke-SuiteUiWork {
    <#
    .SYNOPSIS
        Runs one site action in a background runspace behind a modal progress dialog with a Cancel button.

    .DESCRIPTION
        The call returns when the work ends, as a modal dialog does. The UI thread keeps its message loop, so the
        window repaints and Cancel works. The dialog is modal, so a second action cannot start while one runs.

        ScriptBlock runs in the runspace (it is passed as text, so it sees no variable of the caller). It gets the
        shared State hashtable first, then ArgumentList. It sets State['Result'] (set it as the work goes on, so
        that a cancelled or failed write still reports what was done), sets State['Progress'] for the dialog text,
        reads State['Cancel'] between two steps, and calls Add-SuiteWorkItem for each item for the window.

        Cancel, for a write (the default): the flag is set and the dialog stays open until the worker ends. A call
        that changes the site is never stopped in the middle. The worker reports what was and was not done.
        Cancel, with -ReadOnly: the dialog closes at once, the work is dropped and the runspace is closed.

        -SiteCode and -SMSProvider connect the runspace to the site when it is not connected.

    .OUTPUTS
        Result, Error (text or $null), ErrorRecord, CancelRequested, Abandoned (work that was dropped), NoSiteChange
        (the dropped work made no site change: read-only work, or a Cancel while the connection was made; it can
        have contacted the site),
        ConnectFailed, StreamErrorCount, State.

        An error that the work writes without throwing (Write-Error, or a cmdlet under -ErrorAction Continue) does not stop
        the work. The first one is returned as Error and ErrorRecord when the work threw nothing, with the Result that
        was set before it, and StreamErrorCount counts them.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Runs the work that the caller confirmed.')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)]$Runspace,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [string]$SiteCode,
        [string]$SMSProvider,
        [string]$Title = 'Working',
        [string]$Message = 'Working...',
        [switch]$ReadOnly,
        [scriptblock]$OnItem
    )
    if ($script:SuiteUiWorkContext -and -not $script:SuiteUiWorkContext.Finished) { throw 'Another action is still running.' }
    $script:SuiteUiWorkYard = @(Stop-SuiteBgWork -Graveyard $script:SuiteUiWorkYard)

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title="Working"
    Width="480" SizeToContent="Height" MinHeight="170"
    ResizeMode="NoResize"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    ShowIconOnTitleBar="False"
    ShowCloseButton="False"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!-- The one button style of the dialog, the same as ThemedButtonStyle of the apps: the neutral template, the theme
                 text color, no color literal. Every dialog button takes it or a style that is based on it. -->
            <Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.ThemeForeground}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="HorizontalContentAlignment" Value="Center"/>
                <Setter Property="VerticalContentAlignment" Value="Center"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Grid Grid.Row="0" Margin="0,8,0,8">
            <Grid.ColumnDefinitions>
                <ColumnDefinition Width="Auto"/>
                <ColumnDefinition Width="*"/>
            </Grid.ColumnDefinitions>
            <Controls:ProgressRing IsActive="True" Width="36" Height="36" Margin="0,0,16,0"
                                   Foreground="{DynamicResource MahApps.Brushes.Accent}"/>
            <TextBlock x:Name="txtStep" Grid.Column="1" VerticalAlignment="Center" FontSize="13" TextWrapping="Wrap"/>
        </Grid>
        <TextBlock x:Name="txtNote" Grid.Row="1" FontSize="12" TextWrapping="Wrap" Margin="0,0,0,8" Visibility="Collapsed"/>
        <Button x:Name="btnCancel" Grid.Row="2" ToolTip="Request to stop the running action. A write finishes its current step first, then the dialog closes." Content="Cancel" HorizontalAlignment="Right" Margin="0" IsCancel="True"
                Style="{StaticResource DialogButton}"/>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$xml = $dlgXaml
    $dlg = [System.Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xml))
    Install-TitleBarDragFallback -Window $dlg
    $theme = [ControlzEx.Theming.ThemeManager]::Current.DetectTheme($Owner)
    if ($theme) { [void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($dlg, $theme) }
    $dlg.Owner = $Owner
    try {
        $dlg.WindowTitleBrush          = $Owner.WindowTitleBrush
        $dlg.NonActiveWindowTitleBrush = $Owner.NonActiveWindowTitleBrush
        $dlg.GlowBrush                 = $Owner.GlowBrush
        $dlg.NonActiveGlowBrush        = $Owner.NonActiveGlowBrush
    } catch { $null = $_ }
    try { Register-SuiteTitleForeground -Window $dlg; Set-SuiteAccentButtonResource -Window $dlg } catch { $null = $_ }
    $dlg.Title = $Title

    $handle = Start-SuiteBgWork -Runspace $Runspace -ScriptBlock (Get-SuiteUiWorkScript) `
        -ArgumentList $SiteCode, $SMSProvider, $ScriptBlock.ToString(), $ArgumentList `
        -OnItem $OnItem -MaxItemsPerTick 200 -InitialProgress $Message -OnDone {
            $c = $script:SuiteUiWorkContext
            $c.Finished = $true
            $c.Dialog.Close()
        }

    $progress = New-Object System.Windows.Threading.DispatcherTimer
    $progress.Interval = [TimeSpan]::FromMilliseconds(150)
    $progress.Add_Tick({
        $c = $script:SuiteUiWorkContext
        if (-not $c) { return }
        $text = [string]$c.Handle.State['Progress']
        if ($c.Step.Text -ne $text) { $c.Step.Text = $text }
    })

    $ctx = @{
        Dialog = $dlg; Handle = $handle; Runspace = $Runspace; ReadOnly = [bool]$ReadOnly
        Step = $dlg.FindName('txtStep'); Note = $dlg.FindName('txtNote'); Button = $dlg.FindName('btnCancel')
        CancelRequested = $false; Abandoned = $false; Finished = $false; NoSiteChange = $false
    }
    $ctx.Step.Text = $Message
    $script:SuiteUiWorkContext = $ctx

    $ctx.Button.Add_Click({ Request-SuiteUiWorkCancel })
    # Alt+F4 acts as Cancel. A write keeps the dialog open until the worker ends, so the result is always reported.
    $dlg.Add_Closing({
        param($s, $e)
        $null = $s
        $c = $script:SuiteUiWorkContext
        if (-not $c -or $c.Finished) { return }
        Request-SuiteUiWorkCancel -FromClosing
        if (-not $c.Finished) { $e.Cancel = $true }
    })

    $progress.Start()
    try {
        [void]$dlg.ShowDialog()
    }
    finally {
        $progress.Stop()
        if (-not $ctx.Finished) {
            # The dialog ended without the worker (the window host is closing). The runspace is not safe to reuse.
            $ctx.Finished = $true
            $ctx.Abandoned = $true
            $script:SuiteUiWorkYard = @(Stop-SuiteBgWork -Handle $handle -Discard -Graveyard $script:SuiteUiWorkYard)
            Close-SuiteBgRunspace -Runspace $Runspace
        }
        $script:SuiteUiWorkContext = $null
    }

    $state = $handle.State
    $errorText = $null
    $errorRecord = $state['ErrorRecord']
    if (-not $ctx.Abandoned) {
        if ($state['Error']) { $errorText = [string]$state['Error'] }
        elseif ($state['StreamError']) {
            # The worker wrote a non-terminating error and went on: report it with the partial result.
            $errorText = Get-SuiteStreamErrorText -ErrorRecord $state['StreamError']
            if (-not $errorRecord) { $errorRecord = $state['StreamError'] }
        }
    }
    return [pscustomobject]@{
        Result          = $state['Result']
        Error           = $errorText
        ErrorRecord     = $errorRecord
        CancelRequested = [bool]$ctx.CancelRequested
        Abandoned       = [bool]$ctx.Abandoned
        NoSiteChange    = [bool]$ctx.NoSiteChange
        StreamErrorCount = [int]$state['StreamErrorCount']
        ConnectFailed   = [bool]$state['ConnectFailed']
        State           = $state
    }
}

# =============================================================================
# CM collection widgets: folder tree + picker dialog
# =============================================================================
$script:CollectionTreeLeafCount = 0
$script:PickerResult = $null

function Build-CollectionTree {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Mutates the in-window TreeView only.')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '', Justification='Build is the natural verb for tree assembly.')]
    param(
        [Parameter(Mandatory)][System.Windows.Controls.TreeView]$TreeView,
        [Parameter(Mandatory)]$AllCollections,
        $AllFolders,
        [string]$Needle = ''
    )

    $colls   = @($AllCollections)
    $folders = @($AllFolders)

    $needleLower = ([string]$Needle).Trim().ToLowerInvariant()
    $hasFilter   = -not [string]::IsNullOrWhiteSpace($needleLower)

    $foldersByParent = @{}
    foreach ($f in $folders) {
        $parentId = [int]$f.ParentID
        if (-not $foldersByParent.ContainsKey($parentId)) { $foldersByParent[$parentId] = @() }
        $foldersByParent[$parentId] += $f
    }
    $collectionsByFolder = @{}
    foreach ($c in $colls) {
        $fid = [int]$c.FolderID
        if (-not $collectionsByFolder.ContainsKey($fid)) { $collectionsByFolder[$fid] = @() }
        $collectionsByFolder[$fid] += $c
    }

    $TreeView.Items.Clear()
    $script:CollectionTreeLeafCount = 0

    $matchesNeedle = {
        param($Coll)
        if (-not $hasFilter) { return $true }
        $name = ([string]$Coll.Name).ToLowerInvariant()
        $id   = ([string]$Coll.CollectionID).ToLowerInvariant()
        return ($name.Contains($needleLower) -or $id.Contains($needleLower))
    }

    $populate = {
        param($ParentNode, [int]$FolderID)
        $any = $false

        $childFolders = if ($foldersByParent.ContainsKey($FolderID)) { @($foldersByParent[$FolderID] | Sort-Object Name) } else { @() }
        foreach ($f in $childFolders) {
            $folderNode = New-Object System.Windows.Controls.TreeViewItem
            $folderNode.Header = ('[+] {0}' -f $f.Name)
            $folderNode.Tag = @{ Type = 'Folder'; Object = $f }
            $folderNode.FontWeight = [System.Windows.FontWeights]::SemiBold
            if ($hasFilter) { $folderNode.IsExpanded = $true }
            $hadAny = & $populate $folderNode ([int]$f.FolderID)
            if ($hadAny -or -not $hasFilter) {
                [void]$ParentNode.Items.Add($folderNode)
                $any = $true
            }
        }

        $childColls = if ($collectionsByFolder.ContainsKey($FolderID)) { @($collectionsByFolder[$FolderID] | Sort-Object Name) } else { @() }
        foreach ($c in $childColls) {
            if (-not (& $matchesNeedle $c)) { continue }
            $collNode = New-Object System.Windows.Controls.TreeViewItem
            $collNode.Header = ('{0}  ({1}, {2} members)' -f $c.Name, $c.CollectionID, $c.MemberCount)
            $collNode.Tag = @{ Type = 'Collection'; Object = $c }
            [void]$ParentNode.Items.Add($collNode)
            $script:CollectionTreeLeafCount++
            $any = $true
        }
        return $any
    }

    # Void the invocation: the populate scriptblock returns its any-added
    # flag, which otherwise leaks into the pipeline ahead of the count and
    # turns the return value into @(bool, int).
    $null = & $populate $TreeView 0
    return $script:CollectionTreeLeafCount
}

function Show-CollectionPickerDialog {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification='Modal dialog show / dispose; reads as a single action.')]
    param(
        [Parameter(Mandatory)]$Owner,
        [Parameter(Mandatory)]$Collections,
        $Folders,
        [string]$Title = 'Pick Collection',
        [bool]$IncludeBuiltIn = $true
    )

    if (-not $Collections -or @($Collections).Count -eq 0) {
        try { Write-Log -Message 'Collection picker opened with no collections loaded; refresh first.' -Level WARN } catch { $null = $_ }
        return $null
    }

    $dlgXaml = @'
<Controls:MetroWindow
    xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
    xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
    xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro"
    Title=""
    Width="720" Height="640"
    MinWidth="540" MinHeight="420"
    WindowStartupLocation="CenterOwner"
    TitleCharacterCasing="Normal"
    GlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    NonActiveGlowBrush="{DynamicResource MahApps.Brushes.Accent}"
    BorderThickness="1"
    ShowIconOnTitleBar="False">
    <Window.Resources>
        <ResourceDictionary>
            <ResourceDictionary.MergedDictionaries>
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
                <ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
            </ResourceDictionary.MergedDictionaries>
            <!-- The one button style of the dialog, the same as ThemedButtonStyle of the apps: the neutral template, the theme
                 text color, no color literal. Every dialog button takes it or a style that is based on it. -->
            <Style x:Key="ThemedButtonStyle" TargetType="Button" BasedOn="{StaticResource MahApps.Styles.Button.Square}">
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.Gray2}"/>
                <Setter Property="Template" Value="{DynamicResource SuiteNeutralButtonTemplate}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.ThemeForeground}"/>
                <Setter Property="BorderThickness" Value="1"/>
                <Setter Property="HorizontalContentAlignment" Value="Center"/>
                <Setter Property="VerticalContentAlignment" Value="Center"/>
                <Setter Property="Controls:ControlsHelper.ContentCharacterCasing" Value="Normal"/>
            </Style>
            <Style x:Key="DialogButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
            <Style x:Key="DialogAccentButton" TargetType="Button" BasedOn="{StaticResource ThemedButtonStyle}">
                <Setter Property="Template" Value="{DynamicResource SuiteAccentButtonTemplate}"/>
                <Setter Property="Background" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="BorderBrush" Value="{DynamicResource MahApps.Brushes.AccentBase}"/>
                <Setter Property="Foreground" Value="{DynamicResource MahApps.Brushes.IdealForeground}"/>
                <Setter Property="MinWidth" Value="90"/><Setter Property="Height" Value="32"/>
                <Setter Property="Margin" Value="0,0,8,0"/>
            </Style>
        </ResourceDictionary>
    </Window.Resources>
    <Grid Margin="16,12,16,12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBox x:Name="txtPickerFilter" Grid.Row="0" ToolTip="Enter part of a collection name or ID to filter the tree." FontSize="12" Padding="6,4,6,4" Margin="0,4,0,8"
                 Controls:TextBoxHelper.Watermark="Filter by collection name or ID..."/>
        <Border Grid.Row="1" BorderThickness="1"
                BorderBrush="{DynamicResource MahApps.Brushes.Gray8}"
                Background="{DynamicResource MahApps.Brushes.ThemeBackground}">
            <TreeView x:Name="treePicker" ToolTip="Select a collection of the site." FontSize="12"
                      VirtualizingStackPanel.IsVirtualizing="True"
                      VirtualizingStackPanel.VirtualizationMode="Recycling"
                      Background="{DynamicResource MahApps.Brushes.ThemeBackground}"
                      Foreground="{DynamicResource MahApps.Brushes.ThemeForeground}"
                      BorderThickness="0"/>
        </Border>
        <TextBlock x:Name="txtPickerStatus" Grid.Row="2" FontSize="11" Margin="0,8,0,0"
                   Foreground="{DynamicResource MahApps.Brushes.Gray1}"
                   Text="Pick a collection (folders are not selectable)."/>
        <StackPanel Grid.Row="3" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,12,0,0">
            <Button x:Name="btnOk"     ToolTip="Use the selected collection and close the dialog." Content="OK"     Style="{StaticResource DialogAccentButton}" IsDefault="True" IsEnabled="False"/>
            <Button x:Name="btnCancel" ToolTip="Close the dialog without a choice." Content="Cancel" Style="{StaticResource DialogButton}"        IsCancel="True"/>
        </StackPanel>
    </Grid>
</Controls:MetroWindow>
'@
    [xml]$dx = $dlgXaml
    $reader2 = New-Object System.Xml.XmlNodeReader $dx
    $dlg = [System.Windows.Markup.XamlReader]::Load($reader2)
    $dlg.Owner = $Owner
    $dlg.Title = $Title
    Install-TitleBarDragFallback -Window $dlg
    Set-DialogTheme -Dialog $dlg

    $txtPickerFilter = $dlg.FindName('txtPickerFilter')
    $treePicker      = $dlg.FindName('treePicker')
    $txtPickerStatus = $dlg.FindName('txtPickerStatus')
    $btnOk           = $dlg.FindName('btnOk')
    $btnCancel       = $dlg.FindName('btnCancel')

    $allCollections = if ($IncludeBuiltIn) { $Collections } else { $Collections | Where-Object { -not $_.IsBuiltIn } }
    $allCollections = @($allCollections)
    $allFolders     = @($Folders)

    $rebuildTree = {
        param([string]$Needle)
        $count = Build-CollectionTree -TreeView $treePicker `
            -AllCollections $allCollections `
            -AllFolders     $allFolders `
            -Needle         $Needle
        if ([string]::IsNullOrWhiteSpace($Needle)) {
            $totalColls = @($allCollections).Count
            $totalFolders = @($allFolders).Count
            $txtPickerStatus.Text = ('{0} collections across {1} folders. Pick one (folders are not selectable).' -f $totalColls, $totalFolders)
        } else {
            $txtPickerStatus.Text = ('{0} collections match "{1}".' -f $count, $Needle.Trim())
        }
    }

    & $rebuildTree ''

    # The highlighted collection is a candidate only. It becomes the result
    # when ShowDialog returns $true; the Cancel button, the close button and
    # Alt+F4 all leave DialogResult unset or $false.
    $script:PickerResult = $null
    $treePicker.Add_SelectedItemChanged({
        $node = $treePicker.SelectedItem
        if (-not $node -or -not $node.Tag -or $node.Tag.Type -ne 'Collection') {
            $btnOk.IsEnabled = $false
            $script:PickerResult = $null
            return
        }
        $btnOk.IsEnabled = $true
        $script:PickerResult = $node.Tag.Object
    })

    $txtPickerFilter.Add_TextChanged({ & $rebuildTree ([string]$txtPickerFilter.Text) })

    $btnOk.Add_Click({
        if ($script:PickerResult) {
            $dlg.DialogResult = $true
            $dlg.Close()
        }
    })
    $btnCancel.Add_Click({
        $dlg.DialogResult = $false
        $dlg.Close()
    })

    $accepted = $dlg.ShowDialog()
    $picked = $script:PickerResult
    $script:PickerResult = $null
    if ($accepted -eq $true) { return $picked }
    return $null
}

# =============================================================================
# CSV export and STA relaunch
# =============================================================================

function ConvertTo-SuiteCsvSafeValue {
    <#
    .SYNOPSIS
        Makes a text safe for a spreadsheet: a cell that starts like a formula gets a quote in front.
    .DESCRIPTION
        A text that starts with =, @, + or -, after any spaces and control characters, or with a tab, a carriage return or a
        line feed, is read by Excel as a formula. A plain number, such as -5, +1.5 or -1,5, is not a formula and stays. A sign
        with nothing after it, such as the - of an empty value, is not a formula and stays. Null gives an empty string.
    #>
    param([AllowNull()]$Value)
    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    if ($text.Length -eq 0) { return $text }
    if ($text[0] -eq [char]9 -or $text[0] -eq [char]13 -or $text[0] -eq [char]10) { return ("'" + $text) }
    $core = $text.TrimStart([char[]](0..32))
    if ($core.Length -eq 0) { return $text }
    $first = $core[0]
    if ($first -eq [char]'=' -or $first -eq [char]'@') { return ("'" + $text) }
    if ($first -eq [char]'+' -or $first -eq [char]'-') {
        # A sign alone has no operand, so a spreadsheet reads it as text.
        if ($core.Length -eq 1) { return $text }
        # A number: one sign, then digits, with a point or a comma between digits (the decimal or group separator of any
        # culture, as in -1,5 or -1.234,56) and an optional exponent. It holds no operator and no name, so it runs nothing.
        if ($core -match '^[+-](\d+([.,]\d+)*[.,]?|[.,]\d+)([eE][+-]?\d+)?$') { return $text }
        return ("'" + $text)
    }
    return $text
}

function Export-SuiteCsv {
    <#
    .SYNOPSIS
        Writes objects to a CSV file that is safe to open in a spreadsheet: UTF-8 with a byte order mark, through a temp file and a swap.
    .DESCRIPTION
        Every text cell goes through ConvertTo-SuiteCsvSafeValue. Numbers and other values that are not text stay as they are.
        Throws when the file cannot be written. The error is the one of the failed step: the cleanup of the temp file writes no
        error of its own and does not replace it.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Writes one export file that the caller names.')]
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$InputObject,
        [Parameter(Mandatory)][string]$Path,
        [string]$Delimiter = ','
    )
    $rows = foreach ($item in $InputObject) {
        $row = [ordered]@{}
        foreach ($property in $item.PSObject.Properties) {
            $value = $property.Value
            if ($value -is [string]) { $value = ConvertTo-SuiteCsvSafeValue -Value $value }
            $row[$property.Name] = $value
        }
        [pscustomobject]$row
    }
    $text = ''
    if ($rows) { $text = (@($rows | ConvertTo-Csv -NoTypeInformation -Delimiter $Delimiter) -join "`r`n") + "`r`n" }
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    # File system calls of .NET only, no provider cmdlet. On Windows PowerShell 5.1, Test-Path writes an error for a path with an
    # illegal character; in a finally block that error shows on the console and, with the error preference Stop, replaces the
    # error of the write. Exists returns false for such a path and throws nothing.
    $dir = [System.IO.Path]::GetDirectoryName($full)
    if ($dir -and -not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
    $temp = '{0}.{1}.tmp' -f $full, [guid]::NewGuid().ToString('N')
    try {
        [System.IO.File]::WriteAllText($temp, $text, (New-Object System.Text.UTF8Encoding($true)))
        if ([System.IO.File]::Exists($full)) { [System.IO.File]::Replace($temp, $full, [NullString]::Value) }
        else { [System.IO.File]::Move($temp, $full) }
        $temp = $null
    }
    finally {
        if ($temp) {
            try { if ([System.IO.File]::Exists($temp)) { [System.IO.File]::Delete($temp) } } catch { $null = $_ }
        }
    }
}

function Get-SuiteStaRelaunchArgument {
    <#
    .SYNOPSIS
        The command line for a relaunch of a script in a single-threaded apartment, with every value quoted as one argument.
    .DESCRIPTION
        Returns one string for Start-Process -ArgumentList. Start-Process joins an array with spaces and adds no quotes, so a
        path or a value with a space would split. The script path and each value go through ConvertTo-SuiteNativeArgument.
        A switch that is set is passed by name. A list is passed as one comma-separated argument. A parameter name that is not a
        plain name stops the call.
    .PARAMETER BoundParameter
        The $PSBoundParameters of the script.
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptPath,
        [System.Collections.IDictionary]$BoundParameter = @{},
        [string[]]$Prefix = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass')
    )
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($p in $Prefix) { $parts.Add($p) }
    $parts.Add('-File')
    $parts.Add((ConvertTo-SuiteNativeArgument -Value $ScriptPath))
    foreach ($entry in $BoundParameter.GetEnumerator()) {
        $paramName = [string]$entry.Key
        if ($paramName -notmatch '^[A-Za-z_][A-Za-z0-9_]*$') { throw ('"{0}" is not a parameter name.' -f $paramName) }
        $value = $entry.Value
        if ($null -eq $value) { continue }
        if ($value -is [System.Management.Automation.SwitchParameter]) {
            if ($value.IsPresent) { $parts.Add('-' + $paramName) }
            continue
        }
        $text = $(if ($value -is [System.Array]) { (@($value | ForEach-Object { [string]$_ }) -join ',') } else { [string]$value })
        $parts.Add('-' + $paramName)
        $parts.Add((ConvertTo-SuiteNativeArgument -Value $text))
    }
    return ($parts -join ' ')
}

# =============================================================================
# Suite update check and self-update
# =============================================================================
# One cache per machine user under %LOCALAPPDATA%\AppPackagerSuite, shared by
# the launcher and every tool, so a day's first launch of any tool performs
# the single release lookup. The installer is the signed per-user setup from
# the suite release; it is verified against checksums.txt and its
# Authenticode signature before it runs.

$script:SuiteUpdateRepo      = 'jasonulbright/app-packager-suite'
$script:SuiteUpdateUserAgent = 'AppPackagerSuite-UpdateCheck'
$script:SuiteUpdateSigner    = 'CN=Jason Ulbright'
$script:SuiteUpdateHours     = 24
$script:SuiteUpdateVersionPattern = '\A\d{4}\.\d{2}\.\d{2}\.\d{4}\z'
# SHA-256 of the certificates that issue the signing certificate of the release: the Microsoft ID Verified code signing
# issuing authority and the Microsoft identity verification root authority above it. The signing certificate of a release lives for
# a few days, so the pin is on the authorities above it. A chain that holds either one is accepted, so that a new
# intermediate under the same root does not stop the update. .github\workflows\release.yml holds the same two values.
$script:SuiteUpdateIssuerPins = @(
    '3D29798CC5D3F0644A7E0DC9CB1CADE523EA5EC83B335109B605BFEAA7D5F5C1'
    '5367F20C7ADE0E2BCA790915056D086B720C33C1FA2A2661ACF787E3292E1270'
)

function Get-SuiteInstallInfo {
    <#
    .SYNOPSIS
        Finds the suite install a tool or the launcher runs from.
    .DESCRIPTION
        The suite installer writes suite-manifest.json at the install root;
        each component sits in a folder below it. Path is the caller's own
        folder; the manifest is looked for there and one level up.
    .OUTPUTS
        [pscustomobject] Installed, Root, Version, ManifestPath.
    #>
    param([Parameter(Mandatory)][string]$Path)
    foreach ($dir in @($Path, (Split-Path -Parent $Path))) {
        if ([string]::IsNullOrWhiteSpace($dir)) { continue }
        $manifest = Join-Path $dir 'suite-manifest.json'
        if (Test-Path -LiteralPath $manifest) {
            $version = ''
            try { $version = [string](Read-SuiteTextFile -Path $manifest -MaxBytes 1048576 | ConvertFrom-Json -ErrorAction Stop).version } catch { $null = $_ }
            return [pscustomobject]@{ Installed = $true; Root = $dir; Version = $version; ManifestPath = $manifest }
        }
    }
    return [pscustomobject]@{ Installed = $false; Root = ''; Version = ''; ManifestPath = '' }
}

function Get-SuiteUpdateCachePath {
    Join-Path (Join-Path $env:LOCALAPPDATA 'AppPackagerSuite') 'update-check.json'
}

function Read-SuiteUpdateCache {
    $path = Get-SuiteUpdateCachePath
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    try { return (Read-SuiteTextFile -Path $path -MaxBytes 1048576 | ConvertFrom-Json -ErrorAction Stop) }
    catch { return $null }
}

function Save-SuiteUpdateCache {
    param([AllowNull()][string]$LatestVersion, [AllowNull()][string]$ReleaseUrl)
    $lock = $null
    try {
        $path = Get-SuiteUpdateCachePath
        $dir = Split-Path -Parent $path
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        # Every tool of the user writes this one file, so the write goes through a temp file and a swap under the lock of the file.
        $lock = Enter-SuiteFileLock -Path $path -TimeoutMs 3000
        [void](Write-SuiteSiteJsonFile -Path $path -Object ([pscustomobject]@{
                    LastCheckUtc  = (Get-Date).ToUniversalTime().ToString('o')
                    LatestVersion = $LatestVersion
                    ReleaseUrl    = $ReleaseUrl
                }))
    }
    catch { $null = $_ }
    finally { Exit-SuiteFileLock -Lock $lock }
}

function Test-SuiteUpdateDue {
    param([AllowNull()][string]$LastCheckUtc, [int]$IntervalHours = $script:SuiteUpdateHours)
    if ([string]::IsNullOrWhiteSpace($LastCheckUtc)) { return $true }
    $last = [datetime]::MinValue
    if (-not [datetime]::TryParse($LastCheckUtc, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$last)) { return $true }
    return (((Get-Date).ToUniversalTime() - $last.ToUniversalTime()).TotalHours -ge $IntervalHours)
}

function ConvertFrom-SuiteReleaseTag {
    # 'v2026.10.11.0051' -> '2026.10.11.0051'; anything else -> ''.
    param([AllowNull()][string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return '' }
    $t = $Tag.Trim()
    if ($t -match '^v?(\d{4}\.\d{2}\.\d{2}\.\d{4})$') { return $Matches[1] }
    return ''
}

function Compare-SuiteVersion {
    # -1, 0, 1 for A against B. Parts compare as numbers, so zero padding
    # and a dropped leading zero compare equal. An unparsable side counts
    # as the lowest.
    param([AllowNull()][string]$A, [AllowNull()][string]$B)
    $pa = @(); $pb = @()
    if ($A -match '^\d+(\.\d+)*$') { $pa = @($A -split '\.' | ForEach-Object { [long]$_ }) }
    if ($B -match '^\d+(\.\d+)*$') { $pb = @($B -split '\.' | ForEach-Object { [long]$_ }) }
    if ($pa.Count -eq 0 -and $pb.Count -eq 0) { return 0 }
    if ($pa.Count -eq 0) { return -1 }
    if ($pb.Count -eq 0) { return 1 }
    $n = [Math]::Max($pa.Count, $pb.Count)
    for ($i = 0; $i -lt $n; $i++) {
        $x = $(if ($i -lt $pa.Count) { $pa[$i] } else { 0 })
        $y = $(if ($i -lt $pb.Count) { $pb[$i] } else { 0 })
        if ($x -lt $y) { return -1 }
        if ($x -gt $y) { return 1 }
    }
    return 0
}

function Get-SuiteCurlPath {
    # The curl.exe that ships with Windows, by full path. A curl.exe found through PATH is not trusted. Returns '' when it is missing.
    $path = Join-Path $env:SystemRoot 'System32\curl.exe'
    if (Test-Path -LiteralPath $path -PathType Leaf) { return $path }
    return ''
}

function Invoke-SuiteCurl {
    # Runs curl as a child process and waits in short steps, so that Cancel stops it at once. Returns ExitCode, StdOut and
    # StdErr. Throws OperationCanceledException after the cancel flag is set. Only the process object held here is stopped.
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [Parameter(Mandatory)][string[]]$ArgumentList,
        $CancelState = $null,
        [int]$TimeoutSeconds = 60
    )
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = $FilePath
    $info.Arguments = (@($ArgumentList | ForEach-Object { ConvertTo-SuiteNativeArgument -Value ([string]$_) }) -join ' ')
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $info.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $info
    [void]$process.Start()
    try {
        $outTask = $process.StandardOutput.ReadToEndAsync()
        $errTask = $process.StandardError.ReadToEndAsync()
        $limit = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds + 30)
        while (-not $process.WaitForExit(200)) {
            if ($CancelState -and $CancelState['Cancel']) { throw (New-Object System.OperationCanceledException('Download cancelled.')) }
            if ([DateTime]::UtcNow -gt $limit) { throw ('The download did not finish in {0} seconds.' -f ($TimeoutSeconds + 30)) }
        }
        $process.WaitForExit()
        return [pscustomobject]@{ ExitCode = $process.ExitCode; StdOut = $outTask.Result; StdErr = $errTask.Result }
    }
    finally {
        if (-not $process.HasExited) { try { $process.Kill() } catch { $null = $_ } }
        $process.Dispose()
    }
}

function Invoke-SuiteHttpGet {
    <#
    .SYNOPSIS
        GET a https URL to a string or a file. curl.exe from the system folder first (SSL-inspecting proxies that
        break the .NET chain pass curl); Invoke-WebRequest when curl.exe is missing. Throws on failure.
    .DESCRIPTION
        Only https is allowed, also after a redirect. A string body is limited to 5 MB, a file to 1 GB. CancelState is a
        synchronized hashtable: when its Cancel key turns true, the download stops and an OperationCanceledException is thrown.
    #>
    param(
        [Parameter(Mandatory)][string]$Url,
        [AllowEmptyString()][string]$OutFile = '',
        [int]$TimeoutSeconds = 60,
        $CancelState = $null
    )
    if ($Url -notmatch '^https://') { throw ('Only https addresses are allowed: {0}' -f $Url) }
    # Add TLS 1.2 to what the process allows. A plain assignment would remove TLS 1.3 and every other setting of the process.
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $limit = $(if ($OutFile) { 1073741824 } else { 5000000 })
    $curl = Get-SuiteCurlPath
    if ($curl) {
        $curlArgs = @('-L', '--fail', '--silent', '--show-error', '--proto', '=https', '--proto-redir', '=https', '--max-redirs', '5',
            '--max-filesize', [string]$limit, '--max-time', [string]$TimeoutSeconds, '-A', $script:SuiteUpdateUserAgent)
        if ($OutFile) { $curlArgs += @('-o', $OutFile) }
        $curlArgs += $Url
        $result = Invoke-SuiteCurl -FilePath $curl -ArgumentList $curlArgs -CancelState $CancelState -TimeoutSeconds $TimeoutSeconds
        if ($result.ExitCode -ne 0) { throw ('Download failed (curl exit {0}): {1}' -f $result.ExitCode, $Url) }
        if ($OutFile) { return $OutFile }
        if ($result.StdOut.Length -gt $limit) { throw ('The download is over the size limit: {0}' -f $Url) }
        return [string]$result.StdOut
    }
    if ($OutFile) {
        Invoke-WebRequest -Uri $Url -OutFile $OutFile -UseBasicParsing -TimeoutSec $TimeoutSeconds -MaximumRedirection 3 -Headers @{ 'User-Agent' = $script:SuiteUpdateUserAgent } -ErrorAction Stop
        if ((Get-Item -LiteralPath $OutFile).Length -gt $limit) { Remove-Item -LiteralPath $OutFile -Force -ErrorAction SilentlyContinue; throw ('The download is over the size limit: {0}' -f $Url) }
        return $OutFile
    }
    $resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec $TimeoutSeconds -MaximumRedirection 3 -Headers @{ 'User-Agent' = $script:SuiteUpdateUserAgent } -ErrorAction Stop
    $text = [string]$resp.Content
    if ($text.Length -gt $limit) { throw ('The download is over the size limit: {0}' -f $Url) }
    return $text
}

function Get-SuiteLatestRelease {
    <#
    .SYNOPSIS
        The latest suite release on GitHub: Version, Tag, Url.
    #>
    param([string]$Repo = $script:SuiteUpdateRepo)
    $json = Invoke-SuiteHttpGet -Url ('https://api.github.com/repos/{0}/releases/latest' -f $Repo) -TimeoutSeconds 20
    $release = $json | ConvertFrom-Json
    [pscustomobject]@{
        Tag     = [string]$release.tag_name
        Version = (ConvertFrom-SuiteReleaseTag -Tag ([string]$release.tag_name))
        Url     = [string]$release.html_url
    }
}

function Get-SuiteUpdateState {
    <#
    .SYNOPSIS
        Whether a newer suite release exists than the installed version.
    .DESCRIPTION
        Uses the shared cache when the last lookup is younger than the
        interval; otherwise looks the latest release up and refreshes the
        cache. A failed lookup never throws: the result carries Error and
        the cached answer when one exists.
    .PARAMETER InstalledVersion
        The suite version to compare against (suite-manifest.json version).
    .OUTPUTS
        [pscustomobject] Current, Latest, Available, ReleaseUrl, Checked
        (true when the lookup ran now), Error.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$InstalledVersion,
        [switch]$Force,
        [int]$IntervalHours = $script:SuiteUpdateHours
    )
    $state = [pscustomobject]@{ Current = $InstalledVersion; Latest = ''; Available = $false; ReleaseUrl = ''; Checked = $false; Error = '' }
    $cache = Read-SuiteUpdateCache
    $lastCheck = ''
    if ($cache) { $lastCheck = [string]$cache.LastCheckUtc }
    $due = $Force -or -not $cache -or (Test-SuiteUpdateDue -LastCheckUtc $lastCheck -IntervalHours $IntervalHours)
    if ($due) {
        try {
            $release = Get-SuiteLatestRelease
            if ($release.Version) {
                Save-SuiteUpdateCache -LatestVersion $release.Version -ReleaseUrl $release.Url
                $state.Latest = $release.Version
                $state.ReleaseUrl = $release.Url
                $state.Checked = $true
            }
            else { $state.Error = ('Release tag has no suite version: {0}' -f $release.Tag) }
        }
        catch { $state.Error = $_.Exception.Message }
    }
    # The cache is a file that any process of the user can write, so its version must have the form of a suite version.
    if (-not $state.Latest -and $cache -and ([string]$cache.LatestVersion) -match $script:SuiteUpdateVersionPattern) {
        $state.Latest = [string]$cache.LatestVersion
        $state.ReleaseUrl = [string]$cache.ReleaseUrl
    }
    if ($state.Latest -and $InstalledVersion) {
        $state.Available = ((Compare-SuiteVersion -A $InstalledVersion -B $state.Latest) -lt 0)
    }
    return $state
}

function Get-SuiteUpdateVerifiedTable {
    # The installers that Get-SuiteUpdateDownload verified, as path -> SHA-256 (lower case). The table lives in the process, not
    # in the module, because the download runs in a runspace of its own (own module instance) and the start of the installer
    # runs on the UI thread.
    $key = 'AppPackagerSuite.UpdateVerified'
    $table = [AppDomain]::CurrentDomain.GetData($key)
    if (-not $table) {
        $fresh = [hashtable]::Synchronized((New-Object System.Collections.Hashtable([System.StringComparer]::OrdinalIgnoreCase)))
        [AppDomain]::CurrentDomain.SetData($key, $fresh)
        $table = [AppDomain]::CurrentDomain.GetData($key)
    }
    return $table
}

function Get-SuiteCertificateChainHash {
    # The SHA-256 of each certificate in the chain of a certificate, the certificate itself first and the root last, in
    # upper case. The chain is built without a revocation check and without a trust decision.
    param([Parameter(Mandatory)]$Certificate)
    $chain = New-Object System.Security.Cryptography.X509Certificates.X509Chain
    $chain.ChainPolicy.RevocationMode = [System.Security.Cryptography.X509Certificates.X509RevocationMode]::NoCheck
    $chain.ChainPolicy.VerificationFlags = [System.Security.Cryptography.X509Certificates.X509VerificationFlags]::AllFlags
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        [void]$chain.Build([System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
        foreach ($element in $chain.ChainElements) {
            [BitConverter]::ToString($sha.ComputeHash($element.Certificate.RawData)).Replace('-', '')
        }
    }
    finally { $sha.Dispose(); $chain.Reset() }
}

function Get-SuiteCertificateChainStatus {
    # The status flags of the chain of a certificate, with an online revocation check of every certificate but the root.
    param([Parameter(Mandatory)]$Certificate)
    $chain = New-Object System.Security.Cryptography.X509Certificates.X509Chain
    $chain.ChainPolicy.RevocationMode = [System.Security.Cryptography.X509Certificates.X509RevocationMode]::Online
    $chain.ChainPolicy.RevocationFlag = [System.Security.Cryptography.X509Certificates.X509RevocationFlag]::ExcludeRoot
    $chain.ChainPolicy.UrlRetrievalTimeout = [TimeSpan]::FromSeconds(15)
    try {
        [void]$chain.Build([System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
        foreach ($status in $chain.ChainStatus) { $status.Status }
    }
    finally { $chain.Reset() }
}

function Assert-SuiteSignerPinned {
    # Throws when no certificate above the signing certificate is one of the pinned authorities.
    param([Parameter(Mandatory)]$Certificate, [Parameter(Mandatory)][string]$Name)
    $above = @(Get-SuiteCertificateChainHash -Certificate $Certificate | Select-Object -Skip 1)
    foreach ($hash in $above) {
        if ($script:SuiteUpdateIssuerPins -contains ([string]$hash).ToUpperInvariant()) { return }
    }
    throw ('The signing certificate of {0} was not issued by a pinned authority.' -f $Name)
}

function Assert-SuiteSignerNotRevoked {
    # Throws when the signing certificate or a certificate above it is revoked. A revocation server that does not answer
    # gives no answer, and the update goes on: only a positive revoked answer stops it.
    param([Parameter(Mandatory)]$Certificate, [Parameter(Mandatory)][string]$Name)
    $stop = [int]([System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::Revoked -bor [System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::ExplicitDistrust)
    foreach ($flag in @(Get-SuiteCertificateChainStatus -Certificate $Certificate)) {
        if (([int]$flag -band $stop) -ne 0) { throw ('The signing certificate of {0} is revoked.' -f $Name) }
    }
}

function Get-SuiteUpdateDownload {
    <#
    .SYNOPSIS
        Downloads SuiteSetup-<Version>.exe and checksums.txt from the suite
        release and verifies the hash and the Authenticode signature.
    .DESCRIPTION
        The version must have the form YYYY.MM.DD.BBBB. The files go to a new folder under
        %LOCALAPPDATA%\AppPackagerSuite\update (a folder of the user, not the shared temp folder). The signature must be Valid,
        carry a timestamp, name the suite signer, chain to a pinned authority and not be revoked. The SHA-256 of the verified
        file is recorded for Start-SuiteUpdateInstaller. CancelState is the synchronized hashtable of Invoke-SuiteUiWork:
        when its Cancel key turns true, the download stops.
    .OUTPUTS
        The installer path. Throws when the download, the hash or the
        signature fails; a failed file is deleted.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Version,
        [string]$Repo = $script:SuiteUpdateRepo,
        [string]$Folder = '',
        $CancelState = $null
    )
    if ($Version -notmatch $script:SuiteUpdateVersionPattern) { throw ('"{0}" is not a suite version.' -f $Version) }
    if ($Repo -notmatch '\A[A-Za-z0-9._-]+/[A-Za-z0-9._-]+\z') { throw ('"{0}" is not a repository name.' -f $Repo) }
    if (-not $Folder) {
        $updateRoot = Join-Path (Join-Path $env:LOCALAPPDATA 'AppPackagerSuite') 'update'
        # Folders of earlier updates that never ran stay behind. A folder that is older than two days is not in use.
        if (Test-Path -LiteralPath $updateRoot -PathType Container) {
            foreach ($old in @(Get-ChildItem -LiteralPath $updateRoot -Directory -ErrorAction SilentlyContinue)) {
                if ($old.LastWriteTimeUtc -lt (Get-Date).ToUniversalTime().AddDays(-2)) { Remove-Item -LiteralPath $old.FullName -Recurse -Force -ErrorAction SilentlyContinue }
            }
        }
        $Folder = Join-Path $updateRoot ([guid]::NewGuid().ToString('N'))
    }
    if (-not (Test-Path -LiteralPath $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    $name = 'SuiteSetup-{0}.exe' -f $Version
    $base = 'https://github.com/{0}/releases/download/v{1}/' -f $Repo, $Version
    $exe = Join-Path $Folder $name
    $sums = Join-Path $Folder 'checksums.txt'
    $verified = $false
    try {
        $null = Invoke-SuiteHttpGet -Url ($base + $name) -OutFile $exe -TimeoutSeconds 300 -CancelState $CancelState
        $null = Invoke-SuiteHttpGet -Url ($base + 'checksums.txt') -OutFile $sums -TimeoutSeconds 60 -CancelState $CancelState
        $expected = ''
        foreach ($line in (Get-Content -LiteralPath $sums)) {
            if ($line -match ('^([0-9a-fA-F]{64})\s+\*?' + [regex]::Escape($name) + '\s*$')) { $expected = $Matches[1].ToLowerInvariant(); break }
        }
        if (-not $expected) { throw ('checksums.txt has no entry for {0}' -f $name) }
        $actual = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($actual -ne $expected) { throw ('SHA256 mismatch for {0}' -f $name) }
        $sig = Get-AuthenticodeSignature -LiteralPath $exe
        if ($sig.Status -ne 'Valid') { throw ('Signature of {0} is {1}' -f $name, $sig.Status) }
        if (-not $sig.TimeStamperCertificate) { throw ('Signature of {0} has no timestamp' -f $name) }
        $subject = ''
        if ($sig.SignerCertificate) { $subject = [string]$sig.SignerCertificate.Subject }
        if (-not $subject.StartsWith($script:SuiteUpdateSigner + ',') -and $subject -ne $script:SuiteUpdateSigner) {
            throw ('Signer of {0} is {1}, not {2}' -f $name, $subject, $script:SuiteUpdateSigner)
        }
        Assert-SuiteSignerPinned -Certificate $sig.SignerCertificate -Name $name
        Assert-SuiteSignerNotRevoked -Certificate $sig.SignerCertificate -Name $name
        $table = Get-SuiteUpdateVerifiedTable
        $table[[System.IO.Path]::GetFullPath($exe)] = $actual
        $verified = $true
        return $exe
    }
    finally {
        if (-not $verified) {
            Remove-Item -LiteralPath $exe -Force -ErrorAction SilentlyContinue
            Remove-Item -LiteralPath $sums -Force -ErrorAction SilentlyContinue
        }
    }
}

function ConvertTo-SuiteNativeArgument {
    # Start-Process joins -ArgumentList elements with single spaces and adds no
    # quotes, so a path holding a space reaches the child as several arguments.
    # This applies the CommandLineToArgvW rules: backslashes double only in
    # front of a quote, and a trailing run doubles before the closing quote.
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Value)
    $slash = [char]92
    $builder = New-Object System.Text.StringBuilder
    [void]$builder.Append('"')
    $backslashes = 0
    foreach ($ch in $Value.ToCharArray()) {
        if ($ch -eq [char]'\') { $backslashes++; continue }
        if ($ch -eq [char]'"') { [void]$builder.Append($slash, ($backslashes * 2 + 1)) }
        else { [void]$builder.Append($slash, $backslashes) }
        $backslashes = 0
        [void]$builder.Append($ch)
    }
    [void]$builder.Append($slash, ($backslashes * 2))
    [void]$builder.Append('"')
    return $builder.ToString()
}

function Get-SuiteUpdateSignatureLine {
    # The lines of the update script that check the signature of the installer once more, just before it runs. The lines set $sigOk.
    param([Parameter(Mandatory)][string]$Signer)
    @(
        '$sig = Get-AuthenticodeSignature -LiteralPath $installer'
        '$subject = ''''; if ($sig.SignerCertificate) { $subject = [string]$sig.SignerCertificate.Subject }'
        ('$sigOk = ($sig.Status -eq ''Valid'') -and ($null -ne $sig.TimeStamperCertificate) -and ($subject -eq ''{0}'' -or $subject.StartsWith(''{0},''))' -f $Signer)
    )
}

function Start-SuiteUpdateInstaller {
    <#
    .SYNOPSIS
        Runs the verified installer silently after the calling process has
        exited, then relaunches the given script. The caller closes its
        window right after this returns.
    .DESCRIPTION
        Only a file that Get-SuiteUpdateDownload verified runs, and only when its SHA-256 is still the verified one. A detached
        child (Windows PowerShell from the system folder) waits on the caller's process id (bounded), checks the hash and the
        signature once more, runs the setup with /S for at most 10 minutes, deletes the installer, checksums.txt and its own
        script, and starts the relaunch script when the setup returned 0. The script sits beside the installer, in the folder
        of the user that the download made.
    #>
    param(
        [Parameter(Mandatory)][string]$InstallerPath,
        [int]$WaitForProcessId = $PID,
        [AllowEmptyString()][string]$Relaunch = ''
    )
    if (-not (Test-Path -LiteralPath $InstallerPath -PathType Leaf)) { throw ('Installer not found: {0}' -f $InstallerPath) }
    $full = [System.IO.Path]::GetFullPath($InstallerPath)
    $table = Get-SuiteUpdateVerifiedTable
    $recorded = [string]$table[$full]
    if (-not $recorded) { throw ('The installer was not verified by Get-SuiteUpdateDownload: {0}' -f $full) }
    $hash = (Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash.ToLowerInvariant()
    if ($hash -ne $recorded) {
        Remove-Item -LiteralPath $full -Force -ErrorAction SilentlyContinue
        throw ('The installer changed after it was verified: {0}' -f $full)
    }
    $escape = { param([string]$Text) [System.Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($Text) }
    $bootstrap = Join-Path (Split-Path -Parent $full) ('suite-update-' + [guid]::NewGuid().ToString('N') + '.ps1')
    $powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $lines = @(
        '$ErrorActionPreference = ''Stop'''
        '# A parent that runs PowerShell 7 hands down its module folders, and Windows PowerShell cannot load its own modules from them.'
        '$env:PSModulePath = (Join-Path $env:ProgramFiles ''WindowsPowerShell\Modules''), (Join-Path $env:SystemRoot ''System32\WindowsPowerShell\v1.0\Modules'') -join '';'''
        ('$installer = ''{0}''' -f (& $escape $full))
        ('$expectedHash = ''{0}''' -f $hash)
        ('$bootstrapFile = ''{0}''' -f (& $escape $bootstrap))
        '$code = 1'
        '$hold = $null'
        'try {'
        ('    Wait-Process -Id {0} -Timeout 120 -ErrorAction SilentlyContinue' -f $WaitForProcessId)
        '    $sigOk = $false'
        '    # Held open (read share only) from the checks to the start, so that no other process can write to the file in between.'
        '    $hold = [System.IO.File]::Open($installer, ''Open'', ''Read'', ''Read'')'
    )
    $lines += @(Get-SuiteUpdateSignatureLine -Signer (& $escape $script:SuiteUpdateSigner) | ForEach-Object { '    ' + $_ })
    $lines += @(
        '    $hashOk = ((Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash.ToLowerInvariant() -eq $expectedHash)'
        '    if ($sigOk -and $hashOk) {'
        '        $p = Start-Process -FilePath $installer -ArgumentList ''/S'' -PassThru'
        '        if ($p.WaitForExit(600000)) { $code = $p.ExitCode } else { try { $p.Kill() } catch { $null = $_ } }'
        '    }'
        '}'
        'catch { $code = 1 }'
        'finally {'
        '    if ($hold) { $hold.Dispose() }'
        '    Remove-Item -LiteralPath $installer -Force -ErrorAction SilentlyContinue'
        '    Remove-Item -LiteralPath (Join-Path (Split-Path -Parent $installer) ''checksums.txt'') -Force -ErrorAction SilentlyContinue'
        '    Remove-Item -LiteralPath $bootstrapFile -Force -ErrorAction SilentlyContinue'
        '    try { [System.IO.Directory]::Delete((Split-Path -Parent $installer)) } catch { $null = $_ }'
        '}'
    )
    if ($Relaunch) {
        $quotedRelaunch = & $escape (ConvertTo-SuiteNativeArgument -Value $Relaunch)
        $lines += ('if ($code -eq 0) {{ Start-Process -FilePath ''{0}'' -ArgumentList ''-NoProfile'',''-NonInteractive'',''-ExecutionPolicy'',''Bypass'',''-File'',''{1}'' }}' -f (& $escape $powershell), $quotedRelaunch)
    }
    # A byte order mark, so that Windows PowerShell 5.1 reads a path with non-ASCII characters right, also when this process is PowerShell 7.
    [System.IO.File]::WriteAllText($bootstrap, ($lines -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    Start-Process -FilePath $powershell -ArgumentList '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', (ConvertTo-SuiteNativeArgument -Value $bootstrap) | Out-Null
    return $bootstrap
}

function Start-SuiteUpdateNotice {
    <#
    .SYNOPSIS
        Runs the suite update check off the UI thread and hands the result
        to OnResult on the UI thread. One call per tool at window load.
    .DESCRIPTION
        Nothing happens for a plain checkout (no suite-manifest.json). The
        lookup runs in its own runspace with this module imported; a
        DispatcherTimer polls for the result and invokes OnResult with the
        Get-SuiteUpdateState object. Every failure is swallowed: a missing
        network must never touch a tool's launch.
    .PARAMETER Path
        The caller's folder ($PSScriptRoot); the manifest is looked for
        there and one level up.
    .PARAMETER OnResult
        Scriptblock receiving the state object. Called only when the check
        ran or a cached answer exists.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][scriptblock]$OnResult,
        [switch]$Force
    )
    try {
        $install = Get-SuiteInstallInfo -Path $Path
        if (-not $install.Installed) { return $null }
        $state = [hashtable]::Synchronized(@{ Done = $false; Result = $null })
        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = 'MTA'
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        $modulePath = Join-Path $PSScriptRoot 'SuiteCommon.psd1'
        [void]$ps.AddScript({
            param($State, $ModulePath, $Installed, $ForceCheck)
            try {
                Import-Module $ModulePath -Force -DisableNameChecking
                $State.Result = Get-SuiteUpdateState -InstalledVersion $Installed -Force:$ForceCheck
            }
            catch { $State.Result = $null }
            finally { $State.Done = $true }
        }).AddArgument($state).AddArgument($modulePath).AddArgument([string]$install.Version).AddArgument([bool]$Force)
        $handle = $ps.BeginInvoke()
        $timer = New-Object System.Windows.Threading.DispatcherTimer
        $timer.Interval = [TimeSpan]::FromMilliseconds(500)
        $timer.Add_Tick({
            if (-not $state.Done) { return }
            $timer.Stop()
            try { if ($state.Result) { & $OnResult $state.Result } } catch { $null = $_ }
            try { $ps.EndInvoke($handle) } catch { $null = $_ }
            try { $ps.Dispose() } catch { $null = $_ }
            try { $rs.Close() } catch { $null = $_ }
        }.GetNewClosure())
        $timer.Start()
        return $timer
    }
    catch { return $null }
}

#region Window test helpers (measurement only; no assertions)
# These functions are for window tests that run in an STA runspace with a shown window.
# The state report needs the real mouse, so it belongs to a visible run (SUITE_VISIBLE_WINDOWS=1).

function Get-SuiteContrastRatio {
    <#
    .SYNOPSIS
        WCAG contrast ratio of two colors (1 to 21).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Windows.Media.Color]$Foreground,
        [Parameter(Mandatory)][System.Windows.Media.Color]$Background
    )
    $lum = {
        param($c)
        $f = { param($v) $v = $v / 255.0; if ($v -le 0.04045) { $v / 12.92 } else { [math]::Pow(($v + 0.055) / 1.055, 2.4) } }
        0.2126 * (& $f $c.R) + 0.7152 * (& $f $c.G) + 0.0722 * (& $f $c.B)
    }
    $l1 = & $lum $Foreground
    $l2 = & $lum $Background
    if ($l1 -lt $l2) { $t = $l1; $l1 = $l2; $l2 = $t }
    return (($l1 + 0.05) / ($l2 + 0.05))
}

function Get-SuiteVisualDescendant {
    <#
    .SYNOPSIS
        All visual descendants of an element, depth first.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Element)
    $list = New-Object System.Collections.Generic.List[object]
    $walk = {
        param($e)
        $n = [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($e)
        for ($i = 0; $i -lt $n; $i++) {
            $c = [System.Windows.Media.VisualTreeHelper]::GetChild($e, $i)
            $list.Add($c)
            & $walk $c
        }
    }
    & $walk $Element
    return $list.ToArray()
}

function Test-SuiteVisibleInTree {
    <#
    .SYNOPSIS
        True when an element and all of its ancestors are visible.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Element)
    $e = $Element
    while ($e) {
        if ($e -is [System.Windows.UIElement] -and $e.Visibility -ne [System.Windows.Visibility]::Visible) { return $false }
        $e = [System.Windows.Media.VisualTreeHelper]::GetParent($e)
    }
    return $true
}

function Get-SuiteButtonRow {
    <#
    .SYNOPSIS
        One row per visible text button of a window: name, text, font weight, border thickness and border/foreground colors.
    .DESCRIPTION
        Window command buttons (minimize, maximize, close), toggle buttons and the template buttons of other controls are skipped.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [string]$Label = '')
    $hex = { param($b) if ($b -is [System.Windows.Media.SolidColorBrush]) { $b.Color.ToString() } else { '' } }
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($d in (Get-SuiteVisualDescendant -Element $Window)) {
        if ($d -isnot [System.Windows.Controls.Primitives.ButtonBase] -or $d -is [System.Windows.Controls.Primitives.ToggleButton]) { continue }
        if ($d.GetType().Name -ne 'Button') { continue }
        if ($d.TemplatedParent -and $d.TemplatedParent.GetType().Name -ne 'Button') { continue }
        if (-not (Test-SuiteVisibleInTree -Element $d)) { continue }
        $content = if ($d.Content -is [string]) { $d.Content } else { $d.Name }
        if (-not $content) { continue }
        $rows.Add([pscustomobject]@{
                Window          = $Label
                Name            = $d.Name
                Text            = [string]$content
                Weight          = $d.FontWeight.ToOpenTypeWeight()
                BorderThickness = [math]::Max([math]::Max($d.BorderThickness.Left, $d.BorderThickness.Right), [math]::Max($d.BorderThickness.Top, $d.BorderThickness.Bottom))
                BorderColor     = (& $hex $d.BorderBrush)
                ForegroundColor = (& $hex $d.Foreground)
            })
    }
    return $rows.ToArray()
}

function Get-SuiteWindowChrome {
    <#
    .SYNOPSIS
        Title bar brushes, title text contrast and button rows of a shown MetroWindow.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [string]$Label = '')
    $hex = { param($b) if ($b -is [System.Windows.Media.SolidColorBrush]) { $b.Color.ToString() } else { '' } }
    $act = $Window.WindowTitleBrush
    # The bar in effect: the active brush while the window is active, the inactive brush otherwise. The caption text is measured on it.
    $now = if ($Window.IsActive) { $act } else { $Window.NonActiveWindowTitleBrush }
    $text = if ($Window.TitleForeground -is [System.Windows.Media.SolidColorBrush]) { $Window.TitleForeground.Color } else { [System.Windows.Media.Colors]::White }
    $ratio = 0.0
    if ($now -is [System.Windows.Media.SolidColorBrush]) { $ratio = [math]::Round((Get-SuiteContrastRatio -Foreground $text -Background $now.Color), 2) }
    $themeText = ''
    try { $themeText = & $hex $Window.FindResource('MahApps.Brushes.ThemeForeground') } catch { $null = $_ }
    return [pscustomobject]@{
        Title      = [string]$Window.Title
        Label      = $Label
        Active     = (& $hex $act)
        Inactive   = (& $hex $Window.NonActiveWindowTitleBrush)
        IsActive   = [bool]$Window.IsActive
        TitleBrushNow = (& $hex $now)
        TitleText  = $text.ToString()
        TitleRatio = $ratio
        ThemeText  = $themeText
        Buttons    = @(Get-SuiteButtonRow -Window $Window -Label $Label)
    }
}

function Get-SuiteRelativeLuminance {
    <#
    .SYNOPSIS
        WCAG relative luminance of a color (0 black to 1 white).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][System.Windows.Media.Color]$Color)
    $f = { param($v) $v = $v / 255.0; if ($v -le 0.04045) { $v / 12.92 } else { [math]::Pow(($v + 0.055) / 1.055, 2.4) } }
    return (0.2126 * (& $f $Color.R) + 0.7152 * (& $f $Color.G) + 0.0722 * (& $f $Color.B))
}

function Get-SuiteWindowBody {
    <#
    .SYNOPSIS
        Body colors of a shown window: surface, text, and the input controls (text boxes, combo boxes, lists, grids).
    .DESCRIPTION
        BackLuminance tells a light surface from a dark one. TextRatio is the contrast of the window text on the surface.
        Each input row has the luminance of its background, the contrast of its text on that background and the contrast of
        its border on the surface. A dark dialog body in the light theme (or the other way round) shows in BackLuminance.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [string]$Label = '')
    $solid = { param($b) if ($b -is [System.Windows.Media.SolidColorBrush]) { $b.Color } else { $null } }
    $over = {
        param($c, $bg)
        $a = $c.A / 255.0
        [System.Windows.Media.Color]::FromRgb([byte]($c.R * $a + $bg.R * (1 - $a)), [byte]($c.G * $a + $bg.G * (1 - $a)), [byte]($c.B * $a + $bg.B * (1 - $a)))
    }
    $back = & $solid $Window.Background
    if (-not $back) { $back = [System.Windows.Media.Colors]::Transparent }
    $text = & $solid $Window.Foreground
    $rows = New-Object System.Collections.Generic.List[object]
    $kinds = 'TextBox', 'PasswordBox', 'ComboBox', 'ListBox', 'ListView', 'DataGrid', 'TreeView', 'DatePicker'
    foreach ($d in (Get-SuiteVisualDescendant -Element $Window)) {
        $kind = $d.GetType().Name
        if ($kind -notin $kinds -or -not (Test-SuiteVisibleInTree -Element $d) -or $d.ActualWidth -lt 10) { continue }
        $bg = & $solid $d.Background
        $fg = & $solid $d.Foreground
        $bd = & $solid $d.BorderBrush
        $bgOpaque = if ($bg -and $back) { & $over $bg $back } else { $back }
        $row = [ordered]@{ Kind = $kind; Name = [string]$d.Name; BackLuminance = $null; TextRatio = $null; BorderRatio = $null }
        if ($bgOpaque) { $row.BackLuminance = [math]::Round((Get-SuiteRelativeLuminance -Color $bgOpaque), 3) }
        if ($bgOpaque -and $fg) { $row.TextRatio = [math]::Round((Get-SuiteContrastRatio -Foreground (& $over $fg $bgOpaque) -Background $bgOpaque), 2) }
        if ($bd -and $back -and $d.BorderThickness.Left -gt 0) { $row.BorderRatio = [math]::Round((Get-SuiteContrastRatio -Foreground (& $over $bd $back) -Background $back), 2) }
        $rows.Add([pscustomobject]$row)
    }
    return [pscustomobject]@{
        Title         = [string]$Window.Title
        Label         = $Label
        BackLuminance = $(if ($back.A -gt 0) { [math]::Round((Get-SuiteRelativeLuminance -Color $back), 3) } else { $null })
        TextRatio     = $(if ($back.A -gt 0 -and $text) { [math]::Round((Get-SuiteContrastRatio -Foreground $text -Background $back), 2) } else { $null })
        Inputs        = $rows.ToArray()
    }
}
function Close-SuiteOpenWindow {
    <#
    .SYNOPSIS
        Closes every WPF window that is still open in this runspace; returns the titles of the windows it closed.
    .DESCRIPTION
        For window tests: call it in a finally block of the test (or after each STA call), so that no window stays on the
        desktop of the lab computer. It finds the windows through the presentation sources, so it needs no Application object.
        Run it on the thread that owns the windows (the STA thread).
    #>
    [CmdletBinding()]
    param()
    $closed = New-Object System.Collections.Generic.List[string]
    foreach ($source in @([System.Windows.PresentationSource]::CurrentSources)) {
        $w = $source.RootVisual
        if ($w -is [System.Windows.Window]) {
            $closed.Add([string]$w.Title)
            try { $w.Close() } catch { $null = $_ }
        }
    }
    return $closed.ToArray()
}
function Get-SuiteTitleBarContrast {
    <#
    .SYNOPSIS
        Contrast of the caption text on the active and on the inactive title bar, each with the text of its own state.
    .DESCRIPTION
        Active: white (library text) on the active bar. Inactive: in the light theme the dark caption text
        (TitleBarInactiveText) on the light blue bar, in the dark theme white on the gray bar. A window that is
        active or inactive at the time of the call gives the same answer, because the text of each state is taken
        from the palette, not from the window.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Window, [Nullable[bool]]$IsDark)
    $ctx = Get-SuiteThemeContext
    $dark = if ($null -ne $IsDark) { [bool]$IsDark } else { [bool](& $ctx.IsDarkGetter) }
    $white = [System.Windows.Media.Colors]::White
    $inactiveText = if ($dark) { $white } else { $ctx.Brushes.TitleBarInactiveText.Color }
    $result = [ordered]@{ Active = $null; Inactive = $null }
    $states = @(@{ Name = 'Active'; Brush = $Window.WindowTitleBrush; Text = $white }, @{ Name = 'Inactive'; Brush = $Window.NonActiveWindowTitleBrush; Text = $inactiveText })
    foreach ($s in $states) {
        if ($s.Brush -isnot [System.Windows.Media.SolidColorBrush]) { continue }
        $result[$s.Name] = [math]::Round((Get-SuiteContrastRatio -Foreground $s.Text -Background $s.Brush.Color), 2)
    }
    return [pscustomobject]$result
}
function Get-SuiteButtonStateReport {
    <#
    .SYNOPSIS
        Measures the normal, focus, hover and pressed states of the buttons of a shown window with the real mouse.
    .DESCRIPTION
        Samples the visible, enabled buttons (one per distinct style, at most -Max). For each state it reads the colors
        that the template shows: Text is the contrast of the button text on the button fill (the backdrop where the fill is
        transparent) and Edge is the larger contrast of the border or fill on the backdrop. The mouse is parked at the
        bottom right corner of the screen, and the mouse button goes up while the pointer is off the button, so the pointer does not trigger
        the button. Hover, Pressed and Focused tell whether the state was reached. Needs the visible labadmin session.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Window,
        [bool]$Dark = $false,
        [int]$Max = 6
    )
    if (-not ('SuiteStateUi' -as [type])) {
        Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class SuiteStateUi { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y); [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e); }'
    }
    $w = $Window
    $pump = {
        param($win, $n)
        for ($i = 0; $i -lt $n; $i++) {
            $win.Dispatcher.Invoke([action] {}, [System.Windows.Threading.DispatcherPriority]::Background)
            Start-Sleep -Milliseconds 40
        }
    }
    $solid = { param($b) if ($b -is [System.Windows.Media.SolidColorBrush]) { $b.Color } else { $null } }
    $over = {
        param($c, $bg)
        $a = $c.A / 255.0
        [System.Windows.Media.Color]::FromRgb([byte]($c.R * $a + $bg.R * (1 - $a)), [byte]($c.G * $a + $bg.G * (1 - $a)), [byte]($c.B * $a + $bg.B * (1 - $a)))
    }
    $winBg = & $solid $w.Background
    if (-not $winBg) { $winBg = $(if ($Dark) { [System.Windows.Media.Colors]::Black } else { [System.Windows.Media.Colors]::White }) }
    $backdropOf = {
        param($el)
        $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($el)
        while ($parent) {
            $b = $null
            if ($parent -is [System.Windows.Controls.Border]) { $b = $parent.Background }
            elseif ($parent -is [System.Windows.Controls.Panel]) { $b = $parent.Background }
            elseif ($parent -is [System.Windows.Controls.Control]) { $b = $parent.Background }
            $c = & $solid $b
            if ($c -and $c.A -eq 255) { return $c }
            $parent = [System.Windows.Media.VisualTreeHelper]::GetParent($parent)
        }
        return $winBg
    }
    $readState = {
        param($btn, $backdrop)
        $cp = $null; $fill = $null; $border = $null
        foreach ($d in (Get-SuiteVisualDescendant -Element $btn)) {
            if (-not $cp -and $d -is [System.Windows.Controls.ContentPresenter]) { $cp = $d }
            $bgBrush = $null
            if ($d -is [System.Windows.Controls.Border]) { $bgBrush = $d.Background } elseif ($d -is [System.Windows.Controls.Panel]) { $bgBrush = $d.Background }
            if (-not $fill -and $bgBrush) { $c = & $solid $bgBrush; if ($c -and $c.A -gt 0) { $fill = $c } }
            if (-not $border -and $d -is [System.Windows.Controls.Border] -and $d.BorderThickness.Left -gt 0) { $c = & $solid $d.BorderBrush; if ($c -and $c.A -gt 0) { $border = $c } }
        }
        if (-not $fill) { $c = & $solid $btn.Background; if ($c -and $c.A -gt 0) { $fill = $c } }
        if (-not $border -and $btn.BorderThickness.Left -gt 0) { $c = & $solid $btn.BorderBrush; if ($c -and $c.A -gt 0) { $border = $c } }
        $fillOpaque = if ($fill) { & $over $fill $backdrop } else { $backdrop }
        $text = & $solid ([System.Windows.Documents.TextElement]::GetForeground($(if ($cp) { $cp } else { $btn })))
        if (-not $text) { $text = & $solid $btn.Foreground }
        $textOpaque = & $over $text $fillOpaque
        $edge = 0.0
        if ($border) { $edge = [math]::Max($edge, (Get-SuiteContrastRatio -Foreground (& $over $border $backdrop) -Background $backdrop)) }
        if ($fill) { $edge = [math]::Max($edge, (Get-SuiteContrastRatio -Foreground $fillOpaque -Background $backdrop)) }
        [pscustomobject]@{ Text = [math]::Round((Get-SuiteContrastRatio -Foreground $textOpaque -Background $fillOpaque), 2); Edge = [math]::Round($edge, 2); Fill = $fillOpaque.ToString(); FillLuminance = [math]::Round((Get-SuiteRelativeLuminance -Color $fillOpaque), 4); Blue = (($fillOpaque.B - $fillOpaque.R) -ge 20) }
    }
    $seen = @{}
    $sample = New-Object System.Collections.Generic.List[object]
    foreach ($d in (Get-SuiteVisualDescendant -Element $w)) {
        if ($d.GetType().Name -ne 'Button' -or -not $d.IsEnabled -or -not (Test-SuiteVisibleInTree -Element $d) -or $d.ActualWidth -lt 20) { continue }
        if ($d.TemplatedParent) { continue }
        $k = if ($d.Style) { [string]$d.Style.GetHashCode() } else { 'default' }
        if ($seen.ContainsKey($k)) { continue }
        $seen[$k] = $true
        $sample.Add($d)
        if ($sample.Count -ge $Max) { break }
    }
    $px = [int]([System.Windows.SystemParameters]::VirtualScreenWidth - 5)
    $py = [int]([System.Windows.SystemParameters]::VirtualScreenHeight - 5)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($btn in $sample) {
        $name = if ($btn.Name) { $btn.Name } else { [string]$btn.Content }
        $backdrop = & $backdropOf $btn
        $pt = $btn.PointToScreen((New-Object System.Windows.Point ($btn.ActualWidth / 2), ($btn.ActualHeight / 2)))
        $states = [ordered]@{}
        [void][SuiteStateUi]::SetCursorPos($px, $py); Start-Sleep -Milliseconds 400; & $pump $w 2
        $states['normal'] = & $readState $btn $backdrop
        [void]$w.Activate(); [void]$btn.Focus(); Start-Sleep -Milliseconds 500; & $pump $w 2
        $focused = $btn.IsKeyboardFocused
        $states['focus'] = & $readState $btn $backdrop
        [void][SuiteStateUi]::SetCursorPos([int]$pt.X, [int]$pt.Y); Start-Sleep -Milliseconds 600; & $pump $w 2
        $hover = $btn.IsMouseOver
        $states['hover'] = & $readState $btn $backdrop
        $pressed = $false
        try {
            [SuiteStateUi]::mouse_event(2, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 500; & $pump $w 2
            $pressed = $btn.IsPressed
            $states['pressed'] = & $readState $btn $backdrop
        }
        finally {
            # Leave the button before the mouse button goes up, so that no click happens. The mouse button always goes up.
            [void][SuiteStateUi]::SetCursorPos($px, $py); Start-Sleep -Milliseconds 300
            [SuiteStateUi]::mouse_event(4, 0, 0, 0, [UIntPtr]::Zero); Start-Sleep -Milliseconds 300
        }
        $rows.Add([pscustomobject]@{ Name = $name; Hover = $hover; Pressed = $pressed; Focused = $focused; States = $states })
    }
    return $rows.ToArray()
}
#endregion

#region Site data migration (Q-112c)
# Copies the single-site data of the PowerShell app and the suite tools into the per-site layout.
# Copy, never move: every old file stays. A copy counts only when its SHA-256 equals the source.
# A function call starts it. No start-up code calls it and no store reads the new paths (Q-112d).
# The twin of SiteDataMigration in the APD Engine. Both write one marker, sites\<SITE>\migration.json.

# Scope manifest ids, by what the migration does with them. A test checks them against scope-manifest.json.
$script:SuiteMigrationSiteIds = @(
    'ps.site-fields', 'ps.site-names', 'ps.share-root', 'ps.version-monitor', 'ps.last-cm-version', 'ps.check-cm-result',
    'suite.launcher-site', 'suite.site-hygiene', 'suite.deployment-helper', 'suite.update-planner-waves', 'suite.update-planner-reports',
    'suite.device-inspector', 'suite.collection-manager', 'suite.collection-and-compliance-manager',
    'suite.maintenance-window-manager', 'suite.dp-content-manager', 'suite.pivots-sessions'
)
$script:SuiteMigrationNoSourceIds = @('suite.handoff-ring-plan', 'suite.handoff-check-cm')
$script:SuiteMigrationGlobalIds = @(
    'ps.packager-options', 'ps.history', 'ps.cve-cache', 'ps.workbench', 'ps.logs', 'suite.launcher-ui', 'suite.deployment-templates',
    'suite.update-planner-prefs', 'suite.pivots-library', 'suite.handoff-stage-manifest', 'suite.detection-installer'
)
$script:SuiteMigrationSecretIds = @('ps.secrets-dpapi', 'ps.teamviewer-token', 'ps.monitor-secrets')
$script:SuiteMigrationSecretName = 'token|secret|password|passwd|pwd|apikey|api_key|api-key|privatekey|private_key|private-key|accesskey|access_key|access-key|authorization|connectionstring|connection_string|connection-string|credential|protected|webhook'

function Get-SuiteMigrationHash {
    param([Parameter(Mandatory)][string]$Path)
    $stream = New-Object System.IO.FileStream($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        try { return ([BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '').ToLowerInvariant()) } finally { $sha.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Get-SuiteMigrationBytesHash {
    param([Parameter(Mandatory)][byte[]]$Bytes)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '').ToLowerInvariant()) } finally { $sha.Dispose() }
}

function Read-SuiteMigrationJson {
    # Returns the parsed object, or $null when the file is missing or not valid JSON. Dates stay strings.
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    try {
        $text = Read-SuiteTextFile -Path $Path -MaxBytes 20971520
        if ([string]::IsNullOrWhiteSpace($text)) { return $null }
        $splat = @{}
        if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $splat['DateKind'] = 'String' }
        return ($text | ConvertFrom-Json @splat)
    }
    catch { return $null }
}

function ConvertTo-SuiteMigrationCanonical {
    # Compact text with object keys in ordinal order, so two equal values compare equal.
    param($Value)
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [string]) { return (ConvertTo-Json -InputObject $Value -Compress) }
    if ($Value -is [bool]) { return $(if ($Value) { 'true' } else { 'false' }) }
    if ($Value -is [System.Collections.IDictionary]) {
        $keys = @($Value.Keys | ForEach-Object { [string]$_ } | Sort-Object -CaseSensitive)
        return '{' + (($keys | ForEach-Object { (ConvertTo-Json -InputObject $_ -Compress) + ':' + (ConvertTo-SuiteMigrationCanonical $Value[$_]) }) -join ',') + '}'
    }
    if ($Value -is [pscustomobject]) {
        $names = @($Value.PSObject.Properties.Name | Sort-Object -CaseSensitive)
        return '{' + (($names | ForEach-Object { (ConvertTo-Json -InputObject $_ -Compress) + ':' + (ConvertTo-SuiteMigrationCanonical $Value.$_) }) -join ',') + '}'
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        return '[' + ((@($Value) | ForEach-Object { ConvertTo-SuiteMigrationCanonical $_ }) -join ',') + ']'
    }
    return [string]([Convert]::ToString($Value, [Globalization.CultureInfo]::InvariantCulture))
}

function Remove-SuiteMigrationSecret {
    # Removes every property whose name looks like a secret, at any depth. Returns the names removed.
    param($Node, [string]$Path = '')
    $dropped = New-Object System.Collections.Generic.List[string]
    if ($Node -is [pscustomobject]) {
        foreach ($name in @($Node.PSObject.Properties.Name)) {
            if ($name -match $script:SuiteMigrationSecretName) { $Node.PSObject.Properties.Remove($name); $dropped.Add($Path + $name); continue }
            foreach ($d in @(Remove-SuiteMigrationSecret -Node $Node.$name -Path ($Path + $name + '.'))) { $dropped.Add($d) }
        }
    }
    elseif ($Node -is [System.Collections.IEnumerable] -and $Node -isnot [string]) {
        foreach ($child in @($Node)) { foreach ($d in @(Remove-SuiteMigrationSecret -Node $child -Path $Path)) { $dropped.Add($d) } }
    }
    return $dropped.ToArray()
}

function ConvertTo-SuiteMigrationJsonBytes {
    param([Parameter(Mandatory)]$Object)
    $text = (ConvertTo-Json -InputObject $Object -Depth 30).Replace("`r`n", "`n") + "`n"
    return (New-Object System.Text.UTF8Encoding($false)).GetBytes($text)
}

function Write-SuiteMigrationVerified {
    # Writes the bytes to a temp file beside the destination, checks the SHA-256, then renames. A crash leaves only the temp file.
    param([string]$Destination, [byte[]]$Bytes, [string]$ExpectedHash, [scriptblock]$Hook, [switch]$Overwrite)
    $dir = Split-Path -Path $Destination -Parent
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $temp = $Destination + '.migrating'
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
    [IO.File]::WriteAllBytes($temp, $Bytes)
    Complete-SuiteMigrationCopy -Temp $temp -Destination $Destination -ExpectedHash $ExpectedHash -Hook $Hook -Overwrite:$Overwrite
}

function Copy-SuiteMigrationVerified {
    param([string]$Source, [string]$Destination, [string]$ExpectedHash, [scriptblock]$Hook)
    $dir = Split-Path -Path $Destination -Parent
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $temp = $Destination + '.migrating'
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Force }
    $in = New-Object System.IO.FileStream($Source, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    try {
        $out = New-Object System.IO.FileStream($temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        try { $in.CopyTo($out) } finally { $out.Dispose() }
    }
    finally { $in.Dispose() }
    Complete-SuiteMigrationCopy -Temp $temp -Destination $Destination -ExpectedHash $ExpectedHash -Hook $Hook
}

function Complete-SuiteMigrationCopy {
    param([string]$Temp, [string]$Destination, [string]$ExpectedHash, [scriptblock]$Hook, [switch]$Overwrite)
    if ($Hook) { & $Hook 'temp-written' $Destination }
    $actual = Get-SuiteMigrationHash -Path $Temp
    if ($actual -ne $ExpectedHash) {
        Remove-Item -LiteralPath $Temp -Force
        throw [System.IO.InvalidDataException]::new("The copy of $Destination did not match its source (expected $ExpectedHash, got $actual). The old files stay in use.")
    }
    if ($Overwrite) { Move-Item -LiteralPath $Temp -Destination $Destination -Force } else { Move-Item -LiteralPath $Temp -Destination $Destination }
    if ((Get-SuiteMigrationHash -Path $Destination) -ne $ExpectedHash) {
        throw [System.IO.InvalidDataException]::new("The copy $Destination did not verify after the move.")
    }
}

function New-SuiteMigrationItem {
    param([string]$Id, [string]$Scope, [string]$Source, [string]$Destination = '', [string]$Sha256 = '', [string]$Status, [string]$Detail = '')
    [pscustomobject]@{ Id = $Id; Scope = $Scope; Source = $Source; Destination = $Destination; Sha256 = $Sha256; Status = $Status; Detail = $Detail }
}

function Read-SuiteMigrationMarker {
    param([string]$Path)
    $m = Read-SuiteMigrationJson -Path $Path
    $items = @()
    if ($m -and $m.items) {
        $items = @($m.items | ForEach-Object {
                # keys: the top-level keys that a merge put in place. $null for a file, and for a record without the list.
                $keys = $null
                if ($_.PSObject.Properties['keys']) { $keys = @($_.keys | ForEach-Object { [string]$_ }) }
                [pscustomobject]@{ id = [string]$_.id; source = [string]$_.source; destination = [string]$_.destination; sha256 = [string]$_.sha256; keys = $keys }
            })
    }
    [pscustomobject]@{ Items = $items; StartedUtc = $(if ($m) { [string]$m.startedUtc } else { '' }); CompletedUtc = $(if ($m) { [string]$m.completedUtc } else { '' }) }
}

function Test-SuiteMigrationRecordReplaced {
    param($Record, [object[]]$Done)
    if ($Record.id -notmatch '^(ps|suite)\.') { return $false }
    $same = @($Done | Where-Object { $_.destination -ieq $Record.destination })
    if (-not $same.Count -or $null -ne $Record.keys) { return [bool]$same.Count }
    foreach ($d in $same) { if ($null -eq $d.keys -or $d.source -ieq $Record.source) { return $true } }
    return $false
}

function Write-SuiteMigrationMarker {
    # The marker is the journal. It is written after each copy and changes only when its item list changes.
    # A done item replaces the own record of its destination (id ps.* or suite.*). A record of APD stays.
    # A record without keys of another source stays when the done item lists keys: the list cannot carry what that record shows.
    param([string]$SiteFolder, $Previous, [object[]]$Done, [bool]$Complete, [string]$Now)
    $path = Join-Path $SiteFolder 'migration.json'
    $order = @({ $_.destination.ToLowerInvariant() }, { $_.id }, { $_.source })
    $merged = @(@($Previous.Items | Where-Object { -not (Test-SuiteMigrationRecordReplaced -Record $_ -Done $Done) }) + @($Done) |
            Sort-Object $order)
    $same = (@($Previous.Items).Count -eq $merged.Count)
    if ($same) {
        $prev = @($Previous.Items | Sort-Object $order)
        for ($i = 0; $i -lt $merged.Count; $i++) {
            if ($prev[$i].id -ne $merged[$i].id -or $prev[$i].source -ne $merged[$i].source -or $prev[$i].destination -ne $merged[$i].destination -or $prev[$i].sha256 -ne $merged[$i].sha256 -or (@($prev[$i].keys) -join "`n") -cne (@($merged[$i].keys) -join "`n")) { $same = $false; break }
        }
    }
    $hasComplete = -not [string]::IsNullOrEmpty($Previous.CompletedUtc)
    if ((Test-Path -LiteralPath $path) -and $same -and ($hasComplete -or -not $Complete)) { return }
    $started = $(if ($Previous.StartedUtc) { $Previous.StartedUtc } else { $Now })
    $completed = $(if ($hasComplete) { $Previous.CompletedUtc } elseif ($Complete) { $Now } else { $null })
    $node = [ordered]@{
        schemaVersion     = 1
        kind              = 'legacy-single-site'
        startedUtc        = $started
        completedUtc      = $completed
        keepOldFilesUntil = 'the release after the one that switches the stores (Q-112d); a later cleanup needs the owner''s approval'
        items             = @($merged | ForEach-Object {
                $entry = [ordered]@{ id = $_.id; source = $_.source; destination = $_.destination; sha256 = $_.sha256 }
                if ($null -ne $_.keys) { $entry['keys'] = @($_.keys) }
                $entry
            })
    }
    $bytes = ConvertTo-SuiteMigrationJsonBytes -Object $node
    if (-not (Test-Path -LiteralPath $SiteFolder)) { [void](New-Item -ItemType Directory -Path $SiteFolder -Force) }
    $tmp = $path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    [IO.File]::WriteAllBytes($tmp, $bytes)
    Move-Item -LiteralPath $tmp -Destination $path -Force
}

function Resolve-SuiteMigrationSite {
    # The site code in effect: -SiteCode, else the launcher's, else the PowerShell app's. Returns @{ Code; Reason }.
    param([string]$SiteCode, [string]$LauncherSettings, [string]$AppPrefs)
    $candidates = @()
    if ($SiteCode) { $candidates += , @('the parameter', $SiteCode) }
    $l = Read-SuiteMigrationJson -Path $LauncherSettings
    if ($l -and $l.SiteCode) { $candidates += , @('suite.settings.json', [string]$l.SiteCode) }
    $a = Read-SuiteMigrationJson -Path $AppPrefs
    if ($a -and $a.SiteCode) { $candidates += , @('AppPackager.preferences.json', [string]$a.SiteCode) }
    if ($candidates.Count -eq 0) {
        return @{ Code = $null; Reason = 'No site code is configured: no site code is given, and neither suite.settings.json nor AppPackager.preferences.json holds one. Nothing is migrated.' }
    }
    $first = $candidates[0]
    if (-not (Test-SuiteSiteCode -SiteCode $first[1])) {
        return @{ Code = $null; Reason = "No site code is configured: '$($first[1])' (from $($first[0])) is not a valid site code. Nothing is migrated." }
    }
    return @{ Code = $first[1].ToUpperInvariant(); Reason = '' }
}

function Invoke-SuiteSiteMigration {
    <#
    .SYNOPSIS
        Copies the single-site data of the PowerShell app and the suite tools into sites\<SITE>. Never moves a file.
    .DESCRIPTION
        Each copy is accepted only when its SHA-256 equals the source. Old files stay and keep their content. Global items
        stay where they are. Secrets are never copied. A second run changes nothing. A run that stopped resumes where it
        stopped. A file that an earlier run copied is not copied again, also when it was removed or changed since
        (SourceChanged). A merged settings file is tracked by key: a key that no earlier run put in place is still added. Another destination with other content is kept and reported (Conflict). -DryRun lists every item with scope,
        source, destination and hash, and writes nothing. Without a site code nothing is migrated and the report says why.
        Returns a report object. Format-SuiteSiteMigrationReport turns it into text.
    .PARAMETER SuiteRoot
        The folder that holds the tool folders (app-packager-suite, app-packager, site-hygiene and the others).
    .PARAMETER LocalRoot
        The LOCALAPPDATA folder. Holds AppPackager\app-history.json, AppPackager\CheckConfigMgrResult.* and SignalRidgeLabs\PivotsAndScripts.
    .PARAMETER AppPackagerRoot
        The PowerShell app folder. Default: <SuiteRoot>\app-packager.
    .PARAMETER Tool
        Migrate one tool only (for example site-hygiene; app-packager-suite for the launcher). The tool calls this at its own
        start through Resolve-SuiteToolSite. Without it the run covers every tool, the PowerShell app and the launcher.
    .PARAMETER Hook
        Test hook, called with a stage ('temp-written', 'item-done') and the destination. A throw simulates a crash.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SuiteRoot,
        [string]$DataRoot,
        [string]$SiteCode,
        [string]$LocalRoot,
        [string]$AppPackagerRoot,
        [string]$Tool,
        [switch]$DryRun,
        [scriptblock]$Hook,
        [datetime]$NowUtc
    )
    if (-not $DataRoot) { $DataRoot = Get-SuiteDataRoot }
    if (-not $LocalRoot) { $LocalRoot = [Environment]::GetFolderPath('LocalApplicationData') }
    if (-not $AppPackagerRoot) { $AppPackagerRoot = Join-Path $SuiteRoot 'app-packager' }
    if (-not $PSBoundParameters.ContainsKey('NowUtc')) { $NowUtc = [datetime]::UtcNow }
    $now = $NowUtc.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture)

    $launcherSettings = Join-Path (Join-Path $SuiteRoot 'app-packager-suite') 'suite.settings.json'
    $appPrefs = Join-Path $AppPackagerRoot 'AppPackager.preferences.json'
    $site = Resolve-SuiteMigrationSite -SiteCode $SiteCode -LauncherSettings $launcherSettings -AppPrefs $appPrefs
    $dry = [bool]$DryRun
    if (-not $site.Code) {
        return [pscustomobject]@{ DryRun = $dry; SiteCode = $null; SiteFolder = $null; Outcome = 'NothingMigrated'; Reason = $site.Reason; Items = @() }
    }

    $siteCode = $site.Code
    $siteFolder = Get-SuiteSiteFolder -SiteCode $siteCode -DataRoot $DataRoot
    $marker = Read-SuiteMigrationMarker -Path (Join-Path $siteFolder 'migration.json')
    $items = New-Object System.Collections.Generic.List[object]
    $candidates = New-Object System.Collections.Generic.List[object]
    $dropped = New-Object System.Collections.Generic.List[string]
    $failed = $false

    # site.json: identity, written once. An existing valid file stays as it is.
    $siteJson = Join-Path $siteFolder 'site.json'
    $provider = ''
    $l = Read-SuiteMigrationJson -Path $launcherSettings
    if ($l -and $l.SMSProvider -and (-not $l.SiteCode -or ([string]$l.SiteCode).ToUpperInvariant() -eq $siteCode)) { $provider = [string]$l.SMSProvider }
    $lock = $null
    if (-not $dry) {
        $lock = Enter-SuiteFileLock -Path $siteJson
        if (-not $lock) {
            $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson '' 'Failed' 'another process holds site.json'))
            return [pscustomobject]@{ DryRun = $dry; SiteCode = $siteCode; SiteFolder = $siteFolder; Outcome = 'Failed'; Reason = ''; Items = $items.ToArray() }
        }
    }
    try {
        if (Test-Path -LiteralPath $siteJson) {
            $existingSite = Read-SuiteMigrationJson -Path $siteJson
            if ($existingSite -and [string]$existingSite.siteCode -ceq $siteCode) {
                $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson (Get-SuiteMigrationHash $siteJson) 'AlreadyDone' 'exists'))
            }
            else { $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson '' 'Conflict' 'site.json exists for another site code or is not valid JSON; kept')) }
        }
        else {
            $providers = @(); if ($provider) { $providers = @($provider) }
            $node = [ordered]@{ schemaVersion = 1; siteCode = $siteCode; providers = $providers; createdUtc = $now; lastUsedUtc = $now; migratedFrom = 'legacy-single-site' }
            $bytes = ConvertTo-SuiteMigrationJsonBytes -Object $node
            $h = Get-SuiteMigrationBytesHash $bytes
            if ($dry) { $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson $h 'Planned')) }
            else {
                try { Write-SuiteMigrationVerified -Destination $siteJson -Bytes $bytes -ExpectedHash $h -Hook $Hook; $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson $h 'Copied')) }
                catch [System.IO.InvalidDataException], [System.IO.IOException], [System.UnauthorizedAccessException] {
                    $items.Add((New-SuiteMigrationItem 'site.json' 'site' '(identity)' $siteJson '' 'Failed' $_.Exception.Message))
                    return [pscustomobject]@{ DryRun = $dry; SiteCode = $siteCode; SiteFolder = $siteFolder; Outcome = 'Failed'; Reason = ''; Items = $items.ToArray() }
                }
            }
        }
    }
    finally { Exit-SuiteFileLock -Lock $lock }

    $addMerge = {
        # For a marker record without a key list. $unproven: owned keys that a record of this source does not show as
        # copied. $launcher: the launcher settings, whose record shows SiteCode and SMSProvider also under another source.
        param($id, $source, $destination, $owned, $unproven, $launcher)
        if ($owned.Count -gt 0) {
            $candidates.Add([pscustomobject]@{ Id = $id; Source = $source; Destination = $destination; Owned = $owned; Kind = 'merge'; Detail = ''; Unproven = @($unproven); Launcher = [string]$launcher })
        }
    }
    $settingsOwned = [ordered]@{}
    $stateOwned = [ordered]@{}
    # A source that names another site is not copied into this site folder. It needs its own run with that site code.
    $otherSite = {
        param($id, $source, $code)
        if ($code -and ([string]$code).ToUpperInvariant() -ne $siteCode) {
            $items.Add((New-SuiteMigrationItem $id 'site' $source '' '' 'Blocked' "the source is configured for site $code, not $siteCode; run the migration with -SiteCode $code"))
            return $true
        }
        return $false
    }

    # PowerShell app preferences: site fields, site names, share root.
    $pp = Read-SuiteMigrationJson -Path $appPrefs
    if ($Tool) { $pp = $null }
    if ($pp -and (& $otherSite 'ps.site-fields' $appPrefs $pp.SiteCode)) { $pp = $null }
    if ($pp) {
        foreach ($k in 'SiteCode', 'ProviderMachineName', 'FileShareRoot', 'ContentDistribution', 'Wsus') { if ($pp.PSObject.Properties[$k]) { $settingsOwned[$k] = $pp.$k } }
    }
    # Version Monitor: site code and server only. The same file holds the NVD key and a webhook URL; they are never read.
    $vm = Read-SuiteMigrationJson -Path (Join-Path $AppPackagerRoot 'VersionMonitor\monitor-config.json')
    if ($Tool) { $vm = $null }
    if ($vm -and $vm.MECM -and (& $otherSite 'ps.version-monitor' (Join-Path $AppPackagerRoot 'VersionMonitor\monitor-config.json') $vm.MECM.SiteCode)) { $vm = $null }
    if ($vm -and $vm.MECM) {
        $v = [ordered]@{}
        if ($vm.MECM.SiteCode) { $v['SiteCode'] = [string]$vm.MECM.SiteCode }
        if ($vm.MECM.ServerFQDN) { $v['ServerFQDN'] = [string]$vm.MECM.ServerFQDN }
        if ($v.Count -gt 0) { $settingsOwned['VersionMonitor'] = [pscustomobject]$v }
    }
    # Suite launcher: site code and SMS Provider. A key that the PowerShell app already gave keeps the first value.
    if ($Tool -and $Tool -ne 'app-packager-suite') { $l = $null }
    if ($l -and (& $otherSite 'suite.launcher-site' $launcherSettings $l.SiteCode)) { $l = $null }
    if ($l) { foreach ($k in 'SiteCode', 'SMSProvider') { if ($l.PSObject.Properties[$k] -and [string]$l.$k -and -not $settingsOwned.Contains($k)) { $settingsOwned[$k] = $l.$k } } }

    # Packager history: ConfigMgr check state per packager.
    $histPath = Join-Path (Join-Path $LocalRoot 'AppPackager') 'app-history.json'
    $hist = Read-SuiteMigrationJson -Path $histPath
    if ($Tool) { $hist = $null }
    if ($hist) {
        foreach ($p in @($hist.PSObject.Properties)) {
            $e = $p.Value
            if ($e -and ($e.PSObject.Properties['LastCmVersion'] -or $e.PSObject.Properties['LastCmChecked'])) {
                $o = [ordered]@{}
                foreach ($k in 'LastCmVersion', 'LastCmChecked') { if ($e.PSObject.Properties[$k]) { $o[$k] = $e.$k } }
                $stateOwned[$p.Name] = [pscustomobject]$o
            }
        }
    }
    foreach ($ownedSet in @($settingsOwned, $stateOwned)) {
        foreach ($k in @($ownedSet.Keys)) { foreach ($d in @(Remove-SuiteMigrationSecret -Node $ownedSet[$k] -Path ($k + '.'))) { $dropped.Add($d) } }
    }
    $settingsPrimary = $launcherSettings
    # A record without keys never shows that the Version Monitor keys were copied: they exist only with a monitor configuration.
    $unproven = @('VersionMonitor')
    if ($pp) { $settingsPrimary = $appPrefs }
    & $addMerge 'ps.site-fields' $settingsPrimary (Join-Path $siteFolder 'settings.json') $settingsOwned $unproven $launcherSettings
    & $addMerge 'ps.last-cm-version' $histPath (Join-Path (Join-Path $siteFolder 'state') 'app-state.json') $stateOwned

    $addFile = {
        param($id, $source, $destination)
        if (Test-Path -LiteralPath $source -PathType Leaf) { $candidates.Add([pscustomobject]@{ Id = $id; Source = $source; Destination = $destination; Owned = $null; Kind = 'file'; Detail = '' }) }
    }
    $addFolder = {
        param($id, $sourceDir, $destDir, $note)
        if (-not (Test-Path -LiteralPath $sourceDir -PathType Container)) { return }
        if ((Get-Item -LiteralPath $sourceDir -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) {
            $items.Add((New-SuiteMigrationItem $id 'site' $sourceDir '' '' 'Blocked' 'the folder is a junction or symbolic link')); return
        }
        $rootLen = $sourceDir.TrimEnd('\').Length + 1
        # Walk by hand: Windows PowerShell 5.1 follows junctions with -Recurse. A linked folder or file is blocked.
        $files = New-Object System.Collections.Generic.List[object]
        $stack = New-Object System.Collections.Generic.Stack[string]
        $stack.Push($sourceDir)
        while ($stack.Count -gt 0) {
            $dir = $stack.Pop()
            foreach ($e in @(Get-ChildItem -LiteralPath $dir -Force)) {
                if ($e.Attributes -band [IO.FileAttributes]::ReparsePoint) { $items.Add((New-SuiteMigrationItem $id 'site' $e.FullName '' '' 'Blocked' 'the path is a junction or symbolic link')); continue }
                if ($e.PSIsContainer) { $stack.Push($e.FullName) } else { $files.Add($e) }
            }
        }
        foreach ($f in @($files | Sort-Object FullName)) {
            $rel = $f.FullName.Substring($rootLen)
            if ($note -like 'sessions*') {
                $sj = Read-SuiteMigrationJson -Path $f.FullName
                if ($sj -and $sj.SiteCode -and ([string]$sj.SiteCode).ToUpperInvariant() -ne $siteCode) {
                    $items.Add((New-SuiteMigrationItem $id 'site' $f.FullName '' '' 'Blocked' "the session names site $($sj.SiteCode), not $siteCode; run the migration with -SiteCode $($sj.SiteCode)"))
                    continue
                }
                if ($note -eq 'sessions-other-site' -and -not ($sj -and $sj.SiteCode)) {
                    $items.Add((New-SuiteMigrationItem $id 'site' $f.FullName '' '' 'Blocked' "the session names no site and the preferences of Pivots and Scripts name another site than $siteCode"))
                    continue
                }
            }
            $candidates.Add([pscustomobject]@{ Id = $id; Source = $f.FullName; Destination = (Join-Path $destDir $rel); Owned = $null; Kind = 'file'; Detail = '' })
        }
    }
    $apLocal = Join-Path $LocalRoot 'AppPackager'
    if (-not $Tool) {
        & $addFile 'ps.check-cm-result' (Join-Path $apLocal 'CheckConfigMgrResult.csv') (Join-Path $siteFolder 'results\CheckConfigMgrResult.csv')
        & $addFile 'ps.check-cm-result' (Join-Path $apLocal 'CheckConfigMgrResult.json') (Join-Path $siteFolder 'results\CheckConfigMgrResult.json')
    }

    # Tools. Each tool folder is <SuiteRoot>\<tool>. Prefs keep their site keys only, in tools\<tool>\prefs.json.
    $tools = @(
        @{ Id = 'suite.site-hygiene'; Tool = 'site-hygiene'; Prefs = 'SiteHygiene.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider', 'SQLServer')
            Files = @(@('lastscan.json', 'lastscan.json'), @('suppressions.json', 'suppressions.json'), @('SiteHygiene.lastscan.json', 'lastscan.json'), @('SiteHygiene.suppressions.json', 'suppressions.json')); Folders = @(@('History', 'history'), @('Reports', 'reports')) }
        @{ Id = 'suite.deployment-helper'; Tool = 'deployment-helper'; Prefs = 'DeploymentHelper.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider')
            Files = @(, @('Logs\deployment-audit.jsonl', 'deployment-audit.jsonl')); Folders = @(@('Rings', 'rings'), @('Rollouts', 'rollouts')) }
        @{ Id = 'suite.update-planner-waves'; Tool = 'update-planner'; Prefs = 'UpdatePlanner.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider', 'Waves')
            Files = @(); Folders = @() }
        @{ Id = 'suite.update-planner-reports'; Tool = 'update-planner'; Prefs = $null; PrefKeys = @()
            Files = @(, @('Logs\update-planner-actions.jsonl', 'update-planner-actions.jsonl')); Folders = @(, @('Reports', 'reports')) }
        @{ Id = 'suite.device-inspector'; Tool = 'device-inspector'; Prefs = 'DeviceInspector.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider', 'LastDevice')
            Files = @(, @('Logs\DeviceInspector-actions.log', 'DeviceInspector-actions.log')); Folders = @(, @('Reports', 'reports')) }
        @{ Id = 'suite.collection-manager'; Tool = 'collection-manager'; Prefs = 'CollectionManager.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider'); Files = @(); Folders = @(, @('Reports', 'reports')) }
        @{ Id = 'suite.collection-and-compliance-manager'; Tool = 'collection-and-compliance-manager'; Prefs = 'CCM.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider'); Files = @(); Folders = @(, @('Reports', 'reports')) }
        @{ Id = 'suite.maintenance-window-manager'; Tool = 'maintenance-window-manager'; Prefs = 'MaintWindowMgr.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider'); Files = @(); Folders = @(, @('Reports', 'reports')) }
        @{ Id = 'suite.dp-content-manager'; Tool = 'dp-content-manager'; Prefs = 'DPContentMgr.prefs.json'; PrefKeys = @('SiteCode', 'SMSProvider'); Files = @(); Folders = @(, @('Reports', 'reports')) }
    )
    # A tool whose prefs name another site holds that site's data: its files and folders have no site field, so none of
    # them go into this site folder. A tool with no prefs, or prefs with no site code, belongs to the site that migrates.
    $otherTools = @{}
    foreach ($t in @($tools | Where-Object { $_.Prefs -and (-not $Tool -or $_.Tool -eq $Tool) })) {
        $pj0 = Read-SuiteMigrationJson -Path (Join-Path (Join-Path $SuiteRoot $t.Tool) $t.Prefs)
        if ($pj0 -and $pj0.SiteCode -and ([string]$pj0.SiteCode).ToUpperInvariant() -ne $siteCode) { $otherTools[$t.Tool] = $true }
    }
    foreach ($t in @($tools | Where-Object { -not $Tool -or $_.Tool -eq $Tool })) {
        $toolDir = Join-Path $SuiteRoot $t.Tool
        $dest = Get-SuiteSiteFolder -SiteCode $siteCode -Tool $t.Tool -DataRoot $DataRoot
        if ($t.Prefs) {
            $prefsPath = Join-Path $toolDir $t.Prefs
            $pj = Read-SuiteMigrationJson -Path $prefsPath
            if ($pj -and (& $otherSite $t.Id $prefsPath $pj.SiteCode)) { $pj = $null; $otherTools[$t.Tool] = $true }
            if ($pj) {
                $owned = [ordered]@{}
                foreach ($k in $t.PrefKeys) { if ($pj.PSObject.Properties[$k] -and $null -ne $pj.$k -and "$($pj.$k)" -ne '') { $owned[$k] = $pj.$k } }
                foreach ($k in @($owned.Keys)) { foreach ($d in @(Remove-SuiteMigrationSecret -Node $owned[$k] -Path ($k + '.'))) { $dropped.Add($d) } }
                & $addMerge $t.Id $prefsPath (Join-Path $dest 'prefs.json') $owned
            }
        }
        if ($otherTools.ContainsKey($t.Tool)) { continue }
        foreach ($f in $t.Files) {
            # Two old names can give one destination. Then the file with the tool name is the only source: with two
            # sources, the marker records one, and a copy that the user removed comes back from the other.
            if ($f[0] -eq $f[1] -and @($t.Files | Where-Object { $_[0] -ne $f[0] -and $_[1] -eq $f[1] -and (Test-Path -LiteralPath (Join-Path $toolDir $_[0]) -PathType Leaf) }).Count) { continue }
            & $addFile $t.Id (Join-Path $toolDir $f[0]) (Join-Path $dest $f[1])
        }
        foreach ($d in $t.Folders) { & $addFolder $t.Id (Join-Path $toolDir $d[0]) (Join-Path $dest $d[1]) '' }
    }
    if (-not $Tool -or $Tool -eq 'pivots-and-scripts') {
        $pivotsRoot = Join-Path (Join-Path $LocalRoot 'SignalRidgeLabs') 'PivotsAndScripts'
        $pivotsDest = Get-SuiteSiteFolder -SiteCode $siteCode -Tool 'pivots-and-scripts' -DataRoot $DataRoot
        # Pivots and Scripts keeps its preferences in its data root, not beside the script. Only the site keys are copied.
        # They are read first: a session with no site field belongs to the site that they name.
        $pivotsPrefsPath = Join-Path $pivotsRoot 'preferences.json'
        $pivotsPrefs = Read-SuiteMigrationJson -Path $pivotsPrefsPath
        $sessions = 'sessions'
        if ($pivotsPrefs -and (& $otherSite 'suite.pivots-prefs' $pivotsPrefsPath $pivotsPrefs.SiteCode)) { $pivotsPrefs = $null; $sessions = 'sessions-other-site' }
        & $addFolder 'suite.pivots-sessions' (Join-Path $pivotsRoot 'Sessions') (Join-Path $pivotsDest 'sessions') $sessions
        if ($pivotsPrefs) {
            $pivotsOwned = [ordered]@{}
            foreach ($k in 'SiteCode', 'SMSProvider') { if ($pivotsPrefs.PSObject.Properties[$k] -and "$($pivotsPrefs.$k)" -ne '') { $pivotsOwned[$k] = $pivotsPrefs.$k } }
            & $addMerge 'suite.pivots-prefs' $pivotsPrefsPath (Join-Path $pivotsDest 'prefs.json') $pivotsOwned
        }
    }

    # Process. A failure stops the run: the old files stay in use and nothing later is copied.
    $done = New-Object System.Collections.Generic.List[object]
    foreach ($c in $candidates) {
        if ($failed) { break }
        $item = Invoke-SuiteMigrationCandidate -Candidate $c -DryRun:$dry -Hook $Hook -Marker $marker
        $items.Add($item)
        if ($item.Status -eq 'Failed') { $failed = $true }
        $keys = $null
        if ($item.PSObject.Properties['MarkerKeys']) { $keys = @($item.MarkerKeys) }
        if (-not $dry -and ($item.Status -eq 'Copied' -or $item.Status -eq 'AlreadyDone' -or $null -ne $keys)) {
            $done.Add([pscustomobject]@{ id = $item.Id; source = $item.Source; destination = $item.Destination; sha256 = $item.Sha256; keys = $keys })
            if ($item.Status -eq 'Copied') { Write-SuiteMigrationMarker -SiteFolder $siteFolder -Previous $marker -Done $done.ToArray() -Complete $false -Now $now }
        }
        if (-not $dry -and $item.Status -eq 'Copied' -and $Hook) { & $Hook 'item-done' $c.Destination }
    }

    if (-not $Tool) { foreach ($id in $script:SuiteMigrationNoSourceIds) { $items.Add((New-SuiteMigrationItem $id 'site' '(no source exists today)' '' '' 'NotPresent' 'written by a later release')) } }
    if (-not $Tool) { foreach ($id in $script:SuiteMigrationGlobalIds) { $items.Add((New-SuiteMigrationItem $id 'global' '(stays where it is)' '' '' 'GlobalStays' 'not copied')) } }
    if (-not $Tool) { foreach ($id in $script:SuiteMigrationSecretIds) { $items.Add((New-SuiteMigrationItem $id 'secret' '(never copied)' '' '' 'SecretNotCopied' 'secrets are never copied into a site folder')) } }
    if ($dropped.Count -gt 0) { $items.Add((New-SuiteMigrationItem 'settings' 'secret' '(site copy)' '' '' 'SecretNotCopied' ('dropped from the site copy: ' + (($dropped | Select-Object -Unique) -join ', ')))) }

    $copied = @($items | Where-Object { $_.Status -eq 'Copied' }).Count
    $problems = @($items | Where-Object { $_.Status -eq 'Conflict' -or $_.Status -eq 'Blocked' }).Count
    $changedSource = @($items | Where-Object { $_.Status -eq 'SourceChanged' }).Count
    if ($failed) { $outcome = 'Failed' }
    elseif ($dry) { $outcome = 'DryRun' }
    elseif ($copied -gt 0) { if ($problems) { $outcome = 'MigratedWithConflicts' } else { $outcome = 'Migrated' } }
    else { if ($problems -or $changedSource) { $outcome = 'NothingChangedWithConflicts' } else { $outcome = 'NothingChanged' } }
    # With an open problem the marker stays incomplete. It still records what is in place, so a later run does not copy it.
    if (-not $dry -and -not $failed -and ($problems -eq 0 -or $done.Count -gt 0)) {
        Write-SuiteMigrationMarker -SiteFolder $siteFolder -Previous $marker -Done $done.ToArray() -Complete ($problems -eq 0) -Now $now
    }
    return [pscustomobject]@{ DryRun = $dry; SiteCode = $siteCode; SiteFolder = $siteFolder; Outcome = $outcome; Reason = ''; Items = $items.ToArray() }
}

function Test-SuiteMigrationRecorded {
    # True when the marker records that this source is in place at this destination, from this run or an earlier one.
    param($Candidate, $Marker)
    return (@($Marker.Items | Where-Object { $_.destination -ieq $Candidate.Destination -and $_.source -ieq $Candidate.Source }).Count -gt 0)
}

function New-SuiteMigrationKeptItem {
    # The destination of an earlier copy is gone or differs. The user or a tool did that, or the old file changed since.
    param($Candidate, [string]$Sha256)
    return (New-SuiteMigrationItem $Candidate.Id 'site' $Candidate.Source $Candidate.Destination $Sha256 'SourceChanged' 'copied earlier; kept as it is now')
}

function Invoke-SuiteMigrationCandidate {
    param($Candidate, [switch]$DryRun, [scriptblock]$Hook, $Marker)
    $c = $Candidate
    try {
        if ($c.Kind -eq 'merge') { return (Invoke-SuiteMigrationMerge -Candidate $c -DryRun:$DryRun -Hook $Hook -Marker $Marker) }
        $srcHash = Get-SuiteMigrationHash -Path $c.Source
        $detail = [string]$c.Detail
        $recorded = Test-SuiteMigrationRecorded -Candidate $c -Marker $Marker
        if (Test-Path -LiteralPath $c.Destination -PathType Leaf) {
            $destHash = Get-SuiteMigrationHash -Path $c.Destination
            if ($destHash -eq $srcHash) { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $srcHash 'AlreadyDone' $detail) }
            if ($recorded) { return (New-SuiteMigrationKeptItem -Candidate $c -Sha256 $srcHash) }
            return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $srcHash 'Conflict' "the destination exists with different content (SHA-256 $destHash); both are kept")
        }
        if ($recorded) { return (New-SuiteMigrationKeptItem -Candidate $c -Sha256 $srcHash) }
        if (Test-Path -LiteralPath $c.Destination -PathType Container) { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $srcHash 'Conflict' 'the destination is a folder; kept') }
        if ($DryRun) { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $srcHash 'Planned' $detail) }
        Copy-SuiteMigrationVerified -Source $c.Source -Destination $c.Destination -ExpectedHash $srcHash -Hook $Hook
        return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $srcHash 'Copied' $detail)
    }
    catch [System.IO.InvalidDataException] { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination '' 'Failed' $_.Exception.Message) }
    catch [System.IO.IOException] { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination '' 'Failed' $_.Exception.Message) }
    catch [System.UnauthorizedAccessException] { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination '' 'Failed' $_.Exception.Message) }
}

function Invoke-SuiteMigrationMerge {
    # A JSON file that another app or an earlier run may have written. An owned key is added when absent, accepted when
    # equal and a conflict when different. Existing keys are kept. Nothing is written when any key conflicts.
    # A key that an earlier run put in place is left as it is now: not added again, and not a conflict.
    param($Candidate, [switch]$DryRun, [scriptblock]$Hook, $Marker)
    $c = $Candidate
    $owned = $c.Owned
    $ownedHash = Get-SuiteMigrationBytesHash (ConvertTo-SuiteMigrationJsonBytes -Object ([pscustomobject]$owned))
    $placed = New-Object System.Collections.Generic.List[string]
    foreach ($m in @($Marker.Items | Where-Object { $_.destination -ieq $c.Destination })) {
        if ($null -ne $m.keys) { foreach ($key in $m.keys) { $placed.Add($key) } }
        elseif ($m.source -ieq $c.Source) { foreach ($key in $owned.Keys) { if ($c.Unproven -notcontains $key) { $placed.Add($key) } } }
        elseif ($c.Launcher -and $m.source -ieq $c.Launcher) { foreach ($key in 'SiteCode', 'SMSProvider') { if ($owned.Contains($key)) { $placed.Add($key) } } }
        # A record of the app preferences shows SiteCode. It shows no SMSProvider: that key comes from the launcher settings.
        elseif ($c.Launcher -and $m.id -ceq 'ps.site-fields' -and [IO.Path]::GetFileName([string]$m.source) -ieq 'AppPackager.preferences.json') { if ($owned.Contains('SiteCode')) { $placed.Add('SiteCode') } }
    }
    $new = @($owned.Keys | Where-Object { $placed -notcontains $_ })
    # The record lists only keys that a record lists or that this run owns.
    $listed = New-Object System.Collections.Generic.List[string]
    foreach ($m in @($Marker.Items | Where-Object { $_.destination -ieq $c.Destination -and $null -ne $_.keys })) { foreach ($key in $m.keys) { $listed.Add($key) } }
    $record = @(@($listed.ToArray()) + @($owned.Keys) | Sort-Object -Unique)
    if (-not (Test-Path -LiteralPath $c.Destination -PathType Leaf)) {
        if (-not $new.Count) { return (New-SuiteMigrationKeptItem -Candidate $c -Sha256 $ownedHash) }
        $part = [ordered]@{}
        foreach ($key in $new) { $part[$key] = $owned[$key] }
        $bytes = ConvertTo-SuiteMigrationJsonBytes -Object ([pscustomobject]$part)
        $hash = Get-SuiteMigrationBytesHash $bytes
        if ($DryRun) { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $hash 'Planned' ('keys: ' + ($new -join ', '))) }
        Write-SuiteMigrationVerified -Destination $c.Destination -Bytes $bytes -ExpectedHash $hash -Hook $Hook
        return (Add-SuiteMigrationMarkerKey -Item (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $hash 'Copied' ('keys: ' + ($new -join ', '))) -Key $record)
    }
    $existing = Read-SuiteMigrationJson -Path $c.Destination
    if ($null -eq $existing -or $existing -isnot [pscustomobject]) {
        if (-not $new.Count) { return (New-SuiteMigrationKeptItem -Candidate $c -Sha256 $ownedHash) }
        return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $ownedHash 'Conflict' 'the destination exists and is not a JSON object; kept')
    }
    $conflicts = @(); $toAdd = @()
    foreach ($key in $owned.Keys) {
        if (-not $existing.PSObject.Properties[$key]) { $toAdd += $key }
        elseif ((ConvertTo-SuiteMigrationCanonical $existing.$key) -ne (ConvertTo-SuiteMigrationCanonical $owned[$key])) { $conflicts += $key }
    }
    if (-not $conflicts.Count -and -not $toAdd.Count) {
        return (Add-SuiteMigrationMarkerKey -Item (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination (Get-SuiteMigrationHash -Path $c.Destination) 'AlreadyDone') -Key $record)
    }
    $newConflicts = @($conflicts | Where-Object { $new -contains $_ })
    if ($newConflicts.Count) {
        return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $ownedHash 'Conflict' ('the destination has other values for: ' + ($newConflicts -join ', ') + '; both are kept'))
    }
    $toAdd = @($toAdd | Where-Object { $new -contains $_ })
    if (-not $toAdd.Count) {
        $kept = New-SuiteMigrationKeptItem -Candidate $c -Sha256 $ownedHash
        if ($new.Count) { $kept = Add-SuiteMigrationMarkerKey -Item $kept -Key $record }
        return $kept
    }
    foreach ($key in $toAdd) { Add-Member -InputObject $existing -NotePropertyName $key -NotePropertyValue $owned[$key] }
    $bytes = ConvertTo-SuiteMigrationJsonBytes -Object $existing
    $hash = Get-SuiteMigrationBytesHash $bytes
    if ($DryRun) { return (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $hash 'Planned' ('adds keys: ' + ($toAdd -join ', '))) }
    Write-SuiteMigrationVerified -Destination $c.Destination -Bytes $bytes -ExpectedHash $hash -Hook $Hook -Overwrite
    return (Add-SuiteMigrationMarkerKey -Item (New-SuiteMigrationItem $c.Id 'site' $c.Source $c.Destination $hash 'Copied' ('adds keys: ' + ($toAdd -join ', '))) -Key $record)
}

function Add-SuiteMigrationMarkerKey {
    # The keys that the marker records for this item.
    param($Item, [string[]]$Key)
    Add-Member -InputObject $Item -NotePropertyName MarkerKeys -NotePropertyValue $Key
    return $Item
}

function Format-SuiteSiteMigrationReport {
    <#
    .SYNOPSIS
        Text of a migration report: one row per item with status, scope, source, destination and hash.
    #>
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)]$Report)
    $sb = New-Object System.Text.StringBuilder
    $mode = 'run'; if ($Report.DryRun) { $mode = 'dry run' }
    [void]$sb.AppendLine(('Site data migration ({0}): {1}' -f $mode, $Report.Outcome))
    if ($Report.SiteCode) { [void]$sb.AppendLine(('Site: {0}  Folder: {1}' -f $Report.SiteCode, $Report.SiteFolder)) }
    if ($Report.Reason) { [void]$sb.AppendLine($Report.Reason) }
    foreach ($i in $Report.Items) {
        $dest = '-'; if ($i.Destination) { $dest = $i.Destination }
        $hash = '-'; if ($i.Sha256) { $hash = $i.Sha256 }
        $detail = ''; if ($i.Detail) { $detail = ' | ' + $i.Detail }
        [void]$sb.AppendLine(('{0,-15} {1,-6} {2} | {3} -> {4} | {5}{6}' -f $i.Status, $i.Scope, $i.Id, $i.Source, $dest, $hash, $detail))
    }
    return $sb.ToString()
}
#endregion
