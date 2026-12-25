#Requires -Version 5.1
<#
.SYNOPSIS
    Scheduled entry point for the CVE monitor.

.DESCRIPTION
    Reads monitor-config.json beside this script and starts the application
    in batch mode with -CveReport. The run refreshes the latest and the
    ConfigMgr versions of every packager, looks up the CVEs that the update
    of each stale application fixes, writes the report in every format, and
    notifies through the drop folder and the webhook. It shares
    app-history.json and the CVE cache with the GUI, so the next interactive
    session shows the same versions and counts.

    Every parameter here overrides the value from the config file.

    The NVD API key is saved protected for this computer (DPAPI, local
    machine scope) in NVD.ApiKeyProtected. Each Windows account on this
    computer can read it, so a scheduled task can run under another account.
    A key typed in NVD.ApiKey is used, protected and removed from NVD.ApiKey
    on the next run. A plain key that cannot be protected stays and is used.

.PARAMETER ConfigPath
    Path to monitor-config.json. Defaults to the file beside this script. A
    missing file is created with default values on the first run.

.PARAMETER SkipLatest
    Do not query the vendors; use the latest versions from app-history.json.

.PARAMETER SkipMECM
    Do not query ConfigMgr; use the ConfigMgr versions from app-history.json.

.PARAMETER SkipNVD
    Do not look CVEs up. The report still shows the results of earlier
    lookups from the cache; each one is marked 'From the cache' and the
    summary counts them apart.

.PARAMETER Apps
    Packager base names (package-chrome, package-7zip) to limit the run.

.PARAMETER OutputFolder
    Folder for the report files. Defaults to Report.OutputFolder from the
    config, then to Logs\Reports under the application folder.

.EXAMPLE
    .\Start-VersionMonitor.ps1

.EXAMPLE
    .\Start-VersionMonitor.ps1 -SkipMECM -SkipNVD

.EXAMPLE
    .\Start-VersionMonitor.ps1 -Apps package-chrome, package-firefox -SkipLatest
#>

[CmdletBinding()]
param(
    # $PSScriptRoot is empty inside a parameter default under Windows
    # PowerShell 5.1 with -File; the path is resolved below.
    [string]$ConfigPath = '',
    [switch]$SkipLatest,
    [switch]$SkipMECM,
    [switch]$SkipNVD,
    [string[]]$Apps,
    [Alias('OutputPath')][string]$OutputFolder,
    [string]$LogPath,
    # Accepted from earlier scheduled tasks; the simulation mode is gone.
    [switch]$SimulateStale,
    [string]$OverridesPath
)

if ($SimulateStale -or $OverridesPath) {
    Write-Warning 'The simulation mode (-SimulateStale, -OverridesPath) is no longer supported; the run continues without it.'
}

function ConvertTo-MonitorProtectedText {
    <#
    .SYNOPSIS
        Protects a text for this computer (DPAPI, local machine scope) and returns the protected text as hexadecimal digits.
        Each Windows account on this computer can read it. An empty text gives an empty text.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    # Windows PowerShell 5.1 needs the assembly loaded; PowerShell 7 finds the type without it.
    try { Add-Type -AssemblyName System.Security -ErrorAction Stop } catch { $null = $_ }
    $plainBytes = [System.Text.Encoding]::Unicode.GetBytes($Text.Trim())
    try {
        $protectedBytes = [System.Security.Cryptography.ProtectedData]::Protect($plainBytes, $null, [System.Security.Cryptography.DataProtectionScope]::LocalMachine)
        return ([System.BitConverter]::ToString($protectedBytes) -replace '-', '').ToLowerInvariant()
    }
    finally { [Array]::Clear($plainBytes, 0, $plainBytes.Length) }
}

function ConvertFrom-MonitorProtectedText {
    <#
    .SYNOPSIS
        Gives back the text that ConvertTo-MonitorProtectedText protected on this computer. It also reads a text that an earlier
        version protected for the current Windows account. A text of another computer, a text that an earlier version protected
        for another account, or a text that is not protected text, gives an empty text.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Protected)
    if ([string]::IsNullOrWhiteSpace($Protected)) { return '' }
    $hex = $Protected.Trim()
    if ($hex -match '\A(?:[0-9a-fA-F]{2})+\z') {
        try {
            try { Add-Type -AssemblyName System.Security -ErrorAction Stop } catch { $null = $_ }
            $protectedBytes = New-Object byte[] ($hex.Length / 2)
            for ($index = 0; $index -lt $protectedBytes.Length; $index++) { $protectedBytes[$index] = [Convert]::ToByte($hex.Substring($index * 2, 2), 16) }
            # Windows reads the scope from the protected data: the same call reads the local machine scope and the current user scope.
            $plainBytes = [System.Security.Cryptography.ProtectedData]::Unprotect($protectedBytes, $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
            try { return [System.Text.Encoding]::Unicode.GetString($plainBytes) }
            finally { [Array]::Clear($plainBytes, 0, $plainBytes.Length) }
        }
        catch { <# Not data that this account can read on this computer; the read of the earlier version below is the last attempt. #> $null = $_ }
    }
    try {
        $secure = ConvertTo-SecureString -String $hex -ErrorAction Stop
        $pointer = [Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($secure)
        try { return [Runtime.InteropServices.Marshal]::PtrToStringUni($pointer) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer) }
    }
    catch { return '' }
}

function Set-MonitorNvdProtectedKey {
    <#
    .SYNOPSIS
        Puts the key, protected for this computer, in NVD.ApiKeyProtected of the config object, with the scope name in
        NVD.ApiKeyProtectedScope. Makes NVD.ApiKey empty. Does not write the file.
    #>
    param([Parameter(Mandatory)]$Nvd, [Parameter(Mandatory)][string]$Key)
    $newProtected = ConvertTo-MonitorProtectedText -Text $Key
    if (-not $newProtected) { throw 'Windows gave no protected text.' }
    # The key must come back from the protected text before the plain key leaves the file.
    if ((ConvertFrom-MonitorProtectedText -Protected $newProtected) -cne $Key.Trim()) { throw 'The protected text did not give the key back.' }
    foreach ($pair in @(@('ApiKeyProtected', $newProtected), @('ApiKeyProtectedScope', 'LocalMachine'))) {
        if ($Nvd.PSObject.Properties[$pair[0]]) { $Nvd.($pair[0]) = $pair[1] }
        else { $Nvd | Add-Member -NotePropertyName $pair[0] -NotePropertyValue $pair[1] }
    }
    if ($Nvd.PSObject.Properties['ApiKey']) { $Nvd.ApiKey = '' }
}

function Save-MonitorConfig {
    <#
    .SYNOPSIS
        Writes the config object to its file. The text goes to a temporary file first, so a failed write leaves the old file.
    #>
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][string]$ConfigPath)
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ConfigPath)
    $temporary = $target + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        if (Test-Path -LiteralPath $target) {
            # The temporary file gets the access rules of the config before the text is written.
            [System.IO.File]::WriteAllText($temporary, '')
            $rules = Get-Acl -LiteralPath $temporary -ErrorAction Stop
            $rules.SetSecurityDescriptorSddlForm((Get-Acl -LiteralPath $target -ErrorAction Stop).GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::Access), [System.Security.AccessControl.AccessControlSections]::Access)
            Set-Acl -LiteralPath $temporary -AclObject $rules -ErrorAction Stop
        }
        $Config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $temporary -Encoding UTF8 -ErrorAction Stop
        # File.Replace keeps the old file until the new file is in its place, and keeps the access rules of the old file.
        if (Test-Path -LiteralPath $target) { [System.IO.File]::Replace($temporary, $target, [NullString]::Value) }
        else { Move-Item -LiteralPath $temporary -Destination $target -ErrorAction Stop }
    }
    finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
    }
}

function Get-MonitorNvdApiKey {
    <#
    .SYNOPSIS
        Returns the NVD API key of the config, or an empty text.

    .DESCRIPTION
        A key in NVD.ApiKey (plain text, typed by the administrator or left by an earlier version) is used for this run. It is
        then saved protected for this computer in NVD.ApiKeyProtected, and NVD.ApiKey is made empty in the file. Each Windows
        account on this computer can read the protected key. When the key cannot be protected or the file cannot be written,
        the plain key stays in the file, is used, and a warning tells it.

        With no plain key, NVD.ApiKeyProtected is read. A key that an earlier version protected for the current Windows
        account is read and then saved protected for this computer; when the file cannot be written, the key is still used.
        A protected key of another computer, or one that an earlier version protected for another account, cannot be read: the
        run goes on without it, the file does not change, and a warning tells it. The key is never written to the output.
    #>
    param([AllowNull()]$Config, [Parameter(Mandatory)][string]$ConfigPath)

    if (-not $Config -or -not $Config.PSObject.Properties['NVD'] -or -not $Config.NVD) { return '' }
    $nvd = $Config.NVD
    $plain = ''
    if ($nvd.PSObject.Properties['ApiKey'] -and $null -ne $nvd.ApiKey) { $plain = ([string]$nvd.ApiKey).Trim() }
    $protected = ''
    if ($nvd.PSObject.Properties['ApiKeyProtected'] -and $null -ne $nvd.ApiKeyProtected) { $protected = ([string]$nvd.ApiKeyProtected).Trim() }
    $scope = ''
    if ($nvd.PSObject.Properties['ApiKeyProtectedScope'] -and $null -ne $nvd.ApiKeyProtectedScope) { $scope = ([string]$nvd.ApiKeyProtectedScope).Trim() }

    if ($plain) {
        try {
            Set-MonitorNvdProtectedKey -Nvd $nvd -Key $plain
            Save-MonitorConfig -Config $Config -ConfigPath $ConfigPath
            Write-Host '[monitor] The NVD API key of the config is now protected for this computer (NVD.ApiKeyProtected). Each Windows account on this computer can read it.'
        }
        catch {
            Write-Warning ('The NVD API key of the config could not be protected; the plain key stays in the file and is used. {0}' -f $_.Exception.Message)
        }
        return $plain
    }

    if ($protected) {
        $key = ConvertFrom-MonitorProtectedText -Protected $protected
        if (-not $key) {
            Write-Warning 'The NVD API key of the config was protected on another computer, or by an earlier version for another Windows account, and is not read. Type the key in NVD.ApiKey; the next run protects it for this computer.'
            return ''
        }
        if ($scope -ne 'LocalMachine') {
            # An earlier version protected the key for one account. This account can read it, so it is saved for the computer.
            try {
                Set-MonitorNvdProtectedKey -Nvd $nvd -Key $key
                Save-MonitorConfig -Config $Config -ConfigPath $ConfigPath
                Write-Host '[monitor] The NVD API key of the config is now protected for this computer (NVD.ApiKeyProtected). Each Windows account on this computer can read it.'
            }
            catch {
                Write-Warning ('The NVD API key of the config stays protected for this Windows account only; another account cannot read it. {0}' -f $_.Exception.Message)
            }
        }
        return $key
    }
    return ''
}

$ErrorActionPreference = 'Stop'
$scriptRoot = $PSScriptRoot
if (-not $scriptRoot) { $scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $ConfigPath) { $ConfigPath = Join-Path $scriptRoot 'monitor-config.json' }
$appRoot = Split-Path $scriptRoot -Parent
$entry = Join-Path $appRoot 'start-apppackager.ps1'
if (-not (Test-Path -LiteralPath $entry)) { throw "start-apppackager.ps1 not found at: $entry" }

if (-not (Test-Path -LiteralPath $ConfigPath)) {
    $default = [ordered]@{
        SchemaVersion = 2
        MECM = [ordered]@{ SiteCode = ''; ServerFQDN = '' }
        NVD = [ordered]@{ ApiKey = ''; ApiKeyProtected = ''; CacheTtlMinutes = 360 }
        Report = [ordered]@{ OutputFolder = ''; Formats = @('Html', 'Csv', 'Json', 'Xlsx', 'Markdown'); KeepReportDays = 90 }
        Logging = [ordered]@{ LogFolder = ''; KeepLogDays = 30 }
        Notifications = [ordered]@{ Enabled = $false; DropFolder = ''; WebhookUrl = ''; OnlyOnStale = $true }
    }
    $default | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
    Write-Host ('[monitor] Wrote default config: {0}' -f $ConfigPath)
}
$config = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json

$get = { param($obj, $name, $fallback) if ($obj -and $obj.PSObject.Properties[$name] -and $null -ne $obj.PSObject.Properties[$name].Value) { $obj.PSObject.Properties[$name].Value } else { $fallback } }

$logFolder = [string](& $get $config.Logging 'LogFolder' '')
if (-not $logFolder) { $logFolder = Join-Path $scriptRoot 'Logs' }
if (-not (Test-Path -LiteralPath $logFolder)) { New-Item -ItemType Directory -Path $logFolder -Force | Out-Null }
if (-not $LogPath) { $LogPath = Join-Path $logFolder ('VersionMonitor-{0}.log' -f (Get-Date -Format 'yyyyMMdd-HHmmss')) }

$keepLogDays = [int](& $get $config.Logging 'KeepLogDays' 30)
if ($keepLogDays -gt 0) {
    $cutoff = (Get-Date).AddDays(-$keepLogDays)
    Get-ChildItem -LiteralPath $logFolder -Filter 'VersionMonitor-*.log' -File -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt $cutoff } |
        ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue }
}

$arguments = @{
    BatchMode     = $true
    CveReport     = $true
    LogPath       = $LogPath
    ReportFormats = @(& $get $config.Report 'Formats' @('Html', 'Csv', 'Json', 'Xlsx', 'Markdown'))
    KeepReportDays = [int](& $get $config.Report 'KeepReportDays' 0)
}
$siteCode = [string](& $get $config.MECM 'SiteCode' '')
if ($siteCode) { $arguments['SiteCode'] = $siteCode }
$provider = [string](& $get $config.MECM 'ServerFQDN' '')
if ($provider) { $arguments['ProviderMachineName'] = $provider }
if (-not $OutputFolder) { $OutputFolder = [string](& $get $config.Report 'OutputFolder' '') }
if ($OutputFolder) { $arguments['ReportFolder'] = $OutputFolder }
if ($Apps) { $arguments['Apps'] = $Apps }
if ($SkipLatest) { $arguments['SkipLatest'] = $true }
if ($SkipMECM) { $arguments['SkipMecm'] = $true }
if ($SkipNVD) { $arguments['SkipCve'] = $true }

$apiKey = Get-MonitorNvdApiKey -Config $config -ConfigPath $ConfigPath
if ($apiKey -and -not $env:NVD_API_KEY) { $env:NVD_API_KEY = $apiKey }

$notify = $config.Notifications
if ($notify -and [bool](& $get $notify 'Enabled' $false)) {
    $drop = [string](& $get $notify 'DropFolder' '')
    $hook = [string](& $get $notify 'WebhookUrl' '')
    if ($drop) { $arguments['DropFolder'] = $drop }
    if ($hook) { $arguments['WebhookUrl'] = $hook }
    if (-not [bool](& $get $notify 'OnlyOnStale' $true)) { $arguments['NotifyAlways'] = $true }
}

& $entry @arguments
exit $LASTEXITCODE
