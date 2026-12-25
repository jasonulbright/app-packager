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

    The NVD API key is saved protected for the current Windows account
    (DPAPI) in NVD.ApiKeyProtected. A key typed in NVD.ApiKey is used,
    protected and removed from NVD.ApiKey on the next run.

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
        Protects a text for the current Windows account (DPAPI) and returns the protected text. An empty text gives an empty text.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '', Justification='The text is protected with DPAPI at once.')]
    param([AllowEmptyString()][AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    return (ConvertTo-SecureString -String $Text.Trim() -AsPlainText -Force | ConvertFrom-SecureString)
}

function ConvertFrom-MonitorProtectedText {
    <#
    .SYNOPSIS
        Gives back the text that ConvertTo-MonitorProtectedText protected for the current Windows account. A text of another
        account or another computer, or a text that is not protected text, gives an empty text.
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
        then saved protected in NVD.ApiKeyProtected, and NVD.ApiKey is made empty in the file. When the file cannot be written,
        the plain key stays and a warning tells it. With no plain key, NVD.ApiKeyProtected is read. A protected key of another
        account or another computer cannot be read: the run goes on without it and a warning tells it. The key is never written
        to the output.
    #>
    param([AllowNull()]$Config, [Parameter(Mandatory)][string]$ConfigPath)

    if (-not $Config -or -not $Config.PSObject.Properties['NVD'] -or -not $Config.NVD) { return '' }
    $nvd = $Config.NVD
    $plain = ''
    if ($nvd.PSObject.Properties['ApiKey'] -and $null -ne $nvd.ApiKey) { $plain = ([string]$nvd.ApiKey).Trim() }
    $protected = ''
    if ($nvd.PSObject.Properties['ApiKeyProtected'] -and $null -ne $nvd.ApiKeyProtected) { $protected = ([string]$nvd.ApiKeyProtected).Trim() }

    if ($plain) {
        try {
            $newProtected = ConvertTo-MonitorProtectedText -Text $plain
            if (-not $newProtected) { throw 'Windows gave no protected text.' }
            if ($nvd.PSObject.Properties['ApiKeyProtected']) { $nvd.ApiKeyProtected = $newProtected }
            else { $nvd | Add-Member -NotePropertyName ApiKeyProtected -NotePropertyValue $newProtected }
            $nvd.ApiKey = ''
            Save-MonitorConfig -Config $Config -ConfigPath $ConfigPath
            Write-Host ('[monitor] The NVD API key of the config is now protected for the Windows account {0} (NVD.ApiKeyProtected). Another account cannot read it.' -f [Environment]::UserName)
        }
        catch {
            Write-Warning ('The NVD API key of the config could not be protected; the plain key stays in the file. {0}' -f $_.Exception.Message)
        }
        return $plain
    }

    if ($protected) {
        $key = ConvertFrom-MonitorProtectedText -Protected $protected
        if (-not $key) {
            Write-Warning 'The NVD API key of the config was protected by another Windows account or on another computer and is not read. Type the key in NVD.ApiKey to save it for this account.'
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
