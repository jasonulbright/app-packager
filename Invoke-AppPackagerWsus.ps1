#Requires -Version 5.1

<#
.SYNOPSIS
    Manages the updates that AppPackager published to WSUS, without the GUI.

.DESCRIPTION
    The WSUS Updates window and this script call the same functions. The WSUS
    console never shows a locally published update, so this is how a script
    lists, approves, declines, expires and removes them.

    Commands:
      List              Writes one row per update: title, version, revision,
                        approvals with their deadlines, and state.
      Approve           Approves the updates for install on -Group.
      ApproveRemoval    Approves the updates for removal on -Group. WSUS
                        accepts this only for an update that supports removal
                        (an MSI update). An EXE update carries no uninstall
                        command and WSUS refuses it.
      Decline           Declines the updates. A declined update can be
                        approved again.
      Expire            Expires the updates for good.
      ExpireSuperseded  Expires every listed update that is superseded and not
                        expired.
      Remove            Declines the updates, deletes them from the WSUS
                        database and deletes their package folders.
      CleanUp           Runs the WSUS cleanup (local published content files,
                        expired updates) and deletes the package folders that
                        no update owns.
      Export            Writes the listed updates to the CSV file in -Path.

    Expire, ExpireSuperseded, Remove and CleanUp cannot be undone. They run
    only with -Yes. Without -Yes the script stops with exit code 1 and changes
    nothing. -WhatIf shows what the command would do and needs no -Yes.

    -UpdateId takes the package IDs from List. -DeadlineUtc applies to Approve
    and ApproveRemoval; a value without a time zone is read as UTC, and a
    date in the past means as soon as the client next checks in.

    The server comes from -Server, or from the Wsus section of the preferences
    file when -Server is not given. The exit code is 0 when every update
    succeeded and 1 when one failed or the call could not run.

.EXAMPLE
    .\Invoke-AppPackagerWsus.ps1 List -Server wsus01.contoso.com

.EXAMPLE
    .\Invoke-AppPackagerWsus.ps1 Approve -UpdateId 11111111-2222-3333-4444-555555555555 -Group Pilot -DeadlineUtc '2027-01-15 08:00'

.EXAMPLE
    .\Invoke-AppPackagerWsus.ps1 ExpireSuperseded -Server wsus01.contoso.com -WhatIf

.EXAMPLE
    .\Invoke-AppPackagerWsus.ps1 ExpireSuperseded -Server wsus01.contoso.com -Yes

.EXAMPLE
    .\Invoke-AppPackagerWsus.ps1 Export -Path C:\Temp\wsus-updates.csv
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'None')]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateSet('List', 'Approve', 'ApproveRemoval', 'Decline', 'Expire', 'ExpireSuperseded', 'Remove', 'CleanUp', 'Export')]
    [string]$Command,

    [guid[]]$UpdateId,

    [string]$Group,

    [Nullable[datetime]]$DeadlineUtc = $null,

    [string]$Path,

    [string]$Server,

    [ValidateRange(1, 65535)]
    [int]$Port,

    [switch]$UseSsl,

    # Confirms Expire, ExpireSuperseded, Remove and CleanUp, which cannot be undone.
    [switch]$Yes,

    # Includes the locally published updates that other tools published.
    [switch]$OtherPublishers,

    # CleanUp only: also runs the WSUS option Delete unneeded update files.
    [switch]$DeleteUnneededUpdateFiles,

    # CleanUp only: a package folder younger than this stays. The default is 10.
    [ValidateRange(0, 100000)]
    [int]$MinimumAgeMinutes = 10,

    [string]$PackagersRoot,

    [string]$PreferencesPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($PackagersRoot)) { $PackagersRoot = Join-Path $PSScriptRoot 'Packagers' }
if ([string]::IsNullOrWhiteSpace($PreferencesPath)) { $PreferencesPath = Join-Path $PSScriptRoot 'AppPackager.preferences.json' }
# A relative path means the PowerShell location, which File.ReadAllText does not use.
$PreferencesPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PreferencesPath)
if (-not [string]::IsNullOrWhiteSpace($Path)) { $Path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }

function Resolve-WsusCommandSettings {
    # Explicit parameters outrank the preferences file. A stored port belongs
    # to the stored SSL choice, so an SSL change without a port takes the
    # default port of the new scheme.
    $stored = @{}
    if (Test-Path -LiteralPath $PreferencesPath) {
        try { $preferences = [System.IO.File]::ReadAllText($PreferencesPath) | ConvertFrom-Json }
        catch { throw "The preferences file could not be read: $PreferencesPath ($($_.Exception.Message))" }
        if ($preferences -and $preferences.PSObject.Properties['Wsus'] -and $preferences.Wsus) {
            foreach ($property in $preferences.Wsus.PSObject.Properties) { $stored[$property.Name] = $property.Value }
        }
    }
    $settings = @{
        ServerName        = [string]$stored['ServerName']
        UseSsl            = [bool]$stored['UseSsl']
        Classification    = $(if ($stored['Classification']) { [string]$stored['Classification'] } else { 'Updates' })
        ApprovalGroup     = [string]$stored['ApprovalGroup']
        DeclineSuperseded = [bool]$stored['DeclineSuperseded']
    }
    if (-not [string]::IsNullOrWhiteSpace($Server)) { $settings.ServerName = [string]$Server }
    if ($script:BoundUseSsl) { $settings.UseSsl = [bool]$UseSsl }
    $storedPort = 0
    [void][int]::TryParse([string]$stored['PortNumber'], [ref]$storedPort)
    if ($script:BoundPort) { $settings['PortNumber'] = $Port }
    elseif ($storedPort -ge 1 -and [bool]$stored['UseSsl'] -eq $settings.UseSsl) { $settings['PortNumber'] = $storedPort }
    else { $settings['PortNumber'] = $(if ($settings.UseSsl) { 8531 } else { 8530 }) }
    return $settings
}

$script:BoundUseSsl = $PSBoundParameters.ContainsKey('UseSsl')
$script:BoundPort = $PSBoundParameters.ContainsKey('Port')
$exitCode = 0
try {
    $needsIds = $Command -in @('Approve', 'ApproveRemoval', 'Decline', 'Expire', 'Remove')
    if ($needsIds -and ($null -eq $UpdateId -or $UpdateId.Count -eq 0)) { throw "The command $Command needs -UpdateId. Run List to see the package IDs." }
    if ($Command -in @('Approve', 'ApproveRemoval') -and [string]::IsNullOrWhiteSpace($Group)) { throw "The command $Command needs -Group." }
    if ($Command -in @('Expire', 'ExpireSuperseded', 'Remove', 'CleanUp') -and -not $Yes -and -not $WhatIfPreference) { throw "$Command cannot be undone: add -Yes to run it." }
    if ($Command -eq 'Export' -and [string]::IsNullOrWhiteSpace($Path)) { throw 'The command Export needs -Path.' }
    if ($null -ne $DeadlineUtc -and $Command -notin @('Approve', 'ApproveRemoval')) { throw '-DeadlineUtc applies to Approve and ApproveRemoval only.' }

    Import-Module (Join-Path $PackagersRoot 'AppPackagerWsus.psd1') -Force -ErrorAction Stop
    $settings = Resolve-WsusCommandSettings
    if ([string]::IsNullOrWhiteSpace([string]$settings.ServerName)) {
        throw 'No WSUS server: pass -Server or set the server in Options, Connections, WSUS.'
    }

    $deadline = $null
    if ($null -ne $DeadlineUtc) {
        $value = [datetime]$DeadlineUtc
        $deadline = switch ($value.Kind) {
            'Local' { $value.ToUniversalTime() }
            default { [datetime]::SpecifyKind($value, [System.DateTimeKind]::Utc) }
        }
    }

    $call = @{
        Settings         = $settings
        Command          = $Command
        OtherPublishers  = [bool]$OtherPublishers
        MinimumAgeMinutes = $MinimumAgeMinutes
        DeleteUnneededUpdateFiles = [bool]$DeleteUnneededUpdateFiles
    }
    if ($null -ne $UpdateId) { $call.UpdateId = [guid[]]$UpdateId }
    if ($Group) { $call.Group = $Group }
    if ($null -ne $deadline) { $call.DeadlineUtc = $deadline }
    if ($Path) { $call.Path = $Path }

    $target = $(if ($null -ne $UpdateId) { (@($UpdateId) -join ', ') } else { [string]$settings.ServerName })
    if ($Command -in @('List')) { $outcome = Invoke-WsusUpdateCommand @call; $outcome.Rows }
    elseif ($PSCmdlet.ShouldProcess($target, $Command)) {
        $outcome = Invoke-WsusUpdateCommand @call
        $outcome.Rows
        if (-not $outcome.Ok) { $exitCode = 1 }
    }
    elseif ($Command -eq 'CleanUp') {
        # -WhatIf lists the folders that CleanUp would delete.
        @(Get-WsusOrphanPackageFolders -Settings $settings -MinimumAgeMinutes $MinimumAgeMinutes)
    }
}
catch {
    $message = $_.Exception.Message
    [pscustomobject]@{ Command = $Command; Ok = $false; Message = $message }
    # The message also goes to the error stream, so a caller that reads text sees it.
    [Console]::Error.WriteLine($message)
    $exitCode = 1
}

exit $exitCode
