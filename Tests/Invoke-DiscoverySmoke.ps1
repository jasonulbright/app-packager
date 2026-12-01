#Requires -Version 5.1
# Headless probe for Discover unmanaged software: the prompt window and its
# four buttons, the choice applied to the preferences, the finish step for a
# failed, an empty and a found result, the background runspace start, time
# limit and stop, and the SQL fields in Options, Connections, ConfigMgr
# and the Not offered by Discover list in Options, Updates and CVEs, Product
# filter. No SQL server is contacted and no window is shown.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$script:SharedStyleRootOverride = $root

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Add-Type -Path (Join-Path $root 'Lib\ControlzEx.dll')
Add-Type -Path (Join-Path $root 'Lib\MahApps.Metro.dll')
Import-Module (Join-Path $root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global

$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
if ($errors) { throw ($errors.Message -join '; ') }
foreach ($name in @('Expand-SharedStyle', 'Get-SharedStyleXaml', 'Show-DiscoveryDialog', 'Get-DiscoveryPromptText', 'Invoke-DiscoveryChoice', 'Select-DiscoveredRow', 'Enable-DiscoveredApplication',
                    'Add-DiscoveryDismissed', 'Resolve-DiscoveryButton', 'Complete-DiscoveryScan', 'Read-Preferences', 'Resolve-FirstRunCompleted',
                    'Hide-BusyIndicator', 'Invoke-DiscoveryScan', 'Start-DiscoveryRunspace', 'Get-DiscoveryRunspaceState', 'Stop-DiscoveryRunspace', 'Stop-DiscoveryScan')) {
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
    if (-not $fn) { throw ('function not found: ' + $name) }
    # Global, the way the shell publishes its functions: a GetNewClosure
    # handler runs in a module whose scope chain ends at global.
    Set-Item -Path ('function:global:' + $name) -Value ([scriptblock]::Create($fn.Body.Extent.Text.Trim('{', '}')))
}

$fixtureDir = Join-Path $env:TEMP ('ap-discover-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $fixtureDir -Force)
$global:fixturePath = Join-Path $fixtureDir 'preferences.json'
function global:Get-PreferencesPath { $global:fixturePath }
function global:Set-DialogChromeFromOwner { param($Dialog, $Owner) }
function global:Add-LogLine { param([string]$Message) $global:Log += $Message }
function global:Save-Preferences { param($Prefs) $global:Saves++ }
function global:Invoke-RefreshGrid { param([switch]$DiscardSiteResults) $global:Refreshes++ }
function global:Set-ActionButtonsEnabled { param([bool]$Enabled) $global:ButtonsEnabled = $Enabled }
# The scan shows and hides the busy overlay. The probe has no overlay window: Show-BusyIndicator and Set-BusyStep are stubs.
# Hide-BusyIndicator is the real function from the shell. It runs against plain controls.
function global:Show-BusyIndicator { param([string]$Title, [string]$Step, [switch]$AllowCancel) }
function global:Set-BusyStep { param([string]$Text) }
$global:progressOverlay = New-Object System.Windows.Controls.Border
$global:window = New-Object System.Windows.Controls.Border
$global:btnPausePipeline = New-Object System.Windows.Controls.Button
foreach ($stub in 'Get-GitHubApiAuthStatus', 'Get-IconPackManifestPath', 'Get-IconPackStatusText', 'Get-IntuneWinToolCachePath', 'Install-IconPack',
                  'Install-IconPackFromFile', 'Install-IntuneWinAppUtil', 'Invoke-DetectIntuneWinAppUtil', 'Read-IconPackManifest') {
    Set-Item -Path ('function:global:' + $stub) -Value { }
}

$global:btnCancelPipeline = New-Object System.Windows.Controls.Button
$global:btnCancelPipeline.IsEnabled = $false
$cancelHandler = $ast.Find({
    param($n)
    $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
    $n.Expression.Extent.Text -eq '$btnCancelPipeline' -and $n.Member.Value -eq 'Add_Click'
}, $true)
& ([scriptblock]::Create($cancelHandler.Extent.Text))
$checks = 0
$failures = @()
$assert = {
    param([bool]$Condition, [string]$Message)
    if ($Condition) { $script:checks += 1; Write-Host ('PASS  ' + $Message) }
    else { $script:failures += $Message; Write-Host ('FAIL  ' + $Message) }
}
$click = { param($Control) $Control.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }

$candidates = @(
    [pscustomobject]@{ Script = 'package-git.ps1'; CMName = 'Git'; Vendor = 'The Git Development Community'; MatchedName = 'Git' }
    [pscustomobject]@{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Vendor = '7-Zip'; MatchedName = '7-Zip 26.03 (x64 edition)' }
    [pscustomobject]@{ Script = 'package-hashtools.ps1'; CMName = 'HashTools'; Vendor = 'Binary Fortress Software'; MatchedName = 'HashTools' }
)
$names = @{ 'package-git.ps1' = 'Git for Windows (x64)'; 'package-7zip.ps1' = '7-Zip' }

try {
    # --- The prompt window ---------------------------------------------------
    $result = Show-DiscoveryDialog -Owner $null -Candidates $candidates -StatusText 'Discovered 3 apps.' -NameByScript $names -Probe {
        param($p)
        & $assert ($p.Prompt.Text -eq 'Discovered 3 apps. Enable console view?') 'the prompt reads Discovered 3 apps. Enable console view?'
        & $assert ($p.Status.Text -eq 'Discovered 3 apps.') 'the status line shows the inventory text'
        $rows = @($p.Rows)
        & $assert ($rows.Count -eq 3) 'one row per candidate'
        & $assert ($rows[0].Script -eq 'package-7zip.ps1') 'the apps are sorted by title'
        & $assert ($rows[1].Name -eq 'Git for Windows (x64)' -and $rows[2].Name -eq 'HashTools') 'the name is the grid name, or the ConfigMgr name without one'
        & $assert ($rows[1].Vendor -eq 'The Git Development Community') 'the vendor column carries the vendor'
        & $assert (@($rows | Where-Object Selected).Count -eq 0) 'no row starts checked'
        & $assert (@($p.Grid.Columns | Where-Object { $_.Visibility -eq 'Visible' } | ForEach-Object { [string]$_.Header }) -join ',' -eq ',Application,Vendor,Inventory name') 'the columns are check, name, vendor and inventory name'
        & $assert ($p.EnableSelected.Content -eq 'Enable selected' -and $p.EnableAll.Content -eq 'Enable all' -and $p.NotNow.Content -eq 'Not now' -and $p.Dismiss.Content -eq "Don't ask again for selected") 'the four buttons carry their labels'
        & $click $p.EnableSelected
        & $assert ($p.Note.Visibility -eq 'Visible' -and $p.State.Action -eq 'NotNow') 'Enable selected with nothing checked asks for a check and keeps the window'
        $rows[2].Selected = $true
        & $click $p.EnableSelected
    }
    & $assert ($result.Action -eq 'EnableSelected' -and (@($result.Scripts) -join ',') -eq 'package-hashtools.ps1') 'Enable selected returns the checked script'

    # --- Discover all supported software: the same window with the state columns ---
    $allCandidates = @(
        [pscustomobject]@{ Script = 'package-git.ps1'; CMName = 'Git'; Vendor = 'Git'; MatchedName = 'Git'; InGrid = $true; InConfigMgr = $true }
        [pscustomobject]@{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Vendor = '7-Zip'; MatchedName = '7-Zip 26.03'; InGrid = $false; InConfigMgr = $false }
    )
    $null = Show-DiscoveryDialog -Owner $null -Candidates $allCandidates -All -StatusText 'Discovered 2 supported apps installed on devices, with or without a ConfigMgr application.' -Probe {
        param($p)
        & $assert ($p.Prompt.Text -eq 'Found 2 supported apps installed on devices. Enable console view?') 'the all-supported prompt names the supported apps'
        & $assert ($p.Window.Title -eq 'Discover All Supported Software') 'the all-supported window has its own title'
        & $assert ($p.Grid.Columns[4].Visibility -eq 'Visible' -and $p.Grid.Columns[5].Visibility -eq 'Visible') 'the all-supported window shows In Grid and In ConfigMgr'
        & $assert ((@($p.Rows | Where-Object Script -eq 'package-git.ps1')[0].InGrid -eq 'Yes') -and (@($p.Rows | Where-Object Script -eq 'package-7zip.ps1')[0].InConfigMgr -eq 'No')) 'the state columns carry Yes and No'
        & $assert ($p.Dismiss.Visibility -eq 'Collapsed') 'the all-supported window has no Don''t Ask Again button'
        & $click $p.NotNow
    }
    $null = Show-DiscoveryDialog -Owner $null -Candidates $candidates -Probe {
        param($p)
        & $assert ($p.Grid.Columns[4].Visibility -eq 'Collapsed' -and $p.Dismiss.Visibility -eq 'Visible' -and $p.Window.Title -eq 'Discover Unmanaged Software') 'the default window keeps its title, columns and Dismiss button'
        & $click $p.NotNow
    }

    $result = Show-DiscoveryDialog -Owner $null -Candidates $candidates -Probe { param($p) & $click $p.EnableAll }
    & $assert ($result.Action -eq 'EnableAll' -and @($result.Scripts).Count -eq 3) 'Enable all returns every script'

    $result = Show-DiscoveryDialog -Owner $null -Candidates $candidates -Probe { param($p) & $click $p.NotNow }
    & $assert ($result.Action -eq 'NotNow' -and @($result.Scripts).Count -eq 0) 'Not now returns no script'

    $result = Show-DiscoveryDialog -Owner $null -Candidates $candidates -Probe {
        param($p)
        & $click $p.Dismiss
        & $assert ($p.Note.Visibility -eq 'Visible' -and $p.Note.Text -eq 'Check the apps to leave out of later discoveries. Nothing changed.' -and $p.State.Action -eq 'NotNow') "Don't ask again with nothing checked says so and keeps the window"
        & $click $p.NotNow
    }
    & $assert ($result.Action -eq 'NotNow' -and @($result.Scripts).Count -eq 0) "Don't ask again with nothing checked returns no script"

    $result = Show-DiscoveryDialog -Owner $null -Candidates $candidates -Probe {
        param($p)
        @($p.Rows | Where-Object { $_.Script -in 'package-7zip.ps1', 'package-hashtools.ps1' }) | ForEach-Object { $_.Selected = $true }
        & $click $p.Dismiss
    }
    & $assert ($result.Action -eq 'Dismiss' -and (@($result.Scripts | Sort-Object) -join ',') -eq 'package-7zip.ps1,package-hashtools.ps1') "Don't ask again returns only the checked scripts"

    $result = Show-DiscoveryDialog -Owner $null -Candidates @($candidates[0]) -Probe { param($p) & $assert ($p.Prompt.Text -eq 'Discovered 1 app. Enable console view?') 'one candidate reads Discovered 1 app' }

    # --- The choice applied ----------------------------------------------------
    $global:txtStatus = [pscustomobject]@{ Text = '' }
    $global:window = [pscustomobject]@{ Cursor = $null }
    $global:dataGrid = [pscustomobject]@{ ItemsSource = @(); Items = $null }
    $script:Prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1', 'package-7zip.ps1', 'package-vlc.ps1'); DiscoveryDismissed = @() }
    $global:Saves = 0; $global:Refreshes = 0; $global:Log = @()
    Invoke-DiscoveryChoice -Choice ([pscustomobject]@{ Action = 'EnableAll'; Scripts = @('package-git.ps1', 'package-7zip.ps1') })
    & $assert ((@($script:Prefs.HiddenApplications) -join ',') -eq 'package-vlc.ps1') 'enabling removes the scripts from HiddenApplications'
    & $assert ($global:Saves -eq 1 -and $global:Refreshes -eq 1) 'enabling saves the preferences and refreshes the grid once'
    & $assert (@($global:Log | Where-Object { $_ -like '*2 app(s) added to the grid, 0 checked*' }).Count -eq 1) 'the log names the count added'

    $global:Saves = 0; $global:Refreshes = 0
    Invoke-DiscoveryChoice -Choice ([pscustomobject]@{ Action = 'Dismiss'; Scripts = @('package-vlc.ps1') })
    & $assert ((@($script:Prefs.DiscoveryDismissed) -join ',') -eq 'package-vlc.ps1') 'dismissing records the scripts'
    & $assert ((@($script:Prefs.HiddenApplications) -join ',') -eq 'package-vlc.ps1') 'dismissing keeps the app hidden'
    & $assert ($global:Saves -eq 1 -and $global:Refreshes -eq 0) 'dismissing saves without a grid refresh'

    $global:Saves = 0
    Invoke-DiscoveryChoice -Choice ([pscustomobject]@{ Action = 'NotNow'; Scripts = @() })
    & $assert ($global:Saves -eq 0) 'Not now saves nothing'

    # --- Don't ask again for selected, then the next scan ------------------------------
    Import-Module (Join-Path $root 'Packagers\AppPackagerDiscovery.psm1') -Force -DisableNameChecking
    $scanPackagers = @(
        [pscustomobject]@{ Script = 'package-git.ps1'; CMName = 'Git'; Vendor = 'Git'; ArpName = 'Git' }
        [pscustomobject]@{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Vendor = '7-Zip'; ArpName = '7-Zip*' }
        [pscustomobject]@{ Script = 'package-hashtools.ps1'; CMName = 'HashTools'; Vendor = 'Binary Fortress Software'; ArpName = 'HashTools' }
    )
    $snapshot = [pscustomobject]@{ Applications = @(); Rows = @(
            [pscustomobject]@{ DisplayName = 'Git'; Version = '2.51.0'; Architecture = 'x64'; ClientCount = 2 }
            [pscustomobject]@{ DisplayName = '7-Zip 26.03 (x64 edition)'; Version = '26.03'; Architecture = 'x64'; ClientCount = 4 }
            [pscustomobject]@{ DisplayName = 'HashTools'; Version = '5.1'; Architecture = 'x64'; ClientCount = 1 }
        ) }
    $script:Prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1', 'package-7zip.ps1', 'package-hashtools.ps1'); DiscoveryDismissed = @(); DiscoveryEnabled = @() }
    $offered = @(Find-DiscoveryCandidate -Snapshot $snapshot -Packager $scanPackagers -HiddenScript $script:Prefs.HiddenApplications -DismissedScript $script:Prefs.DiscoveryDismissed)
    & $assert ($offered.Count -eq 3) 'the first scan offers the three hidden apps'
    $choice = Show-DiscoveryDialog -Owner $null -Candidates $offered -Probe {
        param($p)
        @($p.Rows | Where-Object { $_.Script -in 'package-7zip.ps1', 'package-hashtools.ps1' }) | ForEach-Object { $_.Selected = $true }
        & $click $p.Dismiss
    }
    $global:Saves = 0
    Invoke-DiscoveryChoice -Choice $choice
    & $assert ((@($script:Prefs.DiscoveryDismissed | Sort-Object) -join ',') -eq 'package-7zip.ps1,package-hashtools.ps1' -and $global:Saves -eq 1) 'only the checked apps land in DiscoveryDismissed'
    & $assert (@($script:Prefs.DiscoveryEnabled).Count -eq 0 -and @($script:Prefs.HiddenApplications).Count -eq 3) 'dismissing enables nothing and keeps the apps hidden'
    $offered = @(Find-DiscoveryCandidate -Snapshot $snapshot -Packager $scanPackagers -HiddenScript $script:Prefs.HiddenApplications -DismissedScript $script:Prefs.DiscoveryDismissed)
    & $assert ((@($offered | ForEach-Object { $_.Script }) -join ',') -eq 'package-git.ps1') 'the next scan offers the unchecked app again'

    $global:Saves = 0
    $choice = Show-DiscoveryDialog -Owner $null -Candidates $offered -Probe { param($p) & $click $p.Dismiss; & $click $p.NotNow }
    Invoke-DiscoveryChoice -Choice $choice
    & $assert ($global:Saves -eq 0 -and @($script:Prefs.DiscoveryDismissed).Count -eq 2) "Don't ask again with nothing checked changes no preference"
    $offered = @(Find-DiscoveryCandidate -Snapshot $snapshot -Packager $scanPackagers -HiddenScript $script:Prefs.HiddenApplications -DismissedScript $script:Prefs.DiscoveryDismissed)
    & $assert ($offered.Count -eq 1) 'after nothing checked the next scan offers the same app'

    # --- The finish step ---------------------------------------------------------
    $global:Shown = 0
    function global:Show-DiscoveryDialog { param($Owner, $Candidates, $StatusText, $NameByScript, [switch]$All, $Probe) $global:Shown++; [pscustomobject]@{ Action = 'EnableAll'; Scripts = @($Candidates | ForEach-Object { $_.Script }) } }
    $global:DiscoveryNames = @{}
    $global:Log = @(); $global:ButtonsEnabled = $false
    Complete-DiscoveryScan -Result ([pscustomobject]@{ Ok = $false; Error = 'Login failed for the ConfigMgr site database on cm01.'; Candidates = @() })
    & $assert ($global:txtStatus.Text -eq 'Discover unmanaged software: Login failed for the ConfigMgr site database on cm01.') 'a SQL failure shows the plain message on the status line'
    & $assert (@($global:Log | Where-Object { $_ -like '*Login failed*' }).Count -eq 1) 'a SQL failure is logged'
    & $assert ($global:ButtonsEnabled -and $global:Shown -eq 0) 'a SQL failure releases the buttons and shows no prompt'

    Complete-DiscoveryScan -Result ([pscustomobject]@{ Ok = $true; Server = 'cm01'; Database = 'CM_MCM'; StatusText = 'No inventory data. Hardware inventory has no Add/Remove Programs rows.'; Candidates = @() })
    & $assert ($global:txtStatus.Text -like 'No inventory data*' -and $global:Shown -eq 0) 'no candidates puts the status text on the status line without a prompt'

    $script:Prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1'); DiscoveryDismissed = @() }
    Complete-DiscoveryScan -Result ([pscustomobject]@{ Ok = $true; Server = 'cm01'; Database = 'CM_MCM'; StatusText = '1 app found.'; Candidates = @($candidates[0]) })
    & $assert ($global:Shown -eq 1 -and @($script:Prefs.HiddenApplications).Count -eq 0) 'a candidate opens the prompt and its choice is applied'

    # --- The background runspace ---------------------------------------------------
    # Without a site code and without both overrides the scan stops before any
    # SQL connection, so the real module runs end to end with no network.
    $modulePath = Join-Path $root 'Packagers\AppPackagerDiscovery.psm1'
    $scanText = [string]${function:Invoke-DiscoveryScan}
    $job = Start-DiscoveryRunspace -ModulePath $modulePath -ScanText $scanText -ScanArgs @{ SiteCode = ''; ServerOverride = 'sql01'; DatabaseOverride = ''; Packager = @(); HiddenScript = @(); DismissedScript = @() }
    $deadline = [DateTime]::UtcNow.AddSeconds(60)
    while ((Get-DiscoveryRunspaceState -Job $job -TimeoutSeconds 60) -eq 'Running' -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
    & $assert ((Get-DiscoveryRunspaceState -Job $job -TimeoutSeconds 60) -eq 'Done') 'the runspace scan finishes'
    & $assert ($job.State.Result -and -not $job.State.Result.Ok -and [string]$job.State.Result.Error -like '*site code or SQL overrides are required*') 'the runspace scan imports the module and returns the plain target message'
    $runspace = $job.Runspace
    Stop-DiscoveryRunspace -Job $job
    & $assert ($null -eq $job.Shell -and $null -eq $job.Runspace) 'stopping a finished scan releases the PowerShell object and the runspace'
    $deadline = [DateTime]::UtcNow.AddSeconds(30)
    while ($runspace.RunspaceStateInfo.State -notin 'Closed', 'Broken' -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
    & $assert ($runspace.RunspaceStateInfo.State -eq 'Closed') 'the finished runspace closes'

    $job = Start-DiscoveryRunspace -ModulePath $modulePath -ScanText 'param() Start-Sleep -Seconds 120' -ScanArgs @{}
    Start-Sleep -Milliseconds 500
    & $assert ((Get-DiscoveryRunspaceState -Job $job -TimeoutSeconds 600) -eq 'Running') 'a scan within the time limit is running'
    & $assert ((Get-DiscoveryRunspaceState -Job $job -TimeoutSeconds 600 -UtcNow ([DateTime]::UtcNow.AddSeconds(601))) -eq 'TimedOut') 'a scan past the time limit is timed out'
    $runspace = $job.Runspace
    $stopWatch = [System.Diagnostics.Stopwatch]::StartNew()
    Stop-DiscoveryRunspace -Job $job
    & $assert ($stopWatch.Elapsed.TotalSeconds -lt 10 -and $null -eq $job.Shell -and $null -eq $job.Runspace) 'stopping a running scan returns without waiting for it'
    $deadline = [DateTime]::UtcNow.AddSeconds(30)
    while ($runspace.RunspaceStateInfo.State -notin 'Closed', 'Broken' -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
    & $assert ($runspace.RunspaceStateInfo.State -eq 'Closed') 'the stopped runspace closes'
    # Cancel the discovery itself, including the SQL command and result timer.
    $script:DiscoveryTimer = [pscustomobject]@{ Stopped = $false }
    $script:DiscoveryTimer | Add-Member ScriptMethod Stop { $this.Stopped = $true }
    $sqlCommand = [pscustomobject]@{ Cancelled = $false }
    $sqlCommand | Add-Member ScriptMethod Cancel { $this.Cancelled = $true }
    $script:DiscoveryJob = Start-DiscoveryRunspace -ModulePath $modulePath -ScanText 'param() Start-Sleep -Seconds 120' -ScanArgs @{}
    $cancelState = $script:DiscoveryJob.State
    $cancelState.Command = $sqlCommand
    $global:btnCancelPipeline.IsEnabled = $true
    $global:ButtonsEnabled = $false
    $shownBeforeCancel = $global:Shown
    & $click $global:btnCancelPipeline
    & $assert ($sqlCommand.Cancelled -and $cancelState.Cancellation.IsCancellationRequested) 'Cancel requests SQL and connection cancellation'
    & $assert ($null -eq $script:DiscoveryJob -and $script:DiscoveryTimer.Stopped) 'Cancel detaches the scan and stops result polling'
    & $assert ($global:ButtonsEnabled -and -not $global:btnCancelPipeline.IsEnabled) 'Cancel restores action buttons and disables itself'
    & $assert ($global:txtStatus.Text -eq 'Discover unmanaged software: cancelled.' -and $global:Shown -eq $shownBeforeCancel) 'Cancel reports cancellation without showing results'
    & $assert ((Get-DiscoveryRunspaceState -Job $null) -eq 'Done') 'no scan reads as done'
    Stop-DiscoveryRunspace -Job $null

    # --- Options, Connections, ConfigMgr and Product Filter ----------------------------------
    . (Join-Path $PSScriptRoot 'OptionsTestSupport.ps1') -Root $root -FixtureDir $fixtureDir
    Set-Content -LiteralPath $global:fixturePath -Value '{ "DiscoverySqlServer": "sql01", "DiscoverySqlDatabase": "CM_ABC", "DiscoveryDismissed": ["package-git.ps1", "package-vlc.ps1"] }'
    $script:Prefs = Read-Preferences
    $cmPage = New-OptionsTestPage -Id 'cm'
    & $assert ((& $cmPage.Editors['cm.sqlServer'].Get) -eq 'sql01' -and (& $cmPage.Editors['cm.sqlDatabase'].Get) -eq 'CM_ABC') 'the section shows the stored SQL server and database'
    $filterPage = New-OptionsTestPage -Id 'productfilter'
    $el = $filterPage.Element
    & $assert ($el.FindName('txtDiscoveryDismissed').Text -eq '2 app(s)' -and $el.FindName('btnClearDiscoveryDismissed').IsEnabled) 'Product Filter counts the apps not offered'
    & $cmPage.Editors['cm.sqlServer'].Set ' cm01.contoso.com '
    & $cmPage.Editors['cm.sqlDatabase'].Set ''
    & $click $el.FindName('btnClearDiscoveryDismissed')
    & $cmPage.Commit
    & $filterPage.Commit
    & $assert ($script:Prefs.DiscoverySqlServer -eq 'cm01.contoso.com' -and $script:Prefs.DiscoverySqlDatabase -eq '') 'OK saves the trimmed server and an empty database'
    & $assert (@($script:Prefs.DiscoveryDismissed).Count -eq 0) 'Clear list empties the list on OK'
}
finally {
    Remove-Item -LiteralPath $fixtureDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ("`n{0} passed, {1} failed." -f $checks, $failures.Count)
exit ([int]($failures.Count -gt 0))
