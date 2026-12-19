#Requires -Version 5.1
# Headless UI probe for the Application Workbench. Builds the real window
# off-screen, drives section switching, field edits, reset, Save and Save
# as against a temporary data root, then draft recovery and the unsaved
# switch prompt with the prompt stubbed.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$script:SharedStyleRootOverride = $root

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms
Add-Type -Path (Join-Path $root 'Lib\ControlzEx.dll')
Add-Type -Path (Join-Path $root 'Lib\MahApps.Metro.dll')
Import-Module (Join-Path $root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking
# The inherited-icon lookup falls through to Get-PackagerIconSource when the
# icon pack is not installed.
Import-Module (Join-Path $root 'Packagers\AppPackagerCommon.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $root 'Packagers\AppPackagerWorkbench.psm1') -Force -DisableNameChecking

$dataRoot = Join-Path $env:TEMP ('ap-workbench-' + [guid]::NewGuid().ToString('N'))
$env:APP_PACKAGER_WORKBENCH_ROOT = $dataRoot
[void](New-Item -ItemType Directory -Path $dataRoot -Force)

try {
    # Every function this file defines is reflected into this scope, the same
    # way the shell publishes them for its closure handlers.
    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
    if ($errors) { throw ($errors.Message -join '; ') }
    $published = New-Object System.Collections.Generic.List[string]
    foreach ($fn in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
        Set-Item -Path ('function:global:' + $fn.Name) -Value ([scriptblock]::Create($fn.Body.Extent.Text.Trim('{', '}')))
        $published.Add($fn.Name)
    }

    $script:WorkbenchXamlPathOverride = Join-Path $root 'WorkbenchWindow.xaml'
    $PackagersRoot = Join-Path $root 'Packagers'
    $script:Prefs = [pscustomobject]@{
        EstimatedRuntimeMins = 15
        MaximumRuntimeMins   = 30
        DownloadRoot         = Join-Path $dataRoot 'dl'
        DeploymentConditions = [pscustomobject]@{ Apps = [pscustomobject]@{} }
        CommandOverrides     = [pscustomobject]@{ Apps = [pscustomobject]@{} }
        Intune               = [pscustomobject]@{ DeploymentTarget = 'ConfigMgr' }
        ScriptSigning        = [pscustomobject]@{
            SignDetection = $false; SignRequirements = $false; SignDeployment = $false
            RequireDetection = $false; RequireRequirements = $false; RequireDeployment = $false
            CertificateThumbprint = ''; StoreLocation = 'CurrentUser'
            TimestampServer = ''; TimestampRequired = $false; HashAlgorithm = 'SHA256'
        }
    }
    function Add-LogLine { param([string]$Message) }
    # The reflected Get-IconPackRoot defaults its root to $PSScriptRoot, which
    # is empty inside a scriptblock created from text.
    function Get-IconPackRoot { param([string]$AppRoot) Join-Path (Join-Path $root 'Packagers') 'Icons' }
    # The same holds for the window state path. Stage closes the window, the
    # Closing handler threw on the empty path, and the host then ended with
    # exit code 2 after the probe had passed.
    function Get-WorkbenchWindowStatePath { Join-Path $dataRoot 'AppPackager.workbench.windowstate.json' }
    function Show-ThemedMessage { param($Owner, $Title, $Message, $Buttons, $Icon) return $script:StubMessageAnswer }
    function Set-DialogChromeFromOwner { param($Dialog, $Owner) }
    function Install-TitleBarDragFallback { param($Window) }
    $script:StubMessageAnswer = 'Yes'

    $probeOwner = New-Object System.Windows.Window
    # In a visible run the owner has a window size, so that CenterOwner places the dialog on the screen.
    $probeOwner.Width = $(if ($env:SUITE_VISIBLE_WINDOWS -eq '1') { 1280 } else { 10 }); $probeOwner.Height = $(if ($env:SUITE_VISIBLE_WINDOWS -eq '1') { 800 } else { 10 })
    $probeOwner.WindowStartupLocation = 'Manual'
    $probeOwner.Left = $(if ($env:SUITE_VISIBLE_WINDOWS -eq '1') { 80 } else { -32000 }); $probeOwner.Top = $(if ($env:SUITE_VISIBLE_WINDOWS -eq '1') { 80 } else { -32000 })

    $assert = {
        param([bool]$Condition, [string]$Message)
        if (-not $Condition) { throw ('FAIL: ' + $Message) }
    }
    $checks = 0
    $ok = { param([string]$m) $script:PassedChecks += 1; Write-Host ('  ok  ' + $m) }
    $script:PassedChecks = 0

    # --- Pass 1: sections, edits, reset, Save as -------------------------
    $script:SavedProfileId = ''
    $script:SavedApplicationId = ''
    Show-ApplicationWorkbench -Owner $probeOwner -Probe {
        param($p)
        $find = $p.Find
        # Placement: in a visible run the whole dialog lies on the screen.
        if ($env:SUITE_VISIBLE_WINDOWS -eq '1') {
            $w = $p.Window; $vl = [System.Windows.SystemParameters]::VirtualScreenLeft; $vt = [System.Windows.SystemParameters]::VirtualScreenTop; $vw = [System.Windows.SystemParameters]::VirtualScreenWidth; $vh = [System.Windows.SystemParameters]::VirtualScreenHeight
            $o = $probeOwner; $cl = $o.Left + ($o.Width - $w.Width) / 2; $ct = $o.Top + ($o.Height - $w.Height) / 2; & $assert ($cl -ge $vl -and $ct -ge $vt -and ($cl + $w.Width) -le ($vl + $vw) -and ($ct + $w.Height) -le ($vt + $vh)) ([string]::Format('the Workbench is centered on the screen: {0},{1} {2}x{3}; owner {4},{5} {6}x{7}; screen {8}x{9}', $cl, $ct, $w.Width, $w.Height, $o.Left, $o.Top, $o.Width, $o.Height, $vw, $vh))
            & $ok 'the Workbench is centered on the screen'
        }

        & $assert ($p.Sections.Items.Count -eq 7) 'the section list carries all seven sections'
        & $ok 'seven sections'

        for ($i = 0; $i -lt 7; $i++) {
            $p.Sections.SelectedIndex = $i
            $visible = @($p.Panels | Where-Object { $_.Visibility -eq [System.Windows.Visibility]::Visible })
            & $assert ($visible.Count -eq 1 -and $visible[0] -eq $p.Panels[$i]) ('section ' + $i + ' shows exactly its own panel')
        }
        & $ok 'section switching shows one panel at a time'

        $txtDisplayName = & $find 'txtDisplayName'
        $lblDisplayNameSrc = & $find 'lblDisplayNameSrc'
        & $assert ($lblDisplayNameSrc.Text -like 'Inherited:*') 'an untouched field reports the inherited value'
        $txtDisplayName.Text = 'Probe Display Name'
        & $p.Commit
        & $p.Refresh
        & $assert ($lblDisplayNameSrc.Text -like 'Custom*') 'an edited field reports Custom with the inherited value'
        & $assert ($p.State.Dirty) 'editing marks the profile dirty'
        & $ok 'inherited and custom indicators'

        (& $find 'btnDisplayNameReset').RaiseEvent(
            (New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
        & $assert ([string]$txtDisplayName.Text -eq '') 'per-field reset clears the editor value'
        & $assert ($lblDisplayNameSrc.Text -like 'Inherited:*') 'per-field reset returns the field to inherit'
        & $ok 'per-field reset'

        # Layout: an Inherited text is fully visible, never trimmed and never under the Reset button.
        # The probe measures the label widths at the design window and at the clipping check.
        # The window is not shown during the probe, so the probe lays out its content root by hand.
        $window = $p.Window.Content
        $layout = {
            param([double]$w, [double]$h)
            $window.Measure((New-Object System.Windows.Size($w, $h)))
            $window.Arrange((New-Object System.Windows.Rect(0, 0, $w, $h)))
            $window.UpdateLayout()
        }
        $sourceNames = @('lblDisplayNameSrc', 'lblPublisherSrc', 'lblDescriptionSrc', 'lblTitleModeSrc', 'lblInstallModeSrc',
            'lblDetectionSrc', 'lblVariantSrc', 'lblExecContextSrc', 'lblEstimatedEffective', 'lblMaximumEffective')
        $longText = 'Inherited: ' + ('long packager description with many words ' * 6)
        $measured = @{}
        foreach ($size in @(@(1920, 1032), @(1024, 720))) {
            for ($i = 0; $i -lt 7; $i++) {
                $p.Sections.SelectedIndex = $i
                & $layout $size[0] $size[1]
                foreach ($name in $sourceNames) {
                    $label = & $find $name
                    if ($null -eq $label -or $label.ActualWidth -le 0) { continue }
                    $label.Text = $longText
                    & $layout $size[0] $size[1]
                    $where = $name + ' at ' + $size[0] + 'x' + $size[1]
                    & $assert ($label.TextTrimming -eq [System.Windows.TextTrimming]::None) ($where + ' is not trimmed')
                    & $assert ($label.TextWrapping -eq [System.Windows.TextWrapping]::Wrap) ($where + ' wraps')
                    $copy = New-Object System.Windows.Controls.TextBlock
                    $copy.Text = $label.Text; $copy.FontSize = $label.FontSize; $copy.FontFamily = $label.FontFamily
                    $copy.FontWeight = $label.FontWeight; $copy.TextWrapping = [System.Windows.TextWrapping]::Wrap
                    $copy.Measure((New-Object System.Windows.Size($label.ActualWidth, [double]::PositiveInfinity)))
                    & $assert ($copy.DesiredSize.Height -le ($label.ActualHeight + 1)) ($where + ' shows all of its text')
                    $buttonName = @{ lblDisplayNameSrc = 'btnDisplayNameReset'; lblPublisherSrc = 'btnPublisherReset'; lblDescriptionSrc = 'btnDescriptionReset'
                        lblTitleModeSrc = 'btnTitleModeReset'; lblInstallModeSrc = 'btnInstallReset'; lblDetectionSrc = 'btnDetectionReset' }[$name]
                    $button = $(if ($buttonName) { & $find $buttonName })
                    if ($button -and $button.ActualWidth -gt 0) {
                        $labelLeft = $label.TranslatePoint((New-Object System.Windows.Point(0, 0)), $window).X
                        $buttonLeft = $button.TranslatePoint((New-Object System.Windows.Point(0, 0)), $window).X
                        & $assert (($labelLeft + $label.ActualWidth) -le ($buttonLeft + 0.5)) ($where + ' ends before its Reset button')
                    }
                    $measured[$name] = $true
                }
            }
        }
        $p.Sections.SelectedIndex = 0
        & $p.Refresh
        & $assert ($measured.ContainsKey('lblDescriptionSrc')) ('the Description Inherited text was measured; width ' + (& $find 'lblDescriptionSrc').ActualWidth + ', visible ' + (& $find 'lblDescriptionSrc').IsVisible + ', root ' + $window.ActualWidth)
        & $assert ($measured.Count -ge 5) 'at least five Inherited labels were measured'
        & $ok 'Inherited texts are fully visible and clear of the Reset buttons'

        $txtScript = & $find 'txtScript'
        $gutter = & $find 'txtScriptGutter'
        (& $find 'cboInstallMode').SelectedItem = 'Custom'
        $txtScript.Text = "Write-Output 'one'`nWrite-Output 'two'`nWrite-Output 'three'"
        & $assert ((@($gutter.Text -split "`r?`n")).Count -eq 3) 'the gutter carries one label per script line'
        & $ok 'line-number gutter tracks the script'

        $broken = @(Get-WorkbenchParseDiagnostics -Text 'if (')
        & $assert ($broken.Count -gt 0) 'a broken script produces a parse diagnostic'
        & $assert (@(Get-WorkbenchParseDiagnostics -Text 'Write-Output 1').Count -eq 0) 'a valid script produces no diagnostic'
        & $assert (-not (Test-WorkbenchDetectionScriptOutput -Text 'exit 0')) 'a detector that only exits is rejected'
        & $assert (Test-WorkbenchDetectionScriptOutput -Text 'Write-Output "found"') 'a detector writing to STDOUT is accepted'
        & $ok 'parse diagnostics and the detection output contract'

        $txtDisplayName.Text = 'Probe Managed Title'
        (& $find 'chkEstimatedDefault').IsChecked = $false
        (& $find 'txtEstimatedMinutes').Text = '20'
        $script:StubNameAnswer = 'Probe Managed'
        $script:WorkbenchNamePromptOverride = { param($t, $v) $script:StubNameAnswer }
        $saved = & $p.Save 'Probe Managed'
        & $assert ([bool]$saved) 'Save as writes the profile'
        & $assert (-not $p.State.Dirty) 'a save clears the dirty state'
        & $assert ($p.State.ProfileId -ne 'default') 'a save of the default profile creates a named profile'
        $script:SavedProfileId = $p.State.ProfileId
        $script:SavedApplicationId = [string]$p.State.Application.ApplicationId
        & $ok 'Save as creates a named profile'

        $findings = & $p.Validate
        & $assert (@($findings).Count -gt 0) 'validation returns findings'
        foreach ($chip in @('chipContent', 'chipMecm', 'chipIntune')) {
            & $assert ((& $find $chip).Text -notlike '*Not validated*') ($chip + ' reports a state after validation')
        }
        $isolated = Get-WorkbenchChipState -Validated $true -Findings @(
            [pscustomobject]@{ Severity = 'Blocking'; Code = 'VARIANT-INTUNE'; Message = 'x' })
        & $assert ($isolated.Intune -eq 'Unsupported') 'an Intune blocker marks Intune unsupported'
        & $assert ($isolated.Mecm -eq 'Ready') 'an Intune blocker never blocks ConfigMgr'
        & $assert ($isolated.Content -eq 'Ready') 'an Intune blocker never blocks the content build'
        & $ok 'three independent status chips'
    }

    & $assert (-not [string]::IsNullOrWhiteSpace($script:SavedProfileId)) 'the probe recorded the saved profile id'
    $stored = Get-Profile -ApplicationId $script:SavedApplicationId -ProfileId $script:SavedProfileId
    & $assert ([string]$stored.Name -eq 'Probe Managed') 'the stored profile keeps its name'
    & $assert ([int]$stored.Revision -ge 1) 'the stored profile carries a revision'
    & $assert ([string]$stored.Application.DisplayName -eq 'Probe Managed Title') 'the display-name override survived the save'
    & $assert ([int]$stored.Timing.EstimatedMinutes -eq 20) 'the estimated-duration override survived the save'
    & $ok 'saved profile round-trips through the definition model'

    # --- Pass 2: draft recovery ------------------------------------------
    $draft = Get-Profile -ApplicationId $script:SavedApplicationId -ProfileId $script:SavedProfileId
    $draftData = $draft | ConvertTo-Json -Depth 12 | ConvertFrom-Json
    $draftData.Application.DisplayName = 'Recovered From Draft'
    [void](Save-Draft -ApplicationId $script:SavedApplicationId -ProfileId $script:SavedProfileId -Draft $draftData)
    $script:StubMessageAnswer = 'Yes'
    Show-ApplicationWorkbench -Owner $probeOwner -PreselectApplicationId $script:SavedApplicationId -Probe {
        param($p)
        & $assert ($p.State.ProfileId -eq $script:SavedProfileId) 'the active profile opens by default'
        & $assert ([string](& $p.Find 'txtDisplayName').Text -eq 'Recovered From Draft') 'the recovered draft populates the editor'
    }
    & $ok 'draft recovery'

    # --- Pass 3: the unsaved-switch prompt, with the prompt stubbed -------
    $script:UnsavedPromptCalls = 0
    $script:WorkbenchUnsavedPromptOverride = {
        param($message)
        $script:UnsavedPromptCalls += 1
        return $script:StubUnsavedAnswer
    }
    $script:StubMessageAnswer = 'No'
    $script:StubUnsavedAnswer = 'Cancel'
    Show-ApplicationWorkbench -Owner $probeOwner -PreselectApplicationId $script:SavedApplicationId -Probe {
        param($p)
        (& $p.Find 'txtPublisher').Text = 'Probe Publisher'
        & $assert ($p.State.Dirty) 'the edit is pending'
        $before = [string]$p.State.ProfileId
        $allowed = & $p.ConfirmDiscard 'unit probe'
        & $assert (-not $allowed) 'Cancel refuses the switch'
        & $assert ($p.State.Dirty) 'Cancel keeps the pending edit'
        & $assert ([string]$p.State.ProfileId -eq $before) 'Cancel leaves the profile selection alone'

        $script:StubUnsavedAnswer = 'Discard'
        $allowed = & $p.ConfirmDiscard 'unit probe'
        & $assert ([bool]$allowed) 'Discard allows the switch'
        & $assert (-not $p.State.Dirty) 'Discard clears the pending edit'
        & $assert ($script:UnsavedPromptCalls -eq 2) 'the prompt ran once per attempt'
    }
    & $ok 'unsaved-switch prompt path'

    # --- Pass 4: typed script and hook text reach the stage ----------------
    $script:StubMessageAnswer = 'Yes'
    $script:StubUnsavedAnswer = 'Discard'
    $newStage = {
        $stage = Join-Path $dataRoot ('stage-' + [guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory -Path $stage -Force)
        foreach ($name in 'setup.exe', 'install.bat', 'uninstall.bat') { Set-Content -LiteralPath (Join-Path $stage $name) -Value 'x' -Encoding ASCII }
        foreach ($name in 'install.ps1', 'uninstall.ps1') { Set-Content -LiteralPath (Join-Path $stage $name) -Value 'exit 0' -Encoding ASCII }
        return $stage
    }
    $newManifest = {
        @{ AppName = 'Probe App'; Publisher = 'Probe'; SoftwareVersion = '1.2.3'; InstallerFile = 'setup.exe'; InstallerType = 'EXE'; InstallArgs = '/S'
           ProductCode = '{11111111-2222-3333-4444-555555555555}'
           Detection = @{ Type = 'RegistryKeyValue'; Hive = 'LocalMachine'; RegistryKeyRelative = 'SOFTWARE\Probe'; ValueName = 'DisplayVersion' }; Requirements = @() }
    }

    # Pass 1 typed a script in Custom mode and saved it.
    $stage = & $newStage
    $manifest = & $newManifest
    $snapshot = New-RunSnapshot -ApplicationId $script:SavedApplicationId -ProfileId $script:SavedProfileId
    [void](Invoke-StageFinalization -StageRoot $stage -ManifestData $manifest -PackagerScriptPath $null -SnapshotPath $snapshot.Path)
    & $assert ((Get-Content -LiteralPath (Join-Path $stage 'install.ps1') -Raw) -match "Write-Output 'three'") 'a script typed in Custom mode is the staged install.ps1'
    & $ok 'typed Custom script reaches the stage'

    # The sealed build shows its version and seal time in the prior-builds grid.
    $manifest['PlanDigest'] = 'probe'
    [void](Write-BuildRecord -StageRoot $stage -Manifest $manifest)
    Show-ApplicationWorkbench -Owner $probeOwner -PreselectApplicationId $script:SavedApplicationId -Probe {
        param($p)
        $buildRows = @((& $p.Find 'dgBuilds').ItemsSource)
        & $assert ($buildRows.Count -eq 1) ('the grid lists the sealed build: ' + $buildRows.Count)
        & $assert ([string]$buildRows[0].Version -eq '1.2.3') ('the Version column carries the build version: ' + [string]$buildRows[0].Version)
        & $assert ([string]$buildRows[0].Result -match '^Sealed \d{4}-\d{2}-\d{2} \d{2}:\d{2}$') ('the Result column carries the seal time: ' + [string]$buildRows[0].Result)
        & $ok 'prior-builds grid shows version and seal time'

        # Typed hooks in Extend mode, saved in place.
        (& $p.Find 'cboInstallMode').SelectedItem = 'Extend generated'
        (& $p.Find 'txtHookBefore').Text = "Write-Output 'before hook'"
        (& $p.Find 'txtHookAfter').Text = "Write-Output 'after hook'"
        & $assert ([bool](& $p.Save '')) 'the profile saves with typed hooks'
    }
    $stage = & $newStage
    $manifest = & $newManifest
    $snapshot = New-RunSnapshot -ApplicationId $script:SavedApplicationId -ProfileId $script:SavedProfileId
    [void](Invoke-StageFinalization -StageRoot $stage -ManifestData $manifest -PackagerScriptPath $null -SnapshotPath $snapshot.Path)
    & $assert ((Get-Content -LiteralPath (Join-Path $stage 'install-before.ps1') -Raw) -match 'before hook') 'the typed Before hook is staged'
    & $assert ((Get-Content -LiteralPath (Join-Path $stage 'install-after.ps1') -Raw) -match 'after hook') 'the typed After hook is staged'
    $orchestrator = Get-Content -LiteralPath (Join-Path $stage 'install.ps1') -Raw
    & $assert ($orchestrator -match 'install-before\.ps1' -and $orchestrator -match 'install-generated\.ps1' -and $orchestrator -match 'install-after\.ps1') 'the orchestrator runs before, generated and after'
    & $ok 'typed Extend hooks reach the stage'

    # --- Pass 5: Stage builds the profile the window shows ----------------
    $script:RunCall = $null
    function Invoke-WorkbenchRun { param($Operation, $Rows, $BuildId, $Target) $script:RunCall = @{ Operation = $Operation; Rows = $Rows } }
    $script:SecondProfileId = ''
    Show-ApplicationWorkbench -Owner $probeOwner -PreselectApplicationId $script:SavedApplicationId -Probe {
        param($p)
        & $assert ([bool](& $p.Save 'Probe Second')) 'Save as creates a second profile'
        $script:SecondProfileId = [string]$p.State.ProfileId
    }
    & $assert ([string](Get-ApplicationDefinition -ApplicationId $script:SavedApplicationId).ActiveProfileId -eq $script:SecondProfileId) 'the second profile is active after Save as'
    Show-ApplicationWorkbench -Owner $probeOwner -PreselectApplicationId $script:SavedApplicationId -Probe {
        param($p)
        & $p.SelectApplication $p.State.Application $script:SavedProfileId
        & $assert ([string]$p.State.ProfileId -eq $script:SavedProfileId) 'the window shows the first profile'
        & $assert ([string](Get-ApplicationDefinition -ApplicationId $script:SavedApplicationId).ActiveProfileId -eq $script:SecondProfileId) 'showing a profile does not make it active'
        $scriptPath = [string]$p.State.Application.ScriptPath
        $script:PackagerData = @([pscustomobject]@{ FullPath = $scriptPath; Script = (Split-Path -Leaf $scriptPath) })
        $btnStage = & $p.Find 'btnStage'
        $btnStage.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, $btnStage)))
    }
    & $assert ($null -ne $script:RunCall -and $script:RunCall.Operation -eq 'Stage') 'Stage starts the run'
    & $assert ([string](Get-ApplicationDefinition -ApplicationId $script:SavedApplicationId).ActiveProfileId -eq $script:SavedProfileId) 'Stage makes the shown profile the active profile'
    $runPlan = Get-WorkbenchRunPlanForContext -Rows @($script:RunCall.Rows) -Target 'ConfigMgr'
    $planJson = $runPlan | ConvertTo-Json -Depth 6
    & $assert ($planJson -match [regex]::Escape($script:SavedProfileId) -or (@($runPlan.Values | ForEach-Object { if ($_.SnapshotPath) { Get-Content -LiteralPath $_.SnapshotPath -Raw } }) -join '') -match [regex]::Escape($script:SavedProfileId)) 'the run plan carries the shown profile'
    & $ok 'Stage builds the shown profile'

    Write-Host ''
    Write-Host ('PASS: Application Workbench probe, {0} checks' -f $script:PassedChecks)
}
finally {
    foreach ($name in @($published)) {
        Remove-Item -Path ('function:global:' + $name) -Force -ErrorAction SilentlyContinue
    }
    Remove-Item -LiteralPath $dataRoot -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item Env:\APP_PACKAGER_WORKBENCH_ROOT -ErrorAction SilentlyContinue
}
