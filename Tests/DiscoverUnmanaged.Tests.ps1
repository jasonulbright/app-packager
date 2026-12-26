#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
BeforeAll {
    $t = $null; $e = $null
    $script:GuiPath = Join-Path $PSScriptRoot '..\start-apppackager.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:GuiPath, [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }
    foreach ($name in 'Read-Preferences', 'Resolve-FirstRunCompleted', 'Get-SidebarSystemState', 'Get-DiscoveryPackagerInput',
        'Invoke-DiscoveryScan', 'Enable-DiscoveredApplication', 'Add-DiscoveryDismissed', 'Get-DiscoveryPromptText', 'Get-AutoHideOffer', 'Resolve-DiscoveryButton') {
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
        if (-not $fn) { throw "function $name not found" }
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    # Save-Preferences resolves Packagers\ from $PSScriptRoot, so it runs from
    # a file under TestDrive and writes nothing into the repository.
    $saveFile = Join-Path $TestDrive 'save-preferences.ps1'
    # Save-Preferences reads the active site (Get-AppSiteName, ConvertFrom-SuiteSiteFolderName) and writes through Write-PreferenceFile,
    # which saves the site settings (Save-AppSiteSettings). The two modules give those, and the single-site layout is the one under test.
    $script:SiteBefore = $env:APP_PACKAGER_SITE
    $env:APP_PACKAGER_SITE = $null
    Import-Module (Join-Path $PSScriptRoot '..\Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking
    Import-Module (Join-Path $PSScriptRoot '..\Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking
    $saveText = foreach ($name in 'Save-Preferences', 'Write-PreferenceFile', 'Get-PackagerPreferenceMirror', 'Set-DeploymentTypeContentEnvironment') {
        $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false).Extent.Text
    }
    Set-Content -LiteralPath $saveFile -Value ($saveText -join [Environment]::NewLine) -Encoding UTF8
    New-Item -ItemType Directory -Path (Join-Path $TestDrive 'Packagers') -Force | Out-Null
    . $saveFile
    $script:prefPath = Join-Path $TestDrive 'preferences.json'
    function Get-PreferencesPath { $script:prefPath }

    # Stand-ins for the discovery module; each test replaces them with mocks.
    function Resolve-CMDatabaseTarget { param([string]$SiteCode, [string]$ServerOverride, [string]$DatabaseOverride) }
    function Get-CMInventorySnapshot { param([string]$Server, [string]$Database, [int]$TimeoutSeconds = 30) }
    function Find-DiscoveryCandidate { param($Snapshot, [object[]]$Packager, [string[]]$HiddenScript, [string[]]$DismissedScript, [switch]$All) }
    function Get-DiscoveryStatusText { param($Snapshot, [int]$CandidateCount, [switch]$All) }

    function New-ScanPackager {
        @(
            [pscustomobject]@{ Script = 'package-7zip.ps1'; Vendor = '7-Zip'; App = '7-Zip'; CMName = '7-Zip'; ArpName = '7-Zip [0-9]*' }
            [pscustomobject]@{ Script = 'package-git.ps1'; Vendor = 'Git'; App = 'Git'; CMName = 'Git'; ArpName = 'Git' }
        )
    }
}

AfterAll {
    $env:APP_PACKAGER_SITE = $script:SiteBefore
}

Describe 'Get-DiscoveryPromptText' {
    It 'keeps the not-packaged prompt' {
        Get-DiscoveryPromptText -Count 41 | Should -Be 'Discovered 41 apps. Enable console view?'
        Get-DiscoveryPromptText -Count 1 | Should -Be 'Discovered 1 app. Enable console view?'
    }
    It 'words the all-supported prompt' {
        Get-DiscoveryPromptText -Count 3 -All | Should -Be 'Found 3 supported apps installed on devices. Enable console view?'
        Get-DiscoveryPromptText -Count 1 -All | Should -Be 'Found 1 supported app installed on devices. Enable console view?'
    }
}

Describe 'Discovery preferences' {
    It 'defaults to an empty dismissed list and no SQL overrides' {
        Set-Content $script:prefPath -Value '{}'
        $p = Read-Preferences
        @($p.DiscoveryDismissed).Count | Should -Be 0
        $p.DiscoverySqlServer | Should -BeExactly ''
        $p.DiscoverySqlDatabase | Should -BeExactly ''
    }

    It 'has the same defaults when no preferences file exists' {
        Remove-Item $script:prefPath -ErrorAction SilentlyContinue
        $p = Read-Preferences
        @($p.DiscoveryDismissed).Count | Should -Be 0
        $p.DiscoverySqlServer | Should -BeExactly ''
        $p.DiscoverySqlDatabase | Should -BeExactly ''
    }

    It 'loads stored values, trims the overrides and drops entries that are not packager scripts' {
        Set-Content $script:prefPath -Value '{ "DiscoveryDismissed": ["package-git.ps1", "", "evil.ps1", "package-7zip.ps1", "package-git.ps1"], "DiscoverySqlServer": " cm01.contoso.com ", "DiscoverySqlDatabase": " CM_MCM " }'
        $p = Read-Preferences
        $p.DiscoveryDismissed | Should -Be @('package-git.ps1', 'package-7zip.ps1')
        $p.DiscoverySqlServer | Should -BeExactly 'cm01.contoso.com'
        $p.DiscoverySqlDatabase | Should -BeExactly 'CM_MCM'
    }

    It 'survives a save and load through JSON' {
        Set-Content $script:prefPath -Value '{}'
        $p = Read-Preferences
        $p.DiscoveryDismissed = @('package-git.ps1')
        $p.DiscoverySqlServer = 'sql01'
        $p.DiscoverySqlDatabase = 'CM_ABC'
        Set-Content $script:prefPath -Value ($p | ConvertTo-Json -Depth 5)
        $back = Read-Preferences
        $back.DiscoveryDismissed | Should -Be @('package-git.ps1')
        $back.DiscoverySqlServer | Should -BeExactly 'sql01'
        $back.DiscoverySqlDatabase | Should -BeExactly 'CM_ABC'
    }

    It 'round-trips DiscoveryDismissed, DiscoveryEnabled and the overrides through Save-Preferences and Read-Preferences' {
        $envBefore = @($env:APP_PACKAGER_DT_CONTENT_FALLBACK, $env:APP_PACKAGER_DT_SLOW_NETWORK_MODE)
        try {
            Remove-Item $script:prefPath -ErrorAction SilentlyContinue
            $p = Read-Preferences
            $p.DiscoveryDismissed = @('package-git.ps1', 'package-legacy.notps1')
            $p.DiscoveryEnabled = @('package-7zip.ps1')
            $p.DiscoverySqlServer = 'sql01'
            $p.DiscoverySqlDatabase = 'CM_ABC'
            Save-Preferences -Prefs $p
            Test-Path -LiteralPath $script:prefPath | Should -BeTrue
            $back = Read-Preferences
            $back.DiscoveryDismissed | Should -Be @('package-git.ps1', 'package-legacy.notps1')
            @($back.DiscoveryEnabled) | Should -Be @('package-7zip.ps1')
            $back.DiscoverySqlServer | Should -BeExactly 'sql01'
            $back.DiscoverySqlDatabase | Should -BeExactly 'CM_ABC'

            $p = Read-Preferences
            $p.DiscoveryEnabled = @('package-only.ps1')
            Save-Preferences -Prefs $p
            , (Read-Preferences).DiscoveryEnabled | Should -BeOfType [array]
            @((Read-Preferences).DiscoveryEnabled) | Should -Be @('package-only.ps1')
        }
        finally {
            $env:APP_PACKAGER_DT_CONTENT_FALLBACK = $envBefore[0]
            $env:APP_PACKAGER_DT_SLOW_NETWORK_MODE = $envBefore[1]
        }
    }

    It 'defaults DiscoveryEnabled to an empty list' {
        Set-Content $script:prefPath -Value '{}'
        @((Read-Preferences).DiscoveryEnabled).Count | Should -Be 0
    }

    It 'keeps .ps1 and .notps1 packager names in <List> and drops the rest' -ForEach @(
        @{ List = 'DiscoveryDismissed' }
        @{ List = 'DiscoveryEnabled' }
    ) {
        Set-Content $script:prefPath -Value ('{ "' + $List + '": ["package-a.notps1", "package-b.ps1", "PACKAGE-B.ps1", "package-c.txt", "notes.ps1", ""] }')
        (Read-Preferences).$List | Should -Be @('package-a.notps1', 'package-b.ps1')
    }
}

Describe 'First Check ConfigMgr auto-hide' {
    BeforeAll {
        function New-Rows {
            @(
                [pscustomobject]@{ Script = 'package-git.ps1'; Status = 'Not found in ConfigMgr' }
                [pscustomobject]@{ Script = 'package-7zip.ps1'; Status = 'Not found in ConfigMgr' }
                [pscustomobject]@{ Script = 'package-vlc.ps1'; Status = 'Current' }
            )
        }
    }

    It 'offers the not-found apps on a first run' {
        $prefs = [pscustomobject]@{ HiddenApplications = @(); DiscoveryEnabled = @() }
        @(Get-AutoHideOffer -Prefs $prefs -Rows (New-Rows)) | Should -Be @('package-git.ps1', 'package-7zip.ps1')
    }

    It 'offers nothing when the Product Filter already hides apps' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-vlc.ps1'); DiscoveryEnabled = @() }
        @(Get-AutoHideOffer -Prefs $prefs -Rows (New-Rows)).Count | Should -Be 0
    }

    It 'offers nothing when every app is not found' {
        $prefs = [pscustomobject]@{ HiddenApplications = @(); DiscoveryEnabled = @() }
        $rows = @((New-Rows)[0], (New-Rows)[1])
        @(Get-AutoHideOffer -Prefs $prefs -Rows $rows).Count | Should -Be 0
    }

    It 'does not re-hide apps that Discover enabled, after Discover emptied HiddenApplications' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1'); DiscoveryEnabled = @() }
        [void](Enable-DiscoveredApplication -Prefs $prefs -Script @('package-git.ps1'))
        @($prefs.HiddenApplications).Count | Should -Be 0
        @(Get-AutoHideOffer -Prefs $prefs -Rows (New-Rows)) | Should -Be @('package-7zip.ps1')
    }

    It 'offers the other not-found apps when one not-found app was enabled by Discover' {
        $prefs = [pscustomobject]@{ HiddenApplications = @(); DiscoveryEnabled = @('PACKAGE-GIT.ps1') }
        $rows = @(New-Rows) + [pscustomobject]@{ Script = 'package-npp.ps1'; Status = 'Not found in ConfigMgr' }
        @(Get-AutoHideOffer -Prefs $prefs -Rows $rows) | Should -Be @('package-7zip.ps1', 'package-npp.ps1')
    }

    It 'offers nothing when every not-found app was enabled by Discover' {
        $prefs = [pscustomobject]@{ HiddenApplications = @(); DiscoveryEnabled = @('package-git.ps1', 'package-7zip.ps1') }
        @(Get-AutoHideOffer -Prefs $prefs -Rows (New-Rows)).Count | Should -Be 0
    }

    It 'treats preferences without DiscoveryEnabled as a first run' {
        $prefs = [pscustomobject]@{ HiddenApplications = @() }
        @(Get-AutoHideOffer -Prefs $prefs -Rows (New-Rows)).Count | Should -Be 2
    }
}

Describe 'Enabling discovered applications' {
    It 'removes the scripts from HiddenApplications without regard to case and keeps the rest' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1', 'package-7zip.ps1', 'package-vlc.ps1') }
        $removed = Enable-DiscoveredApplication -Prefs $prefs -Script @('PACKAGE-GIT.ps1', 'package-vlc.ps1', 'package-notthere.ps1')
        $removed | Should -Be 2
        $prefs.HiddenApplications | Should -Be @('package-7zip.ps1')
    }

    It 'leaves an empty array, not null, when the last hidden script is enabled' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1') }
        [void](Enable-DiscoveredApplication -Prefs $prefs -Script @('package-git.ps1'))
        , $prefs.HiddenApplications | Should -BeOfType [array]
        @($prefs.HiddenApplications).Count | Should -Be 0
    }

    It 'records the enabled scripts in DiscoveryEnabled once each' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1', 'package-7zip.ps1'); DiscoveryEnabled = @('package-git.ps1') }
        [void](Enable-DiscoveredApplication -Prefs $prefs -Script @('PACKAGE-GIT.ps1', 'package-7zip.ps1', 'package-notthere.ps1'))
        $prefs.DiscoveryEnabled | Should -Be @('package-git.ps1', 'package-7zip.ps1')
    }

    It 'adds DiscoveryEnabled to preferences that lack it' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1') }
        [void](Enable-DiscoveredApplication -Prefs $prefs -Script @('package-git.ps1'))
        @($prefs.DiscoveryEnabled) | Should -Be @('package-git.ps1')
    }

    It 'adds dismissed scripts once each' {
        $prefs = [pscustomobject]@{ DiscoveryDismissed = @('package-git.ps1') }
        $added = Add-DiscoveryDismissed -Prefs $prefs -Script @('package-git.ps1', 'package-7zip.ps1', 'PACKAGE-7ZIP.ps1')
        $added | Should -Be 1
        $prefs.DiscoveryDismissed | Should -Be @('package-git.ps1', 'package-7zip.ps1')
    }

    It 'keeps DiscoveryEnabled and DiscoveryDismissed disjoint when a script is dismissed' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-7zip.ps1'); DiscoveryDismissed = @(); DiscoveryEnabled = @('package-git.ps1', 'package-vlc.ps1') }
        [void](Add-DiscoveryDismissed -Prefs $prefs -Script @('PACKAGE-GIT.ps1', 'package-7zip.ps1'))
        $prefs.DiscoveryEnabled | Should -Be @('package-vlc.ps1')
        $prefs.DiscoveryDismissed | Should -Be @('PACKAGE-GIT.ps1', 'package-7zip.ps1')
    }

    It 'keeps DiscoveryEnabled and DiscoveryDismissed disjoint when a script is enabled' {
        $prefs = [pscustomobject]@{ HiddenApplications = @('package-git.ps1', 'package-7zip.ps1'); DiscoveryDismissed = @('package-git.ps1', 'package-vlc.ps1') }
        [void](Enable-DiscoveredApplication -Prefs $prefs -Script @('PACKAGE-GIT.ps1'))
        $prefs.DiscoveryDismissed | Should -Be @('package-vlc.ps1')
        @($prefs.DiscoveryEnabled) | Should -Be @('package-git.ps1')
    }
}

Describe 'Discovery prompt buttons' {
    BeforeAll {
        function New-PromptRows {
            @(
                [pscustomobject]@{ Selected = $true; Script = 'package-edge.ps1' }
                [pscustomobject]@{ Selected = $false; Script = 'package-git.ps1' }
                [pscustomobject]@{ Selected = $true; Script = 'package-vcredist.ps1' }
            )
        }
    }

    It 'Dismiss returns only the checked scripts' {
        $choice = Resolve-DiscoveryButton -Button Dismiss -Rows (New-PromptRows)
        $choice.Action | Should -Be 'Dismiss'
        $choice.Scripts | Should -Be @('package-edge.ps1', 'package-vcredist.ps1')
        $choice.Note | Should -BeNullOrEmpty
    }

    It '<Button> with nothing checked returns no action and a plain note' -ForEach @(
        @{ Button = 'Dismiss'; Expected = 'Check the apps to leave out of later discoveries. Nothing changed.' }
        @{ Button = 'EnableSelected'; Expected = 'Check at least one app, or select Enable all.' }
    ) {
        $rows = New-PromptRows
        foreach ($r in $rows) { $r.Selected = $false }
        $choice = Resolve-DiscoveryButton -Button $Button -Rows $rows
        $choice.Action | Should -BeNullOrEmpty
        @($choice.Scripts).Count | Should -Be 0
        $choice.Note | Should -BeExactly $Expected
    }

    It 'EnableSelected returns only the checked scripts' {
        $choice = Resolve-DiscoveryButton -Button EnableSelected -Rows (New-PromptRows)
        $choice.Action | Should -Be 'EnableSelected'
        $choice.Scripts | Should -Be @('package-edge.ps1', 'package-vcredist.ps1')
    }

    It 'EnableAll returns every script whether or not it is checked' {
        $choice = Resolve-DiscoveryButton -Button EnableAll -Rows (New-PromptRows)
        $choice.Action | Should -Be 'EnableAll'
        $choice.Scripts | Should -Be @('package-edge.ps1', 'package-git.ps1', 'package-vcredist.ps1')
    }
}

Describe 'Discovery prompt text' {
    It 'reads "<Expected>" for <Count> candidate(s)' -ForEach @(
        @{ Count = 1; Expected = 'Discovered 1 app. Enable console view?' }
        @{ Count = 3; Expected = 'Discovered 3 apps. Enable console view?' }
    ) {
        Get-DiscoveryPromptText -Count $Count | Should -BeExactly $Expected
    }
}

Describe 'Discovery packager input' {
    It 'maps grid rows to the module packager shape' {
        $rows = @(
            [pscustomobject]@{ Script = 'package-git.ps1'; Vendor = 'Git'; Application = 'Git for Windows'; CMName = 'Git'; ArpName = 'Git'; Status = 'Ready' }
            [pscustomobject]@{ Script = 'package-bad.ps1'; Vendor = ''; Application = ''; CMName = ''; ArpName = ''; Status = 'Read error: x' }
        )
        $out = @(Get-DiscoveryPackagerInput -Rows $rows)
        $out.Count | Should -Be 1
        $out[0].Script | Should -Be 'package-git.ps1'
        $out[0].App | Should -Be 'Git for Windows'
        $out[0].Vendor | Should -Be 'Git'
        $out[0].CMName | Should -Be 'Git'
        $out[0].ArpName | Should -Be 'Git'
    }
}

Describe 'Invoke-DiscoveryScan' {
    BeforeEach {
        $script:snap = [pscustomobject]@{ Rows = @([pscustomobject]@{ DisplayName = 'Git'; Publisher = 'Git'; Version = '2.0'; Architecture = 'x64'; ClientCount = 3 }); Applications = @() }
        Mock Resolve-CMDatabaseTarget { [pscustomobject]@{ Server = 'cm01'; Database = 'CM_MCM' } }
        Mock Get-CMInventorySnapshot { $script:snap }
        Mock Find-DiscoveryCandidate { @([pscustomobject]@{ Script = 'package-git.ps1'; CMName = 'Git'; Vendor = 'Git'; MatchedName = 'Git' }) }
        Mock Get-DiscoveryStatusText { 'Discovered 1 app.' }
    }

    It 'returns the candidates and the status text' {
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @('package-git.ps1') -DismissedScript @()
        $r.Ok | Should -BeTrue
        @($r.Candidates).Count | Should -Be 1
        $r.Candidates[0].Script | Should -Be 'package-git.ps1'
        $r.StatusText | Should -Be 'Discovered 1 app.'
        Should -Invoke Get-CMInventorySnapshot -Times 1 -ParameterFilter { $Server -eq 'cm01' -and $Database -eq 'CM_MCM' }
        Should -Invoke Get-DiscoveryStatusText -Times 1 -ParameterFilter { $CandidateCount -eq 1 }
    }

    It 'runs the not-packaged scan without -All and keeps the filter lists (default Discover)' {
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @('package-git.ps1') -DismissedScript @()
        $r.Ok | Should -BeTrue
        Should -Invoke Find-DiscoveryCandidate -Times 1 -ParameterFilter { -not $All }
        Should -Invoke Get-DiscoveryStatusText -Times 1 -ParameterFilter { -not $All }
    }

    It 'with -All uses the same connection and snapshot and asks for every supported app' {
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -ServerOverride 'sql01' -DatabaseOverride 'CM_X' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @('package-7zip.ps1') -All
        $r.Ok | Should -BeTrue
        @($r.Candidates).Count | Should -Be 1
        Should -Invoke Resolve-CMDatabaseTarget -Times 1 -ParameterFilter { $ServerOverride -eq 'sql01' -and $DatabaseOverride -eq 'CM_X' }
        Should -Invoke Get-CMInventorySnapshot -Times 1
        Should -Invoke Find-DiscoveryCandidate -Times 1 -ParameterFilter { $All -and @($Packager).Count -eq 2 }
        Should -Invoke Get-DiscoveryStatusText -Times 1 -ParameterFilter { $All -and $CandidateCount -eq 1 }
    }

    It 'passes the hidden and dismissed lists to the matcher' {
        [void](Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @('package-git.ps1', 'package-7zip.ps1') -DismissedScript @('package-7zip.ps1'))
        Should -Invoke Find-DiscoveryCandidate -Times 1 -ParameterFilter {
            @($HiddenScript).Count -eq 2 -and @($DismissedScript) -contains 'package-7zip.ps1' -and @($Packager).Count -eq 2
        }
    }

    It 'passes the SQL overrides only when they are set' {
        [void](Invoke-DiscoveryScan -SiteCode 'MCM' -ServerOverride 'sql01' -DatabaseOverride 'CM_X' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @())
        Should -Invoke Resolve-CMDatabaseTarget -Times 1 -ParameterFilter { $SiteCode -eq 'MCM' -and $ServerOverride -eq 'sql01' -and $DatabaseOverride -eq 'CM_X' }
        [void](Invoke-DiscoveryScan -SiteCode 'MCM' -ServerOverride '' -DatabaseOverride '  ' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @())
        Should -Invoke Resolve-CMDatabaseTarget -Times 1 -ParameterFilter { [string]::IsNullOrEmpty($ServerOverride) -and [string]::IsNullOrEmpty($DatabaseOverride) }
    }

    It 'passes no site code when the site code is blank' {
        [void](Invoke-DiscoveryScan -SiteCode '  ' -ServerOverride 'sql01' -DatabaseOverride 'CM_X' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @())
        Should -Invoke Resolve-CMDatabaseTarget -Times 1 -ParameterFilter { [string]::IsNullOrEmpty($SiteCode) -and $ServerOverride -eq 'sql01' }
    }

    It 'returns zero candidates with the status text and no error' {
        Mock Find-DiscoveryCandidate { }
        Mock Get-DiscoveryStatusText { 'No inventory data.' }
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @()
        $r.Ok | Should -BeTrue
        @($r.Candidates).Count | Should -Be 0
        $r.StatusText | Should -Be 'No inventory data.'
        Should -Invoke Get-DiscoveryStatusText -Times 1 -ParameterFilter { $CandidateCount -eq 0 }
    }

    It 'returns the plain message when the SQL query fails' {
        Mock Get-CMInventorySnapshot { throw 'Login failed for the ConfigMgr site database on cm01.' }
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @()
        $r.Ok | Should -BeFalse
        $r.Error | Should -Be 'Login failed for the ConfigMgr site database on cm01.'
        @($r.Candidates).Count | Should -Be 0
        Should -Invoke Find-DiscoveryCandidate -Times 0
    }

    It 'returns a plain message when the target has no server' {
        Mock Resolve-CMDatabaseTarget { [pscustomobject]@{ Server = ''; Database = 'CM_MCM' } }
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @()
        $r.Ok | Should -BeFalse
        $r.Error | Should -Match 'SQL server'
        Should -Invoke Get-CMInventorySnapshot -Times 0
    }

    It 'returns a plain message when the discovery module is not loaded' {
        Mock Get-Command { $null } -ParameterFilter { $Name -eq 'Get-CMInventorySnapshot' }
        $r = Invoke-DiscoveryScan -SiteCode 'MCM' -Packager (New-ScanPackager) -HiddenScript @() -DismissedScript @()
        $r.Ok | Should -BeFalse
        $r.Error | Should -Match 'module'
    }
}

Describe 'Discover button availability' {
    BeforeAll {
        function New-SidebarPrefs {
            param([string]$SiteCode = 'MCM', [bool]$ConfigMgr = $true, [bool]$Console = $false, [string]$Server = '', [string]$Database = '')
            [pscustomobject]@{
                Systems              = [pscustomobject]@{ ConfigMgr = $ConfigMgr; Intune = $false; Wsus = $false }
                SiteCode             = $SiteCode
                DetectedTools        = [pscustomobject]@{ ConfigMgrConsole = [pscustomobject]@{ Found = $Console } }
                Intune               = [pscustomobject]@{ TenantId = ''; ClientId = ''; ClientSecretProtected = '' }
                Wsus                 = [pscustomobject]@{ ServerName = '' }
                DiscoverySqlServer   = $Server
                DiscoverySqlDatabase = $Database
            }
        }
    }

    It 'is enabled with a site code and no console' {
        $s = Get-SidebarSystemState -Prefs (New-SidebarPrefs)
        $s.DiscoverEnabled | Should -BeTrue
        $s.DiscoverToolTip | Should -Match 'hardware inventory'
    }

    It 'offers Discover all under the same conditions as Discover and says what it does' {
        $s = Get-SidebarSystemState -Prefs (New-SidebarPrefs)
        $s.DiscoverAllEnabled | Should -BeTrue
        $s.DiscoverAllToolTip | Should -Match 'whether or not a ConfigMgr application exists'
        (Get-SidebarSystemState -Prefs (New-SidebarPrefs -SiteCode '')).DiscoverAllEnabled | Should -BeFalse
        (Get-SidebarSystemState -Prefs (New-SidebarPrefs -SiteCode '')).DiscoverAllToolTip | Should -Match 'site code'
        (Get-SidebarSystemState -Prefs (New-SidebarPrefs -ConfigMgr $false)).DiscoverAllEnabled | Should -BeFalse
    }

    It 'is disabled without a site code or a database override and says what to set' {
        $s = Get-SidebarSystemState -Prefs (New-SidebarPrefs -SiteCode '')
        $s.DiscoverEnabled | Should -BeFalse
        $s.DiscoverToolTip | Should -Match 'site code'
    }

    It 'is enabled without a site code when both SQL overrides are set' {
        $s = Get-SidebarSystemState -Prefs (New-SidebarPrefs -SiteCode '' -Server 'sql01' -Database 'CM_MCM')
        $s.DiscoverEnabled | Should -BeTrue
    }

    It 'is disabled when ConfigMgr is not in use' {
        $s = Get-SidebarSystemState -Prefs (New-SidebarPrefs -ConfigMgr $false)
        $s.DiscoverEnabled | Should -BeFalse
        $s.DiscoverToolTip | Should -Match 'not in use'
    }
}

Describe 'Discover wiring in the GUI' {
    BeforeAll {
        $script:Source = [System.IO.File]::ReadAllText($script:GuiPath)
        $script:Xaml = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\MainWindow.xaml'))
    }

    It 'places the Discover button right after Check ConfigMgr in the same style' {
        $script:Xaml | Should -Match '(?s)x:Name="btnCheckMECM".*?/>\s*(<!--[^>]*-->\s*)?<Button x:Name="btnDiscover"\s+Style="\{StaticResource WorkflowButtonStyle\}"'
        $script:Xaml | Should -Match '(?s)x:Name="btnDiscover".*?<TextBlock Text="Discover Unmanaged Software" TextWrapping="Wrap"/>\s*</Button>'
    }

    It 'imports the discovery module in the GUI and in the background runspace' {
        ([regex]::Matches($script:Source, "AppPackagerDiscovery\.psm1")).Count | Should -BeGreaterOrEqual 2
    }

    It 'disables and themes the Discover button with the other workflow buttons' {
        $script:Source | Should -Match '\$script:WorkflowButtons = @\([^)]*\$btnDiscover'
        $script:Source | Should -Match '\$btnDiscover\.IsEnabled\s+= \$Enabled'
        $script:Source | Should -Match "@\(\`$btnDiscover, 'Discover'\)"
    }
}

# Q-292: the swap of the atomic save keeps the old file as <name>.bak. A preferences file of an earlier build that holds the
# NVD API key in plain text must not stay there. These cases use the Save-Preferences and Read-Preferences of this file.
Describe 'A save of the preferences keeps no copy with a plain NVD API key' {
    BeforeAll {
        $script:EnvBeforeNvd = @($env:APP_PACKAGER_DT_CONTENT_FALLBACK, $env:APP_PACKAGER_DT_SLOW_NETWORK_MODE)
        function Get-PlainKeyFile {
            @(Get-ChildItem -LiteralPath $TestDrive -Filter 'preferences.json*' -File | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match 'plain-nvd-key-55' })
        }
    }
    AfterAll {
        $env:APP_PACKAGER_DT_CONTENT_FALLBACK = $script:EnvBeforeNvd[0]
        $env:APP_PACKAGER_DT_SLOW_NETWORK_MODE = $script:EnvBeforeNvd[1]
    }
    BeforeEach {
        Get-ChildItem -LiteralPath $TestDrive -Filter 'preferences.json*' -File | Remove-Item -Force -ErrorAction SilentlyContinue
    }

    It 'keeps no copy with the plain key when the first save protects a key of an earlier build' {
        Set-Content -LiteralPath $script:prefPath -Value '{ "Vulnerability": { "NvdApiKey": "plain-nvd-key-55", "CacheTtlMinutes": 360 } }' -Encoding UTF8
        $p = Read-Preferences
        $p.Vulnerability.NvdApiKeyProtected | Should -Match '^[0-9a-f]{40,}$'
        Save-Preferences -Prefs $p
        (Get-PlainKeyFile).Count | Should -Be 0
        (Test-Path -LiteralPath ($script:prefPath + '.bak')) | Should -BeFalse
        (Read-Preferences).Vulnerability.NvdApiKeyProtected | Should -Be $p.Vulnerability.NvdApiKeyProtected
    }

    It 'deletes a copy with the plain key that an earlier save left, when it reads the preferences' {
        Save-Preferences -Prefs (Read-Preferences)
        Set-Content -LiteralPath ($script:prefPath + '.bak') -Value '{ "Vulnerability": { "NvdApiKey": "plain-nvd-key-55" } }' -Encoding UTF8
        $null = Read-Preferences
        (Get-PlainKeyFile).Count | Should -Be 0
        (Test-Path -LiteralPath $script:prefPath) | Should -BeTrue
    }

    It 'deletes a copy with the plain key that an earlier save left, when it saves the preferences' {
        Save-Preferences -Prefs (Read-Preferences)
        $p = Read-Preferences
        Set-Content -LiteralPath ($script:prefPath + '.bak') -Value '{ "Vulnerability": { "NvdApiKey": "plain-nvd-key-55" }' -Encoding UTF8
        Remove-Item -LiteralPath $script:prefPath -Force
        Save-Preferences -Prefs $p
        (Get-PlainKeyFile).Count | Should -Be 0
    }

    It 'puts back no copy with the plain key when the site settings cannot be saved' {
        Save-Preferences -Prefs (Read-Preferences)
        $p = Read-Preferences
        Set-Content -LiteralPath ($script:prefPath + '.bak') -Value '{ "Vulnerability": { "NvdApiKey": "plain-nvd-key-55" } }' -Encoding UTF8
        Mock Save-AppSiteSettings { throw 'site file locked' }
        { Save-Preferences -Prefs $p } | Should -Throw '*site file locked*'
        (Get-PlainKeyFile).Count | Should -Be 0
    }

    It 'keeps the copy with the plain key while the preferences file cannot be read' {
        Set-Content -LiteralPath $script:prefPath -Value '{}' -Encoding UTF8
        Set-Content -LiteralPath ($script:prefPath + '.bak') -Value '{ "Vulnerability": { "NvdApiKey": "plain-nvd-key-55" } }' -Encoding UTF8
        $held = [System.IO.File]::Open($script:prefPath, 'Open', 'Read', 'None')
        try {
            (Read-Preferences).Vulnerability.NvdApiKeyProtected | Should -Match '^[0-9a-f]{40,}$'
            (Test-Path -LiteralPath ($script:prefPath + '.bak')) | Should -BeTrue
        }
        finally { $held.Dispose() }
        $null = Read-Preferences
        (Get-PlainKeyFile).Count | Should -Be 0
    }

    It 'keeps the last good copy when it holds no plain key' {
        Save-Preferences -Prefs (Read-Preferences)
        $p = Read-Preferences
        $p.DiscoverySqlServer = 'sql02'
        Save-Preferences -Prefs $p
        $null = Read-Preferences
        (Test-Path -LiteralPath ($script:prefPath + '.bak')) | Should -BeTrue
        (Read-Preferences).DiscoverySqlServer | Should -BeExactly 'sql02'
    }
}
