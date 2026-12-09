#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Two keys of the site settings file that this app and App Packager Desktop both read and write: DistributionOverrides
    (the container Apps of this app is no application of Desktop) and ContentDistribution (two spellings of the DP group name).

.DESCRIPTION
    The data root is a temp folder (APP_PACKAGER_DATA_ROOT). Site codes are fictional (AB1) and hosts use example.com.
    No window and no ConfigMgr. The file shapes are the ones that the two apps write.
#>

BeforeAll {
    $script:RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:RepoRoot 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking -Global

    $tokens = $null; $errors = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
    if ($errors) { throw ($errors.Message -join '; ') }
    foreach ($name in 'Read-Preferences', 'Get-DeploymentTargetNames', 'Get-KnownDeploymentTarget', 'Resolve-FirstRunCompleted') {
        $fn = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }.GetNewClosure(), $false)
        if (-not $fn) { throw "start-apppackager.ps1 no longer defines $name." }
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    function Get-PreferencesPath { $script:PrefsFile }

    function script:New-Fixture {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ('sitekeys-' + [guid]::NewGuid().ToString('N'))
        $fx = [pscustomobject]@{ Root = $root; Data = (Join-Path $root 'data'); Out = (Join-Path $root 'out') }
        New-Item -ItemType Directory -Path $fx.Out -Force | Out-Null
        $script:Saved = @{}
        foreach ($n in 'APP_PACKAGER_DATA_ROOT', 'APP_PACKAGER_SITE', 'SUITE_CM_SITECODE') { $script:Saved[$n] = [Environment]::GetEnvironmentVariable($n) }
        $env:APP_PACKAGER_DATA_ROOT = $fx.Data
        $env:APP_PACKAGER_SITE = 'AB1'
        $env:SUITE_CM_SITECODE = $null
        $script:PrefsFile = Join-Path $root 'AppPackager.preferences.json'
        [IO.File]::WriteAllText($script:PrefsFile, '{ "SiteCode": "AB1", "CompanyName": "Example Corp" }', (New-Object Text.UTF8Encoding($false)))
        $fx
    }
    function script:Remove-Fixture {
        param($Fixture)
        foreach ($n in $script:Saved.Keys) { [Environment]::SetEnvironmentVariable($n, $script:Saved[$n]) }
        Remove-Item -LiteralPath $Fixture.Root -Recurse -Force -ErrorAction SilentlyContinue
    }
    function script:Get-SiteSettingsPath { Join-Path (Get-SuiteSiteFolder -SiteCode 'AB1') 'settings.json' }
    function script:Write-SiteSettingsText {
        param([string]$Text)
        $path = Get-SiteSettingsPath
        New-Item -ItemType Directory -Path (Split-Path $path -Parent) -Force | Out-Null
        [IO.File]::WriteAllText($path, $Text, (New-Object Text.UTF8Encoding($false)))
    }
    function script:Read-SiteSettingsText { [IO.File]::ReadAllText((Get-SiteSettingsPath)) }
    function script:New-Prefs {
        param($Apps = ([pscustomobject]@{}))
        [pscustomobject]@{
            SiteCode = 'AB1'
            ContentDistribution = [pscustomobject]@{ AutoDistribute = $true; DPGroupName = 'Site DPG' }
            DistributionOverrides = [pscustomobject]@{ Apps = $Apps }
        }
    }
}

Describe 'DistributionOverrides in the site settings file' {
    BeforeEach { $script:Fx = New-Fixture }
    AfterEach { Remove-Fixture -Fixture $script:Fx }

    It 'leaves the empty container Apps out of the file' {
        Save-AppSiteSettings -Prefs (New-Prefs) | Should -BeTrue
        $text = Read-SiteSettingsText
        $text | Should -Not -Match '"Apps"'
        ($text | ConvertFrom-Json).PSObject.Properties['DistributionOverrides'] | Should -BeNullOrEmpty
        ($text | ConvertFrom-Json).ContentDistribution.DPGroupName | Should -Be 'Site DPG'
    }

    It 'writes the container Apps when it holds an entry' {
        $apps = [pscustomobject]@{ 'package-example' = [pscustomobject]@{ DpGroup = 'Edge DPs'; TestCollection = '' } }
        Save-AppSiteSettings -Prefs (New-Prefs -Apps $apps) | Should -BeTrue
        $s = Read-SiteSettingsText | ConvertFrom-Json
        $s.DistributionOverrides.Apps.'package-example'.DpGroup | Should -Be 'Edge DPs'
    }

    It 'removes the container Apps that an earlier save wrote when it is empty, and keeps the names of Desktop' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "Apps": {}, "catalog:0123456789abcdef": { "DpGroupName": "Desktop DPG", "TestCollectionName": "" } } }'
        Save-AppSiteSettings -Prefs (New-Prefs) | Should -BeTrue
        $o = (Read-SiteSettingsText | ConvertFrom-Json).DistributionOverrides
        $o.PSObject.Properties['Apps'] | Should -BeNullOrEmpty
        $o.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
    }

    It 'removes the entry-less application that an earlier Desktop wrote under the name Apps' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "Apps": { "DpGroupName": "", "TestCollectionName": "" } } }'
        Save-AppSiteSettings -Prefs (New-Prefs) | Should -BeTrue
        Read-SiteSettingsText | Should -Not -Match '"Apps"'
    }

    It 'keeps both the entries of this app and the names of Desktop' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "catalog:0123456789abcdef": { "DpGroupName": "Desktop DPG" } } }'
        $apps = [pscustomobject]@{ 'package-example' = [pscustomobject]@{ DpGroup = 'Edge DPs'; TestCollection = '' } }
        Save-AppSiteSettings -Prefs (New-Prefs -Apps $apps) | Should -BeTrue
        $o = (Read-SiteSettingsText | ConvertFrom-Json).DistributionOverrides
        $o.Apps.'package-example'.DpGroup | Should -Be 'Edge DPs'
        $o.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
    }

    It 'writes no secret that a stored override of Desktop holds, and keeps its other values' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "catalog:0123456789abcdef": { "DpGroupName": "Desktop DPG", "ApiKey": "dummy-api-key", "Password": "dummy-pass", "WebhookUrl": "https://example.com/dummy", "Nested": { "ClientSecret": "dummy-secret", "Keep": "yes" } } } }'
        $apps = [pscustomobject]@{ 'package-example' = [pscustomobject]@{ DpGroup = 'Edge DPs'; TestCollection = '' } }
        Save-AppSiteSettings -Prefs (New-Prefs -Apps $apps) | Should -BeTrue
        $text = Read-SiteSettingsText
        $text | Should -Not -Match 'dummy-api-key|dummy-pass|dummy-secret|example.com/dummy|ApiKey|ClientSecret'
        $o = ($text | ConvertFrom-Json).DistributionOverrides
        $o.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
        $o.'catalog:0123456789abcdef'.Nested.Keep | Should -Be 'yes'
        $o.Apps.'package-example'.DpGroup | Should -Be 'Edge DPs'
    }

    It 'reads an existing file that holds {"Apps":{}} and the site values next to it' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "AutoDistribute": true, "DPGroupName": "Site DPG" }, "DistributionOverrides": { "Apps": {} } }'
        $data = Merge-AppSiteIntoPreferenceData -Data ([pscustomobject]@{ SiteCode = 'XXX' })
        $data.ContentDistribution.DPGroupName | Should -Be 'Site DPG'
        @($data.DistributionOverrides.Apps.PSObject.Properties).Count | Should -Be 0
        (Resolve-ContentDistribution -ContentDistribution $data.ContentDistribution -Overrides $data.DistributionOverrides.Apps -ApplicationId 'catalog:package-example').DPGroupName | Should -Be 'Site DPG'
    }

    It 'reads a file in which Desktop wrote its own names under DistributionOverrides without an error' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "catalog:0123456789abcdef": { "DpGroupName": "Desktop DPG" } } }'
        $data = Merge-AppSiteIntoPreferenceData -Data ([pscustomobject]@{ SiteCode = 'XXX' })
        $data.DistributionOverrides.PSObject.Properties['Apps'] | Should -BeNullOrEmpty
        $data.DistributionOverrides.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
    }

    It 'does not add the empty container when the earlier preferences copy it into a site' {
        $legacy = [pscustomobject]@{ DistributionOverrides = [pscustomobject]@{ Apps = [pscustomobject]@{} }; ContentDistribution = [pscustomobject]@{ DPGroupName = 'Earlier DPG' } }
        Write-SiteSettingsText '{ "SiteCode": "AB1" }'
        InModuleScope AppPackagerCommon -Parameters @{ Legacy = $legacy } { param($Legacy) Add-AppSiteMissingSettings -SiteName 'AB1' -Source $Legacy }
        $s = Read-SiteSettingsText | ConvertFrom-Json
        $s.PSObject.Properties['DistributionOverrides'] | Should -BeNullOrEmpty
        $s.ContentDistribution.DPGroupName | Should -Be 'Earlier DPG'
    }

    It 'exports the names that Desktop wrote under DistributionOverrides, with no Apps container' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "Apps": {}, "catalog:0123456789abcdef": { "DpGroupName": "Desktop DPG", "TestCollectionName": "" } } }'
        Update-AppSiteIdentity -SiteName 'AB1' -Provider 'cm01.example.com'
        $path = Join-Path $script:Fx.Out 'ab1-desktop.zip'
        (Export-AppSiteFile -SiteName 'AB1' -Path $path).Ok | Should -BeTrue
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($path)
        try {
            $reader = New-Object IO.StreamReader($zip.GetEntry('settings.json').Open())
            try { $json = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        finally { $zip.Dispose() }
        $o = ($json | ConvertFrom-Json).DistributionOverrides
        $o.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
        $o.PSObject.Properties['Apps'] | Should -BeNullOrEmpty
    }

    It 'does not export the empty container in a site file' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "AutoDistribute": true, "DPGroupName": "Site DPG" }, "DistributionOverrides": { "Apps": {} } }'
        Update-AppSiteIdentity -SiteName 'AB1' -Provider 'cm01.example.com'
        $path = Join-Path $script:Fx.Out 'ab1.zip'
        (Export-AppSiteFile -SiteName 'AB1' -Path $path).Ok | Should -BeTrue
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [IO.Compression.ZipFile]::OpenRead($path)
        try {
            $entry = $zip.GetEntry('settings.json')
            $reader = New-Object IO.StreamReader($entry.Open())
            try { $json = $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        finally { $zip.Dispose() }
        $json | Should -Not -Match 'DistributionOverrides'
        $json | Should -Match 'Site DPG'
    }
}

Describe 'Discover source in the site settings file' {
    BeforeEach { $script:Fx = New-Fixture }
    AfterEach { Remove-Fixture -Fixture $script:Fx }

    It 'is a site-scoped preference and round-trips through settings.json' {
        Get-AppSiteScopedKey | Should -Contain 'DiscoverySource'
        Save-AppSiteSettings -Prefs ([pscustomobject]@{ SiteCode = 'AB1'; DiscoverySource = 'AdminService' }) | Should -BeTrue
        (Get-AppSiteSettings -SiteName 'AB1').DiscoverySource | Should -Be 'AdminService'
        (Merge-AppSiteIntoPreferenceData -Data ([pscustomobject]@{ SiteCode = 'AB1' })).DiscoverySource | Should -Be 'AdminService'
    }
}

Describe 'The two spellings of the DP group name in the site settings file' {
    BeforeEach { $script:Fx = New-Fixture }
    AfterEach { Remove-Fixture -Fixture $script:Fx }

    It 'reads the spelling of Desktop (DpGroupName) when it is the only one' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "AutoDistribute": true, "DpGroupName": "Desktop DPG", "TestCollectionName": "Desktop test" } }'
        $prefs = Read-Preferences
        $prefs.ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
        $prefs.ContentDistribution.TestCollectionName | Should -Be 'Desktop test'
        $prefs.ContentDistribution.AutoDistribute | Should -BeTrue
    }

    It 'reads the spelling of this app (DPGroupName) when it is the only one' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "AutoDistribute": true, "DPGroupName": "PowerShell DPG" } }'
        (Read-Preferences).ContentDistribution.DPGroupName | Should -Be 'PowerShell DPG'
    }

    It 'reads the file when both spellings are present with different values, and the spelling of Desktop wins (<Order>)' -ForEach @(
        @{ Order = 'this app first'; Text = '{ "SiteCode": "AB1", "ProviderMachineName": "cm01.example.com", "ContentDistribution": { "AutoDistribute": true, "DPGroupName": "PowerShell DPG", "DpGroupName": "Desktop DPG" } }' }
        @{ Order = 'Desktop first'; Text = '{ "SiteCode": "AB1", "ProviderMachineName": "cm01.example.com", "ContentDistribution": { "AutoDistribute": true, "DpGroupName": "Desktop DPG", "DPGroupName": "PowerShell DPG" } }' }
    ) {
        Write-SiteSettingsText $Text
        $prefs = Read-Preferences
        $prefs.ProviderMachineName | Should -Be 'cm01.example.com'
        $prefs.ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
        $prefs.ContentDistribution.AutoDistribute | Should -BeTrue
        (Get-AppSiteSettings -SiteName 'AB1').ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
    }

    It 'reads the file when both spellings are present with the same value' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "DPGroupName": "Same DPG", "DpGroupName": "Same DPG" } }'
        (Read-Preferences).ContentDistribution.DPGroupName | Should -Be 'Same DPG'
    }

    It 'reads the empty value of Desktop over a value of this app, as Desktop does' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "ContentDistribution": { "DPGroupName": "PowerShell DPG", "DpGroupName": "" } }'
        (Read-Preferences).ContentDistribution.DPGroupName | Should -BeNullOrEmpty
    }

    It 'does not change the text of a file that holds one spelling' {
        InModuleScope AppPackagerCommon {
            $one = '{ "ContentDistribution": { "DPGroupName": "A" } }'
            Resolve-AppSiteSpelling -Text $one | Should -BeExactly $one
            Resolve-AppSiteSpelling -Text '' | Should -BeNullOrEmpty
            Resolve-AppSiteSpelling -Text $null | Should -BeNullOrEmpty
        }
    }

    It 'keeps a value that names the word and is no property name' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "CompanyName": "see DPGroupName: here", "ContentDistribution": { "DpGroupName": "Desktop DPG" } }'
        $prefs = Read-Preferences
        $prefs.CompanyName | Should -Be 'Example Corp'
        $prefs.ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
    }

    It 'keeps the DP group of the site when Desktop wrote DpGroupName under DistributionOverrides' {
        Write-SiteSettingsText '{"SiteCode":"AB1","ContentDistribution":{"AutoDistribute":true,"DPGroupName":"Site DPG"},"DistributionOverrides":{"catalog:0123456789abcdef":{"DpGroupName":"Desktop DPG","TestCollectionName":""}}}'
        $prefs = Read-Preferences
        $prefs.ContentDistribution.DPGroupName | Should -Be 'Site DPG'
        $prefs.ContentDistribution.AutoDistribute | Should -BeTrue
        (Get-AppSiteSettings -SiteName 'AB1').DistributionOverrides.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'Desktop DPG'
    }

    It 'renames only inside ContentDistribution when it holds both spellings and the overrides hold one each' {
        Write-SiteSettingsText '{"DistributionOverrides":{"a":{"DPGroupName":"Override A"},"b":{"DpGroupName":"Override B"}},"SiteCode":"AB1","ContentDistribution":{"DPGroupName":"PowerShell DPG","DpGroupName":"Desktop site DPG"}}'
        $site = Get-AppSiteSettings -SiteName 'AB1'
        $site.ContentDistribution.DPGroupName | Should -Be 'Desktop site DPG'
        $site.DistributionOverrides.a.DPGroupName | Should -Be 'Override A'
        $site.DistributionOverrides.b.DpGroupName | Should -Be 'Override B'
    }

    It 'leaves the value of the site alone when only the overrides hold the other spelling' {
        Write-SiteSettingsText '{"DistributionOverrides":{"a":{"DPGroupName":"Override A"},"b":{"DpGroupName":"Override B"}},"SiteCode":"AB1","ContentDistribution":{"DPGroupName":"Site DPG"}}'
        $site = Get-AppSiteSettings -SiteName 'AB1'
        $site.ContentDistribution.DPGroupName | Should -Be 'Site DPG'
        $site.DistributionOverrides.a.DPGroupName | Should -Be 'Override A'
    }

    It 'finds ContentDistribution when braces and quotes sit inside strings of other values' {
        Write-SiteSettingsText '{"CompanyName":"a { \" } \"ContentDistribution\": {","ContentDistribution":{"DPGroupName":"PowerShell DPG","DpGroupName":"Desktop DPG"}}'
        (Get-AppSiteSettings -SiteName 'AB1').ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
    }

    It 'reads a brace and an escaped quote inside a string value of ContentDistribution' {
        Write-SiteSettingsText '{"SiteCode":"AB1","ContentDistribution":{"TestCollectionName":"a \" } { b","DPGroupName":"PowerShell DPG","DpGroupName":"Desktop DPG"},"CompanyName":"After"}'
        $site = Get-AppSiteSettings -SiteName 'AB1'
        $site.ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
        $site.ContentDistribution.TestCollectionName | Should -Be 'a " } { b'
        $site.CompanyName | Should -Be 'After'
    }

    It 'leaves a ContentDistribution key at depth 2 alone' {
        InModuleScope AppPackagerCommon {
            $text = '{"Other":{"ContentDistribution":{"DPGroupName":"A","DpGroupName":"B"}}}'
            Resolve-AppSiteSpelling -Text $text | Should -BeExactly $text
        }
    }

    It 'leaves a ContentDistribution that is no object alone: <Name>' -ForEach @(
        @{ Name = 'null'; Json = 'null' }
        @{ Name = 'string'; Json = '"DPGroupName DpGroupName"' }
        @{ Name = 'array'; Json = '[{"DPGroupName":"A","DpGroupName":"B"}]' }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ Json = $Json } {
            param($Json)
            $text = '{"ContentDistribution":' + $Json + ',"Note":"DPGroupName DpGroupName"}'
            Resolve-AppSiteSpelling -Text $text | Should -BeExactly $text
        }
    }

    It 'reads a file with CRLF line ends and both spellings' {
        Write-SiteSettingsText ("{`r`n  `"SiteCode`": `"AB1`",`r`n  `"ContentDistribution`": {`r`n    `"DPGroupName`": `"PowerShell DPG`",`r`n    `"DpGroupName`": `"Desktop DPG`"`r`n  }`r`n}`r`n")
        (Get-AppSiteSettings -SiteName 'AB1').ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
    }

    It 'reads a ContentDistribution key in lower case or with a unicode escape: <Name>' -ForEach @(
        @{ Name = 'lower case'; Key = 'contentdistribution' }
        @{ Name = 'unicode escape'; Key = '\u0043ontentDistribution' }
    ) {
        Write-SiteSettingsText ('{"SiteCode":"AB1","' + $Key + '":{"DPGroupName":"PowerShell DPG","DpGroupName":"Desktop DPG"}}')
        (Get-AppSiteSettings -SiteName 'AB1').ContentDistribution.DPGroupName | Should -Be 'Desktop DPG'
    }

    It 'returns a text at once when one of the two spellings is missing' {
        InModuleScope AppPackagerCommon {
            Mock Get-AppSiteJsonObjectSpan { throw 'scanned' }
            { Resolve-AppSiteSpelling -Text '{"ContentDistribution":{"DPGroupName":"A"}}' } | Should -Not -Throw
            { Resolve-AppSiteSpelling -Text '{"ContentDistribution":{"DpGroupName":"A"}}' } | Should -Not -Throw
        }
    }

    It 'keeps one Apps entry when a stored name differs from Apps only in case' {
        InModuleScope AppPackagerCommon {
            $stored = '{"apps":{"old":{"DpGroup":"X"}},"catalog:0123456789abcdef":{"DpGroupName":"D"}}' | ConvertFrom-Json
            $value = '{"Apps":{"package-x":{"DpGroup":"G","TestCollection":""}}}' | ConvertFrom-Json
            $merged = ConvertTo-AppSiteDistributionOverride -Value $value -Stored $stored
            @($merged.PSObject.Properties | Where-Object { $_.Name -ieq 'Apps' }).Count | Should -Be 1
            @($merged.PSObject.Properties | Where-Object { $_.Name -ceq 'Apps' }).Count | Should -Be 1
            $merged.Apps.'package-x'.DpGroup | Should -Be 'G'
            $merged.'catalog:0123456789abcdef'.DpGroupName | Should -Be 'D'
            { ConvertTo-Json -InputObject $merged -Depth 6 | ConvertFrom-Json } | Should -Not -Throw
            $only = ConvertTo-AppSiteDistributionOverride -Value ([pscustomobject]@{}) -Stored $stored
            @($only.PSObject.Properties.Name) | Should -Be @('catalog:0123456789abcdef')
        }
    }
}

Describe 'The secrets and the form of the stored overrides of Desktop' {
    BeforeEach { $script:Fx = New-Fixture }
    AfterEach { Remove-Fixture -Fixture $script:Fx }

    It 'keeps lists, empty lists and time texts of a stored override as they were' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "catalog:0123456789abcdef": { "DpGroupName": "D", "Tags": ["a"], "Empty": [], "Changed": "2026-12-06T10:00:00+02:00", "Two": ["x", "y"] } } }'
        $apps = [pscustomobject]@{ 'package-example' = [pscustomobject]@{ DpGroup = 'Edge DPs'; TestCollection = '' } }
        Save-AppSiteSettings -Prefs (New-Prefs -Apps $apps) | Should -BeTrue
        $text = Read-SiteSettingsText
        $text | Should -Match '"Tags":\s*\[\s*"a"\s*\]'
        $text | Should -Match '"Empty":\s*\[\s*\]'
        $text | Should -Match '"Changed":\s*"2026-12-06T10:00:00\+02:00"'
        $text | Should -Match '"Two":\s*\[\s*"x",\s*"y"\s*\]'
    }

    It 'keeps the entry of an application whose id holds a secret word, and cleans its children' {
        Write-SiteSettingsText '{ "SiteCode": "AB1", "DistributionOverrides": { "catalog:password-manager": { "DpGroupName": "Keep DPG", "ApiKey": "dummy-key", "Nested": { "Password": "dummy-auth", "Fine": 1 } } } }'
        $apps = [pscustomobject]@{ 'package-token-tool' = [pscustomobject]@{ DpGroup = 'Edge DPs'; TestCollection = ''; Password = 'dummy-pass' } }
        Save-AppSiteSettings -Prefs (New-Prefs -Apps $apps) | Should -BeTrue
        $text = Read-SiteSettingsText
        $text | Should -Not -Match 'dummy-key|dummy-auth|dummy-pass|ApiKey|"Password"'
        $o = ($text | ConvertFrom-Json).DistributionOverrides
        $o.'catalog:password-manager'.DpGroupName | Should -Be 'Keep DPG'
        $o.'catalog:password-manager'.Nested.Fine | Should -Be 1
        $o.Apps.'package-token-tool'.DpGroup | Should -Be 'Edge DPs'
    }

    It 'copies a site file value without changing its form: <Name>' -ForEach @(
        @{ Name = 'one item list'; Expect = 'List1' }
        @{ Name = 'empty list'; Expect = 'List0' }
        @{ Name = 'list of lists'; Expect = 'ListOfLists' }
        @{ Name = 'time text with an offset'; Expect = 'Object' }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ Expect = $Expect } {
            param($Expect)
            $splat = @{}
            if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $splat['DateKind'] = 'String' }
            $source = switch ($Expect) {
                'List1' { , [object[]]@('a') }
                'List0' { , [object[]]@() }
                'ListOfLists' { , [object[]]@([object[]]@('a'), [object[]]@()) }
                default { ConvertFrom-Json -InputObject '{"Changed":"2026-12-06T10:00:00+02:00","Tags":["a"],"Empty":[]}' @splat }
            }
            $copy = ConvertTo-AppSiteCopy -Value $source
            switch ($Expect) {
                'List1' { ($copy -is [array]) | Should -BeTrue; $copy.Count | Should -Be 1; $copy[0] | Should -Be 'a' }
                'List0' { ($copy -is [array]) | Should -BeTrue; $copy.Count | Should -Be 0 }
                'ListOfLists' { $copy.Count | Should -Be 2; ($copy[0] -is [array]) | Should -BeTrue; ($copy[1] -is [array]) | Should -BeTrue; $copy[1].Count | Should -Be 0 }
                default {
                    $copy.Changed | Should -BeOfType ([string])
                    $copy.Changed | Should -BeExactly '2026-12-06T10:00:00+02:00'
                    ($copy.Tags -is [array]) | Should -BeTrue
                    ($copy.Empty -is [array]) | Should -BeTrue
                    $copy.Empty.Count | Should -Be 0
                }
            }
        }
    }

    It 'has one cleaner of secrets for the site file' {
        InModuleScope AppPackagerCommon {
            Get-Command -Name Remove-AppSiteSecret -ErrorAction SilentlyContinue | Should -BeNullOrEmpty
            Get-Command -Name Remove-AppSiteFileSecret -ErrorAction SilentlyContinue | Should -Not -BeNullOrEmpty
        }
    }

    It 'treats the name <Name> as a secret at any depth and inside lists' -ForEach @(
        @{ Name = 'ApiKey' }, @{ Name = 'api_key' }
        @{ Name = 'Token' }, @{ Name = 'ClientSecret' }, @{ Name = 'Password' }, @{ Name = 'Passwd' }, @{ Name = 'Credential' }, @{ Name = 'ProtectedValue' }, @{ Name = 'WebhookUrl' }
        @{ Name = 'Api-Key' }, @{ Name = 'apikey' }, @{ Name = 'Pwd' }, @{ Name = 'PrivateKey' }, @{ Name = 'private_key' }, @{ Name = 'AccessKey' }, @{ Name = 'access-key' }, @{ Name = 'Authorization' }, @{ Name = 'ConnectionString' }, @{ Name = 'connection_string' }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ Name = $Name } {
            param($Name)
            $node = [pscustomobject]@{ Keep = 'yes'; Inner = [pscustomobject]@{ Keep = 'yes' }; List = @([pscustomobject]@{ Keep = 'yes' }) }
            foreach ($target in @($node, $node.Inner, $node.List[0])) { $target | Add-Member -NotePropertyName $Name -NotePropertyValue 'dummy' }
            Remove-AppSiteFileSecret -Node $node
            @($node.PSObject.Properties.Name) | Should -Not -Contain $Name
            @($node.Inner.PSObject.Properties.Name) | Should -Not -Contain $Name
            @($node.List[0].PSObject.Properties.Name) | Should -Not -Contain $Name
            $node.Keep | Should -Be 'yes'
            $node.Inner.Keep | Should -Be 'yes'
        }
    }

    It 'holds the list of secret names that the shared library and Desktop hold' {
        # The shared library (SuiteCommon) and Desktop (SiteDataMigration) carry the same list. A name that only this app drops
        # is lost from the shared site file, so a change of the list is made in all three at once.
        InModuleScope AppPackagerCommon {
            $script:AppSiteSecretName | Should -BeExactly 'token|secret|password|passwd|pwd|apikey|api_key|api-key|privatekey|private_key|private-key|accesskey|access_key|access-key|authorization|connectionstring|connection_string|connection-string|credential|protected|webhook'
        }
    }

    It 'holds the same list as the shared library in this repository, read from the library' {
        # Lib\SuiteCommon\SuiteCommon.psm1 holds the list as $script:SuiteMigrationSecretName. A change in one place and not in
        # the other fails here. Desktop (SiteDataMigration.cs) is another repository: the pinned text above covers it until the
        # owner decides to extend the list in all three apps at once.
        $suite = InModuleScope SuiteCommon { $script:SuiteMigrationSecretName }
        $app = InModuleScope AppPackagerCommon { $script:AppSiteSecretName }
        $suite | Should -Not -BeNullOrEmpty
        $app | Should -BeExactly $suite
    }

    It 'keeps a time text of a list as text, and a date value of a list as text' {
        InModuleScope AppPackagerCommon {
            $value = [pscustomobject]@{ Dates = @('2026-12-06T10:00:00+02:00', [datetime]'2026-12-06T08:00:00Z'); One = 'a' }
            $copy = ConvertTo-AppSiteCopy -Value $value
            foreach ($item in $copy.Dates) { $item | Should -BeOfType ([string]) }
            $copy.Dates[0] | Should -BeExactly '2026-12-06T10:00:00+02:00'
            $list = ConvertTo-AppSiteCopy -Value @([datetime]'2026-12-06T08:00:00Z')
            $list[0] | Should -BeOfType ([string])
        }
    }

    It 'states that the result is assigned and not wrapped in @()' {
        InModuleScope AppPackagerCommon {
            (Get-Command ConvertTo-AppSiteCopy).ScriptBlock.ToString() | Should -Match 'Do not wrap the call in @\(\)'
            # The contract: one assigned call gives one array, also for an empty list.
            $copy = ConvertTo-AppSiteCopy -Value ([object[]]@())
            ($copy -is [array]) | Should -BeTrue
            $copy.Count | Should -Be 0
        }
    }

    It 'keeps time texts, numbers, lists and null also when the host has no -DateKind (PowerShell 7.0 to 7.4)' {
        # The check of the parameter is answered for an older host. On 7 the text is then read through Newtonsoft.Json with no
        # date parsing, and on 5.1 through ConvertFrom-Json, which keeps the text itself. The checks of the time text run on
        # the pwsh of the lab and of CI (windows-latest, not pinned): a host with -DateKind and one without give the same result.
        InModuleScope AppPackagerCommon {
            Mock Test-AppSiteJsonDateKind { $false }
            $json = '{"Changed":"2026-12-06T10:00:00+02:00","Tags":["a","2026-12-06T10:00:00Z"],"One":["x"],"Empty":[],"N":5,"Big":5000000000,"F":1.5,"B":true,"Z":null,"Inner":{"When":"2026-12-06"}}'
            $parsed = ConvertFrom-AppSiteJsonText -Text $json
            $parsed.Changed | Should -BeOfType ([string])
            $parsed.Changed | Should -BeExactly '2026-12-06T10:00:00+02:00'
            $parsed.Inner.When | Should -BeExactly '2026-12-06'
            ($parsed.Tags -is [array]) | Should -BeTrue
            $parsed.Tags[1] | Should -BeExactly '2026-12-06T10:00:00Z'
            ($parsed.One -is [array]) | Should -BeTrue
            $parsed.One.Count | Should -Be 1
            ($parsed.Empty -is [array]) | Should -BeTrue
            $parsed.Empty.Count | Should -Be 0
            $parsed.N | Should -Be 5
            $parsed.Big | Should -Be 5000000000
            $parsed.F | Should -Be 1.5
            $parsed.B | Should -BeTrue
            $parsed.Z | Should -BeNullOrEmpty
            $copy = ConvertTo-AppSiteCopy -Value $parsed
            $copy.Changed | Should -BeExactly '2026-12-06T10:00:00+02:00'
            $copy.Tags[1] | Should -BeExactly '2026-12-06T10:00:00Z'
        }
    }

    It 'keeps the names of the site settings that hold no secret word' -ForEach @(
        @{ Name = 'DpGroupName' }, @{ Name = 'TestCollectionName' }, @{ Name = 'AutoDistribute' }, @{ Name = 'ProviderMachine' }, @{ Name = 'SiteCode' }, @{ Name = 'KeyboardLayout' }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ Name = $Name } {
            param($Name)
            $node = [pscustomobject]@{}
            $node | Add-Member -NotePropertyName $Name -NotePropertyValue 'v'
            Remove-AppSiteFileSecret -Node $node
            @($node.PSObject.Properties.Name) | Should -Contain $Name
        }
    }

    It 'writes the entry of an application id that Desktop wrote in any case of Apps under the one Apps of this app' {
        InModuleScope AppPackagerCommon {
            $stored = '{"apps":{"old":{"DpGroup":"X"}},"catalog:0123456789abcdef":{"DpGroupName":"D","ApiKey":"dummy"}}' | ConvertFrom-Json
            $value = '{"Apps":{"package-x":{"DpGroup":"G","TestCollection":""}}}' | ConvertFrom-Json
            $merged = ConvertTo-AppSiteDistributionOverride -Value $value -Stored $stored
            @($merged.PSObject.Properties.Name) | Should -Be @('catalog:0123456789abcdef', 'Apps')
            @($merged.'catalog:0123456789abcdef'.PSObject.Properties.Name) | Should -Be @('DpGroupName')
        }
    }
}

