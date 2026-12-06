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

    function script:New-Fixture {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ('sitekeys-' + [guid]::NewGuid().ToString('N'))
        $fx = [pscustomobject]@{ Root = $root; Data = (Join-Path $root 'data'); Out = (Join-Path $root 'out') }
        New-Item -ItemType Directory -Path $fx.Out -Force | Out-Null
        $script:Saved = @{}
        foreach ($n in 'APP_PACKAGER_DATA_ROOT', 'APP_PACKAGER_SITE', 'SUITE_CM_SITECODE') { $script:Saved[$n] = [Environment]::GetEnvironmentVariable($n) }
        $env:APP_PACKAGER_DATA_ROOT = $fx.Data
        $env:APP_PACKAGER_SITE = 'AB1'
        $env:SUITE_CM_SITECODE = $null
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
