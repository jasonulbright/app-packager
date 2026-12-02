#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    ContentDistribution.VerifyShareContent is a saved preference (default off), has an Options field, reaches the packager process and has its documentation.
#>

BeforeAll {
    $script:RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-apppackager.ps1'), [ref]$null, [ref]$null)
    foreach ($name in 'Read-Preferences', 'Resolve-FirstRunCompleted', 'Get-OptionsSectionDefinition', 'Set-DeploymentTypeContentEnvironment') {
        $node = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
        . ([scriptblock]::Create($node.Extent.Text))
    }
    function Get-PreferencesPath { $script:PrefsFile }
    $script:CommonText = Get-Content -LiteralPath (Join-Path $script:RepoRoot 'Packagers\AppPackagerCommon.psm1') -Raw
    function Write-TestPrefs {
        param($ContentDistribution)
        $script:PrefsFile = Join-Path $TestDrive ('p-' + [guid]::NewGuid().ToString('N') + '.json')
        ([pscustomobject]@{ ContentDistribution = $ContentDistribution } | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath $script:PrefsFile -Encoding ASCII
    }
}

Describe 'ContentDistribution.VerifyShareContent' {
    It 'defaults to off when no file exists' {
        $script:PrefsFile = Join-Path $TestDrive 'missing.json'
        (Read-Preferences).ContentDistribution.VerifyShareContent | Should -BeFalse
    }

    It 'reads <Value>' -ForEach @(@{ Value = $true }, @{ Value = $false }) {
        Write-TestPrefs -ContentDistribution ([pscustomobject]@{ AutoDistribute = $true; VerifyShareContent = $Value })
        (Read-Preferences).ContentDistribution.VerifyShareContent | Should -Be $Value
    }

    It 'keeps off for the string <Text>, as the packager process does' -ForEach @(@{ Text = 'false' }, @{ Text = 'true' }, @{ Text = '1' }) {
        Write-TestPrefs -ContentDistribution ([pscustomobject]@{ AutoDistribute = $true; VerifyShareContent = $Text })
        (Read-Preferences).ContentDistribution.VerifyShareContent | Should -BeFalse
    }

    It 'keeps the value when another setting holds a value that cannot be read' {
        $script:PrefsFile = Join-Path $TestDrive ('bad-' + [guid]::NewGuid().ToString('N') + '.json')
        '{ "EstimatedRuntimeMins": "abc", "ContentDistribution": { "AutoDistribute": true, "VerifyShareContent": true } }' | Set-Content -LiteralPath $script:PrefsFile -Encoding ASCII
        (Read-Preferences).ContentDistribution.VerifyShareContent | Should -BeTrue
    }

    It 'hands the value <Value> to the packager processes as <Expected>' -ForEach @(@{ Value = $true; Expected = '1' }, @{ Value = $false; Expected = '0' }) {
        $saved = $env:APP_PACKAGER_VERIFY_SHARE_CONTENT
        try {
            $prefs = [pscustomobject]@{ ContentFallback = 'Allow'; SlowNetworkDeploymentMode = 'Download'; ContentDistribution = [pscustomobject]@{ VerifyShareContent = $Value } }
            Set-DeploymentTypeContentEnvironment -Prefs $prefs
            $env:APP_PACKAGER_VERIFY_SHARE_CONTENT | Should -Be $Expected
        }
        finally { $env:APP_PACKAGER_VERIFY_SHARE_CONTENT = $saved }
    }

    It 'keeps off in a file from before the key' {
        Write-TestPrefs -ContentDistribution ([pscustomobject]@{ AutoDistribute = $true })
        (Read-Preferences).ContentDistribution.VerifyShareContent | Should -BeFalse
    }

    It 'has a field in Options, Packaging, Post Packaging with a label and a tooltip' {
        $field = (Get-OptionsSectionDefinition | Where-Object { $_.Id -eq 'postpackaging' }).Fields | Where-Object { $_.Id -eq 'dist.verify' }
        $field.Pref | Should -Be 'ContentDistribution.VerifyShareContent'
        $field.Kind | Should -Be 'Check'
        $field.Label | Should -Be 'Verify the content on the file share with SHA-256 after the copy'
        $field.Tip | Should -Match 'SHA-256'
        $field.Tip | Should -Match 'slower'
    }

    It 'describes the section so that the field fits' {
        $section = Get-OptionsSectionDefinition | Where-Object { $_.Id -eq 'postpackaging' }
        $section.Description | Should -Match 'copy of the content'
    }

    It 'is read by the packager process from the preferences file and hashes in one place only' {
        $script:CommonText | Should -Match 'function Get-VerifyShareContentSetting'
        $script:CommonText | Should -Match '\$hashShare = Get-VerifyShareContentSetting'
        $script:CommonText | Should -Match "VerifyShareContent'\]"
        ([regex]::Matches($script:CommonText, 'Compare-ShareFileHashes -Root')).Count | Should -Be 1
    }

    It 'is described in the documentation' {
        foreach ($page in 'README.md', 'docs\core\options.md', 'docs\core\stage-publish.md') {
            (Get-Content -LiteralPath (Join-Path $script:RepoRoot $page) -Raw) | Should -Match 'Verify content' -Because $page
        }
    }
}
