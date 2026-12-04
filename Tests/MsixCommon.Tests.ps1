#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
BeforeAll {
    Import-Module "$PSScriptRoot\..\Packagers\AppPackagerCommon.psd1" -Force -DisableNameChecking

    function Invoke-DetectionScript {
        # Runs the generated script against a stand-in for the registry base key.
        param([string]$Script, [string[]]$KeyName)
        $line = '(?m)^\$base = .*$'
        $stub = '$store = [pscustomobject]@{ }; $store | Add-Member ScriptMethod GetSubKeyNames { $KeyName }; $base = [pscustomobject]@{ }; $base | Add-Member ScriptMethod OpenSubKey { $store }'
        $text = [regex]::Replace($Script, $line, { $stub }).Replace('exit 0', '')
        & ([scriptblock]::Create($text))
    }
}

Describe 'MSIX publisher id' {
    It 'derives the id that Windows puts in a package full name' {
        Get-MsixPublisherId -Publisher 'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US' |
            Should -Be '8wekyb3d8bbwe'
    }
}

Describe 'MSIX detection script' {
    BeforeAll {
        $script:Detection = New-MsixDetectionScript -PackageIdentity 'Fixture.App' -PublisherId 'abc' -MinimumVersion '2.0.0.0'
    }

    It 'parses' {
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseInput($script:Detection, [ref]$null, [ref]$errors)
        @($errors).Count | Should -Be 0
    }

    It 'reports <Expected> for <Key>' -ForEach @(
        @{ Key = 'Fixture.App_2.0.0.0_x64__abc'; Expected = 'Installed' }
        @{ Key = 'Fixture.App_10.1.0.0_neutral_~_abc'; Expected = 'Installed' }
        @{ Key = 'Fixture.App_1.9.0.0_x64__abc'; Expected = $null }
        @{ Key = 'Fixture.App_2.0.0.0_x64__zzz'; Expected = $null }
        @{ Key = 'Fixture.Application_2.0.0.0_x64__abc'; Expected = $null }
    ) {
        Invoke-DetectionScript -Script $script:Detection -KeyName $Key | Should -Be $Expected
    }
}
