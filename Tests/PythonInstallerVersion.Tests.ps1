#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    A Python installer version (3.15.3150.0) compares as the Python release (3.15.3).

.DESCRIPTION
    Measured on CLIENT01 (2026-12-18) with Python 3.15.2 and 3.15.3: the installer file version and every Add or Remove Programs entry
    read 3.15.3150.0, python.exe and py.exe read 3.15.3, and HKLM\SOFTWARE\Python\PythonCore\3.15 reads 3.15.3. The vendor feed
    and the definition use 3.15.3. The third number of the installer version is micro * 1000 + 150 (release level 15 times 10, serial 0).
#>

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerDiscovery.psd1') -Force -Global -DisableNameChecking
    $tokens = $null; $errors = $null
    $gui = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
    if ($errors) { throw ($errors.Message -join '; ') }
    $fn = $gui.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Compare-SemVer' }, $false)
    . ([scriptblock]::Create($fn.Extent.Text))
    function New-TestApp { param([string]$Id, [string]$Version) [pscustomobject]@{ CiId = $Id; Title = 'Python - ' + $Id; SoftwareVersion = $Version; IsExpired = $false; DeploymentTypes = @([pscustomobject]@{ CiId = $Id + '1'; Name = 'x64' }) } }
}

Describe 'A Python installer version against the vendor release' {
    It 'orders <Site> against <Vendor> as <Expected>' -TestCases @(
        @{ Site = '3.15.2150.0'; Vendor = '3.15.3'; Expected = -1 }
        @{ Site = '3.15.3150.0'; Vendor = '3.15.3'; Expected = 0 }
        @{ Site = '3.15.4150.0'; Vendor = '3.15.3'; Expected = 1 }
        @{ Site = '3.15.3'; Vendor = '3.15.3150.0'; Expected = 0 }
        @{ Site = '3.15.2'; Vendor = '3.15.3150.0'; Expected = -1 }
        @{ Site = '3.15.150.0'; Vendor = '3.15.0'; Expected = 0 }
        @{ Site = '3.15.150.0'; Vendor = '3.15.1'; Expected = -1 }
        @{ Site = '3.13.10150.0'; Vendor = '3.13.10'; Expected = 0 }
        @{ Site = '3.13.9150.0'; Vendor = '3.13.10'; Expected = -1 }
        @{ Site = '3.14.11150.0'; Vendor = '3.15.3'; Expected = -1 }
        @{ Site = '3.15.100150.0'; Vendor = '3.15.3'; Expected = 1 }
    ) {
        param($Site, $Vendor, $Expected)
        Compare-SemVer -A $Site -B $Vendor | Should -Be $Expected
        Compare-SemVer -A $Site -B $Vendor -Strict | Should -Be $Expected
        Compare-SupersedenceVersion -A $Site -B $Vendor | Should -Be $Expected
    }

    It 'leaves <Value> against <Other> as it is' -TestCases @(
        @{ Value = '3.15.3150.0'; Other = '3.14.3' }
        @{ Value = '3.15.3150.0'; Other = '3.15.3.1' }
        @{ Value = '3.15.3122.0'; Other = '3.15.3' }
        @{ Value = '3.15.3150.1'; Other = '3.15.3' }
        @{ Value = '1.2.3150.0'; Other = '1.3.3' }
        @{ Value = '3.15.100150.0'; Other = '3.15.3' }
    ) {
        param($Value, $Other)
        ConvertTo-PythonReleaseVersion -Value $Value -Others @($Other) | Should -Be $Value
    }

    It 'reads <Value> as <Expected> against <Other>' -TestCases @(
        @{ Value = '3.15.2150.0'; Other = '3.15.3'; Expected = '3.15.2' }
        @{ Value = '3.15.150.0'; Other = '3.15.0'; Expected = '3.15.0' }
        @{ Value = '3.13.10150.0'; Other = '3.13.2'; Expected = '3.13.10' }
    ) {
        param($Value, $Other, $Expected)
        ConvertTo-PythonReleaseVersion -Value $Value -Others @('x', $Other) | Should -Be $Expected
    }

    It 'chooses the newest older application across both forms of the version' {
        $first = @((New-TestApp 'a' '3.15.1150.0'), (New-TestApp 'b' '3.15.2'))
        (Select-SupersedenceOldApplication -Applications $first -NewTitle 'Python - packaged' -NewVersion '3.15.3').Old.CiId | Should -Be 'b'
        $second = @((New-TestApp 'a' '3.15.1150.0'), (New-TestApp 'b' '3.15.2150.0'))
        (Select-SupersedenceOldApplication -Applications $second -NewTitle 'Python - packaged' -NewVersion '3.15.3').Old.CiId | Should -Be 'b'
        (Select-SupersedenceOldApplication -Applications @($second[1], $second[0]) -NewTitle 'Python - packaged' -NewVersion '3.15.3').Old.CiId | Should -Be 'b'
    }

    It 'picks the newest ConfigMgr application across both forms of the version' {
        $apps = @(
            [pscustomobject]@{ LocalizedDisplayName = 'Python'; SoftwareVersion = '3.15.1150.0' }
            [pscustomobject]@{ LocalizedDisplayName = 'Python'; SoftwareVersion = '3.15.2' })
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Python').SoftwareVersion | Should -Be '3.15.2'
        (Select-MecmApplicationMatch -Apps @($apps[1], $apps[0]) -CMName 'Python').SoftwareVersion | Should -Be '3.15.2'
    }
}
