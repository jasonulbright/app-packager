#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Check ConfigMgr finds the application that a packager creates, in four tiers, and picks the best fit when several match.

.DESCRIPTION
    Tier 1 the title equals CMName, tier 2 the CMName words with release details, tier 3 the title starts with the CMName words
    (the installer names it: "PuTTY release 0.85 (64-bit)"), tier 4 the Add/Remove Programs name of the packager ("Microsoft Azure PowerShell - *").
    The names of the applications that the packagers create do not change; only the search is wider. The ConfigMgr cmdlet is a stub that
    answers from a list, with the wildcard of the real -Name parameter.
#>

BeforeAll {
    $script:PackagersRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'Packagers'
    Import-Module (Join-Path $script:PackagersRoot 'AppPackagerDiscovery.psd1') -Force

    function global:Get-CMApplication {
        param([string]$Name, $ErrorAction)
        $pattern = New-Object System.Management.Automation.WildcardPattern($Name, [System.Management.Automation.WildcardOptions]::IgnoreCase)
        @($global:TierApps | Where-Object { $pattern.IsMatch($_.LocalizedDisplayName) })
    }
    function global:New-App([string]$Title, [string]$Version = '1.0') {
        [pscustomobject]@{ LocalizedDisplayName = $Title; Name = $Title; SoftwareVersion = $Version }
    }
}

AfterAll {
    Remove-Item function:\global:Get-CMApplication -ErrorAction SilentlyContinue
    Remove-Variable -Name TierApps -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Find-MecmApplicationByName' {
    It 'finds <Created> by CMName <CMName> in tier <Tier>' -ForEach @(
        @{ CMName = 'PuTTY'; Arp = 'PuTTY release * (64-bit)'; Created = 'PuTTY release 0.85 (64-bit)'; Tier = 'prefix' }
        @{ CMName = 'Azure PowerShell'; Arp = 'Microsoft Azure PowerShell - *'; Created = 'Microsoft Azure PowerShell - November 2026'; Tier = 'arp' }
        @{ CMName = 'Intune Debug Toolkit'; Arp = 'IntuneDebugTools*'; Created = 'IntuneDebugTools'; Tier = 'arp' }
        @{ CMName = 'Git'; Arp = ''; Created = 'Git 2.47.1 (x64)'; Tier = 'rule' }
        @{ CMName = 'Audacity'; Arp = ''; Created = 'Audacity'; Tier = 'name' }
    ) {
        $global:TierApps = @((New-App $Created '1.2'), (New-App 'GitHub Desktop' '3.4'))
        $hit = Find-MecmApplicationByName -CMName $CMName -ArpName $Arp
        $hit.Tier | Should -Be $Tier
        @($hit.Apps)[0].LocalizedDisplayName | Should -Be $Created
    }

    It 'finds nothing when no title carries the name' {
        $global:TierApps = @((New-App 'Microsoft Azure CLI'), (New-App 'Digit Tool'))
        (Find-MecmApplicationByName -CMName 'Git' -ArpName '').Tier | Should -Be ''
        (Find-MecmApplicationByName -CMName 'Azure PowerShell' -ArpName 'Microsoft Azure PowerShell - *').Tier | Should -Be ''
    }
}

Describe 'Select-MecmApplicationMatch' {
    It 'prefers the exact title at the same or a higher version (<Named>)' -ForEach @(@{ Named = '3.7.9' }, @{ Named = '3.8' }) {
        $apps = @((New-App 'Audacity - 3.7.9' '3.7.9'), (New-App 'Audacity' $Named))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Audacity').LocalizedDisplayName | Should -Be 'Audacity'
    }
    It 'does not let the exact title hide a newer versioned title' {
        $global:TierApps = @((New-App 'Python' '3.7.4'), (New-App 'Python 3.9.13 (64-bit)' '3.9.13'), (New-App 'Python 3.15.2 (64-bit)' '3.15.2-x64'), (New-App 'Python Launcher' '9.0'))
        $hit = Find-MecmApplicationByName -CMName 'Python' -ArpName ''
        $hit.Tier | Should -Be 'name'
        @($hit.Apps).Count | Should -Be 3
        (Select-MecmApplicationMatch -Apps $hit.Apps -CMName 'Python').SoftwareVersion | Should -Be '3.15.2-x64'
    }
    It 'reads <Newest> as the newest of <A>, <B> and <Newest>' -ForEach @(
        @{ A = '3.7.4'; B = '3.9.13'; Newest = '3.15.2' }
        @{ A = '3.7.4'; B = '3.9.13'; Newest = '3.15.2-x64' }
        @{ A = '3.7.4'; B = '3.9.13'; Newest = '3.15.2.0.1' }
        @{ A = '3.15'; B = '3.7.4.9'; Newest = '3.15.0.1' }
        @{ A = '3.7.4'; B = '3.9.13esr'; Newest = '3.15.2+7' }
        @{ A = 'v3.7.4'; B = 'v3.9.13'; Newest = 'v3.15.2' }
        @{ A = '20240101000000'; B = '9'; Newest = '20250101000000' }
        @{ A = '3.15.2-beta'; B = '3.9.13'; Newest = '3.15.2' }
        @{ A = 'unknown'; B = ''; Newest = '0.1' }
        @{ A = '2024.10-2'; B = '2024.10-9'; Newest = '2024.10-10' }
    ) {
        foreach ($order in @(@($A, $B, $Newest), @($Newest, $A, $B), @($B, $Newest, $A))) {
            $apps = @(0..2 | ForEach-Object { New-App ('Python (x64) ' + $_) $order[$_] })
            (Select-MecmApplicationMatch -Apps $apps -CMName 'Python').SoftwareVersion | Should -Be $Newest
        }
    }
    It 'does not let the exact title hide a newer release of the same numbers' {
        $apps = @((New-App 'Python' '2024.10-9'), (New-App 'Python - 2024.10-10' '2024.10-10'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Python').SoftwareVersion | Should -Be '2024.10-10'
    }
    It 'keeps the exact title when the versions differ only by the architecture label' {
        $apps = @((New-App 'Python' '3.15.2'), (New-App 'Python - 3.15.2' '3.15.2-x64'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Python').LocalizedDisplayName | Should -Be 'Python'
    }
    It 'picks <Chosen> from the exact title <Named> and the versioned title <Titled>' -ForEach @(
        @{ Named = '24.09'; Titled = '24.09.0.0'; Chosen = '24.09' }
        @{ Named = '24.09.0.0'; Titled = '24.09'; Chosen = '24.09.0.0' }
        @{ Named = 'v3.7'; Titled = 'v3.7.0'; Chosen = 'v3.7' }
        @{ Named = 'v3.7'; Titled = 'v03.07.00'; Chosen = 'v3.7' }
        @{ Named = '2024.10.0-9'; Titled = '2024.10-10'; Chosen = '2024.10-10' }
        @{ Named = '24.09'; Titled = '24.09.0.0-2'; Chosen = '24.09.0.0-2' }
        @{ Named = '1.0.10'; Titled = '1.0.1'; Chosen = '1.0.10' }
        @{ Named = '1.0.0'; Titled = '1.0.0 beta'; Chosen = '1.0.0' }
        @{ Named = '1.0.0 beta'; Titled = '1.0.0'; Chosen = '1.0.0' }
        @{ Named = '2.5'; Titled = '2.5 Preview'; Chosen = '2.5' }
        @{ Named = '2.5'; Titled = '2.5 alpha'; Chosen = '2.5' }
        @{ Named = '2.5'; Titled = '2.5 rc'; Chosen = '2.5' }
    ) {
        $apps = @((New-App 'Audacity' $Named), (New-App ('Audacity - ' + $Titled.Split(' ')[0]) $Titled))
        foreach ($order in @($apps, @($apps[1], $apps[0]))) {
            (Select-MecmApplicationMatch -Apps $order -CMName 'Audacity').SoftwareVersion | Should -BeExactly $Chosen
        }
    }
    It 'picks <Chosen> from <Named> and <Titled> when a version has more than four numbers' -ForEach @(
        @{ Named = '1.0.0.0.3'; Titled = '1.0.0.0-2'; Chosen = '1.0.0.0.3' }
        @{ Named = '1.0.0.0-2'; Titled = '1.0.0.0.3'; Chosen = '1.0.0.0.3' }
        @{ Named = '1.0.0.0.9'; Titled = '1.0.0.0.10'; Chosen = '1.0.0.0.10' }
        @{ Named = '1.2.3.4'; Titled = '1.2.3.4.0.1'; Chosen = '1.2.3.4.0.1' }
        @{ Named = '1.2.3.4.5'; Titled = '1.2.3.4.5.0'; Chosen = '1.2.3.4.5' }
        @{ Named = '1.2.3.4.5.0'; Titled = '1.2.3.4.5'; Chosen = '1.2.3.4.5.0' }
        @{ Named = '1.0.0.0.3-2'; Titled = '1.0.0.0.3-10'; Chosen = '1.0.0.0.3-10' }
    ) {
        $apps = @((New-App 'Audacity' $Named), (New-App ('Audacity - ' + $Titled) $Titled))
        foreach ($order in @($apps, @($apps[1], $apps[0]))) {
            (Select-MecmApplicationMatch -Apps $order -CMName 'Audacity').SoftwareVersion | Should -BeExactly $Chosen
        }
    }
    It 'orders titles of one version by their numbers' {
        $apps = @((New-App 'Python - 9' '1.0'), (New-App 'Python - 10' '1.0'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Python').LocalizedDisplayName | Should -Be 'Python - 10'
    }
    It 'prefers PowerShell 7-x64 to PowerShell 7 (Devolutions) although the other is newer' {
        $apps = @((New-App 'PowerShell 7 (Devolutions)' '7.6.2'), (New-App 'PowerShell 7-x64' '7.6.1'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'PowerShell 7').LocalizedDisplayName | Should -Be 'PowerShell 7-x64'
    }
    It 'takes the newest version when the titles fit alike' {
        $apps = @((New-App 'NetBeans - 30' '30'), (New-App 'NetBeans - 31' '31'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'NetBeans').LocalizedDisplayName | Should -Be 'NetBeans - 31'
    }
    It 'prefers the title with the fewest extra words' {
        $apps = @((New-App 'Chrome Remote Desktop Host' '9.0'), (New-App 'Chrome Beta Channel' '2.0'))
        (Select-MecmApplicationMatch -Apps $apps -CMName 'Chrome').LocalizedDisplayName | Should -Be 'Chrome Beta Channel'
    }
}

Describe 'Get-MecmTitleExtraWordCount and Test-MecmTitleStartsWith' {
    It 'counts <Extra> extra word(s) after <CMName> in <Title>' -ForEach @(
        @{ CMName = 'PowerShell 7'; Title = 'PowerShell 7-x64'; Extra = 0 }
        @{ CMName = 'PowerShell 7'; Title = 'PowerShell 7 (Devolutions)'; Extra = 1 }
        @{ CMName = 'Git'; Title = 'Git 2.47.1 (x64)'; Extra = 0 }
        @{ CMName = 'Mozilla Firefox'; Title = 'Mozilla Firefox ESR (x64 en-US)'; Extra = 1 }
        @{ CMName = 'PuTTY'; Title = 'PuTTY release 0.85 (64-bit)'; Extra = 1 }
    ) {
        Get-MecmTitleExtraWordCount -CMName $CMName -Title $Title | Should -Be $Extra
    }
    It 'ends the word: <Title> for <CMName> is <Starts>' -ForEach @(
        @{ CMName = 'Git'; Title = 'GitHub Desktop'; Starts = $false }
        @{ CMName = 'Git'; Title = 'Git Extensions 4.3'; Starts = $true }
        @{ CMName = 'Git'; Title = 'Digit Tool'; Starts = $false }
        @{ CMName = 'Git'; Title = 'git'; Starts = $true }
    ) {
        Test-MecmTitleStartsWith -CMName $CMName -Title $Title | Should -Be $Starts
    }
}
