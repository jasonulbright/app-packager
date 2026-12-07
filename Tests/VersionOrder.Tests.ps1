#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Versions order by number: the version columns of the grids and the picks of the newest version.
#>

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerDiscovery.psd1') -Force -Global
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerWsus.psd1') -Force
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'start-apppackager.ps1'), [ref]$null, [ref]$null)
    $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Add-VersionSortProperty' }, $false)
    . ([scriptblock]::Create($node.Extent.Text))
}

Describe 'The version columns' {
    It 'sort every column that shows a version by its order key' {
        $text = foreach ($file in 'MainWindow.xaml', 'WorkbenchWindow.xaml', 'start-apppackager.ps1') { Get-Content -LiteralPath (Join-Path $script:Root $file) -Raw }
        $columns = @([regex]::Matches(($text -join "`n"), '<DataGridTextColumn[^>]*Binding="\{Binding (\w*Version|FixedIn)\}"[^>]*>'))
        $columns.Count | Should -Be 5
        foreach ($column in $columns) { $column.Value | Should -Match ('SortMemberPath="{0}Order"' -f $column.Groups[1].Value) }
    }

    It 'orders the rows of a grid view by number, also after a row changed' {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $rows = New-Object System.Collections.ObjectModel.ObservableCollection[object]
        foreach ($version in '3.15.2-x64', '3.7.4', '', '3.9.13') {
            $row = [pscustomobject]@{ CurrentVersion = $version }
            Add-VersionSortProperty -Row $row -Name 'CurrentVersion'
            $rows.Add($row)
        }
        $view = New-Object System.Windows.Data.ListCollectionView(, $rows)
        $view.SortDescriptions.Add((New-Object System.ComponentModel.SortDescription('CurrentVersionOrder', [System.ComponentModel.ListSortDirection]::Ascending)))
        (@($view | ForEach-Object { $_.CurrentVersion }) -join ',') | Should -Be ',3.7.4,3.9.13,3.15.2-x64'
        $rows[1].CurrentVersion = '4.0'
        $view.Refresh()
        (@($view | ForEach-Object { $_.CurrentVersion }) -join ',') | Should -Be ',3.9.13,3.15.2-x64,4.0'
    }
}

Describe 'The other picks of a version' {
    It 'takes an architecture suffix for no pre-release in supersedence' {
        InModuleScope AppPackagerCommon {
            Compare-SupersedenceVersion -A '3.15.2-x64' -B '3.15.2' | Should -Be 0
            Compare-SupersedenceVersion -A '3.15.2-beta' -B '3.15.2' | Should -Be -1
            Compare-SupersedenceVersion -A '2.5-64-bit' -B '2.5' | Should -Be 0
            Compare-SupersedenceVersion -A '20250101000000.1' -B '9.1' | Should -Be 1
        }
    }

    It 'reads a bit width as no pre-release in the order key and in supersedence: <Text>' -ForEach @(@{ Text = '2.5-64-bit' }) {
        [string]::CompareOrdinal((Get-VersionOrderKey -Version '2.5 beta'), (Get-VersionOrderKey -Version $Text)) | Should -BeLessThan 0
        [string]::CompareOrdinal((Get-VersionOrderKey -Version '2.4'), (Get-VersionOrderKey -Version $Text)) | Should -BeLessThan 0
        InModuleScope AppPackagerCommon -Parameters @{ Text = $Text } {
            param($Text)
            Compare-SupersedenceVersion -A $Text -B '2.5' | Should -Be 0
        }
    }

    It 'ranks a pre-release below its release for every white space before the word: <Name>' -ForEach @(
        @{ Name = 'space'; Gap = ' ' }
        @{ Name = 'tab'; Gap = "`t" }
        @{ Name = 'two spaces'; Gap = '  ' }
        @{ Name = 'no-break space'; Gap = [string][char]0x00A0 }
    ) {
        $beta = "2.5${Gap}beta"
        [string]::CompareOrdinal((Get-VersionOrderKey -Version $beta), (Get-VersionOrderKey -Version '2.5')) | Should -BeLessThan 0
        InModuleScope AppPackagerCommon -Parameters @{ Beta = $beta } {
            param($Beta)
            Compare-SupersedenceVersion -A $Beta -B '2.5' | Should -Be -1
            $apps = @('2.5', $Beta | ForEach-Object { [pscustomobject]@{ Title = "App $($_.Length) $_"; SoftwareVersion = $_; IsExpired = $false } })
            (Select-SupersedenceOldApplication -Applications $apps -NewTitle 'App 2.6' -NewVersion '2.6').Old.SoftwareVersion | Should -Be '2.5'
        }
    }

    It 'supersedes the highest older version by number' {
        InModuleScope AppPackagerCommon {
            $apps = @('3.7.4', '3.15.2-x64', '3.9.13' | ForEach-Object { [pscustomobject]@{ Title = "Python $_"; SoftwareVersion = $_; IsExpired = $false } })
            (Select-SupersedenceOldApplication -Applications $apps -NewTitle 'Python 3.16.0' -NewVersion '3.16.0').Old.SoftwareVersion | Should -Be '3.15.2-x64'
        }
    }

    It 'compares WSUS versions without the digits of an architecture name' {
        InModuleScope AppPackagerWsus {
            Compare-WsusVersion -Left '3.15.2-x64' -Right '3.15.2' | Should -Be 0
            Compare-WsusVersion -Left '3.15.2-x86' -Right '3.15.3' | Should -Be -1
        }
    }

    It 'counts no digit of the architecture name <Name> in a WSUS version' -ForEach @(
        @{ Name = 'x86_64' }
        @{ Name = 'x86-64' }
        @{ Name = 'X86_64' }
        @{ Name = '64-bit' }
        @{ Name = '32bit' }
    ) {
        InModuleScope AppPackagerWsus -Parameters @{ Name = $Name } {
            param($Name)
            Compare-WsusVersion -Left "3.15.2-$Name" -Right '3.15.2' | Should -Be 0
            Compare-WsusVersion -Left '3.15.2' -Right "3.15.2 ($Name)" | Should -Be 0
            Compare-WsusVersion -Left "3.15.2-$Name" -Right '3.15.2.1' | Should -Be -1
        }
    }

    It 'orders the Anaconda releases by their three numbers' {
        $source = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-anaconda.ps1') -Raw
        $source.Contains("Sort-Object -Unique { [version](`$_ -replace '-', '.') }") | Should -BeTrue
    }

    It 'takes the Brave setup of the highest version folder' {
        $line = (Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-brave.ps1')) | Where-Object { $_ -match 'Installer\\setup\.exe' -and $_ -match 'Sort-Object' }
        $install = Join-Path $TestDrive 'brave'
        foreach ($v in '99.1.0.1', '130.1.71.99', '130.1.71.118') {
            New-Item -ItemType Directory -Force -Path (Join-Path $install "$v\Installer") | Out-Null
            Set-Content -LiteralPath (Join-Path $install "$v\Installer\setup.exe") -Value 'x'
        }
        $InstallRoot = $install
        $statement = & ([scriptblock]::Create($line.Trim().TrimEnd(',')))
        . ([scriptblock]::Create($statement))
        $setup.Directory.Parent.Name | Should -Be '130.1.71.118'
    }
}

Describe 'The one rule for a pre-release in a version text' {
    It 'is written once, in the discovery module, and the other modules use it' {
        $modules = Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter '*.psm1'
        $hits = @($modules | Select-String -Pattern 'alpha\|beta\|preview\|rc' -SimpleMatch:$false)
        @($hits | Group-Object { Split-Path -Leaf $_.Path }).Name | Should -Be @('AppPackagerDiscovery.psm1')
        $hits.Count | Should -Be 2
    }

    It 'reads <Text> as a pre-release: <Expected>' -ForEach @(
        @{ Text = '2.5-beta'; Expected = $true }, @{ Text = "2.5`tbeta"; Expected = $true }, @{ Text = '2.5 RC1'; Expected = $true }
        @{ Text = '2.5 preview 3'; Expected = $true }, @{ Text = '2.5-64-bit'; Expected = $false }, @{ Text = '2.5-x64'; Expected = $false }
        @{ Text = '2.5 esr'; Expected = $false }, @{ Text = '2.5'; Expected = $false }, @{ Text = ''; Expected = $false }
    ) {
        Test-VersionIsPreRelease -Version $Text | Should -Be $Expected
    }

    It 'takes the pre-release word and what follows it from a version text' {
        Remove-VersionPreReleaseWord -Version '2.5 beta 2' | Should -Be '2.5'
        Remove-VersionPreReleaseWord -Version "2.5`tRC1" | Should -Be '2.5'
        Remove-VersionPreReleaseWord -Version '2.5 stable' | Should -Be '2.5 stable'
    }
}

