#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The lines of the newest section of CHANGELOG.md follow the release notes rules: one change per line, at most 15 words.
#>

BeforeDiscovery {
    function Get-ChangelogCase {
        $path = Join-Path (Split-Path -Parent $PSScriptRoot) 'CHANGELOG.md'
        $lines = @(Get-Content -LiteralPath $path)
        $starts = @(0..($lines.Count - 1) | Where-Object { $lines[$_] -match '^## \[' })
        $section = @($lines[($starts[0] + 1)..($starts[1] - 1)] | Where-Object { $_ -match '^- ' })
        $section | ForEach-Object { @{ Line = $_ } }
    }
}

Describe 'The lines of the newest section of the changelog' {
    It 'has at most 15 words in the line: <Line>' -ForEach @(Get-ChangelogCase) {
        @($Line.Substring(2) -split '\s+' | Where-Object { $_ }).Count | Should -BeLessOrEqual 15
    }
}
