#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The lint group of Invoke-Checks.ps1 reads a file again when the analyzer itself stops.

.DESCRIPTION
    A stand-in Invoke-ScriptAnalyzer stops a set number of times and then answers with findings.
#>

BeforeAll {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\Invoke-Checks.ps1'), [ref]$null, [ref]$null)
    $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-AnalyzerWithRetry' }, $false)
    if (-not $node) { throw 'Invoke-Checks.ps1 no longer defines Invoke-AnalyzerWithRetry.' }
    . ([scriptblock]::Create($node.Extent.Text))
    function Invoke-ScriptAnalyzer {
        param($Path, $Settings, $ExcludeRule)
        $script:Calls++
        if ($script:Calls -le $script:Stops) {
            [pscustomobject]@{ Severity = 'Warning'; RuleName = 'partial' }
            throw 'Object reference not set to an instance of an object.'
        }
        foreach ($severity in $script:Answer) { [pscustomobject]@{ Severity = $severity; RuleName = "$Path|$Settings" } }
    }
}

Describe 'Invoke-AnalyzerWithRetry' {
    BeforeEach {
        $script:Calls = 0
        $script:Stops = 0
        $script:Answer = @()
        Mock Write-Host { }
    }

    It 'returns a finding of severity Error at once' {
        $script:Answer = @('Error')
        $found = @(Invoke-AnalyzerWithRetry -Path 'a.psm1' -Arguments @{ Settings = 's' })
        $found.Count | Should -Be 1
        $found[0].Severity | Should -Be 'Error'
        $found[0].RuleName | Should -Be 'a.psm1|s'
        $script:Calls | Should -Be 1
        Should -Invoke Write-Host -Times 0 -Exactly
    }

    It 'returns nothing for a clean file' {
        @(Invoke-AnalyzerWithRetry -Path 'a.psm1').Count | Should -Be 0
        $script:Calls | Should -Be 1
    }

    It 'reads the file again after <Stop> stops and reports each retry' -ForEach @(@{ Stop = 1 }, @{ Stop = 2 }) {
        $script:Stops = $Stop
        $script:Answer = @('Information')
        $found = @(Invoke-AnalyzerWithRetry -Path 'a.psm1')
        $found.Count | Should -Be 1
        $found[0].Severity | Should -Be 'Information'
        $script:Calls | Should -Be ($Stop + 1)
        Should -Invoke Write-Host -Times $Stop -Exactly -ParameterFilter { [string]$Object -match 'a\.psm1.*Retry \d of 2' }
    }

    It 'fails when every attempt stops' {
        $script:Stops = 99
        { Invoke-AnalyzerWithRetry -Path 'a.psm1' } | Should -Throw '*Object reference*'
        $script:Calls | Should -Be 3
        Should -Invoke Write-Host -Times 2 -Exactly
    }
}
