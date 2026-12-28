#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Remove-Item with a scope name in a function path (function:global:Name) removes nothing and gives no error (Q-306).
# A test that removes its stub in that way leaves it for the next file.

BeforeAll {
    $root = Split-Path -Parent $PSScriptRoot
    $script:Files = @(foreach ($folder in 'Tests', 'Packagers') {
            Get-ChildItem -LiteralPath (Join-Path $root $folder) -Filter '*.ps1' -File -Recurse
        })
}

Describe 'Stub removal' {
    It 'finds the test files' {
        $script:Files.Count | Should -BeGreaterThan 20
    }

    It 'names no scope in a function path of Remove-Item' {
        $found = @(foreach ($file in $script:Files) {
                $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
                $calls = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Remove-Item' }, $true)
                foreach ($call in $calls) {
                    if ($call.Extent.Text -match 'function:\\?(global|script|local|private):') { '{0}:{1}' -f $file.Name, $call.Extent.StartLineNumber }
                }
            })
        ($found -join ', ') | Should -BeNullOrEmpty
    }
}
