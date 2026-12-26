#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Q-293: a packager starts 7z.exe only after the check that Installer Analysis uses (Find-7ZipPath): file version 19.0 or newer,
# and a valid signature or no signature and a place in Program Files. Nothing here needs a real 7-Zip: text files and mocks
# stand in for 7z.exe.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    Import-Module (Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Force
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('pk7z-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:PackagerFolder = Join-Path $script:Root 'Packagers'
    $script:OldSevenZipEnv = $env:APP_PACKAGER_SEVENZIP
}

AfterAll {
    if ($null -ne $script:OldSevenZipEnv) { $env:APP_PACKAGER_SEVENZIP = $script:OldSevenZipEnv }
    else { Remove-Item Env:\APP_PACKAGER_SEVENZIP -ErrorAction SilentlyContinue }
    Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue
}

Describe 'Get-TrustedSevenZipPath gives a packager only a 7z.exe that passes the check' {
    BeforeEach {
        InModuleScope InstallerAnalysisCommon { $script:SevenZipTrustCache.Clear() }
        $global:Pk7zPf = Join-Path $script:Work ('pf-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path (Join-Path $global:Pk7zPf '7-Zip') -Force | Out-Null
        Mock -ModuleName InstallerAnalysisCommon Get-SevenZipProgramFilesRoot { $global:Pk7zPf }
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '24.08' } }
        Mock -ModuleName InstallerAnalysisCommon Write-Log {}
        $script:Elsewhere = Join-Path $script:Work ('elsewhere-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:Elsewhere -Force | Out-Null
        $script:Detected = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $script:Detected -Value 'fake'
        $script:InProgramFiles = Join-Path $global:Pk7zPf '7-Zip\7z.exe'
        $env:APP_PACKAGER_SEVENZIP = $script:Detected
    }
    AfterEach {
        Remove-Variable -Name Pk7zPf -Scope Global -ErrorAction SilentlyContinue
        Remove-Item Env:\APP_PACKAGER_SEVENZIP -ErrorAction SilentlyContinue
    }

    It 'refuses an unsigned 7z.exe that the app detected outside Program Files' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        Get-TrustedSevenZipPath | Should -BeNullOrEmpty
    }

    It 'refuses a 7z.exe whose signature is not valid' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'HashMismatch' } }
        Get-TrustedSevenZipPath | Should -BeNullOrEmpty
    }

    It 'refuses a 7z.exe that is older than 19.0, also in Program Files' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '9.20' } }
        Set-Content -LiteralPath $script:InProgramFiles -Value 'fake'
        $env:APP_PACKAGER_SEVENZIP = $script:InProgramFiles
        Get-TrustedSevenZipPath | Should -BeNullOrEmpty
    }

    It 'returns the detected 7z.exe when its signature is valid' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        Get-TrustedSevenZipPath | Should -Be $script:Detected
    }

    It 'uses the unsigned 7z.exe in Program Files when the detected file does not pass' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        Set-Content -LiteralPath $script:InProgramFiles -Value 'fake'
        Get-TrustedSevenZipPath | Should -Be $script:InProgramFiles
    }

    It 'uses the 7z.exe in Program Files when the app detected none' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        Set-Content -LiteralPath $script:InProgramFiles -Value 'fake'
        Remove-Item Env:\APP_PACKAGER_SEVENZIP -ErrorAction SilentlyContinue
        Get-TrustedSevenZipPath | Should -Be $script:InProgramFiles
    }

    It 'does not use a 7z.exe that is only on the PATH' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        Remove-Item Env:\APP_PACKAGER_SEVENZIP -ErrorAction SilentlyContinue
        $oldPath = $env:PATH
        try {
            $env:PATH = $script:Elsewhere + ';' + $env:PATH
            Get-TrustedSevenZipPath | Should -BeNullOrEmpty
        }
        finally { $env:PATH = $oldPath }
    }
}

Describe 'Every program that a packager starts at Stage is a Windows program or the checked 7z.exe' {
    BeforeAll {
        # The value of -FilePath of each Invoke-BoundedProcess call in a packager: the text of the argument, or the text of
        # each value that the packager gives to the variable.
        function Get-BoundedProcessSource {
            param([string]$Path)
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
            $assigned = @{}
            foreach ($assignment in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                $name = $assignment.Left.VariablePath.UserPath
                if (-not $assigned.ContainsKey($name)) { $assigned[$name] = New-Object System.Collections.Generic.List[string] }
                $assigned[$name].Add($assignment.Right.Extent.Text.Trim())
            }
            foreach ($call in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-BoundedProcess' }, $true)) {
                $elements = @($call.CommandElements)
                $value = $null
                for ($i = 0; $i -lt $elements.Count - 1; $i++) {
                    if ($elements[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $elements[$i].ParameterName -eq 'FilePath') { $value = $elements[$i + 1]; break }
                }
                $sources = @()
                if ($value -is [System.Management.Automation.Language.VariableExpressionAst]) {
                    $name = $value.VariablePath.UserPath
                    if ($assigned.ContainsKey($name)) { $sources = @($assigned[$name]) }
                }
                elseif ($value) { $sources = @($value.Extent.Text.Trim()) }
                [pscustomobject]@{ File = [System.IO.Path]::GetFileName($Path); Line = $call.Extent.StartLineNumber; Sources = $sources }
            }
        }
        # The starts with the call operator, Start-Process or [Diagnostics.Process]::Start that name 7-Zip, by their text or by a
        # value that the packager gives to the variable. A variable that holds only Get-TrustedSevenZipPath passes.
        function Get-UncheckedSevenZipStart {
            param([string]$Path)
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
            $assigned = @{}
            foreach ($assignment in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)) {
                $name = $assignment.Left.VariablePath.UserPath
                if (-not $assigned.ContainsKey($name)) { $assigned[$name] = New-Object System.Collections.Generic.List[string] }
                $assigned[$name].Add($assignment.Right.Extent.Text.Trim())
            }
            $targets = @(
                foreach ($command in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                    if ($command.InvocationOperator -eq 'Ampersand') { $command.CommandElements[0] }
                    elseif ($command.GetCommandName() -in 'Start-Process', 'saps', 'start') { $command.CommandElements | Select-Object -Skip 1 }
                }
                foreach ($member in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)) {
                    if ($member.Expression.Extent.Text -match 'Diagnostics\.Process\]$' -and $member.Member.Extent.Text -eq 'Start') { $member.Arguments }
                }
            )
            foreach ($target in $targets) {
                $sources = @($target.Extent.Text)
                if ($target -is [System.Management.Automation.Language.VariableExpressionAst] -and $assigned.ContainsKey($target.VariablePath.UserPath)) {
                    $sources = @($assigned[$target.VariablePath.UserPath])
                }
                if (@($sources | Where-Object { $_ -ne 'Get-TrustedSevenZipPath' -and $_ -match '7z[a-z]?\.(exe|dll)|7-?zip\\|SevenZip' }).Count -gt 0) {
                    '{0}:{1} [{2}]' -f [System.IO.Path]::GetFileName($Path), $target.Extent.StartLineNumber, ($sources -join ' | ')
                }
            }
        }
        $script:Packagers = @(Get-ChildItem -LiteralPath $script:PackagerFolder -Filter 'package-*.ps1' -File)
        $script:Calls = @($script:Packagers | ForEach-Object { Get-BoundedProcessSource -Path $_.FullName })
        $script:SystemProgram = '^\(?Join-Path \$env:SystemRoot [''"]System32\\[A-Za-z0-9]+\.exe[''"]\)?$'
    }

    It 'finds the packagers and their program starts' {
        $script:Packagers.Count | Should -BeGreaterThan 300
        @($script:Calls | Where-Object { $_.File -eq 'package-adobereader.ps1' }).Count | Should -Be 1
        @($script:Calls | Where-Object { $_.File -eq 'package-dellcommandupdate.ps1' }).Count | Should -Be 2
    }

    It 'starts only a program in System32 or the 7z.exe of Get-TrustedSevenZipPath' {
        $bad = @(foreach ($call in $script:Calls) {
            $ok = ($call.Sources.Count -gt 0)
            foreach ($source in $call.Sources) {
                if ($source -notmatch $script:SystemProgram -and $source -ne 'Get-TrustedSevenZipPath') { $ok = $false }
            }
            if (-not $ok) { '{0}:{1} [{2}]' -f $call.File, $call.Line, ($call.Sources -join ' | ') }
        })
        $bad | Should -BeNullOrEmpty
    }

    It 'no packager starts an unchecked 7-Zip in another way' {
        $bad = @(foreach ($file in $script:Packagers) { Get-UncheckedSevenZipStart -Path $file.FullName })
        $bad | Should -BeNullOrEmpty
    }

    It 'finds an unchecked 7-Zip start by the call operator, Start-Process and Process.Start' {
        $fixture = Join-Path $TestDrive 'package-fixture.ps1'
        Set-Content -LiteralPath $fixture -Value @(
            '& ''C:\temp\7z.exe'' x a.7z'
            'Start-Process -FilePath ''C:\temp\7z.exe'''
            '[System.Diagnostics.Process]::Start(''C:\temp\7za.exe'')'
            '$tool = Join-Path $env:ProgramFiles ''7-Zip\7z.exe'''
            '& $tool x a.7z'
            '$sevenZip = Get-TrustedSevenZipPath'
            '& $sevenZip x a.7z'
            'Start-Process -FilePath ''C:\temp\setup.exe'''
        )
        $found = @(Get-UncheckedSevenZipStart -Path $fixture)
        $found.Count | Should -Be 4
    }

    It 'no packager reads the detected 7-Zip path itself' {
        $bad = @(foreach ($file in $script:Packagers) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $found = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -ieq 'env:APP_PACKAGER_SEVENZIP' }, $true))
            if ($found.Count -gt 0) { $file.Name }
        })
        $bad | Should -BeNullOrEmpty
    }

    It 'the Adobe Reader Stage stops when no 7z.exe passes the check' {
        $text = Get-Content -LiteralPath (Join-Path $script:PackagerFolder 'package-adobereader.ps1') -Raw
        $text | Should -Match '\$sevenZip = Get-TrustedSevenZipPath\r?\n\s*if \(-not \$sevenZip\) \{\r?\n\s*throw '
    }
}
