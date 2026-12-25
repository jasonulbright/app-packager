#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Q-277 part 3, the last leftovers of the audit: a time limit on the patterns that can run long on text from outside, the lock
# of the extraction folders through the whole use of the folder, the client secret as a SecureString, and the NVD API key of
# the Version Monitor config protected for the current Windows account.

BeforeDiscovery {
    $script:DiscoveryRoot = Split-Path -Parent $PSScriptRoot
    # Each row: a pattern that the check of the patterns found to run longer than linear, at the place where it reads text from
    # outside. Text is a part of the old source line that must be gone; the place must now use the helper with the time limit.
    $script:BoundedPlaces = @(
        @{ File = 'Packagers\package-amazonworkspaces.ps1'; Old = '[regex]::Match($headers, ''(?im)^\s*etag' }
        @{ File = 'Packagers\package-awsvpnclient.ps1'; Old = '[regex]::Match($headers, ''(?im)^\s*x-amz-meta-version' }
        @{ File = 'Packagers\package-cloudcompare.ps1'; Old = '$headers -notmatch ''(?im)^\s*content-type' }
        @{ File = 'Packagers\package-cloudflarewarp.ps1'; Old = '[regex]::Match($headers, ''(?im)^\s*location' }
        @{ File = 'Packagers\package-duodesktop.ps1'; Old = '[regex]::Match($headers, ''(?im)^\s*content-disposition' }
        @{ File = 'Packagers\package-asperaconnect.ps1'; Old = '[regex]''href\s*=\s*"(?<url>https?://' }
        @{ File = 'Packagers\package-codemeterruntime.ps1'; Old = '[regex]''<option\s+value=' }
        @{ File = 'Packagers\package-displaylink.ps1'; Old = '[regex]''(?i)(?<href>/sites/default/files/exe_files/' }
        @{ File = 'Packagers\package-softerraldapbrowser.ps1'; Old = '[regex]''(?<url>https?://' }
        @{ File = 'Packagers\package-typora.ps1'; Old = '[regex]''<h2[^>]*>' }
        @{ File = 'Packagers\package-kreya.ps1'; Old = '[regex](''(?i)(?<url>https://' }
        @{ File = 'Packagers\package-bitwarden.ps1'; Old = '$_.name -match ''Bitwarden-Installer' }
        @{ File = 'Packagers\package-dbeaver.ps1'; Old = '$_.name -match ''dbeaver-ce-' }
        @{ File = 'Packagers\package-freecad.ps1'; Old = '$_.name -match ''(?i)^FreeCAD_' }
        @{ File = 'Packagers\package-mremoteng.ps1'; Old = '$_.name -match ''mRemoteNG-Installer-' }
        @{ File = 'Packagers\package-calibrite.ps1'; Old = '[regex]::Match($asset.name, ''(?<ver>\d+' }
        @{ File = 'Packagers\package-cyberduck.ps1'; Old = '[regex]::Match($xml, ''<enclosure' }
        @{ File = 'Packagers\package-greenshot.ps1'; Old = '[regex]::Match($json, ''"name":' }
        @{ File = 'Packagers\package-jabradirect.ps1'; Old = '[regex]::Match($Html, ''data-testid="release-version"' }
        @{ File = 'Packagers\package-nvda.ps1'; Old = '$line -match ''^\s*(?<k>[A-Za-z]+)\s*:' }
        @{ File = 'Packagers\package-remotedesktopmanager.ps1'; Old = '$line -match ''^\s*(?<key>[A-Za-z0-9_.]+)\s*=' }
        @{ File = 'Packagers\package-postman.ps1'; Old = '[regex]::Match($clean, ''\d+(?:\.\d+){1,3}'')' }
        @{ File = 'Packagers\package-powerbi-desktop.ps1'; Old = '$jsonMatch = [regex]::Match(' }
        @{ File = 'Packagers\package-powerbi-desktop-report-server.ps1'; Old = '$jsonMatch = [regex]::Match(' }
        @{ File = 'Packagers\package-sharepointonlinemanagementshell.ps1'; Old = '$jsonMatch = [regex]::Match(' }
        @{ File = 'Packagers\package-teams-new.ps1'; Old = '[regex]::Replace($m.Groups[''date''].Value, ''<[^>]+>''' }
        @{ File = 'Packagers\package-teracopy.ps1'; Old = '[regex]::Match($feed, ''(?m)^\s*' }
        @{ File = 'Packagers\package-xencenter.ps1'; Old = '[regex]::Matches($html, $MsiUrlPattern)' }
        @{ File = 'Packagers\package-xenserver-vmtools.ps1'; Old = '[regex]::Matches($html, $MsiUrlPattern)' }
        @{ File = 'Packagers\package-bleachbit.ps1'; Old = '[regex]::Match($html, ''https?://[^"'''' ]*?''' }
        @{ File = 'Packagers\package-codemeterruntime.ps1'; Old = '[regex]''href="(?<href>' }
        @{ File = 'Packagers\AppPackagerCommon.psm1'; Old = '([string]$_.name) -match $AssetPattern' }
    )
}

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking -Global
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('leftov3-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:Launcher = Join-Path $script:Root 'start-apppackager.ps1'
    $script:Monitor = Join-Path $script:Root 'VersionMonitor\Start-VersionMonitor.ps1'

    function Get-FunctionAst {
        param([string]$Path, [string]$Name)
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true)
        if (-not $fn) { throw "$Path no longer defines $Name." }
        return $fn
    }
    function Get-FunctionText {
        param([string]$Path, [string]$Name)
        return (Get-FunctionAst -Path $Path -Name $Name).Extent.Text
    }

    # The text of every try block of a function whose finally block gives the folder lock back.
    function Get-LockedBlockText {
        param([string]$Path, [string]$Name)
        $fn = Get-FunctionAst -Path $Path -Name $Name
        $tries = @($fn.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] -and $n.Finally -and $n.Finally.Extent.Text -match 'Exit-FolderLock' }, $true))
        return @($tries | ForEach-Object { $_.Body.Extent.Text })
    }

    # A second process that holds the lock of a folder until the file 'release' appears.
    function Start-LockHolder {
        param([string]$Path)
        $ready = Join-Path $script:Work ('ready-' + [guid]::NewGuid().ToString('N'))
        $release = $ready + '.release'
        $script1 = Join-Path $script:Work ('holder-' + [guid]::NewGuid().ToString('N') + '.ps1')
        $modulePath = Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1'
        $lines = @(
            "param([string]`$Path, [string]`$Ready, [string]`$Release)",
            "Import-Module '$($script:Root)\Lib\SuiteCommon\SuiteCommon.psd1' -DisableNameChecking -Global",
            "Import-Module '$modulePath' -DisableNameChecking",
            '$lock = Enter-FolderLock -Path $Path -TimeoutSeconds 30',
            "Set-Content -LiteralPath `$Ready -Value 'x'",
            '$until = (Get-Date).AddSeconds(60)',
            'while (-not (Test-Path -LiteralPath $Release) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 100 }',
            'Exit-FolderLock -Lock $lock'
        )
        Set-Content -LiteralPath $script1 -Value $lines -Encoding ASCII
        $process = Start-Process -FilePath $script:PowerShellExe -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $script1), '-Path', ('"{0}"' -f $Path), '-Ready', ('"{0}"' -f $ready), '-Release', ('"{0}"' -f $release)) -PassThru -WindowStyle Hidden
        $until = (Get-Date).AddSeconds(60)
        while (-not (Test-Path -LiteralPath $ready) -and (Get-Date) -lt $until -and -not $process.HasExited) { Start-Sleep -Milliseconds 100 }
        if (-not (Test-Path -LiteralPath $ready)) { throw 'The process that holds the lock did not start.' }
        return [pscustomobject]@{ Process = $process; Release = $release }
    }
    function Stop-LockHolder {
        param($Holder)
        Set-Content -LiteralPath $Holder.Release -Value 'x'
        [void]$Holder.Process.WaitForExit(30000)
    }

    function ConvertFrom-TestSecureString {
        param([System.Security.SecureString]$Secure)
        return [System.Net.NetworkCredential]::new('', $Secure).Password
    }
}

AfterAll { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'Test-BoundedMatch' {
    It 'matches like the -match operator: case is ignored and the pattern can match a part of the text' {
        Test-BoundedMatch -Text 'Bitwarden-Installer-2026.1.0.EXE' -Pattern 'bitwarden-installer.*\.exe$' | Should -BeTrue
        Test-BoundedMatch -Text 'Bitwarden-Portable-2026.1.0.exe' -Pattern 'bitwarden-installer.*\.exe$' | Should -BeFalse
    }

    It 'keeps case with -CaseSensitive' {
        Test-BoundedMatch -Text 'ABC' -Pattern 'abc' -CaseSensitive | Should -BeFalse
        Test-BoundedMatch -Text 'abc' -Pattern 'abc' -CaseSensitive | Should -BeTrue
    }

    It 'takes $null and an empty text as an empty text' {
        Test-BoundedMatch -Text $null -Pattern 'a' | Should -BeFalse
        Test-BoundedMatch -Text '' -Pattern '^$' | Should -BeTrue
    }

    It 'returns one Boolean value' {
        $result = @(Test-BoundedMatch -Text 'a' -Pattern 'a')
        $result.Count | Should -Be 1
        $result[0] | Should -BeOfType ([bool])
    }

    It 'stops a pattern that runs away' {
        { Test-BoundedMatch -Text (('a' * 45) + 'b') -Pattern '^(a+)+$' -TimeoutSeconds 0.5 } | Should -Throw '*timed out*'
    }
}

Describe 'A pattern that can run long on text from outside has a time limit (B2-16)' {
    It '<File> no longer runs the pattern without a time limit' -ForEach $script:BoundedPlaces {
        $text = Get-Content -LiteralPath (Join-Path $script:Root $File) -Raw
        $text.Contains($Old) | Should -BeFalse -Because 'the pattern must run through New-BoundedRegex or Test-BoundedMatch'
        $text | Should -Match 'New-BoundedRegex|Test-BoundedMatch'
    }

    It 'the header pattern of a packager ends on a long run of line breaks' {
        # The same pattern, text and helper as package-amazonworkspaces.ps1: without the time limit this input runs for minutes.
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-amazonworkspaces.ps1') -Raw
        $text | Should -Match "New-BoundedRegex -Pattern '\(\?im\)\^\\s\*etag"
        $rx = New-BoundedRegex -Pattern '(?im)^\s*etag\s*:\s*(?<tag>\S+)\s*$' -TimeoutSeconds 1
        # The engine of Windows PowerShell 5.1 stops at the time limit; a later engine can also finish the scan at once.
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        try { $rx.Match(("`n" * 400000)).Success | Should -BeFalse } catch { $_.Exception.Message | Should -BeLike '*timed out*' }
        $watch.Stop()
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 30
        $rx.Match("HTTP/1.1 200 OK`r`nETag: `"abc`"`r`n").Groups['tag'].Value | Should -Be '"abc"'
    }

    It 'the argument quoting of a process start has a time limit and keeps its result' {
        InModuleScope AppPackagerCommon {
            ConvertTo-CommandLineArgument -Value 'a b' | Should -Be '"a b"'
            ConvertTo-CommandLineArgument -Value 'a\"b' | Should -Be '"a\\\"b"'
            ConvertTo-CommandLineArgument -Value 'C:\dir with space\' | Should -Be '"C:\dir with space\\"'
            ConvertTo-CommandLineArgument -Value 'plain' | Should -Be 'plain'
            ConvertTo-CommandLineArgument -Value '' | Should -Be '""'
        }
        (Get-FunctionText -Path (Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1') -Name 'ConvertTo-CommandLineArgument') | Should -Match 'RegexTimeout'
    }

    It 'the argument quoting ends on a long run of backslashes' {
        InModuleScope AppPackagerCommon {
            $saved = $script:RegexTimeout
            $script:RegexTimeout = [TimeSpan]::FromSeconds(1)
            # The engine of Windows PowerShell 5.1 stops at the time limit; a later engine can also finish the scan at once.
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            try { [void](ConvertTo-CommandLineArgument -Value (' ' + ('\' * 400000) + 'x')) }
            catch { $_.Exception.Message | Should -BeLike '*timed out*' }
            finally { $script:RegexTimeout = $saved }
            $watch.Stop()
            $watch.Elapsed.TotalSeconds | Should -BeLessThan 30
        }
    }

    It 'the title functions keep their result and have a time limit' {
        InModuleScope AppPackagerCommon {
            $script:RegexTimeout | Should -BeOfType ([TimeSpan])
            $script:RegexTimeout.TotalSeconds | Should -Be 5
        }
        Get-PackagedApplicationName -AppName 'Placeholder App 1.2.3 (x64)' -Version '1.2.3' -Mode NoVersion | Should -Be 'Placeholder App (x64)'
        Get-PackagedApplicationName -AppName 'Placeholder App - 1.2.3' -Version '1.2.3' -Mode NoVersion | Should -Be 'Placeholder App'
        $common = Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1'
        (Get-FunctionText -Path $common -Name 'Get-PackagedApplicationName') | Should -Match 'RegexTimeout'
        (Get-FunctionText -Path $common -Name 'ConvertTo-SupersedenceVersionText') | Should -Match 'RegexTimeout'
        InModuleScope AppPackagerCommon {
            ConvertTo-SupersedenceVersionText -Value '140.17.0esr' | Should -Be '140.17.0'
            ConvertTo-SupersedenceVersionText -Value '31' | Should -Be '31.0'
        }
    }

    It '<File> gives the time limit to <Call>' -ForEach @(
        @{ File = 'Packagers\AppPackagerCmImport.psm1'; Call = 'the search for a file in an install command'; Old = '(\S+\.(?:msi|msp|exe|bat|cmd|ps1|vbs))'')) {'; New = '(\S+\.(?:msi|msp|exe|bat|cmd|ps1|vbs))'', [System.Text.RegularExpressions.RegexOptions]::None, [TimeSpan]::FromSeconds(5))) {' }
        @{ File = 'Packagers\AppPackagerSigning.psm1'; Call = 'the search for a signature block'; Old = '# SIG # End signature block'')'; New = '# SIG # End signature block'', [System.Text.RegularExpressions.RegexOptions]::None, [TimeSpan]::FromSeconds(5))' }
        @{ File = 'Packagers\AppPackagerVulnerability.psm1'; Call = 'the argument quoting'; Old = '''(\\+)$'', ''$1$1'') + ''"'''; New = '''(\\+)$'', ''$1$1'', [System.Text.RegularExpressions.RegexOptions]::None, [TimeSpan]::FromSeconds(5)) + ''"''' }
        @{ File = 'Packagers\AppPackagerCommon.psm1'; Call = 'the read of a signed script body'; Old = 'ENCODEDSCRIPT\s*#'', ''Singleline, IgnoreCase'')'; New = 'ENCODEDSCRIPT\s*#'', ([System.Text.RegularExpressions.RegexOptions]''Singleline, IgnoreCase''), $script:RegexTimeout)' }
        @{ File = 'start-apppackager.ps1'; Call = 'the version compare'; Old = '-replace ''[A-Za-z]+$'', '''')'; New = '''[A-Za-z]+$'', '''', [System.Text.RegularExpressions.RegexOptions]::None, [TimeSpan]::FromSeconds(5))' }
    ) {
        $text = Get-Content -LiteralPath (Join-Path $script:Root $File) -Raw
        $text.Contains($Old) | Should -BeFalse
        $text.Contains($New) | Should -BeTrue
    }

    Context 'Installer Analysis' {
        BeforeAll {
            Import-Module (Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Force -DisableNameChecking
            $script:IaText = Get-Content -LiteralPath (Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psm1') -Raw
        }

        It 'has a time limit of 5 seconds for its patterns' {
            InModuleScope InstallerAnalysisCommon {
                $script:RegexTimeout | Should -BeOfType ([TimeSpan])
                $script:RegexTimeout.TotalSeconds | Should -Be 5
            }
        }

        It 'Get-IaBoundedMatch gives the match, and an empty match after the time limit' {
            InModuleScope InstallerAnalysisCommon {
                $pattern = '(?im)^\s*ModuleVersion\s*=\s*[''"]([^''"]+)[''"]'
                (Get-IaBoundedMatch -Text "@{`r`n  ModuleVersion = '4.0.6'`r`n}" -Pattern $pattern).Groups[1].Value | Should -Be '4.0.6'
                (Get-IaBoundedMatch -Text $null -Pattern $pattern).Success | Should -BeFalse
                (Get-IaBoundedMatch -Text 'LEVEL' -Pattern 'level' -Options IgnoreCase).Success | Should -BeTrue
                $saved = $script:RegexTimeout
                $script:RegexTimeout = [TimeSpan]::FromSeconds(1)
                try {
                    $watch = [System.Diagnostics.Stopwatch]::StartNew()
                    $match = Get-IaBoundedMatch -Text ("`n" * 400000) -Pattern $pattern
                    $watch.Stop()
                }
                finally { $script:RegexTimeout = $saved }
                $match.Success | Should -BeFalse
                $watch.Elapsed.TotalSeconds | Should -BeLessThan 30
            }
        }

        It 'no longer runs <Name> without the time limit' -ForEach @(
            @{ Name = 'the PSADT v3 variables'; Old = '[regex]::Match($ScriptText, $v3Patterns[$key])' }
            @{ Name = 'the PSADT v4 values'; Old = '[regex]::Match($ScriptText, $v4Patterns[$key])' }
            @{ Name = 'the module version'; Old = '[regex]::Match($psd1Text, ' }
            @{ Name = 'the execution level'; Old = '$text -match ''requestedExecutionLevel' }
            @{ Name = 'the Inno Setup constants'; Old = '(?:\|[^}]*)?\}'', { param($m)' }
            @{ Name = 'the 7-Zip list line'; Old = '$line -match ''^\s+(\.+|D\.+|[\.A-Z]+)' }
        ) {
            $script:IaText.Contains($Old) | Should -BeFalse
        }

        It 'the readers keep their results' {
            ConvertTo-InnoWindowsPath -Path '{%TEMP|x}\a' | Should -Be '%TEMP%\a'
            ConvertTo-InnoWindowsPath -Path '{%ProgramData}\b' | Should -Be '%ProgramData%\b'
            $meta = ConvertFrom-PsadtDeployApplication -ScriptText "  [String]`$appVendor = 'Placeholder Vendor'`r`n[String]`$appName = `"Placeholder App`"`r`n    AppVersion = '1.2.3'`r`n"
            $meta.AppVendor | Should -Be 'Placeholder Vendor'
            $meta.AppName | Should -Be 'Placeholder App'
            $meta.AppVersion | Should -Be '1.2.3'
        }
    }
}

Describe 'The title patterns of Check ConfigMgr do not double their time for each part of a title (B2-16)' {
    BeforeAll {
        Import-Module (Join-Path $script:Root 'Packagers\AppPackagerDiscovery.psd1') -Force -DisableNameChecking
        # 28 parts: the old patterns tried each division of this text, and each part doubled the count.
        $script:LongTail = ('_a' * 28) + '!'
    }

    It 'counts the words of <Name> in less than 5 seconds' -ForEach @(
        @{ Name = 'a title with a long word after the name'; Title = 'Placeholder App 1{0}' }
        @{ Name = 'a title with a long word in a parenthesis'; Title = 'Placeholder App (1{0})' }
    ) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $count = Get-MecmTitleExtraWordCount -CMName 'Placeholder App' -Title ($Title -f $script:LongTail)
        $watch.Stop()
        $count | Should -Be 1
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 5
    }

    It 'compares <Name> in less than 5 seconds' -ForEach @(
        @{ Name = 'a title with a long version word'; CMName = 'Placeholder App'; Title = 'Placeholder App 1{0}' }
        @{ Name = 'a title that continues a number of the name'; CMName = 'Placeholder App 7'; Title = 'Placeholder App 7.1{0}' }
        @{ Name = 'a title with a long word after a dash'; CMName = 'Placeholder App'; Title = 'Placeholder App - 1{0}' }
    ) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $same = Test-MecmApplicationTitle -CMName $CMName -Title ($Title -f $script:LongTail)
        $watch.Stop()
        $same | Should -BeFalse
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 5
    }

    It 'still reads <Title> as a release of <CMName>: <Expected>' -ForEach @(
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App 1.2.3'; Expected = $true }
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App 1.2.3-beta_2'; Expected = $true }
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App 1.2.rc1_x'; Expected = $true }
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App 1_2_3'; Expected = $true }
        @{ CMName = 'Placeholder App 7'; Title = 'Placeholder App 7.5.1_2-x64'; Expected = $true }
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App Extra'; Expected = $false }
        @{ CMName = 'Placeholder App'; Title = 'Placeholder App 1_'; Expected = $false }
    ) {
        Test-MecmApplicationTitle -CMName $CMName -Title $Title | Should -Be $Expected
    }

    It 'still counts the extra words of <Title>: <Extra>' -ForEach @(
        @{ Title = 'Placeholder App 1.2_3-x (x64, 1.2_b)'; Extra = 0 }
        @{ Title = 'Placeholder App 1_'; Extra = 1 }
        @{ Title = 'Placeholder App Tools 2.0'; Extra = 1 }
    ) {
        Get-MecmTitleExtraWordCount -CMName 'Placeholder App' -Title $Title | Should -Be $Extra
    }
}

Describe 'The extraction folder is locked through its whole use (B2-11)' {
    It '<File>: <Function> deletes, expands and reads the folder inside the lock' -ForEach @(
        @{ File = 'package-teamviewer.ps1'; Function = 'Get-LatestTeamViewerVersion'; Inside = @('Get-TeamViewerMsi', 'Get-MsiPropertyMap') }
        @{ File = 'package-teamviewer.ps1'; Function = 'Invoke-StageTeamViewer'; Inside = @('Get-TeamViewerMsi', 'Get-MsiPropertyMap', 'Copy-Item -LiteralPath $extractedMsiPath') }
        @{ File = 'package-teamviewer.ps1'; Function = 'Invoke-PackageTeamViewer'; Inside = @('Get-TeamViewerMsi', 'Get-MsiPropertyMap') }
        @{ File = 'package-paintdotnet.ps1'; Function = 'Invoke-StagePaintDotNet'; Inside = @('Remove-Item -LiteralPath $extractDir', 'Expand-ArchiveBounded', 'Get-MsiPropertyMap', 'Copy-Item -LiteralPath $msiFile.FullName') }
        @{ File = 'package-paintdotnet.ps1'; Function = 'Invoke-PackagePaintDotNet'; Inside = @('Get-ChildItem -Path $extractDir', 'Get-MsiPropertyMap') }
        @{ File = 'package-beyondcompare5.ps1'; Function = 'Invoke-StageBeyondCompare5'; Inside = @('Remove-Item -LiteralPath $extractDir', 'Expand-ArchiveBounded', 'Get-InstallerAnalysis', 'Copy-Item -LiteralPath $extractedExe.FullName') }
        @{ File = 'package-agentransack.ps1'; Function = 'Get-AgentRansackMsi'; Inside = @('Test-Path -LiteralPath $msiPath', 'Remove-Item -LiteralPath $expandPath', 'Expand-ArchiveBounded', 'Move-Item -LiteralPath $extracted.FullName') }
    ) {
        $path = Join-Path $script:Root ('Packagers\' + $File)
        $body = Get-FunctionText -Path $path -Name $Function
        $body | Should -Match 'Enter-FolderLock'
        $body.IndexOf('Enter-FolderLock') | Should -BeLessThan $body.IndexOf('Exit-FolderLock')
        $locked = @(Get-LockedBlockText -Path $path -Name $Function)
        $locked.Count | Should -BeGreaterThan 0 -Because 'a finally block must give the lock back'
        foreach ($statement in $Inside) {
            @($locked | Where-Object { $_.Contains($statement) }).Count | Should -BeGreaterThan 0 -Because ("'{0}' must run while the lock is held" -f $statement)
        }
    }

    Context 'the TeamViewer packager while another run holds the folder' {
        BeforeAll {
            $script:TvRoot = Join-Path $script:Work 'tv'
            $script:TvExtract = Join-Path $script:TvRoot '_extracted'
            New-Item -ItemType Directory -Path $script:TvExtract -Force | Out-Null
            $packager = Join-Path $script:Root 'Packagers\package-teamviewer.ps1'
            foreach ($name in 'Get-TeamViewerMsi', 'Get-LatestTeamViewerVersion', 'Invoke-StageTeamViewer', 'Invoke-PackageTeamViewer') {
                . ([scriptblock]::Create((Get-FunctionText -Path $packager -Name $name)))
            }
            $BaseDownloadRoot = $script:TvRoot
            $ZipDownloadUrl = 'https://example.test/TeamViewer_MSI64.zip'
            $ZipFileName = 'TeamViewer_MSI64.zip'
            Mock Write-Log { }
            Mock Initialize-Folder { }
            Mock Invoke-CachedDownload { }
            Mock Expand-ArchiveBounded { }
            Mock Get-MsiPropertyMap { @{ ProductVersion = '15.1.2'; ProductCode = '{00000000-0000-0000-0000-000000000001}'; ProductName = 'Placeholder'; Manufacturer = 'Placeholder' } }
        }

        BeforeEach {
            New-Item -ItemType Directory -Path $script:TvExtract -Force | Out-Null
            Set-Content -LiteralPath (Join-Path $script:TvExtract 'other-run.msi') -Value 'the file of the other run' -Encoding ASCII
            $script:TvHolder = Start-LockHolder -Path $script:TvExtract
            InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 1 }
        }

        AfterEach {
            InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 600 }
            Stop-LockHolder -Holder $script:TvHolder
        }

        It 'the version check gives no version and leaves the files of the other run' {
            Get-LatestTeamViewerVersion -Quiet | Should -BeNullOrEmpty
            Test-Path -LiteralPath (Join-Path $script:TvExtract 'other-run.msi') | Should -BeTrue
            Should -Invoke Expand-ArchiveBounded -Times 0 -Exactly
            Should -Invoke Write-Log -Times 1 -Exactly -ParameterFilter { $Level -eq 'ERROR' -and $Message -like '*Another run is writing*' }
        }

        It 'the <Phase> run stops and leaves the files of the other run' -ForEach @(@{ Phase = 'Stage' }, @{ Phase = 'Package' }) {
            { & ('Invoke-{0}TeamViewer' -f $Phase) } | Should -Throw '*Another run is writing*'
            Test-Path -LiteralPath (Join-Path $script:TvExtract 'other-run.msi') | Should -BeTrue
            Should -Invoke Expand-ArchiveBounded -Times 0 -Exactly
        }
    }

    Context 'the Agent Ransack packager while another run holds the folder' {
        BeforeAll {
            $script:ArRoot = Join-Path $script:Work 'ar'
            $script:ArExpand = Join-Path $script:ArRoot 'expand-4321'
            New-Item -ItemType Directory -Path $script:ArExpand -Force | Out-Null
            . ([scriptblock]::Create((Get-FunctionText -Path (Join-Path $script:Root 'Packagers\package-agentransack.ps1') -Name 'Get-AgentRansackMsi')))
            $BaseDownloadRoot = $script:ArRoot
            Mock Write-Log { }
            Mock Initialize-Folder { }
            Mock Invoke-DownloadWithRetry { }
            Mock Expand-ArchiveBounded { }
        }

        It 'waits, then stops, and deletes nothing' {
            Set-Content -LiteralPath (Join-Path $script:ArExpand 'other-run.msi') -Value 'the file of the other run' -Encoding ASCII
            $holder = Start-LockHolder -Path $script:ArExpand
            InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 1 }
            try {
                { Get-AgentRansackMsi -Archive ([pscustomobject]@{ Url = 'https://example.test/a.zip'; Build = 4321 }) -Quiet } | Should -Throw '*Another run is writing*'
            }
            finally {
                InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 600 }
                Stop-LockHolder -Holder $holder
            }
            Test-Path -LiteralPath (Join-Path $script:ArExpand 'other-run.msi') | Should -BeTrue
            Should -Invoke Invoke-DownloadWithRetry -Times 0 -Exactly
            Should -Invoke Expand-ArchiveBounded -Times 0 -Exactly
        }
    }
}

Describe 'The client secret is a SecureString on its way to the token request (B2-17)' {
    BeforeAll {
        $script:Secure = [System.Net.NetworkCredential]::new('', 'placeholder-secret-41').SecurePassword
    }

    It 'Get-MsGraphToken sends the text of a SecureString' {
        Mock -ModuleName AppPackagerCommon Invoke-RestMethod { [pscustomobject]@{ access_token = 'tok' } }
        Get-MsGraphToken -TenantId 't' -ClientId 'c' -ClientSecret $script:Secure | Should -Be 'tok'
        Should -Invoke -ModuleName AppPackagerCommon Invoke-RestMethod -Times 1 -Exactly -ParameterFilter { $Body.client_secret -ceq 'placeholder-secret-41' -and $Body.client_id -eq 'c' }
    }

    It 'Get-MsGraphToken still takes a plain text' {
        Mock -ModuleName AppPackagerCommon Invoke-RestMethod { [pscustomobject]@{ access_token = 'tok' } }
        Get-MsGraphToken -TenantId 't' -ClientId 'c' -ClientSecret 'placeholder-secret-42' | Should -Be 'tok'
        Should -Invoke -ModuleName AppPackagerCommon Invoke-RestMethod -Times 1 -Exactly -ParameterFilter { $Body.client_secret -ceq 'placeholder-secret-42' }
    }

    It 'Get-MsGraphToken refuses <Name>' -ForEach @(
        @{ Name = 'an empty SecureString'; Value = (New-Object System.Security.SecureString); Message = '*empty*' }
        @{ Name = 'an empty text'; Value = ''; Message = '*' }
        @{ Name = 'a number'; Value = 12; Message = '*SecureString or a text*' }
    ) {
        Mock -ModuleName AppPackagerCommon Invoke-RestMethod { [pscustomobject]@{ access_token = 'tok' } }
        { Get-MsGraphToken -TenantId 't' -ClientId 'c' -ClientSecret $Value } | Should -Throw $Message
        Should -Invoke -ModuleName AppPackagerCommon Invoke-RestMethod -Times 0 -Exactly
    }

    It 'Publish-IntuneWin32App and Convert-CMApplicationToIntune take a SecureString' {
        (Get-Command Publish-IntuneWin32App).Parameters['ClientSecret'].ParameterType | Should -Be ([object])
        (Get-Command Get-MsGraphToken).Parameters['ClientSecret'].ParameterType | Should -Be ([object])
        Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCmImport.psd1') -Force -DisableNameChecking
        (Get-Command Convert-CMApplicationToIntune -Module AppPackagerCmImport).Parameters['ClientSecret'].ParameterType | Should -Be ([object])
    }

    It 'Convert-CMApplicationToIntune stops a publish with <Name>' -ForEach @(
        @{ Name = 'no secret'; Value = $null }
        @{ Name = 'an empty text'; Value = '' }
        @{ Name = 'an empty SecureString'; Value = (New-Object System.Security.SecureString) }
    ) {
        Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCmImport.psd1') -Force -DisableNameChecking
        { Convert-CMApplicationToIntune -ApplicationName 'Placeholder' -OutputRoot $script:Work -Xml '<x/>' -Publish -TenantId 't' -ClientId 'c' -ClientSecret $Value } |
            Should -Throw '*-Publish needs TenantId, ClientId and ClientSecret*'
    }

    It 'the run context holds the secret as a SecureString and never as text' {
        try { $protected = ConvertTo-SecureString -String 'placeholder-secret-43' -AsPlainText -Force | ConvertFrom-SecureString }
        catch { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        foreach ($name in 'Test-DeploymentTargetPublishesToWsus', 'Test-DeploymentTargetPublishesToIntune', 'Get-IntunePublishConfigForContext') {
            . ([scriptblock]::Create((Get-FunctionText -Path $script:Launcher -Name $name)))
        }
        $prefs = [pscustomobject]@{ Intune = [pscustomobject]@{
                DeploymentTarget = 'IntuneOnly'; PublishToIntune = $true; TenantId = 't'; ClientId = 'c'; ClientSecretProtected = $protected
                Cloud = 'Commercial'; MinimumWindowsRelease = ''; AcceptedRequirementDrops = @() } }
        $config = Get-IntunePublishConfigForContext -Prefs $prefs -Target 'IntuneOnly'
        $config.ClientSecret | Should -BeOfType ([System.Security.SecureString])
        ConvertFrom-TestSecureString -Secure $config.ClientSecret | Should -BeExactly 'placeholder-secret-43'
        @($config.Values | Where-Object { $_ -is [string] -and $_ -eq 'placeholder-secret-43' }).Count | Should -Be 0
    }

    It 'the run context is empty when this user cannot read the saved secret' {
        foreach ($name in 'Test-DeploymentTargetPublishesToWsus', 'Test-DeploymentTargetPublishesToIntune', 'Get-IntunePublishConfigForContext') {
            . ([scriptblock]::Create((Get-FunctionText -Path $script:Launcher -Name $name)))
        }
        $prefs = [pscustomobject]@{ Intune = [pscustomobject]@{
                DeploymentTarget = 'IntuneOnly'; PublishToIntune = $true; TenantId = 't'; ClientId = 'c'; ClientSecretProtected = '0123abcd'
                Cloud = 'Commercial'; MinimumWindowsRelease = ''; AcceptedRequirementDrops = @() } }
        Get-IntunePublishConfigForContext -Prefs $prefs -Target 'IntuneOnly' | Should -BeNullOrEmpty
    }

    It 'the command line script hands its SecureString on and makes no plain copy' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Convert-CMApplicationToIntune.ps1') -Raw
        $text | Should -Not -Match 'PtrToStringBSTR|PtrToStringUni|\$plain\b'
        $text | Should -Match 'ClientSecret\s*=\s*\$ClientSecret'
    }
}

Describe 'The NVD API key of the Version Monitor config is protected (B2-17)' {
    BeforeAll {
        foreach ($name in 'ConvertTo-MonitorProtectedText', 'ConvertFrom-MonitorProtectedText', 'Set-MonitorNvdProtectedKey', 'Save-MonitorConfig', 'Get-MonitorNvdApiKey') {
            . ([scriptblock]::Create((Get-FunctionText -Path $script:Monitor -Name $name)))
        }
        $script:ConfigPath = Join-Path $script:Work 'monitor-config.json'
        function Read-TestConfig { Get-Content -LiteralPath $script:ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json }
        $script:DpapiOk = $true
        try { [void](ConvertTo-SecureString -String 'x' -AsPlainText -Force | ConvertFrom-SecureString) } catch { $script:DpapiOk = $false }
    }

    BeforeEach {
        Remove-Item -LiteralPath $script:ConfigPath -Force -ErrorAction SilentlyContinue
        Mock Write-Host { }
        Mock Write-Warning { }
    }

    It 'uses a plain key of an earlier version, protects it and takes it out of the file' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "SchemaVersion": 2, "MECM": { "SiteCode": "AB1", "ServerFQDN": "cm.example.test" }, "NVD": { "ApiKey": "placeholder-key-51", "CacheTtlMinutes": 120 }, "Notifications": { "Enabled": true, "WebhookUrl": "https://example.test/hook" } }'
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-51'
        $raw = Get-Content -LiteralPath $script:ConfigPath -Raw
        $raw | Should -Not -Match 'placeholder-key-51'
        $saved = Read-TestConfig
        $saved.NVD.ApiKey | Should -Be ''
        $saved.NVD.ApiKeyProtected | Should -Match '^[0-9a-f]{40,}$'
        # The other values of the file stay.
        $saved.SchemaVersion | Should -Be 2
        $saved.MECM.SiteCode | Should -Be 'AB1'
        $saved.MECM.ServerFQDN | Should -Be 'cm.example.test'
        $saved.NVD.CacheTtlMinutes | Should -Be 120
        $saved.Notifications.Enabled | Should -BeTrue
        $saved.Notifications.WebhookUrl | Should -Be 'https://example.test/hook'
    }

    It 'reads the protected key on the next run and writes nothing' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-52", "CacheTtlMinutes": 360 } }'
        [void](Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath)
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-52'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'a key typed again in NVD.ApiKey replaces the protected key' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        $old = ConvertTo-MonitorProtectedText -Text 'placeholder-key-old'
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value ('{ "NVD": { "ApiKey": "placeholder-key-new", "ApiKeyProtected": "' + $old + '" } }')
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-new'
        $saved = Read-TestConfig
        $saved.NVD.ApiKey | Should -Be ''
        ConvertFrom-MonitorProtectedText -Protected $saved.NVD.ApiKeyProtected | Should -BeExactly 'placeholder-key-new'
    }

    It 'gives no key and a warning for protected text that this account cannot read' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "", "ApiKeyProtected": "0123abcd" } }'
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -Be ''
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*another Windows account*' }
        (Read-TestConfig).NVD.ApiKeyProtected | Should -Be '0123abcd'
    }

    It 'gives no key for <Name>' -ForEach @(
        @{ Name = 'an empty key'; Json = '{ "NVD": { "ApiKey": "", "CacheTtlMinutes": 360 } }' }
        @{ Name = 'a config without the NVD part'; Json = '{ "SchemaVersion": 2 }' }
        @{ Name = 'a key of spaces'; Json = '{ "NVD": { "ApiKey": "   " } }' }
    ) {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value $Json
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -Be ''
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'uses the plain key and keeps the file when the file cannot be written' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-53" } }'
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock Save-MonitorConfig { throw 'The file is read-only.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-53'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*could not be protected*' -and $Message -notlike '*placeholder-key-53*' }
    }

    It 'never writes the key to the host or to a warning' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-54" } }'
        [void](Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath)
        Should -Invoke Write-Host -Times 0 -Exactly -ParameterFilter { "$Object" -like '*placeholder-key-54*' }
        Should -Invoke Write-Warning -Times 0 -Exactly -ParameterFilter { $Message -like '*placeholder-key-54*' }
    }

    It 'Save-MonitorConfig leaves no temporary file' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "" } }'
        Save-MonitorConfig -Config ([pscustomobject]@{ NVD = [pscustomobject]@{ ApiKey = ''; ApiKeyProtected = 'abcd' } }) -ConfigPath $script:ConfigPath
        (Read-TestConfig).NVD.ApiKeyProtected | Should -Be 'abcd'
        @(Get-ChildItem -LiteralPath $script:Work -Filter 'monitor-config.json.*.tmp').Count | Should -Be 0
    }

    It 'Save-MonitorConfig keeps the access rules of a config that does not inherit them' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "" } }'
        $rules = Get-Acl -LiteralPath $script:ConfigPath
        $rules.SetAccessRuleProtection($true, $true)
        Set-Acl -LiteralPath $script:ConfigPath -AclObject $rules
        $before = (Get-Acl -LiteralPath $script:ConfigPath).GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::Access)
        Save-MonitorConfig -Config ([pscustomobject]@{ NVD = [pscustomobject]@{ ApiKey = ''; ApiKeyProtected = 'ef01' } }) -ConfigPath $script:ConfigPath
        (Read-TestConfig).NVD.ApiKeyProtected | Should -Be 'ef01'
        $after = Get-Acl -LiteralPath $script:ConfigPath
        $after.AreAccessRulesProtected | Should -BeTrue
        $after.GetSecurityDescriptorSddlForm([System.Security.AccessControl.AccessControlSections]::Access) | Should -BeExactly $before
    }

    It 'the script takes the key through Get-MonitorNvdApiKey and the default config has the protected field' {
        $text = Get-Content -LiteralPath $script:Monitor -Raw
        $text | Should -Match '\$apiKey = Get-MonitorNvdApiKey -Config \$config -ConfigPath \$ConfigPath'
        $text | Should -Not -Match "\`$apiKey = \[string\]\(& \`$get \`$config\.NVD 'ApiKey' ''\)"
        $text | Should -Match "NVD = \[ordered\]@\{ ApiKey = ''; ApiKeyProtected = ''; CacheTtlMinutes = 360 \}"
    }
}
