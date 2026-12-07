#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
BeforeAll {
    Import-Module "$PSScriptRoot\..\Packagers\AppPackagerCommon.psd1" -Force -DisableNameChecking
    $t = $null; $e = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1'), [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }
    foreach ($name in 'Expand-WindowsAppRuntime', 'Assert-FrameworkDependency', 'Assert-VendorSignature') {
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    function New-ApplicationManifest {
        param([string]$Dependencies)
        [xml]"<Package xmlns=`"http://schemas.microsoft.com/appx/manifest/foundation/windows10`" xmlns:uap6=`"http://schemas.microsoft.com/appx/manifest/uap/windows10/6`"><Identity Name=`"AxCrypt`" /><Dependencies><TargetDeviceFamily Name=`"Windows.Desktop`" MinVersion=`"10.0.17763.0`" />$Dependencies</Dependencies></Package>"
    }
    $script:Framework = [xml]'<Package xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10"><Identity Name="Microsoft.WindowsAppRuntime.1.7" Version="7000.785.2325.0" /></Package>'
}

Describe 'AxCrypt framework dependency' {
    It 'accepts the staged framework at the minimum version or newer' {
        $app = New-ApplicationManifest '<PackageDependency Name="Microsoft.WindowsAppRuntime.1.7" MinVersion="7000.522.1444.0" />'
        { Assert-FrameworkDependency -Application $app -Framework $script:Framework } | Should -Not -Throw
    }

    It 'refuses <Case>' -ForEach @(
        @{ Case = 'a newer minimum version'; Dependency = '<PackageDependency Name="Microsoft.WindowsAppRuntime.1.7" MinVersion="7000.900.0.0" />' }
        @{ Case = 'a second framework'; Dependency = '<PackageDependency Name="Microsoft.WindowsAppRuntime.1.7" MinVersion="7000.1.0.0" /><PackageDependency Name="Microsoft.WindowsAppRuntime.1.8" MinVersion="8000.1.0.0" />' }
    ) {
        $app = New-ApplicationManifest $Dependency
        { Assert-FrameworkDependency -Application $app -Framework $script:Framework } | Should -Throw '*AxCrypt needs*'
    }

    It 'skips an optional dependency' {
        $app = New-ApplicationManifest '<PackageDependency Name="Other.Framework" MinVersion="1.0.0.0" uap6:Optional="true" />'
        { Assert-FrameworkDependency -Application $app -Framework $script:Framework } | Should -Not -Throw
    }
}

Describe 'Windows App Runtime archive' {
    BeforeAll {
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $script:Zip = Join-Path $TestDrive 'runtime.zip'
        $zip = [System.IO.Compression.ZipFile]::Open($script:Zip, 'Create')
        try {
            foreach ($entry in 'MSIX/win10-x64/Microsoft.WindowsAppRuntime.1.7.msix', 'MSIX/win10-x86/Microsoft.WindowsAppRuntime.1.7.msix') {
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($entry).Open())
                $writer.Write($entry)
                $writer.Dispose()
            }
        } finally { $zip.Dispose() }
    }

    It 'writes only the named framework package' {
        $destination = Join-Path $TestDrive 'stage\Dependencies\x64\Microsoft.WindowsAppRuntime.1.7.msix'
        Expand-WindowsAppRuntime -ZipPath $script:Zip -Entry 'MSIX/win10-x64/Microsoft.WindowsAppRuntime.1.7.msix' -Destination $destination
        Get-Content -LiteralPath $destination -Raw | Should -BeLike '*win10-x64*'
        @(Get-ChildItem -LiteralPath (Join-Path $TestDrive 'stage') -Recurse -File).Count | Should -Be 1
    }

    It 'fails when the archive has no such file' {
        { Expand-WindowsAppRuntime -ZipPath $script:Zip -Entry 'MSIX/win10-arm64/x.msix' -Destination (Join-Path $TestDrive 'x.msix') } | Should -Throw '*has no*'
    }
}

Describe 'AxCrypt signature' {
    It 'refuses <Case>' -ForEach @(
        @{ Case = 'an invalid signature'; Status = 'HashMismatch'; Subject = 'CN=AxCrypt AB, C=SE' }
        @{ Case = 'another signer'; Status = 'Valid'; Subject = 'CN=Other AB, C=SE' }
    ) {
        $signature = [pscustomobject]@{ Status = $Status; SignerCertificate = [pscustomobject]@{ Subject = $Subject; Thumbprint = 'AA' } }
        Mock Get-AuthenticodeSignature { $signature }
        { Assert-VendorSignature -Path 'C:\x\a.msix' -Name 'AxCrypt AB' } | Should -Throw '*signature*'
    }
}

Describe 'AxCrypt framework architectures' {
    It 'stages and provisions the x64 and the x86 framework package' {
        $text = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1') -Raw
        $text | Should -Match "\`$RuntimeArchitectures = @\('x64', 'x86'\)"
        $text | Should -Match '-DependencyFileName \$dependencyFiles'
        $install = (New-MsixWrapperContent -MsixFileName 'a.msix' -DependencyFileName 'Dependencies\x64\r.msix', 'Dependencies\x86\r.msix').Install
        $install | Should -Match 'Dependencies\\x64\\r\.msix.*Dependencies\\x86\\r\.msix'
        $install | Should -Match "ProductType -eq 1 .*Regions'\] = 'all'"
        $install | Should -Match '-SkipLicense -ErrorAction Stop @regions'
    }
}

Describe 'Installer of an earlier stage' {
    BeforeEach {
        $script:Stage = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:Stage | Out-Null
        foreach ($name in 'earlier.msi', 'unrecorded.msi', 'new.msix') { Set-Content -LiteralPath (Join-Path $script:Stage $name) -Value 'x' }
        Mock -ModuleName AppPackagerCommon Write-Log { }
    }

    It 'removes the installer that an earlier <Type> stage recorded, and no other file' -ForEach @(
        @{ Type = 'MSI' }
        @{ Type = 'EXE' }
    ) {
        Set-Content -LiteralPath (Join-Path $script:Stage 'stage-manifest.json') -Value "{ `"InstallerType`": `"$Type`", `"InstallerFile`": `"earlier.msi`" }"
        Remove-EarlierStageInstaller -ContentPath $script:Stage -InstallerFile 'new.msix'
        Test-Path -LiteralPath (Join-Path $script:Stage 'earlier.msi') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $script:Stage 'unrecorded.msi') | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $script:Stage 'new.msix') | Should -BeTrue
    }

    It 'keeps every file for <Case>' -ForEach @(
        @{ Case = 'an earlier MSIX stage'; Json = '{ "InstallerType": "MSIX", "InstallerFile": "earlier.msi" }' }
        @{ Case = 'a name with a folder'; Json = '{ "InstallerType": "MSI", "InstallerFile": "..\\earlier.msi" }' }
        @{ Case = 'a manifest that is not JSON'; Json = 'broken {' }
    ) {
        Set-Content -LiteralPath (Join-Path $script:Stage 'stage-manifest.json') -Value $Json
        Remove-EarlierStageInstaller -ContentPath $script:Stage -InstallerFile 'new.msix'
        foreach ($name in 'earlier.msi', 'unrecorded.msi', 'new.msix') { Test-Path -LiteralPath (Join-Path $script:Stage $name) | Should -BeTrue }
    }

    It 'is called by the stage before the new manifest is written' -ForEach @(
        @{ Packager = 'package-axcrypt.ps1' }
        @{ Packager = 'package-unityhub.ps1' }
    ) {
        $text = Get-Content -LiteralPath (Join-Path $PSScriptRoot "..\Packagers\$Packager") -Raw
        $call = $text.IndexOf('Remove-EarlierStageInstaller -ContentPath $localContentPath')
        $call | Should -BeGreaterThan 0
        $call | Should -BeLessThan $text.IndexOf('Write-StageManifest -Path $manifestPath')
    }

    It 'says in the publish warning to remove the earlier installer file' {
        Get-MsixReplacementWarning -Manifest ([pscustomobject]@{ InstallerType = 'MSIX' }) -ApplicationName 'App' -ApplicationModel '<AppMgmtDigest />' |
            Should -Match 'Remove the installer file of the earlier type from the content folder on the share and from the local stage folder first'
    }
}

Describe 'AxCrypt in Discover' {
    It 'is still found by the installed name of the earlier installer' {
        $header = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1') -Raw
        [regex]::Match($header, '(?m)^ArpName:\s*(.+?)\s*$').Groups[1].Value | Should -Be 'AxCrypt*'
    }
}

Describe 'The wait of a version query that downloads a file' {
    BeforeAll {
        $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
        $t2 = $null; $e2 = $null
        $script:AppAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'start-apppackager.ps1'), [ref]$t2, [ref]$e2)
        foreach ($name in 'Get-PackagerMetadata', 'Get-PackagerVersionQueryTimeout', 'Get-PackagerQueryWaitNotice') {
            $fn = $script:AppAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
            if (-not $fn) { throw "start-apppackager.ps1 no longer defines $name." }
            . ([scriptblock]::Create($fn.Extent.Text))
        }
        function Write-PackagerFile { param([string]$Name, [string[]]$HeaderLines, [int]$PadLines = 0)
            $file = Join-Path $TestDrive ($Name + '.ps1')
            $lines = @('<#', 'Vendor: Example', 'App: Example App') + $HeaderLines + (1..$PadLines | ForEach-Object { "Note $_" }) + @('#>', 'param()')
            Set-Content -LiteralPath $file -Value $lines -Encoding ASCII
            $file
        }
        # The functions of the shared module that download a file: the ones that call a download tool, and every function that
        # calls one of them, until no more are found. A new download helper of the module is found without a change here.
        function Get-ModuleDownloaderName {
            $tk = $null; $er = $null
            $module = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1'), [ref]$tk, [ref]$er)
            $defined = @{}
            foreach ($f in $module.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $defined[$f.Name] = $f }
            $names = @{}
            foreach ($key in $defined.Keys) {
                foreach ($c in $defined[$key].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                    $cn = [string]$c.GetCommandName(); $text = $c.Extent.Text
                    if ($cn -eq 'Start-BitsTransfer') { $names[$key] = $true }
                    elseif ($cn -in 'Invoke-WebRequest', 'Invoke-RestMethod', 'iwr', 'irm' -and $text -match '(?i)-OutFile') { $names[$key] = $true }
                    elseif ($cn -in 'curl', 'curl.exe' -and $text -match '(?i)(\s-o\s|\s--output\s)' -and $text -notmatch '(?i)(\s-o|\s--output)\s+(NUL|\$null)' -and $text -notmatch '(?i)(\s-r|\s--range)\s+.?0-0') { $names[$key] = $true }
                }
                if ($defined[$key].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Value -eq 'DownloadFile' }, $true).Count -gt 0) { $names[$key] = $true }
                # curl arguments in a list: '-o' or '--output' followed by something other than NUL
                foreach ($list in $defined[$key].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.ArrayLiteralAst] }, $true)) {
                    $items = @($list.Elements)
                    for ($i = 0; $i -lt $items.Count - 1; $i++) {
                        if ($items[$i] -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $items[$i].Value -in '-o', '--output' -and $items[$i + 1].Extent.Text -notmatch '^(NUL|\$null)$') { $names[$key] = $true }
                    }
                }
            }
            do {
                $before = $names.Count
                foreach ($key in $defined.Keys) {
                    if ($names.ContainsKey($key)) { continue }
                    foreach ($c in $defined[$key].Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                        if ($names.ContainsKey([string]$c.GetCommandName())) { $names[$key] = $true; break }
                    }
                }
            } while ($names.Count -gt $before)
            @($names.Keys)
        }
        # The packagers whose latest version query downloads a file, found in the script of each packager.
        function Get-QueryDownloader {
            $found = @()
            $moduleDownloader = @(Get-ModuleDownloaderName)
            foreach ($file in Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1') {
                $tk = $null; $er = $null
                $tree = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tk, [ref]$er)
                $functions = @{}
                foreach ($f in $tree.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $functions[$f.Name] = $f }
                $gate = $tree.Find({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -eq '$GetLatestVersionOnly' }, $true)
                if (-not $gate) { continue }
                $queue = New-Object System.Collections.Generic.Queue[object]
                $queue.Enqueue($gate.Clauses[0].Item2)
                $seen = @{}
                $downloads = $false
                while ($queue.Count -gt 0 -and -not $downloads) {
                    $node = $queue.Dequeue()
                    foreach ($c in $node.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                        $name = [string]$c.GetCommandName()
                        $text = $c.Extent.Text
                        if ($name -in $moduleDownloader) { $downloads = $true; break }
                        if ($name -in 'Invoke-WebRequest', 'Invoke-RestMethod', 'iwr', 'irm') { if ($text -match '(?i)-OutFile') { $downloads = $true; break } }
                        if ($name -in 'curl', 'curl.exe') { if ($text -match '(?i)(\s-o\s|\s--output\s)' -and $text -notmatch '(?i)(\s-o|\s--output)\s+(NUL|\$null)' -and $text -notmatch '(?i)(\s-r|\s--range)\s+.?0-0') { $downloads = $true; break } }
                        if ($name -and $functions.ContainsKey($name) -and -not $seen.ContainsKey($name)) { $seen[$name] = $true; $queue.Enqueue($functions[$name].Body) }
                    }
                    if (-not $downloads -and $node.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Value -eq 'DownloadFile' }, $true).Count -gt 0) { $downloads = $true }
                }
                if ($downloads) { $found += $file.Name }
            }
            $found
        }
    }

    It 'reads the wait from the header at any line of the header, and takes 30 from a missing or unreadable tag: <Name>' -ForEach @(
        @{ Name = 'missing'; Line = ''; Pad = 0; Expected = 30 }
        @{ Name = 'valid'; Line = 'VersionQueryTimeoutSeconds: 240'; Pad = 0; Expected = 240 }
        @{ Name = 'after line 60'; Line = 'VersionQueryTimeoutSeconds: 240'; Pad = 100; Expected = 240 }
        @{ Name = 'lower case tag'; Line = 'versionquerytimeoutseconds: 240'; Pad = 0; Expected = 240 }
    ) {
        $file = Write-PackagerFile -Name ('p-' + ($Name -replace '\W', '')) -HeaderLines @($Line | Where-Object { $_ }) -PadLines $Pad
        Get-PackagerVersionQueryTimeout -PackagerPath $file | Should -Be $Expected
        (Get-PackagerMetadata -Path $file).VersionQueryTimeoutError | Should -BeNullOrEmpty
    }

    It 'accepts 30 and 900 and refuses 29 and 901 with a log line: <Value>' -ForEach @(
        @{ Value = '30'; Expected = 30; Valid = $true }
        @{ Value = '900'; Expected = 900; Valid = $true }
        @{ Value = '29'; Expected = 30; Valid = $false }
        @{ Value = '901'; Expected = 30; Valid = $false }
        @{ Value = 'soon'; Expected = 30; Valid = $false }
        @{ Value = '99999'; Expected = 30; Valid = $false }
        @{ Value = ''; Expected = 30; Valid = $false }
    ) {
        $script:Logged = @()
        function Write-Log { [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification='The test replaces the command of the module.')] param($Message, $Level) $script:Logged += [pscustomobject]@{ Message = [string]$Message; Level = [string]$Level } }
        $file = Write-PackagerFile -Name ('b-' + ($Value -replace '\W', 'x')) -HeaderLines @("VersionQueryTimeoutSeconds: $Value")
        Get-PackagerVersionQueryTimeout -PackagerPath $file | Should -Be $Expected
        if ($Valid) { @($script:Logged).Count | Should -Be 0 }
        else {
            @($script:Logged).Count | Should -Be 1
            $script:Logged[0].Level | Should -Be 'WARN'
            $script:Logged[0].Message | Should -BeLike '*from 30 to 900*30 seconds are used*'
        }
    }

    It 'gives the caller a wait that is no fixed number' {
        $fn = $script:AppAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-PackagerGetLatestVersion' }, $false)
        $waits = @($fn.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Wait-RunChild' }, $true))
        $waits.Count | Should -Be 1
        $element = $waits[0].CommandElements
        $index = 0..($element.Count - 1) | Where-Object { $element[$_] -is [System.Management.Automation.Language.CommandParameterAst] -and $element[$_].ParameterName -eq 'TimeoutSeconds' }
        $element[$index + 1] | Should -BeOfType ([System.Management.Automation.Language.VariableExpressionAst])
        $fn.Extent.Text | Should -Not -Match 'timed out after 30 seconds'
    }

    It 'asks for the longer wait in every packager whose version query downloads a file, and in no packager that does not' {
        $downloaders = @(Get-QueryDownloader)
        (Get-ModuleDownloaderName) | Should -Contain 'Invoke-DownloadWithRetry'
        (Get-ModuleDownloaderName) | Should -Contain 'Invoke-DownloadFromAddresses'
        (Get-ModuleDownloaderName) | Should -Contain 'Invoke-CachedDownloadToPath'
        $downloaders | Should -Contain 'package-axcrypt.ps1'
        $downloaders | Should -Contain 'package-googledrive.ps1'
        $downloaders | Should -Not -Contain 'package-unityhub.ps1'
        $downloaders | Should -Not -Contain 'package-githubdesktop.ps1'
        $tagged = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1' | Where-Object { (Get-PackagerMetadata -Path $_.FullName).VersionQueryTimeoutSeconds })
        $missing = @($downloaders | Where-Object { $_ -notin $tagged.Name })
        $missing | Should -BeNullOrEmpty -Because "these packagers download a file in their version query without the tag: $($missing -join ', ')"
        $unneeded = @($tagged.Name | Where-Object { $_ -notin $downloaders })
        $unneeded | Should -BeNullOrEmpty -Because "these packagers carry the tag and download nothing in their version query: $($unneeded -join ', ')"
    }

    It 'tells the log pane when a latest version check may take longer than 30 seconds: <Name>' -ForEach @(
        @{ Name = 'tag 300'; Line = 'VersionQueryTimeoutSeconds: 300'; Expected = '*downloads a file*up to 300 seconds*' }
        @{ Name = 'no tag'; Line = 'App: A'; Expected = '' }
        @{ Name = 'tag out of range'; Line = 'VersionQueryTimeoutSeconds: 901'; Expected = '' }
    ) {
        $file = Write-PackagerFile -Name ('n-' + ($Name -replace '\W', 'x')) -HeaderLines @($Line)
        $notice = Get-PackagerQueryWaitNotice -PackagerPath $file
        if ($Expected) { $notice | Should -BeLike $Expected } else { [string]$notice | Should -BeExactly '' }
    }

    It 'puts that line in the log pane of every check of the latest version, and shows the download in the row' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'start-apppackager.ps1') -Raw
        $checks = [regex]::Matches($text, '\$row\.Status = ''Checking latest\.\.\.''').Count
        $checks | Should -BeGreaterThan 0
        [regex]::Matches($text, 'Get-PackagerQueryWaitNotice -PackagerPath \$path').Count | Should -Be $checks
        [regex]::Matches($text, 'LogQueue\.Enqueue\(\$waitNotice\)').Count | Should -Be $checks
        [regex]::Matches($text, 'Checking latest \(download\)\.\.\.').Count | Should -Be $checks
    }

    It 'has a readable tag in every packager, in the range from 30 to 900 seconds' {
        foreach ($file in Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1') {
            $meta = Get-PackagerMetadata -Path $file.FullName
            $meta.VersionQueryTimeoutError | Should -BeNullOrEmpty -Because $file.Name
            if ($meta.VersionQueryTimeoutSeconds) { [int]$meta.VersionQueryTimeoutSeconds | Should -BeIn (30..900) -Because $file.Name }
        }
    }

    It 'sets the tag by the size of the download: up to 50 MiB 120, up to 150 MiB 300, up to 300 MiB 600, above 300 MiB 900' {
        # Sizes in MiB of the bytes that the version query downloads (HEAD request, range request or a real query run on the
        # lab, 2026-12-06). TeamViewer Host downloads the 41 MiB installer when the installer type is EXE and nothing when it is
        # MSI (the MSI is read from the installer source folder); the tag follows the EXE type. Real query runs on the lab, 2026-12-06:
        # TeamViewer Host (EXE) 41.9 MiB in 1.3 s; PDF Studio Viewer 4194304 bytes by one range request (0.2 s), query 0.6 s. The Dell query downloads a 3 MiB catalog, the six M365 queries a 12 KB cab, and the PDF Studio Viewer query reads the first 4 MiB of the
        # installer by a range request. A packager that gets the tag is added here with its size, so that the value follows
        # the rule and not a guess.
        $size = @{
            '7zip' = 2; 'agentransack' = 110; 'amazondcv' = 116; 'amazonworkspaces' = 492; 'anydesk' = 8; 'awstools' = 199
            'axcrypt' = 125; 'boxdrive' = 77; 'chromeremotedesktophost' = 24; 'clockify' = 125; 'codemeterruntime' = 184
            'cutepdfwriter' = 7; 'defraggler' = 7; 'dellcommandupdate' = 3; 'displaylink' = 63; 'gcpw' = 45; 'googledrive' = 267
            'm365apps-x64' = 1; 'm365apps-x86' = 1; 'm365project-x64' = 1; 'm365project-x86' = 1; 'm365visio-x64' = 1; 'm365visio-x86' = 1
            'malwarebytes' = 264; 'msoledb' = 14; 'msvcruntimes' = 25; 'msvcruntimesx64' = 18; 'msvcruntimesx86' = 7
            'parallelsclient' = 103; 'pdfstudioviewer' = 4; 'postman' = 210; 'sqlserver2022express' = 266; 'teamviewer' = 143
            'teamviewerhost' = 41; 'windowsadk' = 2; 'windowsadmincenter' = 385; 'windowspeaddon' = 2
        }
        $tagged = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1' | Where-Object { (Get-PackagerMetadata -Path $_.FullName).VersionQueryTimeoutSeconds })
        $unknown = @($tagged | Where-Object { -not $size.ContainsKey(($_.BaseName -replace '^package-', '')) })
        $unknown | Should -BeNullOrEmpty -Because "these packagers carry the tag and have no size in this test: $($unknown.Name -join ', ')"
        foreach ($file in $tagged) {
            $key = $file.BaseName -replace '^package-', ''
            $expected = if ($size[$key] -le 50) { 120 } elseif ($size[$key] -le 150) { 300 } elseif ($size[$key] -le 300) { 600 } else { 900 }
            $tag = [int](Get-PackagerMetadata -Path $file.FullName).VersionQueryTimeoutSeconds
            $tag | Should -Be $expected -Because "$key downloads $($size[$key]) MiB"
            # The rate that the value allows: 3.5 Mbit/s at 50 MiB in 120 s, 4.2 at 150 MiB in 300 s and at 300 MiB in 600 s, and
            # at most 5 Mbit/s in the last band (up to 536 MiB in 900 s). The README and AUTHORING.md state the same numbers.
            ($size[$key] * 8.388608 / $tag) | Should -BeLessOrEqual 5 -Because "$key needs more than 5 Mbit/s at $tag s"
        }
        $size.Count | Should -Be $tagged.Count
        foreach ($doc in 'README.md', 'Samples\AUTHORING.md') {
            $text = Get-Content -LiteralPath (Join-Path $script:Root $doc) -Raw
            $text | Should -Match '3\.5, 4\.2 and 4\.2 Mbit/s' -Because $doc
            $text | Should -Match '5 Mbit/s up to 536 MiB' -Because $doc
            $text | Should -Not -Match 'about [45] Mbit/s or better' -Because $doc
        }
        (536 * 8.388608 / 900) | Should -BeLessOrEqual 5
        (50 * 8.388608 / 120) | Should -BeLessThan 3.6
        (150 * 8.388608 / 300) | Should -BeLessThan 4.2
    }
}

Describe 'The download of the AxCrypt MSIX for a version query' {
    BeforeAll {
        foreach ($name in 'Get-AxCryptStampLength', 'Remove-AxCryptDownload', 'Remove-AxCryptStaleParts', 'Receive-AxCryptMsix', 'Read-AxCryptMsix', 'Get-AxCryptPackage') {
            $f = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            if (-not $f) { throw "package-axcrypt.ps1 no longer defines $name." }
            . ([scriptblock]::Create($f.Extent.Text))
        }
        # The time budget of the query is read from the packager, so that the test sees the real numbers.
        foreach ($name in 'QueryHeadLimitSec', 'QueryDownloadLimitSec') {
            $assignment = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$' + $name) }, $true)
            if (-not $assignment) { throw "package-axcrypt.ps1 no longer sets $name." }
            . ([scriptblock]::Create($assignment.Extent.Text))
        }
    }
    BeforeEach {
        $script:BaseDownloadRoot = Join-Path $TestDrive ('dl-' + [guid]::NewGuid().ToString('N'))
        $script:MsixFileName = 'axcrypt.msix'
        $script:MsixDownloadUrl = 'https://example.com/axcrypt.msix'
        $script:PackageIdentity = 'AxCrypt'
        $script:SignerName = 'AxCrypt AB'
        New-Item -ItemType Directory -Path $script:BaseDownloadRoot -Force | Out-Null
        $script:Msix = Join-Path $script:BaseDownloadRoot 'axcrypt.msix'
        $script:Stamp = "$script:Msix.stamp"
        $script:Downloads = 0
        $script:DownloadParameters = $null
        $script:ManifestFailures = 0
        $script:SignatureFailures = 0
        $script:SignatureChecks = @()
        $script:HashMismatches = 0
        function Initialize-Folder { param($Path) }
        # A virus scanner can hold a file that was just written for a moment, so a write is tried again.
        function Write-TestFile { param($Path, $Text)
            for ($try = 1; $try -le 20; $try++) {
                try { [IO.File]::WriteAllText($Path, $Text); return } catch { if ($try -eq 20) { throw }; Start-Sleep -Milliseconds 250 }
            } }
        function Test-DownloadedInstallerSignature { param($Path, [switch]$Quiet)
            $script:SignatureChecks += $Path
            if ($script:HashMismatches -gt 0) { $script:HashMismatches--; Remove-Item -LiteralPath $Path -Force; throw 'The signature does not pass.' } }
        function Write-Log { [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification='The test replaces the command of the module.')] param($Message, $Level, [switch]$Quiet) }
        function Get-MsixManifestDocument { param($Path)
            if ($script:ManifestFailures -gt 0) { $script:ManifestFailures--; throw 'not a package' }
            [xml]'<Package><Identity Name="AxCrypt" ProcessorArchitecture="x64" Version="3.1.2.3" /></Package>' }
        function Assert-VendorSignature { param($Path, $Name)
            if ($script:SignatureFailures -gt 0) { $script:SignatureFailures--; throw 'bad signature' }
            'ABCDEF' }
        function Invoke-DownloadWithRetry { param($Url, $OutFile, $ConnectTimeoutSec, $MaxTimeSec, $RetryCount, [switch]$Quiet)
            $script:Downloads++
            $script:DownloadParameters = @{ ConnectTimeoutSec = $ConnectTimeoutSec; MaxTimeSec = $MaxTimeSec; RetryCount = $RetryCount }
            Write-TestFile $OutFile 'new-bytes' }
        function Get-RemoteFileStamp { param($Url, $TimeoutSec) 'content-length=9|etag="abc"' }
        Write-TestFile $script:Msix 'new-bytes'
    }

    It 'reads the file again when it has the stamp and the size of the server file' {
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        (Get-AxCryptPackage -Quiet).Version | Should -Be '3.1.2.3'
        $script:Downloads | Should -Be 0
    }

    It 'downloads again when the file has another size than the stamp says' {
        Write-TestFile $script:Msix 'cut'
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        Get-AxCryptPackage -Quiet | Out-Null
        $script:Downloads | Should -Be 1
    }

    It 'downloads again when the stamp differs, and keeps the new stamp' {
        Write-TestFile $script:Stamp 'content-length=9|etag="old"'
        Get-AxCryptPackage -Quiet | Out-Null
        $script:Downloads | Should -Be 1
        (Get-Content -LiteralPath $script:Stamp -Raw).Trim() | Should -Be 'content-length=9|etag="abc"'
    }

    It 'downloads when a stamp is there and the file is not' {
        Remove-Item -LiteralPath $script:Msix -Force
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        (Get-AxCryptPackage -Quiet).Version | Should -Be '3.1.2.3'
        $script:Downloads | Should -Be 1
    }

    It 'heals an empty stamp file' {
        Write-TestFile $script:Stamp ''
        { Get-AxCryptPackage -Quiet } | Should -Not -Throw
        $script:Downloads | Should -Be 1
        (Get-Content -LiteralPath $script:Stamp -Raw).Trim() | Should -Be 'content-length=9|etag="abc"'
    }

    It 'downloads and keeps no stamp when the server gives none' {
        function Get-RemoteFileStamp { param($Url, $TimeoutSec) '' }
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        Get-AxCryptPackage -Quiet | Out-Null
        $script:Downloads | Should -Be 1
        Test-Path -LiteralPath $script:Stamp | Should -BeFalse
    }

    It 'leaves no stamp and no partial file when the download fails' {
        function Invoke-DownloadWithRetry { param($Url, $OutFile, $ConnectTimeoutSec, $MaxTimeSec, $RetryCount, [switch]$Quiet)
            Write-TestFile $OutFile 'half'; throw 'Download failed' }
        { Get-AxCryptPackage -Quiet } | Should -Throw '*Download failed*'
        Test-Path -LiteralPath $script:Stamp | Should -BeFalse
        Test-Path -LiteralPath $script:Msix | Should -BeFalse
        @(Get-ChildItem -LiteralPath $script:BaseDownloadRoot -Filter '*.part').Count | Should -Be 0
    }

    It 'deletes a reused file that fails the check and downloads once' {
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        $script:ManifestFailures = 1
        (Get-AxCryptPackage -Quiet).Version | Should -Be '3.1.2.3'
        $script:Downloads | Should -Be 1
    }

    It 'downloads once more when the signature of a reused file is wrong' {
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        $script:SignatureFailures = 1
        (Get-AxCryptPackage -Quiet -VerifySignature).Thumbprint | Should -Be 'ABCDEF'
        $script:Downloads | Should -Be 1
    }

    It 'fails when a file that was just downloaded fails the check' {
        $script:ManifestFailures = 1
        Write-TestFile $script:Stamp 'content-length=9|etag="other"'
        $script:ManifestFailures = 2
        { Get-AxCryptPackage -Quiet } | Should -Throw '*not a package*'
        $script:Downloads | Should -Be 1
    }

    It 'does not fail the query when the stamp cannot be written' {
        function Set-Content { [CmdletBinding()] [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidOverwritingBuiltInCmdlets', '', Justification='The test replaces the command of the module.')] param($LiteralPath, $Value, $Encoding) throw 'The file is locked.' }
        { Get-AxCryptPackage -Quiet } | Should -Not -Throw
        Test-Path -LiteralPath $script:Stamp | Should -BeFalse
        @(Get-ChildItem -LiteralPath $script:BaseDownloadRoot -Filter '*.part').Count | Should -Be 0
    }

    It 'checks the signature on the final file after a download, so that the stage manifest gets the record' {
        Remove-Item -LiteralPath $script:Msix -Force
        Get-AxCryptPackage -Quiet | Out-Null
        $script:SignatureChecks | Should -Be @($script:Msix)
        # The shared check records the signer of a file under its name. A part file has an extension that it skips.
        'content' | Set-Content -LiteralPath "$script:Msix.partial.part"
        AppPackagerCommon\Test-DownloadedInstallerSignature -Path "$script:Msix.partial.part" -Quiet
        Get-RecordedInstallerSignature -FileName 'axcrypt.msix.partial.part' | Should -BeNullOrEmpty
        AppPackagerCommon\Test-DownloadedInstallerSignature -Path $script:Msix -Quiet
        (Get-RecordedInstallerSignature -FileName 'axcrypt.msix').Status | Should -Not -BeNullOrEmpty
    }

    It 'checks the signature of a reused file, and downloads once more when it does not pass' {
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        Get-AxCryptPackage -Quiet | Out-Null
        $script:Downloads | Should -Be 0
        $script:SignatureChecks | Should -Be @($script:Msix)
        $script:HashMismatches = 1
        $script:SignatureChecks = @()
        (Get-AxCryptPackage -Quiet).Version | Should -Be '3.1.2.3'
        $script:Downloads | Should -Be 1
        $script:SignatureChecks.Count | Should -Be 2
    }

    It 'keeps no stamp when the file that arrived has another size than the server named' {
        function Invoke-DownloadWithRetry { param($Url, $OutFile, $ConnectTimeoutSec, $MaxTimeSec, $RetryCount, [switch]$Quiet)
            $script:Downloads++
            Write-TestFile $OutFile 'longer-than-nine' }
        Remove-Item -LiteralPath $script:Msix -Force
        Get-AxCryptPackage -Quiet | Out-Null
        Test-Path -LiteralPath $script:Stamp | Should -BeFalse
        Test-Path -LiteralPath $script:Msix | Should -BeTrue
        Get-AxCryptPackage -Quiet | Out-Null
        $script:Downloads | Should -Be 2
    }

    It 'limits the download of a version query, and leaves the download of a stage without a total limit' {
        Get-AxCryptPackage -Quiet -Query | Out-Null
        $script:DownloadParameters.MaxTimeSec | Should -Be $QueryDownloadLimitSec
        $tag = [int]([regex]::Match((Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1') -Raw), '(?m)^VersionQueryTimeoutSeconds:\s*(\d+)').Groups[1].Value)
        $script:DownloadParameters.MaxTimeSec | Should -BeLessThan $tag
        $script:DownloadParameters.ConnectTimeoutSec | Should -Be 30
        $script:DownloadParameters.RetryCount | Should -Be 0
        Remove-Item -LiteralPath $script:Msix, $script:Stamp -Force -ErrorAction SilentlyContinue
        Get-AxCryptPackage -Quiet | Out-Null
        $script:DownloadParameters.MaxTimeSec | Should -BeNullOrEmpty
        # A stage download has no connect limit of its own: a proxy that scans a large file can answer late.
        $script:DownloadParameters.ConnectTimeoutSec | Should -BeNullOrEmpty
    }

    It 'fits the stamp request, the download and the work after it inside the wait of the caller' {
        $tag = [int]([regex]::Match((Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1') -Raw), '(?m)^VersionQueryTimeoutSeconds:\s*(\d+)').Groups[1].Value)
        # 40 seconds are left for the signature check of a file of 125 MB and the read of its manifest.
        ($QueryHeadLimitSec + $QueryDownloadLimitSec + 40) | Should -BeLessOrEqual $tag
        $script:StampTimeout = $null
        function Get-RemoteFileStamp { param($Url, $TimeoutSec) $script:StampTimeout = $TimeoutSec; 'content-length=9|etag="abc"' }
        Get-AxCryptPackage -Quiet -Query | Out-Null
        $script:StampTimeout | Should -Be $QueryHeadLimitSec
    }

    It 'keeps an old part file that a run still holds open, and removes it when it is closed' {
        $held = Join-Path $script:BaseDownloadRoot 'axcrypt.msix.held.part'
        Write-TestFile $held 'x'
        (Get-Item -LiteralPath $held).LastWriteTime = (Get-Date).AddHours(-3)
        $stream = [System.IO.File]::Open($held, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::Read)
        try {
            Remove-AxCryptStaleParts -Path $script:Msix
            Test-Path -LiteralPath $held | Should -BeTrue
        }
        finally { $stream.Dispose() }
        (Get-Item -LiteralPath $held).LastWriteTime = (Get-Date).AddHours(-3)
        Remove-AxCryptStaleParts -Path $script:Msix
        Test-Path -LiteralPath $held | Should -BeFalse
    }

    It 'removes part files that nothing wrote to for a long time, and keeps a young one' {
        $old = Join-Path $script:BaseDownloadRoot 'axcrypt.msix.aaaa.part'
        $oldStamp = Join-Path $script:BaseDownloadRoot 'axcrypt.msix.stamp.bbbb.part'
        $young = Join-Path $script:BaseDownloadRoot 'axcrypt.msix.cccc.part'
        $other = Join-Path $script:BaseDownloadRoot 'other.msix.dddd.part'
        foreach ($f in $old, $oldStamp, $young, $other) { Write-TestFile $f 'x' }
        foreach ($f in $old, $oldStamp, $other) { (Get-Item -LiteralPath $f).LastWriteTime = (Get-Date).AddHours(-3) }
        Write-TestFile $script:Stamp 'content-length=9|etag="abc"'
        Get-AxCryptPackage -Quiet | Out-Null
        Test-Path -LiteralPath $old | Should -BeFalse
        Test-Path -LiteralPath $oldStamp | Should -BeFalse
        Test-Path -LiteralPath $young | Should -BeTrue
        Test-Path -LiteralPath $other | Should -BeTrue
    }
}

