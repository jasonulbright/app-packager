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

Describe 'The version query of AxCrypt downloads the MSIX' {
    BeforeAll {
        $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
        $t2 = $null; $e2 = $null
        $script:AppAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'start-apppackager.ps1'), [ref]$t2, [ref]$e2)
        $fn = $script:AppAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-PackagerVersionQueryTimeout' }, $false)
        if ($fn) { . ([scriptblock]::Create($fn.Extent.Text)) }
        foreach ($name in 'Get-AxCryptPackage', 'Get-AxCryptRemoteStamp') {
            $f = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
            if ($f) { . ([scriptblock]::Create($f.Extent.Text)) }
        }
    }

    It 'lets the caller wait longer than 30 seconds for it, and for no other packager of the catalog by default' {
        Get-PackagerVersionQueryTimeout -PackagerPath (Join-Path $script:Root 'Packagers\package-axcrypt.ps1') | Should -BeGreaterThan 30
        Get-PackagerVersionQueryTimeout -PackagerPath (Join-Path $script:Root 'Packagers\package-unityhub.ps1') | Should -Be 30
    }

    It 'reads the wait from the header, and keeps 30 for a missing, small, large or unreadable value: <Name>' -ForEach @(
        @{ Name = 'missing'; Line = ''; Expected = 30 }
        @{ Name = 'valid'; Line = 'VersionQueryTimeoutSeconds: 240'; Expected = 240 }
        @{ Name = 'small'; Line = 'VersionQueryTimeoutSeconds: 5'; Expected = 30 }
        @{ Name = 'large'; Line = 'VersionQueryTimeoutSeconds: 99999'; Expected = 30 }
        @{ Name = 'text'; Line = 'VersionQueryTimeoutSeconds: soon'; Expected = 30 }
    ) {
        $file = Join-Path $TestDrive ('p-' + $Name + '.ps1')
        Set-Content -LiteralPath $file -Value ("<#`nVendor: Example`n$Line`n#>`nparam()") -Encoding ASCII
        Get-PackagerVersionQueryTimeout -PackagerPath $file | Should -Be $Expected
        Get-PackagerVersionQueryTimeout -PackagerPath (Join-Path $TestDrive 'none.ps1') | Should -Be 30
    }

    It 'waits for the query as long as the packager asks' {
        $fn = $script:AppAst.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-PackagerGetLatestVersion' }, $false)
        $fn.Extent.Text | Should -Match 'Get-PackagerVersionQueryTimeout -PackagerPath \$PackagerPath'
        $fn.Extent.Text | Should -Not -Match 'TimeoutSeconds 30'
        $fn.Extent.Text | Should -Not -Match 'timed out after 30 seconds'
    }

    Context 'the file of an earlier query' {
        BeforeEach {
            $script:BaseDownloadRoot = Join-Path $TestDrive ('dl-' + [guid]::NewGuid().ToString('N'))
            $script:MsixFileName = 'axcrypt.msix'
            $script:MsixDownloadUrl = 'https://example.com/axcrypt.msix'
            $script:PackageIdentity = 'AxCrypt'
            New-Item -ItemType Directory -Path $script:BaseDownloadRoot -Force | Out-Null
            Set-Content -LiteralPath (Join-Path $script:BaseDownloadRoot 'axcrypt.msix') -Value 'old'
            function Initialize-Folder { param($Path) }
            function Write-Log { param($Message, $Level, [switch]$Quiet) }
            function Get-MsixManifestDocument { param($Path) [xml]'<Package><Identity Name="AxCrypt" ProcessorArchitecture="x64" Version="3.1.2.3" /></Package>' }
            $script:Downloads = 0
            function Invoke-DownloadWithRetry { param($Url, $OutFile, [switch]$Quiet) $script:Downloads++; Set-Content -LiteralPath $OutFile -Value 'new' }
        }

        It 'is used again when the server file has the same stamp' {
            function Get-AxCryptRemoteStamp { param($Url) 'len=3|etag=abc' }
            Set-Content -LiteralPath (Join-Path $script:BaseDownloadRoot 'axcrypt.msix.stamp') -Value 'len=3|etag=abc'
            (Get-AxCryptPackage -Quiet).Version | Should -Be '3.1.2.3'
            $script:Downloads | Should -Be 0
        }

        It 'is downloaded again when the stamp differs or is unknown, and the new stamp is kept' {
            function Get-AxCryptRemoteStamp { param($Url) 'len=9|etag=new' }
            Set-Content -LiteralPath (Join-Path $script:BaseDownloadRoot 'axcrypt.msix.stamp') -Value 'len=3|etag=abc'
            Get-AxCryptPackage -Quiet | Out-Null
            $script:Downloads | Should -Be 1
            (Get-Content -LiteralPath (Join-Path $script:BaseDownloadRoot 'axcrypt.msix.stamp') -Raw).Trim() | Should -Be 'len=9|etag=new'
            function Get-AxCryptRemoteStamp { param($Url) '' }
            Get-AxCryptPackage -Quiet | Out-Null
            $script:Downloads | Should -Be 2
        }
    }
}

