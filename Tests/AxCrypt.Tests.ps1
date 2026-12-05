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

Describe 'AxCrypt in Discover' {
    It 'is still found by the installed name of the earlier installer' {
        $header = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-axcrypt.ps1') -Raw
        [regex]::Match($header, '(?m)^ArpName:\s*(.+?)\s*$').Groups[1].Value | Should -Be 'AxCrypt*'
    }
}
