#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
BeforeAll {
    Import-Module "$PSScriptRoot\..\Packagers\AppPackagerCommon.psd1" -Force -DisableNameChecking
    $t = $null; $e = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\Packagers\package-unityhub.ps1'), [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }
    foreach ($name in 'Get-LatestUnityHubRelease', 'Get-VerifiedUnityHubPackage') {
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    $HubCdnRoot = 'https://cdn.invalid/hub/prod/'
    $LatestYmlUrl = $HubCdnRoot + 'latest.yml'
    $PackageIdentity = 'UnityTechnologies.UnityHub'
    $SignerName = 'Unity Technologies SF'
    function Write-Log { param($Message, $Level, [switch]$Quiet) }

    function New-FixtureMsix {
        param([string]$Name = 'UnityTechnologies.UnityHub', [string]$Version = '4.0.2.65535', [string]$Architecture = 'x64')
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $path = Join-Path $TestDrive ([guid]::NewGuid().ToString('N') + '.msix')
        $zip = [System.IO.Compression.ZipFile]::Open($path, 'Create')
        try {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry('AppxManifest.xml').Open())
            $writer.Write("<Package xmlns=`"http://schemas.microsoft.com/appx/manifest/foundation/windows10`"><Identity Name=`"$Name`" Publisher=`"CN=Unity Technologies SF`" Version=`"$Version`" ProcessorArchitecture=`"$Architecture`" /></Package>")
            $writer.Dispose()
        } finally { $zip.Dispose() }
        $path
    }
}

Describe 'Unity Hub update feed' {
    It 'reads the version line and builds the MSIX address, not the file that the feed lists' {
        function Invoke-QueryCurl {
            $global:LASTEXITCODE = 0
            'version: 4.0.2', 'files:', '  - url: 4.0.2/UnityHubSetup-4.0.2-x64-msix-converter.exe', '    sha512: AAAA', '    size: 1',
            'path: 4.0.2/UnityHubSetup-4.0.2-x64-msix-converter.exe', "releaseDate: '2026-11-20T10:00:00.000Z'"
        }
        $r = Get-LatestUnityHubRelease -Quiet
        $r.Version | Should -Be '4.0.2'
        $r.FileName | Should -Be 'UnityHubSetup-4.0.2-x64.msix'
        $r.DownloadUrl | Should -Be 'https://cdn.invalid/hub/prod/4.0.2/UnityHubSetup-4.0.2-x64.msix'
    }

    It 'returns nothing when the feed has no version line' {
        function Invoke-QueryCurl { $global:LASTEXITCODE = 0; 'files:', '  - url: 4.0.2/UnityHubSetup-4.0.2-x64-msix-converter.exe' }
        Get-LatestUnityHubRelease -Quiet | Should -BeNullOrEmpty
    }
}

Describe 'Unity Hub package checks' {
    BeforeEach {
        Mock Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Unity Technologies SF, O=Unity Technologies SF, C=DK'; Thumbprint = 'AABB' } } }
    }

    It 'returns the identity version, the publisher id and the thumbprint' {
        $r = Get-VerifiedUnityHubPackage -Path (New-FixtureMsix) -Version '4.0.2'
        $r.IdentityVersion | Should -Be '4.0.2.65535'
        $r.PublisherId | Should -Match '^[0-9a-z]{13}$'
        $r.Thumbprint | Should -Be 'AABB'
    }

    It 'refuses <Case>' -ForEach @(
        @{ Case = 'another identity'; Arguments = @{ Name = 'Other.App' }; Message = '*identity is*' }
        @{ Case = 'another architecture'; Arguments = @{ Architecture = 'arm64' }; Message = '*architecture*' }
        @{ Case = 'another version'; Arguments = @{ Version = '4.0.20.65535' }; Message = '*does not match*' }
    ) {
        $path = New-FixtureMsix @Arguments
        { Get-VerifiedUnityHubPackage -Path $path -Version '4.0.2' } | Should -Throw $Message
    }

    It 'refuses a signer that only starts with the vendor name' {
        Mock Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Unity Technologies SF Mirror, C=DK'; Thumbprint = 'AABB' } } }
        { Get-VerifiedUnityHubPackage -Path (New-FixtureMsix) -Version '4.0.2' } | Should -Throw '*signature*'
    }
}

Describe 'Unity Hub in Discover' {
    It 'is still found by the installed name of the earlier installer' {
        $header = Get-Content -LiteralPath (Join-Path $PSScriptRoot '..\Packagers\package-unityhub.ps1') -Raw
        [regex]::Match($header, '(?m)^ArpName:\s*(.+?)\s*$').Groups[1].Value | Should -Be 'Unity Hub*'
    }
}
