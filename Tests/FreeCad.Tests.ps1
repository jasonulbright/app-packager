#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# The FreeCAD release number from the GitHub release tag, and the names that the installer derives from it.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    $path = Join-Path $script:Root 'Packagers\package-freecad.ps1'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
    foreach ($name in 'Get-LatestFreeCadRelease', 'Get-FreeCadUninstallKeyName', 'Get-FreeCadSeriesDirName') {
        $function = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
        . ([scriptblock]::Create($function.Extent.Text))
    }
    $script:GitHubApiUrl = 'https://api.github.com/repos/FreeCAD/FreeCAD/releases?per_page=30'

    function New-ReleaseJson([string]$Tag) {
        ConvertTo-Json -Depth 4 -InputObject @(@{
                tag_name = $Tag; prerelease = $false; draft = $false
                assets   = @(@{ name = "FreeCAD_$Tag-Windows-x86_64-installer.exe"; browser_download_url = "https://example.invalid/$Tag.exe" })
            })
    }
}

Describe 'FreeCAD release number' {
    BeforeAll {
        Mock Write-Log { }
        Mock Get-GitHubApiCurlArgs { @() }
    }

    It 'gives <Expected> for the release tag <Tag>' -ForEach @(
        @{ Tag = '26.3'; Expected = '26.3.0'; Key = 'FreeCAD2630'; Folder = 'FreeCAD 26.3' }
        @{ Tag = '1.0.2'; Expected = '1.0.2'; Key = 'FreeCAD102'; Folder = 'FreeCAD 1.0' }
    ) {
        $script:Json = New-ReleaseJson -Tag $Tag
        Mock Invoke-QueryCurl { $global:LASTEXITCODE = 0; $script:Json }
        $release = Get-LatestFreeCadRelease -Quiet
        $release.Version | Should -Be $Expected
        $release.FileName | Should -Be "FreeCAD_$Tag-Windows-x86_64-installer.exe"
        Get-FreeCadUninstallKeyName -Version $release.Version | Should -Be $Key
        Get-FreeCadSeriesDirName -Version $release.Version | Should -Be $Folder
    }

    It 'refuses a tag that is not a release number' {
        $script:Json = New-ReleaseJson -Tag 'weekly-2026.12.16'
        Mock Invoke-QueryCurl { $global:LASTEXITCODE = 0; $script:Json }
        Get-LatestFreeCadRelease -Quiet | Should -BeNullOrEmpty
    }
}
