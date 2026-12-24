#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Audit batch 2, second part (Q-269, Q-270): local source trust, streamed bounded output, download fallback, signing job, tool pins.

BeforeDiscovery {
    $pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    $script:SignedOk = [bool]($pwsh -and ((Get-AuthenticodeSignature -LiteralPath $pwsh).Status -eq 'Valid'))
}

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('aud2b-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory $script:Work | Out-Null
    $script:Signed = (Get-Command pwsh -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    $script:Common = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1') -Raw
    function Read-Packager([string]$Name) { Get-Content -LiteralPath (Join-Path $script:Root ('Packagers\' + $Name)) -Raw }
}

AfterAll { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'Invoke-BoundedProcess output' {
    It 'keeps the first characters and drains a long output without a timeout' {
        $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $r = Invoke-BoundedProcess -FilePath $ps -ArgumentList @('-NoProfile', '-Command', '$s = "x" * 100000; 1..60 | ForEach-Object { $s }') -TimeoutSec 120 -MaxOutputChars 1000
        $r.TimedOut | Should -BeFalse
        $r.StdOut.Length | Should -Be 1000
    }
}

Describe 'Assert-InstallerTrust -NoRemove' {
    It 'refuses a changed file and leaves it in place' -Skip:(-not $script:SignedOk) {
        $file = Join-Path $script:Work 'keep.exe'
        $bytes = [System.IO.File]::ReadAllBytes($script:Signed)
        $bytes[[int]($bytes.Length / 2)] = $bytes[[int]($bytes.Length / 2)] -bxor 0xFF
        [System.IO.File]::WriteAllBytes($file, $bytes)
        { Assert-InstallerTrust -Path $file -Quiet -NoRemove } | Should -Throw
        Test-Path -LiteralPath $file | Should -BeTrue
    }
}

Describe 'Resolve-LocalSourceInstaller' {
    It 'skips a changed signed file, keeps it in the folder and picks the other file' -Skip:(-not $script:SignedOk) {
        $dir = Join-Path $script:Work 'drop'; New-Item -ItemType Directory $dir | Out-Null
        $bad = Join-Path $dir 'App-99.exe'
        $bytes = [System.IO.File]::ReadAllBytes($script:Signed)
        $bytes[[int]($bytes.Length / 2)] = $bytes[[int]($bytes.Length / 2)] -bxor 0xFF
        [System.IO.File]::WriteAllBytes($bad, $bytes)
        $good = Join-Path $dir 'App-1.exe'; Set-Content -LiteralPath $good -Value 'MZ unsigned'
        $picked = Resolve-LocalSourceInstaller -PackagerName 'q269-test' -Filter 'App-*.exe' -Override $dir
        $picked | Should -Be $good
        Test-Path -LiteralPath $bad | Should -BeTrue
    }
    It 'ranks a valid signature before an unsigned file' -Skip:(-not $script:SignedOk) {
        $dir = Join-Path $script:Work 'drop2'; New-Item -ItemType Directory $dir | Out-Null
        $signedCopy = Join-Path $dir 'App-1.exe'; Copy-Item -LiteralPath $script:Signed -Destination $signedCopy
        $unsigned = Join-Path $dir 'App-2.exe'; Set-Content -LiteralPath $unsigned -Value 'MZ unsigned'
        Resolve-LocalSourceInstaller -PackagerName 'q269-test' -Filter 'App-*.exe' -Override $dir | Should -Be $signedCopy
    }
}

Describe 'The download fallback' {
    It 'does not fall back after a TLS or certificate refusal of curl and asks for revocation checks when it does' {
        $script:Common | Should -Match '\$tlsRefusals = @\(1, 35, 51'
        $script:Common | Should -Match 'CheckCertificateRevocationList = \$true'
    }
    It 'adds TLS 1.3 only where the enum has it' {
        $script:Common | Should -Match "GetNames\(\[Net\.SecurityProtocolType\]\) -contains 'Tls13'"
    }
}

Describe 'Tool and vendor pins' {
    It 'compares the whole signer name of IntuneWinAppUtil and checks it again before it starts' {
        $script:Common | Should -Not -Match "-notmatch 'O=Microsoft Corporation'"
        $script:Common | Should -Match ([regex]::Escape('O="?Microsoft Corporation"?'))
        $script:Common | Should -Match "Assert-InstallerTrust -Path \`$ToolPath -ExpectedSigner 'Microsoft Corporation' -RequireSigned"
    }
    It 'pins the Dell Command Update installer to Dell and skips a catalog entry with a bad version' {
        $t = Read-Packager 'package-dellcommandupdate.ps1'
        $t | Should -Match 'Dell\( Technologies\)\? Inc'
        $t | Should -Match '\[version\]::TryParse'
        $t | Should -Match 'Invoke-BoundedProcess -FilePath \$expand'
    }
    It 'removes the Microsoft 365 CDN temp folder in a finally block' {
        foreach ($n in 'm365apps-x64', 'm365apps-x86', 'm365project-x64', 'm365project-x86', 'm365visio-x64', 'm365visio-x86') {
            $t = Read-Packager "package-$n.ps1"
            $t | Should -Match 'finally \{\s+# The cab and the XML are removed on a failure too\.'
            $t | Should -Match 'ConvertTo-SafeXml -Text \(Get-Content -LiteralPath \$vdPath'
        }
    }
}

Describe 'Signing runs with a time limit' {
    It 'signs in a job that the module stops after 180 seconds' {
        $t = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\AppPackagerSigning.psm1') -Raw
        $t | Should -Match 'function Invoke-SigningWithTimeout'
        $t | Should -Match 'Wait-Job -Job \$job -Timeout \$TimeoutSec'
    }
}

Describe 'Expand-ArchiveBounded lock' {
    It 'takes a named mutex for the destination folder' {
        $script:Common | Should -Match "'Global\\AppPackager-'"
        $script:Common | Should -Match 'ReleaseMutex\(\)'
        $script:Common | Should -Match '(?s)function Expand-ArchiveBounded.*Enter-FolderLock.*Exit-FolderLock'
    }
}
