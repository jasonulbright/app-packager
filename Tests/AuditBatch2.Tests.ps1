#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Audit batch 2 and batch 1 fixes (Q-269, Q-270): the signature rule, the staged-copy gate, bounded archive and process reads,
# generated script escaping and the shared update bootstrap.

BeforeDiscovery {
    $pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    $script:SignedOk = [bool]($pwsh -and ((Get-AuthenticodeSignature -LiteralPath $pwsh).Status -eq 'Valid'))
    $script:SevenZipOk = [bool]((Test-Path -LiteralPath "$env:ProgramFiles\7-Zip\7z.exe") -or (Test-Path -LiteralPath "${env:ProgramFiles(x86)}\7-Zip\7z.exe"))
}

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    Import-Module (Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Force
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('aud2-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory $script:Work | Out-Null
    $script:Signed = (Get-Command pwsh -ErrorAction SilentlyContinue | Select-Object -First 1).Source
    $script:SevenZip = @("$env:ProgramFiles\7-Zip\7z.exe", "${env:ProgramFiles(x86)}\7-Zip\7z.exe") | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    function New-Zip([string]$Name, [hashtable]$Entries) {
        Add-Type -AssemblyName System.IO.Compression
        $path = Join-Path $script:Work $Name
        $fs = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($key in $Entries.Keys) {
            $entry = $zip.CreateEntry($key)
            $stream = $entry.Open()
            $bytes = [System.Text.Encoding]::ASCII.GetBytes([string]$Entries[$key])
            $stream.Write($bytes, 0, $bytes.Length)
            $stream.Dispose()
        }
        $zip.Dispose(); $fs.Dispose()
        $path
    }
}

AfterAll { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'Get-InstallerTrustVerdict' {
    It 'refuses a bad digest' {
        (Get-InstallerTrustVerdict -SignatureStatus 'HashMismatch').State | Should -Be 'Refuse'
    }
    It 'refuses a revoked chain even when the status reads Valid' {
        $v = Get-InstallerTrustVerdict -SignatureStatus 'Valid' -ChainStatusFlags ([int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::Revoked)
        $v.State | Should -Be 'Refuse'
        $v.Reason | Should -Be 'Revoked'
    }
    It 'does not refuse a timestamped signature that Windows still reads as Valid when the certificate was revoked later' {
        $flag = [int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::Revoked
        (Get-InstallerTrustVerdict -SignatureStatus 'Valid' -ChainStatusFlags $flag -Timestamped $true).State | Should -Be 'Unverifiable'
        (Get-InstallerTrustVerdict -SignatureStatus 'UnknownError' -ChainStatusFlags $flag -Timestamped $true).State | Should -Be 'Refuse'
    }
    It 'refuses an explicitly distrusted chain' {
        (Get-InstallerTrustVerdict -SignatureStatus 'Valid' -ChainStatusFlags ([int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::ExplicitDistrust)).State | Should -Be 'Refuse'
    }
    It 'accepts a valid signature with a clean chain' {
        (Get-InstallerTrustVerdict -SignatureStatus 'Valid').State | Should -Be 'Valid'
    }
    It 'refuses a digest mismatch even when no signer certificate came with it' {
        (Get-InstallerTrustVerdict -SignatureStatus 'HashMismatch' -HasSigner $false).State | Should -Be 'Refuse'
    }
    It 'keeps an unsigned file as before' {
        (Get-InstallerTrustVerdict -SignatureStatus 'NotSigned' -HasSigner $false).State | Should -Be 'Unsigned'
    }
    It 'only warns for an untrusted root, an unreadable signature and an offline revocation answer' {
        foreach ($status in 'NotTrusted', 'UnknownError', 'Incompatible') {
            (Get-InstallerTrustVerdict -SignatureStatus $status -HasSigner $true).State | Should -Be 'Unverifiable'
        }
        $offline = [int][System.Security.Cryptography.X509Certificates.X509ChainStatusFlags]::RevocationStatusUnknown
        (Get-InstallerTrustVerdict -SignatureStatus 'Valid' -ChainStatusFlags $offline).State | Should -Be 'Valid'
    }
}

Describe 'Assert-InstallerTrust' {
    It 'records the digest only after a valid signature' -Skip:(-not $script:SignedOk) {
        $file = Join-Path $script:Work 'ok.exe'; Copy-Item -LiteralPath $script:Signed -Destination $file
        $r = Assert-InstallerTrust -Path $file -Quiet
        $r.Status | Should -Be 'Valid'
        $r.Sha256 | Should -Match '^[0-9A-Fa-f]{64}$'
    }
    It 'records no digest for an unsigned file' {
        $file = Join-Path $script:Work 'plain.msi'; Set-Content -LiteralPath $file -Value 'x'
        $r = Assert-InstallerTrust -Path $file -Quiet
        $r.Signer | Should -Be ''
        $r.Sha256 | Should -BeNullOrEmpty
    }
    It 'refuses a pinned signer that does not match' -Skip:(-not $script:SignedOk) {
        $file = Join-Path $script:Work 'pin.exe'; Copy-Item -LiteralPath $script:Signed -Destination $file
        { Assert-InstallerTrust -Path $file -ExpectedSigner 'Not The Publisher' -Quiet } | Should -Throw
    }
    It 'refuses an unsigned file when a signature is required' {
        $file = Join-Path $script:Work 'req.exe'; Set-Content -LiteralPath $file -Value 'MZ'
        { Assert-InstallerTrust -Path $file -ExpectedSigner 'Microsoft Corporation' -RequireSigned -Quiet } | Should -Throw
    }
    It 'removes a changed signed file' -Skip:(-not $script:SignedOk) {
        $file = Join-Path $script:Work 'tamper.exe'
        $bytes = [System.IO.File]::ReadAllBytes($script:Signed)
        $bytes[[int]($bytes.Length / 2)] = $bytes[[int]($bytes.Length / 2)] -bxor 0xFF
        [System.IO.File]::WriteAllBytes($file, $bytes)
        { Assert-InstallerTrust -Path $file -Quiet } | Should -Throw -ExpectedMessage '*removed and nothing was staged*'
        Test-Path -LiteralPath $file | Should -BeFalse
    }
}

Describe 'The downloads' {
    It 'checks the file behind a .refresh side file by the real extension' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1') -Raw
        $text | Should -Match '-SignatureExtension \(\[System\.IO\.Path\]::GetExtension\(\$OutFile\)\)'
    }
    It 'pins the six Office Deployment Tool packagers to Microsoft' {
        foreach ($n in 'm365apps-x64', 'm365apps-x86', 'm365project-x64', 'm365project-x86', 'm365visio-x64', 'm365visio-x86') {
            $t = Get-Content -LiteralPath (Join-Path $script:Root "Packagers\package-$n.ps1") -Raw
            $t | Should -Match "-ExpectedSigner 'Microsoft Corporation' -RequireSigned"
            $t | Should -Match 'Assert-InstallerTrust -Path \$contentSetupExe'
        }
    }
    It 'checks both copies of the Office Deployment Tool in every Microsoft 365 packager' {
        foreach ($n in 'm365apps-x64', 'm365apps-x86', 'm365project-x64', 'm365project-x86', 'm365visio-x64', 'm365visio-x86') {
            $t = Get-Content -LiteralPath (Join-Path $script:Root "Packagers\package-$n.ps1") -Raw
            ([regex]::Matches($t, "Assert-InstallerTrust -Path")).Count | Should -BeGreaterOrEqual 3
        }
    }
    It 'does not retry a file that curl stopped at the size limit' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1') -Raw
        $text | Should -Match 'if \(\$exitCode -eq 63\)'
    }
    It 'limits the size, the speed and the redirect protocol of every curl download' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1') -Raw
        $text | Should -Match '--max-filesize'
        $text | Should -Match '--proto-redir'
        $text | Should -Match '--globoff'
    }
}

Describe 'Expand-ArchiveBounded' {
    It 'extracts a normal archive' {
        $zip = New-Zip 'good.zip' @{ 'a.txt' = 'one'; 'sub/b.txt' = 'two' }
        $dest = Join-Path $script:Work 'good'
        Expand-ArchiveBounded -Path $zip -DestinationPath $dest
        Get-Content -LiteralPath (Join-Path $dest 'sub\b.txt') | Should -Be 'two'
    }
    It 'refuses an entry that leaves the destination and writes nothing' {
        $zip = New-Zip 'slip.zip' @{ 'ok.txt' = 'x'; '../escape.txt' = 'y' }
        $dest = Join-Path $script:Work 'slip'
        { Expand-ArchiveBounded -Path $zip -DestinationPath $dest } | Should -Throw
        Test-Path -LiteralPath (Join-Path $script:Work 'escape.txt') | Should -BeFalse
        @(Get-ChildItem -LiteralPath $dest -Recurse -File -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
    It 'refuses a stream name and a rooted name' {
        foreach ($name in 'ok.txt:evil', 'C:\x.txt') {
            $zip = New-Zip ('n' + [guid]::NewGuid().ToString('N') + '.zip') @{ $name = 'y' }
            { Expand-ArchiveBounded -Path $zip -DestinationPath (Join-Path $script:Work 'bad') } | Should -Throw
        }
    }
    It 'refuses more entries than the limit' {
        $zip = New-Zip 'many.zip' @{ 'a' = '1'; 'b' = '2'; 'c' = '3' }
        { Expand-ArchiveBounded -Path $zip -DestinationPath (Join-Path $script:Work 'many') -MaxEntries 2 } | Should -Throw
    }
    It 'stops when the bytes produced pass the limit and removes what it wrote' {
        $zip = New-Zip 'big.zip' @{ 'big.txt' = ('A' * 100000) }
        $dest = Join-Path $script:Work 'big'
        { Expand-ArchiveBounded -Path $zip -DestinationPath $dest -MaxBytes 1000 } | Should -Throw
        @(Get-ChildItem -LiteralPath $dest -Recurse -File -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
    It 'writes nothing with -TestOnly' {
        $zip = New-Zip 'only.zip' @{ 'a.txt' = 'one' }
        $dest = Join-Path $script:Work 'only'
        Expand-ArchiveBounded -Path $zip -DestinationPath $dest -TestOnly
        @(Get-ChildItem -LiteralPath $dest -Recurse -File -ErrorAction SilentlyContinue).Count | Should -Be 0
    }
    It 'reads the new Sysinternals ZIP before it replaces the staged ZIP' {
        $t = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-sysinternals.ps1') -Raw
        $t.IndexOf('Expand-ArchiveBounded -Path $localZip') | Should -BeLessThan $t.IndexOf('Copy-Item -LiteralPath $localZip -Destination $stagedZip')
    }
    It 'is used by the four packagers and checked at stage time by Sysinternals' {
        foreach ($n in 'agentransack', 'beyondcompare5', 'paintdotnet', 'teamviewer') {
            $t = Get-Content -LiteralPath (Join-Path $script:Root "Packagers\package-$n.ps1") -Raw
            $t | Should -Match 'Expand-ArchiveBounded -Path'
            $t | Should -Not -Match 'Expand-Archive -LiteralPath'
        }
        (Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-sysinternals.ps1') -Raw) | Should -Match 'Expand-ArchiveBounded .* -TestOnly'
    }
}

Describe 'Invoke-BoundedProcess' {
    It 'stops a child that passes the time limit' {
        $r = Invoke-BoundedProcess -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 60') -TimeoutSec 3
        $r.TimedOut | Should -BeTrue
        $r.ExitCode | Should -Be -1
    }
    It 'gives a closed input to a child that reads it' {
        $r = Invoke-BoundedProcess -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList @('-NoProfile', '-Command', '([Console]::In.ReadToEnd() -replace ''[^\x20-\x7e]'', '''').Length') -TimeoutSec 60
        $r.TimedOut | Should -BeFalse
        $r.StdOut.Trim() | Should -Be '0'
    }
    It 'passes an argument with a quote as one argument' {
        $script1 = Join-Path $script:Work 'argcount.ps1'; Set-Content -LiteralPath $script1 -Value '$args.Count'
        $r = Invoke-BoundedProcess -FilePath (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') -ArgumentList @('-NoProfile', '-File', $script1, 'a "b" c', 'd') -TimeoutSec 60
        $r.StdOut.Trim() | Should -Be '2'
    }
}

Describe 'The staged-copy gate' {
    BeforeAll { $env:APP_PACKAGER_SEAL_ROOT = Join-Path $script:Work 'seals' }
    AfterAll { Remove-Item Env:\APP_PACKAGER_SEAL_ROOT -ErrorAction SilentlyContinue }

    It 'finds no problem in a folder that Initialize-Folder made under a new parent' {
        $parent = Join-Path $script:Work ('stage-' + [guid]::NewGuid().ToString('N'))
        $child = Join-Path $parent 'app\1.0'
        Initialize-Folder -Path $child
        Get-StageFolderTrustProblem -Folder $child | Should -BeNullOrEmpty
    }
    It 'keeps the inherited rights of a content source folder made with -NoProtect' {
        $parent = Join-Path $script:Work ('src-' + [guid]::NewGuid().ToString('N'))
        Initialize-Folder -Path (Join-Path $parent 'content') -NoProtect
        $inherits = -not (Get-Acl -LiteralPath $parent).AreAccessRulesProtected
        $inherits | Should -BeTrue
    }
    It 'reports a folder that Users can write to' {
        $folder = Join-Path $script:Work ('open-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory $folder | Out-Null
        & icacls.exe $folder /grant '*S-1-5-32-545:(OI)(CI)M' | Out-Null
        Get-StageFolderTrustProblem -Folder $folder | Should -Not -BeNullOrEmpty
    }
    It 'reports a folder that a single other account can write to' {
        $folder = Join-Path $script:Work ('acct-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory $folder | Out-Null
        & icacls.exe $folder /grant '*S-1-5-19:(OI)(CI)M' | Out-Null
        Get-StageFolderTrustProblem -Folder $folder | Should -Match 'S-1-5-19'
    }
    It 'checks the bytes that it is given and not the file on disk' {
        $folder = Join-Path $script:Work ('bytes-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory $folder | Out-Null
        & icacls.exe $folder /grant '*S-1-5-32-545:(OI)(CI)M' | Out-Null
        $manifest = Join-Path $folder 'stage-manifest.json'
        Set-Content -LiteralPath $manifest -Value '{"a":1}'
        $good = [System.IO.File]::ReadAllBytes($manifest)
        InModuleScope AppPackagerCommon -Parameters @{ M = $manifest; B = $good } { param($M, $B) Write-StageSeal -ManifestPath $M -Bytes $B }
        Set-Content -LiteralPath $manifest -Value '{"a":2}'
        { Assert-StageManifestTrusted -ManifestPath $manifest -Bytes $good -WarningAction SilentlyContinue } | Should -Not -Throw
        { Assert-StageManifestTrusted -ManifestPath $manifest -Bytes ([System.IO.File]::ReadAllBytes($manifest)) -WarningAction SilentlyContinue } | Should -Throw
    }
    It 'refuses a manifest in a writable folder with no seal, and accepts it after the seal' {
        $folder = Join-Path $script:Work ('seal-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory $folder | Out-Null
        & icacls.exe $folder /grant '*S-1-5-32-545:(OI)(CI)M' | Out-Null
        $manifest = Join-Path $folder 'stage-manifest.json'
        Set-Content -LiteralPath $manifest -Value '{"a":1}'
        { Assert-StageManifestTrusted -ManifestPath $manifest } | Should -Throw -ExpectedMessage '*Run the Stage phase again*'
        InModuleScope AppPackagerCommon -Parameters @{ M = $manifest } { param($M) Write-StageSeal -ManifestPath $M -Bytes ([System.IO.File]::ReadAllBytes($M)) }
        { Assert-StageManifestTrusted -ManifestPath $manifest -WarningAction SilentlyContinue } | Should -Not -Throw
        Add-Content -LiteralPath $manifest -Value ' '
        { Assert-StageManifestTrusted -ManifestPath $manifest -WarningAction SilentlyContinue } | Should -Throw
    }
}

Describe 'Generated scripts escape the vendor text' {
    It 'writes the vendor file name, the ARP key and the switches through ConvertTo-SingleQuotedContent' {
        foreach ($n in 'nvidia-geforce', 'nvidia-rtx-enterprise', 'openshot', 'beyondcompare5') {
            $t = Get-Content -LiteralPath (Join-Path $script:Root "Packagers\package-$n.ps1") -Raw
            $t | Should -Match 'ConvertTo-SingleQuotedContent'
            $t | Should -Not -Match "'\`$(installerName|installerFileName|arpKey)'"
        }
    }
    It 'escapes the typographic quotes so that they cannot end the literal' {
        $v = ConvertTo-SingleQuotedContent ('a' + [char]0x2019 + 'b; Write-Output pwned; ' + [char]0x2018)
        $block = [scriptblock]::Create("`$x = '$v'; `$x")
        (& $block) | Should -Be ('a' + [char]0x2019 + 'b; Write-Output pwned; ' + [char]0x2018)
    }
    It 'builds the update bootstrap with the language escape' {
        $t = Get-Content -LiteralPath (Join-Path $script:Root 'Lib\SuiteCommon\SuiteCommon.psm1') -Raw
        $t | Should -Match 'EscapeSingleQuotedStringContent'
        $t | Should -Not -Match 'Replace\("''", "''''"\)'
        $t | Should -Match 'System32\\WindowsPowerShell\\v1.0\\powershell.exe'
    }
}

Describe 'Safe XML' {
    It 'refuses a DTD' {
        $xml = '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>'
        { ConvertTo-SafeXml -Text $xml } | Should -Throw
    }
    It 'reads a normal document' {
        (ConvertTo-SafeXml -Text '<a><b>1</b></a>').a.b | Should -Be '1'
    }
    It 'is used by every MSIX manifest reader' {
        foreach ($f in 'Packagers\package-appinstaller.ps1', 'Packagers\package-ohmyposh.ps1', 'Packagers\package-powershell7msix.ps1', 'Packagers\package-slack.ps1', 'Packagers\package-teams-new.ps1') {
            (Get-Content -LiteralPath (Join-Path $script:Root $f) -Raw) | Should -Not -Match '\[xml\]\$\w+ = \$reader\.ReadToEnd\(\)'
        }
    }
}

Describe 'Invoke-SevenZipBounded' -Skip:(-not $script:SevenZipOk) {
    It 'does not wait for a password on an archive with an encrypted header' {
        $src = Join-Path $script:Work 'src.txt'; Set-Content -LiteralPath $src -Value 'data'
        $archive = Join-Path $script:Work 'enc.7z'
        & $script:SevenZip a -t7z '-pSecret' '-mhe=on' $archive $src | Out-Null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $code = Invoke-SevenZipBounded -SevenZipPath $script:SevenZip -ArgumentList @('l', $archive) -TimeoutSec 60
        $sw.Elapsed.TotalSeconds | Should -BeLessThan 30
        $code | Should -Not -Be 0
    }
    It 'extracts an entry whose name holds a space and a wildcard character by its list file' {
        $dir = Join-Path $script:Work 'ent'; New-Item -ItemType Directory $dir | Out-Null
        $one = Join-Path $dir 'a b.txt'; Set-Content -LiteralPath $one -Value 'one'
        Set-Content -LiteralPath (Join-Path $dir 'other.txt') -Value 'two'
        $archive = Join-Path $script:Work 'ent.7z'
        & $script:SevenZip a -t7z $archive (Join-Path $dir '*') | Out-Null
        $out = Join-Path $script:Work 'entout'
        $path = Expand-PayloadEntry -SevenZipPath $script:SevenZip -ArchivePath $archive -EntryName 'a b.txt' -OutputDir $out
        $path | Should -Not -BeNullOrEmpty
        @(Get-ChildItem -LiteralPath $out -File).Count | Should -Be 1
    }
    It 'returns nothing, and no unrelated newest file, for a missing entry' {
        $archive = Join-Path $script:Work 'ent.7z'
        if (-not (Test-Path -LiteralPath $archive)) { Set-ItResult -Skipped -Because 'archive not built'; return }
        $out = Join-Path $script:Work 'missing'
        Expand-PayloadEntry -SevenZipPath $script:SevenZip -ArchivePath $archive -EntryName 'nope.txt' -OutputDir $out | Should -BeNullOrEmpty
    }
}

Describe 'The packagers still load' {
    It 'keeps the 300 plus packagers in place for the smoke harness' {
        @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1').Count | Should -BeGreaterThan 300
    }
    It 'parses every changed packager' {
        $errors = foreach ($f in Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1') {
            $e = $null; $t = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$t, [ref]$e)
            if ($e) { $f.Name }
        }
        @($errors).Count | Should -Be 0
    }
}
