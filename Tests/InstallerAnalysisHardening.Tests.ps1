#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Q-277, port of the Installer Analysis hardening (installer-analysis PR 59 and the Q-269 and Q-270 helpers of this repository):
# one contract for the 7-Zip start (trust check, time limit, output limit, input closed, cancel state), one set of limits for
# zip entry text and XML, and a list file for the name of an entry. Nothing here needs a real 7-Zip: powershell.exe and mocks
# stand in for 7z.exe.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force
    Import-Module (Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psd1') -Force
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('iahard-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:Archive = Join-Path $script:Work 'setup file.exe'
    [System.IO.File]::WriteAllText($script:Archive, 'not a real archive')
    $script:PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:ModulePath = Join-Path $script:Root 'Lib\InstallerAnalysisCommon\InstallerAnalysisCommon.psm1'

    function New-TestZip {
        param([string]$Path, [hashtable]$Entry)
        if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
        $archive = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in $Entry.Keys) {
                $e = $archive.CreateEntry($name)
                $stream = $e.Open()
                try {
                    $value = $Entry[$name]
                    $bytes = if ($value -is [byte[]]) { $value } else { [System.Text.Encoding]::UTF8.GetBytes([string]$value) }
                    $stream.Write($bytes, 0, $bytes.Length)
                }
                finally { $stream.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }

    function Test-ProcessGone {
        param([int]$Id)
        $limit = [DateTime]::UtcNow.AddSeconds(15)
        while ([DateTime]::UtcNow -lt $limit) {
            if (-not (Get-Process -Id $Id -ErrorAction SilentlyContinue)) { return $true }
            Start-Sleep -Milliseconds 200
        }
        return $false
    }
}

AfterAll { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'Get-ZipEntryText limits the size of an entry' {
    It 'reads a small entry' {
        $zip = Join-Path $script:Work 'small.zip'
        New-TestZip -Path $zip -Entry @{ 'a.txt' = 'hello' }
        Get-ZipEntryText -Path $zip -EntryName 'a.txt' | Should -Be 'hello'
    }

    It 'does not read an entry that is longer than 1 MB' {
        $zip = Join-Path $script:Work 'big.zip'
        New-TestZip -Path $zip -Entry @{ 'big.txt' = [System.Text.Encoding]::ASCII.GetBytes('a' * (1048576 + 10)) }
        Get-ZipEntryText -Path $zip -EntryName 'big.txt' | Should -BeNullOrEmpty
    }

    It 'reads an entry of exactly 1 MB' {
        $zip = Join-Path $script:Work 'edge.zip'
        New-TestZip -Path $zip -Entry @{ 'edge.txt' = [System.Text.Encoding]::ASCII.GetBytes('b' * 1048576) }
        (Get-ZipEntryText -Path $zip -EntryName 'edge.txt').Length | Should -Be 1048576
    }

    It 'logs a warning when it refuses an entry' {
        Mock -ModuleName InstallerAnalysisCommon Write-Log {}
        $zip = Join-Path $script:Work 'big2.zip'
        New-TestZip -Path $zip -Entry @{ 'big.txt' = [System.Text.Encoding]::ASCII.GetBytes('a' * (1048576 + 10)) }
        $null = Get-ZipEntryText -Path $zip -EntryName 'big.txt'
        Should -Invoke -ModuleName InstallerAnalysisCommon Write-Log -ParameterFilter { $Level -eq 'WARN' -and $Message -like '*is longer than*' }
    }
}

Describe 'ConvertTo-IaSafeXml and the readers of package files' {
    It 'parses plain XML' {
        (ConvertTo-IaSafeXml -Text '<?xml version="1.0"?><package><metadata><id>Contoso.App</id></metadata></package>').package.metadata.id | Should -Be 'Contoso.App'
    }
    It 'refuses a DTD with an internal entity' {
        { ConvertTo-IaSafeXml -Text '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "bbbbbbbbbb">]><x>&a;</x>' } | Should -Throw
    }
    It 'refuses a DTD with an external entity' {
        { ConvertTo-IaSafeXml -Text '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY e SYSTEM "file:///C:/Windows/win.ini">]><x>&e;</x>' } | Should -Throw
    }
    It 'refuses a document that is longer than the limit' {
        { ConvertTo-IaSafeXml -Text ('<x>' + ('a' * 4200000) + '</x>') } | Should -Throw
    }
    It 'limits the characters that entities can add' {
        $text = Get-Content -LiteralPath $script:ModulePath -Raw
        $function = [regex]::Match($text, '(?s)function ConvertTo-IaSafeXml \{.*?\r?\n\}\r?\n').Value
        $function | Should -Match 'MaxCharactersFromEntities\s*=\s*1024'
    }
    It 'gives no metadata for a nuspec that holds a DTD, and reads one that does not' {
        $bad = Join-Path $script:Work 'bad.nupkg'
        $good = Join-Path $script:Work 'good.nupkg'
        $body = '<package><metadata><id>Contoso.App</id><version>1.2.3</version><title>Contoso</title></metadata></package>'
        New-TestZip -Path $bad -Entry @{ 'Contoso.App.nuspec' = ('<?xml version="1.0"?><!DOCTYPE package [<!ENTITY a "x">]>' + $body) }
        New-TestZip -Path $good -Entry @{ 'Contoso.App.nuspec' = ('<?xml version="1.0"?>' + $body) }
        Get-PackageMetadataFor -Path $bad -InstallerType 'NuGet' | Should -BeNullOrEmpty
        Get-PackageMetadataFor -Path $good -InstallerType 'NuGet' | Should -Not -BeNullOrEmpty
    }
    It 'has no [xml] cast of text in the module' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ModulePath, [ref]$null, [ref]$null)
        $casts = @($ast.FindAll({
                    param($n)
                    $n -is [System.Management.Automation.Language.ConvertExpressionAst] -and $n.Type.TypeName.Name -in 'xml', 'System.Xml.XmlDocument'
                }, $true))
        @($casts | ForEach-Object { 'line {0}' -f $_.Extent.StartLineNumber }) | Should -BeNullOrEmpty
    }
}

Describe 'Invoke-SevenZipBounded' {
    BeforeAll {
        # powershell.exe stands in for 7z.exe: the trust check has its own tests below.
        Mock -ModuleName InstallerAnalysisCommon Test-SevenZipTrust { [pscustomobject]@{ Trusted = $true; Reason = '' } }
    }

    It 'returns the exit code and keeps the output in the file' {
        $out = Join-Path $script:Work 'bounded-out.txt'
        $code = Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', 'Write-Output hello-bounded; exit 3') -StdOutFile $out -TimeoutSec 60
        $code | Should -Be 3
        (Get-Content -LiteralPath $out -Raw) | Should -Match 'hello-bounded'
    }

    It 'closes the input, so that a program that reads its input gets the end of it' {
        $out = Join-Path $script:Work 'bounded-in.txt'
        $code = Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', '$t = [Console]::In.ReadToEnd(); Write-Output ("length=" + $t.Length)') -StdOutFile $out -TimeoutSec 90
        $code | Should -Be 0
        # Windows PowerShell 5.1 can send the 3 bytes of a UTF-8 byte order mark when the console input is UTF-8.
        (Get-Content -LiteralPath $out -Raw) | Should -Match 'length=(0|3)'
    }

    It 'stops a run that passes the time limit, with its child process' {
        $pidFile = Join-Path $script:Work 'bounded-pids.txt'
        Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
        $childScript = '$c = Start-Process -FilePath "' + $script:PowerShellExe + '" -ArgumentList "-NoProfile","-Command","Start-Sleep -Seconds 300" -WindowStyle Hidden -PassThru; ' +
        'Set-Content -LiteralPath "' + $pidFile + '" -Value ([string]$PID + " " + [string]$c.Id); Start-Sleep -Seconds 300'
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        { Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', $childScript) -TimeoutSec 8 } | Should -Throw '*did not finish in 8 seconds*'
        $clock.Stop()
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 60
        $ids = @((Get-Content -LiteralPath $pidFile -Raw).Trim() -split '\s+')
        $ids.Count | Should -Be 2 -Because 'the run wrote the ids of itself and its child before the limit'
        foreach ($id in $ids) { Test-ProcessGone -Id ([int]$id) | Should -BeTrue -Because "process $id must be stopped" }
    }

    It 'stops a run that writes more output than the limit' {
        $out = Join-Path $script:Work 'bounded-limit.txt'
        { Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', '1..20000 | ForEach-Object { "x" * 100 }') -StdOutFile $out -MaxOutputBytes 5000 -TimeoutSec 90 } |
            Should -Throw '*wrote more than 5000 bytes*'
        (Get-Item -LiteralPath $out).Length | Should -BeLessOrEqual 5000
    }

    It 'stops a run that fills its error stream' {
        { Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', '1..20000 | ForEach-Object { [Console]::Error.WriteLine("e" * 100) }') -MaxOutputBytes 5000 -TimeoutSec 90 } |
            Should -Throw '*wrote more than 5000 bytes*'
    }

    It 'stops the process and returns -1 when Cancel is set' {
        $state = @{ Cancel = $true }
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $code = Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 300') -TimeoutSec 120 -State $state
        $clock.Stop()
        $code | Should -Be -1
        $state['SevenZipStopped'] | Should -BeTrue
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 60
    }

    It 'quotes an argument with a space, a trailing backslash or a quote as one argument' {
        InModuleScope InstallerAnalysisCommon { ConvertTo-IaNativeArgument -Value 'C:\folder with space\' } | Should -Be '"C:\folder with space\\"'
        InModuleScope InstallerAnalysisCommon { ConvertTo-IaNativeArgument -Value 'a"b' } | Should -Be '"a\"b"'
    }

    It 'passes an argument with a space and a quote to the program as one argument' {
        $out = Join-Path $script:Work 'bounded-args.txt'
        $echo = Join-Path $script:Work 'echo-args.ps1'
        Set-Content -LiteralPath $echo -Value 'foreach ($a in $args) { Write-Output ("[" + $a + "]") }' -Encoding ASCII
        $code = Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-File', $echo, 'one two', 'a"b', 'C:\dir with space\') -StdOutFile $out -TimeoutSec 60
        $code | Should -Be 0
        @(Get-Content -LiteralPath $out) | Should -Be @('[one two]', '[a"b]', '[C:\dir with space\]')
    }
}

Describe 'Every 7-Zip start goes through Invoke-SevenZipBounded' {
    It 'has no Start-Process and no Invoke-Expression in the module' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ModulePath, [ref]$null, [ref]$null)
        $starts = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in 'Start-Process', 'Invoke-Expression' }, $true))
        @($starts | ForEach-Object { 'line {0}' -f $_.Extent.StartLineNumber }) | Should -BeNullOrEmpty
    }

    It 'lists the payload with a time limit and a temp file that is removed' {
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded { 0 }
        $global:IaHardArchive = $script:Archive
        try {
            $null = Get-PayloadContents -Path $script:Archive -SevenZipPath $script:PowerShellExe
            Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 1 -Exactly -ParameterFilter { $TimeoutSec -eq 120 -and $ArgumentList[0] -eq 'l' -and $ArgumentList[1] -eq $global:IaHardArchive -and $StdOutFile }
        }
        finally { Remove-Variable -Name IaHardArchive -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'returns nothing and logs a warning when the listing is stopped' {
        Mock -ModuleName InstallerAnalysisCommon Write-Log {}
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded { throw '7-Zip did not finish in 120 seconds. It was stopped.' }
        Get-PayloadContents -Path $script:Archive -SevenZipPath $script:PowerShellExe | Should -BeNullOrEmpty
        Should -Invoke -ModuleName InstallerAnalysisCommon Write-Log -ParameterFilter { $Level -eq 'WARN' -and $Message -like '*stopped*' }
    }

    It 'gives the plain arguments to the runner, which quotes them' {
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded { 0 }
        $global:IaHardOut = Join-Path $script:Work 'plain out'
        try {
            $null = Expand-InstallerPayload -Path $script:Archive -OutputPath $global:IaHardOut -SevenZipPath $script:PowerShellExe
            Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 1 -Exactly -ParameterFilter { $ArgumentList -contains ('-o' + $global:IaHardOut) -and -not ($ArgumentList -match '"') }
        }
        finally { Remove-Variable -Name IaHardOut -Scope Global -ErrorAction SilentlyContinue }
    }
}

Describe 'Find-7ZipPath does not use the PATH and checks the file' {
    BeforeEach {
        InModuleScope InstallerAnalysisCommon { $script:SevenZipTrustCache.Clear() }
        $global:IaHardPf = Join-Path $script:Work ('pf-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path (Join-Path $global:IaHardPf '7-Zip') -Force | Out-Null
        Mock -ModuleName InstallerAnalysisCommon Get-SevenZipProgramFilesRoot { $global:IaHardPf }
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '24.08' } }
        Mock -ModuleName InstallerAnalysisCommon Write-Log {}
        $script:Elsewhere = Join-Path $script:Work ('elsewhere-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:Elsewhere -Force | Out-Null
    }
    AfterEach { Remove-Variable -Name IaHardPf -Scope Global -ErrorAction SilentlyContinue }

    It 'does not return a 7z.exe that is only on the PATH, even when its signature is valid' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        Set-Content -LiteralPath (Join-Path $script:Elsewhere '7z.exe') -Value 'fake'
        $oldPath = $env:PATH
        try {
            $env:PATH = $script:Elsewhere + ';' + $env:PATH
            Find-7ZipPath | Should -BeNullOrEmpty
        }
        finally { $env:PATH = $oldPath }
    }

    It 'does not call Get-Command' {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ModulePath, [ref]$null, [ref]$null)
        $function = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Find-7ZipPath' }, $true)
        @($function.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Get-Command' }, $true)).Count | Should -Be 0
    }

    It 'refuses an unsigned 7z.exe from a path of the options outside Program Files' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        $fake = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        Find-7ZipPath -PreferredPath $fake | Should -BeNullOrEmpty
    }

    It 'accepts a signed 7z.exe from a path of the options' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        $fake = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        Find-7ZipPath -PreferredPath $fake | Should -Be $fake
    }

    It 'refuses a file whose signature does not match, also in Program Files' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'HashMismatch' } }
        Set-Content -LiteralPath (Join-Path $global:IaHardPf '7-Zip\7z.exe') -Value 'fake'
        Find-7ZipPath | Should -BeNullOrEmpty
    }

    It 'accepts the unsigned 7z.exe of the Program Files install, the way the official 7-Zip ships' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        $installed = Join-Path $global:IaHardPf '7-Zip\7z.exe'
        Set-Content -LiteralPath $installed -Value 'fake'
        Find-7ZipPath | Should -Be $installed
    }

    It 'falls back to the Program Files install when the file of the options is refused' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        $installed = Join-Path $global:IaHardPf '7-Zip\7z.exe'
        Set-Content -LiteralPath $installed -Value 'fake'
        $fake = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        Find-7ZipPath -PreferredPath $fake | Should -Be $installed
    }

    It 'refuses a 7z.exe with a file version older than 19.0' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '9.20' } }
        $fake = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        Find-7ZipPath -PreferredPath $fake | Should -BeNullOrEmpty
    }

    It 'refuses a file that is not named 7z.exe' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        $fake = Join-Path $script:Elsewhere 'tool.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        Find-7ZipPath -PreferredPath $fake | Should -BeNullOrEmpty
    }

    It 'checks the signature once for an unchanged file' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        $fake = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $fake -Value 'fake'
        $null = Find-7ZipPath -PreferredPath $fake
        $null = Find-7ZipPath -PreferredPath $fake
        Should -Invoke -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature -Times 1 -Exactly
    }
}

Describe 'The trust check runs inside Invoke-SevenZipBounded and never throws on a version' {
    BeforeEach {
        InModuleScope InstallerAnalysisCommon { $script:SevenZipTrustCache.Clear() }
        Mock -ModuleName InstallerAnalysisCommon Get-SevenZipProgramFilesRoot { 'C:\NoSuchProgramFiles' }
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'Valid' } }
        Mock -ModuleName InstallerAnalysisCommon Write-Log {}
        $script:Elsewhere = Join-Path $script:Work ('trust-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:Elsewhere -Force | Out-Null
    }

    It 'refuses to start an unsigned 7z.exe outside Program Files that a caller passes' {
        Mock -ModuleName InstallerAnalysisCommon Get-AuthenticodeSignature { [pscustomobject]@{ Status = 'NotSigned' } }
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '24.08' } }
        $exe = Join-Path $script:Elsewhere '7z.exe'
        Copy-Item -LiteralPath $script:PowerShellExe -Destination $exe
        { Invoke-SevenZipBounded -SevenZipPath $exe -ArgumentList @('-NoProfile', '-Command', 'exit 0') -TimeoutSec 30 } | Should -Throw '*is not used*'
    }

    It 'refuses a program that is not named 7z.exe' {
        { Invoke-SevenZipBounded -SevenZipPath $script:PowerShellExe -ArgumentList @('-NoProfile', '-Command', 'exit 0') -TimeoutSec 30 } | Should -Throw '*is not used*'
    }

    It 'starts a signed 7z.exe' {
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = '24.08' } }
        $exe = Join-Path $script:Elsewhere '7z.exe'
        Copy-Item -LiteralPath $script:PowerShellExe -Destination $exe
        Invoke-SevenZipBounded -SevenZipPath $exe -ArgumentList @('-NoProfile', '-Command', 'exit 4') -TimeoutSec 60 | Should -Be 4
    }

    It 'handles the file version <Version> without a throw' -ForEach @(
        @{ Version = '23'; Trusted = $true }
        @{ Version = '23.01'; Trusted = $true }
        @{ Version = '18.05'; Trusted = $false }
        @{ Version = 'garbage'; Trusted = $false }
        @{ Version = ''; Trusted = $false }
        @{ Version = '99999999999.1'; Trusted = $false }
    ) {
        $global:IaHardVersion = $Version
        Mock -ModuleName InstallerAnalysisCommon Get-IaFileVersionInfo { [pscustomobject]@{ FileVersion = $global:IaHardVersion } }
        $exe = Join-Path $script:Elsewhere '7z.exe'
        Set-Content -LiteralPath $exe -Value 'fake'
        try {
            $found = Find-7ZipPath -PreferredPath $exe
            if ($Trusted) { $found | Should -Be $exe } else { $found | Should -BeNullOrEmpty }
        }
        finally { Remove-Variable -Name IaHardVersion -Scope Global -ErrorAction SilentlyContinue }
    }
}

Describe 'Expand-PayloadEntry passes the entry name in a list file' {
    BeforeAll {
        Mock -ModuleName InstallerAnalysisCommon Test-SevenZipTrust { [pscustomobject]@{ Trusted = $true; Reason = '' } }
    }
    BeforeEach {
        $script:Out = Join-Path $script:Work ('entry ' + [guid]::NewGuid().ToString('N'))
        $global:IaHardLists = New-Object System.Collections.ArrayList
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            $include = @($ArgumentList | Where-Object { $_ -like '-i@*' })
            foreach ($i in $include) { [void]$global:IaHardLists.Add((Get-Content -LiteralPath $i.Substring(3) -Raw)) }
            0
        }
    }
    AfterEach { Remove-Variable -Name IaHardLists -Scope Global -ErrorAction SilentlyContinue }

    It 'gives the name through -i@ with no -i! switch and removes the list file' {
        $null = Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'dir\my inner.msi' -OutputDir $script:Out
        $global:IaHardLists.Count | Should -Be 1
        $global:IaHardLists[0].Trim() | Should -Be 'dir\my inner.msi'
        Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 1 -Exactly -ParameterFilter { -not ($ArgumentList -like '-i!*') -and $ArgumentList -contains '-scsUTF-8' -and $ArgumentList -contains '-spd' }
        @(Get-ChildItem -LiteralPath ([System.IO.Path]::GetTempPath()) -Filter 'ia-entry-*.txt' -ErrorAction SilentlyContinue).Count | Should -Be 0
    }

    It 'does not start 7-Zip for a name with a double quote' {
        Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'a" -oC:\Windows\Temp\x "b' -OutputDir $script:Out | Should -BeNullOrEmpty
        Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 0 -Exactly
    }

    It 'does not start 7-Zip for a name with a control character' -ForEach @(
        @{ Name = "a`r`nb.msi" }, @{ Name = "a`tb.msi" }, @{ Name = "a$([char]0)b.msi" }
    ) {
        Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName $Name -OutputDir $script:Out | Should -BeNullOrEmpty
        Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 0 -Exactly
    }

    It 'leaves a name with a control character out of the list of Expand-InstallerEntries' {
        $null = Expand-InstallerEntries -Path $script:Archive -EntryName @('good.msi', "bad`nname.msi") -OutputPath $script:Out -SevenZipPath $script:PowerShellExe
        @($global:IaHardLists[0] -split "`r?`n" | Where-Object { $_ }) | Should -Be @('good.msi')
    }

    It 'removes the files that a stopped run added and keeps the files that were there' {
        New-Item -ItemType Directory -Path $script:Out -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:Out 'old.txt') -Value 'earlier'
        $global:IaHardStopOut = $script:Out
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            Set-Content -LiteralPath (Join-Path $global:IaHardStopOut 'inner.msi') -Value 'partial'
            throw '7-Zip did not finish in 600 seconds. It was stopped.'
        }
        try {
            Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'inner.msi' -OutputDir $script:Out | Should -BeNullOrEmpty
            @(Get-ChildItem -LiteralPath $script:Out | ForEach-Object { $_.Name }) | Should -Be @('old.txt')
        }
        finally { Remove-Variable -Name IaHardStopOut -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'removes a file that a stopped run overwrote' {
        New-Item -ItemType Directory -Path $script:Out -Force | Out-Null
        $target = Join-Path $script:Out 'inner.msi'
        Set-Content -LiteralPath $target -Value 'complete earlier copy'
        (Get-Item -LiteralPath $target).LastWriteTimeUtc = [datetime]'2020-01-01T00:00:00Z'
        $global:IaHardStopOut = $script:Out
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            Set-Content -LiteralPath (Join-Path $global:IaHardStopOut 'inner.msi') -Value 'trunc'
            throw '7-Zip did not finish in 600 seconds. It was stopped.'
        }
        try {
            Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'inner.msi' -OutputDir $script:Out | Should -BeNullOrEmpty
            Test-Path -LiteralPath $target | Should -BeFalse
        }
        finally { Remove-Variable -Name IaHardStopOut -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'removes the partial file of a cancelled extraction' {
        New-Item -ItemType Directory -Path $script:Out -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:Out 'old.txt') -Value 'earlier'
        $global:IaHardStopOut = $script:Out
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            Set-Content -LiteralPath (Join-Path $global:IaHardStopOut 'inner.msi') -Value 'partial'
            $State['SevenZipStopped'] = $true
            -1
        }
        try {
            Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'inner.msi' -OutputDir $script:Out -State @{ Cancel = $true } | Should -BeNullOrEmpty
            @(Get-ChildItem -LiteralPath $script:Out | ForEach-Object { $_.Name }) | Should -Be @('old.txt')
        }
        finally { Remove-Variable -Name IaHardStopOut -Scope Global -ErrorAction SilentlyContinue }
    }

    It 'gives no result for a cancelled listing, although the listing file holds a complete table' {
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            Set-Content -LiteralPath $StdOutFile -Encoding ASCII -Value @(
                '   Date      Time    Attr         Size   Compressed  Name'
                '------------------- ----- ------------ ------------  ------------------------'
                '2024-01-01 00:00:00 ....A         1234         1000  inner.msi'
                '------------------- ----- ------------ ------------  ------------------------')
            $State['SevenZipStopped'] = $true
            -1
        }
        Get-PayloadContents -Path $script:Archive -SevenZipPath $script:PowerShellExe -State @{ Cancel = $true } | Should -BeNullOrEmpty
    }

    It 'gives the items of the same listing when the run is not cancelled' {
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded {
            Set-Content -LiteralPath $StdOutFile -Encoding ASCII -Value @(
                '   Date      Time    Attr         Size   Compressed  Name'
                '------------------- ----- ------------ ------------  ------------------------'
                '2024-01-01 00:00:00 ....A         1234         1000  inner.msi'
                '------------------- ----- ------------ ------------  ------------------------')
            0
        }
        @(Get-PayloadContents -Path $script:Archive -SevenZipPath $script:PowerShellExe -State @{ Cancel = $false }).Name | Should -Be @('inner.msi')
    }

    It 'gives no result for a cancelled payload extraction' {
        Mock -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded { $State['SevenZipStopped'] = $true; -1 }
        Expand-InstallerPayload -Path $script:Archive -OutputPath $script:Out -SevenZipPath $script:PowerShellExe -State @{ Cancel = $true } | Should -BeNullOrEmpty
    }

    It 'passes the cancel state of the caller to 7-Zip' {
        $state = @{ Cancel = $false }
        $null = Expand-PayloadEntry -SevenZipPath $script:PowerShellExe -ArchivePath $script:Archive -EntryName 'inner.msi' -OutputDir $script:Out -State $state
        $null = Expand-InstallerEntries -Path $script:Archive -EntryName @('inner.msi') -OutputPath $script:Out -SevenZipPath $script:PowerShellExe -State $state
        Should -Invoke -ModuleName InstallerAnalysisCommon Invoke-SevenZipBounded -Times 2 -Exactly -ParameterFilter { $null -ne $State -and $State -is [hashtable] }
    }
}
