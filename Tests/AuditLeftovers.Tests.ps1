#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Q-277 part 2, the leftovers of audit batches 1 and 2: secrets off the command line, a check on scraped version text, time limits
# on patterns that read network text, locks for the shared folders, the protected TeamViewer token and a log that a second
# instance does not erase. The signature rule (M-10) and the https-only rule have their tests next to the code they test.

BeforeDiscovery {
    $script:HasCurlAtDiscovery = [bool](Get-Command curl.exe -CommandType Application -ErrorAction SilentlyContinue)
}

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking -Global
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('leftov-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:Launcher = Join-Path $script:Root 'start-apppackager.ps1'
    $script:HasCurl = [bool](Get-Command curl.exe -CommandType Application -ErrorAction SilentlyContinue)

    function Get-FunctionText {
        param([string]$Path, [string]$Name)
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true)
        if (-not $fn) { throw "$Path no longer defines $Name." }
        return $fn.Extent.Text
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
        $process = Start-Process -FilePath $script:PowerShellExe -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $script1, '-Path', $Path, '-Ready', $ready, '-Release', $release) -PassThru -WindowStyle Hidden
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
}

AfterAll { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }

Describe 'Split-CurlSecretArgument (B2-17)' {
    It 'leaves a list without a secret as it is' {
        $r = Split-CurlSecretArgument -Arguments @('-L', '-A', 'x', 'https://example.test/a')
        $r.ConfigText | Should -Be ''
        @($r.Arguments) | Should -Be @('-L', '-A', 'x', 'https://example.test/a')
    }

    It 'moves a bearer token out of the arguments and keeps the other headers' {
        $r = Split-CurlSecretArgument -Arguments @('-H', 'Authorization: Bearer tok123', '-H', 'X-GitHub-Api-Version: 2022-11-28', 'https://example.test/a')
        ($r.Arguments -join ' ') | Should -Not -Match 'tok123'
        @($r.Arguments) | Should -Be @('-K', '-', '-H', 'X-GitHub-Api-Version: 2022-11-28', 'https://example.test/a')
        $r.ConfigText | Should -Be ('header = "Authorization: Bearer tok123"' + "`n")
    }

    It 'moves <Name> out of the arguments' -ForEach @(
        @{ Name = 'an apiKey header'; In = @('-H', 'apiKey: k1', 'https://example.test/a'); Config = 'header = "apiKey: k1"' }
        @{ Name = 'a long form header'; In = @('--header', 'X-Api-Key: k2', 'https://example.test/a'); Config = 'header = "X-Api-Key: k2"' }
        @{ Name = 'a proxy token'; In = @('-H', 'Proxy-Authorization: Basic abc', 'https://example.test/a'); Config = 'header = "Proxy-Authorization: Basic abc"' }
        @{ Name = 'a user and password'; In = @('-u', 'name:pass', 'https://example.test/a'); Config = 'user = "name:pass"' }
        @{ Name = 'a bearer option'; In = @('--oauth2-bearer', 'tok9', 'https://example.test/a'); Config = 'oauth2-bearer = "tok9"' }
        @{ Name = 'a cookie value'; In = @('-b', 'sid=abc', 'https://example.test/a'); Config = 'cookie = "sid=abc"' }
    ) {
        $r = Split-CurlSecretArgument -Arguments $In
        $r.ConfigText.TrimEnd() | Should -Be $Config
        $r.Arguments[0] | Should -Be '-K'
        $r.Arguments[1] | Should -Be '-'
        $r.Arguments[-1] | Should -Be 'https://example.test/a'
        @($r.Arguments).Count | Should -Be 3
    }

    It 'keeps a cookie jar file as an argument' {
        $r = Split-CurlSecretArgument -Arguments @('-b', 'cookies.txt', 'https://example.test/a')
        $r.ConfigText | Should -Be ''
        @($r.Arguments) | Should -Contain 'cookies.txt'
    }

    It 'escapes a quote and a backslash in the value' {
        (Split-CurlSecretArgument -Arguments @('-u', 'a"b:c\d')).ConfigText.TrimEnd() | Should -Be 'user = "a\"b:c\\d"'
    }

    It 'refuses a value with a line break, which would start another config line' {
        { Split-CurlSecretArgument -Arguments @('-H', "Authorization: Bearer a`nurl = http://evil.test/") } | Should -Throw '*control character*'
    }
}

Describe 'A token reaches the server and not the command line (B2-17)' -Skip:(-not $script:HasCurlAtDiscovery) {
    It 'sends the Authorization header of Invoke-QueryCurl and leaves it out of the curl.exe command line (console input encoding with a byte order mark: <Bom>)' -ForEach @(@{ Bom = $false }, @{ Bom = $true }) {
        $savedInput = $null
        if ($Bom) {
            # A console with code page 65001 has an input encoding with a byte order mark: the config must still reach curl without it.
            try { $savedInput = [Console]::InputEncoding; [Console]::InputEncoding = [System.Text.Encoding]::UTF8 }
            catch {
                Set-ItResult -Skipped -Because ('The host has no console, so the input encoding with a byte order mark cannot be set ({0}).' -f $_.Exception.Message)
                return
            }
        }
        $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $listener.Start()
        $port = $listener.LocalEndpoint.Port
        $ps = [powershell]::Create()
        try {
            [void]$ps.AddScript({
                    param($Listener)
                    $client = $Listener.AcceptTcpClient()
                    $stream = $client.GetStream()
                    $buffer = New-Object byte[] 8192
                    $count = $stream.Read($buffer, 0, $buffer.Length)
                    $request = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $count)
                    $commandLines = @(Get-CimInstance -ClassName Win32_Process -Filter "Name='curl.exe'" | ForEach-Object { [string]$_.CommandLine })
                    $answer = [System.Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Length: 2`r`nConnection: close`r`n`r`nok")
                    $stream.Write($answer, 0, $answer.Length)
                    $stream.Flush()
                    $client.Close()
                    [pscustomobject]@{ Request = $request; CommandLine = $commandLines }
                }).AddArgument($listener)
            $async = $ps.BeginInvoke()
            $out = Invoke-QueryCurl --silent -H 'Authorization: Bearer SECRET-TOKEN-4711' -H ('apiKey: caf' + [char]0xE9) -H 'X-Test: visible' ('http://127.0.0.1:{0}/x' -f $port)
            $seen = $ps.EndInvoke($async)
            ($out -join '') | Should -Be 'ok'
            $seen.Request | Should -Match 'Authorization: Bearer SECRET-TOKEN-4711'
            $seen.Request | Should -Match 'X-Test: visible'
            # The config text goes out as UTF-8 on every host.
            $seen.Request | Should -Match ('apiKey: caf' + [char]0xE9)
            @($seen.CommandLine).Count | Should -BeGreaterThan 0
            ($seen.CommandLine -join "`n") | Should -Not -Match 'SECRET-TOKEN-4711'
        }
        finally {
            if ($savedInput) { try { [Console]::InputEncoding = $savedInput } catch { Write-Verbose 'The console input encoding was not restored.' } }
            $ps.Dispose()
            $listener.Stop()
        }
    }
}

Describe 'Invoke-CurlProtected runs curl in the PowerShell location' {
    It 'gives the process the current PowerShell folder as its working folder (<Name>)' -ForEach @(
        @{ Name = 'with a secret'; Arguments = @('-u', 'name:secret') }
        @{ Name = 'without a secret'; Arguments = @('--silent', 'x') }
    ) {
        $dir = Join-Path $script:Work ('wd-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        $fake = Join-Path $script:Work 'pwd.cmd'
        Set-Content -LiteralPath $fake -Encoding ASCII -Value @('@echo off', 'cd')
        $originalLocation = (Get-Location).ProviderPath
        $driveLocation = (Get-Location -PSDrive (Split-Path -Qualifier $script:Work).TrimEnd(':')).Path
        Set-Location -LiteralPath $dir
        try { $out = InModuleScope AppPackagerCommon -Parameters @{ Fake = $fake; Arguments = $Arguments } { param($Fake, $Arguments) Invoke-CurlProtected -CurlPath $Fake -Arguments $Arguments } }
        finally { Set-Location -LiteralPath $driveLocation; Set-Location -LiteralPath $originalLocation }
        ($out -join '').Trim() | Should -Be $dir
    }
}

Describe 'ConvertTo-CommandLineArgument quotes a value for a Windows command line' {
    It 'gives <Expected> for <Value>' -ForEach @(
        @{ Value = 'plain'; Expected = 'plain' }
        @{ Value = ''; Expected = '""' }
        @{ Value = 'a b'; Expected = '"a b"' }
        @{ Value = 'say "hi"'; Expected = '"say \"hi\""' }
        @{ Value = 'C:\dir with space\'; Expected = '"C:\dir with space\\"' }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ V = $Value; E = $Expected } { param($V, $E) ConvertTo-CommandLineArgument -Value $V | Should -BeExactly $E }
    }
}

Describe 'Assert-VersionText (B2-18)' {
    It 'returns <Text>' -ForEach @(
        @{ Text = '1.2.3' }
        @{ Text = '2024.1.0-rc.1' }
        @{ Text = '10.0.19045.5555' }
        @{ Text = '5.2.1+build_7' }
        @{ Text = 'nightly' }
    ) {
        Assert-VersionText -Version $Text | Should -Be $Text
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'a path separator'; Text = '1.2/../../x' }
        @{ Name = 'a backslash'; Text = '1.2\x' }
        @{ Name = 'two dots in a row'; Text = '1..2' }
        @{ Name = 'a space'; Text = '1.2 beta' }
        @{ Name = 'a quote'; Text = '1.2"3' }
        @{ Name = 'a line break'; Text = "1.2`n3" }
        @{ Name = 'a line break at the end'; Text = "1.2.3`n" }
        @{ Name = 'a leading dot'; Text = '.1.2' }
        @{ Name = 'an empty text'; Text = '' }
        @{ Name = 'a text over 64 characters'; Text = ('1.' + ('2' * 70)) }
    ) {
        { Assert-VersionText -Version $Text } | Should -Throw '*is not a plain version*'
    }

    It 'is applied to every tag_name that a packager turns into a version' {
        $missing = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1' | ForEach-Object {
                $name = $_.Name
                Get-Content -LiteralPath $_.FullName | Where-Object { $_ -match 'tag_name\s+-replace' -and $_ -notmatch 'Assert-VersionText' } | ForEach-Object { "${name}: $($_.Trim())" }
            })
        $missing | Should -BeNullOrEmpty
    }
}

Describe 'Patterns that read network text have a time limit (B2-16)' {
    It 'New-BoundedRegex stops a pattern that runs away' {
        $rx = New-BoundedRegex -Pattern '^(a+)+$' -TimeoutSeconds 0.5
        $text = ('a' * 45) + 'b'
        { $rx.IsMatch($text) } | Should -Throw '*timed out*'
    }

    It 'New-BoundedRegex matches like a normal regular expression' {
        (New-BoundedRegex -Pattern '(?<v>\d+\.\d+)' ).Match('x 1.25 y').Groups['v'].Value | Should -Be '1.25'
        (New-BoundedRegex -Pattern 'A.B' -Options Singleline, IgnoreCase).IsMatch("a`nb") | Should -BeTrue
    }

    It 'the Dell catalog pattern has a time limit' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'Packagers\package-dellcommandupdate.ps1') -Raw
        $text | Should -Not -Match "\[regex\]'\(\?s\)<SoftwareComponent"
        $text | Should -Match 'New-BoundedRegex -Pattern ''\(\?s\)<SoftwareComponent'
    }

    It 'a release pattern that runs away counts as no match' {
        $json = '[{"tag_name":"v1","draft":false,"prerelease":false,"published_at":"2026-01-01T00:00:00Z","body":"' + ('a' * 45) + 'b"}]'
        Mock -ModuleName AppPackagerCommon New-BoundedRegex { New-Object System.Text.RegularExpressions.Regex($Pattern, [System.Text.RegularExpressions.RegexOptions]::None, [TimeSpan]::FromMilliseconds(300)) }
        $result = Select-GitHubReleaseJson -Json $json -Pattern '"body":"(a+)+c'
        ($result | ConvertFrom-Json).tag_name | Should -Be 'v1'
    }
}

Describe 'Folder locks (B2-11)' {
    It 'a second run waits and then gives up with a message' {
        $folder = Join-Path $script:Work ('lock-' + [guid]::NewGuid().ToString('N'))
        $holder = Start-LockHolder -Path $folder
        try {
            { Enter-FolderLock -Path $folder -TimeoutSeconds 1 } | Should -Throw '*Another run is writing*'
        }
        finally { Stop-LockHolder -Holder $holder }
        $lock = Enter-FolderLock -Path $folder -TimeoutSeconds 5
        try { $lock.Held | Should -BeTrue } finally { Exit-FolderLock -Lock $lock }
    }

    It 'a relative path names the folder of the current location of the session' {
        New-Item -ItemType Directory -Path (Join-Path $script:Work 'rel') -Force | Out-Null
        # PowerShell 7 remembers one location per drive: restore the drive of the folder too, or a later Set-Location C: finds a deleted folder.
        $originalLocation = (Get-Location).ProviderPath
        $driveLocation = (Get-Location -PSDrive (Split-Path -Qualifier $script:Work).TrimEnd(':')).Path
        Set-Location -LiteralPath (Join-Path $script:Work 'rel')
        try { $lock = Enter-FolderLock -Path 'sub\folder' -TimeoutSeconds 2 }
        finally { Set-Location -LiteralPath $driveLocation; Set-Location -LiteralPath $originalLocation }
        try { $lock.Root | Should -Be ((Join-Path $script:Work 'rel\sub\folder') + '\') } finally { Exit-FolderLock -Lock $lock }
    }

    It 'the same thread can take the lock twice' {
        $folder = Join-Path $script:Work ('twice-' + [guid]::NewGuid().ToString('N'))
        $first = Enter-FolderLock -Path $folder -TimeoutSeconds 2
        $second = Enter-FolderLock -Path $folder -TimeoutSeconds 2
        Exit-FolderLock -Lock $second
        Exit-FolderLock -Lock $first
        $first.Held | Should -BeTrue
    }

    It 'two folders do not block each other' {
        $a = Enter-FolderLock -Path (Join-Path $script:Work 'a-lock') -TimeoutSeconds 2
        $b = Enter-FolderLock -Path (Join-Path $script:Work 'b-lock') -TimeoutSeconds 2
        Exit-FolderLock -Lock $b; Exit-FolderLock -Lock $a
        $a.Root | Should -Not -Be $b.Root
    }

    It 'Exit-FolderLock accepts $null' {
        { Exit-FolderLock -Lock $null } | Should -Not -Throw
    }

    It 'the cache download waits for a run that holds the cache file' {
        $cache = Join-Path $script:Work ('cache-' + [guid]::NewGuid().ToString('N') + '.bin')
        $holder = Start-LockHolder -Path $cache
        InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 1 }
        try {
            Mock -ModuleName AppPackagerCommon Invoke-DownloadWithRetry { }
            { InModuleScope AppPackagerCommon -Parameters @{ Cache = $cache } { param($Cache) Invoke-CachedDownloadToPath -Url 'https://example.test/a.bin' -OutFile $Cache -Quiet } } | Should -Throw '*Another run is writing*'
            Should -Invoke -ModuleName AppPackagerCommon Invoke-DownloadWithRetry -Times 0 -Exactly
        }
        finally {
            InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 600 }
            Stop-LockHolder -Holder $holder
        }
    }

    It 'Expand-ArchiveBounded waits for a run that writes the folder' {
        Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
        $zipPath = Join-Path $script:Work 'lock.zip'
        $archive = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
        $entry = $archive.CreateEntry('a.txt'); $writer = New-Object System.IO.StreamWriter($entry.Open()); $writer.Write('x'); $writer.Dispose(); $archive.Dispose()
        $dest = Join-Path $script:Work ('exp-' + [guid]::NewGuid().ToString('N'))
        $holder = Start-LockHolder -Path ($dest + '\')
        InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 1 }
        try { { Expand-ArchiveBounded -Path $zipPath -DestinationPath $dest } | Should -Throw '*Another run is writing*' }
        finally {
            InModuleScope AppPackagerCommon { $script:FolderLockTimeoutSec = 600 }
            Stop-LockHolder -Holder $holder
        }
        Expand-ArchiveBounded -Path $zipPath -DestinationPath $dest
        Test-Path -LiteralPath (Join-Path $dest 'a.txt') | Should -BeTrue
    }

    It '<File> deletes the shared folder only when it holds the lock' -ForEach @(
        @{ File = 'package-m365apps-x64.ps1' }, @{ File = 'package-m365apps-x86.ps1' }, @{ File = 'package-m365project-x64.ps1' }
        @{ File = 'package-m365project-x86.ps1' }, @{ File = 'package-m365visio-x64.ps1' }, @{ File = 'package-m365visio-x86.ps1' }
    ) {
        (Get-FunctionText -Path (Join-Path $script:Root ('Packagers\' + $File)) -Name 'Get-M365VersionFromCdn') | Should -Match '\$tempDir -and \$cdnLock\) \{ Remove-Item'
    }

    It '<File> takes the lock of its shared folder and gives it back' -ForEach @(
        @{ File = 'package-m365apps-x64.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-m365apps-x86.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-m365project-x64.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-m365project-x86.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-m365visio-x64.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-m365visio-x86.ps1'; Function = 'Get-M365VersionFromCdn' }
        @{ File = 'package-dellcommandupdate.ps1'; Function = 'Get-LatestDellCommandUpdateRelease' }
    ) {
        $text = Get-FunctionText -Path (Join-Path $script:Root ('Packagers\' + $File)) -Name $Function
        $text | Should -Match 'Enter-FolderLock'
        $text | Should -Match 'Exit-FolderLock'
        # The lock is taken before the folder is used and given back in a finally block.
        $text.IndexOf('Enter-FolderLock') | Should -BeLessThan $text.IndexOf('Exit-FolderLock')
        $text | Should -Match '(?s)finally\s*\{.*Exit-FolderLock'
    }
}

Describe 'The log of a second instance is not erased' {
    AfterEach { Initialize-Logging -LogPath '' }

    It 'attaches to a log that has text' {
        $log = Join-Path $script:Work 'first.log'
        Set-Content -LiteralPath $log -Value 'line of the first instance' -Encoding UTF8
        Initialize-AppPackagerLogging -LogPath $log
        Write-Log 'line of the second instance' -Quiet
        $text = Get-Content -LiteralPath $log -Raw
        $text | Should -Match 'line of the first instance'
        $text | Should -Match 'line of the second instance'
    }

    It 'starts a new log with a header when the file does not exist' {
        $log = Join-Path $script:Work 'sub\new.log'
        Initialize-AppPackagerLogging -LogPath $log
        (Get-Content -LiteralPath $log -Raw) | Should -Match 'Log initialized'
    }

    It 'starts over when the file is empty' {
        $log = Join-Path $script:Work 'empty.log'
        New-Item -ItemType File -Path $log | Out-Null
        Initialize-AppPackagerLogging -LogPath $log
        (Get-Content -LiteralPath $log -Raw) | Should -Match 'Log initialized'
    }

    It 'starts over when the file is old, so a log with a fixed name does not grow without end' {
        $log = Join-Path $script:Work 'old.log'
        Set-Content -LiteralPath $log -Value 'line of an earlier run' -Encoding UTF8
        (Get-Item -LiteralPath $log).LastWriteTime = (Get-Date).AddDays(-1)
        Initialize-AppPackagerLogging -LogPath $log
        $text = Get-Content -LiteralPath $log -Raw
        $text | Should -Not -Match 'line of an earlier run'
        $text | Should -Match 'Log initialized'
    }

    It 'the batch start of the app uses it' {
        (Get-Content -LiteralPath $script:Launcher -Raw) | Should -Match 'if \(\$LogPath\) \{ Initialize-AppPackagerLogging -LogPath \$LogPath \}'
    }
}

Describe 'The TeamViewer API token is protected for the current user (B3P-16)' {
    BeforeAll {
        foreach ($name in 'Read-TvHostConfig', 'Save-TvHostConfig', 'ConvertTo-TvHostConfigFileObject', 'New-PackagerRunEnvironment') {
            . ([scriptblock]::Create((Get-FunctionText -Path $script:Launcher -Name $name)))
        }
        $script:TvPath = Join-Path $script:Work 'teamviewer-host-config.json'
        function Get-TvHostConfigPath { $script:TvPath }
    }
    BeforeEach {
        Remove-Item -LiteralPath $script:TvPath -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath ($script:TvPath + '.bak') -Force -ErrorAction SilentlyContinue
    }

    It 'writes the token as protected text and not as plain text' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg1'; AssignmentOptions = '--reassign'; RemoveDesktopShortcut = $true })
        $raw = Get-Content -LiteralPath $script:TvPath -Raw
        $raw | Should -Not -Match 'plain-secret-77'
        $raw | Should -Match '"ApiTokenProtected":\s*"[0-9a-f]{40,}'
        $raw | Should -Not -Match '"ApiToken"'
        $raw | Should -Match '"CustomConfigId":\s*"cfg1"'
    }

    It 'reads the protected token back' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = ''; AssignmentOptions = ''; RemoveDesktopShortcut = $false })
        $config = Read-TvHostConfig
        $config.ApiToken | Should -Be 'plain-secret-77'
        $config.RemoveDesktopShortcut | Should -BeFalse
    }

    It 'migrates a plain token of an earlier version when it reads the file' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg2", "AssignmentOptions": "", "RemoveDesktopShortcut": true }' -Encoding UTF8
        $config = Read-TvHostConfig
        $config.ApiToken | Should -Be 'plain-secret-77'
        $config.CustomConfigId | Should -Be 'cfg2'
        $raw = Get-Content -LiteralPath $script:TvPath -Raw
        $raw | Should -Not -Match 'plain-secret-77'
        $raw | Should -Match 'ApiTokenProtected'
        (Read-TvHostConfig).ApiToken | Should -Be 'plain-secret-77'
    }

    It 'gives an empty token for protected text that this user cannot read' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiTokenProtected": "0123abcd", "CustomConfigId": "cfg3" }' -Encoding UTF8
        $config = Read-TvHostConfig
        $config.ApiToken | Should -Be ''
        $config.CustomConfigId | Should -Be 'cfg3'
    }

    It 'writes no file text for an empty token' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = ''; CustomConfigId = 'c'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        (Get-Content -LiteralPath $script:TvPath -Raw) | Should -Match '"ApiTokenProtected":\s*""'
        (Read-TvHostConfig).ApiToken | Should -Be ''
    }

    It 'protects the token in the copy that a stage run reads' {
        $folder = Join-Path $script:Work 'runcopy'
        $json = ([ordered]@{ Preferences = [ordered]@{}; Files = [ordered]@{ 'teamviewer-host-config.json' = [pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg4' } } } | ConvertTo-Json -Depth 6 -Compress)
        $run = New-PackagerRunEnvironment -RunOptionsJson $json -Folder $folder
        $copy = Get-Content -LiteralPath (Join-Path $folder 'teamviewer-host-config.json') -Raw
        $copy | Should -Not -Match 'plain-secret-77'
        $copy | Should -Match 'ApiTokenProtected'
        $run.Json | Should -Not -Match 'plain-secret-77'
    }

    It 'keeps a protected token that this user cannot read when a save holds an empty token' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiTokenProtected": "0123abcd", "CustomConfigId": "x" }' -Encoding UTF8
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = ''; CustomConfigId = 'y'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        (Get-Content -LiteralPath $script:TvPath -Raw) | Should -Match '"ApiTokenProtected":\s*"0123abcd"'
        (Get-Content -LiteralPath $script:TvPath -Raw) | Should -Match '"CustomConfigId":\s*"y"'
    }

    It 'clears a token that this user can read when a save holds an empty token' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = ''; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = ''; CustomConfigId = ''; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        (Read-TvHostConfig).ApiToken | Should -Be ''
    }

    It 'the packager reads the protected token' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg5'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        $script:ConfigFile = $script:TvPath
        function Write-Log { param($Message, $Level, [switch]$Quiet) }
        . ([scriptblock]::Create((Get-FunctionText -Path (Join-Path $script:Root 'Packagers\package-teamviewerhost.ps1') -Name 'Read-TeamViewerHostConfig')))
        $ConfigFile = $script:TvPath
        $config = Read-TeamViewerHostConfig
        $config.ApiToken | Should -Be 'plain-secret-77'
        $config.CustomConfigId | Should -Be 'cfg5'
    }

    # Q-292: the swap of the atomic save keeps the old file as <name>.bak. A file with the plain token must not stay there.
    It 'keeps no copy with the plain token when it protects a token of an earlier version' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg2", "AssignmentOptions": "", "RemoveDesktopShortcut": true }' -Encoding UTF8
        (Read-TvHostConfig).ApiToken | Should -Be 'plain-secret-77'
        $left = @(Get-ChildItem -LiteralPath $script:Work -Filter 'teamviewer-host-config.json*' -File | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match 'plain-secret-77' })
        $left.Count | Should -Be 0
        (Test-Path -LiteralPath ($script:TvPath + '.bak')) | Should -BeFalse
        (Read-TvHostConfig).ApiToken | Should -Be 'plain-secret-77'
    }

    It 'keeps no copy with the plain token when a save replaces a file of an earlier version' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg2" }' -Encoding UTF8
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'other-secret-88'; CustomConfigId = 'cfg6'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        $left = @(Get-ChildItem -LiteralPath $script:Work -Filter 'teamviewer-host-config.json*' -File | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match 'plain-secret-77|other-secret-88' })
        $left.Count | Should -Be 0
        (Read-TvHostConfig).ApiToken | Should -Be 'other-secret-88'
    }

    It 'deletes a copy with the plain token that an earlier save left' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg7'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        Set-Content -LiteralPath ($script:TvPath + '.bak') -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg7" }' -Encoding UTF8
        (Read-TvHostConfig).ApiToken | Should -Be 'plain-secret-77'
        (Test-Path -LiteralPath ($script:TvPath + '.bak')) | Should -BeFalse
    }

    It 'deletes a cut copy that holds the plain token' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg7'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        Set-Content -LiteralPath ($script:TvPath + '.bak') -Value '{ "ApiToken": "plain-secret-77", "Custom' -Encoding UTF8
        $null = Read-TvHostConfig
        (Test-Path -LiteralPath ($script:TvPath + '.bak')) | Should -BeFalse
    }

    It 'keeps the last good copy when it holds no plain token' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'first'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'second'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        $null = Read-TvHostConfig
        $backup = Get-Content -LiteralPath ($script:TvPath + '.bak') -Raw
        $backup | Should -Match '"CustomConfigId":\s*"first"'
        $backup | Should -Not -Match 'plain-secret-77'
    }

    It 'the packager protects a plain token of an earlier version and keeps no copy of it' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg8", "AssignmentOptions": "--reassign", "RemoveDesktopShortcut": false }' -Encoding UTF8
        function Write-Log { param($Message, $Level, [switch]$Quiet) }
        . ([scriptblock]::Create((Get-FunctionText -Path (Join-Path $script:Root 'Packagers\package-teamviewerhost.ps1') -Name 'Read-TeamViewerHostConfig')))
        $ConfigFile = $script:TvPath
        $config = Read-TeamViewerHostConfig
        $config.ApiToken | Should -Be 'plain-secret-77'
        $config.CustomConfigId | Should -Be 'cfg8'
        $config.AssignmentOptions | Should -Be '--reassign'
        $config.RemoveDesktopShortcut | Should -BeFalse
        $raw = Get-Content -LiteralPath $script:TvPath -Raw
        $raw | Should -Not -Match 'plain-secret-77'
        $raw | Should -Not -Match '"ApiToken"'
        $raw | Should -Match '"ApiTokenProtected":\s*"[0-9a-f]{40,}'
        $left = @(Get-ChildItem -LiteralPath $script:Work -Filter 'teamviewer-host-config.json*' -File | Where-Object { [System.IO.File]::ReadAllText($_.FullName) -match 'plain-secret-77' })
        $left.Count | Should -Be 0
        (Read-TvHostConfig).ApiToken | Should -Be 'plain-secret-77'
        (Read-TeamViewerHostConfig).ApiToken | Should -Be 'plain-secret-77'
    }

    It 'the packager deletes a copy with the plain token that an earlier save left' {
        Save-TvHostConfig -Config ([pscustomobject]@{ ApiToken = 'plain-secret-77'; CustomConfigId = 'cfg9'; AssignmentOptions = ''; RemoveDesktopShortcut = $true })
        Set-Content -LiteralPath ($script:TvPath + '.bak') -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg9" }' -Encoding UTF8
        function Write-Log { param($Message, $Level, [switch]$Quiet) }
        . ([scriptblock]::Create((Get-FunctionText -Path (Join-Path $script:Root 'Packagers\package-teamviewerhost.ps1') -Name 'Read-TeamViewerHostConfig')))
        $ConfigFile = $script:TvPath
        (Read-TeamViewerHostConfig).ApiToken | Should -Be 'plain-secret-77'
        (Test-Path -LiteralPath ($script:TvPath + '.bak')) | Should -BeFalse
    }

    It 'the packager still reads a plain token when the file cannot be written' {
        Set-Content -LiteralPath $script:TvPath -Value '{ "ApiToken": "plain-secret-77", "CustomConfigId": "cfg10" }' -Encoding UTF8
        function Write-Log { param($Message, $Level, [switch]$Quiet) }
        . ([scriptblock]::Create((Get-FunctionText -Path (Join-Path $script:Root 'Packagers\package-teamviewerhost.ps1') -Name 'Read-TeamViewerHostConfig')))
        $ConfigFile = $script:TvPath
        Mock Protect-JsonFilePlainSecret { throw 'The file is read-only.' }
        $config = Read-TeamViewerHostConfig
        $config.ApiToken | Should -Be 'plain-secret-77'
        $config.CustomConfigId | Should -Be 'cfg10'
    }

    It 'an atomic write with NoBackup keeps no copy of the old file' {
        $file = Join-Path $script:Work 'nobackup.json'
        Write-TextFileAtomic -Path $file -Text 'one'
        Write-TextFileAtomic -Path $file -Text 'two' -NoBackup
        (Test-Path -LiteralPath ($file + '.bak')) | Should -BeFalse
        [System.IO.File]::ReadAllText($file) | Should -Be 'two'
        Write-TextFileAtomic -Path $file -Text 'three'
        [System.IO.File]::ReadAllText($file + '.bak') | Should -Be 'two'
    }

    It 'finds a plain value in a property of an object, and in a cut file' {
        $file = Join-Path $script:Work 'nested.json'
        Set-Content -LiteralPath $file -Value '{ "Vulnerability": { "NvdApiKey": "k1", "Other": "" }, "Name": "x" }' -Encoding UTF8
        Test-JsonFilePlainSecret -Path $file -Property 'Vulnerability.NvdApiKey' | Should -BeTrue
        Test-JsonFilePlainSecret -Path $file -Property 'Vulnerability.Other' | Should -BeFalse
        Test-JsonFilePlainSecret -Path $file -Property 'Vulnerability.Missing', 'Name.NvdApiKey', 'NvdApiKey' | Should -BeFalse
        Set-Content -LiteralPath $file -Value '{ "Vulnerability": { "NvdApiKey": "k1", "Oth' -Encoding UTF8
        Test-JsonFilePlainSecret -Path $file -Property 'Vulnerability.NvdApiKey' | Should -BeTrue
        Set-Content -LiteralPath $file -Value '{ "Vulnerability": { "NvdApiKey": "", "Oth' -Encoding UTF8
        Test-JsonFilePlainSecret -Path $file -Property 'Vulnerability.NvdApiKey' | Should -BeFalse
    }

    It 'the tip of the field names DPAPI' {
        (Get-Content -LiteralPath $script:Launcher -Raw) | Should -Match "Id = 'tv\.token'[^\r\n]*DPAPI"
    }
}
