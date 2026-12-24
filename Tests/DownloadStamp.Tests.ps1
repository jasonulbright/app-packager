#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The stamp of a file on a server (Get-RemoteFileStamp) and the time limits of a download (Invoke-DownloadWithRetry).

.DESCRIPTION
    Windows PowerShell 5.1 and PowerShell 7. The server is a listener on the loopback address of this computer in a second
    runspace: no host name, no vendor and no site is used. The cases that need a time limit use a server that never answers,
    so the limits are the only reason that the call ends.
#>

BeforeAll {
    function Get-WebRequestText {
        param([string]$Uri)
        $c = (Invoke-WebRequest -Uri $Uri -UseBasicParsing).Content
        if ($c -is [byte[]]) { return [System.Text.Encoding]::UTF8.GetString($c) }
        return [string]$c
    }
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking
    # The local test listener speaks plain http; the https-only rule of ConvertTo-SafeCurlUrl has its own tests.
    Mock -ModuleName AppPackagerCommon ConvertTo-SafeCurlUrl { param($Url) $Url.Trim() }

    function script:Start-TestServer {
        param([scriptblock]$Handler)
        # A port is taken by starting the listener on it, and a taken port is tried again with another number, so that two
        # runs at the same time cannot choose the same port between the choice and the start.
        $listener = $null; $port = 0
        for ($try = 1; $try -le 50 -and -not $listener; $try++) {
            $port = Get-Random -Minimum 20000 -Maximum 60000
            $candidate = New-Object System.Net.HttpListener
            $candidate.Prefixes.Add("http://127.0.0.1:$port/")
            try { $candidate.Start(); $listener = $candidate } catch { $candidate.Close() }
        }
        if (-not $listener) { throw 'No free port for the test server.' }
        $ps = [powershell]::Create()
        # The handler is passed as text and made again in the runspace of the server. A script block of the test run that is
        # called on another thread uses the session state of the test run at the same time as the test, which corrupts it.
        [void]$ps.AddScript({ param($listener, $handlerText)
            $handler = [scriptblock]::Create($handlerText)
            while ($listener.IsListening) {
                try { $ctx = $listener.GetContext() } catch { break }
                try { & $handler $ctx } catch { try { $ctx.Response.Abort() } catch { $null = $_ } }
            }
        }).AddArgument($listener).AddArgument($Handler.ToString())
        $async = $ps.BeginInvoke()
        [pscustomobject]@{ Listener = $listener; Shell = $ps; Async = $async; Base = "http://127.0.0.1:$port" }
    }

    function script:Stop-TestServer {
        param($Server)
        try { $Server.Listener.Abort() } catch { $null = $_ }
        try { $Server.Shell.Stop() } catch { $null = $_ }
        try { $Server.Shell.Dispose() } catch { $null = $_ }
    }

    $script:Fast = Start-TestServer -Handler {
        param($ctx)
        $req = $ctx.Request; $res = $ctx.Response
        switch ($req.Url.AbsolutePath) {
            '/full' { $res.AddHeader('ETag', '"abc123"'); $res.AddHeader('Last-Modified', 'Sat, 05 Dec 2026 10:00:00 GMT'); $res.ContentLength64 = 4096 }
            '/lengthonly' { $res.ContentLength64 = 4096 }
            '/noetag' { $res.AddHeader('Last-Modified', 'Sat, 05 Dec 2026 10:00:00 GMT'); $res.ContentLength64 = 12 }
            '/redirect' { $res.StatusCode = 302; $res.AddHeader('Location', '/full') }
            '/loop' { $res.StatusCode = 302; $res.AddHeader('Location', '/loop') }
            # The server names the Accept-Encoding of the request in the entity tag, so that the test sees what was sent.
            '/echo' { $res.AddHeader('ETag', '"' + [string]$req.Headers['Accept-Encoding'] + '"'); $res.ContentLength64 = 7 }
            # The server gives the User-Agent of the request back, in the entity tag of a HEAD and in the body of a GET.
            '/ua' {
                $ua = [string]$req.UserAgent
                $res.AddHeader('ETag', '"' + $ua + '"')
                $bytes = [Text.Encoding]::ASCII.GetBytes($ua); $res.ContentLength64 = $bytes.Length
                if ($req.HttpMethod -ne 'HEAD') { $res.OutputStream.Write($bytes, 0, $bytes.Length) }
            }
            # A server that drops the connection without an answer.
            '/abort' { $res.Abort(); return }
            # A server that compresses when the client offers it: the answer then has no content-length.
            '/gzipprefer' {
                if ([string]$req.Headers['Accept-Encoding'] -match 'gzip') { $res.AddHeader('Content-Encoding', 'gzip'); $res.AddHeader('ETag', '"z"') }
                else { $res.AddHeader('ETag', '"plain"'); $res.ContentLength64 = 4096 }
            }
            '/file' { $bytes = [Text.Encoding]::ASCII.GetBytes('0123456789'); $res.ContentLength64 = $bytes.Length; if ($req.HttpMethod -ne 'HEAD') { $res.OutputStream.Write($bytes, 0, $bytes.Length) } }
            default { $res.StatusCode = 404 }
        }
        $res.Close()
    }
    # A server that sends 12 bytes in 12 seconds: the transfer is slow and never stops.
    $script:Trickle = Start-TestServer -Handler {
        param($ctx)
        $res = $ctx.Response; $res.ContentLength64 = 12
        for ($i = 0; $i -lt 12; $i++) { $res.OutputStream.WriteByte(65); $res.OutputStream.Flush(); Start-Sleep -Seconds 1 }
        $res.Close()
    }
    # A server that takes the request and never answers.
    $script:Stall = Start-TestServer -Handler { param($ctx) Start-Sleep -Seconds 40 }
    # A second pair for the tests of the fallback: the first pair is busy until its answer ends.
    $script:Trickle2 = Start-TestServer -Handler {
        param($ctx)
        $res = $ctx.Response; $res.ContentLength64 = 40
        for ($i = 0; $i -lt 40; $i++) { $res.OutputStream.WriteByte(65); $res.OutputStream.Flush(); Start-Sleep -Seconds 1 }
        $res.Close()
    }
    $script:Stall2 = Start-TestServer -Handler { param($ctx) Start-Sleep -Seconds 40 }
}

AfterAll {
    if ($script:Fast) { Stop-TestServer -Server $script:Fast }
    if ($script:Stall) { Stop-TestServer -Server $script:Stall }
    if ($script:Trickle) { Stop-TestServer -Server $script:Trickle }
    if ($script:Trickle2) { Stop-TestServer -Server $script:Trickle2 }
    if ($script:Stall2) { Stop-TestServer -Server $script:Stall2 }
}

Describe 'Get-RemoteFileStamp' {
    It 'names the size, the entity tag and the change time of the file' {
        $stamp = Get-RemoteFileStamp -Url "$($script:Fast.Base)/full"
        $stamp | Should -Match '^content-length=4096\|'
        $stamp | Should -Match '\|etag="abc123"'
        $stamp | Should -Match '\|last-modified=Sat, 05 Dec 2026 10:00:00 GMT$'
    }

    It 'gives the same stamp again for the same file' {
        (Get-RemoteFileStamp -Url "$($script:Fast.Base)/full") | Should -Be (Get-RemoteFileStamp -Url "$($script:Fast.Base)/full")
    }

    It 'follows a redirect and names the file that it ends at' {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/redirect" | Should -Be (Get-RemoteFileStamp -Url "$($script:Fast.Base)/full")
    }

    It 'gives an empty text when only the size is known' {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/lengthonly" | Should -BeExactly ''
    }

    It 'keeps the size and the change time when the entity tag is missing' {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/noetag" | Should -Match '^content-length=12\|last-modified='
    }

    It 'gives an empty text when the server answers with an error: <Path>' -ForEach @(
        @{ Path = '/missing' }, @{ Path = '/loop' }
    ) {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)$Path" | Should -BeExactly ''
    }

    It 'gives an empty text for an address that is no web address' {
        $ftp = Get-RemoteFileStamp -Url 'ftp://example.com/file'
        $bad = Get-RemoteFileStamp -Url 'not a url'
        [string]$ftp | Should -BeExactly ''
        [string]$bad | Should -BeExactly ''
    }

    It 'gives an empty text for a server that does not answer, inside the time limit' {
        # A second process of the same host runs the call, so the wait of the call cannot disturb the test run.
        $exe = (Get-Process -Id $PID).Path
        $module = Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1'
        $url = "$($script:Stall.Base)/x"
        $started = Get-Date
        $out = & $exe -NoProfile -NonInteractive -Command "Import-Module '$module' -DisableNameChecking; 'STAMP[' + (Get-RemoteFileStamp -Url '$url' -TimeoutSec 2) + ']'"
        $elapsed = ((Get-Date) - $started).TotalSeconds
        ($out -join '') | Should -Match 'STAMP\[\]$'
        $elapsed | Should -BeLessThan 30
    }
}

Describe 'Get-RemoteFileStamp, answer with no compression' {
    # These cases use the listener, not a mock: the header that the host really sends is the point. PowerShell 7 offers
    # gzip, deflate and br by default, and Invoke-WebRequest -Headers did not replace that list.
    It 'sends identity as the only accepted encoding' {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/echo" | Should -Be 'content-length=7|etag="identity"'
    }

    It 'sends the same User-Agent text as Invoke-WebRequest of this host' {
        # Windows PowerShell 5.1: Mozilla/5.0 (Windows NT; Windows NT 10.0; en-US) WindowsPowerShell/5.1.x
        # PowerShell 7:          Mozilla/5.0 (Windows NT 10.0; Microsoft Windows 10.0.x; en-US) PowerShell/7.x
        $webRequestText = (Get-WebRequestText -Uri "$($script:Fast.Base)/ua")
        $expected = InModuleScope AppPackagerCommon { Get-AppPackagerUserAgent }
        $expected | Should -BeExactly $webRequestText
        $product = if ($PSVersionTable.PSEdition -eq 'Core') { ' PowerShell/' } else { ' WindowsPowerShell/' }
        $expected | Should -BeLike "*$product*"
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/ua" | Should -Be ('content-length={0}|etag="{1}"' -f $expected.Length, $expected)
    }

    It 'gives the stamp of a server that compresses when the client offers it' {
        Get-RemoteFileStamp -Url "$($script:Fast.Base)/gzipprefer" | Should -Be 'content-length=4096|etag="plain"'
    }
}

Describe 'The bounded download, request and failure text' {
    It 'sends the same User-Agent text as Invoke-WebRequest of this host in the bounded download' {
        $out = Join-Path $TestDrive 'ua.bin'
        $expected = InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/ua"; Out = $out } {
            param($Url, $Out)
            Invoke-BoundedWebDownload -Url $Url -OutFile $Out -TimeoutSec 20
            Get-AppPackagerUserAgent
        }
        (Get-Content -LiteralPath $out -Raw) | Should -BeExactly $expected
        (Get-Content -LiteralPath $out -Raw) | Should -BeExactly ((Get-WebRequestText -Uri "$($script:Fast.Base)/ua"))
    }

    It 'names the cause of a refused connection, not "One or more errors occurred"' {
        $probe = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $probe.Start(); $port = ([System.Net.IPEndPoint]$probe.LocalEndpoint).Port; $probe.Stop()
        $thrown = InModuleScope AppPackagerCommon -Parameters @{ Url = "http://127.0.0.1:$port/x"; Out = (Join-Path $TestDrive 'refused.bin') } {
            param($Url, $Out)
            try { Invoke-BoundedWebDownload -Url $Url -OutFile $Out -TimeoutSec 20; '' } catch { $_.Exception.Message }
        }
        $thrown | Should -BeExactly 'The server refused the connection.'
    }

    It 'names the cause of a host name that does not resolve' {
        $thrown = InModuleScope AppPackagerCommon -Parameters @{ Out = (Join-Path $TestDrive 'dns.bin') } {
            param($Out)
            try { Invoke-BoundedWebDownload -Url 'http://no-such-host.invalid/x' -OutFile $Out -TimeoutSec 30; '' } catch { $_.Exception.Message }
        }
        $thrown | Should -BeExactly 'The host name does not resolve.'
    }

    It 'names the status of an answer that is an error' {
        $thrown = InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/missing"; Out = (Join-Path $TestDrive 'nf.bin') } {
            param($Url, $Out)
            try { Invoke-BoundedWebDownload -Url $Url -OutFile $Out -TimeoutSec 20; '' } catch { $_.Exception.Message }
        }
        $thrown | Should -Match '404'
        $thrown | Should -Not -Match 'One or more errors'
    }

    It 'names a handshake on a plain HTTP port as a TLS failure' {
        $thrown = InModuleScope AppPackagerCommon -Parameters @{ Url = ($script:Fast.Base -replace '^http:', 'https:') + '/x'; Out = (Join-Path $TestDrive 'tls.bin') } {
            param($Url, $Out)
            try { Invoke-BoundedWebDownload -Url $Url -OutFile $Out -TimeoutSec 20; '' } catch { $_.Exception.Message }
        }
        # The wording that a host gives for a plain HTTP port differs: a handshake failure or a closed connection. Both are fixed text.
        $thrown | Should -BeIn @('The TLS handshake failed.', 'The server closed the connection.')
    }

    It 'names a connection that the server drops as a closed connection' {
        $thrown = InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/abort"; Out = (Join-Path $TestDrive 'abort.bin') } {
            param($Url, $Out)
            try { Invoke-BoundedWebDownload -Url $Url -OutFile $Out -TimeoutSec 20; '' } catch { $_.Exception.Message }
        }
        $thrown | Should -BeExactly 'The server closed the connection.'
    }

    It 'gives a fixed sentence and the type name for a cause that it does not know, with no address and no port' {
        InModuleScope AppPackagerCommon {
            $inner = New-Object System.InvalidOperationException('failed at https://example.com/a?token=abc123 and at host.example:8443 and 10.1.2.3:443')
            $outer = New-Object System.AggregateException('One or more errors occurred.', $inner)
            $text = Get-DownloadFailureText -Exception $outer
            $text | Should -BeExactly 'The download failed (InvalidOperationException).'
        }
    }

    It 'gives the fixed text for the causes: <Name>' -ForEach @(
        @{ Name = 'reset'; Make = { New-Object System.Net.Sockets.SocketException([int][System.Net.Sockets.SocketError]::ConnectionReset) }; Expected = 'The server closed the connection.' }
        @{ Name = 'handshake as IOException'; Make = { New-Object System.IO.IOException('The handshake failed due to an unexpected packet format.') }; Expected = 'The TLS handshake failed.' }
        @{ Name = 'forcibly closed IOException'; Make = { New-Object System.IO.IOException('An existing connection was forcibly closed by the remote host') }; Expected = 'The server closed the connection.' }
        @{ Name = 'status'; Make = { New-Object System.Net.Http.HttpRequestException('Response status code does not indicate success: 503 (Service Unavailable).') }; Expected = 'The server answered with status 503.' }
    ) {
        $text = InModuleScope AppPackagerCommon -Parameters @{ Make = $Make } {
            param($Make)
            Add-Type -AssemblyName System.Net.Http
            $inner = & $Make
            Get-DownloadFailureText -Exception (New-Object System.AggregateException('One or more errors occurred.', $inner))
        }
        $text | Should -BeExactly $Expected
    }
}

Describe 'The version query mode' {
    It 'is a mark of the module that a new import clears, and sets no environment variable' {
        $exe = (Get-Process -Id $PID).Path
        $module = Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1'
        $packager = Join-Path $TestDrive 'package-sample.ps1'
        # One process runs the query branch of a packager and then the same packager as a stage, as a person does in a console.
        Set-Content -LiteralPath $packager -Encoding ASCII -Value @(
            'param([switch]$GetLatestVersionOnly)'
            "Import-Module '$module' -Force -DisableNameChecking"
            'if ($GetLatestVersionOnly) { Enter-VersionQueryMode }'
            '''mode='' + (& (Get-Module AppPackagerCommon) { $script:VersionQueryMode }) + '' env=['' + $env:APP_PACKAGER_VERSION_QUERY + '']''')
        $command = "Remove-Item Env:\APP_PACKAGER_VERSION_QUERY -ErrorAction SilentlyContinue; & '$packager' -GetLatestVersionOnly; & '$packager'; 'after=[' + `$env:APP_PACKAGER_VERSION_QUERY + ']'"
        $out = (& $exe -NoProfile -NonInteractive -Command $command) -join '|'
        $out | Should -Be 'mode=True env=[]|mode=False env=[]|after=[]'
    }

    It 'gives a download of the query the connect limit, and a download of a stage none' {
        InModuleScope AppPackagerCommon {
            $saved = $env:APP_PACKAGER_VERSION_QUERY
            Remove-Item Env:\APP_PACKAGER_VERSION_QUERY -ErrorAction SilentlyContinue
            $script:Seen = @()
            Mock Invoke-CurlDownload { $script:Seen += , @($Arguments); 0 }
            Mock Test-ReleaseAssetDigest {}
            Mock Test-DownloadedInstallerSignature {}
            Mock Write-Log {}
            try {
                $out = Join-Path ([IO.Path]::GetTempPath()) 'never-written-mode.bin'
                $script:VersionQueryMode = $false
                Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile $out -RetryCount 0 -Quiet
                Enter-VersionQueryMode
                Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile $out -RetryCount 0 -Quiet
                $script:Seen[0] | Should -Not -Contain '--connect-timeout'
                $script:Seen[1] | Should -Contain '--connect-timeout'
            }
            finally {
                $script:VersionQueryMode = $false
                if ($null -ne $saved) { $env:APP_PACKAGER_VERSION_QUERY = $saved }
            }
        }
    }

    It 'starts every -GetLatestVersionOnly branch of every packager and template with that call' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1') + @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Samples') -Filter 'package-template-*.ps1')
        $files.Count | Should -BeGreaterThan 100
        $bad = @()
        foreach ($file in $files) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
            $branches = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -eq '$GetLatestVersionOnly' }, $true))
            if ($branches.Count -ne 1) { $bad += "$($file.Name): $($branches.Count) branches"; continue }
            $first = $branches[0].Clauses[0].Item2.Statements[0]
            $name = if ($first -is [System.Management.Automation.Language.PipelineAst]) { $first.PipelineElements[0].GetCommandName() } else { '' }
            if ($name -ne 'Enter-VersionQueryMode') { $bad += $file.Name }
        }
        $bad | Should -BeNullOrEmpty -Because ($bad -join ', ')
    }

    It 'is exported by the module manifest' {
        (Get-Command Enter-VersionQueryMode -Module AppPackagerCommon) | Should -Not -BeNullOrEmpty
        (Get-Command Invoke-QueryCurl -Module AppPackagerCommon) | Should -Not -BeNullOrEmpty
    }
}

Describe 'The network reads of a version query have a limit' {
    It 'has no direct curl.exe call, and no web request without -TimeoutSec, in any packager or template' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Packagers') -Filter 'package-*.ps1') + @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'Samples') -Filter 'package-template-*.ps1')
        $bad = @()
        foreach ($file in $files) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
            foreach ($command in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $name = [string]$command.GetCommandName()
                if ($name -in 'curl.exe', 'curl') { $bad += "$($file.Name):$($command.Extent.StartLineNumber) $name" }
                if ($name -in 'Invoke-WebRequest', 'iwr', 'Invoke-RestMethod', 'irm', 'Start-BitsTransfer') {
                    $names = @($command.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
                    $hasSplat = @($command.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.VariableExpressionAst] -and $_.Splatted }).Count -gt 0
                    if ('TimeoutSec' -notin $names -and -not $hasSplat) { $bad += "$($file.Name):$($command.Extent.StartLineNumber) $name without -TimeoutSec" }
                }
            }
            foreach ($new in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TypeExpressionAst] -and $n.TypeName.FullName -match 'Net\.(WebClient|WebRequest|HttpWebRequest)$' }, $true)) {
                $bad += "$($file.Name):$($new.Extent.StartLineNumber) $($new.TypeName.FullName)"
            }
        }
        $bad | Should -BeNullOrEmpty -Because ($bad -join '; ')
    }

    It 'returns the output and the exit code of curl.exe, and spreads a list of arguments' {
        $text = InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/file" } {
            param($Url)
            (Invoke-QueryCurl @('-L', '--silent') $Url) -join ''
        }
        $text | Should -Be '0123456789'
        InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/missing" } {
            param($Url)
            $null = Invoke-QueryCurl -L --fail --silent $Url
        }
        $global:LASTEXITCODE | Should -Be 22
    }

    It 'ends a read from a server that never answers at the limit of the whole read' {
        $started = Get-Date
        InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Stall2.Base)/x" } {
            param($Url)
            $saved = $script:QueryCurlMaxTimeSec
            try { $script:QueryCurlMaxTimeSec = 3; $null = Invoke-QueryCurl -L --silent $Url } finally { $script:QueryCurlMaxTimeSec = $saved }
        }
        $global:LASTEXITCODE | Should -Be 28
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 15
    }

    It 'ends a read to an address that does not answer the connection at the connection limit' {
        # 192.0.2.1 is a documentation address (TEST-NET-1): no host answers. A network may answer "unreachable" at once (exit code 7).
        $started = Get-Date
        InModuleScope AppPackagerCommon {
            $saved = $script:QueryCurlConnectSec
            try { $script:QueryCurlConnectSec = 2; $null = Invoke-QueryCurl -L --silent 'http://192.0.2.1:81/x' } finally { $script:QueryCurlConnectSec = $saved }
        }
        $global:LASTEXITCODE | Should -BeIn 7, 28
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 20
    }
}

Describe 'The time limits of Invoke-DownloadWithRetry' {
    It 'stops a slow transfer at the total time and does not start it again through the fallback' {
        $out = Join-Path $TestDrive 'trickle.bin'
        $started = Get-Date
        { Invoke-DownloadWithRetry -Url "$($script:Trickle.Base)/file" -OutFile $out -RetryCount 0 -ConnectTimeoutSec 2 -MaxTimeSec 3 -Quiet } | Should -Throw '*Download failed*'
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 9
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'limits the wait for a connection only in a latest version check: <Name>' -ForEach @(
        @{ Name = 'a stage download'; Env = $null; Expect = $false }
        @{ Name = 'a latest version check'; Env = '1'; Expect = $true }
    ) {
        $saved = $env:APP_PACKAGER_VERSION_QUERY
        try {
            if ($null -eq $Env) { Remove-Item Env:\APP_PACKAGER_VERSION_QUERY -ErrorAction SilentlyContinue } else { $env:APP_PACKAGER_VERSION_QUERY = $Env }
            InModuleScope AppPackagerCommon -Parameters @{ Expect = $Expect } {
                param($Expect)
                $script:Seen = $null
                Mock Invoke-CurlDownload { $script:Seen = @($Arguments); 0 }
                Mock Test-ReleaseAssetDigest {}
                Mock Test-DownloadedInstallerSignature {}
                Mock Write-Log {}
                Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile (Join-Path ([IO.Path]::GetTempPath()) 'never-written.bin') -RetryCount 0 -Quiet
                if ($Expect) { $script:Seen | Should -Contain '--connect-timeout'; $script:Seen[[array]::IndexOf($script:Seen, '--connect-timeout') + 1] | Should -Be '30' }
                else { $script:Seen | Should -Not -Contain '--connect-timeout' }
            }
        }
        finally { if ($null -eq $saved) { Remove-Item Env:\APP_PACKAGER_VERSION_QUERY -ErrorAction SilentlyContinue } else { $env:APP_PACKAGER_VERSION_QUERY = $saved } }
    }

    It 'sets the variable of a latest version check where the app and the build script start the query' {
        (Get-Content -LiteralPath (Join-Path $script:Root 'start-apppackager.ps1') -Raw) | Should -Match "EnvironmentVariables\['APP_PACKAGER_VERSION_QUERY'\] = '1'"
        (Get-Content -LiteralPath (Join-Path $script:Root 'Invoke-AppPackagerBuild.ps1') -Raw) | Should -Match "EnvironmentVariables\['APP_PACKAGER_VERSION_QUERY'\] = '1'"
    }

    It 'still tries the fallback when curl cannot connect (exit code 28 long before the total time)' {
        InModuleScope AppPackagerCommon {
            $script:Fallback = 0; $script:Logs = @()
            Mock Invoke-CurlDownload { 28 }
            Mock Invoke-BoundedWebDownload { $script:Fallback++; Set-Content -LiteralPath $OutFile -Value 'x' }
            Mock Test-ReleaseAssetDigest {}
            Mock Test-DownloadedInstallerSignature {}
            Mock Write-Log { $script:Logs += $Message }
            $out = Join-Path ([IO.Path]::GetTempPath()) ('conn-' + [guid]::NewGuid().ToString('N') + '.bin')
            try { Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile $out -RetryCount 0 -ConnectTimeoutSec 30 -MaxTimeSec 240 -Quiet }
            finally { Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue }
            $script:Fallback | Should -Be 1
            ($script:Logs -join "`n") | Should -Not -Match 'stopped after'
        }
    }

    It 'skips the fallback when curl used the total time, names the real time, and says that only curl ran' {
        InModuleScope AppPackagerCommon {
            $script:Fallback = 0; $script:Logs = @()
            Mock Invoke-CurlDownload { Start-Sleep -Seconds 3; 28 }
            Mock Invoke-BoundedWebDownload { $script:Fallback++ }
            Mock Write-Log { $script:Logs += $Message }
            $out = Join-Path ([IO.Path]::GetTempPath()) ('lim-' + [guid]::NewGuid().ToString('N') + '.bin')
            $thrown = $null
            try { Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile $out -RetryCount 0 -MaxTimeSec 3 -Quiet } catch { $thrown = $_.Exception.Message }
            $script:Fallback | Should -Be 0
            $thrown | Should -Match 'via curl\.exe'
            $thrown | Should -Not -Match 'both'
            ($script:Logs -join "`n") | Should -Match 'stopped after 3 seconds'
        }
    }

    It 'says that both tools ran when the fallback failed too' {
        InModuleScope AppPackagerCommon {
            $script:Logs = @()
            Mock Invoke-CurlDownload { 56 }
            Mock Invoke-BoundedWebDownload { throw 'no' }
            Mock Write-Log { $script:Logs += $Message }
            $out = Join-Path ([IO.Path]::GetTempPath()) ('both-' + [guid]::NewGuid().ToString('N') + '.bin')
            { Invoke-DownloadWithRetry -Url 'https://example.com/a' -OutFile $out -RetryCount 0 -MaxTimeSec 60 -Quiet } | Should -Throw '*via both curl.exe and Invoke-WebRequest*'
        }
    }

    It 'holds the total time also when curl fails fast and the fallback receives a slow transfer' {
        $out = Join-Path $TestDrive 'bounded-trickle.bin'
        $started = Get-Date
        InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Trickle2.Base)/file"; Out = $out } {
            param($Url, $Out)
            Mock Invoke-CurlDownload { 56 }
            Mock Write-Log {}
            { Invoke-DownloadWithRetry -Url $Url -OutFile $Out -RetryCount 0 -MaxTimeSec 4 -Quiet } | Should -Throw '*Download failed*'
        }
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 12
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'holds the total time when the server answers nothing to the fallback' {
        $out = Join-Path $TestDrive 'bounded-stall.bin'
        $started = Get-Date
        InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Stall2.Base)/file"; Out = $out } {
            param($Url, $Out)
            Mock Invoke-CurlDownload { 56 }
            Mock Write-Log {}
            { Invoke-DownloadWithRetry -Url $Url -OutFile $Out -RetryCount 0 -MaxTimeSec 4 -Quiet } | Should -Throw '*Download failed*'
        }
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 12
    }

    It 'downloads through the bounded fallback when curl fails' {
        $out = Join-Path $TestDrive 'bounded-ok.bin'
        InModuleScope AppPackagerCommon -Parameters @{ Url = "$($script:Fast.Base)/file"; Out = $out } {
            param($Url, $Out)
            Mock Invoke-CurlDownload { 56 }
            Mock Write-Log {}
            Invoke-DownloadWithRetry -Url $Url -OutFile $Out -RetryCount 0 -MaxTimeSec 20 -Quiet
        }
        (Get-Content -LiteralPath $out -Raw).Trim() | Should -Be '0123456789'
    }

    It 'ends a download from a server that never answers inside the limits' {
        $out = Join-Path $TestDrive 'stalled.bin'
        $started = Get-Date
        { Invoke-DownloadWithRetry -Url "$($script:Stall.Base)/file" -OutFile $out -RetryCount 0 -ConnectTimeoutSec 2 -MaxTimeSec 3 -Quiet } | Should -Throw '*Download failed*'
        ((Get-Date) - $started).TotalSeconds | Should -BeLessThan 25
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'still downloads a file with the limits set' {
        $out = Join-Path $TestDrive 'ok.bin'
        Invoke-DownloadWithRetry -Url "$($script:Fast.Base)/file" -OutFile $out -RetryCount 0 -ConnectTimeoutSec 5 -MaxTimeSec 20 -Quiet
        (Get-Content -LiteralPath $out -Raw).Trim() | Should -Be '0123456789'
    }

    It 'refuses a limit below 0' {
        { Invoke-DownloadWithRetry -Url "$($script:Fast.Base)/file" -OutFile (Join-Path $TestDrive 'x.bin') -MaxTimeSec -1 } | Should -Throw
    }
}

Describe 'The live latest check of the smoke test' {
    BeforeAll {
        $tokens = $null; $errors = $null
        $smoke = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'Tests\Invoke-PackagerSmoke.ps1'), [ref]$tokens, [ref]$errors)
        $fn = $smoke.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-LatestSmokeTimeout' }, $false)
        if (-not $fn) { throw 'Invoke-PackagerSmoke.ps1 no longer defines Get-LatestSmokeTimeout.' }
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    It 'waits as long as the tag of the packager says, and never less than -LatestTimeoutSec: <Name>' -ForEach @(
        @{ Name = 'no tag'; Line = 'App: A'; Floor = 60; Expected = 60 }
        @{ Name = 'tag above the floor'; Line = 'VersionQueryTimeoutSeconds: 300'; Floor = 60; Expected = 300 }
        @{ Name = 'tag below the floor'; Line = 'VersionQueryTimeoutSeconds: 120'; Floor = 200; Expected = 200 }
        @{ Name = 'tag out of range'; Line = 'VersionQueryTimeoutSeconds: 901'; Floor = 60; Expected = 60 }
    ) {
        $file = Join-Path $TestDrive ('s-' + ($Name -replace '\W', '') + '.ps1')
        Set-Content -LiteralPath $file -Value @('<#', 'Vendor: V', $Line, '#>') -Encoding ASCII
        Get-LatestSmokeTimeout -File (Get-Item -LiteralPath $file) -FloorSec $Floor | Should -Be $Expected
    }
}
