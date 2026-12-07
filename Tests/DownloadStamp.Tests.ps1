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
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking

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
}

AfterAll {
    if ($script:Fast) { Stop-TestServer -Server $script:Fast }
    if ($script:Stall) { Stop-TestServer -Server $script:Stall }
    if ($script:Trickle) { Stop-TestServer -Server $script:Trickle }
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

    It 'reads the headers of both shapes that the two hosts give: <Name>' -ForEach @(
        @{ Name = 'text values'; Headers = @{ 'Content-Length' = '77'; 'ETag' = '"e"'; 'Last-Modified' = 'x' } }
        @{ Name = 'list values in other case'; Headers = @{ 'content-length' = @('77'); 'etag' = @('"e"') } }
    ) {
        InModuleScope AppPackagerCommon -Parameters @{ Headers = $Headers } {
            param($Headers)
            $script:MockHeaders = $Headers
            Mock Invoke-WebRequest { [pscustomobject]@{ Headers = $script:MockHeaders } }
            $stamp = Get-RemoteFileStamp -Url 'https://example.com/a'
            [string]$stamp | Should -Match '^content-length=77\|etag="e"'
        }
    }
}

Describe 'Get-RemoteFileStamp, answer with no compression' {
    It 'asks for the file as it is stored, so that both hosts get the size' {
        InModuleScope AppPackagerCommon {
            # PowerShell 7 asks for a compressed answer unless told otherwise, and a compressed answer has no content-length.
            Mock Invoke-WebRequest {
                if ($Headers -and $Headers['Accept-Encoding'] -eq 'identity') { [pscustomobject]@{ Headers = @{ 'Content-Length' = '4096'; 'ETag' = '"e"' } } }
                else { [pscustomobject]@{ Headers = @{ 'Content-Encoding' = 'gzip'; 'ETag' = '"e"' } } }
            }
            $stamp = Get-RemoteFileStamp -Url 'https://example.com/a'
            [string]$stamp | Should -Be 'content-length=4096|etag="e"'
        }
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

    It 'limits the wait for a connection by default, for every download of a version query' {
        $tokens = $null; $errors = $null
        $module = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'Packagers\AppPackagerCommon.psm1'), [ref]$tokens, [ref]$errors)
        $fn = $module.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-DownloadWithRetry' }, $false)
        $parameter = $fn.Body.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq 'ConnectTimeoutSec' }
        $parameter.DefaultValue.Extent.Text | Should -Be '30'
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
