#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# The NVD API key of the Version Monitor config is protected for the computer (DPAPI, local machine scope), so a scheduled
# task under another Windows account reads it. A key that an earlier version protected for one account is still read by that
# account and is then saved for the computer. A plain key always works. A run that had a key before never loses it.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    $script:Monitor = Join-Path $script:Root 'VersionMonitor\Start-VersionMonitor.ps1'
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('vmkey-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:PowerShellExe = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script:MonitorFunctions = @('ConvertTo-MonitorProtectedText', 'ConvertFrom-MonitorProtectedText', 'Set-MonitorNvdProtectedKey', 'Save-MonitorConfig', 'Get-MonitorNvdApiKey')

    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:Monitor, [ref]$tokens, [ref]$errors)
    if ($errors) { throw ($errors.Message -join '; ') }
    $script:FunctionText = @{}
    foreach ($name in $script:MonitorFunctions) {
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
        if (-not $fn) { throw "Start-VersionMonitor.ps1 no longer defines $name." }
        $script:FunctionText[$name] = $fn.Extent.Text
        . ([scriptblock]::Create($fn.Extent.Text))
    }

    $script:ConfigPath = Join-Path $script:Work 'monitor-config.json'
    function Read-TestConfig {
        param([string]$Path = $script:ConfigPath)
        Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    # The text that the earlier version saved: DPAPI, current user scope.
    function ConvertTo-EarlierProtectedText {
        param([string]$Text)
        ConvertTo-SecureString -String $Text -AsPlainText -Force | ConvertFrom-SecureString
    }
    $script:DpapiOk = $true
    try { [void](ConvertTo-EarlierProtectedText -Text 'x') } catch { $script:DpapiOk = $false }
}

AfterAll {
    if ($script:Work -and (Test-Path -LiteralPath $script:Work)) { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }
}

Describe 'The protected text of the Version Monitor key' {
    It 'is hexadecimal text that gives the key back' {
        $protected = ConvertTo-MonitorProtectedText -Text 'placeholder-key-70'
        $protected | Should -Match '^[0-9a-f]{40,}$'
        $protected | Should -Not -Match 'placeholder'
        ConvertFrom-MonitorProtectedText -Protected $protected | Should -BeExactly 'placeholder-key-70'
    }

    It 'removes the spaces around the key before it protects it' {
        ConvertFrom-MonitorProtectedText -Protected (ConvertTo-MonitorProtectedText -Text '  placeholder-key-71  ') | Should -BeExactly 'placeholder-key-71'
    }

    It 'gives an empty text for <Name>' -ForEach @(
        @{ Name = 'an empty text'; Text = '' }
        @{ Name = 'a text of spaces'; Text = '   ' }
    ) {
        ConvertTo-MonitorProtectedText -Text $Text | Should -Be ''
        ConvertFrom-MonitorProtectedText -Protected $Text | Should -Be ''
    }

    It 'gives an empty text for a null text' {
        ConvertTo-MonitorProtectedText -Text $null | Should -Be ''
        ConvertFrom-MonitorProtectedText -Protected $null | Should -Be ''
    }

    It 'reads the text that the earlier version protected for this account' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        ConvertFrom-MonitorProtectedText -Protected (ConvertTo-EarlierProtectedText -Text 'placeholder-key-72') | Should -BeExactly 'placeholder-key-72'
    }

    It 'gives an empty text and no error for <Name>' -ForEach @(
        @{ Name = 'hexadecimal text that is not protected data'; Text = '0123abcd' }
        @{ Name = 'an odd count of hexadecimal digits'; Text = '0123abc' }
        @{ Name = 'text that is not hexadecimal'; Text = 'not protected text' }
        @{ Name = 'a long run of zeros'; Text = ('00' * 200) }
    ) {
        { ConvertFrom-MonitorProtectedText -Protected $Text } | Should -Not -Throw
        ConvertFrom-MonitorProtectedText -Protected $Text | Should -Be ''
    }

    It 'gives an empty text for protected data that was changed' {
        $protected = ConvertTo-MonitorProtectedText -Text 'placeholder-key-73'
        $last = $protected.Substring($protected.Length - 2)
        $other = if ($last -eq '00') { '01' } else { '00' }
        ConvertFrom-MonitorProtectedText -Protected ($protected.Substring(0, $protected.Length - 2) + $other) | Should -Be ''
    }
}

Describe 'Get-MonitorNvdApiKey saves the key for the computer' {
    BeforeEach {
        Remove-Item -LiteralPath $script:ConfigPath -Force -ErrorAction SilentlyContinue
        Mock Write-Host { }
        Mock Write-Warning { }
    }

    It 'protects a plain key for the computer and writes the scope name' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "SchemaVersion": 2, "NVD": { "ApiKey": "placeholder-key-74", "CacheTtlMinutes": 120 } }'
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-74'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -Not -Match 'placeholder-key-74'
        $saved = Read-TestConfig
        $saved.NVD.ApiKey | Should -Be ''
        $saved.NVD.ApiKeyProtectedScope | Should -BeExactly 'LocalMachine'
        $saved.NVD.CacheTtlMinutes | Should -Be 120
        $saved.SchemaVersion | Should -Be 2
        ConvertFrom-MonitorProtectedText -Protected $saved.NVD.ApiKeyProtected | Should -BeExactly 'placeholder-key-74'
        Should -Invoke Write-Host -Times 1 -Exactly -ParameterFilter { "$Object" -like '*protected for this computer*' }
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'reads a key of the computer on the next run and writes nothing' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-75" } }'
        [void](Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath)
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock Save-MonitorConfig { throw 'The file must not be written.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-75'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Save-MonitorConfig -Times 0 -Exactly
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'reads a key that the earlier version protected for this account and saves it for the computer' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        $earlier = ConvertTo-EarlierProtectedText -Text 'placeholder-key-76'
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value ('{ "SchemaVersion": 2, "NVD": { "ApiKey": "", "ApiKeyProtected": "' + $earlier + '", "CacheTtlMinutes": 240 } }')
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-76'
        $saved = Read-TestConfig
        $saved.NVD.ApiKeyProtectedScope | Should -BeExactly 'LocalMachine'
        $saved.NVD.ApiKeyProtected | Should -Not -BeExactly $earlier
        $saved.NVD.ApiKey | Should -Be ''
        $saved.NVD.CacheTtlMinutes | Should -Be 240
        ConvertFrom-MonitorProtectedText -Protected $saved.NVD.ApiKeyProtected | Should -BeExactly 'placeholder-key-76'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -Not -Match 'placeholder-key-76'
        Should -Invoke Write-Host -Times 0 -Exactly -ParameterFilter { "$Object" -like '*placeholder-key-76*' }
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'saves the key of the earlier version for the computer one time only' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        $earlier = ConvertTo-EarlierProtectedText -Text 'placeholder-key-77'
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value ('{ "NVD": { "ApiKey": "", "ApiKeyProtected": "' + $earlier + '" } }')
        [void](Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath)
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-77'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
    }

    It 'still uses the key of the earlier version when the file cannot be written' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        $earlier = ConvertTo-EarlierProtectedText -Text 'placeholder-key-78'
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value ('{ "NVD": { "ApiKey": "", "ApiKeyProtected": "' + $earlier + '" } }')
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock Save-MonitorConfig { throw 'The file is read-only.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-78'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*stays protected for this Windows account only*' -and $Message -notlike '*placeholder-key-78*' }
    }

    It 'still uses the key of the earlier version when Windows cannot protect it for the computer' {
        if (-not $script:DpapiOk) { Set-ItResult -Skipped -Because 'DPAPI is not available in this session.'; return }
        $earlier = ConvertTo-EarlierProtectedText -Text 'placeholder-key-79'
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value ('{ "NVD": { "ApiKey": "", "ApiKeyProtected": "' + $earlier + '" } }')
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock ConvertTo-MonitorProtectedText { throw 'The data protection service did not answer.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-79'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 1 -Exactly
    }

    It 'uses the plain key and keeps it in the file when Windows cannot protect it' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-80" } }'
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock ConvertTo-MonitorProtectedText { throw 'The data protection service did not answer.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-80'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*could not be protected*' -and $Message -like '*is used*' -and $Message -notlike '*placeholder-key-80*' }
    }

    It 'uses the plain key and keeps it in the file when the protected text does not give the key back' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-81" } }'
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock ConvertFrom-MonitorProtectedText { '' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-81'
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*could not be protected*' }
    }

    It 'uses the plain key and keeps an unreadable protected key out of the way' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-82", "ApiKeyProtected": "0123abcd" } }'
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-82'
        $saved = Read-TestConfig
        $saved.NVD.ApiKey | Should -Be ''
        $saved.NVD.ApiKeyProtectedScope | Should -BeExactly 'LocalMachine'
        ConvertFrom-MonitorProtectedText -Protected $saved.NVD.ApiKeyProtected | Should -BeExactly 'placeholder-key-82'
    }

    It 'gives no key, changes nothing and tells where to type the key for <Name>' -ForEach @(
        @{ Name = 'an unreadable protected key without a scope name'; Json = '{ "NVD": { "ApiKey": "", "ApiKeyProtected": "0123abcd" } }' }
        @{ Name = 'an unreadable protected key with the scope name'; Json = '{ "NVD": { "ApiKey": "", "ApiKeyProtected": "0123abcd", "ApiKeyProtectedScope": "LocalMachine" } }' }
        @{ Name = 'protected text that is not hexadecimal'; Json = '{ "NVD": { "ApiKeyProtected": "not protected text" } }' }
    ) {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value $Json
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Mock Save-MonitorConfig { throw 'The file must not be written.' }
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -Be ''
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Save-MonitorConfig -Times 0 -Exactly
        Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like '*NVD.ApiKey*' -and $Message -like '*another computer*' }
    }

    It 'keeps a config that has no protected field and no plain key as it is' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "CacheTtlMinutes": 360 } }'
        $before = Get-Content -LiteralPath $script:ConfigPath -Raw
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -Be ''
        Get-Content -LiteralPath $script:ConfigPath -Raw | Should -BeExactly $before
        Should -Invoke Write-Warning -Times 0 -Exactly
    }

    It 'protects a plain key of a config that has no protected field' {
        Set-Content -LiteralPath $script:ConfigPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-83" } }'
        Get-MonitorNvdApiKey -Config (Read-TestConfig) -ConfigPath $script:ConfigPath | Should -BeExactly 'placeholder-key-83'
        $saved = Read-TestConfig
        $saved.NVD.PSObject.Properties['ApiKeyProtected'] | Should -Not -BeNullOrEmpty
        $saved.NVD.PSObject.Properties['ApiKeyProtectedScope'] | Should -Not -BeNullOrEmpty
    }
}

Describe 'Another Windows account on the computer reads the key' {
    # The task runs the functions of Start-VersionMonitor.ps1 as the SYSTEM account, the way a scheduled Version Monitor run
    # under another account calls them. One task run does the three cases.
    BeforeAll {
        $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $script:CurrentAccount = $identity.Name
        $isAdmin = (New-Object System.Security.Principal.WindowsPrincipal($identity)).IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
        $script:TaskSkip = ''
        if ($identity.IsSystem) { $script:TaskSkip = 'The test runs as the SYSTEM account, so the task is not another account.' }
        elseif (-not $isAdmin) { $script:TaskSkip = 'A task under the SYSTEM account needs an elevated session.' }
        elseif (-not $script:DpapiOk) { $script:TaskSkip = 'DPAPI is not available in this session.' }
        $script:TaskResult = $null
        $script:TaskError = ''
        if (-not $script:TaskSkip) {
            # The SYSTEM account must read and write the folder; the temporary folder of a user profile allows it.
            $script:TaskFolder = Join-Path $script:Work 'task'
            New-Item -ItemType Directory -Path $script:TaskFolder -Force | Out-Null
            $script:MachinePath = Join-Path $script:TaskFolder 'machine.json'
            $script:EarlierPath = Join-Path $script:TaskFolder 'earlier.json'
            $script:PlainPath = Join-Path $script:TaskFolder 'plain.json'
            $script:EarlierText = ConvertTo-EarlierProtectedText -Text 'placeholder-key-91'
            Set-Content -LiteralPath $script:MachinePath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-90" } }'
            Mock Write-Host { }
            [void](Get-MonitorNvdApiKey -Config (Read-TestConfig -Path $script:MachinePath) -ConfigPath $script:MachinePath)
            Set-Content -LiteralPath $script:EarlierPath -Encoding UTF8 -Value ('{ "NVD": { "ApiKey": "", "ApiKeyProtected": "' + $script:EarlierText + '" } }')
            Set-Content -LiteralPath $script:PlainPath -Encoding UTF8 -Value '{ "NVD": { "ApiKey": "placeholder-key-92" } }'
            $script:MachineBefore = Get-Content -LiteralPath $script:MachinePath -Raw
            $script:EarlierBefore = Get-Content -LiteralPath $script:EarlierPath -Raw

            $resultPath = Join-Path $script:TaskFolder 'result.json'
            $taskScript = Join-Path $script:TaskFolder 'read-key.ps1'
            $lines = New-Object System.Collections.Generic.List[string]
            $lines.Add('param([string]$Folder)')
            foreach ($name in $script:MonitorFunctions) { $lines.Add($script:FunctionText[$name]) }
            $lines.Add('$result = [ordered]@{ Account = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name; Error = '''' }')
            $lines.Add('try {')
            $lines.Add('    foreach ($name in ''machine'', ''earlier'', ''plain'') {')
            $lines.Add('        $path = Join-Path $Folder ($name + ''.json'')')
            $lines.Add('        $config = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json')
            $lines.Add('        $result[$name] = [string](Get-MonitorNvdApiKey -Config $config -ConfigPath $path 3>$null 6>$null)')
            $lines.Add('    }')
            $lines.Add('}')
            $lines.Add('catch { $result.Error = [string]$_.Exception.Message }')
            $lines.Add('$temporary = Join-Path $Folder ''result.tmp''')
            $lines.Add('$result | ConvertTo-Json | Set-Content -LiteralPath $temporary -Encoding UTF8')
            $lines.Add('Move-Item -LiteralPath $temporary -Destination (Join-Path $Folder ''result.json'') -Force')
            Set-Content -LiteralPath $taskScript -Value $lines -Encoding ASCII

            $taskName = 'AppPackagerTest-KeyScope-' + [guid]::NewGuid().ToString('N')
            try {
                $argument = '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File "{0}" -Folder "{1}"' -f $taskScript, $script:TaskFolder
                $action = New-ScheduledTaskAction -Execute $script:PowerShellExe -Argument $argument
                $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
                [void](Register-ScheduledTask -TaskName $taskName -Action $action -Principal $principal -ErrorAction Stop)
                Start-ScheduledTask -TaskName $taskName -ErrorAction Stop
                $until = (Get-Date).AddSeconds(180)
                while (-not (Test-Path -LiteralPath $resultPath) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 500 }
                if (Test-Path -LiteralPath $resultPath) { $script:TaskResult = Get-Content -LiteralPath $resultPath -Raw -Encoding UTF8 | ConvertFrom-Json }
                else { $script:TaskError = 'The task under the SYSTEM account wrote no result in 180 seconds.' }
            }
            catch { $script:TaskError = [string]$_.Exception.Message }
            finally {
                Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
            }
        }
    }

    It 'the task ran under another account and ended without an error' {
        if ($script:TaskSkip) { Set-ItResult -Skipped -Because $script:TaskSkip; return }
        $script:TaskError | Should -Be ''
        $script:TaskResult | Should -Not -BeNullOrEmpty
        $script:TaskResult.Error | Should -Be ''
        $script:TaskResult.Account | Should -Not -Be $script:CurrentAccount
        $script:TaskResult.Account | Should -BeLike '*SYSTEM'
    }

    It 'the other account reads the key that this account protected for the computer, and writes nothing' {
        if ($script:TaskSkip) { Set-ItResult -Skipped -Because $script:TaskSkip; return }
        $script:TaskResult.machine | Should -BeExactly 'placeholder-key-90'
        Get-Content -LiteralPath $script:MachinePath -Raw | Should -BeExactly $script:MachineBefore
    }

    It 'the other account cannot read a key that the earlier version protected for this account, and leaves the file' {
        if ($script:TaskSkip) { Set-ItResult -Skipped -Because $script:TaskSkip; return }
        $script:TaskResult.earlier | Should -Be ''
        Get-Content -LiteralPath $script:EarlierPath -Raw | Should -BeExactly $script:EarlierBefore
    }

    It 'this account still reads that key of the earlier version after the run of the other account' {
        if ($script:TaskSkip) { Set-ItResult -Skipped -Because $script:TaskSkip; return }
        Mock Write-Host { }
        Get-MonitorNvdApiKey -Config (Read-TestConfig -Path $script:EarlierPath) -ConfigPath $script:EarlierPath | Should -BeExactly 'placeholder-key-91'
        (Read-TestConfig -Path $script:EarlierPath).NVD.ApiKeyProtectedScope | Should -BeExactly 'LocalMachine'
    }

    It 'the other account uses a plain key and protects it, and this account reads it' {
        if ($script:TaskSkip) { Set-ItResult -Skipped -Because $script:TaskSkip; return }
        $script:TaskResult.plain | Should -BeExactly 'placeholder-key-92'
        Get-Content -LiteralPath $script:PlainPath -Raw | Should -Not -Match 'placeholder-key-92'
        $saved = Read-TestConfig -Path $script:PlainPath
        $saved.NVD.ApiKey | Should -Be ''
        $saved.NVD.ApiKeyProtectedScope | Should -BeExactly 'LocalMachine'
        Mock Write-Warning { }
        Get-MonitorNvdApiKey -Config $saved -ConfigPath $script:PlainPath | Should -BeExactly 'placeholder-key-92'
        Should -Invoke Write-Warning -Times 0 -Exactly
    }
}

Describe 'The text of Start-VersionMonitor.ps1 about the key' {
    BeforeAll { $script:MonitorText = Get-Content -LiteralPath $script:Monitor -Raw }

    It 'protects the key with the local machine scope' {
        $script:FunctionText['ConvertTo-MonitorProtectedText'] | Should -Match '\[System\.Security\.Cryptography\.DataProtectionScope\]::LocalMachine'
        $script:FunctionText['ConvertTo-MonitorProtectedText'] | Should -Not -Match 'ConvertFrom-SecureString'
    }

    It 'does not tell that another account cannot read a key that it just protected' {
        $script:MonitorText | Should -Not -MatchExactly 'Another account cannot read it\.'
        $script:MonitorText | Should -Match 'Each Windows account on this computer can read it'
    }

    It 'uses the key of the config only when NVD_API_KEY is not set' {
        $script:MonitorText | Should -Match 'if \(\$apiKey -and -not \$env:NVD_API_KEY\) \{ \$env:NVD_API_KEY = \$apiKey \}'
    }
}
