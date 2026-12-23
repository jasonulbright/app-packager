#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The state files of the PowerShell app (history, preferences, caches): atomic writes, the last good copy, the lock,
    and the Cancel record of One Click.

.DESCRIPTION
    Every file is under TestDrive and LOCALAPPDATA points there, so no test touches the profile. No window, no ConfigMgr.
#>

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking
    Import-Module (Join-Path $PSScriptRoot 'AppPackagerCommon.psd1') -Force -DisableNameChecking
    Import-Module (Join-Path $PSScriptRoot 'AppPackagerOneClick.psd1') -Force -DisableNameChecking
    $script:LocalBefore = $env:LOCALAPPDATA
    $script:SiteBefore = $env:APP_PACKAGER_SITE
}

AfterAll {
    $env:LOCALAPPDATA = $script:LocalBefore
    $env:APP_PACKAGER_SITE = $script:SiteBefore
    Set-RunState -State $null
}

Describe 'Write-TextFileAtomic' {
    BeforeEach { $script:File = Join-Path $TestDrive ('state-' + [guid]::NewGuid().ToString('N') + '.json') }

    It 'writes a new file and leaves no temp file' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 1
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.*.tmp')).Count | Should -Be 0
    }
    It 'keeps the file that it replaces as the last good copy' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 2
        (Get-Content -LiteralPath ($script:File + '.bak') -Raw | ConvertFrom-Json).a | Should -Be 1
    }
    It 'writes UTF-8 with a byte order mark' {
        Write-TextFileAtomic -Path $script:File -Text 'x'
        $bytes = [System.IO.File]::ReadAllBytes($script:File)
        $bytes[0] | Should -Be 0xEF
        $bytes[1] | Should -Be 0xBB
        $bytes[2] | Should -Be 0xBF
    }
    It 'leaves the old file when the swap fails' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        $hold = [System.IO.File]::Open($script:File, 'Open', 'Read', 'None')
        try { { Write-TextFileAtomic -Path $script:File -Text '{"a":2}' } | Should -Throw }
        finally { $hold.Dispose() }
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 1
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.*.tmp')).Count | Should -Be 0
    }
}

Describe 'Read-JsonFileLastGood' {
    BeforeEach { $script:File = Join-Path $TestDrive ('read-' + [guid]::NewGuid().ToString('N') + '.json') }

    It 'gives $null for a file that is not there' {
        Read-JsonFileLastGood -Path $script:File | Should -BeNullOrEmpty
    }
    It 'reads a good file' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":5}'
        (Read-JsonFileLastGood -Path $script:File).a | Should -Be 5
    }
    It 'returns the last good copy for a cut file, keeps the cut file for a person, and puts the good copy back' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        [System.IO.File]::WriteAllText($script:File, '{"a":')
        (Read-JsonFileLastGood -Path $script:File).a | Should -Be 1
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*')).Count | Should -Be 1
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 1
    }
    It 'swaps the good copy in through a temp file and keeps the unreadable file unchanged beside the path' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        [System.IO.File]::WriteAllText($script:File, '{"a":')
        (Read-JsonFileLastGood -Path $script:File).a | Should -Be 1
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter '*.tmp').Count | Should -Be 0
        $aside = @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*'))
        $aside.Count | Should -Be 1
        [System.IO.File]::ReadAllText($aside[0].FullName) | Should -Be '{"a":'
    }
    It 'keeps a file that another window saved while the recovery waited for the lock' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        [System.IO.File]::WriteAllText($script:File, '{"a":')
        $flag = $script:File + '.held'
        $job = Start-Job -ArgumentList (Get-Module SuiteCommon).Path, (Get-Module AppPackagerCommon).Path, $script:File, $flag -ScriptBlock {
            param($Suite, $Module, $File, $Flag)
            Import-Module $Suite -DisableNameChecking
            Import-Module $Module -DisableNameChecking
            $lock = Enter-SuiteFileLock -Path $File -TimeoutMs 5000
            Set-Content -LiteralPath $Flag -Value 'held'
            Start-Sleep -Milliseconds 700
            Write-TextFileAtomic -Path $File -Text '{"a":9}'
            Exit-SuiteFileLock -Lock $lock
        }
        try {
            $waited = [System.Diagnostics.Stopwatch]::StartNew()
            while (-not (Test-Path -LiteralPath $flag) -and $waited.Elapsed.TotalSeconds -lt 30) { Start-Sleep -Milliseconds 50 }
            Test-Path -LiteralPath $flag | Should -BeTrue
            (Read-JsonFileLastGood -Path $script:File).a | Should -Be 9
        }
        finally { $job | Wait-Job -Timeout 30 | Out-Null; $job | Remove-Job -Force }
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 9
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*')).Count | Should -Be 0
    }
    It 'moves no file and reads the good copy while another program holds the lock past the wait' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        [System.IO.File]::WriteAllText($script:File, '{"a":')
        $flag = $script:File + '.held'
        $job = Start-Job -ArgumentList (Get-Module SuiteCommon).Path, $script:File, $flag -ScriptBlock {
            param($Suite, $File, $Flag)
            Import-Module $Suite -DisableNameChecking
            $lock = Enter-SuiteFileLock -Path $File -TimeoutMs 5000
            Set-Content -LiteralPath $Flag -Value 'held'
            Start-Sleep -Seconds 5
            Exit-SuiteFileLock -Lock $lock
        }
        try {
            $waited = [System.Diagnostics.Stopwatch]::StartNew()
            while (-not (Test-Path -LiteralPath $flag) -and $waited.Elapsed.TotalSeconds -lt 30) { Start-Sleep -Milliseconds 50 }
            (Read-JsonFileLastGood -Path $script:File).a | Should -Be 1
            [System.IO.File]::ReadAllText($script:File) | Should -Be '{"a":'
            @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*')).Count | Should -Be 0
        }
        finally { $job | Wait-Job -Timeout 30 | Out-Null; $job | Remove-Job -Force }
    }
    It 'gives $null for an empty file with no good copy, and keeps the empty file beside the path' {
        [System.IO.File]::WriteAllText($script:File, '')
        Read-JsonFileLastGood -Path $script:File | Should -BeNullOrEmpty
        @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*')).Count | Should -Be 1
    }
    It 'does not call a file that another program holds for a moment a corrupt file' {
        Write-TextFileAtomic -Path $script:File -Text '{"a":1}'
        Write-TextFileAtomic -Path $script:File -Text '{"a":2}'
        $hold = [System.IO.File]::Open($script:File, 'Open', 'Read', 'None')
        try {
            (Read-JsonFileLastGood -Path $script:File).a | Should -Be 1
            @(Get-ChildItem -LiteralPath (Split-Path $script:File) -Filter ((Split-Path $script:File -Leaf) + '.corrupt-*')).Count | Should -Be 0
        }
        finally { $hold.Dispose() }
        (Get-Content -LiteralPath $script:File -Raw | ConvertFrom-Json).a | Should -Be 2
    }
}

Describe 'The history file' {
    BeforeEach {
        $env:LOCALAPPDATA = Join-Path $TestDrive ('local-' + [guid]::NewGuid().ToString('N'))
        $env:APP_PACKAGER_SITE = $null
        New-Item -ItemType Directory -Path $env:LOCALAPPDATA -Force | Out-Null
        Set-RunState -State $null
    }

    It 'saves through a temp file and reads back' {
        Save-PackagerHistory -History @{ 'package-a' = @{ LastKnownVersion = '1.0' } }
        (Read-PackagerHistory)['package-a'].LastKnownVersion | Should -Be '1.0'
    }
    It 'reads the last good copy when the file is cut, and does not return an empty table' {
        Save-PackagerHistory -History @{ 'package-a' = @{ LastKnownVersion = '1.0' } }
        Save-PackagerHistory -History @{ 'package-a' = @{ LastKnownVersion = '2.0' } }
        [System.IO.File]::WriteAllText((Get-PackagerHistoryPath), '{"package-a":{"LastKn')
        (Read-PackagerHistory)['package-a'].LastKnownVersion | Should -Be '1.0'
    }
    It 'does not return an empty table while another program holds the file, and no change replaces the history' {
        Save-PackagerHistory -History @{ 'package-a' = @{ LastKnownVersion = '1.0' } }
        $hold = [System.IO.File]::Open((Get-PackagerHistoryPath), 'Open', 'Read', 'None')
        try {
            { Read-PackagerHistory } | Should -Throw '*in use by another program*'
            { Update-PackagerHistory -PackagerName 'package-b' -Event Checked -Version '2.0' } | Should -Throw '*in use by another program*'
        }
        finally { $hold.Dispose() }
        $after = Read-PackagerHistory
        $after['package-a'].LastKnownVersion | Should -Be '1.0'
        $after.ContainsKey('package-b') | Should -BeFalse
    }
    It 'keeps both changes when two runs change the file at the same time' {
        $path = Get-PackagerHistoryPath
        $module = (Get-Module AppPackagerCommon).Path
        $suite = (Get-Module SuiteCommon).Path
        $jobs = foreach ($name in 'package-one', 'package-two') {
            Start-Job -ArgumentList $module, $suite, $env:LOCALAPPDATA, $name -ScriptBlock {
                param($Module, $Suite, $Local, $Name)
                $env:LOCALAPPDATA = $Local
                Import-Module $Suite -DisableNameChecking
                Import-Module $Module -DisableNameChecking
                1..25 | ForEach-Object { Update-PackagerHistoryData -Arguments @{ Name = $Name; N = $_ } -Change { param($h, $a) $h[$a.Name] = @{ LastKnownVersion = [string]$a.N } } }
            }
        }
        $jobs | Wait-Job -Timeout 120 | Out-Null
        $jobs | Receive-Job -ErrorAction SilentlyContinue | Out-Null
        $jobs | Remove-Job -Force
        $final = Read-PackagerHistory
        $final['package-one'].LastKnownVersion | Should -Be '25'
        $final['package-two'].LastKnownVersion | Should -Be '25'
        @(Get-ChildItem -LiteralPath (Split-Path $path) -Filter '*.corrupt-*').Count | Should -Be 0
    }
    It 'writes a Cancel record while the run is aborted, and Update-PackagerHistory does not' {
        $state = [hashtable]::Synchronized(@{ CancelRequested = $true; Aborted = $true })
        Set-RunState -State $state
        Update-PackagerHistoryData -Arguments @{ Name = 'package-a' } -Change { param($h, $a) [void](Set-OneClickPublishCancelled -History $h -PackagerName $a.Name -Destination 'ConfigMgr' -Version '1.2.3') }
        (Read-PackagerHistory)['package-a'].PublishCancelled.ConfigMgr.Version | Should -Be '1.2.3'
        Update-PackagerHistory -PackagerName 'package-b' -Event Checked -Version '9.9'
        (Read-PackagerHistory).ContainsKey('package-b') | Should -BeFalse
    }
}

Describe 'The Cancel record of One Click' {
    BeforeEach { $script:History = @{} }

    It 'is read back for the same destination and instance, and for no other' {
        [void](Set-OneClickPublishCancelled -History $script:History -PackagerName 'package-a' -Destination 'ConfigMgr' -Version '2.0' -Instance 'MCM')
        $entry = $script:History['package-a']
        (Get-OneClickPublishCancelled -HistoryEntry $entry -Destination 'ConfigMgr' -Instance 'MCM').Version | Should -Be '2.0'
        Get-OneClickPublishCancelled -HistoryEntry $entry -Destination 'Intune' -Instance '' | Should -BeNullOrEmpty
        Get-OneClickPublishCancelled -HistoryEntry $entry -Destination 'ConfigMgr' -Instance 'OTH' | Should -BeNullOrEmpty
    }
    It 'sets no publish receipt, so the version is not counted as published' {
        [void](Set-OneClickPublishCancelled -History $script:History -PackagerName 'package-a' -Destination 'ConfigMgr' -Version '2.0' -Instance 'MCM')
        Get-OneClickPublishedVersion -HistoryEntry $script:History['package-a'] -Destination 'ConfigMgr' -Instance 'MCM' | Should -BeNullOrEmpty
        $script:History['package-a']['LastResult'] | Should -Be 'Cancelled'
    }
    It 'is removed by a complete publish of the destination' {
        [void](Set-OneClickPublishCancelled -History $script:History -PackagerName 'package-a' -Destination 'ConfigMgr' -Version '2.0' -Instance 'MCM')
        [void](Set-OneClickPublishedVersion -History $script:History -PackagerName 'package-a' -Destination 'ConfigMgr' -Version '2.0' -Id 'x' -Instance 'MCM')
        Get-OneClickPublishCancelled -HistoryEntry $script:History['package-a'] -Destination 'ConfigMgr' -Instance 'MCM' | Should -BeNullOrEmpty
    }
}

Describe 'New-IntuneWinPackage and Cancel' {
    BeforeEach {
        $script:Dir = Join-Path $TestDrive ('iw-' + [guid]::NewGuid().ToString('N'))
        $script:Content = Join-Path $script:Dir 'content'
        New-Item -ItemType Directory -Path $script:Content -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:Content 'install.bat') -Value '@echo off' -Encoding Ascii
        # A tool that starts a child of its own and waits for it, as the real tool does.
        $script:Marker = 'iwcancel' + [guid]::NewGuid().ToString('N').Substring(0, 8)
        $script:Tool = Join-Path $script:Dir 'IntuneWinAppUtil.cmd'
        Set-Content -LiteralPath $script:Tool -Encoding Ascii -Value @(
            '@echo off'
            ('powershell.exe -NoProfile -Command "Start-Sleep 60 # {0}"' -f $script:Marker)
        )
        $script:State = [hashtable]::Synchronized(@{ CancelRequested = $false; Aborted = $false; DoneCount = 0; TotalCount = 0 })
        Set-RunState -State $script:State
        # The signer check of the tool is covered where it is made; here the tool is a script that stands in for it.
        Mock -ModuleName AppPackagerCommon Assert-InstallerTrust { }
    }
    AfterEach {
        Set-RunState -State $null
        [void](Stop-RunChildren)
    }

    It 'ends the tool and its child within seconds and throws the cancel error' {
        if (-not ('StateFilesTestCanceller' -as [type])) {
            Add-Type -TypeDefinition @'
using System.Collections;
using System.Threading;
public static class StateFilesTestCanceller {
    public static void After(Hashtable state, int milliseconds) {
        ThreadPool.QueueUserWorkItem(delegate { Thread.Sleep(milliseconds); state["CancelRequested"] = true; });
    }
}
'@
        }
        [StateFilesTestCanceller]::After($script:State, 3000)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $thrown = $null
        try { New-IntuneWinPackage -ToolPath $script:Tool -ContentFolder $script:Content -SetupFile 'install.bat' -OutputFolder (Join-Path $script:Dir 'out') -TimeoutSec 120 }
        catch { $thrown = $_.Exception }
        $clock.Stop()
        $thrown | Should -BeOfType ([System.OperationCanceledException])
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 15
        Start-Sleep -Milliseconds 800
        $left = @(Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe'" | Where-Object { $_.CommandLine -like ('*' + $script:Marker + '*') })
        $left.Count | Should -Be 0
    }
}
