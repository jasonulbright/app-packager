#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Pester 5.x tests for Invoke-AppPackagerWsus.ps1, the command line for the
    updates that AppPackager published to WSUS.

.DESCRIPTION
    The script runs in a child Windows PowerShell process because it ends with
    exit. No WSUS server is contacted: every case stops at the input checks or
    at the missing server.
#>

BeforeAll {
    $script:Script = Join-Path (Split-Path -Parent $PSScriptRoot) 'Invoke-AppPackagerWsus.ps1'
    function Invoke-WsusScript {
        param([string[]]$Arguments)
        $missing = Join-Path ([System.IO.Path]::GetTempPath()) ('no-preferences-' + [guid]::NewGuid().ToString('N') + '.json')
        # The child writes to its error stream when it refuses. With a Stop preference in the caller, Windows PowerShell 5.1
        # ends this call at the first line of that stream. The preference is Continue in this function only.
        $ErrorActionPreference = 'Continue'
        $output = & powershell.exe -NoProfile -NonInteractive -File $script:Script @Arguments -PreferencesPath $missing 2>&1
        [pscustomobject]@{ ExitCode = $LASTEXITCODE; Text = (($output | ForEach-Object { [string]$_ }) -join "`n") }
    }
}

Describe 'Invoke-AppPackagerWsus.ps1' {
    It 'is ASCII only' {
        $bytes = [System.IO.File]::ReadAllBytes($script:Script)
        @($bytes | Where-Object { $_ -gt 127 }).Count | Should -Be 0
    }

    It 'documents every command in its help' {
        $help = Get-Help $script:Script -Full | Out-String
        foreach ($name in 'List', 'Approve', 'ApproveRemoval', 'Decline', 'Expire', 'ExpireSuperseded', 'Remove', 'CleanUp', 'Export') { $help | Should -Match ('\b' + $name + '\b') }
    }

    It 'gives the exit code and the text of a refusal when the caller stops on errors' {
        $ErrorActionPreference = 'Stop'
        $r = Invoke-WsusScript -Arguments @('Expire', '-Server', 'wsus01.contoso.com')
        $r.ExitCode | Should -Be 1
        $r.Text | Should -Match 'needs -UpdateId'
    }

    It 'stops with exit code 1 when the command needs an update ID' {
        $r = Invoke-WsusScript -Arguments @('Expire', '-Server', 'wsus01.contoso.com')
        $r.ExitCode | Should -Be 1
        $r.Text | Should -Match 'needs -UpdateId'
    }

    It 'refuses a command that cannot be undone without -Yes' {
        foreach ($case in @(@('Expire', '-UpdateId', '11111111-2222-3333-4444-555555555555'), @('Remove', '-UpdateId', '11111111-2222-3333-4444-555555555555'), @('ExpireSuperseded'), @('CleanUp'))) {
            $r = Invoke-WsusScript -Arguments (@($case) + @('-Server', 'wsus01.contoso.com'))
            $r.ExitCode | Should -Be 1
            $r.Text | Should -Match ($case[0] + ' cannot be undone: add -Yes to run it')
        }
    }

    It 'goes past the -Yes check when -Yes is given' {
        $r = Invoke-WsusScript -Arguments @('ExpireSuperseded', '-Yes')
        $r.Text | Should -Not -Match 'cannot be undone'
        $r.Text | Should -Match 'No WSUS server'
    }

    It 'needs no -Yes with -WhatIf, so a preview changes nothing' {
        $r = Invoke-WsusScript -Arguments @('Remove', '-UpdateId', '11111111-2222-3333-4444-555555555555', '-WhatIf')
        $r.Text | Should -Not -Match 'cannot be undone'
        $r.Text | Should -Match 'No WSUS server'
    }

    It 'stops when an approval has no group' {
        $r = Invoke-WsusScript -Arguments @('Approve', '-UpdateId', '11111111-2222-3333-4444-555555555555')
        $r.ExitCode | Should -Be 1
        $r.Text | Should -Match 'needs -Group'
    }

    It 'stops when Export has no path' {
        (Invoke-WsusScript -Arguments @('Export', '-Server', 'wsus01.contoso.com')).Text | Should -Match 'needs -Path'
    }

    It 'refuses a deadline on a command that is not an approval' {
        $r = Invoke-WsusScript -Arguments @('Decline', '-UpdateId', '11111111-2222-3333-4444-555555555555', '-DeadlineUtc', '2027-01-15')
        $r.ExitCode | Should -Be 1
        $r.Text | Should -Match 'applies to Approve and ApproveRemoval only'
    }

    It 'names the missing server' {
        $r = Invoke-WsusScript -Arguments @('List')
        $r.ExitCode | Should -Be 1
        $r.Text | Should -Match 'No WSUS server'
    }

    It 'rejects an unknown command' {
        (Invoke-WsusScript -Arguments @('Explode')).ExitCode | Should -Not -Be 0
    }
}
