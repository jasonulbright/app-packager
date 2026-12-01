#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The Test buttons of Options, Test Connection reach the values of the window, and no nested closure loses a variable.
#>

BeforeAll {
    $script:AppScript = Join-Path $PSScriptRoot '..\start-apppackager.ps1'
    $t = $null; $e = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:AppScript, [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Initialize-OptionsTestSection' }, $false)
    if (-not $fn) { throw 'function Initialize-OptionsTestSection not found' }
    . ([scriptblock]::Create($fn.Extent.Text))

    # The click handlers are closures, so they see global functions only, as in the app.
    $script:Stubs = @{
        'Get-OptionsLiveText'           = { param($Context, $FieldId) "$($Context.Mark):$FieldId" }
        'Get-OptionsLiveSecret'         = { param($Context, $FieldId) "$($Context.Mark):$FieldId" }
        'Test-OptionsConfigMgrConnection' = { param($SiteCode, $Provider, $SqlServer, $SqlInstance, $SqlPort, $Database) "configmgr $SiteCode" }
        'Test-OptionsIntuneConnection'  = { param($TenantId, $ClientId, $ClientSecret) "intune $TenantId $ClientSecret" }
        'Get-OptionsWsusSetting'        = { param($Context) [pscustomobject]@{ ServerName = "$($Context.Mark):wsus" } }
        'Get-WsusServerStatus'          = { param($Settings) $Settings.ServerName }
        'Format-OptionsWsusStatus'      = { param($Status) [pscustomobject]@{ Connection = "wsus $Status" } }
        'Get-UserErrorText'             = { param($ErrorRecord, $Fallback) $ErrorRecord.Exception.Message }
        'Set-DialogBusyStatus'          = { param($Dialog, $Control, $Text) }
    }
    # A function of the same name that the test host already has comes back after the tests.
    $script:Earlier = @{}
    foreach ($name in $script:Stubs.Keys) {
        $found = Get-Item -Path "function:global:$name" -ErrorAction SilentlyContinue
        if ($found) { $script:Earlier[$name] = $found.ScriptBlock }
        Set-Item -Path "function:global:$name" -Value $script:Stubs[$name]
    }

    function New-TestEditor {
        $state = @{ Text = ''; Click = $null }
        $button = [pscustomobject]@{ IsEnabled = $true; State = $state }
        $button | Add-Member -MemberType ScriptMethod -Name Add_Click -Value { param($handler) $this.State.Click = $handler }
        [pscustomobject]@{ State = $state; Buttons = @{ run = $button }; Text = $null
            Set = { param($value) $state.Text = [string]$value }.GetNewClosure() }
    }

    function Invoke-TestClick {
        param([string]$Id)
        $page = @{ Editors = @{} }
        foreach ($key in 'test.configmgr', 'test.wsus', 'test.intune') { $page.Editors[$key] = New-TestEditor }
        $build = { param($p) Initialize-OptionsTestSection -Context @{ Mark = 'live'; Owner = $null; OnWsusStatus = $null } -Page $p }
        & $build $page
        & $page.Editors[$Id].State.Click
        [pscustomobject]@{ Text = $page.Editors[$Id].State.Text; Enabled = $page.Editors[$Id].Buttons.run.IsEnabled }
    }
}

AfterAll {
    foreach ($name in $script:Stubs.Keys) {
        if ($script:Earlier.ContainsKey($name)) { Set-Item -Path "function:global:$name" -Value $script:Earlier[$name] }
        else { Remove-Item -Path "function:global:$name" -ErrorAction SilentlyContinue }
    }
}

Describe 'Test Connection buttons' {
    It 'passes the values of the window to the <Id> test' -ForEach @(
        @{ Id = 'test.configmgr'; Expected = 'configmgr live:cm.siteCode' }
        @{ Id = 'test.wsus'; Expected = 'wsus live:wsus' }
        @{ Id = 'test.intune'; Expected = 'intune live:int.tenant live:int.secret' }
    ) {
        $result = Invoke-TestClick -Id $Id
        $result.Text | Should -BeExactly $Expected
        $result.Enabled | Should -BeTrue
    }

    It 'shows an error of the ConfigMgr test on its line and keeps the app open' {
        Set-Item -Path function:global:Test-OptionsConfigMgrConnection -Value { throw 'the site did not answer' }
        try {
            $result = Invoke-TestClick -Id 'test.configmgr'
            $result.Text | Should -Match 'the site did not answer'
            $result.Enabled | Should -BeTrue
        }
        finally { Set-Item -Path function:global:Test-OptionsConfigMgrConnection -Value $script:Stubs['Test-OptionsConfigMgrConnection'] }
    }
}

Describe 'Nested closures' {
    It 'loses no variable in the app script' {
        $found = @(& (Join-Path $PSScriptRoot 'Find-LostClosureVariable.ps1') -Path (Resolve-Path $script:AppScript).Path)
        @($found | ForEach-Object { 'line {0}: {1}' -f $_.Line, $_.Lost }) -join '; ' | Should -BeNullOrEmpty
    }
}
