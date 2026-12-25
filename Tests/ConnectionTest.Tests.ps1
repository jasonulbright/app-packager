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
        'Get-OptionsSiteDatabaseSignIn' = { param($Context) $null }
        'Test-OptionsConfigMgrConnection' = { param($SiteCode, $Provider, $SqlServer, $SqlInstance, $SqlPort, $Database) "configmgr $SiteCode" }
        'Test-OptionsIntuneConnection'  = { param($TenantId, $ClientId, $ClientSecret, $Cloud) "intune $TenantId $ClientSecret $Cloud" }
        'Get-OptionsWsusSetting'        = { param($Context) [pscustomobject]@{ ServerName = "$($Context.Mark):wsus" } }
        'Get-WsusServerStatus'          = { param($Settings) $Settings.ServerName }
        'Format-OptionsWsusStatus'      = { param($Status) [pscustomobject]@{ Connection = "wsus $Status" } }
        'Get-UserErrorText'             = { param($ErrorRecord, $Fallback) $ErrorRecord.Exception.Message }
        'Set-DialogBusyStatus'          = { param($Dialog, $Control, $Text) }
    }
    # A function of the same name that the test host already has comes back after the tests.
    $script:Earlier = @{}
    foreach ($name in $script:Stubs.Keys) {
        $found = Get-Item -Path "function:$name" -ErrorAction SilentlyContinue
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
        else {
            # Remove-Item with a scope name in a function path removes nothing and gives no error. The path without the
            # scope name removes the nearest function of that name, so the loop ends when the global function is gone.
            $tries = 0
            while ((Test-Path -Path "function:global:$name") -and $tries -lt 5) {
                Remove-Item -Path "function:$name" -Force -ErrorAction SilentlyContinue
                $tries++
            }
        }
    }
}

Describe 'Test Connection buttons' {
    It 'passes the values of the window to the <Id> test' -ForEach @(
        @{ Id = 'test.configmgr'; Expected = 'configmgr live:cm.siteCode' }
        @{ Id = 'test.wsus'; Expected = 'wsus live:wsus' }
        @{ Id = 'test.intune'; Expected = 'intune live:int.tenant live:int.secret live:int.cloud' }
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

Describe 'Test-OptionsIntuneConnection cloud routing' {
    BeforeAll {
        $t = $null; $e = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:AppScript, [ref]$t, [ref]$e)
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-OptionsIntuneConnection' }, $false)
        if (-not $fn) { throw 'function Test-OptionsIntuneConnection not found' }
        $script:RealIntuneTest = [scriptblock]::Create($fn.Extent.Text.Replace('function Test-OptionsIntuneConnection', 'function Invoke-RealOptionsIntuneTest'))
        . $script:RealIntuneTest
    }

    It 'passes <Expected> to Get-MsGraphToken for Cloud=<CloudValue>' -ForEach @(
        @{ CloudValue = 'USGov';      Expected = 'USGov' }
        @{ CloudValue = 'usgov';      Expected = 'USGov' }
        @{ CloudValue = 'USGovDoD';   Expected = 'USGovDoD' }
        @{ CloudValue = 'Commercial'; Expected = 'Commercial' }
        @{ CloudValue = '';           Expected = 'Commercial' }
        @{ CloudValue = 'Unknown';    Expected = 'Commercial' }
    ) {
        $global:connTestCloud = $null
        function Get-MsGraphToken { param($TenantId, $ClientId, $ClientSecret, $Cloud) $global:connTestCloud = $Cloud; 'tok' }
        $msg = Invoke-RealOptionsIntuneTest -TenantId 't' -ClientId 'c' -ClientSecret 's' -Cloud $CloudValue
        $msg | Should -Match 'issued a Microsoft Graph token'
        $global:connTestCloud | Should -BeExactly $Expected
    }
}

Describe 'Nested closures' {
    It 'loses no variable in the app script' {
        $found = @(& (Join-Path $PSScriptRoot 'Find-LostClosureVariable.ps1') -Path (Resolve-Path $script:AppScript).Path)
        @($found | ForEach-Object { 'line {0}: {1}' -f $_.Line, $_.Lost }) -join '; ' | Should -BeNullOrEmpty
    }
}
