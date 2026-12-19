#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    A dialog helper puts no object into the output of the function that calls it (Q-241, issue 192).

.DESCRIPTION
    Set-DialogChromeFromOwner called ThemeManager.ChangeTheme without a cast to [void]. ChangeTheme returns the theme, so the theme was
    written to the output of every dialog function. Show-WsusPasswordPrompt returned the theme and the SecureString as one array. The
    Import PFX action then passed an array where WSUS needs a SecureString, and the call to Dispose on the password failed. The startup
    call of ChangeTheme printed the theme to the console. The cases run the real function in an STA runspace (no window is shown) and
    check every call of ChangeTheme in the launcher.
#>

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    $script:StartPath = Join-Path $script:Root 'start-apppackager.ps1'
    $t = $null; $e = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:StartPath, [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }

    function Invoke-StaScript {
        param([string]$Script, [object[]]$Argument)
        $runspace = [runspacefactory]::CreateRunspace()
        $runspace.ApartmentState = 'STA'
        $runspace.ThreadOptions = 'ReuseThread'
        $runspace.Open()
        $shell = [powershell]::Create()
        $shell.Runspace = $runspace
        try {
            [void]$shell.AddScript($Script)
            foreach ($a in $Argument) { [void]$shell.AddArgument($a) }
            $result = $shell.Invoke()
            if ($shell.HadErrors) { throw (($shell.Streams.Error | ForEach-Object { $_.ToString() }) -join '; ') }
            return $result
        }
        finally { $shell.Dispose(); $runspace.Dispose() }
    }
}

Describe 'ThemeManager.ChangeTheme in the launcher' {
    It 'is never left to write its result to the output' {
        $calls = @($script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Value -eq 'ChangeTheme' }, $true))
        $calls.Count | Should -BeGreaterThan 3
        foreach ($call in $calls) {
            $parent = $call.Parent
            $quiet = ($parent -is [System.Management.Automation.Language.ConvertExpressionAst] -and $parent.Type.TypeName.Name -eq 'void') -or
                $parent -is [System.Management.Automation.Language.AssignmentStatementAst]
            if (-not $quiet -and $parent -is [System.Management.Automation.Language.CommandExpressionAst] -and $parent.Parent -is [System.Management.Automation.Language.PipelineAst]) {
                $elements = @($parent.Parent.PipelineElements)
                $quiet = ($elements.Count -gt 1 -and $elements[-1] -is [System.Management.Automation.Language.CommandAst] -and $elements[-1].GetCommandName() -eq 'Out-Null')
            }
            $quiet | Should -BeTrue -Because ('line {0}: {1}' -f $call.Extent.StartLineNumber, $call.Extent.Text)
        }
    }
}

Describe 'Set-DialogChromeFromOwner' {
    It 'writes nothing to the output and gives the dialog the theme of the owner' {
        $function = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Set-DialogChromeFromOwner' }, $true)
        $function | Should -Not -BeNullOrEmpty
        $script = @'
param($Root, $FunctionText)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
foreach ($n in 'Microsoft.Xaml.Behaviors', 'ControlzEx', 'MahApps.Metro') { [void][System.Reflection.Assembly]::LoadFrom((Join-Path $Root "Lib\$n.dll")) }
Invoke-Expression $FunctionText
$xaml = @"
<Controls:MetroWindow xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" xmlns:Controls="clr-namespace:MahApps.Metro.Controls;assembly=MahApps.Metro" Width="200" Height="100">
<Window.Resources><ResourceDictionary><ResourceDictionary.MergedDictionaries>
<ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Controls.xaml" />
<ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Fonts.xaml" />
<ResourceDictionary Source="pack://application:,,,/MahApps.Metro;component/Styles/Themes/Dark.Steel.xaml" />
</ResourceDictionary.MergedDictionaries></ResourceDictionary></Window.Resources><Grid/></Controls:MetroWindow>
"@
function New-TestWindow { [xml]$x = $xaml; [System.Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $x)) }
$owner = New-TestWindow
$dialog = New-TestWindow
[void][ControlzEx.Theming.ThemeManager]::Current.ChangeTheme($owner, 'Dark.Steel')
# A handle makes the owner usable as an owner without showing it.
[void](New-Object System.Windows.Interop.WindowInteropHelper $owner).EnsureHandle()
$output = @(Set-DialogChromeFromOwner -Dialog $dialog -Owner $owner)
$result = [pscustomobject]@{ Count = $output.Count; Types = (($output | ForEach-Object { $_.GetType().Name }) -join ','); Theme = [string][ControlzEx.Theming.ThemeManager]::Current.DetectTheme($dialog).Name }
$dialog.Close(); $owner.Close()
$result
'@
        $result = @(Invoke-StaScript -Script $script -Argument @($script:Root, $function.Extent.Text))
        $result.Count | Should -Be 1
        $result[0].Count | Should -Be 0 -Because ('output types: ' + $result[0].Types)
        $result[0].Theme | Should -Be 'Dark.Steel'
    }
}
