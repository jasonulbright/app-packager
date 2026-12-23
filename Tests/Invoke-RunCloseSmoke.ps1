#Requires -Version 5.1
# Window probe for the Close While Running question. Builds the real dialog and answers it: the default answer is No,
# the Escape route and a close with no button give No, and only the Yes button gives Yes.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$script:SharedStyleRootOverride = $root

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Add-Type -Path (Join-Path $root 'Lib\ControlzEx.dll')
Add-Type -Path (Join-Path $root 'Lib\MahApps.Metro.dll')
Import-Module (Join-Path $root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking

$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
if ($errors) { throw ($errors.Message -join '; ') }
foreach ($name in @('Expand-SharedStyle', 'Get-SharedStyleXaml', 'Get-RunCloseQuestionText', 'Show-RunCloseQuestion')) {
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
    if (-not $fn) { throw "function $name not found" }
    Set-Item -Path ('function:global:' + $name) -Value ([scriptblock]::Create($fn.Body.Extent.Text.Trim('{', '}')))
}
function global:Install-TitleBarDragFallback { param($Window) }
function global:Set-DialogChromeFromOwner { param($Dialog, $Owner) }

$failures = @()
$check = { param([string]$Name, [bool]$Ok) if (-not $Ok) { $script:failures += $Name }; '{0} {1}' -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name }
$click = { param($Button) $Button.RaiseEvent((New-Object System.Windows.RoutedEventArgs ([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }

$structure = $null
$answerNo = Show-RunCloseQuestion -Owner $null -Probe {
    param($p)
    $script:structure = @{
        Title = [string]$p.Dialog.Title; Text = [string]$p.Text.Text
        YesDefault = [bool]$p.Yes.IsDefault; NoDefault = [bool]$p.No.IsDefault; NoCancel = [bool]$p.No.IsCancel; YesCancel = [bool]$p.Yes.IsCancel
        YesTip = [string]$p.Yes.ToolTip; NoTip = [string]$p.No.ToolTip; YesLabel = [string]$p.Yes.Content; NoLabel = [string]$p.No.Content
    }
    & $click $p.No
}
& $check 'title is Close While Running' ($structure.Title -ceq 'Close While Running')
& $check 'text names the run, the stop and the unfinished publish' ($structure.Text -like '*A run is in progress.*the run stops*A publish can stay incomplete.*Do you want to close the window?')
& $check 'No is the default button and the cancel button' ($structure.NoDefault -and $structure.NoCancel)
& $check 'Yes is not the default button and not the cancel button' (-not $structure.YesDefault -and -not $structure.YesCancel)
& $check 'both buttons have a tooltip' ($structure.YesTip -and $structure.NoTip)
& $check 'labels are Title Case words' ($structure.YesLabel -ceq 'Yes' -and $structure.NoLabel -ceq 'No')
& $check 'a click on No answers false' ($answerNo -eq $false)

$answerYes = Show-RunCloseQuestion -Owner $null -Probe { param($p) & $click $p.Yes }
& $check 'a click on Yes answers true' ($answerYes -eq $true)

$answerClose = Show-RunCloseQuestion -Owner $null -Probe { param($p) $p.Dialog.Close() }
& $check 'a close with no button answers false' ($answerClose -eq $false)

# The answer of an earlier dialog does not stay for the next one.
$answerAgain = Show-RunCloseQuestion -Owner $null -Probe { param($p) $p.Dialog.Close() }
& $check 'the answer Yes of an earlier dialog is not kept' ($answerAgain -eq $false)

if ($failures.Count) { throw ('Close question probe failed: ' + ($failures -join '; ')) }
'Close question probe passed.'
