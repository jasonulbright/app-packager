#Requires -Version 5.1
# Headless probe for the WSUS Updates window: the columns, the buttons, the
# deadline box, and what each button calls. No WSUS server is contacted: the
# module functions are replaced by fakes that record their calls, and no
# window is shown.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$script:SharedStyleRootOverride = $root

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
Add-Type -Path (Join-Path $root 'Lib\ControlzEx.dll')
Add-Type -Path (Join-Path $root 'Lib\MahApps.Metro.dll')

$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
if ($errors) { throw ($errors.Message -join '; ') }
foreach ($name in @('Expand-SharedStyle', 'Get-SharedStyleXaml', 'Show-WsusPublishedUpdatesDialog', 'Show-WsusEditTextDialog', 'Get-UserErrorText')) {
    $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $false)
    if (-not $fn) { throw ('function not found: ' + $name) }
    # Global, the way the shell publishes its functions: a GetNewClosure
    # handler runs in a module whose scope chain ends at global.
    Set-Item -Path ('function:global:' + $name) -Value ([scriptblock]::Create($fn.Body.Extent.Text.Trim('{', '}')))
}
function global:Set-DialogChromeFromOwner { param($Dialog, $Owner) }
function global:Install-TitleBarDragFallback { param($Window) }
function global:Update-UiNow { }
function global:Set-DialogBusyStatus { param($Dialog, $Control, [string]$Text) $Control.Text = $Text }

$script:Calls = New-Object System.Collections.Generic.List[string]
$script:Answer = 'Yes'
$script:Messages = New-Object System.Collections.Generic.List[string]
function global:Show-ThemedMessage { param($Owner, $Title, $Message, $Buttons, $Icon) $script:Messages.Add($Title + '|' + $Message); $script:Answer }
function global:Get-WsusComputerGroupNames { param($Settings) @('All Computers', 'Pilot') }
function global:Get-WsusPublishedUpdates {
    param($Settings, [switch]$IncludeOtherPublishers)
    $script:Calls.Add('list other=' + [bool]$IncludeOtherPublishers)
    @(
        [pscustomobject]@{ PackageId = '11111111-0000-0000-0000-000000000001'; Title = 'Tool 2.0'; PackageType = 'Update'; Version = '2.0'; Revision = 2; CreatedText = '2026-12-01 10:00'; ApprovedFor = 'Pilot (deadline 2027-01-15 08:00 UTC)'; ApprovedGroups = 'Pilot'; Declined = $false; Superseded = $false; Expired = $false; IdentityTag = 'AppPackager:catalog:tool/default'; DescriptionText = 'Old text.'; Created = [datetime]'2026-12-01 10:00' }
        [pscustomobject]@{ PackageId = '11111111-0000-0000-0000-000000000002'; Title = 'Tool 1.0'; PackageType = 'Update'; Version = '1.0'; Revision = 1; CreatedText = '2026-11-01 10:00'; ApprovedFor = ''; ApprovedGroups = ''; Declined = $false; Superseded = $true; Expired = $false; IdentityTag = 'AppPackager:catalog:tool/default'; DescriptionText = ''; Created = [datetime]'2026-11-01 10:00' }
        [pscustomobject]@{ PackageId = '11111111-0000-0000-0000-000000000003'; Title = 'Tool 0.9'; PackageType = 'Update'; Version = '0.9'; Revision = 2; CreatedText = '2026-10-01 10:00'; ApprovedFor = ''; ApprovedGroups = ''; Declined = $true; Superseded = $true; Expired = $true; IdentityTag = 'AppPackager:catalog:tool/default'; DescriptionText = ''; Created = [datetime]'2026-10-01 10:00' }
    )
}
function global:Set-WsusPublishedUpdateState {
    param($Settings, [guid[]]$PackageId, [string]$Action, [string]$GroupName, [Nullable[datetime]]$DeadlineUtc = $null)
    $script:Calls.Add(('state {0} group={1} deadline={2} ids={3}' -f $Action, $GroupName, $(if ($null -ne $DeadlineUtc) { ([datetime]$DeadlineUtc).ToString('o') } else { 'none' }), @($PackageId).Count))
    @($PackageId | ForEach-Object { [pscustomobject]@{ PackageId = $_; Title = 'Tool'; Ok = $true; Message = '' } })
}
function global:Invoke-WsusExpireSuperseded { param($Settings, $PackageId, [switch]$IncludeOtherPublishers) $script:Calls.Add('expire-superseded'); @([pscustomobject]@{ PackageId = [guid]::NewGuid(); Title = 'Tool 1.0'; Ok = $true; Message = '' }) }
function global:Invoke-WsusServerCleanup { param($Settings) $script:Calls.Add('cleanup'); [pscustomobject]@{ Ok = $true; Message = '2 orphan folder(s) found, 2 removed (0.1 MB)' } }
function global:Update-WsusPublishedUpdateText { param($Settings, [guid]$PackageId, $Title, $Description) $script:Calls.Add('revise title=' + $Title); [pscustomobject]@{ Ok = $true; Message = 'revision 2 to 3' } }
function global:Export-WsusPublishedUpdateList { param($Updates, $Path) $script:Calls.Add('export'); $Path }

$checks = 0
$failures = @()
$assert = {
    param([bool]$Condition, [string]$Message)
    if ($Condition) { $script:checks += 1; Write-Host ('PASS  ' + $Message) }
    else { $script:failures += $Message; Write-Host ('FAIL  ' + $Message) }
}
$click = { param($Control) $Control.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
$settings = @{ ServerName = 'wsus01.contoso.com'; ApprovalGroup = 'Pilot' }

Show-WsusPublishedUpdatesDialog -Owner ([pscustomobject]@{}) -Settings $settings -Probe {
    param($p)
    & $p.Load
    $headers = @($p.Grid.Columns | ForEach-Object { [string]$_.Header })
    & $assert (($headers -join ',') -eq 'Title,Type,Created,Revision,Approved For,Declined,Superseded,Expired,Package ID') 'the grid shows the Revision column and the Approved For column'
    & $assert ($p.Grid.Items.Count -eq 3 -and $p.Summary.Text -like '3 update(s) on wsus01*') 'the grid lists the rows'
    $labels = @($p.Approve, $p.ApproveRemoval, $p.Decline, $p.Expire, $p.Remove, $p.ExpireSuperseded, $p.Edit, $p.CleanUp, $p.Export, $p.Catalog, $p.Refresh, $p.Close) | ForEach-Object { [string]$_.Content }
    & $assert (($labels -join '|') -eq 'Approve for Group|Approve for Removal|Decline|Expire|Remove|Expire Superseded|Edit Title and Description|Clean Up Server|Export CSV|Catalog Import|Refresh|Close') 'every button carries its Title Case label'
    $untipped = @($p.Approve, $p.ApproveRemoval, $p.Decline, $p.Expire, $p.Remove, $p.ExpireSuperseded, $p.Edit, $p.CleanUp, $p.Export, $p.Catalog, $p.Refresh, $p.Close, $p.Group, $p.Deadline) | Where-Object { -not $_.ToolTip }
    & $assert (@($untipped).Count -eq 0) 'every footer control has a tooltip'

    # No selection
    & $click $p.Approve
    & $assert ($p.Summary.Text -eq 'Select one or more updates first.') 'Approve with no selection asks for a selection'

    $p.Grid.SelectedItems.Clear()
    [void]$p.Grid.SelectedItems.Add($p.Grid.Items[0])

    # Deadline checks
    $p.Deadline.Text = 'next friday'
    & $click $p.Approve
    & $assert ($p.Summary.Text -like 'The deadline must be a UTC date and time*' -and -not ($script:Calls -match '^state')) 'a deadline that is not a date stops the approval'
    $p.Deadline.Text = '2027-01-15 08:00'
    & $click $p.Decline
    & $assert ($p.Summary.Text -like 'A deadline applies to Approve*' -and -not ($script:Calls -match '^state')) 'a deadline on Decline is refused'

    & $click $p.Approve
    & $assert ($script:Calls -contains 'state Approve group=Pilot deadline=2027-01-15T08:00:00.0000000Z ids=1') 'Approve for Group passes the group and the deadline as UTC'
    $script:Calls.Clear()
    $p.Deadline.Text = ''
    $p.Grid.SelectedItems.Clear(); [void]$p.Grid.SelectedItems.Add($p.Grid.Items[0])
    & $click $p.ApproveRemoval
    & $assert ($script:Calls -contains 'state ApproveRemoval group=Pilot deadline=none ids=1') 'Approve for Removal passes the action with no deadline'
    & $assert ($script:Messages[-1] -like 'Approve for Removal|*EXE installer carries no uninstall command*') 'Approve for Removal asks first and names the EXE limit'

    $script:Calls.Clear()
    $script:Answer = 'No'
    $p.Grid.SelectedItems.Clear(); [void]$p.Grid.SelectedItems.Add($p.Grid.Items[0])
    & $click $p.Expire
    & $click $p.Remove
    & $assert (-not ($script:Calls -match '^state')) 'answering No to the confirmation changes nothing'
    $script:Answer = 'Yes'
    $p.Grid.SelectedItems.Clear(); [void]$p.Grid.SelectedItems.Add($p.Grid.Items[0])
    & $click $p.Remove
    & $assert ($script:Calls -contains 'state Remove group=Pilot deadline=none ids=1' -and $script:Messages[-1] -like '*deletes its package folder*') 'Remove confirms and says that the package folder goes too'

    # Expire Superseded
    $script:Calls.Clear()
    & $click $p.ExpireSuperseded
    & $assert ($script:Calls -contains 'expire-superseded' -and $script:Messages[-1] -like 'Expire Superseded Updates|Expire 1 superseded update(s)*') 'Expire Superseded counts only the rows that are superseded and not expired'

    # Clean Up Server
    $script:Calls.Clear()
    & $click $p.CleanUp
    & $assert ($script:Calls -contains 'cleanup' -and $p.Summary.Text -like '2 orphan folder(s) found*') 'Clean Up Server runs and shows its summary'

    # Edit: one row only
    $p.Grid.SelectedItems.Clear()
    [void]$p.Grid.SelectedItems.Add($p.Grid.Items[0])
    [void]$p.Grid.SelectedItems.Add($p.Grid.Items[1])
    & $click $p.Edit
    & $assert ($p.Summary.Text -eq 'Select one update to edit.') 'Edit needs exactly one update'
    $p.Grid.SelectedItems.Clear()
    [void]$p.Grid.SelectedItems.Add($p.Grid.Items[2])
    & $click $p.Edit
    & $assert ($p.Summary.Text -eq 'An expired update cannot be revised.') 'Edit refuses an expired update'

    # Other publishers
    $script:Calls.Clear()
    $p.Other.IsChecked = $true
    & $p.Load
    & $assert ($script:Calls -contains 'list other=True') 'the other publishers box reloads the list with every publisher'
}

# The edit dialog
$edited = Show-WsusEditTextDialog -Owner ([pscustomobject]@{}) -Title 'Tool 2.0' -Description 'Old text.' -Probe {
    param($p)
    & $assert ($p.Title.Text -eq 'Tool 2.0' -and $p.Description.Text -eq 'Old text.' -and $p.Ok.Content -eq 'Revise' -and $p.Cancel.Content -eq 'Cancel') 'the edit window starts with the current title and description'
    $p.Title.Text = '  '
    & $click $p.Ok
    & $assert ($null -eq $p.State.Value) 'an empty title does not close the window with a value'
    $p.Title.Text = 'Tool Two'
    $p.Description.Text = 'New text.'
    & $click $p.Ok
}
& $assert ($edited.Title -eq 'Tool Two' -and $edited.Description -eq 'New text.') 'Revise returns the new title and description'

Write-Host ("`n{0} passed, {1} failed." -f $checks, $failures.Count)
exit ([int]($failures.Count -gt 0))
