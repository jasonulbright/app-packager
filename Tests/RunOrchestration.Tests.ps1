#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    One run at a time, a window that stays free, and a close that asks: the entry points of start-apppackager.ps1.

.DESCRIPTION
    The functions are lifted out of the script by AST and run against stand-ins for the window controls. A second group
    reads the script text for the places that a lifted function cannot reach (the handlers). No window and no ConfigMgr.
#>

BeforeAll {
    Add-Type -AssemblyName PresentationFramework
    $script:Root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $script:Root 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking -Global
    $script:Text = Get-Content -LiteralPath (Join-Path $script:Root 'start-apppackager.ps1') -Raw
    $t = $null; $e = $null
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:Root 'start-apppackager.ps1'), [ref]$t, [ref]$e)
    if ($e) { throw ($e.Message -join '; ') }
    function script:Get-FunctionText {
        param([string]$Name)
        $n = $Name
        $fn = $script:Ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }.GetNewClosure(), $false)
        if (-not $fn) { throw "function $n not found" }
        $fn.Extent.Text
    }
}

Describe 'Open-ExternalUrl' {
    BeforeAll { foreach ($n in 'Open-ExternalUrl') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    BeforeEach {
        $script:Opened = @(); $script:Logged = @()
        function Add-LogLine { param([string]$Message) $script:Logged += $Message }
        function Get-UserErrorText { param($ErrorRecord, $Fallback) $Fallback }
        function Start-Process { param([Parameter(Position = 0)]$FilePath) $script:Opened += $FilePath }
    }
    It 'opens an https address' {
        Open-ExternalUrl -Url 'https://github.com/example/app/releases/tag/v1.2.3'
        $script:Opened | Should -Be @('https://github.com/example/app/releases/tag/v1.2.3')
    }
    It 'refuses <Name>' -ForEach @(
        @{ Name = 'http'; Url = 'http://example.com/' }
        @{ Name = 'a file path'; Url = 'C:\Windows\System32\calc.exe' }
        @{ Name = 'a file address'; Url = 'file:///C:/Windows/System32/calc.exe' }
        @{ Name = 'an address with user info'; Url = 'https://user@evil.example/' }
        @{ Name = 'text that only starts like an address'; Url = 'https://' }
        @{ Name = 'an empty string'; Url = '' }
        @{ Name = 'a program name'; Url = 'cmd.exe /c calc' }
    ) {
        Open-ExternalUrl -Url $Url
        $script:Opened.Count | Should -Be 0
        $script:Logged.Count | Should -Be 1
    }
    It 'sends no vendor or release address to Start-Process by hand' {
        $text = Get-FunctionText -Name 'Open-UpdateReleasePage'
        $text | Should -Not -Match 'Start-Process'
        $text | Should -Match 'Open-ExternalUrl'
        $script:Text | Should -Not -Match 'Start-Process \$url'
        $script:Text | Should -Match '(?s)\$url = \[string\]\$row\.VendorURL.{0,200}Open-ExternalUrl -Url \$url'
    }
}

Describe 'The busy check' {
    BeforeAll { foreach ($n in 'Test-PipelineBusy', 'Test-RunActive', 'Test-RunStartBlocked') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    BeforeEach {
        $script:BgState = $null; $script:CmImportRunning = $false; $script:DiscoveryJob = $null; $script:UiRun = $null
        $script:Logged = @()
        $script:txtStatus = [pscustomobject]@{ Text = '' }
        $txtStatus = $script:txtStatus
        function Add-LogLine { param([string]$Message) $script:Logged += $Message }
    }
    It 'is free when nothing runs' {
        Test-PipelineBusy | Should -BeFalse
        Test-RunActive | Should -BeFalse
        Test-RunStartBlocked -Name 'Stage' | Should -BeFalse
    }
    It 'counts a loop on the window thread as busy' {
        $script:UiRun = @{ CancelRequested = $false }
        Test-PipelineBusy | Should -BeTrue
        Test-RunActive | Should -BeTrue
    }
    It 'counts a background run as busy' {
        $script:BgState = @{ Done = $false }
        Test-PipelineBusy | Should -BeTrue
        Test-RunActive | Should -BeTrue
    }
    It 'does not count a discovery scan as a run that writes' {
        $script:DiscoveryJob = [pscustomobject]@{ Name = 'job' }
        Test-PipelineBusy | Should -BeTrue
        Test-RunActive | Should -BeFalse
    }
    It 'says why a start is refused' {
        $script:BgState = @{ Done = $false }
        Test-RunStartBlocked -Name 'Stage' | Should -BeTrue
        $script:Logged | Should -Be @('Stage: another run is in progress. Wait for it to finish.')
        $script:txtStatus.Text | Should -Be 'Another run is in progress.'
    }
}

Describe 'A second start while a run is in flight' {
    BeforeAll { foreach ($n in 'Test-PipelineBusy', 'Invoke-MultiAppPipeline', 'Invoke-AdHocPipeline') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    BeforeEach {
        $script:BgState = @{ Done = $false; Marker = 'first' }
        $script:CmImportRunning = $false; $script:DiscoveryJob = $null; $script:UiRun = $null
        $script:BgTimer = 'timer of the first run'; $script:BgPS = 'shell of the first run'
        $script:Logged = @(); $script:Stopped = 0
        $script:txtStatus = [pscustomobject]@{ Text = '' }
        $txtStatus = $script:txtStatus
        function Add-LogLine { param([string]$Message) $script:Logged += $Message }
        function Stop-SuiteBgWork { $script:Stopped++ }
        function Initialize-BackgroundWorker { throw 'The worker must not start.' }
    }
    It 'Invoke-MultiAppPipeline refuses, and leaves the state, the timer and the shell of the first run' {
        (Invoke-MultiAppPipeline -Operation Stage -Rows @([pscustomobject]@{ Script = 'package-a.ps1' }) -Context @{}) | Should -BeFalse
        $script:BgState.Marker | Should -Be 'first'
        $script:BgTimer | Should -Be 'timer of the first run'
        $script:BgPS | Should -Be 'shell of the first run'
        $script:Stopped | Should -Be 0
        $script:Logged | Should -Be @('Stage: another run is in progress. Wait for it to finish.')
    }
    It 'Invoke-AdHocPipeline refuses in the same way' {
        (Invoke-AdHocPipeline -Jobs @(@{ Action = 'Stage' }) -Context @{}) | Should -BeFalse
        $script:BgState.Marker | Should -Be 'first'
        $script:BgTimer | Should -Be 'timer of the first run'
        $script:Stopped | Should -Be 0
    }
    It 'also refuses while a loop on the window thread runs' {
        $script:BgState = $null
        $script:UiRun = @{ CancelRequested = $false }
        (Invoke-MultiAppPipeline -Operation CheckLatest -Rows @([pscustomobject]@{ Script = 'package-a.ps1' }) -Context @{}) | Should -BeFalse
        $script:Stopped | Should -Be 0
    }
    It 'no longer stops a run in flight to make room' {
        $text = Get-FunctionText -Name 'Invoke-MultiAppPipeline'
        $text | Should -Not -Match 'Stop-SuiteBgWork -PowerShell'
    }
}

Describe 'Every handler that starts a run asks first' {
    It 'has the check at the top of <Name>' -ForEach @(
        @{ Name = 'Add Installer'; Pattern = '\$btnAddInstaller\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'Check Latest'; Pattern = '\$btnCheckLatest\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'Stage'; Pattern = '\$btnStage\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'Publish'; Pattern = '(?s)function Start-PublishRun \{.{0,600}?if \(Test-RunStartBlocked' }
        @{ Name = 'WSUS Updates'; Pattern = '\$btnWsusUpdates\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'Check CVEs'; Pattern = '\$btnCheckCve\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'One Click'; Pattern = '\$btnFullRun\.Add_Click\(\{\s+if \(Test-RunStartBlocked' }
        @{ Name = 'Check ConfigMgr'; Pattern = '\$btnCheckMECM\.Add_Click\(\{\s+if \(Test-PipelineBusy\)' }
        @{ Name = 'the Workbench run'; Pattern = '(?s)function Invoke-WorkbenchRun \{.{0,1500}?if \(Test-RunStartBlocked' }
    ) {
        $script:Text | Should -Match $Pattern
    }
    It 'disables Add Installer with the other action buttons during a run' {
        (Get-FunctionText -Name 'Set-ActionButtonsEnabled') | Should -Match 'btnAddInstaller\.IsEnabled'
    }
}

Describe 'Wait-BackgroundCall' {
    BeforeAll { foreach ($n in 'Wait-BackgroundCall') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    It 'returns Completed when the call is done' {
        Wait-BackgroundCall -Handle ([pscustomobject]@{ IsCompleted = $true }) -ShouldStop { $false } | Should -Be 'Completed'
    }
    It 'returns Cancelled at once when the stop question says so, with the call still running' {
        $clock = [Diagnostics.Stopwatch]::StartNew()
        Wait-BackgroundCall -Handle ([pscustomobject]@{ IsCompleted = $false }) -ShouldStop { $true } | Should -Be 'Cancelled'
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 2
    }
    It 'asks the stop question on every pass' {
        $script:Asked = 0
        Wait-BackgroundCall -Handle ([pscustomobject]@{ IsCompleted = $false }) -ShouldStop { $script:Asked++; $script:Asked -ge 3 } -PollMilliseconds 5 | Should -Be 'Cancelled'
        $script:Asked | Should -Be 3
    }
}

Describe 'Invoke-CommandOffWindowThread' {
    BeforeAll {
        foreach ($n in 'Wait-BackgroundCall', 'Resolve-BackgroundCallError', 'Get-UserErrorText', 'Invoke-CommandOffWindowThread') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) }
        function Write-Log { param([Parameter(ValueFromRemainingArguments)]$Rest) }
        function Initialize-BackgroundWorker { }
        $script:BgGraveyard = @()
        $script:BgRunspace = [runspacefactory]::CreateRunspace()
        $script:BgRunspace.Open()
        $setup = [powershell]::Create(); $setup.Runspace = $script:BgRunspace
        [void]$setup.AddScript('function Get-Quick { param($Name) "quick $Name" }; function Get-Slow { Start-Sleep -Seconds 60 }; function Get-Broken { throw "provider says no" }').Invoke()
        $setup.Dispose()
    }
    AfterAll { try { $script:BgRunspace.Close() } catch { $null = $_ } }
    It 'runs a command in the background runspace and returns its output' {
        $call = Invoke-CommandOffWindowThread -Command 'Get-Quick' -Parameters @{ Name = 'x' } -ShouldStop { $false }
        $call.Cancelled | Should -BeFalse
        $call.ErrorText | Should -BeNullOrEmpty
        @($call.Output) | Should -Be @('quick x')
    }
    It 'returns the text of the error of the command' {
        $call = Invoke-CommandOffWindowThread -Command 'Get-Broken' -ShouldStop { $false }
        $call.Cancelled | Should -BeFalse
        $call.ErrorText | Should -Match 'provider says no'
    }
    It 'gives the window back within seconds when Cancel comes during a call that does not end' {
        $script:Asked = 0
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $call = Invoke-CommandOffWindowThread -Command 'Get-Slow' -ShouldStop { $script:Asked++; $script:Asked -ge 5 }
        $clock.Elapsed.TotalSeconds | Should -BeLessThan 10
        $call.Cancelled | Should -BeTrue
    }
}

Describe 'The window offers no call that blocks it' {
    It 'runs the ConfigMgr query of Check ConfigMgr through the background runspace' {
        $script:Text | Should -Match "Invoke-CommandOffWindowThread -Command 'Get-MecmCurrentVersionByCMName'"
        $script:Text | Should -Not -Match '(?m)^\s+\$res = Get-MecmCurrentVersionByCMName -SiteCode \$siteCodeValue'
    }
    It 'runs the installer analysis of a drop through the background runspace' {
        (Get-FunctionText -Name 'Invoke-DropIntake') | Should -Match "Invoke-CommandOffWindowThread -Command 'Get-InstallerAnalysis'"
        (Get-FunctionText -Name 'Invoke-DropIntake') | Should -Not -Match '(?m)^\s+\$analysis = Get-InstallerAnalysis'
    }
    It 'shows the overlay before the worker starts' {
        $text = Get-FunctionText -Name 'Invoke-MultiAppPipeline'
        $text.IndexOf('Update-UiNow') | Should -BeGreaterThan 0
        $text.IndexOf('Update-UiNow') | Should -BeLessThan $text.IndexOf('Initialize-BackgroundWorker')
    }
}

Describe 'An answer to a question of the run' {
    It 'carries the id of its question, and the window takes the question before it shows the dialog' {
        foreach ($kind in 'Supersedence', 'Conflict') {
            $script:Text | Should -Match ('(?s)\$requestId = \[guid\]::NewGuid\(\)[^\r\n]*\r?\n\s+\$State\.{0}Response = \$null\r?\n\s+\$State\.{0}Request = \[pscustomobject\]@\{{\r?\n\s+Id = \$requestId' -f $kind)
            $script:Text | Should -Match ('(?s)\$req = \$script:BgState\.{0}Request\r?\n\s+\$script:BgState\.{0}Request = \$null\r?\n\s+\$answer = Show-' -f $kind)
            $script:Text | Should -Match ('\$script:BgState\.{0}Response = \[pscustomobject\]@\{{[^}}]*Id\s*=\s*\[string\]\$req\.Id' -f $kind)
        }
    }
    It 'is dropped by the run when it has another id' {
        $script:Text | Should -Match '\[string\]\$reply\.Id -eq \$requestId'
        $script:Text | Should -Match '\[string\]\$answer\.Id -ne \$requestId\) \{ \$answer = \$null \}'
    }
}

Describe 'The end of a run on screen' {
    BeforeAll { foreach ($n in 'Complete-PipelineUi') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    It 'resets the overlay, the cursor, the buttons and the run state in one call' {
        $script:progressOverlay = [pscustomobject]@{ Visibility = 'Visible' }; $progressOverlay = $script:progressOverlay
        $script:window = [pscustomobject]@{ Cursor = 'Wait' }; $window = $script:window
        $script:btnPausePipeline = [pscustomobject]@{ Content = 'Resume'; IsEnabled = $false }; $btnPausePipeline = $script:btnPausePipeline
        $script:btnCancelPipeline = [pscustomobject]@{ IsEnabled = $false }; $btnCancelPipeline = $script:btnCancelPipeline
        $script:BgState = @{ Done = $true }; $script:BgTimer = 'timer'
        $script:Enabled = $null
        function Set-ActionButtonsEnabled { param([bool]$Enabled) $script:Enabled = $Enabled }
        function Set-RunState { param($State) $script:RunState = $State }
        function Stop-RunChildren { $script:ChildrenStopped = $true }
        Complete-PipelineUi
        $script:progressOverlay.Visibility | Should -Be ([System.Windows.Visibility]::Collapsed)
        $script:window.Cursor | Should -BeNullOrEmpty
        $script:Enabled | Should -BeTrue
        $script:btnPausePipeline.Content | Should -Be 'Pause'
        $script:btnCancelPipeline.IsEnabled | Should -BeTrue
        $script:BgState | Should -BeNullOrEmpty
        $script:ChildrenStopped | Should -BeTrue
    }
    It 'runs in a finally block after the summary code of both completion ticks' {
        ([regex]::Matches($script:Text, '(?s)catch \{ Add-LogLine -Message \(''The end of the run could not be shown: [^\r\n]*\r?\n\s+finally \{ Complete-PipelineUi \}')).Count | Should -Be 2
    }
}

Describe 'Close While Running' {
    BeforeAll { foreach ($n in 'Get-RunCloseQuestionText') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) } }
    It 'words the question in short sentences, with the title and the tooltips' {
        $q = Get-RunCloseQuestionText
        $q.Title | Should -BeExactly 'Close While Running'
        $q.Message | Should -Match 'A run is in progress\.'
        $q.Message | Should -Match 'A publish can stay incomplete\.'
        $q.Message | Should -Match 'Do you want to close the window\?'
        foreach ($sentence in ($q.Message -split '(?<=[.?])\s+')) { ($sentence -split '\s+').Count | Should -BeLessOrEqual 20 }
        $q.YesTip | Should -Not -BeNullOrEmpty
        $q.NoTip | Should -Not -BeNullOrEmpty
    }
    It 'makes No the default and the cancel button, and Yes neither' {
        $text = Get-FunctionText -Name 'Show-RunCloseQuestion'
        $text | Should -Match '<Button x:Name="btnNo"[^>]*IsDefault="True"[^>]*IsCancel="True"|<Button x:Name="btnNo"[^>]*IsCancel="True"[^>]*IsDefault="True"'
        $text | Should -Not -Match '<Button x:Name="btnYes"[^>]*(IsDefault|IsCancel)'
        $text | Should -Match '<Button x:Name="btnYes"[^>]*ToolTip='
        $text | Should -Match '<Button x:Name="btnNo"[^>]*ToolTip='
    }
    It 'asks in the closing handler before anything is stopped, and keeps the window open unless the answer is Yes' {
        $handler = [regex]::Match($script:Text, '(?s)\$window\.Add_Closing\(\{.*?\r?\n\}\)').Value
        $handler | Should -Match 'Test-RunActive'
        $handler | Should -Match 'if \(-not \(Show-RunCloseQuestion -Owner \$window\)\) \{\s+\$closingArgs\.Cancel = \$true\s+return'
        $handler.IndexOf('Show-RunCloseQuestion') | Should -BeLessThan $handler.IndexOf('Stop-RunChildren')
        $handler.IndexOf('Show-RunCloseQuestion') | Should -BeLessThan $handler.IndexOf('Save-WindowState')
        $handler | Should -Match '\$script:UiRun\.CancelRequested = \$true'
    }
    It 'stops the update check runspace with the window' {
        $handler = [regex]::Match($script:Text, '(?s)\$window\.Add_Closing\(\{.*?\r?\n\}\)').Value
        $handler | Should -Match 'UpdateCheckPS'
        $handler | Should -Match 'Close-SuiteBgRunspace -Runspace \$script:UpdateCheckRunspace'
    }
    It 'refuses a self update while a run is in progress' {
        (Get-FunctionText -Name 'Invoke-SelfUpdate') | Should -Match '(?s)if \(Test-RunActive\) \{.*?return'
    }
}

Describe 'Unhandled faults' {
    It 'writes the fault of the window thread and of the process to the log file' {
        $script:Text | Should -Match '\$window\.Dispatcher\.add_UnhandledException\(\$script:WindowFaultHandler\)'
        $script:Text | Should -Match '\[AppDomain\]::CurrentDomain\.add_UnhandledException\(\$script:DomainFaultHandler\)'
        $script:Text | Should -Match 'CreateDelegate\(\[System\.UnhandledExceptionEventHandler\], \[AppPackagerFaultLog\]'
        (Get-FunctionText -Name 'Write-UnhandledFault') | Should -Match 'Write-Log .* -Level ERROR'
        $script:Text | Should -Match '(?s)DispatcherUnhandledExceptionEventHandler\]\{.{0,400}\$e\.Handled = \$true'
    }
}

Describe 'Child processes of a run' {
    It 'ends a timed-out packager with its children, not with Kill alone' {
        $text = Get-FunctionText -Name 'Invoke-ProcessWithStreaming'
        ([regex]::Matches($text, 'Stop-ProcessTreeById -ProcessId \$p\.Id')).Count | Should -BeGreaterOrEqual 3
        $text | Should -Not -Match 'try \{ \$p\.Kill\(\) \} catch \{ <# Killing a timed-out'
        $text | Should -Match '(?s)finally \{\s+if \(\$p\) \{.{0,400}Stop-ProcessTreeById'
    }
    It 'ends a latest-version query that fails before the wait' {
        (Get-FunctionText -Name 'Invoke-PackagerGetLatestVersion') | Should -Match '(?s)finally \{\s+if \(\$p\) \{.{0,400}Stop-ProcessTreeById'
    }
    It 'closes a runspace through Close-SuiteBgRunspace, never CloseAsync' {
        $script:Text | Should -Not -Match 'CloseAsync'
    }
}

Describe 'A Cancel during a publish' {
    It 'names the destination in the log and records it, with no publish receipt' {
        $branch = [regex]::Match($script:Text, "(?s)\`$cancelStep = \[string\]\`$State\.PublishStep.*?\`$State\.PublishStep = ''\s+\}").Value
        $branch | Should -Match 'Save-PublishCancelRecord'
        $script:Text | Should -Match '(?s)function Save-PublishCancelRecord.*Update-PackagerHistoryData.*Set-OneClickPublishCancelled'
        $branch | Should -Not -Match 'Set-OneClickPublishedVersion'
        $branch | Should -Match 'can hold a part of the application'
    }
    It 'makes One Click publish a version again when its earlier publish was cancelled' {
        $script:Text | Should -Match 'Get-OneClickPublishCancelled -HistoryEntry \$entry -Destination \$d -Instance \$instance'
        $script:Text | Should -Match "OnExisting\s+= \`$\(if \(\`$overwriteAfterCancel\) \{ 'Overwrite' \}"
        $script:Text | Should -Match '-Force:\(\[bool\]\$Ctx\.ForceFlag -or \$cancelledBefore\)'
    }
    It 'tracks the destination that is written now' {
        $text = Get-FunctionText -Name 'Invoke-PackagerPackage'
        $text | Should -Match "Set-RunPublishStep -Destination 'ConfigMgr'"
        $text | Should -Match "Set-RunPublishStep -Destination 'Intune'"
        $text | Should -Match "Set-RunPublishStep -Destination 'WSUS'"
    }
}

Describe 'The record of a cancelled publish' {
    BeforeAll {
        Import-Module (Join-Path $script:Root 'Packagers\AppPackagerOneClick.psd1') -Force -DisableNameChecking -Global
        foreach ($n in 'Save-PublishCancelRecord') { . ([scriptblock]::Create((Get-FunctionText -Name $n))) }
        $script:LocalBefore = $env:LOCALAPPDATA; $script:SiteBefore = $env:APP_PACKAGER_SITE
    }
    BeforeEach {
        $env:LOCALAPPDATA = Join-Path $TestDrive ('local-' + [guid]::NewGuid().ToString('N'))
        $env:APP_PACKAGER_SITE = $null
        New-Item -ItemType Directory -Path $env:LOCALAPPDATA -Force | Out-Null
    }
    AfterAll { $env:LOCALAPPDATA = $script:LocalBefore; $env:APP_PACKAGER_SITE = $script:SiteBefore }
    It 'writes the destination, the version and the instance, and clears the step' {
        $state = [hashtable]::Synchronized(@{ PublishStep = 'ConfigMgr'; PublishVersion = '3.1' })
        Save-PublishCancelRecord -State $state -BaseName 'package-a' -InstanceKeys @{ ConfigMgr = 'MCM' } | Should -BeTrue
        $entry = (Read-PackagerHistory)['package-a']
        $record = Get-OneClickPublishCancelled -HistoryEntry $entry -Destination 'ConfigMgr' -Instance 'MCM'
        $record.Version | Should -Be '3.1'
        $state['PublishStep'] | Should -Be ''
        Get-OneClickPublishedVersion -HistoryEntry $entry -Destination 'ConfigMgr' -Instance 'MCM' | Should -BeNullOrEmpty
    }
    It 'records the version of the staged build, and an empty version when none is known' {
        $state = [hashtable]::Synchronized(@{ PublishStep = 'WSUS'; PublishVersion = '' })
        Save-PublishCancelRecord -State $state -BaseName 'package-b' -InstanceKeys @{} | Should -BeTrue
        $record = Get-OneClickPublishCancelled -HistoryEntry (Read-PackagerHistory)['package-b'] -Destination 'WSUS' -Instance ''
        [string]$record.Version | Should -Be ''
    }
    It 'takes the version from the preflight identity of the staged build, not from the grid' {
        $script:Text | Should -Match 'Set-RunPublishVersion -Version \(\[string\]\$identity\.Version\)'
        $script:Text | Should -Not -Match 'Save-PublishCancelRecord[^\r\n]*LatestVersion'
    }
    It 'tracks the WSUS publish of the conflict Skip path too' {
        $m = [regex]::Match($script:Text, '(?s)Existing \{0\} v\{1\}: left unchanged.*?return \$res')
        $m.Success | Should -BeTrue
        $m.Value | Should -Match "(?s)Set-RunPublishStep -Destination 'WSUS'.*Invoke-PackagerWsusPostStep.*Set-RunPublishStep -Destination ''"
    }
    It 'puts the last good copy of the preferences back when the second write fails' {
        $m = [regex]::Match($script:Text, '(?s)function Write-PreferenceFile.*?\r?\n}\r?\n')
        $m.Value | Should -Match '\$beforeBackup'
        $m.Value | Should -Match 'WriteAllBytes\(\(\$path \+ ''\.bak''\), \$beforeBackup\)'
    }
    It 'writes nothing when no destination was being written' {
        $state = [hashtable]::Synchronized(@{ PublishStep = '' })
        Save-PublishCancelRecord -State $state -BaseName 'package-a' -InstanceKeys @{} | Should -BeFalse
        (Read-PackagerHistory).ContainsKey('package-a') | Should -BeFalse
    }
    It 'is written by the closing handler too, because the run ends with the window' {
        $handler = [regex]::Match($script:Text, '(?s)\$window\.Add_Closing\(\{.*?\r?\n\}\)').Value
        $handler | Should -Match 'Save-PublishCancelRecord'
        $handler.IndexOf('Save-PublishCancelRecord') | Should -BeLessThan $handler.IndexOf('Stop-SuiteBgWork')
    }
}

Describe 'The compiled fault handler' {
    It 'appends the fault to the log file, with no PowerShell runspace needed' {
        $m = [regex]::Match($script:Text, "(?s)Add-Type -TypeDefinition @'\r?\n(?<code>using System;.*?)\r?\n'@")
        $m.Success | Should -BeTrue
        $code = $m.Groups['code'].Value.Replace('AppPackagerFaultLog', 'AppPackagerFaultLogTest')
        if (-not ('AppPackagerFaultLogTest' -as [type])) { Add-Type -TypeDefinition $code }
        $log = Join-Path $TestDrive 'fault.log'
        [AppPackagerFaultLogTest]::Path = $log
        $e = New-Object System.UnhandledExceptionEventArgs ((New-Object System.InvalidOperationException 'boom from a thread'), $false)
        [AppPackagerFaultLogTest]::Handler($null, $e)
        (Get-Content -LiteralPath $log -Raw) | Should -Match '\[ERROR\] Unhandled fault \(process, ending: False\): System\.InvalidOperationException: boom from a thread'
    }
    It 'does nothing when no log file is set' {
        $log = Join-Path $TestDrive 'none.log'
        [AppPackagerFaultLogTest]::Path = ''
        { [AppPackagerFaultLogTest]::Handler($null, (New-Object System.UnhandledExceptionEventArgs ((New-Object System.Exception 'x'), $true))) } | Should -Not -Throw
        Test-Path -LiteralPath $log | Should -BeFalse
    }
}
