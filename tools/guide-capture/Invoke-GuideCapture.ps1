<#
.SYNOPSIS
    Regenerates every image of the user guide with one command.

.DESCRIPTION
    Copies this app to a lab computer, runs the capture steps in an interactive
    session of a lab account (scheduled task, interactive logon), copies the PNG
    files back, and removes the task and the copy. Only the images that already
    exist in docs\images are replaced. A failed step stops the command before any
    image is replaced.

    One capture runs at a time on a lab computer. The script takes the lock file
    C:\guide\capture.lock with the text owner|pid|start (New-Item fails when the file exists)
    and waits while another capture holds it. The wait never spins: each retry follows a sleep.
    The script never renames, removes or changes the lock of another owner, whatever its age.
    After the wait it stops and names the holder; a person removes a lock that was left behind.
    The script touches its own lock every 5 seconds while its capture runs.
    The script works in its own folder C:\guide\app-packager and its own task
    GuideShots-app-packager. It removes the lock and its own files at the end. It never
    removes the folder C:\guide and never signs out a session.

    Each run installs the latest icon pack (install-iconpack.ps1, from the app-packager-icons release) into the lab copy, so the
    images show application icons. The lab computer needs access to GitHub for it.

    The lab computer needs a Configuration Manager console, a reachable SMS
    Provider and PowerShell remoting for the account in the credential script.
    Read the steps before you run them: they open dialogs of buttons that change
    the site, and they answer No or Cancel. They never confirm a change.

.PARAMETER CredentialScript
    A script that sets $LabCredential (a PSCredential). Keep it outside the repository.

.PARAMETER Target
    The lab computer name or address.

.PARAMETER LogonUser
    The domain account that has the interactive session on the lab computer.

.PARAMETER SiteCode
    The site code that the capture types in Options.

.PARAMETER SmsProvider
    The SMS Provider name that the capture types in Options.

.PARAMETER Minutes
    The time limit of each run.

.PARAMETER LockWaitMinutes
    How long to wait for the capture lock of another capture before the script stops.

.PARAMETER WsusServer
    The WSUS server for the README image screenshots\wsus-updates.png. Without it the run does not take that image, the old
    image stays, and the One Click plan image shows no WSUS destination.

.PARAMETER WsusPort
    The port of the WSUS server.

.PARAMETER OnlyPlanAndWsus
    Run only steps-plan-wsus.ps1: the README images screenshots\one-click-plan.png and screenshots\wsus-updates.png (the second
    one only with -WsusServer). The steps open the One Click plan and the WSUS Updates window and close them. They never select
    Run and change no update. The default run includes these steps too.

.PARAMETER AddNew
    Also copy images that are not in docs\images yet. Use it for the first capture of a new page.

.PARAMETER OnlyCveChrome
    Run only steps-cve-chrome.ps1: the Chrome CVE images (cve-chrome-*.png and light-cve-chrome-*.png).
    The steps write a packager history with Chrome 157.0.8103.40 on the site and 158.0.8127.37 as the
    latest version, then run Check CVEs against the live NVD. The default run does not include them.

.PARAMETER OnlyBusyMeasure
    Run only steps-busy-measure.ps1: CPU, handle, GDI and memory counters of the app for 30 seconds of the busy spinner with the icon list
    loaded. It changes no guide image; the log and the samples go to the proof folder.

.PARAMETER OnlyAppGrid
    Run only steps-appgrid.ps1: the window proof of the grid of all applications in Options (Applications, All Applications) with real mouse input:
    a click on a check box, on a combo box and its item, on the bulk buttons and on the column chooser, typed text in the search box, then OK, a read of the preferences file and a second Options window in the light
    theme. It adds the guide images options-all-applications.png, options-all-applications-columns.png, options-all-applications-profile.png, options-all-applications-requirements.png, options-all-applications-detection-workbench.png and light-options-all-applications.png and the README images
    screenshots\options-applications-dark.png and screenshots\options-applications-light.png. The default run includes these steps too; this switch runs only them.

.PARAMETER OnlyCheckResult
    Run only steps-check-result.ps1: Check ConfigMgr on three rows, the result file CheckConfigMgrResult.csv and .json in the data folder, a real right-click on a row, the entry
    Export Check ConfigMgr results... and its Save dialog, then a comparison of the exported file with the result file. It adds the guide image check-configmgr-export-menu.png.

.PARAMETER OnlySupersedence
    Run only steps-supersedence.ps1: the window proof of the supersedence confirmation (Yes with Remember this answer, Skip, and No in the light
    theme) and the images supersedence-confirm.png and light-supersedence-confirm.png. It needs the proof applications
    on the site and the share \\cm01.contoso.com\Q92Proof$, which the orchestrating script of the proof makes; the default run does not include it.

.EXAMPLE
    .\tools\guide-capture\Invoke-GuideCapture.ps1 -CredentialScript C:\lab\credentials.local.ps1 -Target CLIENT01 -LogonUser contoso\labadmin -SmsProvider cm01.contoso.com
#>
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'CredentialScript', Justification = 'The parameter is the path of a script, not a password.')]
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$CredentialScript,
    [Parameter(Mandatory)][string]$Target,
    [Parameter(Mandatory)][string]$LogonUser,
    [string]$SiteCode = 'MCM',
    [Parameter(Mandatory)][string]$SmsProvider,
    [int]$Minutes = 15,
    [int]$LockWaitMinutes = 90,
    [switch]$AddNew,
    [switch]$OnlyCveChrome,
    [switch]$OnlyGridIcons,
    [switch]$OnlyBusyMeasure,
    [switch]$OnlySupersedence,
    [switch]$OnlyAppGrid,
    [switch]$OnlyCheckResult,
    [switch]$OnlyPlanAndWsus,
    [string]$WsusServer,
    [int]$WsusPort = 8530,
    [string]$ProofFolder
)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
# Stops the processes that earlier runs of this tool recorded in the ledger on the lab VM (process id and start time), and nothing else.
# No process is stopped by a command-line pattern: another session may own a process that matches (vault: testing-policy, 'Process rules on a lab VM').
$stopRecorded = @'
param($ledger)
if (Test-Path -LiteralPath $ledger) {
    foreach ($line in @(Get-Content -LiteralPath $ledger)) {
        $id, $ticks = $line -split '\|', 2
        $p = Get-Process -Id ([int]$id) -ErrorAction SilentlyContinue
        # The open handle keeps the id on this process from the check to the stop.
        if ($p -and $p.Id -ne $PID -and $p.Handle -and $p.StartTime.Ticks -eq [long]$ticks) { try { $p.Kill() } catch { $null = $_ } }
    }
    Remove-Item -LiteralPath $ledger -Force -ErrorAction SilentlyContinue
}
'@
$repo = (Resolve-Path (Join-Path $here '..\..')).Path
$app = 'app-packager'
$images = Join-Path $repo 'docs\images'
$LabCredential = $null
. $CredentialScript
if (-not ($LabCredential -is [System.Management.Automation.PSCredential])) { throw 'The credential script must set $LabCredential to a PSCredential.' }
# Own folder and own task name, so that two captures in the lab never meet. The C:\guide folder itself stays.
$root = "C:\guide\$app"
$taskName = "GuideShots-$app"
$lockPath = 'C:\guide\capture.lock'
$lockToken = '{0}|{1}|{2}' -f $app, $PID, (Get-Date).ToString('o')
$haveLock = $false
# After a lost lock the run stops only what it started itself: the processes whose ids it collected while it held the lock, and its
# task. It deletes nothing. When the new holder is a capture of this app, the task and the ledger of the folder are its own.
$stopOwnRun = {
    param($ids, $ledger, $task, $lockPath, $app)
    $sameApp = ([string](Get-Content -LiteralPath $lockPath -Raw -ErrorAction SilentlyContinue)).Trim() -like "$app|*"
    $own = @($ids)
    if (-not $sameApp -and (Test-Path -LiteralPath $ledger)) { $own += @(Get-Content -LiteralPath $ledger) }
    foreach ($line in $own) {
        if (-not $line) { continue }
        $id, $ticks = $line -split '\|', 2
        $p = Get-Process -Id ([int]$id) -ErrorAction SilentlyContinue
        # The open handle keeps the id on this process from the check to the stop.
        if ($p -and $p.Id -ne $PID -and $p.Handle -and $p.StartTime.Ticks -eq [long]$ticks) { try { $p.Kill() } catch { $null = $_ } }
    }
    if (-not $sameApp) { Stop-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue }
}
$ownIds = New-Object 'System.Collections.Generic.HashSet[string]'
$lockLost = $false
$settings = @{ SiteCode = $SiteCode; SMSProvider = $SmsProvider; WsusServer = $WsusServer; WsusPort = $WsusPort } | ConvertTo-Json
$failed = New-Object System.Collections.Generic.List[string]
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('guide-capture-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
$session = $null
$ok = $false
try {
    $session = New-PSSession -ComputerName $Target -Credential $LabCredential
    # The lock: New-Item with -ErrorAction Stop fails with an IOException when the file exists. A lock of another owner is
    # only read, never renamed, removed or written.
    $haveLock = Invoke-Command $session {
        param($path, $token, $waitMinutes)
        New-Item -ItemType Directory -Path (Split-Path -Path $path -Parent) -Force | Out-Null
        $deadline = (Get-Date).AddMinutes($waitMinutes)
        $reported = $false
        while ($true) {
            try {
                # The token goes in with the file, in one call. A failure of a second write could not be told from a held lock.
                $null = New-Item -ItemType File -Path $path -Value $token -ErrorAction Stop
                return $true
            }
            catch [System.IO.IOException] {
                if (-not $reported) {
                    Write-Warning ('The lab lock {0} is held by "{1}". Waiting; the lock is not changed.' -f $path, ([string](Get-Content -LiteralPath $path -Raw -ErrorAction SilentlyContinue)).Trim())
                    $reported = $true
                }
                if ((Get-Date) -gt $deadline) { return $false }
                # Every retry sleeps, so that the loop never spins.
                Start-Sleep -Seconds 15
            }
        }
    } -ArgumentList $lockPath, $lockToken, $LockWaitMinutes
    if (-not $haveLock) { throw "Another capture holds $lockPath. The wait of $LockWaitMinutes minutes is over." }
    $runs = if ($OnlyBusyMeasure) { @('steps-busy-measure.ps1') } elseif ($OnlyGridIcons) { @('steps-grid-icons.ps1') } elseif ($OnlyCveChrome) { @('steps-cve-chrome.ps1') } elseif ($OnlyCheckResult) { @('steps-check-result.ps1') } elseif ($OnlyAppGrid) { @('steps-appgrid.ps1') } elseif ($OnlySupersedence) { @('steps-supersedence.ps1') } elseif ($OnlyPlanAndWsus) { @('steps-plan-wsus.ps1') } else { @('steps-guide.ps1', 'steps-appgrid.ps1', 'steps-plan-wsus.ps1', 'steps-console-missing.ps1') }
    foreach ($steps in $runs) {
        # A fresh copy for each run. Stop only the leftovers of an earlier capture of this app.
        Invoke-Command $session {
            param($d, $lock, $token)
            if (([string](Get-Content -LiteralPath $lock -Raw -ErrorAction SilentlyContinue)).Trim() -ne $token) { throw 'The capture lock is lost.' }
            & ([scriptblock]::Create($using:stopRecorded)) (Join-Path $d 'ui\run.pids')
            Start-Sleep -Seconds 2
            if (Test-Path $d) { Remove-Item $d -Recurse -Force }
            New-Item -ItemType Directory $d, (Join-Path $d 'ui') -Force | Out-Null
        } -ArgumentList $root, $lockPath, $lockToken
        # The app files only. The names are root names of the repository: the folder .claude (worktrees) and the folders of tests, tools and documents stay out.
        foreach ($item in Get-ChildItem -LiteralPath $repo -Force | Where-Object { $_.Name -notin '.git', '.claude', '.github', '.vs', '.vscode', '.idea', 'node_modules', 'TestOutput', 'Logs', 'History', 'Reports', 'screenshots', 'TestResults', 'docs', 'Tests', 'tools', 'Samples', 'CATALOG-PARITY.csv' -and $_.Name -notlike '*.prefs.json' -and $_.Name -notlike '*.windowstate.json' -and $_.Name -notlike '*.lastscan.json' -and $_.Name -notlike '*.suppressions.json' -and $_.Name -notlike '*.local.*' -and $_.Name -notlike '.env*' -and $_.Name -notlike 'secrets*' -and $_.Name -notlike '*.pfx' -and $_.Name -notlike '*.key' -and $_.Name -notlike '*.png' }) {
            Copy-Item -LiteralPath $item.FullName -Destination "$root\$($item.Name)" -ToSession $session -Recurse -Force
        }
        # The icon pack goes in on every run, so that every image shows the icons that the users see. A run without icons stops here.
        # The grid-icons proof makes its own pack state and is the only run that skips this step.
        if (-not $OnlyGridIcons) {
            $pack = Invoke-Command $session -FilePath (Join-Path $here 'install-iconpack.ps1') -ArgumentList $root
            Write-Host ('Icon pack {0}: {1} icons in {2}' -f $pack.Tag, $pack.IconCount, $pack.Folder)
        }
        Copy-Item (Join-Path $here 'guilib.ps1') (Join-Path $root 'ui\guilib.ps1') -ToSession $session -Force
        Copy-Item (Join-Path $here 'main.ps1') (Join-Path $root 'ui\main.ps1') -ToSession $session -Force
        Copy-Item (Join-Path $here $steps) (Join-Path $root 'ui\steps.ps1') -ToSession $session -Force
        Invoke-Command $session {
            param($r, $user, $json, $task)
            Set-Content (Join-Path $r 'ui\capture.json') $json -Encoding UTF8
            Remove-Item (Join-Path $r 'ui\out') -Recurse -Force -ErrorAction SilentlyContinue
            $act = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$r\ui\main.ps1`" -GuideRoot `"$r`""
            $pr = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Highest
            Register-ScheduledTask -TaskName $task -Action $act -Principal $pr -Force | Out-Null
            Start-ScheduledTask $task
        } -ArgumentList $root, $LogonUser, $settings, $taskName
        $end = (Get-Date).AddMinutes($Minutes)
        $done = $false
        do {
            Start-Sleep 5
            # The poll also touches the lock, so that a long capture is never taken for a stale one. Only its own lock.
            try {
                $state = Invoke-Command $session {
                    param($r, $path, $task, $token)
                    # The capture stops when its lock is gone or belongs to another capture.
                    $lock = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
                    if (-not $lock -or ([string](Get-Content -LiteralPath $path -Raw -ErrorAction SilentlyContinue)).Trim() -ne $token) { throw 'The capture lock is lost.' }
                    $lock.LastWriteTime = Get-Date
                    [pscustomobject]@{ Done = (Test-Path (Join-Path $r 'ui\out\finished.flag')); Task = (Get-ScheduledTask $task -ErrorAction SilentlyContinue).State; Result = (Get-ScheduledTaskInfo $task -ErrorAction SilentlyContinue).LastTaskResult; Ids = @(Get-Content -LiteralPath (Join-Path $r 'ui\run.pids') -ErrorAction SilentlyContinue) }
                } -ArgumentList $root, $lockPath, $taskName, $lockToken
            }
            catch {
                # A lost lock is not ours: the clean-up must not delete the folder or the task.
                if ($_.Exception.Message -match 'The capture lock is lost') { $haveLock = $false; $lockLost = $true }
                throw
            }
            # The run keeps the ids itself: another run of this app can replace the ledger file.
            foreach ($line in @($state.Ids)) { [void]$ownIds.Add([string]$line) }
            $done = $state.Done
            # The task is not running any more, no finished flag exists and the last result is an error: stop now.
            if (-not $done -and $state.Task -eq 'Ready' -and $state.Result -notin 0, 267009, 267011) { throw ("The capture task stopped with result {0}: {1}" -f $state.Result, $steps) }
        } while (-not $done -and (Get-Date) -lt $end)
        if (-not $done) { throw "The capture did not finish: $steps" }
        $out = Join-Path $tmp ([IO.Path]::GetFileNameWithoutExtension($steps))
        New-Item -ItemType Directory $out | Out-Null
        Copy-Item (Join-Path $root 'ui\out\*') $out -FromSession $session -Recurse -Force
        # The flag file holds finished or failed: <reason>. A failure is reported even when the log could not be written.
        $flagText = (Get-Content (Join-Path $out 'finished.flag') -Raw -ErrorAction SilentlyContinue)
        if ($flagText -and $flagText.Trim() -like 'failed:*') { $failed.Add($flagText.Trim()) }
        $log = Join-Path $out 'run.log'
        if (-not (Test-Path $log)) { throw "The capture wrote no run.log: $steps" }
        Get-Content $log | Where-Object { $_ -match '^\d\d:\d\d:\d\d\s+ERROR' } | ForEach-Object { Write-Warning $_; $failed.Add($_) }
        Get-Content $log | Where-Object { $_ -match 'TOOLTIP still shown' } | ForEach-Object { Write-Warning $_ }
    }
    if (-not $WsusServer -and ($runs -contains 'steps-plan-wsus.ps1')) { Write-Warning 'No -WsusServer: screenshots\wsus-updates.png keeps the old image.' }
    # A failed step stops the capture before any guide image is replaced.
    if ($failed.Count) { throw ("The capture failed. No image was replaced.`n" + ($failed -join "`n")) }
    # A failure screenshot is evidence for the operator, not a guide image.
    $captured = @(Get-ChildItem $tmp -Recurse -Filter *.png | Where-Object { $_.Name -notlike 'fail-*' })
    $capturedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $duplicate = New-Object System.Collections.Generic.List[string]
    foreach ($png in $captured) { if (-not $capturedNames.Add($png.Name)) { $duplicate.Add($png.Name) } }
    if ($duplicate.Count) { throw ("Two runs produced the same image. No image was replaced.`n" + ($duplicate -join "`n")) }
    # The Chrome CVE images come from the switch -OnlyCveChrome only. A full run neither makes them nor misses them.
    $missing = @(Get-ChildItem $images -Filter *.png | Where-Object { -not $capturedNames.Contains($_.Name) -and ($_.Name -notmatch '^(light-)?(cve-chrome|supersedence)-|^check-configmgr-export-menu') } | ForEach-Object { $_.Name })
    if ($missing.Count -and -not $OnlyCveChrome -and -not $OnlyGridIcons -and -not $OnlyBusyMeasure -and -not $OnlySupersedence -and -not $OnlyAppGrid -and -not $OnlyCheckResult -and -not $OnlyPlanAndWsus) { throw ("The capture did not produce these guide images. No image was replaced.`n" + ($missing -join "`n")) }
    # The grid icon proof keeps its images and logs in the proof folder and changes no guide image.
    if ($OnlyGridIcons -or $OnlySupersedence -or $OnlyBusyMeasure -or $OnlyAppGrid -or $OnlyCheckResult) {
        if ($ProofFolder) {
            New-Item -ItemType Directory -Path $ProofFolder -Force | Out-Null
            foreach ($file in @(Get-ChildItem $tmp -Recurse -File | Where-Object { $_.Extension -in '.png', '.log', '.flag', '.txt' })) { Copy-Item $file.FullName (Join-Path $ProofFolder ($file.Directory.Name + '-' + $file.Name)) -Force }
        }
        # The supersedence proof adds its three guide images; every other image of the proof stays in the proof folder.
        $captured = @($(if ($OnlySupersedence) { $captured | Where-Object { $_.Name -in 'supersedence-confirm.png', 'light-supersedence-confirm.png' } } elseif ($OnlyCheckResult) { $captured | Where-Object { $_.Name -eq 'check-configmgr-export-menu.png' } }))
        foreach ($png in $captured) { Copy-Item $png.FullName (Join-Path $images $png.Name) -Force }
        # The grid proof adds two guide images and two README images.
        if ($OnlyAppGrid) {
            foreach ($png in @(Get-ChildItem $tmp -Recurse -Filter *.png | Where-Object { $_.Name -in 'options-all-applications.png', 'options-all-applications-columns.png', 'options-all-applications-profile.png', 'options-all-applications-requirements.png', 'options-all-applications-detection-workbench.png', 'light-options-all-applications.png' })) { Copy-Item $png.FullName (Join-Path $images $png.Name) -Force }
            $shots = Join-Path $repo 'screenshots'
            New-Item -ItemType Directory -Path $shots -Force | Out-Null
            foreach ($png in @(Get-ChildItem $tmp -Recurse -Filter *.png | Where-Object { $_.Name -in 'options-applications-dark.png', 'options-applications-light.png' })) { Copy-Item $png.FullName (Join-Path $shots $png.Name) -Force }
        }
        $captured = @()
    }
    # The plan and WSUS images are README images only: they go to screenshots, never to docs\images.
    $readmeOnly = 'one-click-plan.png', 'wsus-updates.png'
    foreach ($png in @($captured | Where-Object { $_.Name -in $readmeOnly })) {
        $target = Join-Path (Join-Path $repo 'screenshots') $png.Name
        if ($AddNew -or (Test-Path $target)) { Copy-Item $png.FullName $target -Force }
    }
    $captured = @($captured | Where-Object { $_.Name -notin $readmeOnly })
    foreach ($png in $captured) {
        if ($AddNew -or (Test-Path (Join-Path $images $png.Name))) { Copy-Item $png.FullName (Join-Path $images $png.Name) -Force }
    }
    # The README shows guide images. Each README file takes the captured image of the same view. A view that did not
    # capture keeps its old README image.
    $readmeImages = @{ 'main-dark.png' = 'check-latest-done.png'; 'setup.png' = 'setup-first-run.png'; 'workbench.png' = 'workbench-application.png'; 'drop-preview.png' = 'drop-intake.png'; 'options-applications-dark.png' = 'options-applications-dark.png'; 'options-applications-light.png' = 'options-applications-light.png' }
    foreach ($key in $readmeImages.Keys) {
        $source = $captured | Where-Object { $_.Name -eq $readmeImages[$key] } | Select-Object -First 1
        $target = Join-Path (Join-Path $repo 'screenshots') $key
        if ($source -and (Test-Path $target)) { Copy-Item $source.FullName $target -Force }
    }
    $ok = $true
}
finally {
    # Each cleanup runs on its own, so that a failed cleanup cannot replace the original error. Order: stop the task,
    # stop the runner and the app processes of this folder, unregister the task, delete the folder, release the lock.
    # A lock can be lost outside the poll loop too. Without its own lock the run cleans nothing up.
    if ($haveLock -and $session) {
        try {
            $held = Invoke-Command $session { param($path) ([string](Get-Content -LiteralPath $path -Raw -ErrorAction SilentlyContinue)).Trim() } -ArgumentList $lockPath
            if ($held -ne $lockToken) { $haveLock = $false; $lockLost = $true }
        } catch { Write-Warning "Reading the capture lock failed: $($_.Exception.Message)" }
    }
    if ($lockLost) {
        try { Invoke-Command $session $stopOwnRun -ArgumentList @($ownIds), (Join-Path $root 'ui\run.pids'), $taskName, $lockPath, $app }
        catch { Write-Warning "Stopping the processes of this run failed: $($_.Exception.Message)" }
    }
    if ($session) {
        # Only a capture that holds the lock cleans up: without the lock the task, the folder and the processes belong to another capture.
        if ($haveLock) {
            try {
                Invoke-Command $session {
                    param($t, $r)
                    Stop-ScheduledTask -TaskName $t -ErrorAction SilentlyContinue
                    & ([scriptblock]::Create($using:stopRecorded)) (Join-Path $r 'ui\run.pids')
                    Start-Sleep -Seconds 2
                    Unregister-ScheduledTask -TaskName $t -Confirm:$false -ErrorAction SilentlyContinue
                } -ArgumentList $taskName, $root
            } catch { Write-Warning "Cleanup of the scheduled task failed: $($_.Exception.Message)" }
            try { Invoke-Command $session { param($r) Remove-Item $r -Recurse -Force -ErrorAction SilentlyContinue } -ArgumentList $root } catch { Write-Warning "Cleanup of $root failed: $($_.Exception.Message)" }
        }
        # Remove the lock only when this capture took it.
        try {
            if ($haveLock) {
                Invoke-Command $session { param($path, $token) if ((Test-Path -LiteralPath $path) -and (([string](Get-Content -LiteralPath $path -Raw -ErrorAction SilentlyContinue)).Trim() -eq $token)) { Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue } } -ArgumentList $lockPath, $lockToken
            }
        } catch { Write-Warning "Removing the capture lock failed: $($_.Exception.Message)" }
        try { Remove-PSSession $session } catch { Write-Warning "Closing the session failed: $($_.Exception.Message)" }
    }
    if ($ok) { try { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue } catch { Write-Warning "Cleanup of $tmp failed: $($_.Exception.Message)" } } else { Write-Warning "The captured files stay in $tmp for inspection." }
}
