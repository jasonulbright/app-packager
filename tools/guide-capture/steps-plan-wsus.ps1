# Capture steps for the README images one-click-plan and wsus-updates. Runs in the interactive session of a lab account.
# It writes the preferences of three tracked applications, opens the One Click plan and the WSUS Updates window and closes them.
# It never selects Run and it changes no update. The WSUS window needs a WSUS server ($Capture.WsusServer); without one it is skipped.
$dataDir = Join-Path $env:LOCALAPPDATA 'AppPackager'
Remove-Item $dataDir -Recurse -Force -ErrorAction SilentlyContinue
Remove-CaptureSiteData
$dl = Join-Path $GuideRoot 'dl'
Remove-Item $dl -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory $dl -Force | Out-Null
$useWsus = [bool]$Capture.WsusServer
$all = @{ ConfigMgr = $true; WSUS = $useWsus; Intune = $false }
[ordered]@{
    SiteCode = $Capture.SiteCode; ProviderMachineName = $Capture.SMSProvider; FileShareRoot = '\\fileserver.contoso.invalid\ContentShare$'; DownloadRoot = $dl
    Systems = @{ ConfigMgr = $true; Intune = $false; Wsus = $useWsus }
    Wsus = @{ ServerName = [string]$Capture.WsusServer; PortNumber = [int]$Capture.WsusPort; UseSsl = $false }
    AppFlow = @{ Tracked = @('package-7zip', 'package-aimp', 'package-notepadplusplus'); Action = 'StageAndPackage'
        Destinations = @{ 'package-7zip' = $all; 'package-aimp' = $all; 'package-notepadplusplus' = @{ ConfigMgr = (-not $useWsus); WSUS = $useWsus; Intune = $false } } }
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $appDir 'AppPackager.preferences.json') -Encoding UTF8
$win = Start-App 'start-apppackager.ps1' 'AppPackager*v20??.??.??.????'
Size-Win $win 1440 900
$win = Find-Top 'AppPackager*v20??.??.??.????' 10
$winCond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)
function WinList { (@($root.FindAll('Descendants', $winCond)) | Where-Object { $_.Current.Name -notlike 'GlowWindow*' } | ForEach-Object { $_.Current.Name }) -join ' ; ' }
function Status { Get-ElText (Get-El $win 'txtStatus') }
$setup = @(Find-All 'Setup') | Select-Object -First 1
if ($setup) { Invoke-El (Get-El $setup 'btnWizSave'); Start-Sleep -Seconds 3 }
# One Click checks the latest version of each tracked application first, so the plan window opens after that check.
Section 'one click plan' {
    Invoke-El (Get-El $win 'btnFullRun')
    if (-not (Wait-Until { @(Find-All 'One Click').Count -gt 0 } 300)) { throw ('No One Click window. Windows: ' + (WinList) + ' Status: ' + (Status)) }
    $d = Find-Last 'One Click' 10; Start-Sleep -Seconds 2; Shot $d 'one-click-plan'; Dump-Tree $d 'one-click-plan'
    Invoke-El (Get-El $d 'btnClose'); Start-Sleep -Seconds 2
}
if ($useWsus) {
    Section 'wsus updates' {
        Invoke-El (Get-El $win 'btnWsusUpdates')
        if (-not (Wait-Until { @(Find-All 'WSUS Updates').Count -gt 0 } 120)) { throw ('No WSUS Updates window. Windows: ' + (WinList) + ' Status: ' + (Status)) }
        $d = Find-Last 'WSUS Updates' 10
        # The summary line holds the count when the list is read, or the reason when it could not be read.
        if (-not (Wait-Until { $t = Get-El $d 'txtSummary' -Quiet; $t -and (Get-ElText $t) -match 'update\(s\) on |Listing failed' } 180)) { throw 'The WSUS Updates list was not read in 180 seconds.' }
        $summary = Get-ElText (Get-El $d 'txtSummary')
        if ($summary -match 'Listing failed') { throw $summary }
        Start-Sleep -Seconds 2; Shot $d 'wsus-updates'; Dump-Tree $d 'wsus-updates'
        Invoke-El (Get-El $d 'btnClose'); Start-Sleep -Seconds 2
    }
}
Get-ChildItem -LiteralPath (Join-Path $appDir 'Logs') -Filter *.log -File -ErrorAction SilentlyContinue | Copy-Item -Destination $OutDir -Force
Stop-App 'start-apppackager.ps1'
Remove-Item $dataDir -Recurse -Force -ErrorAction SilentlyContinue
Remove-CaptureSiteData
Remove-Item $dl -Recurse -Force -ErrorAction SilentlyContinue
