# Tests

Test scaffolding for app-packager. End users do not need to run anything in this folder. This document is for developers extending the codebase.

## Smoke harness

`Invoke-PackagerSmoke.ps1` runs five offline checks against every `Packagers/package-*.ps1`:

1. PowerShell parse (no syntax errors).
2. Standard metadata block populated (`Vendor`, `App`).
3. Required parameter contract present (`-StageOnly`, `-PackageOnly`, `-GetLatestVersionOnly`, etc.).
4. The `GetLatestVersionOnly` branch marker is present.
5. Signed launcher policy: the deployment wrappers generated with `APP_PACKAGER_SIGNING` carrying `SignDeployment` on contain no execution-policy or encoded-command argument, and the packager authors no launcher string of its own that does. The wrappers are generated once in a child process through `Write-ContentWrappers` and `New-DeploymentLauncherCommand -Signed $true`; nothing is signed and no certificate is needed.

A separate guard runs once per sweep: every shipped `.ps1`/`.psm1`/`.psd1` outside `Tests`, `Logs` and `Icons` must be pure ASCII.

Run it before adding a new packager or editing an existing one.

```powershell
.\Tests\Invoke-PackagerSmoke.ps1

# Live vendor-version checks, six packagers at a time (about three minutes for the catalog)
.\Tests\Invoke-PackagerSmoke.ps1 -IncludeLatest -LatestTimeoutSec 90 -ThrottleLimit 6

# Full stage sweep: download, wrappers, manifest for every packager, reusing cached installers
.\Tests\Invoke-PackagerSmoke.ps1 -IncludeStage -StageTimeoutSec 1800 -ThrottleLimit 4 -DownloadRoot C:\temp\ap

# One packager end to end
.\Tests\Invoke-PackagerSmoke.ps1 -Packager package-git.ps1 -IncludeLatest -IncludeStage -DownloadRoot C:\temp\ap
```

The offline checks prove a script still parses and keeps the GUI contract; only the live modes prove a packager still works. Run -IncludeLatest after any batch of packager edits and on a schedule, and -IncludeStage before a release that touches download or wrapper code. 96 packagers query the GitHub REST API, which allows 60 unauthenticated calls per hour; set GITHUB_TOKEN (or GH_TOKEN) before a live run so they authenticate (5000 per hour).

Stage-sweep caveats:

- The six `package-m365*.ps1` packagers default to Managed mode, which downloads the full Office content through the Office Deployment Tool (gigabytes per product over a background transfer). Pass them in `-SkipStage` during a sweep and validate them alone, or with `-M365DeployMode Online`, which stages only the bootstrapper.
- `package-windowsadk.ps1` and `package-windowspeaddon.ps1` build their layouts through Windows Installer and cannot run at the same time; they retry on exit 1618, but a sweep with `-ThrottleLimit` above 1 should skip one of them or run them separately.
- A timed-out packager is killed with its process tree, so a stalled download does not leave curl.exe or setup.exe behind.

A green offline run reports one script for each packager and `0 failed, 0 skipped`.

## Catalog matrix

`-Matrix` writes one level-1 inventory row per packager to `Tests/out/catalog-matrix.csv` (or `-MatrixPath`). `Tests/out` is gitignored, so the default output never reaches a commit.

```powershell
.\Tests\Invoke-PackagerSmoke.ps1 -Matrix
.\Tests\Invoke-PackagerSmoke.ps1 -Matrix -MatrixPath C:\temp\ap-matrix\catalog-matrix.csv
```

Columns: packager id, vendor and app, default detector type, the distinct clause types and operators across every authored `Detection` block, compound shape (`Compound`, `Connector`, `GroupSizes`), how many detection blocks the script authors, variant and install-mode capability, launcher source, whether any generated content carries an execution-policy argument, the Intune native-mapping verdict with its finding codes, and the result of each offline check.

The detector shape is read out of the packager source by AST, including the case where the script builds its `Detection` hashtable into a variable first; an offline sweep cannot run a real Stage. The Intune verdict comes from `Get-IntuneCompatibilityFindings` on a representative manifest built from that block: `Unsupported` for any Blocking finding, `Review` for any Review finding, `Ready` otherwise. It reports the base detection only - deployment-type variants are a separate column, because every variant set is an Intune blocker on its own.

## Pester

The Pester suite covers the shared modules (`AppPackagerCommon`, `AppPackagerWorkbench`, `AppPackagerSigning`, `AppPackagerWsus`), the packaging workflow, user detection, script signing, update preservation, and a thin wrapper around the offline smoke harness.

```powershell
Import-Module Pester -RequiredVersion 5.7.1 -Force
Invoke-Pester -Path `
    .\Packagers\AppPackagerCommon.Tests.ps1, .\Packagers\AppPackagerWorkbench.Tests.ps1, .\Packagers\AppPackagerSigning.Tests.ps1, `
    .\Packagers\AppPackagerWsus.Tests.ps1, .\Packagers\AppPackagerOneClick.Tests.ps1, `
    .\Tests\PackagerSmoke.Tests.ps1, .\Tests\PackageWorkflow.Tests.ps1, .\Tests\ProcessStreaming.Tests.ps1, .\Tests\UserDetection.Tests.ps1, `
    .\Tests\SigningCombinations.Tests.ps1, .\Tests\UpdatePreservation.Tests.ps1
```

The WSUS tests need no WSUS server and no WSUS API. Every server call goes through the module's adapter functions, and the tests replace those with mocks. A live publish is not part of any test.

`Invoke-FullRegression.ps1` runs that set on both hosts and prints the counts.

### Run the Pester suite on a lab computer

The Checks workflow runs the groups of `Invoke-Checks.ps1` in separate processes. A lab run does the same, once under Windows PowerShell 5.1 and once under PowerShell 7:

```powershell
.\Invoke-Checks.ps1 -Group Modules
.\Invoke-Checks.ps1 -Group Smoke
.\Invoke-Checks.ps1 -Group Tests
```

- Do not run `Invoke-Pester -Path Tests, Packagers` in one process. Test files share one process in that run, and about 220 tests fail that pass in their own group: the `Write-Log`, `Write-ContentWrappers` and `New-MECMApplicationFromManifest` tests. The groups pass.
- Run the groups as the lab user in a session with a user profile (a WinRM session of the lab account, or an interactive session). A run as `SYSTEM` leaves the user folders and the temporary folder of the account out, and tests fail for that reason.
- Copy the repository with `git archive`. The copy has no `.git`, so the encoding guard scans every file of the copy and skips the two preferences files that the tests write.
- Under PowerShell 7 a scheduled task that logs on with a password produced no output on the lab; use a WinRM session of the lab account.

### Certificate rule

No test writes to a certificate trust store in any scope. `AppPackagerWsus.Tests.ps1` creates throwaway certificates in `Cert:\CurrentUser\My` only to export test PFX files, and removes each one with its key right after the export. `SigningCombinations.Tests.ps1` creates a throwaway code-signing certificate in `Cert:\CurrentUser\My`, removes it in `AfterAll`, and asserts signature intactness (the hash and the signature block agree), never host trust: the build host is not required to trust the signer, and trusting it there would prove nothing about an endpoint. Adding a certificate to `Root` or `TrustedPublisher` raises an interactive Windows confirmation, which a test must never do.

## Full regression

`Invoke-FullRegression.ps1` runs everything that needs no network, no lab client and no elevation, then prints one summary table and exits non-zero on any failure:

1. Offline packager smoke with the catalog matrix.
2. The combined Pester set under `powershell.exe` 5.1.
3. The same set under `pwsh` 7 (skipped, not passed, when pwsh is absent).
4. Every `Invoke-*Smoke.ps1` UI probe under `powershell.exe -NoProfile -STA`.

```powershell
.\Tests\Invoke-FullRegression.ps1
.\Tests\Invoke-FullRegression.ps1 -SkipPwsh7 -MatrixPath C:\temp\ap-matrix\catalog-matrix.csv
```

`Invoke-AdobeExtractSmoke.ps1` is skipped by default: it needs a local copy of the vendor installer and re-runs itself elevated. Pass `-SkipProbe @()` to include it interactively.

## Files

- `Invoke-PackagerSmoke.ps1` - offline smoke harness, runnable directly.
- `Invoke-OnExistingSmoke.ps1` - existing-application overwrite decision and the GUI's conflict-marker parse.
- `Invoke-FirstRunCallbackSmoke.ps1` - first-run Setup save/skip/close handlers driven through .NET events in a script scope, and the WSUS port that follows Use SSL on real WPF controls.
- `Invoke-SidebarTargetSmoke.ps1` - which sidebar publish buttons are available, and what their tooltips say, for each combination of configured systems.
- `Invoke-ConflictDialogSmoke.ps1` - existing-application dialog buttons return Skip, Overwrite and Cancel.
- `Invoke-ScopeProbeSmoke.ps1` - launch-scope block exposes script functions to closures; run it with `& <path>`, not `-File`.
- `Invoke-IntuneUploadReview.ps1` - block-blob upload against a loopback receiver, byte-for-byte.
- `Invoke-AdobeExtractSmoke.ps1` - Adobe enterprise installer extraction by tar.exe and by the installer's own switches; needs a local copy of the installer and re-runs itself elevated.
- `Invoke-WorkbenchSmoke.ps1` - Application Workbench window build, population, validation and unsaved-switch paths.
- `Invoke-SigningOptionsSmoke.ps1` - the Options script-signing panel, its certificate picker and its test button.
- `Invoke-PackagerPrefsSmoke.ps1` - the Options Packager Preferences panel headless: the Adobe Acrobat Reader block, its edition and language rules, and the saved pair.
- `Invoke-OneClickPlanSmoke.ps1` - the One Click plan window headless: plan rows from stubbed preferences and history, the count and scope lines, a destination change in the window, Force, the plan-only report, and the blocking line.
- `Invoke-WsusOptionsSmoke.ps1` - the Options WSUS Publishing panel round trip, the settings each publish destination hands to a run, update management kept out of Options, the XAML of the WSUS dialogs, the WSUS Updates button row at the window's minimum width, and the panel on a host where the WSUS module did not load.
- `Invoke-TitleOptionsSmoke.ps1` - stored title-mode choices reach the background context map.
- `Invoke-FullRegression.ps1` - runs every offline stage on both hosts and prints one summary table.
- `PackagerSmoke.Tests.ps1` - Pester wrapper around the smoke harness.
- `AnypointStudio.Tests.ps1` - the Anypoint Studio packager: the downloads manifest entry, its SHA-256, and the build read from the ZIP.
- `Bruno.Tests.ps1` - the Bruno packager: the x64 MSI choice, the tag to version step and the release digest.
- `AppInstaller.Tests.ps1` - the App Installer (WinGet) packager: the release and asset choice, the dependency check, the install, uninstall and detection scripts.
- `PowerShell7Msix.Tests.ps1` - the PowerShell 7 (MSIX) packager: the release and asset choice (no LTS or preview bundle), the install, uninstall and detection scripts, and the documented limits.
- `PowerBIReportServerDesktop.Tests.ps1` - the Power BI Desktop (optimized for Power BI Report Server) packager: the version from the change log, the installer from the Download Center page, the install and uninstall scripts, the stage (signature check, version match, bundle id key detection) and the Add or Remove Programs pattern that keeps the two Power BI Desktop packagers apart.
- `PowerShell7Lts.Tests.ps1` - the PowerShell 7 packagers by release channel: the LTS packager takes the newest 7.6 release that has the MSI and never another line, and the names, CMName values and help of the LTS, Stable (MSIX) and Devolutions (third party) packagers.
- `DownloadFallback.Tests.ps1` - a vendor that serves one file under two addresses (Tableau: esdalt, then tssoftware): the second address is tried when the first fails for any reason (403, 404, another HTTP error, a connection failure, a sign-in page, a body that is no installer), the run fails only when both fail, and the three Tableau packagers download through both addresses.
- `DevolutionsPowerShell.Tests.ps1` - the PowerShell 7 (Devolutions) packager: the release and asset choice, the digest requirement, the install commands and the file version detection.
- `AdobeReader.Tests.ps1` - the Adobe Reader packager: English and MUI installer and patch names, the LANG_LIST normalization, the stored install options, the MUI command line, the stage folder cleanup between editions, the setup.ini command line, and the preferences round trip.
- `XamlParse.Tests.ps1` - every inline XAML block and XAML file parses as XML, so a panel shown later cannot fail on an undeclared prefix.
- `ButtonTheme.Tests.ps1` - every button, in XAML or built in code, carries a theme style.
- `ProcessStreaming.Tests.ps1` - the packager child runner returns one result object, including after an idle-timeout kill, so post-step notes attach to it.
- `PackageWorkflow.Tests.ps1` - title policy, package conflict preflight, the row status after a publish run, the WSUS refusal note, profile precedence, legacy migration, per-profile stage isolation, build selection, run overrides, One Click freshness, and a CLI stage of an offline fixture packager compared against a GUI-equivalent run snapshot.
- `SigningCombinations.Tests.ps1` - all eight signing switch combinations through `Write-StageManifest`, strict-requirement refusals, post-sign mutation detection, non-ASCII content and a stage path containing a space.
- `UpdatePreservation.Tests.ps1` - what an install-root replacement keeps, and that the workbench data root outside the install folder is untouched.
- `UserDetection.Tests.ps1` - the shipped per-user detection rules.
- `ArpNameTag.Tests.ps1` - the `ArpName` header tag: the parse, the packager row, and a valid value in every packager.
- `DiscoverUnmanaged.Tests.ps1` - Discover unmanaged software in the GUI: the preferences, the enable and dismiss lists, the prompt text, the scan against a mocked discovery module, the button availability, the first Check ConfigMgr auto-hide, and the wiring.
- `DiscoveryTarget.Tests.ps1` - the Discover button rule against the real discovery module: every combination of site code and SQL overrides gives the same answer in the button and in the scan.
- `Invoke-DiscoverySmoke.ps1` - the Discover unmanaged software window headless: its rows and four buttons, the choice applied to the preferences, the finish step for a failed, an empty and a found result, the background runspace start, time limit, Cancel button and SQL cancellation, and the SQL override fields in Options.
- `AuditBatch2.Tests.ps1`, `AuditBatch2Remainder.Tests.ps1` - the signature rule, the stage copy check, the limits of archive and process reads, the trust of a local installer source, and the escaping of generated scripts.
- `AuditLeftovers.Tests.ps1`, `AuditLeftoversPart3.Tests.ps1` - secrets off the command line, the check of scraped version text, time limits of patterns, folder locks and protected tokens.
- `InstallerAnalysisHardening.Tests.ps1` - the 7-Zip trust check and limits, and the size limits of ZIP entry text and XML.
- `PackagerSevenZipTrust.Tests.ps1` - the same 7-Zip check before a packager starts `7z.exe`, and the programs that a packager starts at Stage.
- `RunOrchestration.Tests.ps1` - one run at a time, `https` links and background calls.
- `Invoke-RunCloseSmoke.ps1` - the Close While Running dialog. The default answer is No.
- `VersionMonitorKeyScope.Tests.ps1` - the NVD API key of the Version Monitor, protected for the computer.
- `FreeCad.Tests.ps1` - the FreeCAD release number.
- `..\Packagers\AppPackagerCommon.Tests.ps1` - unit tests for the shared module.
- `..\Packagers\AppPackagerWorkbench.Tests.ps1` - unit tests for the build model.
- `..\Packagers\AppPackagerSigning.Tests.ps1` - unit tests for the signing service.
- `..\Packagers\AppPackagerWsus.Tests.ps1` - unit tests for the WSUS publisher: settings, package ids, version order, payload selection, the install.ps1 check, applicability rules, compatibility findings, certificate import checks, and the publish, listing and catalog-import flows against a mocked server.
- `..\Packagers\AppPackagerOneClick.Tests.ps1` - unit tests for the One Click planner: destination sets and defaults, readiness per system, the publish history per destination, the plan rows (cadence, duplicate guard, newly selected destinations, unsupported WSUS rows), the count line, and the run report files.
