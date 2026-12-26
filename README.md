# AppPackager

[![Latest release](https://img.shields.io/github/v/release/jasonulbright/app-packager?label=release)](https://github.com/jasonulbright/app-packager/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/jasonulbright/app-packager/total?label=downloads)](https://github.com/jasonulbright/app-packager/releases)
[![Platform](https://img.shields.io/badge/platform-Windows-0078D4)](#prerequisites)
[![License](https://img.shields.io/github/license/jasonulbright/app-packager)](LICENSE)

Automated application packaging for Microsoft Configuration Manager (ConfigMgr) and Intune: 317 enterprise applications, each one click from vendor download to deployed app. AppPackager checks the vendor for the latest version, downloads and verifies the installer, generates silent install/uninstall wrappers and detection rules, and creates the ConfigMgr Application - or builds the `.intunewin` and publishes it to Intune through Graph, or publishes the installer to WSUS as a locally published update, no ConfigMgr site required. Drag any unknown `.msi`/`.exe` onto the window and it analyzes and packages that too. A companion version monitor flags stale deployments and looks up their CVEs. Built entirely in PowerShell 5.1 - the version that ships in the box on every supported Windows release, oldest to newest. Nothing to install, no add-ons, no agents, no subscription.

View the [user guide](docs/index.md) for every window, dialog and setting.

This is the class of work commercial third-party patching catalogs sell as a subscription. AppPackager covers a comparable application set - the coverage decision for each of 933 reviewed catalog entries is documented in [CATALOG-PARITY.csv](CATALOG-PARITY.csv) - runs entirely inside your environment, and is MIT-licensed.

## Install

From a PowerShell prompt:

```powershell
curl.exe -Lso "$env:TEMP\ap.zip" https://github.com/jasonulbright/app-packager/releases/latest/download/AppPackager.zip; Expand-Archive "$env:TEMP\ap.zip" "$env:TEMP\ap-setup" -Force; & "$env:TEMP\ap-setup\install.ps1" -ZipPath "$env:TEMP\ap.zip"
```

From cmd.exe (`;` is not a command separator there, so the PowerShell line fails with a curl "-Force is badly used" error):

```bat
curl.exe -Lso "%TEMP%\ap.zip" https://github.com/jasonulbright/app-packager/releases/latest/download/AppPackager.zip && powershell -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive $env:TEMP\ap.zip $env:TEMP\ap-setup -Force; & $env:TEMP\ap-setup\install.ps1 -ZipPath $env:TEMP\ap.zip"
```

Installs the latest release into `%LOCALAPPDATA%\AppPackager`. Only a zip crosses the wire: content filters commonly block `.ps1` (and sometimes `.txt`) downloads outright while allowing archives, so the bootstrap downloads the release zip through `curl.exe` and runs the installer from inside it against the same zip - no script file is ever fetched over the network, and curl downloads carry no Mark-of-the-Web. Drop a `checksums.txt` beside the zip to have the install verified; without one it proceeds and says so.

On an unrestricted network, the installer can do the whole flow itself - resolve the release from the GitHub API, download, verify SHA-256, extract:

```powershell
curl.exe -Lso "$env:TEMP\ap.zip" https://github.com/jasonulbright/app-packager/releases/latest/download/AppPackager.zip; Expand-Archive "$env:TEMP\ap.zip" "$env:TEMP\ap-setup" -Force; & "$env:TEMP\ap-setup\install.ps1" -InstallPath 'D:\Tools\AppPackager' -Version 2026.12.26.0193
```

Omitting `-ZipPath` makes it download and checksum-verify the requested release; `-InstallPath` picks the folder and `-Version` pins a release. `-Force` is required to replace a non-empty folder that holds no existing AppPackager install. If even the curl download is blocked, fetch the zip in a browser and run the same `-ZipPath` command against it.

Application icons are not part of the install. `Packagers\Icons\` is created on demand from the Options window - see [Application Icons](#application-icons).

## Updating

Re-running `install.ps1` against an existing install performs an in-place update. Everything the application persists inside its own folder - `AppPackager.preferences.json`, `AppPackager.windowstate.json`, `Packagers\packager-preferences.json`, the per-packager config JSONs, and the `Logs` folder - is moved aside, the folder is replaced with the new release, and the state is restored. Files from the old version that no longer ship are removed rather than left behind.

The GUI checks for updates itself: once per day, in the background, at launch. When a newer release exists it logs a line and shows an **Update available: vX.Y.Z.W** link at the bottom of the sidebar that opens the release page, alongside an **Update Now** button that runs the same bootstrapper against the current folder and relaunches the application. The files of the update go to `%LOCALAPPDATA%\AppPackager\update`. **Update Now** does not start while a run is in progress. A failed or unreachable check is logged and otherwise ignored - it never delays or blocks launch. The last check result is cached in `%LOCALAPPDATA%\AppPackager\update-check.json`.

## What It Does

Each packager script operates in two phases:

**Stage** - Downloads the latest installer from the vendor's official source, extracts metadata (version, publisher, detection info), generates install/uninstall wrapper scripts, and writes a `stage-manifest.json`. Everything is built locally under a configurable download root. No network share or ConfigMgr site required. When IntuneWinAppUtil is detected, Stage also builds a `.intunewin` beside the content.

**Package** - Reads the stage manifest, copies the content folder to a versioned UNC network share, and creates a ConfigMgr Application with the appropriate deployment type and detection method. In the GUI, **Publish to ConfigMgr** runs this phase. **Publish to Intune** builds a `.intunewin` from the staged content and publishes it to Intune as a Win32 app through Microsoft Graph. **Publish to WSUS** publishes the staged vendor installer to WSUS as a locally published update. Neither of those two needs a site connection, a file share, or the ConfigMgr console. See [WSUS Publishing](#wsus-publishing).

The GUI (`start-apppackager.ps1`) provides a visual front-end that discovers packager scripts automatically, lets you check latest versions, query ConfigMgr for current versions, and stage or publish selected applications.

**Drop to package** - Drag an `.msi` or `.exe` installer onto the window (or use the sidebar **Add Installer...** button - a drag from Explorer is silently blocked when the two processes run at different elevation levels) and the app analyzes it (engine detection, MSI property tables, silent-switch prediction), opens an editable manifest preview, and stages or packages it through the same manifest pipeline the packager scripts use. MSI identity is authoritative; for other installers the predicted values must be explicitly confirmed before Stage and Package enables. A dropped installer that turns out to be a recurring need can be saved as a starter packager script generated from the matching template, with identity, folders, and filename pre-filled and the download source left as the one remaining TODO.

For an NSIS installer the analysis reads the compiled script inside the file rather than guessing: the install directory, the uninstaller the script writes, the Add/Remove Programs key with its hive and 32/64-bit registry view, and the manifest's requested execution level. The uninstall command comes out as a real path (`"%LOCALAPPDATA%\App\Uninstall.exe" /S`), the detection rule targets the key the script writes (under `WOW6432Node` when a 32-bit installer never calls `SetRegView 64`), and a per-user installer - HKCU registration, a profile-relative install folder - is staged as an **Install for user** deployment type with HKCU detection, because a system-context run would install into the SYSTEM profile and never satisfy the detection. For an Inno Setup installer the compiled `[Setup]` header is read the same way: the ARP key is the real `<AppId>_is1` (GUID or name), `DisplayVersion` is the compiled `AppVersion` even when the stub has no file version, the install folder follows `DefaultDirName` and the 64-bit install mode, the uninstall command names `unins000.exe`, and `PrivilegesRequired=lowest` is what makes a setup per-user; an Inno Setup 6 stub is `asInvoker` and elevates itself, so its manifest alone says nothing about the context. An installer that accepts a mode switch (NSIS `/allusers` in electron-builder and MultiUser scripts, Inno Setup `/ALLUSERS` when `PrivilegesRequiredOverridesAllowed` includes the command line) gets an **Install For** toggle in the preview: the default is what the installer does without the switch, and choosing the other mode replaces the install arguments, uninstall command, install folder, detection key and hive, and deployment context together from that branch, so a per-machine deployment is never paired with a per-user uninstall or detection.

**Application Workbench** - fine-tune any packager from a window instead of its script: commands, hook scripts, detection, requirements, runtime, icon and extra files, saved as named profiles that survive updates. See [Application Workbench](#application-workbench).

**Script Signing** - sign the detection, requirement and install/uninstall scripts AppPackager stages with your own certificate, and refuse to publish anything that fails verification. See [Script Signing](#options-window) and [Code Signing Certificates](#code-signing-certificates).

**WSUS publishing** - publish the vendor installer to WSUS as a locally published update for computers that have an older version, with applicability rules mapped from its detection; approve (with a deadline), approve for removal, decline, expire, remove, revise or export published updates, and clean up the server; and import Microsoft Update Catalog updates by ID. See [WSUS Publishing](#wsus-publishing).

![AppPackager](screenshots/main-dark.png)

![Installer drop preview](screenshots/drop-preview.png)

## Prerequisites

| Requirement | Details |
|---|---|
| **OS** | Windows 10/11 or Windows Server 2016+ |
| **PowerShell** | 5.1 (ships with Windows) |
| **.NET Framework** | 4.7.2 or later (4.8 recommended; required by WPF GUI and MahApps.Metro) |
| **ConfigMgr Console** | Installed locally - provides `ConfigurationManager.psd1` (Package phase only) |
| **ConfigMgr Permissions** | RBAC rights to create Applications and Deployment Types (Package phase only) |
| **Local Admin** | Required for packager script execution |
| **7-Zip CLI** | Required by Adobe Reader for installer extraction. Installer analysis starts a `7z.exe` only when its file version is 19.0 or later, and its signature is valid or it has no signature and is in Program Files. The Adobe Reader Stage does the same check before it starts `7z.exe`, and stops when no file passes. Detected at launch and shown in Options, Tools; the detected `7z.exe` path is forwarded automatically to packagers, including non-default install locations. |
| **Network Share** | Write access to the ConfigMgr content share, for example, `\\fileserver\sccm$` (Package phase only) |
| **WSUS console** | WSUS targets only: the WSUS console or RSAT WSUS tools at the server's version (`Add-WindowsCapability -Online -Name Rsat.WSUS.Tools~~~~0.0.1.0` on Windows 10/11) |
| **WSUS permissions** | WSUS targets only: membership in the WSUS Administrators group on the WSUS server |

## Code Signing Certificates

AppPackager uses a code-signing certificate in two places, and each place has its own requirements. Both features are off until you configure them.

### Script signing certificate

Options > Security > Script Signing signs the detection, requirement, and install/uninstall scripts that AppPackager stages. Signing runs on the computer that runs AppPackager.

| Requirement | Details |
|---|---|
| Enhanced key usage | Code Signing (`1.3.6.1.5.5.7.3.3`) |
| Store | `Cert:\CurrentUser\My` (default) or `Cert:\LocalMachine\My` on the packaging computer. AppPackager selects the certificate by thumbprint only. |
| Private key | Present and usable by the account that runs AppPackager. The key never leaves the store. A key that needs a PIN or a hardware token can stop an unattended run. |
| Validity | Current. An expired or not-yet-valid certificate stops a signed build. |
| Hash | SHA-256 |
| Time stamp | Optional. A time-stamped signature stays valid after the certificate expires. **Timestamp Required** stops the build when no time stamp is produced. |
| Client trust | Clients need the certificate in **Trusted Publishers** and its issuing root in **Trusted Root Certification Authorities**, both in the local computer store. The client's PowerShell execution policy decides whether a signed script runs. |

### WSUS signing certificate

WSUS signs every update that AppPackager publishes. The WSUS server signs with the certificate in its own **WSUS** certificate store. Set that certificate in Options > Connections > WSUS with **Import PFX** or **Create Self-Signed**.

| Requirement | Details |
|---|---|
| Usage | Code Signing enhanced key usage (`1.3.6.1.5.5.7.3.3`) and the Digital Signature key usage |
| Key | RSA, 2048 bits or more. AppPackager refuses a smaller key. Clients reject update signatures from keys under 1024 bits (error `0x80096004`). |
| Private key | Exportable. **Import PFX** reads a PFX file that holds the private key and sends it to the server. A key on a smart card, a hardware token, an HSM, or a cloud signing service cannot be used. |
| Import connection | The PFX and its password travel inside the WSUS API call. AppPackager imports a PFX only when the WSUS API reports a secure connection, for example an SSL connection. |
| Validity | Current. Publishing stops when the certificate has expired. |
| Self-signed | **Create Self-Signed** asks the server to create the certificate. WSUS on Windows Server 2012 R2 and later does this only when `HKLM\SOFTWARE\Microsoft\Update Services\Server\Setup\EnableSelfSignedCertificates` = 1 (DWORD). Microsoft treats this path as deprecated. Use a certificate from your PKI in production. |
| Client trust | Clients need the certificate in **Trusted Publishers**, and also in **Trusted Root Certification Authorities** when it is self-signed (local computer stores). Clients also need the policy **Allow signed updates from an intranet Microsoft update service location**: `HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate`, `AcceptTrustedPublisherCerts` = 1 (DWORD). |
| Publishing computer | When AppPackager does not run on the WSUS server, that computer must trust the certificate the same way. Without that trust, publishing fails with "Verification of file signature failed". |
| Configuration Manager | When Configuration Manager manages the certificate for third-party updates, keep it in charge. A certificate set from AppPackager replaces it. |

**Export Certificate** saves the public certificate (`.cer`). Distribute it by Group Policy (Computer Configuration > Policies > Windows Settings > Security Settings > Public Key Policies), or run these commands elevated on each client:

```powershell
Import-Certificate -FilePath .\wsus-signing.cer -CertStoreLocation Cert:\LocalMachine\TrustedPublisher
Import-Certificate -FilePath .\wsus-signing.cer -CertStoreLocation Cert:\LocalMachine\Root   # self-signed only
```

### One certificate for both

One certificate can do both jobs when it meets both tables: Code Signing usage, RSA 2048 bits or more, and an exportable private key. A client that already trusts it for scripts then also accepts the WSUS updates, once the policy above is set.

A separate certificate for WSUS is safer. **Import PFX** puts the private key on the WSUS server. Every WSUS administrator can then publish content that clients run as SYSTEM, and a compromised WSUS server exposes a key that also signs scripts for every client. Issue a second certificate from the same template instead.

Updates imported from the Microsoft Update Catalog need no certificate from you: Microsoft signs them.

## Usage

### GUI

Launch the WPF front-end:

```powershell
.\start-apppackager.ps1
```

Or with custom parameters:

```powershell
.\start-apppackager.ps1 -SiteCode "MCM" -PackagersRoot "D:\CM\Packagers"
```

**No network or ConfigMgr actions occur on launch.** The GUI loads packager scripts locally (pre-populating the Latest and Last Checked columns from any persistent history) and waits for you to act.

![Setup](screenshots/setup.png)

The footer at the bottom of the window shows the saved site code and site server at the right end, for example `Site MCM`, a middle dot, then the site server, for example `cm01.contoso.com`. It shows `Site not set` when both are empty. The text is read-only: select it to open Options. Change the values only in Options, Connections, ConfigMgr. The Setup window sets them at the first start. The footer is hidden while ConfigMgr is not in **Systems in Use**.

**Sites** - the tool keeps the data of each ConfigMgr site in its own folder, `%LOCALAPPDATA%\AppPackagerData\sites\<site code>`: the site settings (provider, SQL Server of Discover, content share, DP Group, test collection, WSUS server), the ConfigMgr version of each application and the Check ConfigMgr result files. The list **Site Code** in Options, Connections, ConfigMgr switches to another site or starts a new one, and a run, a Check or a Discover scan blocks the switch. History, packaging options, per-application options, the logs and every secret stay global. The first start of this version copies the single-site files into the folder of the saved site code, checks the SHA-256 of each copy, and keeps the old files. See [Sites and site data](docs/reference/site-data.md).

**First-run setup** - on a computer with no `AppPackager.preferences.json` yet, a themed Setup window opens over the main window once the grid has loaded. It asks which systems you publish to (ConfigMgr, Intune, WSUS, in any combination) and then shows only the settings those systems need: Site Code, Site Server / SMS Provider, Content Share UNC and Download Root for ConfigMgr, Tenant ID, Client ID and Client Secret for Intune, and the WSUS server, port and SSL choice for WSUS. The selection is saved as **Systems in Use** (Options, Connections): the sidebar buttons of a system that is not in use stay disabled, whatever else is set, and a version check runs without a site code when ConfigMgr is not in use. Every selected system becomes a default One Click destination; change that in Options, Updates and CVEs, One Click. Saving writes the same preference keys the Options window writes - the client secret DPAPI-protected for the current Windows user, an empty secret box keeping any saved one - and the main window picks the settings up without a restart. A "Don't Show This Again" checkbox lets you dismiss the wizard permanently without configuring anything; skipping or closing it without that box ticked brings it back on the next launch. Existing installs are unaffected: a preferences file from an earlier version counts as already set up.

The sidebar has the workflow actions at the top, an **Add Installer...** button that feeds the drop-to-package intake, a single **Options** button below them, a sidebar comment field, and Debug Columns / theme toggles plus the installed version at the bottom:

- **One Click** - opens the plan for the apps you track in Options > Updates and CVEs > One Click, then runs Check Latest -> Stage -> Publish per destination without a prompt. See [One Click](#one-click). Multi-app loops (Check Latest, Stage, Package, One Click) run on a background STA runspace with an animated progress overlay so the window stays responsive instead of freezing during long downloads / extracts / ConfigMgr round-trips
- **Check Latest** - queries vendor sources for the latest version of selected applications
- **Check ConfigMgr** - queries your ConfigMgr site for the currently deployed version
- **Discover Unmanaged Software** - finds hidden apps that hardware inventory shows installed on devices and that have no ConfigMgr application, and offers to show them in the grid. See [Discover Unmanaged Software](#discover-unmanaged-software)
- **Stage Packages** - downloads installers, extracts metadata, generates wrappers and manifests locally, and builds a `.intunewin` when IntuneWinAppUtil is detected
- **Publish to ConfigMgr** - reads manifests, copies content to network share, creates ConfigMgr applications
- **Publish to Intune** - stages each checked app, builds its `.intunewin`, and publishes a Win32 app through Microsoft Graph
- **Publish to WSUS** - stages each checked app and publishes its installer to WSUS as an update for computers that have an older version
- **WSUS Updates** - lists the updates AppPackager published to WSUS; approve, approve for removal, decline, expire, remove, revise or export them, clean up the server, or import from the Microsoft Update Catalog
- **Convert ConfigMgr App to Intune** - converts an existing ConfigMgr application to Intune Win32 apps, one app for each deployment type. See [Convert a ConfigMgr application to Intune](#convert-a-configmgr-application-to-intune)

Each publish button sends the checked apps to its own destination, so the destination is chosen per run. A button whose system is not in use (Systems in Use, set in Setup or Options) or not configured is disabled, and its tooltip says what to set: the ConfigMgr console and a site code for ConfigMgr, Tenant ID, Client ID and Client Secret for Intune, and a WSUS server for WSUS.

All workflow actions share the same persistent history file at `%LOCALAPPDATA%\AppPackager\app-history.json`, so Latest Version and Last Checked survive across sessions.

### Options window

**Options** opens one window with a tree of sections on the left and the section on the right. OK saves every section that you opened, in one step. Cancel discards all changes. The search box above the tree finds a setting by name: type a name and press Enter, and the window opens the section and puts the cursor in the field.

![The ConfigMgr section of Options](docs/images/options-configmgr.png)

| Section | What it sets |
|---|---|
| Connections | Systems in Use, ConfigMgr, WSUS, Intune, and a Test Connection button for each. |
| Packaging | Folders, deployment type defaults, the application title rule and the Post Packaging steps. |
| Applications | One grid of all applications (architecture, install scope, supersedence, version in title, version rule and more), then the install options of Adobe Acrobat Reader, Beyond Compare 5, Citrix Workspace App, DBeaver Community, Microsoft 365 Apps, SQL Server Management Studio and TeamViewer Host, and the local installer sources. |
| Updates and CVEs | One Click, the product filter and the CVE lookup. |
| Security | Script Signing. |
| Tools | The detected console, Content Prep Tool, 7-Zip and icon pack, and GitHub Authentication. |
| About | The version and the update check. |

The Setup window and Options use the same fields for the site, the SMS Provider, the content share, the download root, Intune and WSUS. A value that you type in Setup is the value that Options shows.

**Connections, ConfigMgr** - Site Code, Site Server / SMS Provider, Discover Source, the site database (SQL Server, SQL Instance, SQL Port, Database Name) and the Content Share UNC. The SMS Provider is the `$ProviderMachineName` value from the ConfigMgr AdminUI connect script. Discover uses either the site database over SQL or the administration service over HTTPS with the signed-in Windows account. The site database fields apply only to the SQL source. Discover connects to `server\instance,port`. An empty field takes its value from the site definition, and an empty database name means `CM_<site code>`. A name of the form `server\instance,port` in the SQL Server field shows split into the three fields. Console Status shows whether the console is installed on this computer.

**Connections, WSUS** - the server, the port, Use SSL, the signing certificate, the classification, the approval group and Decline Superseded. The port is 8530 for HTTP and 8531 for HTTPS. The port follows Use SSL until you type a custom port. A port outside 1 to 65535 stops the save. See [WSUS Publishing](#wsus-publishing).

**Connections, Intune** - Cloud (Commercial, which includes GCC, US Government GCC High or US Government DoD), Tenant ID, Client ID and Client Secret. Publish to Intune stages the app, builds the `.intunewin`, and publishes it through Graph, with no site connection, file share, or console requirement; ConfigMgr-specific features like deployment conditions, variant splits, auto-distribute, and test deployment do not apply. Intune publishing needs an Entra app registration with `DeviceManagementApps.ReadWrite.All`. The secret is DPAPI-protected for the current Windows user. Repeat publishes update the existing Intune app (new content version on the same identity) instead of creating duplicates; detection rules are mapped from the stage manifest, and assignment stays with the operator in the Intune console.

**Connections, Test Connection** - one button for each system. ConfigMgr tests the selected Discover Source: SQL opens the site database; the administration service checks the site and performs bounded HTTPS reads. WSUS connects to the server and reads its signing certificate. Intune requests a Graph token. Each test uses the values that are in the fields, before you select OK.

**Packaging, Folders** - Download Root, the Packagers Folder and Content Layout. Content Layout selects the share folder shape for packaged content: **Nested** (`Applications\Vendor\App\Version`, the default - an app's versions sit adjacent, so retention pruning is deleting old version folders in place) or **Flat** (`Applications\Vendor-App-Version`, one folder per package, for org conventions that mandate it). It applies to future Package runs; existing content stays where it is, so pick one and stay with it - mixing layouts splits content across two trees.

**Review before staging** - the Stage button opens a **Configure** dialog for each selected application that has install options: SQL Server Management Studio, DBeaver Community, Adobe Acrobat Reader, Beyond Compare 5, the Microsoft 365 packagers, the Citrix Workspace App packagers and TeamViewer Host. The dialog shows the fields of that application's Options section, starting from the saved values. **Continue** applies the values to that Stage run only: the packager reads them through `APP_PACKAGER_RUN_OPTIONS`, and the preferences file, `Packagers\packager-preferences.json` and the Citrix and TeamViewer settings files stay as they are. **Cancel** skips the application and writes a line to the log. Turn on **Install Options Review** in Options, Packaging, Folders to skip the dialog and use the saved values. A packager with `ReviewBeforeStage: Yes` in its header shows the dialog anyway. Batch runs, One Click, Package and Full Run never show it. The Microsoft 365 dialog leaves out the imported configuration.xml rows, because importing or removing that file stores it.

**Packaging, Deployment Type Defaults** - the estimated and maximum runtime, Fallback Distribution Points and Neighbor/Default DP. **Fallback Distribution Points** maps to `-ContentFallback`: **Allow** (the default) lets a client use distribution points in the site default boundary group when no distribution point in its current or neighbor boundary groups has the content; **Deny** keeps the client on its current and neighbor boundary groups. **Neighbor/Default DP** maps to `-SlowNetworkDeploymentMode` and sets the deployment option when the client uses a distribution point in a neighbor boundary group or the site default boundary group: **Download content and install** (`Download`, the default) or **Do not download content** (`DoNothing`). Both settings apply to future Package runs; existing deployment types keep their settings. Intune publishing does not use them.

**Packaging, Application Title** - Include Version and Remove Version. See Application Title below.

**Packaging, Post Packaging** - when Distribute Content is on and DP Group is set, every Package phase (manual or One Click) calls `Start-CMContentDistribution -ApplicationName <app> -DistributionPointGroupName <group>` after creating the ConfigMgr Application. "Already been targeted" is silently treated as success so re-packaging is idempotent. The test-deployment fields unlock only when Distribute Content is on and a DP Group is set (without content on a DP a test deployment could never install). With a collection name, the Package phase follows content distribution with `New-CMApplicationDeployment -Name <app> -CollectionName <collection> -DeployAction Install -DeployPurpose Available -AvailableDateTime (Get-Date)` - Available, immediately, default options. With Create Collection selected, a missing collection is created as an empty direct-membership device collection limited to All Systems; otherwise a missing collection logs a warning and the deployment is skipped. An already-existing deployment is treated as success so re-packaging stays idempotent.

**Packaging, Post Packaging, Verify Content** - off by default. When it is on, the Package phase reads each file on the file share once, after the copy and before it creates the ConfigMgr Application, and compares the SHA-256 with the stage manifest. The log shows one line with its size for each file of 1 MiB or more and one summary line with the count and the total size for the smaller files, and a file that differs fails the package with its path in the message. When it is off, Package compares file names, lengths and last write times on the share and reads no file there. The check is slower for large packages.

Stage builds `<app>-<version>.intunewin` from the staged content (setup reference: `install.bat`) beside the local staged version folder. **Publish to ConfigMgr** copies that file beside the network content version folder, and builds it first when the stage has none. The artifact is written beside the version folders, never inside them, so stage hash verification is unaffected. Prep failures log a warning and never fail the run. The step runs once IntuneWinAppUtil.exe is detected. **Tools** shows the detection: it checks the stored preferences path, `%LOCALAPPDATA%\AppPackager\Tools`, and PATH once per launch, and its Download button fetches the Microsoft Win32 Content Prep Tool from Microsoft's repository, keeping the file only after its Authenticode signature verifies as Valid and Microsoft-signed. The tool is never redistributed with AppPackager.

ConfigMgr Console detection runs once per launch. It scans the registry ARP entries for "Configuration Manager Console", then falls back to `$env:SMS_ADMIN_UI_PATH` and known install paths to locate `ConfigurationManager.psd1`. Check ConfigMgr, Publish to ConfigMgr, and One Click with Stage and Publish to ConfigMgr create the missing `CMSite` PSDrive with `New-PSDrive -PSProvider CMSite -Root <SMS Provider>`, matching the AdminUI connect prompt, then show a themed "Console Required" warning and bail when the module can't be found on the workstation.

**Applications** - the settings that packagers read at Stage time. Each application has its own section. Every option has a tooltip, and the vendor source of each switch is in the [installer options audit](docs/reference/installer-options-audit.md).

- **Adobe Acrobat Reader** - Edition (English downloads the `en_US` installer; Multilingual downloads Adobe's MUI installer) and, for Multilingual, the languages to install: a list of Adobe locale codes or **All Languages**. English is always installed, and the Reader UI follows the language of the operating system (`LANG_LIST`, `SUPPRESSLANGSELECTION=1` through `setup.ini`). Four options write Adobe properties to the same `setup.ini` key: `EULA_ACCEPT=YES`, `DISABLEDESKTOPSHORTCUT=1`, `ENABLE_CHROMEEXT=0` and `DISABLE_BROWSER_INTEGRATION=YES`. Update Mode writes `UPDATE_MODE` (0, 2, 3 or 4). A MUI base takes the MUI update. Detection and the application name do not change with the edition. To see the installed languages on a client, read `UserLangList` under `HKLM\SOFTWARE\WOW6432Node\Adobe\Acrobat Reader\DC\Installer` (for example `de_DE,en_US,fr_FR`), or list `Reader\Locale` in the install folder.
- **Beyond Compare 5** - License Key File, chosen with a file browser. Stage places it beside the installer as `BC5Key.txt`, where setup reads it to register the product. Stage and Package stop when no key file is available. The packager also takes `-KeyFile` directly, overriding the stored path. Remote Profiles and Saved Passwords add `/DisableRemoteProfiles` and `/DisableSavedPasswords` (Beyond Compare 5.2 and later).
- **Citrix Workspace App** - install-switch coverage in six sub-sections: Store, Installation, Plugins and Add-Ons, Update and Telemetry, Store Policy and Components ADDLOCAL. The sections apply to both the Current Release and the LTSR packagers. The Citrix Workspace App section has a command-line preview.
- **DBeaver Community** - Install Scope (System installs machine-wide to `C:\Program Files\DBeaver` with `/allusers`; User installs to `%LOCALAPPDATA%\DBeaver` with `/currentuser`, needs no elevation, and drives a per-user uninstall command and detection path) and AI Features, which sets the environment variable `DBEAVER_AI_DISABLED=true` after install. The DBeaver packager also takes `-InstallScope` and `-DisableAI` directly, overriding these stored values.
- **Microsoft 365 Apps** - Company Name, Channel, Deploy Mode, Languages, a checkbox grid of `ExcludeApp` entries and the install behavior values of the Office Deployment Tool (OfficeMgmtCOM, Updates, FORCEAPPSHUTDOWN, RemoveMSI, MigrateArch, SharedComputerLicensing, DeviceBasedLicensing). The section links to the Office Deployment Tool download and to the configuration.xml reference. **Import** checks a configuration.xml of your own (well-formed XML, a `Configuration` root, an `Add` element with a `Product` that has an `ID`), stores a copy in `Packagers\m365-configuration.user.xml`, and shows its name and size. The file stays on this computer. With **Use My Own configuration.xml** selected, the generated settings are disabled and the packagers use the file. They still set `OfficeClientEdition`, `Version`, `SourcePath` and a silent `Display`, keep the channel of the file, and keep their own detection. A file with a `SourcePath` stages in the Managed mode, and a file without one stages in the Online mode. **Preview** shows the install XML of the four Microsoft 365 products.
- **SQL Server Management Studio** - UI Mode, install path, download first, installer update, Workloads (`--add`), recommended and optional components, Languages (`--addProductLang`), Package Cache (`--nocache`), out-of-support components and Running SSMS (`--force`). Recommended and optional components need at least one workload.
- **TeamViewer Host** - API Token, Custom Config ID, Assignment Options and Desktop Shortcut. The packager installs the TeamViewer Host MSI from its installer source folder, and the four settings become the MSI properties APITOKEN, CUSTOMCONFIGID, ASSIGNMENTOPTIONS and DESKTOPSHORTCUTS=0 on the install command line. An empty value is not passed. AppPackager stores the API token in `Packagers\teamviewer-host-config.json` with DPAPI for the current Windows user. Options protects a plain token of an earlier version when it reads the file, and keeps no copy of the old file. The packager reads a plain token and does not change the file. Options and the packager delete a `teamviewer-host-config.json.bak` that holds a plain token, when the file itself can be read. The install script of the package holds all four values in clear text.
- **Local Installer Sources** - one folder per packager whose installer a script cannot download: a vendor sign-in (Citrix Workspace, TeamViewer Host) or a bot protection (TortoiseSVN). You put the file in the folder by hand. Stage takes the file with the highest version from the folder (the ProductVersion of an MSI file) and stages under that version; the packager reads no web page for the version. Stage asks for the folder when it is not set. The packager also takes `-SourceFolder` directly, overriding the stored folder. See [Installer source folders](#installer-source-folders).

M365 Deploy Mode controls how Office 365 products are staged and detected:
- **Managed (offline source)** - downloads the full Office source (~2.3 GB per product), pins a specific version, uses file version detection. Requires monthly repackaging to stay current.
- **Online (CDN)** - stages only the ODT setup.exe and config XML (~7 MB). Endpoints download the latest version directly from the Office CDN at install time. Detection is existence-only. Deploy once, never repackage.

CWA switches persist to `Packagers/citrix-workspace-switches.json`; TeamViewer Host config persists to `Packagers/teamviewer-host-config.json`; packager-facing M365, company name, SSMS, DBeaver, Adobe, Beyond Compare 5 and local source values are mirrored to `Packagers/packager-preferences.json`. GUI preferences persist to `AppPackager.preferences.json`. [Settings](docs/reference/settings.md) lists every key and where Options edits it.

**Updates and CVEs, One Click** - configures the **One Click** sidebar button. Pick which packagers the tracked set includes (Track column), set the default destinations (ConfigMgr, WSUS, Intune) and, per row, the destinations of an app that differs from the default. A row with no destination box checked is skipped. Choose what a run does with a ConfigMgr application that already exists (skip or overwrite; a run never asks), toggle Force on Launch (bypasses cadence and the duplicate guard), and set per-app cadence overrides in the grid. Tracked apps and their settings persist to `AppPackager.preferences.json`. Default Cadence for each packager is read from its `UpdateCadenceDays:` header tag (falling back to 7 days); per-app overrides in this section take precedence.

**Updates and CVEs, Product Filter** - show or hide individual packager scripts in the main grid, grouped by vendor in a checkbox TreeView with Select All / Select None helpers. Hidden Applications persist to `AppPackager.preferences.json`. **Not Offered by Discover** shows how many apps discovery leaves out; **Clear List** empties that list on OK. On the first Check ConfigMgr run, the tool offers to auto-hide applications not found in your ConfigMgr environment.

**Updates and CVEs, CVE Lookup** - the NVD API Key, the cache time of a lookup and Look Up CVEs After Check ConfigMgr.

**Requirement rules** - These rules are optional and off for every application until you add one in the [Application Workbench](#application-workbench) under Requirements & Variants. The client evaluates them at deployment evaluation time, so no collections are involved. Three site conditions ship, matched by name so a condition your site already has is reused; their names and the VPN Adapter Patterns are edited in that same section and persist to `Packagers/condition-templates.json`:

- **Architecture** - `Any` / `x64 only` / `ARM64 only`, backed by a WQL global condition on `Win32_Processor.Architecture` (9 = x64, 12 = ARM64). The numeric property compares identically on every OS language, and unlike the OS-platform requirement list it needs no update when a new Windows version releases.
- **OS languages** - comma-separated culture codes (for example `de-DE, en-US`) mapped onto the site's built-in Operating System Language condition with a OneOf rule. Useful when a packaged build is single-language and MUI or English builds are deployed separately.
- **Network** - `Any` / `VPN only` / `On-site only`, backed by a Boolean script global condition that reports whether an IP-enabled adapter description matches a configurable VPN client pattern list (or an interface alias contains `vpn`). `VPN only` suits a small CDN-sourced deployment that should avoid downloading large content over the tunnel; `On-site only` suits its full-content counterpart.

Before copying content or changing ConfigMgr, Publish to ConfigMgr checks the exact application title and asks **Overwrite**, **Skip**, or **Cancel Run** if it already exists, even at a different version. One Click applies the policy saved in Options, Updates and CVEs, One Click instead of asking. Overwrite replaces deployment types while keeping the application and its deployments. Skip leaves it unchanged; Cancel stops the remaining run. **Do this for all remaining conflicts** applies only to the current run.

**Security, Script Signing** - Authenticode signing for the scripts AppPackager stages.

![The Script Signing section](docs/images/options-script-signing.png)

- Sign Detection Scripts, requirement scripts and install/uninstall scripts independently. A require switch fails the run instead of publishing unsigned content.
- Certificate by thumbprint from `CurrentUser\My` or `LocalMachine\My`, optional timestamp server, and a test button that signs and verifies a temporary file.
- Signed launchers drop `-ExecutionPolicy Bypass`. The client's execution policy and Trusted Publishers store decide whether a script runs, so the certificate has to reach the clients.
- Vendor scripts that already carry an intact signature are left alone; unsigned ones are signed with your certificate. A PSADT package enters through its `.ps1`, not its `.exe`.
- Certificate requirements: see [Code Signing Certificates](#code-signing-certificates).

**Tools, GitHub Authentication** - shows how AppPackager signs in to the GitHub API and the requests that are left this hour. The optional **GitHub Token** field stores a personal access token with DPAPI for the current Windows user. The order is `GITHUB_TOKEN`, `GH_TOKEN`, the saved token, then `gh auth token`. A token gives 5000 requests per hour; without one the limit is 60. The app never writes the token to a log.

**Tools** - shows the detected console, Content Prep Tool, 7-Zip and the icon pack. The icon pack has Download and Install from file buttons.

**About** - application name, installed version (parsed from the script header, the single source of truth), MIT license, a clickable link to the GitHub repository, the timestamp of the last update check, and the latest known release. The same **Update Now** action offered in the sidebar is repeated here, enabled only once a check has found a newer release; a **Release Notes** button opens the releases page.

### WSUS Publishing

Configure **Options > Connections > WSUS**, check the apps, and click **Publish to WSUS**. Each app is staged, and its vendor installer is published to WSUS as a locally published update. An app that WSUS cannot carry shows **WSUS: not supported** in the Status column, and the log names the reason. One Click publishes to WSUS for every row whose WSUS box is checked; a ConfigMgr application that already exists and is skipped does not stop the WSUS publish.

WSUS publishing updates installed applications only. WSUS offers an update only to a computer where the detection finds the application with an older version. A computer without the application never gets the update. Use a ConfigMgr or Intune deployment for a first installation.

Microsoft runtimes:

| Packager | WSUS result |
|---|---|
| package-aspnethostingbundle8.ps1, package-aspnethostingbundle10.ps1 | Publishes. The update reads the hosting bundle's own Add/Remove Programs entry: its name and its version. |
| package-msvcruntimesx64.ps1, package-msvcruntimesx86.ps1 | Publishes. The update compares the file version of `vcruntime140.dll` in `System32` (x64) or `SysWOW64` (x86). |
| package-msvcruntimes.ps1 | Stops: its `install.ps1` starts two installers. Use the x64 and x86 packagers for WSUS. |

A newer .NET runtime of the same major, for example the Windows Desktop Runtime, raises the shared .NET host, but it does not hide an older hosting bundle. The ConfigMgr and Intune detection script and the WSUS rules read the same entry: the hosting bundle's own Add/Remove Programs entry.

Requirements on the computer that runs AppPackager:

- Windows PowerShell 5.1 or PowerShell 7. The WSUS administration API is a .NET Framework assembly that loads only in Windows PowerShell, so under PowerShell 7 every WSUS call (server status, publish, approve, expire, remove, catalog import, signing certificate) runs in a `powershell.exe` child process that the app starts and waits for; the result and the log lines come back to the app. Windows PowerShell 5.1 must stay installed for that. The Configuration Manager console module imports under PowerShell 7 with its site provider.
- The WSUS console at the server's version: the optional feature **RSAT: Windows Server Update Services Tools** on Windows 10 or 11, or `Install-WindowsFeature UpdateServices-UI` on Windows Server.
- An account in the **WSUS Administrators** group on the server.
- Network access to the server's API port (8530 for HTTP, 8531 for HTTPS by default) and to its `UpdateServicesPackages` and `WSUSTemp` shares.
- A WSUS signing certificate that this computer trusts when it is not the WSUS server. See [Code Signing Certificates](#code-signing-certificates).
- A patched WSUS server. CVE-2025-59287 is a critical remote code execution vulnerability in WSUS; install the October 2025 WSUS security update or later before you expose ports 8530 and 8531.

Requirements on clients: they get updates from the WSUS server, they trust the signing certificate, and they have the **Allow signed updates from an intranet Microsoft update service location** policy (see [WSUS signing certificate](#wsus-signing-certificate)). If clients use **Specify source service for specific classes of Windows Updates**, confirm that the source for Other Updates is Windows Server Update Services.

| Setting | Effect |
|---|---|
| WSUS Server, Port, Use SSL | The API endpoint of the server. The port follows Use SSL (8530 or 8531) until you type another one. SSL is recommended, and a PFX import requires a secure connection. |
| Classification | The WSUS classification of every published update. |
| Approve for Group | Approves each new update for this computer group. Leave it empty to approve later from **WSUS Updates**: the WSUS console does not list locally published updates. |
| Decline earlier versions | Declines the AppPackager updates of the same application that have a lower version. |

**Test Connection** shows the server version, the account role, whether the connection is secure, and the signing certificate. **Create Self-Signed**, **Import PFX**, and **Export Certificate** manage the signing certificate. **Load Groups** reads the computer groups for the approval box.

A publish runs these steps:

1. It checks the manifest before it contacts the server. It stops, with the reason, for a variant set, an MSIX or Office Deployment Tool package, a per-user or interactive install, a custom install command or script, an `install.ps1` that does more than start the installer, staged files in a subfolder, a detection that step 4 cannot map to rules, or a payload larger than 2047 MB. The row then shows **WSUS: not supported**.
2. It verifies every payload file against the SHA-256 that Stage recorded.
3. It builds the update from the staged files and the manifest's silent arguments. The update carries every file that Stage recorded, except the files that AppPackager generates: the install and uninstall scripts, the icon, and the detection and requirement scripts. An MSI receives only its `PROPERTY=value` arguments, and `/norestart` becomes `REBOOT=ReallySuppress`. An EXE maps exit codes 0 and 1707 to success, and 3010 and 1641 to success with a restart.
4. It maps the detection to applicability rules. The update counts as installed when the rules find this version or a newer one. WSUS offers the update only when the rules find the application with an older version. The rules come from the first source that applies:
   - A WsusDetection block in the packager. It names the product's Add/Remove Programs entry (publisher, name, version) for WSUS only. ConfigMgr and Intune keep the detection.
   - The detection, when it compares a version: a file version, or a registry value under a key that every version uses.
   - For an MSI installer, the Add/Remove Programs entry that the MSI registers: its name, publisher, version, and the Windows Installer flag, so that a copy of the product installed by another installer does not match. The `WSUS publish:` line in the log names this entry.

   When no source applies, the publish stops. Examples: an EXE whose detection only checks that a file or key exists, compares text, reads a per-version Windows Installer product key, runs a script, or reads a per-user location.
5. Each new update gets its own ID. A repeat publish of the same version finds the existing update by its identity line (application, profile, version), unless that update is expired. It stops when the stage differs from that update (see the plan digest below). Otherwise it applies the approval and the decline of earlier versions again, unless the update is declined on the server.
6. It lists the AppPackager updates of the same application that have a lower version as superseded. An update with a higher version stays as it is.
7. A failed approval or decline does not undo the publish. The row shows **Published, warning** (**Packaged, WSUS warning** after a One Click ConfigMgr + WSUS run), and the log names the failure.

Every update goes under the vendor **AppPackager** and the product **AppPackager Applications**. One category keeps the server under its limit of locally published categories. With Configuration Manager, select that product in the software update point's Products list and the chosen classification in its Classifications list, then synchronize software updates. WSUS removes the category with the last AppPackager update and creates it again, with the same ID, at the next publish. Configuration Manager keeps the product selected. Until the next publish, each synchronization writes `Requested category not found` for the product to `wsyncmgr.log`.

![The WSUS section of Options](docs/images/options-wsus.png)

![WSUS Updates](screenshots/wsus-updates.png)

**WSUS Updates** in the sidebar lists the updates AppPackager published, with their approvals and state, and acts on the selected updates. **Show Updates from Other Publishers** also lists locally published updates from other tools. An update with the **Type** `Application` comes from an earlier build that could install on computers without the application. A new publish does not supersede or decline it, and the publish log names it. Expire and remove it.

| Action | Effect |
|---|---|
| Approve for Group | Approves the update for installation by one computer group. An optional deadline in UTC makes clients install by that time. A past deadline means now. One approval exists for each group, so a new approval replaces the old one. |
| Approve for Removal | Approves the update for removal by one computer group. WSUS accepts this only for an update that supports removal. An MSI update does. An EXE update carries no uninstall command, and WSUS refuses it. |
| Decline | Removes all approvals; clients are no longer offered the update. Approving again reverses it. |
| Expire | Marks the update expired and declines it. Clients stop seeing it, and it cannot be approved for install again. It cannot be undone. |
| Expire Superseded | Expires every listed update that a newer version replaces and that is not expired. |
| Remove | Declines the update, deletes it from the WSUS database and deletes its package folder on the server. It cannot be undone. Computers that installed the update keep the software. |
| Edit Title and Description | Revises the title and the description of one update. WSUS keeps the approvals and raises the revision. The files, the rules and the install command cannot change. |
| Clean Up Server | Runs the WSUS cleanup (Delete unneeded local published content files, Decline expired updates) and deletes the package folders in `UpdateServicesPackages` that no update owns, also the older `Title_PackageId` folders. A folder younger than 10 minutes stays. |
| Export CSV | Saves the listed updates, with the revision and the approvals, to a CSV file. |

The **Revision** column shows the revision number of each update, and **Approved For** shows each group with its deadline and an approval for removal.

The same actions, except **Edit Title and Description**, run from the command line with `Invoke-AppPackagerWsus.ps1`. Its first word is the command: `List`, `Approve`, `ApproveRemoval`, `Decline`, `Expire`, `ExpireSuperseded`, `Remove`, `CleanUp` or `Export`.

```powershell
.\Invoke-AppPackagerWsus.ps1 List -Server wsus01.contoso.com
.\Invoke-AppPackagerWsus.ps1 Approve -UpdateId 11111111-2222-3333-4444-555555555555 -Group Pilot -DeadlineUtc '2027-01-15 08:00'
.\Invoke-AppPackagerWsus.ps1 ExpireSuperseded -Yes
.\Invoke-AppPackagerWsus.ps1 CleanUp -WhatIf
```

`Expire`, `ExpireSuperseded`, `Remove` and `CleanUp` cannot be undone. They run only with `-Yes`. Without it the script stops with exit code 1 and changes nothing. `-WhatIf` needs no `-Yes`.

The exit code is 0 when every update succeeded and 1 when one failed. The same functions run from Windows PowerShell 5.1 or PowerShell 7 through the module `Packagers\AppPackagerWsus.psd1`: `Get-WsusPublishedUpdates`, `Set-WsusPublishedUpdateState`, `Invoke-WsusExpireSuperseded`, `Update-WsusPublishedUpdateText`, `Invoke-WsusServerCleanup` and `Export-WsusPublishedUpdateList`. `Set-WsusPublishedUpdateState`, `Invoke-WsusExpireSuperseded` and `Update-WsusPublishedUpdateText` return a result with `Ok` and `Message` for each update. `Get-WsusPublishedUpdates` returns the update rows. `Invoke-WsusServerCleanup` returns one result for the whole server. `Export-WsusPublishedUpdateList` returns the path of the file.

To retire an update, expire it. To clean up, remove it after that. A repeat publish of the same version finds the update on the server and compares a plan digest that is stored in its description: the install command, the installer, the rules, the return codes and the hashes of the files. When the stage is the same, the publish reports the update as already published. When it differs, WSUS cannot change the update, so the publish stops and tells you to expire the update first. The next publish then creates a new update with a new ID. An update that an earlier release published has no digest and is accepted. With Configuration Manager, let the software update point synchronize between the two steps, so that Configuration Manager also shows the update as expired. WSUS refuses to remove an update that another update still references. Expire such an update instead. Select **Clean Up Server** after removals: the WSUS cleanup does not delete the package folders of removed updates.

For the signing certificate and the client trust, see [WSUS Signing Certificate and Client Trust](docs/core/wsus-signing-certificate.md). For the whole life of an update, see [WSUS Updates](docs/core/wsus-updates.md). For a server with no Configuration Manager site, see [Set Up a Standalone WSUS Server](docs/core/wsus-standalone.md).

**Catalog Import**, a button in the WSUS Updates window, imports Microsoft updates that do not synchronize automatically, from update IDs or catalog links. The WSUS server downloads the metadata itself, so it needs internet access.

WSUS publishes the install only. Removal stays with ConfigMgr, Intune, or the vendor uninstaller.

### One Click

One Click is the unattended run: the plan, the run, and the report.

![One Click plan](screenshots/one-click-plan.png)

1. **Plan.** The button opens the plan window. One row per tracked application: the version the last check found, the destination boxes (ConfigMgr, WSUS, Intune), the version last published to each destination, the planned steps, and the reason for every skip. The count line reads, for example, `12 application(s), 2 skipped: 9 to ConfigMgr, 4 to WSUS, 0 to Intune`. A line above the grid names a destination that is not ready (not in use, or a setting missing) and the scope of each publish: the DP Group and test collection for ConfigMgr, the approval group for WSUS, and that an Intune app is created without an assignment. Include and the destination boxes apply to this run only. **Plan Only** writes the plan as a report without running anything.
2. **Run.** The grid becomes the progress grid: the step per row, then the result per destination. Nothing asks during the run: an application that already exists in ConfigMgr follows the policy saved in Options > Updates and CVEs > One Click, and an application without its local source folder is dropped from the run before it starts. A failed application does not stop the next one. The row outcome is Failed when any destination failed, else Published when any destination published, else Not supported when a destination refused, else Skipped. Pause and Cancel stay on the main window.
3. **Report.** Every run writes `Logs\OneClick\one-click-<timestamp>.md` and `.json`: start, end, operator, computer, action, scope, and per application the version, the outcome, the result per destination with its identifier (the ConfigMgr application name, the WSUS package ID, the Intune app ID), and the reason for a skip or a refusal. The Markdown file ends with the rollback pointers. **Open report** opens the last one; **Run history** opens the folder.

The duplicate guard reads the version last published to each destination from `%LOCALAPPDATA%\AppPackager\app-history.json`: a version that a destination already has is not published there again, and a destination checked since the last publish gets the current version without a vendor change. **Force** ignores the guard and the cadence. WSUS still reuses the update it holds for the same version (the result reads `already on the server`); expire that update first to publish the version again. A destination that refused a version (`WSUS: not supported`) is not tried again for that version unless Force is set. Each publish record and each refusal carries the destination instance it was written for (site code and provider, WSUS server and port, Intune tenant) and the build it carried (Workbench profile, revision and signing policy): a record from another instance does not count, and a changed profile or signing policy publishes again. Records written before the instance was recorded count for any instance until the next publish replaces them. When the ConfigMgr publish succeeds but its supersedence step fails (Options, Packaging, Supersedence), the row is Published with the result `supersedence not applied`, and the version stays pending in the history. The next run does not publish it again: it runs the lookup and the supersedence step for that application only (the plan step `Supersedence`, the row outcome Superseded), and Force publishes it again instead. One Click also refuses to act when the vendor reports a version older than the one last seen, or older than the version a destination already holds; the result reads `Vendor older than last seen` or `published 5.7.1 is newer than 5.7.0`.
### Application Workbench

Fine-tune any packager without editing its script. Open it from the sidebar, or right-click a row and pick **Edit Application...**.

![Application Workbench](screenshots/workbench.png)

- Every field shows the packager's value as inherited; change it and it becomes a custom value with a per-field reset.
- Install & Uninstall: keep the generated command, add before/after scripts, or replace it with your own.
- Detection, requirements, variant overrides, runtime, install context, icon and extra source files.
- Changes save to a named profile per application. **Save** updates the active profile, **Save as** copies it, `default` is the packager as shipped.
- The review pane lists ConfigMgr and Intune findings before you build; Stage and the three Publish buttons run from the window.
- Profiles live under `%LOCALAPPDATA%\AppPackagerData\Workbench`, outside the install folder, so updates never touch them.
- One Click rebuilds an application when its vendor version, profile or signing policy changed.
- The same build runs from the command line through `Invoke-AppPackagerBuild.ps1`, see [Command Line](#command-line).

**Requirements & Variants** - attach any of the three site conditions to the application. A **Variant Split** is offered where the packager declares `SupportsVariants:` (`Architecture`, `Language`, `Network`): one application, one deployment type per variant, each gated by its own rule with an unconditional fallback last; the selection reaches the packager as `APP_PACKAGER_VARIANTS`. **Install For** (`Default`, `System`, `User`) is offered where the packager declares `SupportsInstallModes:`, meaning the installer takes a mode switch (NSIS `/allusers` and `/currentuser`, Inno Setup `/ALLUSERS` and `/CURRENTUSER`). Choosing the other mode rewrites the staged package from that mode's branch: the switch in the install and uninstall arguments, the uninstaller path, the detection hive, view and folder, and the deployment type's install behavior. The choice reaches the Stage phase as `APP_PACKAGER_INSTALL_MODE`; a Stage that cannot honor it fails instead of staging the wrong mode.

**Install & Uninstall** - the install and uninstall command lines the deployment type will carry, against the shipped defaults with a per-field reset. Overrides reach the packager as `APP_PACKAGER_COMMANDS`, are recorded in the stage manifest, and an explicit override always beats the manifest's generated command.

**Application Title** - **Packager default**, **Include Version** (separate applications per release), or **No version** (one perpetual application, useful for browsers). **Options > Packaging > Application Title > Include Version** sets the default for every application, and **Remove the Release Version from the Vendor Product Name** (available while the first box is clear) strips the release version from a vendor product name that carries it, such as 7-Zip 26.03, Slido 2.3.1, or Tableau 2026.2; a per-application choice here overrides both. Versionless updates still ask before overwriting. Content folders and detection remain versioned. Changing the setting does not rename or migrate existing applications or deployments; choose the naming before establishing a perpetual deployment.

Global conditions are created on the site the first time a rule needs them. A signed or changed script condition gets its own name carrying a short content hash, so an existing condition is never rewritten under another application's feet. Requirement resolution fails the run before anything is created when a rule can't be built - a package never silently ships without the rules configured for it.

### Sidebar comment and toggles

The optional **Administrative Comment** field sits in the sidebar below the Options button for per-run entry. **Debug Columns** and **Light Theme** are toggle switches at the sidebar bottom. Window size, position, theme, and debug-column state are persisted automatically across sessions.

### Grid features

- **Filter box** - narrows the grid by application, vendor, status, or CM name as you type
- **Right-click context menu** on any row - Edit application, Open Log Folder, Open Staged Folder, Open Network Share, Copy Latest Version
- **Ctrl+Select** any row to open the vendor's product page in the default browser
- **Row hover tooltips** - hover over any row to see the application's description from the packager script
- **Selection cycle header** - selecting the checkbox column header cycles none -> all -> updates only -> none; selection acts on the rows the filter shows and the glyph reflects the current bulk state
- **Pause / Resume / Cancel** - long multi-app runs can pause after the current app, resume, or cancel without hiding the log drawer. Cancel also stops IntuneWinAppUtil and the other child processes of the run
- **One run at a time** - a start button does nothing while a run is in progress, and the log says so. When you close the window during a run, AppPackager asks first. The default answer is **No**
- **Real-time log streaming** - Stage, Package, and One Click stream packager output line-by-line into the log pane as it runs; the UI keeps the newest 4,000 lines while disk logs remain complete
- **CVE columns** - CVEs (the CVEs that affect the ConfigMgr version), Max CVSS, KEV, Fixed by Update (how many of them the latest release removes) and Newest CVE per row after Check CVEs; the CVE count opens a window with every CVE and its links. See [CVE lookup](#cve-lookup).
- **Debug Columns toggle** - exposes CMName, Script filename, Vendor URL, Last Checked, CVEs Checked (ISO 8601 UTC), Max EPSS and NVD updated columns for deeper inspection
- **Tooltips** on all interactive controls - hover over any field or button for a description of its purpose

### Network requests

AppPackager has no service and no backend. Every network call comes from one of these places:

| Who sends it | What it sends | Where to look |
|---|---|---|
| The packager script | A version lookup, then the installer download. The GUI starts `Packagers\package-<app>.ps1` as a child `powershell.exe` with `-GetLatestVersionOnly` (Check latest, One Click) or `-StageOnly` (Stage). The script calls `curl.exe` against the vendor site; 96 packagers read `https://api.github.com/repos/<owner>/<repo>/releases/latest`. | The `GitHub API URL` and `Download URL` lines in the packager log under `Logs\`. |
| `Get-GitHubApiCurlArgs` in `Packagers\AppPackagerCommon.psm1` | The bearer token every GitHub call carries: `GITHUB_TOKEN`, then `GH_TOKEN`, then the token saved in Options, Tools, then `gh auth token`. Without a token the calls are anonymous, 60 per hour per address. | Options, Tools, GitHub Authentication. |
| `start-apppackager.ps1` | The update check: `https://api.github.com/repos/jasonulbright/app-packager/releases/latest`, once per 24 hours at launch, cached in `%LOCALAPPDATA%\AppPackager\update-check.json`. The icon pack and Content Prep downloads from the Options window. The `rate_limit` probe behind the GitHub Authentication row. | The log pane at launch. |
| Convert a ConfigMgr application to Intune (sidebar button, or `Convert-CMApplicationToIntune.ps1`) | Reads the application from the ConfigMgr site with `Get-CMApplication`, read-only. With `-Package` it downloads `IntuneWinAppUtil.exe` once from the Microsoft GitHub repository and checks its signature. With `-Publish` it calls Microsoft Graph v1.0 (`deviceAppManagement/mobileApps`) and Azure Storage, as the Package phase does. | The log and the conversion report. |
| The Package phase | Writes to the file share and the ConfigMgr provider, or to Intune through Microsoft Graph, or to the WSUS server. No vendor call. | The log pane. |
| Check CVEs (`Packagers\AppPackagerVulnerability.psm1`) | One NVD read per product of the checked apps: `https://services.nvd.nist.gov/rest/json/cves/2.0` with the CPE vendor and product, paged at 2000 records and kept on disk for six hours; `https://cvedb.shodan.io/cves` with the ConfigMgr version and the latest version when NVD fails and no saved records exist; `https://api.first.org/data/v1/epss` with up to 100 CVE ids per call; the CISA KEV catalog `https://www.cisa.gov/sites/default/files/feeds/known_exploited_vulnerabilities.json` once per day. Every call carries the `AppPackager` user agent and the NVD key from Preferences when one is set. `curl.exe` gets a key or a token on standard input, not on the command line. Nothing is sent to the other CVE sites; the report and the CVE window only link to them. The scheduled monitor adds one POST of the run summary (counts and report paths, no CVE text) to the webhook URL in `monitor-config.json`, when one is set. | The `GET <url> -> HTTP <code>` and `POST <url> -> HTTP <code>` lines in the log pane or the monitor log. |
| Discover Unmanaged Software (`Packagers\AppPackagerDiscovery.psm1`) | The selected source: SQL uses one read-only Windows-authenticated connection to the site database; the administration service uses HTTPS GET with the signed-in Windows account. Both return distinct application names and Add/Remove Programs titles, versions and architectures. Admin Service reads split large ranges and use `ResourceID` only in `$filter`; no client property is selected. Nothing is written. | The `Discover Unmanaged Software:` lines in the log pane. |

The Application Workbench sends nothing. Saving a profile writes a file under `%LOCALAPPDATA%\AppPackagerData\Workbench`; Stage and Publish from the Workbench run the same packager script and Package phase as the main window.

To see what one packager sends, run the same command the GUI runs:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File Packagers\package-notepadplusplus.ps1 -SiteCode XXX -GetLatestVersionOnly
```

Behind a proxy that inspects SSL, `curl.exe` trusts the Windows certificate store; a failure names the URL and the HTTP status.

### Command Line

Run a packager script directly:

```powershell
# Stage only - download, extract metadata, generate wrappers + manifest
.\Packagers\package-chrome.ps1 -StageOnly

# Package only - read manifest, copy to network, create ConfigMgr app
.\Packagers\package-chrome.ps1 -PackageOnly -SiteCode "MCM" -Comment "Initial deployment" -FileServerPath "\\fileserver\sccm$"

# Both phases in sequence (original behavior)
.\Packagers\package-chrome.ps1 -SiteCode "MCM" -Comment "Initial deployment" -FileServerPath "\\fileserver\sccm$"

# Check the latest available version without downloading or creating a ConfigMgr application
.\Packagers\package-chrome.ps1 -GetLatestVersionOnly
```

Or drive one application through a workbench profile without the GUI:

```powershell
# Stage 7-Zip through the "Managed" profile
.\Invoke-AppPackagerBuild.ps1 -Application catalog:package-7zip -Profile Managed -Stage

# Stage and package with runtime run overrides for this build only
.\Invoke-AppPackagerBuild.ps1 -Application package-git.ps1 -Profile default -Target ConfigMgr -Stage -Package -EstimatedMinutes 10 -MaximumMinutes 25

# Stage 7-Zip and publish it to WSUS, approved for the Pilot group
.\Invoke-AppPackagerBuild.ps1 -Application package-7zip.ps1 -Target WSUSOnly -Package -WsusServer wsus01.contoso.com -WsusPort 8531 -WsusUseSsl -WsusApprovalGroup Pilot
```

| Parameter | Description |
|---|---|
| `-Application` | `catalog:package-7zip`, `custom:<script>`, `byo:<id>`, or a packager file name |
| `-Profile` | Profile name or id; `default` (the packager's own behavior) when omitted |
| `-Version` | Package this version instead of the latest |
| `-Target` | One of the target names in the table below. The default is `ConfigMgr`. The old names `MECM`, `MECMAndIntune` and `MECMAndWSUS` still load. |
| `-WsusServer` / `-WsusPort` / `-WsusUseSsl` | WSUS server for the WSUS targets. Each value not given comes from the Wsus section of the preferences file. |
| `-WsusClassification` | The WSUS classification of the published update |
| `-WsusApprovalGroup` / `-WsusDeclineSuperseded` | Approve each new update for a computer group; decline the AppPackager updates of the same application that have a lower version |
| `-Stage` / `-Package` | One or both phases; at least one is required |
| `-DownloadRoot` | Local staging root; a non-default profile stages under its own subfolder |
| `-EstimatedMinutes` / `-MaximumMinutes` | Run overrides for this build; never written back to the profile |
| `-PackagersRoot` / `-LogFolder` | Locations, defaulting beside the script |
| `-SiteCode` / `-ProviderMachineName` / `-FileServerPath` | ConfigMgr connection and share, as the packagers take them |
| `-Comment` | Administrative comment stored on the application |

A target names the destinations of a publish. ConfigMgr, Intune and WSUS are independent, and each one is optional. A target that does not name ConfigMgr needs no site code, no content share and no Configuration Manager console. The default value of `-Target` is `ConfigMgr`. You can choose any other target. A value that is not a target name stops the run and lists the valid names. It never selects a destination.

| Target | ConfigMgr | Intune | WSUS |
|---|---|---|---|
| `ContentOnly` | No | No | No |
| `ConfigMgr` | Yes | No | No |
| `IntuneOnly` | No | Yes | No |
| `WSUSOnly` | No | No | Yes |
| `ConfigMgrAndIntune` | Yes | Yes | No |
| `ConfigMgrAndWSUS` | Yes | No | Yes |
| `IntuneAndWSUS` | No | Yes | Yes |
| `ConfigMgrAndIntuneAndWSUS` | Yes | Yes | Yes |

`-Package` cannot publish to Intune. Use `-Stage` for a target that names Intune, and publish to Intune in the application window.

It creates the run snapshot, sets the child environment and launches the packager exactly as the GUI does, so a scheduled build and a selection of the button produces the same content. A WSUS target publishes the manifest staged in the same run, so a target that names both ConfigMgr and WSUS needs `-Stage` and `-Package` together. The result object carries a `Wsus` block. A failed publish sets exit code 1. A failed approval or decline after a successful publish also sets exit code 1, and `Wsus.Warnings` names it. A `custom:` script lives under `<workbench data root>\scripts`, outside the install folder, and must import `AppPackagerCommon.psd1` by its full path; it builds from the command line only, since the main grid lists the `Packagers` folder.

### Supersedence

Supersedence is a setting of the application and it is off until you turn it on (Options, Applications, All Applications: a default, a choice for each application, and a bulk bar for the checked applications, the filtered applications, all applications or none). An application with supersedence on keeps the version in its name. At Package the tool looks for the older application with the same title and vendor, takes the highest version below the new one and asks first: **Yes** applies it, **Skip** packages without it, **No** stops the run, and **Remember this answer** keeps the answer for the run. The older application is not changed, and the tool does not rewrite the detection of published applications. One Click and the command line never apply a supersedence unless `-SupersedenceAnswer Yes` is given.

### Convert a ConfigMgr application to Intune

`Convert-CMApplicationToIntune.ps1` reads an application that already exists in ConfigMgr and turns it into Intune Win32 apps. The application does not need to come from App Packager. The conversion only reads the site: it never changes the application.

In the GUI, select **Convert ConfigMgr App to Intune** in the sidebar. Enter the exact application name and choose the output folder. The site code box is read-only and shows the site code from Options. **Preview** writes the plan and the report and copies no content. **Convert** also copies the content, and can build the `.intunewin` files and publish the apps with the Intune values saved in Options. The report prints in the log pane, and the output folder holds the files in the table below. The button needs the ConfigMgr console on the computer and ConfigMgr in Systems in Use. The GUI runs the script below as a child process.

```powershell
# Plan the conversion and copy the content. Nothing is published.
.\Convert-CMApplicationToIntune.ps1 -ApplicationName 'Contoso Viewer' -SiteCode MCM -OutputRoot D:\Converted

# Also build the .intunewin files
.\Convert-CMApplicationToIntune.ps1 -ApplicationName 'Contoso Viewer' -SiteCode MCM -OutputRoot D:\Converted -Package

# Build and publish through Microsoft Graph, with the tenant values saved in Options
.\Convert-CMApplicationToIntune.ps1 -ApplicationName 'Contoso Viewer' -SiteCode MCM -OutputRoot D:\Converted -Publish -UseSavedSettings
```

Run it on a computer with the ConfigMgr console. The output folder holds one folder per application, and in it:

| File or folder | Content |
|---|---|
| `<deployment type>\Content` | A copy of the deployment type's content |
| `<deployment type>\stage-manifest.json` | The Intune app: commands, rules, return codes, minimum hardware |
| `<deployment type>\Package\*.intunewin` | The package, with `-Package` |
| `conversion-report.txt` | What converted, and every finding |
| `relationships.json` | Dependencies and supersedence found in the application |

How each part converts:

| ConfigMgr | Intune |
|---|---|
| Windows Installer and script deployment types | One Win32 app each |
| App-V, MSIX, web, Mac and mobile deployment types | Not converted. The report names them. |
| MSI product code | Product code rule |
| File, folder, registry key and registry value clauses joined by And, including And groups | Native rules, with the 32-bit and 64-bit view kept |
| Or, wildcards, dates, sizes and prefix comparisons, or a group that holds one of these | One PowerShell detection script with the same logic (see `-NativeDetectionOnly`) |
| Script detection | The same script |
| Operating system architecture, memory, processors | Native app properties |
| Operating system language, Windows 11 floors, "none of" rules | A requirement script |
| Return codes and restart behavior | Return codes and restart behavior |
| Install for system or user | Install behavior system or user |
| Dependencies and supersedence | Listed in `relationships.json`. Microsoft Graph v1.0 has no resource for them, so create them in the Intune admin center. |
| Maximum run time | Recorded in the manifest. Graph v1.0 has no property for it. |

An application with several deployment types becomes several Intune apps, named `<application> - <deployment type>`. ConfigMgr installs the first deployment type, by priority, whose requirements pass. Intune evaluates each app on its own, so two apps could both install. The default strategy `PerDeploymentType` prevents that: each app gets a requirement script that is false when a higher-priority deployment type applies. Apps with disjoint architectures need no script. A deployment type that a higher-priority type always shadows is not converted. A deployment type below a requirement that cannot be evaluated outside ConfigMgr stops the conversion of that type; the strategy `AssignByGroup` converts it without the exclusion, and each app then goes to its own device group.

A deployment type with a requirement that has no Intune equivalent, such as a custom global condition, is not converted, because the Intune app would install on devices where ConfigMgr skips that type. `-AllowUntranslatedRequirements` converts it without that requirement.

The apps carry the identity tag `AppPackager:cm:<application>/<deployment type>` in their notes, so a repeat run updates the same apps.

All packager scripts accept the same core parameters:

| Parameter | Description |
|---|---|
| `-SiteCode` | ConfigMgr site code PSDrive name (default: `MCM`) |
| `APP_PACKAGER_CM_PROVIDER` | Optional environment override for the SMS Provider computer used to create a missing `CMSite` PSDrive |
| `APP_PACKAGER_REQUIREMENTS` | Optional environment JSON (`{"SchemaVersion":1,"Rules":[...]}`) of requirement rule specs applied to the deployment type; the GUI sets it per app from the Requirements section of the Workbench |
| `APP_PACKAGER_VARIANTS` | Optional environment JSON selecting a multi-deployment-type variant split for packagers that declare `SupportsVariants:`; the GUI sets it from the Variant split column |
| `APP_PACKAGER_INSTALL_MODE` | Optional `CurrentUser` or `AllUsers` for packagers that declare `SupportsInstallModes:`; the Stage phase rewrites arguments, uninstaller, detection and install behavior from that branch of the installer. The GUI sets it from the Install for column |
| `APP_PACKAGER_INSTALLER_TYPE` | Optional `EXE` or `MSI` for packagers that declare `SupportsInstallerTypes:`; the Stage phase stages that installer type with its own silent switches, wrapper and detection. The GUI sets it from the Installer Type column; the CLI reads it from the saved deployment conditions. |
| `APP_PACKAGER_RUN_OPTIONS` | Optional environment JSON (`{"Preferences":{...},"Files":{"name.json":"path"}}`) of the install options that the Configure dialog changed for one Stage run. `Get-PackagerPreferences` replaces the saved keys with `Preferences`; `Resolve-PackagerRunFile` returns the path in `Files`. The GUI sets it; nothing is saved. |
| `APP_PACKAGER_COMMANDS` | Optional environment JSON of per-app install/uninstall command overrides; the GUI sets it from the Commands editor. Ignored with a warning when a DeploymentTypes manifest carries per-deployment-type commands |
| `APP_PACKAGER_RUN_SNAPSHOT` | Path of this run's snapshot: the application, profile, profile revision, resolved assets and run overrides the Stage phase applies. Set by the GUI and the CLI; absent means the packager's own defaults |
| `APP_PACKAGER_SIGNING` | Optional environment JSON of the script signing policy; the GUI sets it from Options > Security > Script Signing |
| `APP_PACKAGER_WORKBENCH_ROOT` | Optional override of the workbench data root (default `%LOCALAPPDATA%\AppPackagerData\Workbench`), so a child resolves the same store as its caller |
| `APP_PACKAGER_DOWNLOAD_ROOT` | Optional root whose `_cache` folder holds downloaded installers, shared by every profile of every application |
| `APP_PACKAGER_ON_EXISTING` | Optional `Skip` (default), `Overwrite`, or `Fail`, deciding what a Package run does when the site already holds this application at this version. `Overwrite` replaces the deployment types in place, keeping the application object and its deployments. An unrecognized value fails the run |
| `-Comment` | Optional administrative comment stored on the ConfigMgr application Description |
| `-FileServerPath` | UNC root containing the `Applications` folder (default: `\\fileserver\sccm$`) |
| `-DownloadRoot` | Local root folder for staging (default: `C:\temp\ap`) |
| `-EstimatedRuntimeMins` | ConfigMgr deployment type estimated runtime (default: `15`) |
| `-MaximumRuntimeMins` | ConfigMgr deployment type maximum runtime (default: `30`) |
| `-StageOnly` | Run only the Stage phase |
| `-PackageOnly` | Run only the Package phase |
| `-GetLatestVersionOnly` | Output the latest version string and exit |
| `-OnExisting` | Passed through to `New-MECMApplicationFromManifest`: `Skip` / `Overwrite` / `Fail`. Outranks `APP_PACKAGER_ON_EXISTING`; unset falls through to that variable and then to `Skip` |
| `-LogPath` | Path to a structured log file (timestamps + severity levels) |

## Supported Applications (317)

All 317 packagers parse cleanly, expose the standard `-GetLatestVersionOnly` / `-StageOnly` / `-PackageOnly` contract, and generate ASCII install/uninstall wrappers. Packagers whose CMName omits the version (by design) reuse the same ConfigMgr Application across versions: when the packaged `SoftwareVersion` differs from the existing application's, the Package phase replaces the deployment type (new one is created under a staging name, the old one removed, then renamed - a deployed application refuses to drop its last deployment type) and updates the application's version; an unchanged version remains an idempotent no-op.

**PowerShell 7 by release channel.** Microsoft Learn ("PowerShell Support Lifecycle", https://learn.microsoft.com/en-us/powershell/scripting/install/powershell-support-lifecycle) names two kinds of PowerShell 7 release: Long Term Servicing (LTS, today 7.6, supported until 14-Nov-2028) and Stable, the release between two LTS releases (the page still lists 7.7 as a preview, although 7.7.0 is published). Three packagers cover them, each with its own name and CMName so that they live side by side in the grid and in ConfigMgr:

| Packager | Name in the grid | Channel | Package |
|---|---|---|---|
| `package-powershell7.ps1` | PowerShell 7 LTS (MSI) | LTS line 7.6, never another line | Microsoft MSI for all users, remoting and all-users scope; updates through Microsoft Update (`USE_MU=1`) |
| `package-powershell7msix.ps1` | PowerShell 7 Stable (MSIX, per user) | Stable (7.7) | Microsoft MSIX, single-user, no PowerShell remoting, no all-users scope (Learn, "Limitations of a MSIX-based installation") |
| `package-devolutionspowershell.ps1` | PowerShell 7 (Devolutions, third party) | Follows the Devolutions pwsh-distro releases | Third-party MSI with the Microsoft payload; Microsoft does not support it |

The LTS packager keeps its file name, so Discover, One Click and the saved history find it as before; only the name in the grid changed. All three use the CPE `cpe:2.3:a:microsoft:powershell`, and the CVE lookup reads the version of each line.

The catalog grew from 108 to 284 across releases 1.4.0.16-1.4.0.24 by porting every viable entry from a 933-application enterprise catalog review. [CATALOG-PARITY.csv](CATALOG-PARITY.csv) records the disposition and reasoning for all 933 entries - what was added, what was already covered, and why each skipped application was skipped (licensed suites, managed agents, end-of-life products, download walls, component libraries, and niche tools, each with evidence). Every packager is verified at stage level with installer magic-byte checks before content is accepted; a core set is additionally end-to-end validated against a live ConfigMgr site.

| Script | Vendor | Application | Detection Type |
|---|---|---|---|
| package-7zip.ps1 | 7-Zip | 7-Zip | RegistryKeyValue |
| package-adobereader.ps1 | Adobe Inc. | Adobe Acrobat Reader | File version |
| package-agentransack.ps1 | Mythicsoft | Agent Ransack | RegistryKeyValue |
| package-aimp.ps1 | AIMP DevTeam | AIMP | File existence |
| package-amazondcv.ps1 | Amazon Web Services | Amazon DCV Client | RegistryKeyValue |
| package-amazonworkspaces.ps1 | Amazon Web Services | Amazon WorkSpaces | RegistryKeyValue |
| package-anaconda.ps1 | Anaconda, Inc. | Anaconda Distribution | File existence |
| package-androidstudio.ps1 | Google | Android Studio | File existence |
| package-anyburn.ps1 | PowerSoft | AnyBurn | RegistryKeyValue |
| package-anydesk.ps1 | AnyDesk Software GmbH | AnyDesk | File version |
| package-anypointstudio.ps1 | MuleSoft | Anypoint Studio | File existence |
| package-appinstaller.ps1 | Microsoft | App Installer (WinGet) | Script (provisioned package version) |
| package-powershell7msix.ps1 | Microsoft | PowerShell 7 Stable (MSIX, per user) | Script (provisioned package version) |
| package-apppackagersuite.ps1 | Jason Ulbright | AppPackager Suite (User) | RegistryKeyValue |
| package-arduinoide.ps1 | Arduino | Arduino IDE | RegistryKeyValue |
| package-asperaconnect.ps1 | IBM | IBM Aspera Connect (x64) | RegistryKeyValue |
| package-aspnethostingbundle10.ps1 | Microsoft | ASP.NET 10 Server Hosting Bundle (x64) | Script (ARP entry, version) |
| package-aspnethostingbundle8.ps1 | Microsoft | ASP.NET 8 Server Hosting Bundle (x64) | Script (ARP entry, version) |
| package-audacity.ps1 | Audacity Team | Audacity | RegistryKeyValue |
| package-awscli.ps1 | Amazon | Amazon AWS Command Line Interface | RegistryKeyValue |
| package-awssamcli.ps1 | Amazon Web Services | AWS SAM CLI | RegistryKeyValue |
| package-awsssmplugin.ps1 | Amazon Web Services | Session Manager Plugin | File existence |
| package-awstools.ps1 | Amazon | Amazon AWS Tools for Windows | RegistryKeyValue |
| package-awsvpnclient.ps1 | Amazon | AWS VPN Client | RegistryKeyValue |
| package-axcrypt.ps1 | AxCrypt | AxCrypt | Script |
| package-azurecli.ps1 | Microsoft | Azure CLI (x64) | RegistryKeyValue |
| package-azurefunctionscore.ps1 | Microsoft | Azure Functions Core Tools | RegistryKeyValue |
| package-azurepowershell.ps1 | Microsoft | Azure PowerShell (Az module, x64) | RegistryKeyValue |
| package-azurestorageexplorer.ps1 | Microsoft | Azure Storage Explorer (x64) | File existence |
| package-bambustudio.ps1 | Bambu Lab | Bambu Studio | File version |
| package-bcuninstaller.ps1 | Marcin Szeniak | Bulk Crap Uninstaller | RegistryKeyValue |
| package-beyondcompare5.ps1 | Scooter Software | Beyond Compare 5 | RegistryKeyValue |
| package-bitwarden.ps1 | Bitwarden Inc. | Bitwarden Desktop (x64) | File version |
| package-bleachbit.ps1 | BleachBit | BleachBit | File version |
| package-blender.ps1 | Blender Foundation | Blender | RegistryKeyValue |
| package-boxdrive.ps1 | Box | Box Drive | RegistryKeyValue |
| package-brave.ps1 | Brave Software | Brave Browser | File version |
| package-bruno.ps1 | Bruno Software Inc | Bruno | RegistryKeyValue |
| package-bulkrenameutility.ps1 | TGRMN Software | Bulk Rename Utility | RegistryKeyValue |
| package-calibre.ps1 | Kovid Goyal | calibre | RegistryKeyValue |
| package-calibrite.ps1 | Calibrite | Calibrite PROFILER | File version |
| package-ccleaner.ps1 | Piriform Software Ltd. | CCleaner | RegistryKeyValue |
| package-certifytheweb.ps1 | Webprofusion | Certify The Web | RegistryKeyValue |
| package-chefworkstation.ps1 | Chef Software | Chef Workstation | RegistryKeyValue |
| package-chrome.ps1 | Google | Google Chrome | RegistryKeyValue |
| package-chromeremotedesktophost.ps1 | Google | Chrome Remote Desktop Host | RegistryKeyValue |
| package-citrixworkspace-cr.ps1 | Cloud Software Group | Citrix Workspace app for Windows (Current Release) | RegistryKeyValue |
| package-citrixworkspace-ltsr-arm64.ps1 | Cloud Software Group | Citrix Workspace app for Windows (LTSR ARM64) | RegistryKeyValue |
| package-citrixworkspace-ltsr-x64.ps1 | Cloud Software Group | Citrix Workspace app for Windows (LTSR x64) | RegistryKeyValue |
| package-citrixworkspace-ltsr-x86.ps1 | Cloud Software Group | Citrix Workspace app for Windows (LTSR x86) | RegistryKeyValue |
| package-clockify.ps1 | CAKE.com | Clockify | RegistryKeyValue |
| package-cloudcompare.ps1 | CloudCompare Project | CloudCompare | File version |
| package-cloudflarewarp.ps1 | Cloudflare | Cloudflare WARP | RegistryKeyValue |
| package-cmake.ps1 | Kitware | CMake | RegistryKeyValue |
| package-codemeterruntime.ps1 | WIBU-SYSTEMS | CodeMeter Runtime Kit | Compound |
| package-colourcontrastanalyser.ps1 | TPGi | Colour Contrast Analyser | RegistryKeyValue |
| package-corretto-jdk11-x64.ps1 | Amazon | Amazon Corretto JDK 11 (x64) | RegistryKeyValue |
| package-corretto-jdk11-x86.ps1 | Amazon | Amazon Corretto JDK 11 (x86) | RegistryKeyValue |
| package-corretto-jdk17.ps1 | Amazon | Amazon Corretto JDK 17 (x64) | RegistryKeyValue |
| package-corretto-jdk21.ps1 | Amazon | Amazon Corretto JDK 21 (x64) | RegistryKeyValue |
| package-corretto-jdk25.ps1 | Amazon | Amazon Corretto JDK 25 (x64) | RegistryKeyValue |
| package-corretto-jdk8-x64.ps1 | Amazon | Amazon Corretto JDK 8 (x64) | RegistryKey existence |
| package-corretto-jdk8-x86.ps1 | Amazon | Amazon Corretto JDK 8 (x86) | RegistryKey existence |
| package-cpuz.ps1 | CPUID | CPU-Z | File existence |
| package-cryptomator.ps1 | Skymatic | Cryptomator | RegistryKeyValue |
| package-cura.ps1 | UltiMaker | UltiMaker Cura | RegistryKeyValue |
| package-cutepdfwriter.ps1 | Acro Software Inc. | CutePDF Writer | RegistryKey existence |
| package-cyberduck.ps1 | iterate GmbH | Cyberduck | File existence |
| package-datagrip.ps1 | JetBrains | DataGrip | RegistryKey existence |
| package-daxstudio.ps1 | DAX Studio | DAX Studio | File existence |
| package-dbbrowsersqlite.ps1 | DB Browser for SQLite Team | DB Browser for SQLite | RegistryKeyValue |
| package-dbeaver.ps1 | DBeaver Corp | DBeaver Community | File version |
| package-dbvisualizer.ps1 | DbVis Software AB | DbVisualizer | File version |
| package-defraggler.ps1 | Piriform Software Ltd. | Defraggler | File version |
| package-dellcommandupdate.ps1 | Dell Inc. | Dell Command Update | File version |
| package-devolutionspowershell.ps1 | Devolutions | PowerShell 7 (Devolutions, third party) | File version |
| package-displaylink.ps1 | DisplayLink | DisplayLink Graphics | File version |
| package-dngrep.ps1 | dnGREP | dnGREP | RegistryKeyValue |
| package-dotnet10both.ps1 | Microsoft | .NET 10 Desktop Runtime (x86+x64) | Compound grouped OR: (x86-N AND x64-N) OR (x86-N+1 AND x64-N+1) file existence |
| package-dotnet8.ps1 | Microsoft | .NET 8 Desktop Runtime (x86+x64) | Compound grouped OR: (x86-N AND x64-N) OR (x86-N+1 AND x64-N+1) file existence |
| package-dotnet9x64.ps1 | Microsoft | .NET 9 Desktop Runtime (x64) | File existence |
| package-draftable.ps1 | Draftable | Draftable Desktop | RegistryKeyValue |
| package-drawio.ps1 | JGraph Ltd | draw.io | RegistryKeyValue |
| package-duodesktop.ps1 | Cisco | Duo Desktop | RegistryKeyValue |
| package-edge.ps1 | Microsoft | Microsoft Edge | Compound (OR, 2x File version) |
| package-everything.ps1 | Voidtools | Everything (x64) | RegistryKeyValue |
| package-firefox.ps1 | Mozilla | Mozilla Firefox | File version |
| package-firefoxesr.ps1 | Mozilla | Mozilla Firefox ESR | File version |
| package-freecad.ps1 | FreeCAD Team | FreeCAD | RegistryKeyValue |
| package-gcpw.ps1 | Google | Google Credential Provider for Windows | RegistryKeyValue |
| package-geogebra.ps1 | International GeoGebra Institute | GeoGebra Classic 6 | RegistryKeyValue |
| package-gephi.ps1 | Gephi Consortium | Gephi | File existence |
| package-gimp.ps1 | The GIMP Team | GIMP (x64) | RegistryKeyValue |
| package-git.ps1 | The Git Development Community | Git for Windows (x64) | File version |
| package-githubcli.ps1 | GitHub | GitHub CLI | RegistryKeyValue |
| package-githubdesktop.ps1 | GitHub | GitHub Desktop (User) | RegistryKeyValue |
| package-go.ps1 | Google | Go Programming Language | RegistryKeyValue |
| package-goland.ps1 | JetBrains | GoLand | RegistryKey existence |
| package-googledrive.ps1 | Google | Google Drive for desktop | RegistryKeyValue |
| package-gpg4win.ps1 | g10 Code GmbH | Gpg4win | RegistryKeyValue |
| package-graphviz.ps1 | Graphviz | Graphviz | RegistryKeyValue |
| package-greenshot.ps1 | Greenshot | Greenshot | File existence |
| package-grepwin.ps1 | Stefan Kueng | grepWin | RegistryKeyValue |
| package-gsudo.ps1 | gerardog | gsudo | RegistryKeyValue |
| package-handbrake.ps1 | HandBrake Team | HandBrake | File version |
| package-hashtools.ps1 | Binary Fortress Software | HashTools | File version |
| package-heidisql.ps1 | Ansgar Becker | HeidiSQL | File version |
| package-hwmonitor.ps1 | CPUID | HWMonitor | File existence |
| package-iapdesktop.ps1 | Google | IAP Desktop (x64) | RegistryKeyValue |
| package-imageglass.ps1 | Duong Dieu Phap | ImageGlass (x64) | RegistryKeyValue |
| package-inkscape.ps1 | Inkscape Project | Inkscape | RegistryKeyValue |
| package-intunedebugtoolkit.ps1 | MSEndpointMgr | Intune Debug Toolkit | RegistryKeyValue |
| package-irfanview.ps1 | Irfan Skiljan | IrfanView | File version |
| package-jabradirect.ps1 | GN Audio A/S | Jabra Direct | File version |
| package-joplin.ps1 | Laurent Cozic | Joplin | File version |
| package-kdiff3.ps1 | KDE e.V. | KDiff3 | RegistryKeyValue |
| package-keepass.ps1 | Dominik Reichl | KeePass | RegistryKeyValue |
| package-keepassxc.ps1 | KeePassXC Team | KeePassXC | RegistryKeyValue |
| package-keystoreexplorer.ps1 | Kai Kramer | KeyStore Explorer | RegistryKeyValue |
| package-kreya.ps1 | riok GmbH | Kreya | RegistryKeyValue |
| package-krita.ps1 | KDE | Krita | RegistryKeyValue |
| package-liberica-jdk21.ps1 | BellSoft | Liberica JDK 21 (x64) | RegistryKeyValue |
| package-libreoffice.ps1 | The Document Foundation | LibreOffice | RegistryKeyValue |
| package-m365apps-x64.ps1 | Microsoft | M365 Apps for Enterprise (x64) | File version (WINWORD.EXE) |
| package-m365apps-x86.ps1 | Microsoft | M365 Apps for Enterprise (x86) | File version (WINWORD.EXE) |
| package-m365project-x64.ps1 | Microsoft | M365 Project (x64) | File version (WINPROJ.EXE) |
| package-m365project-x86.ps1 | Microsoft | M365 Project (x86) | File version (WINPROJ.EXE) |
| package-m365visio-x64.ps1 | Microsoft | M365 Visio (x64) | File version (VISIO.EXE) |
| package-m365visio-x86.ps1 | Microsoft | M365 Visio (x86) | File version (VISIO.EXE) |
| package-malwarebytes.ps1 | Malwarebytes | Malwarebytes | RegistryKeyValue |
| package-mariadb-server.ps1 | MariaDB | MariaDB Server (x64) | RegistryKeyValue |
| package-mattermost.ps1 | Mattermost | Mattermost Desktop (x64) | RegistryKeyValue |
| package-mongodbcompass.ps1 | MongoDB | MongoDB Compass | RegistryKeyValue |
| package-mremoteng.ps1 | mRemoteNG | mRemoteNG | RegistryKeyValue |
| package-ms-openjdk17-exe-user.ps1 | Microsoft | Microsoft Build of OpenJDK 17 (x64, EXE, per user) | RegistryKeyValue (user context) |
| package-ms-openjdk17-exe.ps1 | Microsoft | Microsoft Build of OpenJDK 17 (x64, EXE) | RegistryKeyValue |
| package-ms-openjdk17-msi-user.ps1 | Microsoft | Microsoft Build of OpenJDK 17 (x64, MSI, per user) | File (user context) |
| package-ms-openjdk17-msi.ps1 | Microsoft | Microsoft Build of OpenJDK 17 (x64, MSI) | RegistryKeyValue |
| package-ms-openjdk21-exe-user.ps1 | Microsoft | Microsoft Build of OpenJDK 21 (x64, EXE, per user) | RegistryKeyValue (user context) |
| package-ms-openjdk21-exe.ps1 | Microsoft | Microsoft Build of OpenJDK 21 (x64, EXE) | RegistryKeyValue |
| package-ms-openjdk21-msi-user.ps1 | Microsoft | Microsoft Build of OpenJDK 21 (x64, MSI, per user) | File (user context) |
| package-ms-openjdk21-msi.ps1 | Microsoft | Microsoft Build of OpenJDK 21 (x64, MSI) | RegistryKeyValue |
| package-ms-openjdk25-exe-user.ps1 | Microsoft | Microsoft Build of OpenJDK 25 (x64, EXE, per user) | RegistryKeyValue (user context) |
| package-ms-openjdk25-exe.ps1 | Microsoft | Microsoft Build of OpenJDK 25 (x64, EXE) | RegistryKeyValue |
| package-ms-openjdk25-msi-user.ps1 | Microsoft | Microsoft Build of OpenJDK 25 (x64, MSI, per user) | File (user context) |
| package-ms-openjdk25-msi.ps1 | Microsoft | Microsoft Build of OpenJDK 25 (x64, MSI) | RegistryKeyValue |
| package-msodbcsql18.ps1 | Microsoft | Microsoft ODBC Driver 18 for SQL Server (x64) | RegistryKeyValue |
| package-msoledb.ps1 | Microsoft | Microsoft OLE DB Driver 19 for SQL Server (x64) | RegistryKeyValue |
| package-msvcruntimes.ps1 | Microsoft | Microsoft Visual C++ v14 Redistributable (x86+x64) | Compound (AND, 2x RegistryKeyValue) |
| package-msvcruntimesx64.ps1 | Microsoft | Microsoft Visual C++ v14 Redistributable (x64) | File version |
| package-msvcruntimesx86.ps1 | Microsoft | Microsoft Visual C++ v14 Redistributable (x86) | File version |
| package-musescore.ps1 | MuseScore | MuseScore Studio | RegistryKeyValue |
| package-mysqlconnectornet.ps1 | Oracle | MySQL Connector/NET | RegistryKeyValue |
| package-nagstamon.ps1 | Henri Wahl | Nagstamon | RegistryKeyValue |
| package-naps2.ps1 | NAPS2 | NAPS2 | RegistryKeyValue |
| package-netbeans.ps1 | Apache Software Foundation | Apache NetBeans | RegistryKeyValue |
| package-netbird.ps1 | NetBird | NetBird | RegistryKeyValue |
| package-netlogo.ps1 | Northwestern University | NetLogo | RegistryKeyValue |
| package-networkmanager.ps1 | BornToBeRoot | NETworkManager | RegistryKeyValue |
| package-nextcloud.ps1 | Nextcloud GmbH | Nextcloud Desktop Client | RegistryKeyValue |
| package-nodejs.ps1 | OpenJS Foundation | Node.js LTS | RegistryKeyValue |
| package-nomachine.ps1 | NoMachine | NoMachine | Compound |
| package-notepadplusplus.ps1 | Notepad++ Team | Notepad++ (x64) | File version |
| package-nvda.ps1 | NV Access | NVDA | Compound |
| package-nvidia-geforce.ps1 | NVIDIA | NVIDIA Graphics Driver - GeForce Game Ready (x64) | RegistryKeyValue |
| package-nvidia-rtx-enterprise.ps1 | NVIDIA | NVIDIA Graphics Driver - RTX Enterprise (x64) | RegistryKeyValue |
| package-obsidian.ps1 | Obsidian | Obsidian | File version |
| package-ocenaudio.ps1 | Ocenaudio Team | ocenaudio | RegistryKeyValue |
| package-ohmyposh.ps1 | Jan De Dobbeleer | Oh My Posh | RegistryKey existence |
| package-omnissahorizonclient.ps1 | Omnissa | Omnissa Horizon Client | File version |
| package-openshot.ps1 | OpenShot Studios, LLC | OpenShot Video Editor | RegistryKeyValue |
| package-openvpn.ps1 | OpenVPN Inc. | OpenVPN | RegistryKeyValue |
| package-openwebstart.ps1 | Karakun AG | OpenWebStart | File version |
| package-opera.ps1 | Opera Software | Opera Browser | File version |
| package-orcaslicer.ps1 | SoftFever | OrcaSlicer | File version |
| package-ownclouddesktop.ps1 | ownCloud GmbH | ownCloud Desktop Client | RegistryKeyValue |
| package-paintdotnet.ps1 | dotPDN LLC | Paint.NET | RegistryKeyValue |
| package-pandoc.ps1 | John MacFarlane | Pandoc | RegistryKeyValue |
| package-parallelsclient.ps1 | Parallels | Parallels Client | RegistryKeyValue |
| package-pathcopycopy.ps1 | Charles Lechasseur | Path Copy Copy | RegistryKeyValue |
| package-pdf24creator.ps1 | geek software GmbH | PDF24 Creator | RegistryKeyValue |
| package-pdfcreator.ps1 | pdfforge GmbH | PDFCreator | File version |
| package-pdfgear.ps1 | PDFgear Software | PDFgear | RegistryKeyValue |
| package-pdfsam.ps1 | Sober Lemur S.r.l. | PDFsam Basic | RegistryKeyValue |
| package-pdfstudioviewer.ps1 | Qoppa Software | PDF Studio Viewer | File existence |
| package-peazip.ps1 | Giorgio Tani | PeaZip | RegistryKeyValue |
| package-pgadmin4.ps1 | pgAdmin Development Team | pgAdmin 4 | File existence |
| package-picpick.ps1 | NGWIN | PicPick | RegistryKeyValue |
| package-pidgin.ps1 | Pidgin | Pidgin | RegistryKeyValue |
| package-positron.ps1 | Posit Software, PBC | Positron | File existence |
| package-postgresql13.ps1 | PostgreSQL Global Development Group | PostgreSQL 13 (x64) | RegistryKeyValue |
| package-postgresql14.ps1 | PostgreSQL Global Development Group | PostgreSQL 14 (x64) | RegistryKeyValue |
| package-postgresql15.ps1 | PostgreSQL Global Development Group | PostgreSQL 15 (x64) | RegistryKeyValue |
| package-postgresql16.ps1 | PostgreSQL Global Development Group | PostgreSQL 16 (x64) | RegistryKeyValue |
| package-postgresql17.ps1 | PostgreSQL Global Development Group | PostgreSQL 17 (x64) | RegistryKeyValue |
| package-postman.ps1 | Postman | Postman (User) | RegistryKeyValue (user context) |
| package-powerbi-desktop-report-server.ps1 | Microsoft | Microsoft Power BI Desktop (optimized for Power BI Report Server) (x64) | RegistryKeyValue (bundle id key, DisplayVersion) |
| package-powerbi-desktop.ps1 | Microsoft | Power BI Desktop (x64) | File version |
| package-powershell7.ps1 | Microsoft | PowerShell 7 LTS (MSI) | RegistryKeyValue |
| package-powertoys.ps1 | Microsoft | PowerToys | File version |
| package-protonvpn.ps1 | Proton AG | Proton VPN | RegistryKeyValue |
| package-pspad.ps1 | Jan Fiala | PSPad | File existence |
| package-putty.ps1 | Simon Tatham | PuTTY | RegistryKeyValue |
| package-pwsafe.ps1 | Rony Shapiro | Password Safe | RegistryKeyValue |
| package-pycharm.ps1 | JetBrains | PyCharm | RegistryKey existence |
| package-python.ps1 | Python Software Foundation | Python | File version |
| package-qgis-ltr.ps1 | QGIS | QGIS LTR | RegistryKeyValue |
| package-qgis.ps1 | QGIS | QGIS | RegistryKeyValue |
| package-r.ps1 | The R Foundation | R for Windows | File version |
| package-rainmeter.ps1 | Rainmeter | Rainmeter | File existence |
| package-rancherdesktop.ps1 | SUSE | Rancher Desktop | RegistryKeyValue |
| package-redshiftodbc.ps1 | Amazon Web Services | Amazon Redshift ODBC Driver | RegistryKeyValue |
| package-remotedesktopmanager.ps1 | Devolutions | Remote Desktop Manager | RegistryKeyValue |
| package-renderdoc.ps1 | Baldur Karlsson | RenderDoc | RegistryKeyValue |
| package-rocketchat.ps1 | Rocket.Chat | Rocket.Chat Desktop | RegistryKeyValue |
| package-rpiimager.ps1 | Raspberry Pi Ltd | Raspberry Pi Imager | RegistryKeyValue |
| package-rstudio.ps1 | Posit Software, PBC | RStudio Desktop | RegistryKeyValue |
| package-rtools.ps1 | The R Foundation | Rtools | RegistryKeyValue |
| package-rustdesk.ps1 | Purslane Tech Pte. Ltd. | RustDesk | RegistryKeyValue |
| package-rvtools.ps1 | Dell | RVTools | RegistryKeyValue |
| package-salesforcecli.ps1 | Salesforce | Salesforce CLI | RegistryKeyValue |
| package-screentogif.ps1 | Nicke Manarin | ScreenToGif | RegistryKeyValue |
| package-semeru-jdk11.ps1 | IBM | IBM Semeru Runtime Open Edition JDK 11 (x64) | RegistryKeyValue |
| package-semeru-jdk17.ps1 | IBM | IBM Semeru Runtime Open Edition JDK 17 (x64) | RegistryKeyValue |
| package-semeru-jdk8.ps1 | IBM | IBM Semeru Runtime Open Edition JDK 8 (x64) | RegistryKeyValue |
| package-semeru-jre11.ps1 | IBM | IBM Semeru Runtime Open Edition JRE 11 (x64) | RegistryKeyValue |
| package-semeru-jre17.ps1 | IBM | IBM Semeru Runtime Open Edition JRE 17 (x64) | RegistryKeyValue |
| package-semeru-jre8.ps1 | IBM | IBM Semeru Runtime Open Edition JRE 8 (x64) | RegistryKeyValue |
| package-sharepointonlinemanagementshell.ps1 | Microsoft | SharePoint Online Management Shell | RegistryKeyValue |
| package-sharex.ps1 | ShareX Team | ShareX | File version |
| package-shotcut.ps1 | Meltytech | Shotcut | RegistryKeyValue |
| package-signingsuite.ps1 | Jason Ulbright | Signing Suite | RegistryKeyValue |
| package-simplenote.ps1 | Automattic | Simplenote | File version |
| package-slack.ps1 | Slack Technologies | Slack | File existence |
| package-slido.ps1 | Slido | Slido for Windows | File version |
| package-smartty.ps1 | Sysprogs | SmarTTY | RegistryKeyValue |
| package-smathstudio.ps1 | SMath | SMath Studio | RegistryKey existence |
| package-soapui.ps1 | SmartBear Software | SoapUI Open Source | RegistryKeyValue |
| package-softerraldapbrowser.ps1 | Softerra | Softerra LDAP Browser | RegistryKeyValue |
| package-spectrapdf.ps1 | Signal Ridge Labs | Spectra PDF | RegistryKeyValue |
| package-sqlserver2022express.ps1 | Microsoft | SQL Server 2022 Express (x64) | RegistryKeyValue |
| package-ssms.ps1 | Microsoft | SQL Server Management Studio 22 | File version |
| package-stellarium.ps1 | Stellarium | Stellarium | RegistryKeyValue |
| package-syncbackfree.ps1 | 2BrightSparks | SyncBackFree | File version |
| package-synologydriveclient.ps1 | Synology | Synology Drive Client | RegistryKeyValue |
| package-sysinternals.ps1 | Microsoft | Sysinternals Suite | File existence |
| package-tableaudesktop.ps1 | Salesforce (Tableau) | Tableau Desktop (x64) | Script |
| package-tableauprep.ps1 | Salesforce (Tableau) | Tableau Prep Builder (x64) | Script |
| package-tableaureader.ps1 | Salesforce (Tableau) | Tableau Reader (x64) | Script |
| package-tabulareditor2.ps1 | Tabular Editor ApS | Tabular Editor 2 | RegistryKeyValue |
| package-tailscale.ps1 | Tailscale | Tailscale | RegistryKeyValue |
| package-teams-new.ps1 | Microsoft | Microsoft Teams (new client) | File existence |
| package-teamspeak3client.ps1 | TeamSpeak Systems GmbH | TeamSpeak 3 Client | File version |
| package-teamviewer.ps1 | TeamViewer | TeamViewer (x64) | RegistryKeyValue |
| package-teamviewerhost.ps1 | TeamViewer | TeamViewer Host (x64) | Add/Remove Programs entry |
| package-temurin-jdk11-x64.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 11 (x64) | RegistryKeyValue |
| package-temurin-jdk11-x86.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 11 (x86) | RegistryKeyValue |
| package-temurin-jdk17.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 17 (x64) | RegistryKeyValue |
| package-temurin-jdk21.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 21 (x64) | RegistryKeyValue |
| package-temurin-jdk25.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 25 (x64) | RegistryKeyValue |
| package-temurin-jdk8-x64.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 8 (x64) | RegistryKeyValue |
| package-temurin-jdk8-x86.ps1 | Eclipse Adoptium | Eclipse Temurin JDK 8 (x86) | RegistryKeyValue |
| package-temurin-jre11-x64.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 11 (x64) | RegistryKeyValue |
| package-temurin-jre11-x86.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 11 (x86) | RegistryKeyValue |
| package-temurin-jre17.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 17 (x64) | RegistryKeyValue |
| package-temurin-jre21.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 21 (x64) | RegistryKeyValue |
| package-temurin-jre25.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 25 (x64) | RegistryKeyValue |
| package-temurin-jre8-x64.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 8 (x64) | RegistryKeyValue |
| package-temurin-jre8-x86.ps1 | Eclipse Adoptium | Eclipse Temurin JRE 8 (x86) | RegistryKeyValue |
| package-teracopy.ps1 | Code Sector | TeraCopy | RegistryKeyValue |
| package-thonny.ps1 | Aivar Annamaa | Thonny | RegistryKeyValue |
| package-thunderbird.ps1 | Mozilla | Thunderbird | File version |
| package-tightvnc.ps1 | GlavSoft | TightVNC | RegistryKeyValue |
| package-tortoisegit.ps1 | TortoiseGit | TortoiseGit | RegistryKeyValue |
| package-tortoisehg.ps1 | TortoiseHg | TortoiseHg | RegistryKeyValue |
| package-tortoisesvn.ps1 | TortoiseSVN | TortoiseSVN | RegistryKeyValue |
| package-treesizefree.ps1 | JAM Software | TreeSize Free | File version |
| package-turbovnc.ps1 | The VirtualGL Project | TurboVNC | RegistryKeyValue |
| package-typora.ps1 | Typora | Typora | File version |
| package-ultravnc.ps1 | uvnc bvba | UltraVNC | RegistryKeyValue |
| package-unityhub.ps1 | Unity Technologies | Unity Hub | Script |
| package-urbackupclient.ps1 | UrBackup | UrBackup Client | RegistryKeyValue |
| package-vagrant.ps1 | HashiCorp | Vagrant | RegistryKeyValue |
| package-veracrypt.ps1 | AM Crypto | VeraCrypt | RegistryKeyValue |
| package-vim.ps1 | The Vim Project | Vim | File existence |
| package-vlc.ps1 | VideoLAN | VLC Media Player | RegistryKeyValue |
| package-vscode-system.ps1 | Microsoft | Visual Studio Code (System) | File version |
| package-vscode-user.ps1 | Microsoft | Visual Studio Code (User) | RegistryKeyValue (user context) |
| package-vscodium.ps1 | VSCodium | VSCodium | RegistryKeyValue |
| package-webex.ps1 | Cisco | Cisco Webex (x64) | RegistryKeyValue |
| package-webstorm.ps1 | JetBrains | WebStorm | RegistryKey existence |
| package-webview2.ps1 | Microsoft | Microsoft Edge WebView2 Runtime (x64) | RegistryKeyValue |
| package-windirstat.ps1 | WinDirStat Team | WinDirStat | File version |
| package-windowsadk.ps1 | Microsoft | Windows ADK for Windows 11 | RegistryKeyValue |
| package-windowsadmincenter.ps1 | Microsoft | Windows Admin Center | RegistryKeyValue |
| package-windowspeaddon.ps1 | Microsoft | Windows PE add-on for the Windows ADK | RegistryKeyValue |
| package-winmerge.ps1 | WinMerge | WinMerge | File version |
| package-winrar.ps1 | win.rar GmbH | WinRAR | RegistryKeyValue |
| package-winscp.ps1 | Martin Prikryl | WinSCP (x64) | File version |
| package-wireguard.ps1 | WireGuard | WireGuard | RegistryKeyValue |
| package-wireshark.ps1 | Wireshark Foundation | Wireshark (x64) | File version |
| package-xencenter.ps1 | Cloud Software Group | XenCenter | RegistryKeyValue |
| package-xenserver-vmtools.ps1 | Cloud Software Group | XenServer VM Tools for Windows | RegistryKeyValue |
| package-xnviewmp.ps1 | XnSoft | XnView MP | RegistryKeyValue |
| package-yubicoauthenticator.ps1 | Yubico | Yubico Authenticator | RegistryKeyValue |
| package-yubicopivtool.ps1 | Yubico | Yubico PIV Tool | RegistryKeyValue |
| package-yubikeymanagercli.ps1 | Yubico | YubiKey Manager CLI | RegistryKeyValue |
| package-zeal.ps1 | Zeal | Zeal | RegistryKeyValue |
| package-zoom.ps1 | Zoom Video Communications | Zoom Workplace | RegistryKeyValue |
| package-zotero.ps1 | Corporation for Digital Scholarship | Zotero | File version |
| package-zulip.ps1 | Zulip | Zulip Desktop | RegistryKeyValue |
| package-zulu-jdk11.ps1 | Azul | Azul Zulu JDK 11 (x64) | RegistryKeyValue |
| package-zulu-jdk17.ps1 | Azul | Azul Zulu JDK 17 (x64) | RegistryKeyValue |
| package-zulu-jdk8.ps1 | Azul | Azul Zulu JDK 8 (x64) | RegistryKeyValue |
| package-zulu-jre11.ps1 | Azul | Azul Zulu JRE 11 (x64) | RegistryKeyValue |
| package-zulu-jre17.ps1 | Azul | Azul Zulu JRE 17 (x64) | RegistryKeyValue |
| package-zulu-jre8.ps1 | Azul | Azul Zulu JRE 8 (x64) | RegistryKeyValue |

## Discover Unmanaged Software

**Discover Unmanaged Software** finds applications that clients already run and that the site does not manage. It reads the selected source (the ConfigMgr site database or the administration service) and compares hardware inventory with the packagers that the Product Filter hides.

A hidden packager is a candidate when all of these are true:

- Hardware inventory shows the app installed on at least one client.
- The site has no ConfigMgr application for the packager's `CMName`. Discover uses the title rule of Check ConfigMgr: the title `M365 Apps for Enterprise - 16.0.19127.20264 (x64) (MEC)` counts for `M365 Apps for Enterprise`. A title with other words, such as `Git Extensions` for `Git`, does not count. A title with a different installer method or architecture, such as `(MSI)` for `(EXE)` or `(x86)` for `(x64)`, does not count.
- The packager is not on the list of apps not offered.
- The packager has an `ArpName` header that is not `none`.

**Discover All Supported Software** is the second button under it. It runs the same query on the same connection and changes only the filter: it lists every packager that matches hardware inventory, hidden or not, dismissed or not, with or without a ConfigMgr application. The window adds the columns **In Grid** and **In ConfigMgr** and has no **Don't ask again for selected** button.

When it finds candidates, a window shows "Discovered N apps. Enable console view?". The list shows the application, the vendor and the inventory name that matched. Select one of these buttons:

- **Enable Selected** enables the checked apps. An active grid search can hide their rows.
- **Enable All** enables every app in the list. An active grid search can hide their rows.
- **Not Now** closes the window. The next discovery offers the apps again.
- **Don't ask again for selected** keeps the checked apps hidden and leaves them out of later discoveries. The next discovery offers the apps that are not checked again. With no app checked, the button makes no change and the window tells you to check the apps.

Enabling an app has the same effect as checking it in the Product Filter. The app joins the grid for Check, Stage and Package, and its row is checked when the grid shows it. With no candidates, no window opens and the status line shows the inventory result. A failed query shows a plain message in the log and on the status line. The rest of AppPackager keeps working. Use **Cancel** to stop an active discovery query. Cancellation stops the query and restores the action buttons without opening the results window.

### Matching

Each packager carries an `ArpName` header tag. It holds one or more wildcard patterns, separated by ` | `, for the Add/Remove Programs display name. Discovery compares each pattern with PowerShell `-like` against the inventory display names. The comparison ignores case and uses invariant culture rules. `none` marks an app with no machine-wide Add/Remove Programs entry: a portable app, a store app, or a per-user install. 290 packagers carry patterns and 27 carry `none`.

Two optional tags make a match narrower:

- `ArpVersion` holds one wildcard pattern for the display version, for example `17.*`.
- `ArpArch` holds `x64` or `x86`. `x86` is the 32-bit registry view (`v_GS_ADD_REMOVE_PROGRAMS`). `x64` is the 64-bit registry view (`v_GS_ADD_REMOVE_PROGRAMS_64`). Hardware inventory has no arm64 view, so an arm64 packager has no `ArpArch`.

When Add/Remove Programs cannot tell two packagers apart, one packager owns the pattern and the other carries `none`. The owners are Citrix Workspace (Current Release) over the LTSR packagers, QGIS over QGIS LTR, NVIDIA GeForce over NVIDIA RTX Enterprise, and the x64 packagers of Microsoft 365 Apps, Project and Visio over the x86 packagers. The x64 and x86 Visual C++ runtime packagers own their entries, and the packager for both architectures carries `none`. The two Power BI Desktop packagers are told apart by the display name: Power BI Desktop owns `Microsoft PowerBI Desktop (x64)`, and Power BI Desktop (optimized for Power BI Report Server) owns the names with a month and a year in parentheses, for example `Microsoft Power BI Desktop (September 2026) (x64)`.

Limitation: some packagers share one Add/Remove Programs name with a sibling. These are Citrix Workspace Current Release and LTSR, QGIS and QGIS LTR, NVIDIA GeForce and NVIDIA RTX Enterprise, and Microsoft 365 Apps, Project and Visio in x64 and x86. Discover cannot tell which variant a client has installed, so it offers the owner of each group and never offers the siblings. Enabling a packager only makes its row visible, and Check ConfigMgr then shows its real state.

Discovery retrieves distinct software titles and ConfigMgr application names in one SQL round trip, then matches the titles locally. It does not retrieve per-client rows or calculate client counts. Version and architecture metadata keep the `ArpVersion` and `ArpArch` rules working. A pattern that is not a valid wildcard stops discovery with a message that names the packager.

### Requirements

- The site database account needs `db_datareader` on the site database `CM_<site code>`.
- **Site Database Account** in Options, Connections, ConfigMgr selects the signed-in Windows account (default), another Windows account or a SQL Server login. A stored password is encrypted with DPAPI for the current Windows user. See [Site Database Account](docs/core/discover.md#site-database-account).
- With the signed-in account, run AppPackager as a domain account on a domain-joined computer. On a computer that is not in the domain, the query fails with this message: "Windows authentication to SQL Server `<server>` failed. Run the app as a domain account on a domain-joined computer, and check the SQL Server service principal name."
- Windows credentials do not pass through a second remoting hop without Kerberos delegation. Run AppPackager in a session that holds your own logon.
- Discovery needs the site code, or both the **SQL Server** and the **Database Name** in Options, Connections, ConfigMgr. Without them the action is not available.
- The client settings must collect the hardware inventory classes Add/Remove Programs (`SMS_G_System_ADD_REMOVE_PROGRAMS`) and Add/Remove Programs (64) (`SMS_G_System_ADD_REMOVE_PROGRAMS_64`). Without them the result is "no inventory data", not "nothing found".
- Hardware inventory reads the machine-wide uninstall keys. A per-user install is not in these views.

Discovery reads the SQL server and the database name from the site. The lookup connects to the SMS Provider over DCOM first, then over WinRM. To use a different server or database, set the **SQL Server**, **SQL Instance**, **SQL Port** and **Database Name** in Options, Connections, ConfigMgr. Leave both empty to use the site values. The database name defaults to `CM_` and the site code.

### Security notes

- **The SQL views bypass ConfigMgr role-based administration.** A user with `db_datareader` on the site database reads inventory for every device in the hierarchy. Security roles and security scopes in the console do not limit this. Grant `db_datareader` only to accounts that may see the inventory of all devices.
- Discovery reads distinct software titles only. It reads no client key, no device count and no computer name.
- Every statement is a parameterized `SELECT` on a `v_` view, with a command timeout and read-only intent. Discovery writes nothing to the database. The views are `v_GS_ADD_REMOVE_PROGRAMS`, `v_GS_ADD_REMOVE_PROGRAMS_64`, `v_Applications` and `v_ConfigurationItems`.
- A discovery run stops after 600 seconds. The buttons become available again.

### The list of apps not offered

**Don't ask again for selected** adds the checked apps to the preference `DiscoveryDismissed` in `AppPackager.preferences.json`. Options, Updates and CVEs, Product Filter shows the count in **Not Offered by Discover**. **Clear List** empties the list when you select OK. An app that you show in the grid is never a candidate, whether or not it is on the list.

**Enable Selected** and **Enable All** add the apps to the preference `DiscoveryEnabled`. An app is never on both lists. The first Check ConfigMgr does not offer to hide the apps on this list. It offers to hide the other apps that ConfigMgr does not have.

## CVE lookup

**Check CVEs** lists, for every checked application, the CVEs that affect the version ConfigMgr holds, and says which of them the latest version fixes. It needs two things per row: a `CPE` header in the packager and one version. With a ConfigMgr version (Check ConfigMgr) that version is examined; without one the latest version (Check Latest) is examined. A row that lacks an input shows the reason in the CVEs column (`CPE missing`, `No version`). A row whose product NVD has no record of shows `Not in NVD` and no count: the product has no known CVE, or NVD files it under another vendor or product name, and NVD does not tell the two apart.

How a lookup works:

1. NVD is asked for every record of the product: the vendor and the product of the CPE, with no version filter. The NVD version filter is not used because it leaves out each record whose match criteria name all versions or no version. The records of a product are kept under `%LOCALAPPDATA%\AppPackager\vuln-products` for six hours, so a second lookup of the product makes no NVD request.
2. The match criteria of each record decide whether it affects a version: an exact version, or a version range that holds the version. Only criteria for Windows or for no named platform count. The edition, software edition and target hardware fields of the header limit the criteria when the header states them (`cpe:2.3:a:mozilla:firefox:*:*:*:*:esr:*:*:*` reads the ESR ranges). Versions compare in any vendor form: `1.0` equals `1.0.0.0`, `1.1.1w` is after `1.1.1k`, `2.0.0-rc1` is before `2.0.0`, and an MSI version with an added build part (`26.2.2.2`) is examined without that build part (`26.2.2`). A patch of the vendor line stays: `131.0.3` against latest `132.0` is examined as `131.0.3`.
3. A CVE that affects the examined version is **Fixed** when the latest version is newer and is not affected, and **Open** when no known update removes it: the latest version has it too, the site already holds the latest version, or the record names the latest version with no version data. A record that names the product with no version and no range is listed apart as **No version** and is not counted: NVD does not say which versions it affects.
4. When NVD fails, the records saved earlier are used and the result says so. Without saved records, Shodan CVEDB is asked for each version and its two answers are compared. A failed lookup is shown as `Error` and is not saved. When NVD does not answer (a limit answer or a timeout, after two more tries), the row says `NVD did not answer (timeout); not checked` and is never shown as clean.
5. Each CVE gets its EPSS score from FIRST and its Known Exploited Vulnerabilities (KEV) flag from the CISA catalog, which is downloaded once per day.
6. The result is saved per CPE header and version pair under `%LOCALAPPDATA%\AppPackager\vuln-results` for six hours (Preferences, `Vulnerability.CacheTtlMinutes`), and a summary is written to `app-history.json` so the grid shows the counts on the next launch.

The grid shows **CVEs** (the CVEs that affect the examined version), **Max CVSS** (`7.5 HIGH`), **KEV** (`Yes` when one of them is in the catalog), **Fixed by Update** (`5 of 15`: the update removes 5 of the 15; empty for a row with no update) and **Newest CVE** (the most recent publication date among them); **Max EPSS** and **NVD updated** (the most recent NVD modification date) sit with the debug columns. The Status cell reads `Update available (fixes 5 of 15 CVEs, 1 in KEV)`. Selecting the count opens the CVE window: one line with the result, the product links (NVD search, CVE.org, EUVD, OpenCVE, cvedetails, OSV, and the vendor advisory page when the packager names one), one row per CVE with status, CVSS, EPSS, KEV, fixed-in version, published and modified dates and summary, and per CVE the links to NVD, CVE.org, EUVD, OpenCVE, Shodan CVEDB, cvedetails, the KEV catalog entry and the first vendor reference. The fixed-in version is the end of the affected range NVD records for the product (`0.81`, or `after 0.80` when NVD gives only an inclusive end); it is usually the vendor's fix version but is not vendor-confirmed. For an Open CVE it is the fix the latest version lacks. Only `https` links open. **Refresh** ignores the saved result and reads NVD again when the saved records are older than five minutes; **Copy CVE IDs** fills the clipboard; **Export report** writes the files for that one app. The row's context menu has the same product links under **Open CVE Sources** and a **Copy CVE IDs** entry.

**CVE Report** writes the report for the checked rows (all rows when none is checked) under `Logs\Reports\cve-report-<timestamp>`: a self-contained HTML page with every link, two CSV files (one row per application, one row per application and CVE with the link columns), a workbook with the same two tables as sheets with hyperlink cells, a Markdown file, and a JSON file with the full data. The HTML opens when the files are written. The application table carries the examined version, the `CVEs`, `FixedByUpdate`, `Open` and `Unversioned` counts, the `FixedInLatest`, `FixedEarlier` and `NoFixVersion` split of the fixed CVEs, and the `NewestCVE` and `NVDUpdated` dates. The CVE table carries `Status`, `FixedIn`, `FixedInLatest`, `Published` and `LastModified` per CVE.

Check ConfigMgr also records the ConfigMgr version in the folder of the active site (`%LOCALAPPDATA%\AppPackagerData\sites\<site code>\state\app-state.json`), and the grid shows it on the next launch for that site. With **Look Up CVEs After Check ConfigMgr** on (Options, Updates and CVEs, CVE Lookup), Check ConfigMgr chains into Check CVEs for the same rows.

NVD allows 5 requests per 30 seconds without a key and 50 with one. The tool spaces the requests evenly, 6 seconds apart without a key and 0.6 seconds with one, and every App Packager process of the user shares one limit through `%LOCALAPPDATA%\AppPackager\nvd-limit.json`. Set the key in Options, Updates and CVEs, CVE Lookup, **NVD API Key**, or in the `NVD_API_KEY` environment variable. A request for a key is at https://nvd.nist.gov/developers/request-an-api-key.

For a scheduled run without the window see [Vendor Version Monitor](#vendor-version-monitor).

## Vendor Version Monitor

The Version Monitor is the scheduled form of Check Latest, Check ConfigMgr, Check CVEs and CVE Report. It runs the application in batch mode without the window, shares `app-history.json` and the saved CVE results with the GUI, and so fills the grid for the next interactive session. The monitor looks up the CVEs of every application that ConfigMgr holds, with or without an update.

```powershell
# Full run: vendor versions, ConfigMgr versions, CVE lookups, every report format
.\VersionMonitor\Start-VersionMonitor.ps1

# Vendor versions only (no ConfigMgr or NVD dependency)
.\VersionMonitor\Start-VersionMonitor.ps1 -SkipMECM -SkipNVD

# CVE lookups from the versions already in app-history.json, two packagers only
.\VersionMonitor\Start-VersionMonitor.ps1 -SkipLatest -SkipMECM -Apps package-chrome, package-7zip
```

The wrapper reads `VersionMonitor\monitor-config.json` (created with defaults on the first run) and starts `start-apppackager.ps1 -BatchMode -CveReport`. Parameters on the wrapper override the file.

| Config key | Meaning |
|---|---|
| `MECM.SiteCode`, `MECM.ServerFQDN` | Site code and SMS Provider; empty values fall back to the GUI preferences |
| `NVD.ApiKey` | NVD API key for the run; the GUI preference and `NVD_API_KEY` are used when empty. The next run moves a key that you type here to `NVD.ApiKeyProtected` |
| `NVD.ApiKeyProtected` | The key, protected with DPAPI for the computer (local machine scope). Each Windows account on the computer can read it, so a scheduled task can use another account. Another computer cannot read it |
| `Report.OutputFolder`, `Report.Formats`, `Report.KeepReportDays` | Report folder (default `Logs\Reports`), the formats to write (`Html`, `Csv`, `Json`, `Xlsx`, `Markdown`), and the retention in days |
| `Logging.LogFolder`, `Logging.KeepLogDays` | Log folder (default `VersionMonitor\Logs`) and retention |
| `Notifications.Enabled`, `DropFolder`, `WebhookUrl`, `OnlyOnStale` | Copy the report files to a folder and POST the run summary as JSON to an https webhook; by default only when at least one application has an update |

The run writes one log line per application and per network request. The exit code is 1 when any vendor query, ConfigMgr query or CVE lookup failed, 0 otherwise.

The direct form, without the wrapper and the config file:

```powershell
.\start-apppackager.ps1 -BatchMode -CveReport -SiteCode MCM -ProviderMachineName cm01.contoso.com -ReportFolder C:\Reports -WebhookUrl https://hooks.example.com/x
```

96 packagers read their latest version from the GitHub REST API. Without a token GitHub allows 60 requests per hour per source address, so a monitor run or a catalog-wide version check fails partway through with `403 rate limit exceeded`. The packagers look for a token in this order: the `GITHUB_TOKEN` environment variable, then `GH_TOKEN`, then the GitHub CLI sign-in (`gh auth login`) when `gh.exe` is installed. Any of those raises the limit to 5000 requests per hour; a personal access token with no scopes is enough. With none of them the calls stay anonymous. The Options window shows which source is in effect and the remaining quota next to the other detected tools.

### Packager header tags for Version Monitor

Each packager script can include optional metadata tags parsed by the monitor:

```powershell
<#
Vendor: Igor Pavlov
App: 7-Zip (x64)
CMName: 7-Zip
VendorUrl: https://www.7-zip.org/
CPE: cpe:2.3:a:7-zip:7-zip:*:*:*:*:*:*:*:*
ReleaseNotesUrl: https://www.7-zip.org/history.txt
DownloadPageUrl: https://www.7-zip.org/download.html
IconSource: Installer
UpdateCadenceDays: 90
WsusSupport: Yes
ArpName: 7-Zip [0-9]*
#>
```

| Tag | Purpose |
|---|---|
| `CPE` | NVD Common Platform Enumeration string. Check CVEs and the monitor read the NVD records of its vendor and product; a packager without one shows `CPE missing` in the CVEs column. One header can name several CPEs, separated by a comma, a semicolon or a space, when NVD files the product under more than one name. The vendor and the product must be the names NVD uses (for example `idrix:veracrypt`, `diagrams:drawio`); a name NVD does not know shows `Not in NVD`. |
| `ReleaseNotesUrl` | Link shown in the HTML report's Links column |
| `DownloadPageUrl` | Link shown in the HTML report's Links column |
| `SecurityAdvisoryUrl` | The vendor's security advisory page (https). Shown as `Vendor advisory` in the CVE window, the Open CVE Sources menu and every report. 94 packagers carry one; only pages that answered HTTP 200 were added. |
| `UpdateCadenceDays` | Default cadence for Full Run's Report action. Integer days between vendor re-queries. Falls back to 7 when absent. Override per-app in App Flow. |
| `VersionQueryTimeoutSeconds` | Seconds, 30 to 900, that the latest version query of the packager may run before the app stops it. Default 30. Every packager whose query downloads a file declares it. The value follows the size in MiB of the bytes that the query downloads (from a HEAD request, a range request or a test run): up to 50 MiB, 120; up to 150 MiB, 300; up to 300 MiB, 600; above 300 MiB, 900. At the top of each band the value allows a download rate of 3.5, 4.2 and 4.2 Mbit/s, and the last band allows 5 Mbit/s up to 536 MiB. A slower link ends the query at the value, and a larger file needs a faster link. A value outside 30 to 900 is written to the log and 30 is used. |
| `IconSource` | Where the application icon comes from: `Installer`, `External`, or `None`. See [Application Icons](#application-icons). |
| `SupportsVariants` | Comma-separated variant splits the packager can stage (`Architecture`, `Language`, `Network`). Enables the Architecture choice in Options, Applications, All Applications (the `Architecture` split). |
| `SupportsInstallModes` | `CurrentUser, AllUsers` when the installer takes a mode switch and the packager uses the standard wrappers. Enables the Install Scope choice in Options, Applications, All Applications. |
| `SupportsInstallerTypes` | `EXE, MSI` when the packager can stage both installer types. Enables the Installer Type choice in Options, Applications, All Applications. The packager reads the choice with `Get-RequestedInstallerType`. |
| `RequiresTools` | Comma-separated list of detected tools the packager depends on. Read-only metadata; surfaced through `Get-PackagerMetadata` and reserved for future preflight warnings. Adobe Reader declares `7-Zip`. |
| `WsusSupport` | `Yes`, or `No (<code>)` with the WSUS compatibility codes the publish would report: `DetectionNotMappable`, `PerUserInstall`, `InstallerTypeUnsupported`, `CustomInstall`, `InstallerMissing`, `PayloadInSubfolder`, several joined with `\|`. Every packager carries it; the One Click plan shows **WSUS: not supported** from it before a run. |
| `ArpName` | Wildcard patterns for the Add/Remove Programs display name, separated by ` \| `. [Discover Unmanaged Software](#discover-unmanaged-software) matches them with `-like` against hardware inventory. `none` marks an app with no machine-wide Add/Remove Programs entry: a portable app, a store app, or a per-user install. Every packager carries it. |
| `ArpVersion` | Optional wildcard pattern for the Add/Remove Programs display version, for example `17.*`. Discovery matches only inventory rows with this version. |
| `ArpArch` | Optional `x64` or `x86`: the registry view of the Add/Remove Programs entry. Discovery matches only inventory rows from this view. |
| `LocalSource` | `Optional` or `Required`: the packager can, or must, stage an installer from a folder set under Local Installer Sources in the [Options window](#options-window). |
| `ReviewBeforeStage` | `Yes` shows the Configure dialog before Stage even when Options skips the review. It matters for a packager that has install options in the Options window. |

### Installer source folders

The TeamViewer Host and TortoiseSVN packagers have no download. TeamViewer gives the Host MSI only to signed-in Management Console users. The TortoiseSVN site protects its download page against scripts, and the packager does not try to get around that protection. For both, you fill a folder and the packager stages from it.

| Packager | Put in the folder | File name rule |
|---|---|---|
| `package-teamviewerhost.ps1` | The MSI from the Management Console, under Design and Deploy. Unzip the download first when it is a .zip; a .zip is not read. | `TeamViewer_Host*.msi` |
| `package-tortoisesvn.ps1` | The x64 MSI from tortoisesvn.net, downloaded by hand. | `TortoiseSVN-*-x64-*.msi` |

- **Where the folder is set.** Options, Applications, Local Installer Sources: one folder for each packager (the same folder is allowed). Stage asks for it when it is empty. This is the same setting that the Citrix Workspace packagers use.
- **Which file.** When the folder holds more than one match, signed files come first. Then the highest ProductVersion, then the newest write time.
- **Which version.** The ProductVersion of the MSI file. It names the staged folder, the ConfigMgr application and the detection. The TortoiseSVN MSI has three parts (for example `1.14.29743`); its file name has four.
- **No matching file.** The run stops with a message that names the folder and the file to put there.
- **Check Latest.** There is no web source. The packager reports the version of the newest matching MSI in the folder. With no folder or no matching file, the check fails and the message says where the version comes from and what to put in the folder. Check ConfigMgr does not depend on it.
- **Signature.** A file that was changed after signing, or has a revoked or distrusted certificate, is not used and stays in the folder. A file with a valid signature ranks before an unsigned file, whatever the version. The TeamViewer Host packager stages only an MSI with a valid signature. The TortoiseSVN packager also stages an unsigned file.

## Download and Stage Protection

- **Signatures.** AppPackager refuses a downloaded installer that was changed after signing, or whose certificate is revoked or distrusted. It removes the file and stages nothing. These results give only a warning: no signature, an expired certificate, an untrusted root, a signature that cannot be read, and a revoked certificate on a timestamped signature that Windows reports as valid. A packager that names a signer also refuses another signer. The Microsoft 365 packagers require Microsoft as the signer of the Office Deployment Tool.
- **Stage folders.** A local folder that Stage creates is writable only for SYSTEM, Administrators and the current user. If `icacls` cannot set this, the folder keeps the inherited rights and the log has a warning. A folder on a share keeps its own rights. Publish refuses a `stage-manifest.json` in a folder that others can write, unless the same user staged that manifest. Run Stage again, or correct the folder rights.
- **ZIP files.** Extraction stops when an archive has too many entries, expands to too much data, or holds a path outside the target folder.
- **Downloads.** The download and vendor page functions of AppPackager pass only `https` addresses to `curl.exe`. A TLS or certificate error of `curl.exe` does not fall back to another download method.
- **Time limits.** 7-Zip, `expand.exe`, signing and child PowerShell runs stop when they wait for input or do not end. A search pattern that reads vendor text also has a time limit.
- **Shared folders.** A second run that writes the same folder waits, for at most 10 minutes, and then fails. When the lock belongs to another account, the run logs a warning and continues without the lock.

## Application Icons

An application icon makes a packaged app recognizable in Software Center and the Company Portal. Stage uses the icon pack entry first, for every packager. Pack icons are at least 256x256; icons extracted from installers are often 64x64 or 128x128. When the pack has no entry for the packager, the `IconSource` header tag decides.

### Icon order

1. `Packagers\Icons\<packagername>.ico` or `.png`, copied into the version folder as `app-icon.ico` / `app-icon.png`. `<packagername>` is the packager script's file name without the `package-` prefix and the `.ps1` extension, so `package-7zip.ps1` reads `Packagers\Icons\7zip.png`. When both extensions exist, `.ico` wins.
2. The `IconSource` tag, when the pack has no entry:

| Value | Behavior |
|---|---|
| `Installer` | `Add-StageIcon` extracts the largest icon resource from the staged installer - the PE resource directory for an `.exe`, or the MSI `Icon` table preferring `ARPPRODUCTICON` - and writes it into the version folder as `app-icon.ico`. Icons whose largest image is under 32px are rejected: generic installer stubs ship 16/32px only, and a 32px icon looks wrong at Software Center's display size. |
| `External` | Logs a warning; the stage continues without an icon. |
| `None` or absent | No icon is staged. |

Whichever path produced it, the icon is recorded as `Icon` in `stage-manifest.json`, covered by the manifest file hashes, applied to the ConfigMgr application through `Set-CMApplication -IconLocationFile`, and sent as the Intune `win32LobApp` `largeIcon`. An icon is decoration: a failed extraction or a missing external file never fails a stage.

### The external icon pack

Stage reads the pack from `Packagers\Icons\`, which ships empty. The icons themselves live in a separate repository, [jasonulbright/app-packager-icons](https://github.com/jasonulbright/app-packager-icons), published as an `icon-pack.zip` release asset alongside a `checksums.txt`. Application icons are the property of their respective vendors; the pack is operator-contributed and this project commits no vendor artwork itself.

The pack carries a `manifest.json`:

| Field | Meaning |
|---|---|
| `PackVersion` | Version of the pack. Shown in the Options status line. |
| `MinAppVersion` | Oldest AppPackager version the pack targets. |
| `Icons` | One `{ "File", "Packager" }` entry per icon. |

### Downloading the pack

Options, Tools carries an **Icon Pack** row beside the other detected-tool rows: a status line reading the installed `Packagers\Icons\manifest.json` for the pack version and icon count, a **Download packager icon pack** button, and an **Install from File...** button for hosts whose proxy or SSL inspection blocks the release download - browse to a local or UNC `icon-pack.zip`; a `checksums.txt` beside it is verified when present, and without one the install proceeds with an unverified note in the status line.

The button resolves the icons repository's latest release through the GitHub API, downloads `icon-pack.zip` and `checksums.txt` to a scratch folder, verifies the zip's SHA-256 against the checksum file, and extracts it into `Packagers\Icons\`. Nothing is extracted when the hash does not match. The download and extract go through `Invoke-WebRequest` and `Expand-Archive` into a scratch folder, so no extracted file carries the Mark-of-the-Web; hosts whose proxy blocks that download use the **Install from File...** button.

Failures are reported on the status line and logged, never thrown:

- No release published, or a release with no pack assets - a plain message, nothing extracted.
- GitHub rate limit reached - logged with a try-again-later message.
- `MinAppVersion` newer than the running application - a warning; the pack installs anyway.

## Content Staging Layout

### Local staging (Stage phase)

```
C:\temp\ap\
  <App>\
    staged-version.txt              # Version marker for Package phase
    <Version>\
      installer.msi (or .exe)
      install.bat
      install.ps1
      uninstall.bat
      uninstall.ps1
      stage-manifest.json           # Metadata for Package phase
```

### Network share (Package phase)

```
\\fileserver\sccm$\
  Applications\
    <Vendor>\
      <Application>\
        <Version>\
          installer.msi (or .exe)
          install.bat
          install.ps1
          uninstall.bat
          uninstall.ps1
```

A named workbench profile gets its own version folder, `<Version>-<ProfileName>`, so two profiles of one release never share content; the packager default keeps `<Version>`.

Every content folder contains **four wrapper files** alongside the installer. The `.bat` files are thin wrappers that call the corresponding `.ps1`:

```batch
@echo off
PowerShell.exe -NonInteractive -ExecutionPolicy Bypass -File "%~dp0install.ps1"
exit /b %ERRORLEVEL%
```

With **Sign install/uninstall PowerShell scripts** enabled the launcher drops the execution-policy argument (`PowerShell.exe -NoProfile -NonInteractive -File "%~dp0install.ps1"`) and the `.ps1` files carry an Authenticode signature, so the client's effective execution policy governs.

The `.ps1` files contain the actual install/uninstall logic using `Start-Process -Wait -PassThru -NoNewWindow` and `exit $proc.ExitCode` to propagate native installer return codes (0, 1603, 3010 and others) through to ConfigMgr.

**Why `.bat` wrappers?** One consistent launch path for every installer type: `@echo off` keeps the console quiet, the wrapper hands off to the `.ps1` that holds the real logic, and `exit /b %ERRORLEVEL%` propagates the native return code (0, 1603, 3010) unchanged to ConfigMgr.

### Stage manifest (`stage-manifest.json`)

Written by the Stage phase, read by the Package phase. Contains all metadata needed to create the ConfigMgr application without re-downloading or re-parsing the installer:

```json
{
  "SchemaVersion": 4,
  "StagedAt": "2026-03-28T10:00:00Z",
  "AppName": "7-Zip - 26.00 (x64)",
  "Publisher": "Igor Pavlov",
  "SoftwareVersion": "26.00",
  "InstallerFile": "7z2600-x64.msi",
  "InstallerType": "MSI",
  "InstallArgs": "/qn /norestart",
  "UninstallArgs": "/qn /norestart",
  "ProductCode": "{23170F69-40C1-2702-2600-000001000000}",
  "RunningProcess": ["7zFM", "7zG"],
  "Detection": {
    "Type": "RegistryKeyValue",
    "RegistryKeyRelative": "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\{23170F69-...}",
    "ValueName": "DisplayVersion",
    "ExpectedValue": "26.00.00.0",
    "Operator": "IsEquals",
    "Is64Bit": true
  }
}
```

Five detection types are supported: `RegistryKeyValue`, `RegistryKey`, `File`, `Script`, and `Compound` (multiple clauses with AND/OR connectors).

Optional fields for deployment tool integration (PSADT, Intune, custom wrappers): `InstallerType`, `InstallArgs`, `UninstallArgs`, `UninstallCommand`, `ProductCode`, `RunningProcess`.

Manifests are written at schema 4. The Package phase reads schema 3 and 4 and refuses anything newer, so an older build never gets read by guesswork. Schema 4 adds:

| Field | Meaning |
|---|---|
| `BuildId` | Identity of this build (`yyyyMMdd-HHmmss-<hex>`); Package resolves content by it rather than by folder date |
| `ApplicationId` / `ProfileId` / `ProfileRevision` | Which application and profile produced the content, and at which revision |
| `Timing` | Estimated and maximum runtime carried into the deployment type; the manifest wins over the command-line defaults |
| `Execution` | Install context, logon requirement, user interaction, script host bitness |
| `DetectionSource` | `Default` for the packager's rule, `Custom` for a profile rule |
| `InstallCommandLine` / `UninstallCommandLine` | The deployment type's command lines (default: the generated `install.bat` / `uninstall.bat`) - this is how PSADT-wrapped apps point ConfigMgr at the toolkit entry instead of the wrappers |
| `SetupFile` | Setup entry inside the content, used when publishing to Intune |
| `ScriptSigning` | Per-category signing outcome: status, thumbprint, hash, timestamp, and the files covered |
| `PlanDigest` | Hash of everything in the manifest except the file hashes and the timestamp, so two builds of the same plan are comparable |

### PSADT-wrapped applications

`Packagers/Templates/package-psadt.ps1.template` is a functional packager for the "wrap-a-wrap" case: an app whose PSADT folder (v3 or v4) already exists. Copy it, fill the identity markers (vendor/app/publisher, toolkit source path, version) and the detection block, and it stages the full toolkit tree as versioned content with SHA256 hashes over every file (subfolders included), then creates the ConfigMgr Application with the deployment type invoking the toolkit directly - `Invoke-AppDeployToolkit.exe -DeploymentType Install` (v4) or `Deploy-Application.exe -DeploymentType "Install"` (v3), detected by the module's `Test-PsadtLayout`. `DeployMode` is left to the toolkit by default so the interactive close-app/defer UX engages when a user is logged on; pass `-DeployMode Silent` to suppress all UI. Pin the toolkit version per app inside its source folder - refreshing the toolkit is a deliberate re-stage, and package integrity verification covers the toolkit files the same as any installer.

## Project Structure

```
app-packager/
  start-apppackager.ps1           # MahApps WPF GUI
  MainWindow.xaml                    # WPF window layout
  WorkbenchWindow.xaml               # Application Workbench window layout
  Invoke-AppPackagerBuild.ps1        # Command-line build entry point (one app, one profile)
  Convert-CMApplicationToIntune.ps1  # Converts an existing ConfigMgr application to Intune Win32 apps
  install.ps1                        # Installer and in-place updater (see Install)
  AppPackager.preferences.json       # Persisted GUI preferences (auto-created)
  AppPackager.windowstate.json       # Persisted window state, theme, debug cols (auto-created)
  AppPackager.workbench.windowstate.json # Persisted Workbench window state (auto-created)
  CATALOG-PARITY.csv                 # Coverage decision for each reviewed catalog entry
  RELEASING.md                       # Release procedure
  Lib/
    MahApps.Metro.dll                # MahApps.Metro 2.4.10 (net47)
    ControlzEx.dll                   # ControlzEx 4.4.0 (net45)
    Microsoft.Xaml.Behaviors.dll     # XAML Behaviors 1.1.135 (net462)
    SuiteCommon/                     # Vendored suite module (runspace repair, shared helpers)
    InstallerAnalysisCommon/         # Vendored installer analysis (MSI, NSIS, Inno Setup decoders)
  Packagers/
    AppPackagerCommon.psm1           # Shared module (logging, wrappers, ConfigMgr helpers)
    AppPackagerCommon.psd1           # Module manifest
    AppPackagerOneClick.psm1         # One Click plan, destinations, run report
    AppPackagerOneClick.psd1         # Module manifest
    AppPackagerWorkbench.psm1        # Applications, profiles, run snapshots, build records
    AppPackagerWorkbench.psd1        # Module manifest
    AppPackagerSigning.psm1          # Authenticode signing of staged scripts and launchers
    AppPackagerSigning.psd1          # Module manifest
    AppPackagerWsus.psm1             # WSUS local publishing, WSUS Updates list, catalog import
    AppPackagerWsus.psd1             # Module manifest
    AppPackagerVulnerability.psm1    # CVE lookup (NVD, Shodan CVEDB, EPSS, KEV), links, cache, reports
    AppPackagerVulnerability.psd1    # Module manifest
    AppPackagerDiscovery.psm1        # Discover unmanaged software: site database query and matching
    AppPackagerDiscovery.psd1        # Module manifest
    AppPackagerCmImport.psm1         # ConfigMgr application to Intune Win32 apps: reader, rule translation, variants
    AppPackagerCmImport.psd1         # Module manifest
    package-7zip.ps1                 # One script per application (317 total)
    package-chrome.ps1
    ...
    retired-packagers.txt            # Packagers removed from the catalog; the updater does not carry them forward
    Templates/                       # Skeleton packagers for non-standard installer formats
      package-msix.ps1.template      # MSIX / APPX / MSIXBUNDLE
      package-intunewin.ps1.template # Intunewin (Win32)
      package-squirrel.ps1.template  # Squirrel self-update installers
      package-psadt.ps1.template     # PSADT v3 + v4 toolkits
      package-chocolatey.ps1.template # Chocolatey / NuGet .nupkg
      README.md                      # Template authoring notes
  VersionMonitor/
    Start-VersionMonitor.ps1         # Scheduled entry point: start-apppackager.ps1 -BatchMode -CveReport
    monitor-config.json              # Monitor configuration (ConfigMgr, NVD, report, notification settings)
    Logs/                            # Auto-created log files
  Samples/                           # Authoring walkthroughs and packager skeletons
  Tests/                             # Pester tests and smoke scripts (source only, not in the release zip)
  CHANGELOG.md
  README.md
```

## Adding a New Packager

1. Create a new file in `Packagers/` named `package-<appname>.ps1`

2. Add metadata tags in the script header (parsed by the GUI):
   ```powershell
   <#
   Vendor: Acme Corp
   App: Acme Widget (x64)
   CMName: Acme Widget
   VendorUrl: https://acme.example.com/widget
   CPE: cpe:2.3:a:acme:widget:*:*:*:*:*:*:*:*
   ReleaseNotesUrl: https://acme.example.com/releases
   DownloadPageUrl: https://acme.example.com/download
   IconSource: Installer
   WsusSupport: Yes
   ArpName: Acme Widget*
   #>
   ```

3. Implement the standard parameter block:
   ```powershell
   param(
       [string]$SiteCode = "MCM",
       [string]$Comment = "",
       [string]$FileServerPath = "\\fileserver\sccm$",
       [string]$DownloadRoot = "C:\temp\ap",
       [int]$EstimatedRuntimeMins = 15,
       [int]$MaximumRuntimeMins = 30,
       [string]$LogPath,
       [switch]$GetLatestVersionOnly,
       [switch]$StageOnly,
       [switch]$PackageOnly
   )
   ```

4. Import the shared module:
   ```powershell
   Import-Module "$PSScriptRoot\AppPackagerCommon.psd1" -Force
   Initialize-Logging -LogPath $LogPath
   ```

5. Implement `Invoke-Stage<App>`:
   - Download the installer
   - Extract metadata (version, publisher, detection info)
   - Generate wrapper content and call `Write-ContentWrappers`
   - Call `Write-StageManifest` with detection block
   - Write `staged-version.txt`

6. Implement `Invoke-Package<App>`:
   - Read `staged-version.txt` and `stage-manifest.json` through `Read-StageManifest`
   - Copy content to network share through `Get-NetworkAppRoot`
   - Call `New-MECMApplicationFromManifest`

7. Wire up the main block:
   ```powershell
   if ($StageOnly) { Invoke-StageAcmeWidget }
   elseif ($PackageOnly) { Invoke-PackageAcmeWidget }
   else { Invoke-StageAcmeWidget; Invoke-PackageAcmeWidget }
   ```

8. The `-GetLatestVersionOnly` switch must output **only** the version string to stdout and exit.

The GUI will automatically discover and display the new script on next launch.

## Samples and templates

Two folders ship starter scaffolding for contributors:

**`Samples/`** - authoring walkthroughs and copy-ready skeletons for the most common installer formats and for new Options panels:

| File | Purpose |
|---|---|
| `Samples/AUTHORING.md` | Walkthrough for writing a new packager: header tags, stage/package phases, detection types, version formatting, vendor scraping patterns, and common mistakes |
| `Samples/package-template-msi.ps1` | Copy-ready skeleton for MSI-based packagers. Uses `Get-MsiPropertyMap` for ARP detection without a temp install |
| `Samples/package-template-exe.ps1` | Copy-ready skeleton for EXE-based packagers. Resolves latest version through the GitHub Releases API pattern; file-version detection on a known binary path |
| `Samples/OPTIONS_AUTHORING.md` | Walkthrough for adding a new panel to the Options window: factory shape, preferences schema, closure / scope traps |
| `Samples/options-panel-template.ps1` | Copy-ready skeleton for a `New-<Thing>Panel` factory function |

**`Packagers/Templates/`** - skeleton packagers for non-standard installer formats. Each lives as a `.template` file so it doesn't pollute the main grid, and contains `throw "TODO: ..."` guards in every phase until you fill them in:

| File | Format | ConfigMgr deployment path |
|---|---|---|
| `package-msix.ps1.template` | MSIX / APPX / MSIXBUNDLE | Script (Add-AppxProvisionedPackage) |
| `package-intunewin.ps1.template` | Intunewin (Win32) | Script (delegates to inner MSI/EXE) |
| `package-squirrel.ps1.template` | Squirrel self-update installers | Script (per-user through Active Setup) |
| `package-psadt.ps1.template` | PSADT v3 + v4 toolkits (functional - identity + detection TODOs only) | Script (Deploy-Application.exe / Invoke-AppDeployToolkit.exe) |
| `package-chocolatey.ps1.template` | Chocolatey / NuGet .nupkg | Script (choco install or inlined chocolateyInstall.ps1) |

To fork: copy the template up one level (drop the `.template` suffix), rename to `package-<appname>.ps1`, edit the header tags, and fill the `TODO` markers. The grid picks the new packager up on next launch. See `Packagers/Templates/README.md` for the full house rules (Script deployment-type uniformity, detection-clause preference order, three-phase CLI surface).

## Shared Module (`AppPackagerCommon.psm1`)

All packager scripts import the shared module which provides:

| Function | Purpose |
|---|---|
| `Write-Log` | Timestamped, severity-tagged logging to console and optional file |
| `Initialize-Logging` | Sets up log file output |
| `Invoke-DownloadWithRetry` | curl.exe download wrapper with 1 retry and 5s delay |
| `Invoke-CachedDownload` | Downloads a fixed-name vendor file once and refreshes it only when the server reports a newer copy (If-Modified-Since) |
| `Get-GitHubApiCurlArgs` | The curl.exe arguments that carry a GitHub token (`GITHUB_TOKEN`, `GH_TOKEN`, `gh auth token`); empty without one |
| `Get-PackagerRunOptions` / `Resolve-PackagerRunFile` | The values of one Stage run from `APP_PACKAGER_RUN_OPTIONS`, and the run copy of a packager settings file (else the saved path) |
| `Get-LocalSourceFolder` / `Resolve-LocalSourceInstaller` / `Get-InstallerFileVersion` | The Local Installer Sources folder of a packager, the highest-versioned installer inside it, and the version a file carries (the ProductVersion of an MSI file) |
| `Get-NetworkContentPath` | Creates and returns the network content folder for one app version in the configured layout (Nested `Applications\Vendor\App\Version` or Flat `Applications\Vendor-App-Version`) |
| `Test-PsadtLayout` | Detects PSADT v3 vs v4 in a toolkit folder and returns the deployment type install/uninstall command lines (exe launcher preferred, powershell.exe -File fallback) |
| `Test-IsAdmin` | Checks for administrator elevation. No shipped packager calls it: Stage reads installer metadata through COM and writes only user-writable paths, and Package needs share ACLs + CM RBAC, not local admin. Retained for future packagers whose Stage genuinely must elevate |
| `Connect-CMSite` | Imports ConfigMgr module, creates the missing CMSite PSDrive when a provider is configured, and sets PSDrive location |
| `Initialize-Folder` | Creates directory if missing |
| `Test-NetworkShareAccess` | Verifies UNC path is writable |
| `Get-MsiPropertyMap` | Reads MSI properties (ProductName, ProductVersion, Manufacturer, ProductCode) |
| `Find-UninstallEntry` | Searches ARP registry keys by DisplayName pattern |
| `Write-ContentWrappers` | Generates install/uninstall .bat + .ps1 wrapper files |
| `New-MsiWrapperContent` | Returns MSI install/uninstall .ps1 content strings |
| `New-ExeWrapperContent` | Returns EXE install/uninstall .ps1 content strings |
| `Get-NetworkAppRoot` | Constructs and initializes the network share path |
| `Write-StageManifest` / `Read-StageManifest` | JSON manifest serialization |
| `Get-PackagedApplicationName` | Applies the title mode (`Default`, `IncludeVersion`, `NoVersion`) to an application name |
| `New-ArpEntryDetectionScript` | Generates the detection script for an Add/Remove Programs entry compared by DisplayVersion |
| `New-MECMApplicationFromManifest` | Creates ConfigMgr Application + deployment type from manifest, attaching requirement rules from the manifest `Requirements` array or `APP_PACKAGER_REQUIREMENTS`. `-OnExisting` decides every same-name collision, regardless of version |
| `Resolve-OnExistingBehavior` | Resolves `Skip` / `Overwrite` / `Fail` from the parameter, then `APP_PACKAGER_ON_EXISTING`, then the default |
| `Get-ConditionTemplates` / `Save-ConditionTemplates` | Condition template document: built-in defaults (CPU architecture WQL, built-in OS language, VPN adapter script) with an optional `condition-templates.json` override |
| `New-DeploymentTypeRequirementRules` | Resolves requirement specs to CM requirement rule objects, creating missing global conditions by name (get-or-create, so existing site conditions are reused) |
| `Remove-CMApplicationRevisionHistoryByCIId` | Trims old application revisions |
| `Install-IntuneWinAppUtil` | Downloads the Win32 Content Prep Tool, keeping it only after Microsoft Authenticode signature verification |
| `New-IntuneWinPackage` | Runs IntuneWinAppUtil.exe against a content folder; returns the `.intunewin` path, size, and SHA-256 |
| `Get-PackagerPreferences` | Reads `packager-preferences.json` for universal settings (for example, CompanyName) |
| `New-OdtConfigXml` | Generates full ODT configuration XML for M365 download/install phases |
| `Get-LatestTemurinRelease` | Queries Adoptium API for latest Eclipse Temurin MSI (JRE/JDK, x64/x86) |
| `Get-LatestCorrettoRelease` | Queries GitHub releases for latest Amazon Corretto MSI (JDK, x64/x86) |
| `Get-InstallerAnalysis` | Runs the vendored installer analysis over one file: engine detection, MSI properties, silent-switch and ARP-key prediction, with an Authoritative/Predicted confidence flag |
| `New-AdHocStage` | Stages a dropped installer as a versioned content folder with wrappers and a schema-v3 stage manifest |
| `Invoke-AdHocPackage` | Copies ad-hoc staged content to the network share and creates the ConfigMgr application from its manifest |
| `New-PackagerFromDrop` | Writes a starter `package-<app>.ps1` from the matching template with analysis-filled identity values |
| `Assert-ArpDetectionKey` | Compares a literal ARP key and registry view in the manifest against the staged installer's own analysis and fails the Stage on a mismatch |
| `ConvertTo-SingleQuotedContent` | Escapes text for a single-quoted literal in a generated script, including the typographic quotes PowerShell treats as quotes |
| `ConvertTo-SafeCurlUrl` | Returns a URL that is safe to pass to `curl.exe` as one argument, and throws for a quote, a control character, a trailing backslash or a scheme other than https |

Common loads two further modules at import, so packagers get them without any change of their own:

**`AppPackagerWorkbench.psm1`** - applications, profiles and their revisions, effective-value resolution (global, packager, profile, variant, target, run), migration of the legacy per-app preference maps, the run snapshot, the stage finalization hook that applies a profile to the manifest, build records, and portable profile bundles.

**`AppPackagerSigning.psm1`** - the signing policy, code-signing certificate candidates and selection by thumbprint, signing and verification per category (detection, requirements, deployment), the exact launcher command strings for signed and unsigned mode, a check that no staged launcher carries an execution-policy override in signed mode, and signature verification of script bytes read back from the site.

**`AppPackagerOneClick.psm1`** loads in the GUI and the command-line build: the One Click plan per application and destination, the cadence gate, the destinations a run publishes to, and the Markdown and JSON run report.

**`AppPackagerWsus.psm1`** loads only in the GUI, its background runspace, and the command-line build; packager scripts never publish. It holds the WSUS settings validation, the manifest-to-applicability-rule mapping, the compatibility findings, the publish flow, the signing-certificate operations, the published-update management, and the catalog import. Every WSUS API call sits in one adapter section, so the module imports on a computer without the WSUS console.

## Testing

The tests use Pester 5.7.1 and PSScriptAnalyzer 1.25.0. They need no ConfigMgr site and no vendor download. The `Checks` workflow runs `Invoke-Checks.ps1` in GitHub Actions on each pull request and each push to `main`. It runs the lint, the Pester tests in three groups (Modules, Smoke, Tests) on Windows PowerShell 5.1 and on PowerShell 7, and the window probes on Windows PowerShell 5.1.

To run a group by hand, use a test computer. The window probes open windows. The Adobe probe is always skipped, because it needs a local installer:

```powershell
.\Invoke-Checks.ps1 -Group Modules   # or Lint, Smoke, Tests, Probes, All
```

The window probes run only when the environment variable `SUITE_ALLOW_WINDOW_TESTS` is `1`. The lint fails on a finding of severity Error. It counts the older Warning and Information findings by rule. `Tests\README.md` describes each test file.

## License

This project is licensed under the [MIT License](LICENSE).

## Author

Jason Ulbright
