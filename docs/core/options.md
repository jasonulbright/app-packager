# Options dialog

The Options dialog holds every setting of AppPackager. It has a tree of sections on the left and the section on the right.

## What it does

**OK** saves the changes of every section that you opened, in one step. **Cancel** discards them all. The tree has seven top-level nodes: **Connections**, **Packaging**, **Applications**, **Updates and CVEs**, **Security**, **Tools** and **About**. The window title names the section that is open.

The search box above the tree finds a setting by name. Type a name, for example `sql port`. The list of matches replaces the tree. Press Enter to open the first match, or select another one. The window opens the section and puts the cursor in the field.

![The search list for sql](../images/options-search.png)

A value that cannot be stored stops the save and opens its field. A port outside 1 to 65535 is one example.

The footer of the main window shows the saved site code and site server. Options and Setup are the only places where you change them. The list **Site Code** in the ConfigMgr section switches to another site. See [Sites and site data](../reference/site-data.md). The Setup window and the Connections sections use the same fields. A value that you type in Setup is the value that Options shows.

## When to use it

Use it after the Setup window, when a site, a share or a destination changes, and to set the options that packagers read when they stage.

## Requirements

None.

## Steps

Select **Options**. The ConfigMgr section opens.

### Connections

#### Systems in Use

Select the systems that AppPackager publishes to. The sidebar disables the button of a system that is not selected.

![The Systems in use section](../images/options-systems-in-use.png)

#### ConfigMgr

**Site Code** (a list of the saved sites, in which you can also type a new code), **Site Server / SMS Provider**, **Discover Source**, the site database (**SQL Server**, **SQL Instance**, **SQL Port**, **Database Name**) and **Content Share UNC**. Discover Source chooses the site database (SQL) or the administration service (HTTPS). The administration service uses the signed-in Windows account and returns only the data allowed by that account's ConfigMgr role. The SQL fields are used only by the SQL source. **Site Database Account** selects the account of the site database connection: **Signed-in Windows account**, **Another Windows account** or **SQL Server login**, with **User Name** and **Password**. See [Site Database Account](discover.md#site-database-account). Discover connects to `server\instance,port`. An empty database field takes its value from the site definition, and an empty database name means `CM_` and the site code. A name `server\instance,port` in the SQL Server field shows split into the three fields. **Console Status** shows whether the console is installed on this computer.

![The ConfigMgr section](../images/options-configmgr.png)

The list **Site Code** holds the saved sites. Pick one, or type a new site code, and select **OK** to switch.

![The list of sites](../images/options-site-list.png)

### Site file

**Export Site File...** saves the settings of the active site in one zip file, to take to another computer. The file holds names and options only: the content distribution names, the distribution overrides, the One Click destinations, the Site Hygiene options, and the values of one environment (file share, WSUS, SQL server and database, SMS Provider). It never holds a secret, a token or a credential, the site database account, and no results or history. App Packager Desktop writes and reads the same file.

**Import Site File...** reads such a file. The app checks the manifest, the SHA-256 of each part, the site code and the entry names first, and refuses a file that fails a check without writing anything. It then merges the file into an existing site (values that the site already has are kept unless you answer Yes to replace them, and a replace keeps a backup of the settings file) or creates a new site. The values of one environment are copied only when you answer Yes. A site that is open in this window is not changed: the import creates a new site, and you switch to it from the list **Site Code**.

#### WSUS

The server, the **Port**, **Use SSL**, the signing certificate, the classification, the approval group and **Decline Superseded**. The port is 8530 for HTTP and 8531 for HTTPS, and it follows **Use SSL** until you type a custom port. A port outside 1 to 65535 stops the save. See [Publish to Intune and Publish to WSUS](publish-intune-wsus.md).

![The WSUS section](../images/options-wsus.png)

#### Intune

**Cloud**, **Tenant ID**, **Client ID** and **Client Secret** of the app registration. **Cloud** selects `Commercial (Global / GCC)` (default), `US Government (GCC High)` or `US Government (DoD)` for Entra authentication and Microsoft Graph. The secret is stored with DPAPI for the current Windows user. An empty box keeps the saved secret.

![The Intune section](../images/options-intune.png)

#### Test Connection

One button for each system. ConfigMgr tests the selected Discover Source. WSUS connects to the server. Intune requests a Graph token. Each test uses the values that are in the fields, before you select OK.

![The Test connection section](../images/options-test-connection.png)

### Packaging

#### Folders

**Download Root**, the **Packagers Folder** and **Content Layout**.

![The Folders section](../images/options-folders.png)

#### Deployment Type Defaults

The estimated and maximum runtime, **Fallback Distribution Points** and **Neighbor/Default DP** of every deployment type that Publish to ConfigMgr creates.

![The Deployment Type Defaults section](../images/options-deployment-type-defaults.png)

#### Application Title

**Include Version** and **Remove Version**. Without a selection, a packager uses its own name. While supersedence is on for an application (the default or the choice of that application), a note says that the version is added to its name when it is packaged. The note changes no setting: the box shows the choice that you made. The title of one application is set in [All Applications](#all-applications).

![The Application Title section](../images/options-application-title.png)

#### Post Packaging

The steps that follow the copy of the content, and Publish to ConfigMgr: **Distribute Content**, **DP Group**, **Test Deployment**, **Test Collection**, **Create Collection** and **Verify Content**. The test deployment needs Distribute Content and a DP Group.

**Verify Content** is off by default. When it is on, Package reads each file on the file share once, after the copy and before it creates the application, and compares the SHA-256 with the stage manifest. The log shows one line with its size for each file of 1 MiB or more, and one summary line with the count and the total size for the smaller files. A file that differs fails the package and the message names its path. Every file on the share is read, also after a first mismatch. With the box clear, Package compares file names, lengths and last write times only, and reads no file on the share. The check is slower for large packages. A packager that runs outside the window uses the environment variable `APP_PACKAGER_VERIFY_SHARE_CONTENT` (`1` or `0`) when it is set, and reads the setting from the preferences file otherwise.

![The Post Packaging section](../images/options-post-packaging.png)

### Applications

#### Adobe Acrobat Reader

The edition, the languages of the multilingual edition, and the Adobe properties `EULA_ACCEPT`, `DISABLEDESKTOPSHORTCUT`, `ENABLE_CHROMEEXT`, `DISABLE_BROWSER_INTEGRATION` and `UPDATE_MODE`.

![The Adobe Acrobat Reader section](../images/options-adobe-acrobat-reader.png)

#### All Applications

One grid with one row for each application that the packagers offer. Every setting of one application is in this grid. The **Columns** button chooses the columns. The six columns that show first are Architecture, Install Scope, Installer Type, Supersedence, Version in Title and Version Rule. The search box shows only the applications whose name or vendor holds the text that you type. Select a column header to sort the grid.

| Column | Choices | Stored in |
|---|---|---|
| Architecture | Packager default, x64 and ARM64 | `DeploymentConditions.Apps`, `Split` |
| Install Scope | Packager default, System, User | `DeploymentConditions.Apps`, `InstallMode` |
| Installer Type | Packager default, EXE, MSI | `DeploymentConditions.Apps`, `InstallerType` |
| Supersedence | Follow the default, Off, Replace, Replace and uninstall | `Supersedence.TitleOverrides`, `Mode` |
| Version in Title | Follow the default, Include version, No version | `DeploymentConditions.Apps`, `TitleMode` |
| Version Rule | Follow the default, Minimum, Exact | `Supersedence.TitleOverrides`, `VersionRule` |
| Network | Any, VPN only, On site only | `DeploymentConditions.Apps`, `Network` |
| Network Split | None, Network split | `DeploymentConditions.Apps`, `Split` |
| Install Command, Uninstall Command | A command line. Empty keeps the command of the packager. | `CommandOverrides.Apps` |
| In One Click | No, Yes | `AppFlow.Tracked` |
| Check Interval Days | A number from 1 to 365. Empty uses the default. | `AppFlow.CadenceOverrides` |
| Publish to ConfigMgr, Publish to Intune, Publish to WSUS | Follow the default, Yes, No | `AppFlow.Destinations` |
| Estimated Runtime (Min), Maximum Runtime (Min) | A whole number from 1. Empty inherits the default. | Workbench profile, `Timing.EstimatedMinutes` and `Timing.MaximumMinutes` |
| Reboot After Install | Inherit, No reboot, Soft reboot, Hard reboot, Force restart | Workbench profile, `Install.RebootPolicy` |
| Free Disk Space (MB), Memory (MB), OS Build (Minimum) | A whole number from 1. Empty adds no requirement. | Workbench profile, `Requirements.Operations` (the rules `disk-space`, `memory` and `os-build`) |
| Distribution Point Group, Test Collection | Text. Empty follows the value in Post Packaging. | `DistributionOverrides.Apps` |
| Detection | Read-only: Inherit, or Custom in Workbench. The cell opens the Workbench. | Workbench profile, `Detection.Mode` |

The first choice of a column is the value that resets it. **Follow the default** uses the default in the three fields above the grid: **Version Rule, ConfigMgr**, **Version Rule, Intune** and **Supersedence Mode, ConfigMgr**. The shipped defaults are Minimum, Minimum and Off. The version rule sets the operator of the version clause in the detection of the application that Package publishes. Exact writes `IsEquals` only when a value read from the installed product equals the expected value: the ProductVersion of an MSI, or a value that you record with `-RecordInstalledValue`. Replace makes the new application supersede the older version. Replace and uninstall also uninstalls it, and it needs the ConfigMgr version rule Exact. Supersedence is off for every application until you turn it on.

The last three columns are fields of the Workbench profile of the application, and they follow the rules of the Workbench: an empty value or Inherit removes the field from the profile, and any other value is a custom override. The grid writes them to the profile that the migration of the earlier settings makes (the profile with the name Migrated), and creates that profile in the same shape when the application has none. The profile becomes the active profile only while the application is on the packager default profile or on this profile. When another profile is active, the cells are closed and the tooltip names that profile, because a run reads the active profile only. The estimated runtime cannot be more than the maximum runtime. The three requirement columns add one rule operation each to the same profile (an empty value removes it). The stage puts the rule in the requirements of the application. The ConfigMgr publish turns it into a requirement of the deployment type: Free disk space is the built-in global condition Disk space on the system drive, Memory is the built-in global condition Total physical memory, and OS build is the global condition APKG - OS Build Number (Win32_OperatingSystem.BuildNumber, created on first use). All three use the operator Greater than or equal to. The Intune publish turns each rule into a PowerShell requirement rule that checks the same value; a rule that cannot become one is named as a requirement that is not translated, and the setting Accepted Requirement Drops can accept it. The Architecture column already writes the architecture requirement. The detection rule, the other requirements and the distribution targets are lists of rules. They stay in the [Application Workbench](workbench.md): the Detection column only shows whether the profile holds a custom detection, and selecting the cell opens the Workbench for the application.

The columns Distribution Point Group and Test Collection set a value for one application. When a package run distributes content or deploys to the test collection, it reads the value of the application first and the value in Post Packaging as the fallback. Distribute Content, Test Deployment and the other options of Post Packaging stay site-wide.

A cell that does not apply to an application is closed, and its tooltip gives the reason. Installer Type is open only for a packager that declares both types (7-Zip, Notepad++ and TeamViewer Host). Each type has its own silent switches, detection and wrapper. 7-Zip stages the MSI by default (`/qn`) or the x64 exe (`/S`). Notepad++ stages the exe by default (`/S /noUpdater`) or the x64 MSI of the same release (`/qn`). TeamViewer Host stages the MSI that you put in its Local Installer Sources folder by default, or the vendor exe (`/S`); TeamViewer documents the silent install for the MSI only, and the exe type ignores the MSI properties of `teamviewer-host-config.json`. Architecture is open only for a packager that offers an architecture split (7-Zip, Google Chrome and Mozilla Firefox). A packager of a family with an x64, x86 or ARM64 sibling shows its own architecture, because the sibling is another row. Install Scope is open only for a packager that supports both install modes. Network Split is open only for a packager that offers it. Publish to WSUS is closed for an application that WSUS cannot carry, and the tooltip names the reason. An architecture split and a network split are both splits, and a packager stages one split at a time: the last one that you choose replaces the other.

While supersedence is on for an application, its title must hold the version, because the new release and the older one must be separate applications. The grid then shows **Include Version** in Version in Title, and the cell is closed. A note under the buttons counts these applications. The grid keeps the choice that you made in that column: when supersedence is off again, the column shows your choice again.

The bar above the grid changes one column: **Set** a column **to** a value **for** Checked, Filtered or All, then press **Apply**. Checked is the applications whose box is checked, Filtered is the applications that the search shows, and All is every application. **None** resets the column for every application. **Check All** and **Check None** change the boxes. The bulk actions skip a cell that does not apply, and the line under the bar says how many cells they skipped. Nothing is saved until you choose **OK**.

The setting applies to Intune too. The Intune relation is the single Microsoft Graph beta call of the tool, because Graph v1.0 has no resource for app relationships. See [Supersedence in Intune](stage-publish.md#supersedence-in-intune). The grid writes only the keys of the table. A value that the grid does not own, such as a condition of the Workbench or a language list, stays as it was. The One Click page of Options edits the same One Click keys, and the grid saves after it. See [Settings](../reference/settings.md).

![The grid of all applications in the dark theme](../images/options-all-applications.png)

![The grid with the columns In One Click and Publish to WSUS, and the tooltip of a closed cell](../images/options-all-applications-columns.png)

![The runtime and reboot columns, which are fields of the Workbench profile](../images/options-all-applications-profile.png)

![The requirement, DP Group and detection columns](../images/options-all-applications-requirements.png)

![The Workbench, opened from the Detection cell](../images/options-all-applications-detection-workbench.png)

![The grid of all applications in the light theme](../images/light-options-all-applications.png)

#### Beyond Compare 5

The **License Key File** and the policy switches `/DisableRemoteProfiles` and `/DisableSavedPasswords`.

![The Beyond Compare 5 section](../images/options-beyond-compare-5.png)

#### Citrix Workspace App

The **Preview** button shows the command line of the Current Release and LTSR packagers. Six groups on this one page set the switches.

**Store** - the store name and URL (`STORE0`).

**Installation** - `/CleanInstall`, single sign-on, App Protection, session pre-launch, self-service mode, `/forceinstall`, content and URL Redirection, Local App Access, file-type icons, Advanced Preferences and the client name.

**Plugins and Add-Ons** - the Teams, Zoom and WebEx VDI plug-ins, uberAgent, the EPA Client and the Session Recording Agent.

**Update and Telemetry** - auto-update, update stream, rollout priority, CEIP and always-on tracing. The update stream and the rollout priority work only when Auto-update is set.

**Store Policy** - `ALLOWADDSTORE` and `ALLOWSAVEPWD`.

**Components ADDLOCAL** - the components of `ADDLOCAL`. With **Customize** cleared, the packager omits `ADDLOCAL`.

![The Citrix Workspace App section](../images/options-citrix-workspace-app.png)

#### DBeaver Community

The install scope and the environment variable `DBEAVER_AI_DISABLED`.

![The DBeaver Community section](../images/options-dbeaver-community.png)

#### Microsoft 365 Apps

Links to the Office Deployment Tool download and the configuration.xml reference, **Import** and **Use My Own configuration.xml**, and the generated settings. See the steps below.

![The Microsoft 365 Apps section](../images/options-microsoft-365-apps.png)

#### SQL Server Management Studio

The UI Mode, the install path, the workloads, the languages and the other switches of the SSMS 22 setup.

![The SQL Server Management Studio section](../images/options-sql-server-management-studio.png)

#### TeamViewer Host

The four settings of the TeamViewer Host MSI: API Token (APITOKEN), Custom Config ID (CUSTOMCONFIGID), Assignment Options (ASSIGNMENTOPTIONS) and Desktop Shortcut (DESKTOPSHORTCUTS=0). The packager installs the MSI that you put in the installer source folder of TeamViewer Host, and an empty value is not passed. The tool stores the API token in `Packagers\teamviewer-host-config.json` with DPAPI for the current Windows user. Options protects a plain token of an earlier version when it reads the file, and keeps no copy of the old file. The packager reads a plain token and does not change the file. Options and the packager delete a `teamviewer-host-config.json.bak` that holds a plain token, when the file itself can be read. The values are written to the install script of the package in clear text.

![The TeamViewer Host section](../images/options-teamviewer-host.png)

#### Local Installer Sources

One installer source folder for each packager whose installer a script cannot download: a vendor sign-in (Citrix Workspace, TeamViewer Host) or a bot protection (TortoiseSVN). You put the file in the folder by hand, and the packager reads the version from it. TeamViewer Host takes `TeamViewer_Host*.msi` (the Management Console download, unzipped), and TortoiseSVN takes `TortoiseSVN-*-x64-*.msi`. The caption names the packager file. See Installer source folders in the README.

![The Local installer sources section](../images/options-local-installer-sources.png)

### Updates and CVEs

#### One Click

The action on an update, the default destinations, the policy for an existing ConfigMgr application, and for each application the Track box, its destinations and its cadence. See [One Click](one-click.md).

![The One Click section](../images/options-one-click.png)

#### Product Filter

Shows or hides single packagers in the main grid, grouped by vendor. **Not Offered by Discover** counts the applications that Discover leaves out, and **Clear List** empties the list.

![The Product Filter section](../images/options-product-filter.png)

#### CVE Lookup

The **NVD API Key**, the **Cache Time** and **Automatic Lookup**. See [Check CVEs](cve.md).

![The CVE lookup section](../images/options-cve-lookup.png)

### Security

#### Script Signing

The Authenticode signing of the scripts that AppPackager stages: which kinds are signed, which signatures are required, the certificate store and the certificate, and the timestamp server. **Test signing configuration** signs and verifies a temporary file. A required signature that fails stops the build. There is no unsigned fallback.

![The Script Signing section](../images/options-script-signing.png)

### Tools

#### Tools

The detected **Console**, **Content Prep Tool**, **7-Zip** and **Icon Pack**. The values are read-only. The **Icon Pack** line has two buttons: **Download** gets the latest icon pack from the `app-packager-icons` release, checks its SHA-256 and unpacks it into `Packagers\Icons`; **Install from File** does the same from a local or network `icon-pack.zip`. Download the pack once after the install and again after a new release of the pack, so that the grid shows the application icons.

**GitHub Authentication** shows how AppPackager signs in to the GitHub API and how many requests are left this hour. The optional **GitHub Token** field stores a personal access token with DPAPI for the current Windows user. The order is the saved token, then `APP_PACKAGER_GITHUB_TOKEN`, `GITHUB_TOKEN`, `GH_TOKEN`, then the `gh` sign-in, so a token that you type here overrides the others. The **Status** line names the source in use, in the same words as App Packager Desktop: `Signed in by using GitHub CLI as <account>`, `Token saved in settings as <account>`, `Environment variable GITHUB_TOKEN as <account>` or `Not authenticated: 60 requests per hour`. The note under the token box says which source provides the token and that a saved token wins. A token that GitHub refuses shows `Token rejected (401)`; the packagers do not fall back to anonymous calls. With a token the limit is 5000 requests per hour; without one it is 60. The app finds `gh.exe` on the PATH and, when the PATH of the process lacks it (a shortcut or the suite launcher started the app), in the Program Files, WinGet, scoop and Chocolatey folders.

### About

![The Tools section](../images/options-tools.png)

#### About

The name, the installed version, the license, the link to the repository, the time of the last update check and the latest known release. **Update Now** shows here when a newer release exists.

![The About section](../images/options-about.png)

### Use your own Microsoft 365 configuration.xml

1. Open **Applications**, then **Microsoft 365 Apps**.
2. Select **Import** and choose your configuration.xml. The tool checks that the file is well-formed XML with a `Configuration` root and an `Add` element that has a `Product` with an `ID`. A file that fails the check is refused with the reason. The tool does not send the file anywhere.
3. Select **Use My Own configuration.xml**. The Company Name, Channel, Deploy Mode, Languages, Excluded Apps and install behavior settings are disabled. A line says why.
4. Select **OK**. The tool stores a copy in `Packagers\m365-configuration.user.xml`. The section shows the name and the size of the file. **Remove** deletes the copy.

The Microsoft 365 Apps, Project and Visio packagers use the file. They still set `OfficeClientEdition`, `Version`, `SourcePath` and a silent `Display`, keep the channel of the file, and keep their own detection. A file with a `SourcePath` stages in the Managed mode. A file without one stages in the Online mode. **Preview** shows the result.

### Light theme

The light theme gives the same dialog.

![The Options dialog in the light theme](../images/light-options.png)

![The ConfigMgr section in the light theme](../images/light-options-configmgr.png)

![The Microsoft 365 Apps section in the light theme](../images/light-options-microsoft-365-apps.png)

![The Product filter section in the light theme](../images/light-options-product-filter.png)

### Without the console

Without the console, the ConfigMgr section shows `Not detected` for it. The buttons that need the console are disabled.

![The Options dialog without the console](../images/console-missing-options.png)

## Options and settings of this page

| Section | What it sets |
|---|---|
| Connections | Systems, ConfigMgr, WSUS, Intune and the connection tests. |
| Packaging | Folders, deployment type defaults, the title rule and the Post Packaging steps. |
| Applications | The grid of all applications, the install options of seven applications and the local installer sources. |
| Updates and CVEs | The tracked set and its destinations, the product filter and the CVE lookup. |
| Security | Authenticode signing of staged scripts. |
| Tools | The detected tools. |
| About | Version and update check. |

[Settings](../reference/settings.md) lists every key and the section that edits it. [Installer options audit](../reference/installer-options-audit.md) lists the vendor source of each switch.

## Limits

- The settings are saved in `AppPackager.preferences.json` in the install folder. Some packager values are copied to `Packagers\packager-preferences.json`.
- The Citrix Workspace App and TeamViewer Host settings are saved in their own files in `Packagers`.
- A scheduled version monitor has its own configuration file. See [Files and logs](../reference/files-and-logs.md).

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| **Console** shows `Not detected`. | The console is not installed, or its module is not found. | Install the console, or set `SMS_ADMIN_UI_PATH` to its `bin\i386` folder. Start the tool again. |
| **GitHub Authentication** shows `Not authenticated`. | No token is set. | Type a **GitHub Token** in Options, Tools, set `GITHUB_TOKEN` or `GH_TOKEN`, or run `gh auth login`. |
| A signing test fails. | No certificate is chosen, or the key needs a PIN. | Choose a certificate by thumbprint. |
| The save stops with a message about a port. | The port is not a whole number from 1 to 65535. | Correct the port. |
| The import of a configuration.xml fails. | The file is not well-formed XML, or it has no `Add` element with a `Product`. | Correct the file. The message names the reason. |

## Links

- [Getting started](../getting-started.md)
- [Settings](../reference/settings.md)
