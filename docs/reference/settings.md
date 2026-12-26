# Settings

This page lists what AppPackager saves and where.

## What it does

The tool saves its settings in JSON files. It saves the Intune client secret, the NVD API key, the GitHub token, the TeamViewer API token (`ApiTokenProtected`) and the site database passwords in DPAPI form for the current Windows user. Only the same Windows account on the same computer can read them back. The Version Monitor file `monitor-config.json` is different: it protects the NVD API key for the computer (`NVD.ApiKeyProtected`), so that each account of the computer can read it. A key that you type in `NVD.ApiKey` stays in plain text until a monitor run protects and saves it. If the run cannot save the file, a key of an earlier version stays protected for one account only.

## When to use it

Use it to reset the tool, to move the settings to another computer or to check what the tool keeps.

## Requirements

None.

## Steps

### Reset the tool

Close the tool. Delete `AppPackager.preferences.json` and `AppPackager.windowstate.json` in the install folder. The next start shows the Setup window.

## Options and settings of this page

| File | Content |
|---|---|
| `AppPackager.preferences.json` | The settings of the Options dialog: systems, site, share, download root, One Click settings, the product filter, signing, WSUS and the lists of discovered applications. |
| `AppPackager.windowstate.json` | The window size, position, theme and the debug columns. |
| `AppPackager.workbench.windowstate.json` | The size and position of the Workbench window. |
| `Packagers\packager-preferences.json` | The values that packagers read at stage time. The tool copies them from the Options dialog. |
| `Packagers\m365-configuration.user.xml` | The copy of the configuration.xml that you imported in Options, Applications, Microsoft 365 Apps. It stays on this computer. An update keeps it. |
| `Packagers\citrix-workspace-switches.json`, `Packagers\teamviewer-host-config.json` | The Citrix Workspace and TeamViewer Host settings. |
| `%LOCALAPPDATA%\AppPackager\app-history.json` | The latest version, the last check and the CVE summary of each application. The version on the site is kept for each site. |
| `%LOCALAPPDATA%\AppPackagerData\sites\<site code>\` | The data of one ConfigMgr site: its settings, the version on the site and the result files. See [Sites and site data](site-data.md). |
| `%LOCALAPPDATA%\AppPackagerData\active-site.json` | The site that the next start opens. |

## Where each setting is edited

Every key of `AppPackager.preferences.json`, `Packagers\citrix-workspace-switches.json` and `Packagers\teamviewer-host-config.json` has a field in the Options dialog, except the keys in the table below.

| Key | Why Options has no field |
|---|---|
| `FirstRunCompleted` | The Setup window writes it. The box **Don't Show This Again** and **Save** set it. |
| `SiteDatabasePasswordsProtected` | The **Password** box of Options, Connections, ConfigMgr writes it. It holds the passwords of the site database accounts, encrypted with DPAPI for the Windows user, by site. |
| `SiteDataMigratedFrom` | The tool writes the site code for which it copied the single-site files into the site folder. See [Sites and site data](site-data.md). |
| `DiscoveryEnabled` | The Discover Unmanaged Software window writes it when you enable an application. |
| `CommandOverrides.Apps` | The command override dialog of the main window edits it for each application. |
| `WorkbenchDataRoot` | File only. It sets the data folder of the Workbench. The variable `APP_PACKAGER_WORKBENCH_ROOT` overrides it. |
| `Supersedence.InstalledValues` | The command line writes it with `-RecordInstalledValue`. The key is `<application identifier>|<version>`. The Exact guard compares the value with the expected value of a version clause. |
| `Supersedence.AcceptedExactBlocks` | The command line writes it with `-AcceptExactBlock`. Each entry is `<application identifier>|<version>`. The clause is then written as `Minimum`, and `Replace and uninstall` is blocked for that title. |
| `Installation.EnableSSON` (Citrix Workspace App) | It follows **Single Sign-on** in Options, Applications, Citrix Workspace App, Installation. |
| `DetectedTools` | The tool detects the console, 7-Zip and the Content Prep Tool at start. The Tools section shows them read-only. |

The keys `Intune.Cloud` (`Commercial`, `USGov` or `USGovDoD`; default `Commercial`), `DiscoverySource` (`SqlDatabase` by default, or `AdminService`), `DiscoverySqlInstance`, `DiscoverySqlPort`, `SiteDatabaseSignIn`, `M365Options`, `M365CustomConfig`, `BeyondCompareOptions` and the new keys of `SSMSInstallOptions` and `AdobeReaderInstallOptions` are optional. A file without them loads with their defaults, and every other key keeps its name and its meaning. A name `server\instance,port` in `DiscoverySqlServer` still works, and Options shows it split.

The environment variables `GITHUB_TOKEN`, `GH_TOKEN` and `NVD_API_KEY` supply tokens without a file.

## Limits

- An in-place update keeps these files. See the update section of the README.
- The tool does not read settings from the registry.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| The Setup window shows again. | The preferences file is missing. | Answer it again, or restore the file. |

## Links

- [Files and logs](files-and-logs.md)
- [Options dialog](../core/options.md)
