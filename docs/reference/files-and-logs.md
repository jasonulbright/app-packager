# Files and logs

This page lists every folder and file that AppPackager reads or writes.

## What it does

The tool writes logs and reports in the install folder, the staged content in the download root, and its history in your user profile.

## When to use it

Use it to find a log, to clean up or to check what the tool leaves on a computer.

## Requirements

None.

## Steps

None.

## Options and settings of this page

| Path | Content |
|---|---|
| `Logs\` | One log for each packager run, for example `package-7zip-stage-<date>-<time>.out.log`. The window shows the same lines. The log keeps the full text. |
| `Logs\Reports\cve-report-<timestamp>.html`, `...-applications.csv`, `...-cves.csv`, and the workbook, Markdown and JSON files | The CVE report. |
| `Logs\OneClick\one-click-<timestamp>.md`, `.json` | The report of each One Click run. |
| `<Download Root>\<App>\<Version>\` | The staged content of an application, with `stage-manifest.json`. |
| `<File Share Root>\Applications\<Vendor>\<Application>\<Version>\` | The packaged content on the share, for the default layout. |
| `<Output folder>\ConfigMgrImport\<application>\` | The plan, the report and the content of a conversion to Intune. |
| `%LOCALAPPDATA%\AppPackager\app-history.json` | The history of the checks. The ConfigMgr version of each application is kept in the site folder. |
| `%LOCALAPPDATA%\AppPackagerData\sites\<site code>\` | The settings, the ConfigMgr state and the result files of one site. See [Sites and site data](site-data.md). |
| `%LOCALAPPDATA%\AppPackager\update-check.json` | The result of the daily update check. |
| `%LOCALAPPDATA%\AppPackager\update\` | The files of **Update Now**. |
| `%LOCALAPPDATA%\AppPackager\stage-seals\` | The SHA-256 of each stage manifest that this user staged. Publish uses it for a folder that others can write. |
| `%LOCALAPPDATA%\AppPackager\vuln-results\` | The CVE results, one file for each CPE and version pair, used for six hours. |
| `%LOCALAPPDATA%\AppPackager\vuln-products\` | The NVD records of each product, used for six hours. |
| `%LOCALAPPDATA%\AppPackager\nvd-limit.json` | The times of the latest NVD requests. Every App Packager process of the user reads it to keep one request limit. |
| `%LOCALAPPDATA%\AppPackagerData\Workbench\` | The Workbench profiles and the build records. |

## Limits

- The tool saves the history, the preferences, the update cache and the window state through a temporary file. When the history, the preferences or the update cache is cut or empty, the tool reads the `.bak` copy, if there is a good one. A save keeps no `.bak` copy of a preferences file or a TeamViewer Host file that holds a key or a token in plain text from an earlier version, and the tool deletes such a copy when it finds one and the file itself can be read.
- A fault that no handler catches goes to the log file of the window.
- The tool never deletes staged content. Delete old versions by hand.
- A log file stays open while its packager runs.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| A log file cannot be deleted. | A packager of an earlier run still runs. | End that process. |
| The disk of the download root is full. | Staged versions pile up. | Delete the old version folders. |

## Links

- [Settings](settings.md)
- [Stage and Publish to ConfigMgr](../core/stage-publish.md)
