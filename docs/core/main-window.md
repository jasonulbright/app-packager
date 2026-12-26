# Main window

The main window lists the applications and holds the actions in a sidebar.

## What it does

The grid shows one row for each packager. Each row starts with the icon of the application from the icon pack. A packager without an icon shows a gray placeholder. The icons are read into memory when a row comes into view, so an icon pack update can replace the files while the window is open, and the grid shows the new icons at once. The other columns show the application, the vendor, the version that Configuration Manager has, the latest version, the status and the CVE data. The sidebar starts the actions for the checked rows. The log at the bottom shows what each action does.

## When to use it

Use it to choose the applications that an action works on, and to read the result.

## Requirements

None. The window loads the packager scripts from disk. It makes no vendor call and no site call when it opens. A background update check can contact GitHub once in 24 hours. See [Network](../reference/network.md).

## Steps

### View the window

1. The sidebar has these actions: **One Click**, **Check Latest**, **Check ConfigMgr**, **Discover Unmanaged Software**, **Discover All Supported Software**, **Check CVEs**, **Stage Packages**, **Publish to ConfigMgr**, **Publish to Intune**, **Publish to WSUS**, **WSUS Updates**, **CVE Report**, **Application Workbench**, **Add Installer...**, **Convert ConfigMgr App to Intune** and **Options**.
2. A publish button that is not ready is disabled. Hover over it to read what is missing.
3. The status bar at the bottom shows the state of the last action, for example `Loaded 317 packager(s). Ready.`

4. The footer shows the saved site code and site server at the right end of the status bar: `Site MCM`, a middle dot, then the site server, for example `cm01.contoso.com`. It is read-only text. Select it to open Options. Change the values only in Options, Connections, ConfigMgr. The Setup window sets them at the first start. The footer is hidden while ConfigMgr is not in **Systems in Use**.

![The main window](../images/main-first-start.png)

### Find an application

Type in the filter box above the grid. The grid keeps the rows that match the application, the vendor or the status.

![The grid filtered by an application name](../images/grid-filter.png)

![The grid filtered by a vendor](../images/grid-filter-vendor.png)

### Check the applications to work on

1. Select the box at the start of a row.

![A checked row](../images/grid-row-selected.png)

2. The box in the column header cycles through none, all rows, only the rows that have an update, and none. It acts on the rows that the filter shows.
3. Select an action in the sidebar. It works on the checked rows.

### Show more columns

Turn on **Debug Columns** at the bottom of the sidebar. The grid then shows more columns, for example the ConfigMgr name, the script, the vendor URL and the time of the last check.

![The grid with the debug columns](../images/grid-debug-columns.png)

### Add a comment

Type text in the field under **Options**. The tool stores it as the administrative comment of the applications that it creates in that run.

![The sidebar comment](../images/sidebar-comment.png)

### Switch the theme

Use the **Dark Theme** switch at the bottom of the sidebar. The window size, the position, the theme and the debug columns are saved.

![The main window in the light theme](../images/light-main.png)

## Options and settings of this page

| Control | Effect |
|---|---|
| Filter box | Narrows the grid as you type. |
| Row box | Checks the row for the next action. |
| **Debug Columns** | Shows more columns. |
| Comment field | Sets the administrative comment of the run. |
| Theme switch | Dark or light. |

A right-click on a row opens a menu with **Edit Application**, **Open Log Folder**, **Open Staged Folder**, **Open Network Share**, **Copy Latest Version** and **Export Check ConfigMgr Results...** (see [Check Latest and Check ConfigMgr](versions.md)). A Ctrl+click on a row opens the product page of the vendor, only when its address uses `https`. This guide did not capture the menu.

## Limits

- Long runs over many applications run in the background, with a progress overlay. You can pause, resume or cancel them. Cancel also stops the child processes of the run.
- Only one run is active at a time. A second start writes a line to the log and does nothing.
- When you close the window during a run, a **Close While Running** dialog asks first. The default answer is **No**. If you select **Yes**, the run stops, and a publish can stay incomplete.
- The window keeps the newest 4,000 lines of the log. The files on disk stay complete.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| The grid shows fewer applications than 317. | The product filter hides some. | Open **Options > Updates and CVEs > Product Filter**. |
| A row says `Package error`. | The Package phase failed. | View the log. See [Stage and Publish to ConfigMgr](stage-publish.md). |

## Links

- [Check Latest and Check ConfigMgr](versions.md)
- [Options dialog](options.md)
