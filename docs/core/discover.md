# Discover Unmanaged Software

Discover Unmanaged Software finds applications that clients already run and that the site does not manage.

## What it does

It reads the site database, and compares the hardware inventory of Add/Remove Programs with the packagers that the product filter hides. It offers the packagers that match as candidates.

A hidden packager is a candidate when all of these are true:

- Hardware inventory shows the application on at least one client.
- The site has no application for the packager's ConfigMgr name.
- The packager is not on the list of applications that are not offered.
- The packager has an `ArpName` that is not `none`.

## Discover All Supported Software

**Discover All Supported Software** sits under **Discover Unmanaged Software**. It reads the same site database with the same query and connection settings. It changes only the filter: it lists every packager that matches the hardware inventory, whether or not the packager is hidden, was dismissed, or already has a ConfigMgr application. The window adds the columns **In Grid** and **In ConfigMgr**. The status line reads `Discovered N supported apps installed on devices, with or without a ConfigMgr application.` **Don't ask again for selected** does not show in this window.

## When to use it

Use it to find out which packagers are worth turning on for your site.

## Requirements

- A domain account on a domain-joined computer. Discover uses Windows authentication only.
- The right `db_datareader` on the site database `CM_<site code>`.
- The hardware inventory classes Add/Remove Programs and Add/Remove Programs (64) in the client settings. Without them the result says `no inventory data`.
- A site code, or both the **SQL server** and the **Database name** in Options, Connections, ConfigMgr.

## Steps

1. Select **Discover Unmanaged Software**. The tool reads the site database. A progress overlay shows. **Cancel** stops the scan.

![The window while Discover runs](../images/discover-running.png)

2. Wait for the end. When the tool finds candidates, a window shows `Discovered N apps. Enable console view?` with the application, the vendor and the inventory name. Choose a button:
   - **Enable Selected** enables the checked applications and checks their rows when the grid shows them.
   - **Enable All** enables every application of the list and checks their rows when the grid shows them. An active grid search can hide a row, and a hidden row gets no check mark.
   - **Not Now** closes the window. The next discovery offers the applications again.
   - **Don't ask again for selected** hides the checked applications from later discoveries.
3. When there are no candidates, no window opens. The status line shows the result of the inventory.

![The window after Discover](../images/discover-done.png)

## Options and settings of this page

| Setting | Effect |
|---|---|
| SQL server, SQL instance, SQL port, Database name (Options > Connections > ConfigMgr) | The SQL Server of the site database. Discover connects to `server\instance,port`. An empty field uses the value of the site definition, and an empty database name uses `CM_` and the site code. A name `server\instance,port` in the SQL server field shows split into the three fields. |
| Not offered by Discover (Options > Updates and CVEs > Product Filter) | Shows how many applications Discover leaves out. **Clear List** empties it. |

## Limits

- The views of the database bypass the role-based administration of the console. Give `db_datareader` only to accounts that may read the inventory of all devices.
- Discover reads distinct software titles and application names. It reads no client name and no device count, and it writes nothing.
- A scan stops after 600 seconds.
- A per-user install is not in the machine-wide inventory.
- Some packagers share one Add/Remove Programs name with a sibling, for example Citrix Workspace Current Release and LTSR. Discover offers the owner of each group.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `Windows authentication to SQL Server <server> failed.` | The computer is not in the domain, or the SQL service principal name is wrong. | Run as a domain account on a domain-joined computer. |
| The status says `no inventory data`. | The client settings do not collect Add/Remove Programs. | Turn on the inventory classes. |

## Links

- [Options dialog](options.md)
- [Main window](main-window.md)
