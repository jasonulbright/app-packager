# WSUS Updates

This page shows how to manage the updates that AppPackager published to WSUS, from the first approval to the removal.

## What it does

The WSUS console never shows a locally published update. The **WSUS Updates** window is the place where you see and manage them. It lists each update with its revision, its approvals and its state. You can approve, approve for removal, decline, expire, remove, revise and export. It also cleans the server of what the updates leave behind.

## When to use it

Use it after **Publish to WSUS**, to approve an update. Use it again to expire the old versions, to remove updates that you do not need, and to clean the server.

## Requirements

- An account in the WSUS Administrators group.
- A WSUS server in **Options**, **Connections**, **WSUS**.

## Steps

### Open the window

Select **WSUS Updates** in the sidebar. The window lists the updates that AppPackager published. Select **Show Updates from Other Publishers** to list every locally published update.

### Approve an update

1. Select one or more rows.
2. Type or choose the computer group.
3. Optional: type a deadline in UTC, for example `2027-01-15 08:00`.
4. Select **Approve for Group**.

The **Approved For** column shows the group and the deadline. A date in the past means as soon as the client next checks in. With no deadline, the clients install the update at their own time. One approval exists for each group, so a new approval replaces the old one.

### Approve an update for removal

Select **Approve for Removal**. WSUS accepts this only for an update that supports removal. In the lab, an MSI update supported removal and WSUS accepted the approval. An update that runs an EXE installer did not support removal, and WSUS refused it with "Can not create an uninstall deployment to an update that does not support uninstall". The reason is that the update carries only an install command. AppPackager checks this first and tells you in the result. To remove EXE software, use Configuration Manager, Intune or a script.

### Expire an update

Select **Expire**. Expiry is permanent. The update is declined at the same time, it gets a new revision, and it cannot be approved for install again. A second expiry of the same update is refused.

To expire all old versions together, select **Expire Superseded**. The button expires each listed update that a newer version replaces and that is not expired.

### Decline an update

Select **Decline**. No client gets the update. You can approve it again later.

### Remove an update

Select **Remove**. This declines the update, deletes it from the WSUS database and deletes its package folder on the server. It cannot be undone. Computers that installed the update keep the software. WSUS refuses to remove an update that another update still references. When the folder cannot be deleted, the result says so and the update stays removed. Select **Clean Up Server** later.

### Change the title or the description

1. Select one update.
2. Select **Edit Title and Description**.
3. Change the text and select **Revise**.

WSUS keeps the approvals and raises the revision number. In the lab, a revision went from 1 to 2 and the approval and its deadline stayed. The files, the rules and the install command of a published update cannot change. For that, publish a new version. The identity line of the description stays on the update. AppPackager needs it to find its updates. An expired update cannot be revised.

### Clean up the server

Select **Clean Up Server**. The tool does two things.

1. It runs the WSUS cleanup with **Delete unneeded local published content files** and **Decline expired updates**.
2. It deletes each package folder in the `UpdateServicesPackages` share that no update owns. This includes the older folders that are named with the title and the package ID. A folder that changed in the last 10 minutes stays, because a publish can be running.

In the lab, the WSUS cleanup with these two options did not delete the folders of removed updates, and it did not decline any update. Only the step of AppPackager removed them. A folder that another process holds open is tried three times and then reported. Close the process and run **Clean Up Server** again.

### Export the list

Select **Export CSV**. The file has one line for each listed update, with the revision and the approvals.

## Options and settings of this page

| Button | Effect |
|---|---|
| Approve for Group | Approves for install, with an optional UTC deadline. |
| Approve for Removal | Approves for removal. Works for an update that supports removal. |
| Decline | Declines the update. |
| Expire | Expires the update for good. |
| Remove | Declines, deletes the update and its package folder. |
| Expire Superseded | Expires every superseded update that is not expired. |
| Edit Title and Description | Revises the text of one update. |
| Clean Up Server | Runs the WSUS cleanup and deletes orphan package folders. |
| Export CSV | Saves the list. |

The same actions, except Edit Title and Description, run from the command line. See [Command line](../reference/command-line.md).

## Limits

- An EXE update cannot be approved for removal. A locally published EXE update has no uninstall command.
- The lab check did not test a removal on a client.
- A revision changes the title and the description only.
- The WSUS console does not show these updates. Use this window.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `The update does not support removal` | The update runs an EXE installer. | Remove the software with Configuration Manager, Intune or a script. |
| `still referenced by at least another update` | Another update replaces or references this one. | Expire this update, or remove the other update first. |
| `Cannot revise or expire a package that has already been expired` | The update is already expired. | None. The update is final. |
| `package folder on the server was not deleted` | A process holds a file in the folder, or you have no right. | Close the process, then select **Clean Up Server**. |
| An approved update does not reach a client. | The client does not trust the certificate, or the detection does not find an older version. | See [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md). |

## Links

- [Publish to Intune and Publish to WSUS](publish-intune-wsus.md)
- [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md)
- [Set Up a Standalone WSUS Server](wsus-standalone.md)
