# Publish to Intune and Publish to WSUS

These two buttons send the checked applications to Intune or to a WSUS server. Neither needs the Configuration Manager console, a site or a file share.

## What it does

**Publish to Intune** stages each checked application, builds its `.intunewin` file and publishes it as a Win32 app through Microsoft Graph. **Publish to WSUS** stages each checked application and publishes its installer to WSUS as a locally published update. **WSUS Updates** lists the published updates and manages them: approve (with a deadline), approve for removal, decline, expire, remove, revise the title, clean up the server and export a list.

## When to use it

Use Publish to Intune to make the application available to Intune devices. Use Publish to WSUS to update an application that is already installed on computers that take their updates from WSUS.

## Requirements

- Intune: an Entra app registration with the permission `DeviceManagementApps.ReadWrite.All`. The cloud environment (`Commercial`, `USGov` for GCC High or `USGovDoD` for DoD), the tenant ID, the client ID and the client secret go in **Options**.
- WSUS: the WSUS console at the version of the server, an account in the WSUS Administrators group, network access to the API port of the server (8530, or 8531 with SSL), and a signing certificate that the computer and the clients trust.
- The system is turned on under **Systems in Use**, in Setup or in Options.

The WSUS part of this page was checked on 2026-12-19 on a standalone WSUS server (Windows Server 2025, WID database, port 8530). The check published, approved with a deadline, revised, expired, removed and cleaned up updates, and approved an MSI update for removal. WSUS refused to approve an EXE update for removal. The check did not install an update on a client. The Intune part of this page was not checked on a live tenant. It comes from the README and the code.

## Steps

### Turn the systems on

1. Select **Options**.
2. Under **Connections**, on **Systems in Use**, select **Intune**, **WSUS** or both.
3. For Intune, open **Intune**, choose **Cloud** (`Commercial (Global / GCC)`, `US Government (GCC High)` or `US Government (DoD)`), and type the tenant ID, the client ID and the client secret. For WSUS, open **WSUS** and type the server. **Test Connection** checks each system.

![The WSUS section](../images/options-wsus.png)

A button of a system that is not ready stays disabled. Its tooltip says what is missing.

### Publish to Intune

1. Check the rows and select **Publish to Intune**.
2. The tool stages each application, builds the `.intunewin` file, and creates the Win32 app in Intune. The app is created without an assignment.

### Publish to WSUS

1. Check the rows and select **Publish to WSUS**.
2. The tool checks the manifest, verifies the payload against the hashes that Stage recorded, builds the update, maps the detection to applicability rules and publishes the update.
3. A row that WSUS cannot carry shows **WSUS: not supported**, and the log names the reason.

WSUS offers an update only to a computer where the detection finds the application with an older version. A computer without the application never gets the update. Use a Configuration Manager or Intune deployment for a first installation.

### Manage the WSUS updates

Select **WSUS Updates**. The window lists the updates that AppPackager published, with the revision and the approvals. You can **Approve for Group** (with a UTC deadline), **Approve for Removal**, **Decline**, **Expire** and **Remove** the selected updates. **Expire Superseded** does not use the selection: it expires every listed update that a newer version replaces. **Edit Title and Description** revises one update. **Clean Up Server** deletes the package folders that no update owns. **Export CSV** saves the list. **Expire** and **Remove** cannot be undone. See [WSUS Updates](wsus-updates.md).

## Options and settings of this page

| Setting | Effect |
|---|---|
| WSUS server, Port, Use SSL | The API endpoint of the server. |
| Classification | The WSUS classification of every published update. |
| Approve for Group | Approves each new update for this group. |
| Decline earlier versions | Declines the earlier versions of the same application. |
| Signing Certificate buttons | **Create Self-Signed**, **Import PFX** and **Export Certificate** manage the WSUS signing certificate. |

## Limits

- Intune publishing uses Microsoft Graph v1.0. The Graph property for the maximum run time does not exist, so the tool records it in the manifest only.
- A payload larger than 2047 MB, a per-user or interactive install, an MSIX or Office Deployment Tool package, a variant set and a custom install script are not supported for WSUS.
- A patched WSUS server is needed before you expose its ports. See the Microsoft security guidance for CVE-2025-59287.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| The publish button is disabled. | The system is not in use, or a setting is missing. | Hover over the button. Set the value in Options. |
| A row shows `WSUS: not supported`. | The application cannot be carried by WSUS. | View the reason in the log. Use ConfigMgr or Intune. |
| A row shows `Published, warning`. | The approval or the decline failed after the publish. | View the log. Approve in **WSUS Updates**. |
| The publish stops with `this stage differs from it`. | The same version is on the server with other files, rules or commands. WSUS cannot change a published update. | Expire the update in **WSUS Updates**, then publish again. |

## Links

- [WSUS Updates](wsus-updates.md)
- [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md)
- [Set Up a Standalone WSUS Server](wsus-standalone.md)
- [Options dialog](options.md)
- [Network](../reference/network.md)
