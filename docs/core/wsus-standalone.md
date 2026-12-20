# Set Up a Standalone WSUS Server

This page shows how to use AppPackager with a WSUS server that has no Configuration Manager site.

## What it does

A standalone WSUS server gives updates to computers that point to it by policy. AppPackager publishes the vendor installers to it as locally published updates. The clients install them when the detection finds an older version of the application.

## When to use it

Use it when you update installed applications and you have no Configuration Manager site, or when you do not want to use it for this.

## Requirements

- A WSUS server (the role Windows Server Update Services). The lab check used Windows Server 2025 with the WID database, no upstream server, port 8530, and the content in `C:\WSUS`.
- On the computer that runs AppPackager: Windows PowerShell 5.1, and the WSUS console at the version of the server. On Windows 10 or 11 run `Add-WindowsCapability -Online -Name Rsat.WSUS.Tools~~~~0.0.1.0`. On Windows Server run `Install-WindowsFeature UpdateServices-UI`.
- An account in the WSUS Administrators group on the server.
- Network access from that computer to the API port (8530, or 8531 with SSL) and to the `UpdateServicesPackages` and `WSUSTemp` shares of the server.
- A patched server. Install the October 2025 WSUS security update or later (CVE-2025-59287) before you expose the ports.

## Steps

1. Select **Options**, **Connections**, **WSUS**. Type the server and the port. Select **Test Connection**. The result must show the role Administrator.
2. Set the signing certificate and make the server and the clients trust it. See [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md).
3. Point each client to the server. Set the policy **Specify intranet Microsoft update service location** to `http://server:8530` (or `https://server:8531`). In an environment with no Active Directory, use the local policy editor or the registry values `WUServer`, `WUStatusServer` and `UseWUServer`.
4. Check the applications in the grid and select **Publish to WSUS**. The server signs each update.
5. Select **WSUS Updates**. Select the update and a computer group, and select **Approve for Group**. You can set a deadline. See [WSUS Updates](wsus-updates.md).
6. Wait for the next scan of the clients. A client that has an older version of the application gets the update.

![The WSUS section](../images/options-wsus.png)

When the version of an application changes, publish again. The new update replaces the old one. Select **Expire Superseded** to expire the old versions. An expired update stays on the server with its package folder. Remove the expired update when WSUS permits it, then select **Clean Up Server** to delete the folders that no update owns.

## Options and settings of this page

| Setting | Effect |
|---|---|
| WSUS Server, Port, Use SSL | The API endpoint of the server. |
| Approve for Group | Approves each new update for this group at publish time. Leave it empty to approve later. |
| Decline earlier versions | Declines the earlier versions at publish time. |

## Limits

- The WSUS console does not list locally published updates. Use **WSUS Updates**.
- WSUS offers an update only to a computer that has an older version of the application. A computer without the application never gets it.
- WSUS cannot change the files or the install command of a published update. When you publish the same version again with a different stage, AppPackager stops and tells you to expire the update first.
- The lab check published, approved, revised, expired and removed updates on the server. It did not install an update on a client.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `Verification of file signature failed` | The publishing computer does not trust the certificate. | See [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md). |
| The window lists no update. | You are looking at the WSUS console. | Open **WSUS Updates** in AppPackager. |
| `this stage differs from it` | You published the same version again with other files, rules or commands. | Expire the update in **WSUS Updates**, then publish again. |
| The disk of the server fills. | Package folders of removed updates stay in `UpdateServicesPackages`. | Select **Clean Up Server**. |

## Links

- [Publish to Intune and Publish to WSUS](publish-intune-wsus.md)
- [WSUS Updates](wsus-updates.md)
- [WSUS Signing Certificate and Client Trust](wsus-signing-certificate.md)
