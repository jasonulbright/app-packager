# WSUS Signing Certificate and Client Trust

This page shows how to set the WSUS signing certificate and how to make the server and the clients trust it.

## What it does

WSUS signs every update that AppPackager publishes. A client installs the update only when it trusts the certificate that signed it. The setup has three parts: the certificate on the server, the trust on the server and on the publishing computer, and the trust and the policy on each client.

## When to use it

Use it one time for each WSUS server, before the first **Publish to WSUS**. Use it again when the certificate expires or you replace it.

## Requirements

- An account in the WSUS Administrators group on the server.
- A certificate with Code Signing usage (`1.3.6.1.5.5.7.3.3`), RSA 2048 bits or more, and an exportable private key. AppPackager refuses a smaller key.
- Local administrator rights on the server, on the publishing computer and on each client, to write the certificate stores.

## Steps

### Set the certificate on the server

1. Select **Options**.
2. Under **Connections**, open **WSUS**. Type the server and select **Test Connection**.
3. Select **Create Self-Signed** or **Import PFX**.
   - **Import PFX** reads a PFX file that holds the private key and sends it to the server. AppPackager does this only on a secure connection, for example SSL.
   - **Create Self-Signed** asks the server to create the certificate. WSUS does this only when `HKLM\SOFTWARE\Microsoft\Update Services\Server\Setup\EnableSelfSignedCertificates` is 1 (DWORD). Microsoft treats this path as deprecated. Use a certificate from your PKI in production.
4. Select **Test Connection** again. The result shows the certificate.

![The WSUS section](../images/options-wsus.png)

A key that is on a smart card, a hardware token, an HSM or a cloud signing service cannot be used.

### Export the public certificate

1. Select **Export Certificate**.
2. Save the `.cer` file. It holds the public key only.

### Trust the certificate on the server and on the publishing computer

Run the commands elevated on the WSUS server. Run them on the publishing computer too, when it is not the server. Without this trust, publishing fails with "Verification of file signature failed".

```powershell
Import-Certificate -FilePath .\wsus-signing.cer -CertStoreLocation Cert:\LocalMachine\TrustedPublisher
Import-Certificate -FilePath .\wsus-signing.cer -CertStoreLocation Cert:\LocalMachine\Root   # self-signed only
```

### Trust the certificate on each client

Do the same on each client. Use Group Policy for many clients: Computer Configuration, Policies, Windows Settings, Security Settings, Public Key Policies. Put the certificate in **Trusted Publishers**. When the certificate is self-signed, also put it in **Trusted Root Certification Authorities**.

### Set the client policy

Each client needs the policy **Allow signed updates from an intranet Microsoft update service location**. It is in Computer Configuration, Administrative Templates, Windows Components, Windows Update. The registry value is `AcceptTrustedPublisherCerts` = 1 (DWORD) under `HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate`.

The client also needs the policy **Specify intranet Microsoft update service location**, so that it takes updates from your WSUS server.

## Options and settings of this page

| Setting | Effect |
|---|---|
| Create Self-Signed | The server creates the certificate. |
| Import PFX | Sends a PFX file with its private key to the server. |
| Export Certificate | Saves the public certificate as a `.cer` file. |
| Test Connection | Shows the server version, your role, the connection type and the certificate. |

## Limits

- One certificate can sign both scripts and WSUS updates when it meets both tables of requirements. A separate certificate for WSUS is safer. **Import PFX** puts the private key on the WSUS server, and every WSUS administrator can then publish content that clients run as SYSTEM.
- When Configuration Manager manages the certificate for third-party updates, keep it in charge. A certificate that you set from AppPackager replaces it.
- Updates that you import from the Microsoft Update Catalog need no certificate from you. Microsoft signs them.
- Lab check, 2026-12-19: a standalone WSUS server (Windows Server 2025, WID database, port 8530) took a self-signed code signing certificate with RSA 2048 through the module, signed the published updates, and accepted them after the certificate was in **Trusted Publishers** and **Trusted Root Certification Authorities** on the server. This check did not install an update on a client.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `Verification of file signature failed` | The publishing computer does not trust the certificate. | Import the `.cer` file into **Trusted Publishers**, and into **Trusted Root Certification Authorities** when it is self-signed. |
| Error `0x80096004` on a client | The key is smaller than 1024 bits. | Use RSA 2048 bits or more. |
| The client scans but does not install the update. | The client does not trust the certificate, or the policy is missing. | Do the client trust steps and set `AcceptTrustedPublisherCerts`. |
| **Import PFX** is refused. | The connection is not secure. | Use SSL (port 8531), or create the certificate on the server. |

## Links

- [Publish to Intune and Publish to WSUS](publish-intune-wsus.md)
- [WSUS Updates](wsus-updates.md)
- [Set Up a Standalone WSUS Server](wsus-standalone.md)
