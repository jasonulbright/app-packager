# Capture the images again

One command regenerates every image of this guide.

## What it does

`tools\guide-capture\Invoke-GuideCapture.ps1` copies the tool to a lab computer, starts it in an interactive session of a lab account, walks the windows and dialogs with Windows UI Automation, takes the screenshots, copies the PNG files back to `docs\images` and removes its files from the lab computer. It replaces only the images that exist already. With `-AddNew` it also adds new images.

The command also takes the README images `main-dark.png`, `setup.png`, `workbench.png` and `drop-preview.png` from the same run, in the `screenshots` folder. The same run takes the README images `one-click-plan.png` and `wsus-updates.png` (`steps-plan-wsus.ps1`): the One Click plan of three tracked applications, and the WSUS Updates window of the server that you name with `-WsusServer`. The steps close both windows. They never select Run and change no update. Without `-WsusServer`, `wsus-updates.png` keeps its old image and the plan shows no WSUS destination.

## When to use it

Use it after a change that alters a window, and before a release.

## Requirements

- A lab computer with the Configuration Manager console, an SMS Provider that you can read, access to the vendor sites and to GitHub, and PowerShell remoting for an account.
- A script, outside the repository, that sets `$LabCredential`.
- Access from the lab computer to `api.github.com` and `github.com`. Every run installs the latest icon pack into its copy of the tool (`tools\guide-capture\install-iconpack.ps1`: it reads the latest release of `jasonulbright/app-packager-icons`, checks the SHA-256 and unpacks it into `Packagers\Icons`), so that every image shows the application icons as the users see them. The run stops when the pack cannot be installed. The switch `-OnlyGridIcons` is the only run that skips this step.
- A domain account that has an interactive session on the lab computer.
- For `wsus-updates.png`: a WSUS server that the lab computer can reach, and the WSUS administration API on the lab computer. Name the server with `-WsusServer` (port 8530, or `-WsusPort`).
- Lab data only. The capture reads the site and downloads one installer to a local folder of the lab computer. The File Share Root of the capture points to a server that does not exist (`fileserver.contoso.invalid`), so Publish to ConfigMgr stops at its share check. The capture never publishes to Intune or WSUS, never saves a Workbench profile and never starts a One Click run. The exception is the switch `-OnlySupersedence`: it publishes its two proof applications to the site through its own share.

## Steps

1. Run this command from the repository folder:

```powershell
.\tools\guide-capture\Invoke-GuideCapture.ps1 -CredentialScript C:\lab\credentials.local.ps1 -Target CLIENT01 -LogonUser contoso\labadmin -SmsProvider cm01.contoso.com -WsusServer cm01.contoso.com
```

2. Wait for the command to end. It takes about 12 minutes. It prints a warning for each step that failed and keeps the captured files for you to read.
3. Open every changed image and check it.
4. Run the documentation test: `Invoke-Pester .\Tests\Documentation.Tests.ps1`.

The Chrome CVE images (`cve-chrome-*.png` and `light-cve-chrome-*.png`) are not part of this run. Make them with the switch `-OnlyCveChrome`, and add `-AddNew` the first time. The run writes a packager history with Chrome 157.0.8103.40 on the site and 158.0.8127.37 as the latest version, checks only the Chrome row, and runs Check CVEs against the live NVD. It needs access to `services.nvd.nist.gov`. Allow `-Minutes 45`. Open the images and check that the CVE window shows a CVE with CVSS 9.6 and the status `Fixed`. If NVD no longer lists such a CVE for these versions, the step stops with an error.

The switch `-OnlyPlanAndWsus` is a short run that takes only `one-click-plan.png` and `wsus-updates.png`.

The switch `-OnlyGridIcons` runs a short window proof of the grid icons instead of the guide capture: the icon column in both themes, the placeholder, and an icon pack update while the grid is open. It needs access to GitHub for the icon pack download. Add `-ProofFolder <folder>` to keep the screenshots and the log. It changes no guide image.

The switch `-OnlyAppGrid` runs the window proof of the grid of all applications in Options (Applications, All Applications) with real mouse input: the mouse presses the check box of a row, a combo box and its item, and the bulk buttons, then OK, a read of the preferences file and a second Options window in the light theme. It makes the guide images `options-all-applications.png`, `options-all-applications-columns.png`, `options-all-applications-profile.png`, `options-all-applications-requirements.png`, `options-all-applications-detection-workbench.png` and `light-options-all-applications.png` and the README images `screenshots\options-applications-dark.png` and `screenshots\options-applications-light.png`. The Options window is set to 1400 by 1040 for it, so that the whole grid shows. The default run includes these steps, so the switch is for a short run of the grid alone.

The switch `-OnlySupersedence` runs the window proof of the supersedence confirmation: three Package runs of two proof applications (Yes with Remember this answer, Skip, and No in the light theme), the Options page with the setting by application, and the check that the sidebar has no Apply Supersedence, Rewrite Old Versions or Restore Old Versions button. It makes the images `supersedence-confirm.png` and `light-supersedence-confirm.png`. It needs two ConfigMgr applications of each proof title at version 1.0.0 and the share `\cm01.contoso.com\Q92Proof$`, which you make before the run and remove after it. Add `-ProofFolder <folder>` to keep the screens and the logs.

A second run does the missing-console test on a copy of the tool whose console detection reports `not found`. The command removes the saved settings of the lab account and the staging folder `C:\guide\app-packager\dl` before and after each run, so that an earlier stage cannot be reused.

## Limits

- The capture needs an interactive session on the lab computer. A locked session breaks it.
- One capture runs at a time on a lab computer. The command takes the lock file `C:\guide\capture.lock`, with the text `owner|pid|start`, and waits while another capture holds it (`-LockWaitMinutes`, 90 by default). It never renames or removes the lock of another owner. The command works in its own folder `C:\guide\app-packager`, removes only its own files and the lock, and never removes `C:\guide`.
- The images show the data of the lab site, except the Chrome CVE images.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| `window not found` | The window did not open in time. | Run again. |
| `Another capture holds C:\guide\capture.lock` | Another capture runs, or a run ended without its cleanup. | Open the file. Its text names the owner and the process id on the computer that started the run. Remove the file only when you know that the run ended. |
| The command cannot delete a log of the lab copy. | A packager of an earlier run still runs. | The command ends it at the next start. Run again. |

## Links

- [Index](../index.md)
