# Network

This page lists every outbound call of AppPackager.

## What it does

AppPackager has no service and no backend. Every call comes from one of the places in the table.

## When to use it

Use it to open the firewall for the tool, or to check the traffic.

## Requirements

| Who sends the call | What it sends | When |
|---|---|---|
| A packager script | A version lookup, then the installer download, with `curl.exe` against the vendor site. 96 packagers read `https://api.github.com/repos/<owner>/<repo>/releases/latest`. | Check Latest, One Click, Stage. |
| The GitHub token logic | The bearer token from the token saved in Options, `APP_PACKAGER_GITHUB_TOKEN`, `GITHUB_TOKEN`, `GH_TOKEN` or `gh auth token`. Without a token, the calls are anonymous: 60 for each hour and address. | Every GitHub call. |
| `start-apppackager.ps1` | The update check `https://api.github.com/repos/jasonulbright/app-packager/releases/latest`, once in 24 hours at the start. The icon pack and Content Prep downloads from Options. The `rate_limit` probe of the GitHub row. | At the start, and from Options. |
| Check CVEs | One NVD read for each product of the checked applications (`services.nvd.nist.gov`; one call for each 2000 records, kept for six hours), EPSS from `api.first.org`, the CISA KEV catalog once a day (`www.cisa.gov`), and Shodan CVEDB (`cvedb.shodan.io`) when NVD fails. Open the firewall for all four names. | Check CVEs, CVE Report. |
| Check ConfigMgr, Publish to ConfigMgr | The console module to the SMS Provider, the file share. | Those actions. |
| Discover Unmanaged Software | The selected source: one SQL connection to the site database with the [site database account](../core/discover.md#site-database-account) and read-only intent, or HTTPS GET requests to `https://<SMS Provider>/AdminService/wmi/` with the signed-in Windows account and strict Windows certificate validation. | Discover. |
| Publish to Intune, Convert with publishing | Entra ID and Microsoft Graph for the selected **Cloud**: Commercial (`login.microsoftonline.com`, `graph.microsoft.com`), GCC High (`login.microsoftonline.us`, `graph.microsoft.us`), or DoD (`login.microsoftonline.us`, `dod-graph.microsoft.us`), plus the cloud-specific Azure Storage SAS upload URI returned by Graph. `IntuneWinAppUtil.exe` is downloaded once from the Microsoft GitHub repository and its signature is checked. | Those actions. |
| Publish to WSUS | The WSUS API port of the server. | Publish to WSUS, WSUS Updates. |

Editing a profile in the Application Workbench sends nothing. The Stage and Publish buttons of the Workbench make the same calls as the main window.

## Steps

### See what one packager sends

Run the same command that the window runs:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File Packagers\package-notepadplusplus.ps1 -SiteCode XXX -GetLatestVersionOnly
```

## Options and settings of this page

None.

## Limits

- Behind a proxy that inspects TLS, `curl.exe` trusts the Windows certificate store. A failure names the URL and the HTTP status.
- The download functions pass only `https` addresses to `curl.exe`. A TLS or certificate error does not fall back to another download method.
- `curl.exe` gets tokens and API keys on standard input, not on the command line.
- A failed update check is logged and ignored. It never blocks the start.

## Troubleshooting

| Message or symptom | Cause | Fix |
|---|---|---|
| Check Latest fails for GitHub applications. | The anonymous GitHub limit is used up. | Set `GITHUB_TOKEN`, or run `gh auth login`. |
| A download fails. | The vendor site is blocked. | Open the URL in the log. |

## Links

- [Permissions](permissions.md)
- [Command line](command-line.md)
