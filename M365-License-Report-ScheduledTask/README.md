# M365 License Report – Scheduled Task (local)

**[⬇ Download M365-License-Report-ScheduledTask.zip](https://github.com/PascalDonath/PowerShell-Toolbox/releases/latest/download/M365-License-Report-ScheduledTask.zip)** – extract, then run `Install-M365LicenseReportGui.ps1` (wizard) or `Install-M365LicenseReport.ps1` (console). Details: [Option A](#option-a--setup-wizard-recommended), [Option B](#option-b--console-installer).

Monitors Microsoft 365 license availability and posts Adaptive Cards to a Microsoft Teams channel. Runs **locally** as a scheduled task on a Windows host – no Azure subscription needed.

> **No server to run it on?** The [Azure Automation variant](../M365-License-Report-AzureAutomation/) sends the same Teams cards from a runbook with a managed identity: no certificate, no secret, no host to patch.

- **Shortage alert** – sent once per SKU as soon as available units drop to or below a threshold. Re-armed automatically when the SKU recovers.
- **Problem cards** – if the license check fails (certificate expired or missing, app registration deleted, consent removed, Graph or network errors), a card with the error and what to do is posted once per day, and a *working again* card when it recovers. 30 days before the certificate expires a reminder is posted once per week.
- **Heartbeat** – problems that stop the task before it can post (service account locked or password expired, webhook revoked, host offline) cannot be reported by the task itself. If the scheduled report does not arrive, check the task.
- **Scheduled report** – full license table on the configured weekday(s) at or after the configured hour, priority licenses on top.
- **App-only auth** against Microsoft Graph with a certificate. No client secret, no user account, least privilege (`Organization.Read.All`).
- **No secrets in files** – the webhook URL lives in the service account's SecretManagement vault.
- **Three ways to set it up** – graphical wizard, console installer for Server Core, or fully manual. Both installers create certificate, app registration, admin consent, config and scheduled task in one run.
- Windows PowerShell 5.1 and PowerShell 7+. The wizard prefers PowerShell 7 when it is installed for all users, since Microsoft deprecated Windows PowerShell 5.1 in 2026.

| Scheduled report | Shortage alert |
|---|---|
| ![Scheduled license report in Teams](docs/teams-report.png) | ![License shortage alert in Teams](docs/teams-alert.png) |
| All monitored licenses in your order, sent on the configured days. Licenses at or below their threshold are highlighted. | Sent once as soon as a license reaches its threshold. Re-armed automatically when the license recovers, so there is no alert spam. |

## How it works

```
Scheduled Task (every 15 min, service account)
        │
        ▼
Invoke-M365LicenseReport.ps1 ──► Microsoft Graph  GET /subscribedSkus   (app-only, certificate)
        │
        ├─ compare available units with thresholds (config.json)
        ├─ remember alerted SKUs / last report date (state.json)
        ▼
Teams Workflows webhook (URL from SecretStore) ──► Adaptive Card in channel
```

Available units = `prepaidUnits.enabled - consumedUnits`, matching the Microsoft 365 admin center.

## Repository content

| File | Purpose |
|---|---|
| `Invoke-M365LicenseReport.ps1` | The monitor. Runs standalone, no installer required |
| `Install-M365LicenseReportGui.ps1` | Graphical setup wizard (WPF): install, change licenses, uninstall |
| `Install-M365LicenseReport.ps1` | Console installer: install, `-Reconfigure`, `-Uninstall` |
| `M365LicenseReport.Setup.psm1` | Shared setup logic of both installers (no UI, unit tested) |
| `Set-M365LicenseReportSecret.ps1` | Stores/rotates the webhook URL in the run-as account's vault |
| `config.example.json` | Template for a manual setup |
| `tests/` | Pester tests (run in CI on Windows PowerShell 5.1 and PowerShell 7) |

## Prerequisites for both installers

- Windows host that runs 24/7 (domain join not required)
- Entra roles: **Application Administrator + Privileged Role Administrator**, or Global Administrator (an application permission needs admin consent)
- A service account – or let the installer create a local one. The installer grants it **Log on as a batch job**
- A Teams channel webhook: channel → **⋯ → Workflows → "Send webhook alerts to a channel"** → copy the URL (see [notes on the webhook](#webhook-notes))
- Missing modules (`Microsoft.Graph.Authentication`, `SecretManagement`, `SecretStore`) are detected and installed on request

Use the [ZIP from the latest release](https://github.com/PascalDonath/PowerShell-Toolbox/releases/latest/download/M365-License-Report-ScheduledTask.zip) or clone the repository:

```powershell
git clone https://github.com/PascalDonath/PowerShell-Toolbox.git
cd .\PowerShell-Toolbox\M365-License-Report-ScheduledTask
```

> **Downloaded as ZIP?** Windows marks every extracted file as "from the internet" and PowerShell asks before running each one. Unblock the ZIP *before* extracting (right-click → Properties → **Unblock**) or run `Get-ChildItem -Recurse | Unblock-File` in the extracted folder. The installers also unblock their own sibling files after the first prompt. A `git clone` is not affected.

## Option A – Setup wizard (recommended)

```powershell
.\Install-M365LicenseReportGui.ps1
```

Restarts itself elevated if needed. Seven pages: start and prerequisite check → admin sign-in → license table (tick licenses, edit names and thresholds, drag rows to set the report order) → alerts, report days, hour and check interval → app registration name, service account (existing or new local) and webhook → summary → live progress with DryRun and *Send test report*. Nothing is changed before the summary. Run it again to change licenses, renew the certificate or uninstall.

All long-running steps run in a background runspace, so the window stays responsive.

| Start and prerequisite check | Admin sign-in |
|---|---|
| ![Setup wizard: start page with prerequisite check](docs/wizard-welcome.png) | ![Setup wizard: signed in, licenses loaded](docs/wizard-signin.png) |
| Choose install, change or uninstall. Missing modules are detected and installed with one click. | One browser sign-in. The wizard reads the tenant's licenses and reuses an app registration from an earlier installation instead of creating a new one. |
| ![Setup wizard: license selection](docs/wizard-licenses.png) | ![Setup wizard: alerts and report schedule](docs/wizard-schedule.png) |
| Tick licenses, rename them, set thresholds and drag rows into report order. Free licenses are suggested as report only. | Shortage alerts, report days and hour, and how often the task checks (presets from 5 minutes to 24 hours, or *Custom (minutes)* up to 31 days). With alerts off the task only runs at the report times. |
| ![Setup wizard: app name, service account and webhook](docs/wizard-account.png) | ![Setup wizard: summary before anything is changed](docs/wizard-summary.png) |
| App registration name for your naming convention, an existing or new service account, and the webhook URL (hidden, stored encrypted). | Everything at a glance before anything is changed. |

**Accessibility:** a **High contrast** switch in the sidebar changes all colors instantly; it is on automatically when Windows high contrast is active and then uses your Windows contrast colors. Text and controls meet WCAG 2.2 contrast, every control is reachable by keyboard with a visible focus outline, rows can be reordered with **Alt+Up / Alt+Down**, status changes are announced to screen readers, and animations are skipped when Windows animations are turned off.

<img src="docs/wizard-high-contrast.png" alt="Setup wizard in high contrast mode" width="640">

## Option B – Console installer

For Server Core, remote sessions and automation. Same steps and result as the wizard.

![Console installer: summary, reused certificate and app registration, test run](docs/console-install.png)

```powershell
.\Install-M365LicenseReport.ps1 -TenantId 'contoso.onmicrosoft.com'
```

The installer

1. checks admin rights and the modules for the task engine (`-Engine powershell` or `pwsh`)
2. asks whether a service account exists; if not, creates a local one (password never expires, user cannot change it). Domain accounts must exist beforehand. Grants the account **Log on as a batch job** (on domain-joined hosts a GPO may overwrite local user rights)
3. signs you in to Graph (delegated: `Application.ReadWrite.All`, `AppRoleAssignment.ReadWrite.All`, `Organization.Read.All`) and lists the tenant's SKUs with product names
4. asks which licenses to monitor, display name and alert threshold per license (suggestion: 5 % of purchased units), the priority order and the report schedule (`Mo,Do`, `Monday,Thursday` or `1,4`)
5. shows a summary and asks for confirmation before changing anything
6. reuses a valid certificate from an earlier installation (default, at least 30 days left) or creates a self-signed one in `LocalMachine\My` with a **non-exportable** key (`-NewCertificate` forces a new one), and grants the service account read access to the key
7. creates the app registration with the certificate, the service principal and grants admin consent for `Organization.Read.All`; you are set as owner. If an app registration with that name from an earlier installation exists, it is reused: same client ID, the new certificate replaces the old one, consent is checked. An app with that name not created by the installer is never changed; you choose another name
8. copies the scripts to `C:\Scripts\M365LicenseReport`, writes `config.json`, restricts NTFS permissions (admins/SYSTEM full, service account read; data folder modify)
9. stores the webhook URL in the **service account's** SecretStore via a short-lived scheduled task (same logon type as the real task, so this also validates the account)
10. registers the scheduled task and optionally runs a DryRun and a real test report as the service account

All defaults (paths, names, interval, certificate lifetime, vault) are parameters at the top of the script.

| Mode | Command |
|---|---|
| Change licenses, thresholds, priority or schedule | `.\Install-M365LicenseReport.ps1 -Reconfigure` |
| Use Out-GridView for the license selection | add `-UseGridView` |
| Renew the certificate (new key pair, same app registration, verified by a task run) | `.\Install-M365LicenseReport.ps1 -RenewCertificate` |
| Remove task, app registration, certificate and folders. A local account the installer created is deleted with its profile; any other account only loses **Log on as a batch job** | `.\Install-M365LicenseReport.ps1 -Uninstall` |
| Rotate the webhook URL | `runas /user:CONTOSO\svc-licreport powershell.exe`, then `C:\Scripts\M365LicenseReport\Set-M365LicenseReportSecret.ps1` |

> The webhook URL is written to an ACL-protected temp file (admins, SYSTEM, service account) for the few seconds the helper task needs, then deleted.

## Option C – Manual setup

Use this if you want to understand every step or cannot run the installer.

```powershell
$InstallPath    = 'C:\Scripts\M365LicenseReport'
$ServiceAccount = 'CONTOSO\svc-licreport'
$CertSubject    = 'CN=M365LicenseReport'
```

### 1. Modules and files

```powershell
Install-Module Microsoft.Graph.Authentication -Scope AllUsers
Install-Module Microsoft.PowerShell.SecretManagement, Microsoft.PowerShell.SecretStore -Scope AllUsers

Get-ChildItem $InstallPath -Recurse | Unblock-File
Copy-Item "$InstallPath\config.example.json" "$InstallPath\config.json"
```

### 2. Certificate

Run as administrator on the task host:

```powershell
$cert = New-SelfSignedCertificate -Subject $CertSubject -CertStoreLocation 'Cert:\LocalMachine\My' `
    -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -KeyUsage DigitalSignature `
    -KeyExportPolicy NonExportable -Provider 'Microsoft Software Key Storage Provider' `
    -NotAfter (Get-Date).AddYears(2)

Export-Certificate -Cert $cert -FilePath "$env:USERPROFILE\Desktop\M365LicenseReport.cer" | Out-Null

# Service account needs read access to the private key
$rsa     = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
$keyPath = Join-Path $env:ProgramData "Microsoft\Crypto\Keys\$($rsa.Key.UniqueName)"
icacls $keyPath /grant "${ServiceAccount}:R"

$cert.Thumbprint   # -> config.json: CertificateThumbprint
```

### 3. App registration

[Microsoft Entra admin center](https://entra.microsoft.com) → **App registrations → New registration** (single tenant, no redirect URI)

1. Note **Application (client) ID** and **Directory (tenant) ID** → `ClientId`, `TenantId`
2. **Certificates & secrets → Certificates → Upload** `M365LicenseReport.cer`, then delete the file
3. **API permissions → Microsoft Graph → Application permissions → `Organization.Read.All`**, remove `User.Read`
4. **Grant admin consent**

`Organization.Read.All` is the least privileged application permission for `GET /v1.0/subscribedSkus`.

### 4. Right "Log on as a batch job"

The scheduled task runs whether anyone is logged on or not. Windows only allows that for accounts with the user right **Log on as a batch job** – local accounts do not have it by default, and the task fails silently (Task Scheduler event 101, error `2147943785`).

`secpol.msc` → Local Policies → User Rights Assignment → **Log on as a batch job** → add the service account. On domain-joined hosts, check whether a GPO manages this right and add the account there.

### 5. Webhook URL in the service account's vault

```powershell
runas /user:CONTOSO\svc-licreport powershell.exe
# in the new window:
C:\Scripts\M365LicenseReport\Set-M365LicenseReportSecret.ps1
```

`config.json`: `"Webhook": { "SecretName": "M365LicenseReport-Webhook", "Vault": "LicReportVault", "Url": "" }`

Any SecretManagement vault (Azure Key Vault, Bitwarden, KeePass, …) works the same way. Fallback: plain URL in `Webhook.Url` (logs a warning on every run, restrict NTFS permissions on `config.json`).

### 6. Licenses

Keys under `Licenses` are **SKU part numbers**:

```powershell
Connect-MgGraph -Scopes Organization.Read.All
Invoke-MgGraphRequest GET 'v1.0/subscribedSkus' -OutputType PSObject |
    Select-Object -ExpandProperty value | Sort-Object skuPartNumber |
    Select-Object skuPartNumber, consumedUnits, @{ n = 'enabled'; e = { $_.prepaidUnits.enabled } }
```

Friendly names: [Product names and service plan identifiers for licensing](https://learn.microsoft.com/entra/identity/users/licensing-service-plan-reference).

### 7. Test as the service account

```powershell
.\Invoke-M365LicenseReport.ps1 -DryRun -ForceReport   # Graph only, prints card JSON, posts nothing
.\Invoke-M365LicenseReport.ps1 -ForceReport           # real post
```

Preview the DryRun JSON (`content` object) in the [Adaptive Card Designer](https://adaptivecards.io/designer/).

### 8. Scheduled task

```powershell
$action   = New-ScheduledTaskAction -Execute 'powershell.exe' `
            -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$InstallPath\Invoke-M365LicenseReport.ps1`" -ConfigPath `"$InstallPath\config.json`""
$trigger  = New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes 15)
$settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 10) -MultipleInstances IgnoreNew -StartWhenAvailable `
            -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$cred     = Get-Credential -UserName $ServiceAccount -Message 'Service account password'
Register-ScheduledTask -TaskName 'M365 License Report' -Action $action -Trigger $trigger -Settings $settings `
    -User $cred.UserName -Password $cred.GetNetworkCredential().Password -RunLevel Limited
```

`LastTaskResult` `0` = success, `1` = error (see log). The report is sent on the first run at or after `Report.Hour`, so it does not depend on an exact start time.

## Design decisions

| Decision | Why | Trade-off |
|---|---|---|
| Scheduled task on a Windows host instead of Azure Automation or Azure Functions | Works without an Azure subscription and in isolated or classified environments where cloud automation is not allowed. Most M365 teams already run a management server. | Needs a host that runs 24/7 and is patched. The [Azure Automation variant](../M365-License-Report-AzureAutomation/) removes host and certificate. |
| Certificate instead of client secret | Secrets leak into scripts and logs and need rotation by hand. The private key here is non-exportable and readable only by the service account. | Renewal every 1-5 years (built-in renewal mode). |
| `Organization.Read.All` application permission | The smallest Graph permission that returns `subscribedSkus`. | Still tenant-wide read of organization data; no smaller scope exists. |
| Dedicated service account, *Log on as a batch job* only | Least privilege on the host; the account cannot log on interactively by policy and can be removed cleanly. SYSTEM would give the task far more rights than it needs. | Password of the account must be managed (or use a domain account with your existing process). |
| Webhook URL in the service account's SecretStore | The URL is a bearer credential: anyone who has it can post to the channel. DPAPI ties it to the account and host. | Rotation must run as that account (`Set-M365LicenseReportSecret.ps1`). |
| Teams Workflows webhook instead of Graph `ChannelMessage.Send` | Posting via Graph requires delegated user context; an application cannot post normal channel messages. Workflows need no extra app permission. | The workflow belongs to the user who created it (see below). |
| PowerShell, no compiled code | Admins can read and audit every line before running it as administrator. The wizard is plain WPF, no extra dependencies. | The wizard is one large script; a compiled app would be easier to unit test. |
| Windows PowerShell 5.1 and PowerShell 7 | 5.1 is on every Windows host today but deprecated since 2026; 7 is the future engine. Since 7.7 PowerShell ships only as MSIX (per user), so the task uses 7.6 LTS (MSI) for all users. | Two engines to test (CI runs both). |
| Reuse app registration and certificate on reinstall | Keeps the client ID stable for sign-in logs, Conditional Access exclusions and documentation. | An app with the same name not created by the installer is never touched; you choose another name. |

## Webhook notes

- Office 365 connectors (Incoming Webhook) are retired, use **Workflows**.
- The URL contains a signature (`sig=...`). **Anyone with the URL can post to the channel** – treat it like a password.
- The workflow runs as the user who created it. If that user leaves, it stops. Create it with a team/service account or add co-owners in Power Automate.
- To rotate: create a new workflow, store the new URL, delete the old workflow.

## Configuration reference

| Key | Description |
|---|---|
| `TenantId`, `ClientId` | From the app registration |
| `CertificateThumbprint` | Thumbprint of the auth certificate |
| `CertificateStore` | `LocalMachine` or `CurrentUser` (default `CurrentUser`) |
| `Webhook.SecretName` / `Webhook.Vault` | Secret holding the webhook URL. `Vault` optional (default vault) |
| `Webhook.Url` | Plain-text fallback, only used if `SecretName` is empty |
| `StateFile` | Alerted SKUs and last report date. Folder is created automatically |
| `LogFile` | Optional. Rotated at 5 MB (one `.old` file kept) |
| `Report.Enabled` / `Days` / `Hour` | Scheduled report. English weekday names, hour 0–23 in host time |
| `Report.Title`, `Alert.Title` | Card titles |
| `Alert.Enabled` | Shortage alerts (default `true`) |
| `IncludeUnmappedSkus` | `true` = also list all other tenant SKUs, report-only |
| `SortOrder` | SKU part numbers shown first, in this order. The rest alphabetically |
| `Licenses.<SKU>.Name` | Display name in the card |
| `Licenses.<SKU>.Threshold` | Alert when available ≤ threshold. `-1` = report only, `0` = alert when none left |

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `0x80070002` with PowerShell 7 as task engine | Only a per-user PowerShell 7 is installed (Microsoft Store or MSIX). Since 7.7, [Microsoft ships PowerShell only as MSIX](https://devblogs.microsoft.com/powershell/powershell-msi-deprecation/), which a service account cannot start. Install 7.6 LTS for all users with the command the wizard shows (`winget download ... --installer-type wix`, then `msiexec`) or use Windows PowerShell 5.1 |
| Installer: `Consent missing for scope(s)` | Sign in with an account that may consent to the listed delegated scopes |
| Task does not start, event 101/104 with error `2147943785` | `0x80070569`: account lacks **Log on as a batch job**. The installers grant it; on domain-joined hosts check the user rights GPO |
| Installer: `Storing the secret failed` | Service account lacks **Log on as a batch job**, or wrong password. See `setup.log` in the data folder |
| `Certificate ... not found` | Wrong thumbprint or store: `Get-ChildItem Cert:\LocalMachine\My` |
| `has no private key (or no access to it)` | Service account lacks read access on the private key |
| `AADSTS700027` / `AADSTS700016` | Certificate not on the app, wrong `ClientId`/`TenantId`, or a brand-new app has not replicated yet (wait a few minutes) |
| `Authorization_RequestDenied` / 403 | `Organization.Read.All` missing or admin consent not granted |
| Teams shows "request is being reviewed" for Workflows | App blocked by Teams app policies (common in dev tenants), even for Global Admins. Allow *Workflows* in the Teams admin center (can take up to 24 h) or create the flow directly at make.powerautomate.com |
| `Get-Secret: ... not found` | Secret stored under a different user. SecretStore is per user |
| Webhook returns 401/403 | Workflow deleted/disabled or trigger restricted to authenticated users |
| No post, no error | Check the workflow's run history (Teams → Workflows → ⋯ → Manage) |
| Alert never repeats | Intended. Re-arms once the SKU is above the threshold. Delete `state.json` to reset |

## Maintenance

- **Certificate renewal**: the script logs a warning 30 days before expiry. Renew with the wizard (*Renew certificate*) or `.\Install-M365LicenseReport.ps1 -RenewCertificate`: new non-exportable certificate, set on the existing app registration, new thumbprint in `config.json` (backup kept), verified by a run of the scheduled task, old certificate removed. Manually:
  1. `New-SelfSignedCertificate` as in [Option C, step 2](#2-certificate) and grant the service account read access to the key
  2. Entra admin center → App registrations → the app → **Certificates & secrets** → upload the new `.cer`, delete the old one
  3. Set `CertificateThumbprint` in `config.json` to the new thumbprint
  4. Run the task once (`Start-ScheduledTask`), check `report.log`, then delete the old certificate from `Cert:\LocalMachine\My`
- **Code signing**: the scripts are not signed. Where the execution policy is `AllSigned`, sign them with your internal code signing certificate (`Set-AuthenticodeSignature`) after reviewing them.
- **gMSA**: SecretStore needs a user profile that a gMSA cannot set up interactively. Use a profile-independent vault (e.g. Azure Key Vault) or `Webhook.Url` with restricted NTFS permissions.

## License

MIT – see [`LICENSE`](../LICENSE).
