# M365 License Report – Azure Automation

**[⬇ Download M365-License-Report-AzureAutomation.zip](https://github.com/PascalDonath/PowerShell-Toolbox/releases/latest/download/M365-License-Report-AzureAutomation.zip)** – extract, then run `Install-M365LicenseReportAzureGui.ps1`. Runs as normal user, no admin rights needed.

Cloud variant of the [M365 License Report](../M365-License-Report-ScheduledTask/): the same Teams cards (license report and shortage alerts), but as an Azure Automation runbook instead of a scheduled task. Built to run in locked-down subscriptions.

![Teams report](docs/teams-report.png)

## What gets deployed

One resource group with one Automation account. Nothing else.

| Scheduled task variant | Azure variant | Why it fits locked-down subscriptions |
|---|---|---|
| Certificate + app registration | System-assigned managed identity, Graph `LicenseAssignment.Read.All` | No secret, no expiring certificate |
| Webhook URL in SecretStore | Encrypted Automation variable | No Key Vault; cloud jobs cannot reach private-endpoint resources anyway |
| `state.json`, log file | Encrypted Automation variable, job output | No Storage account (shared key / public access policies) |
| Microsoft.Graph module | REST only | Nothing imported from the PowerShell Gallery |
| Task every 5–15 min | Schedule every 1 h (Automation minimum) | |

One installer for open and locked-down subscriptions: the defaults need no tags, no special names and no extra resources. Where policies require tags, a naming convention or a region, admins fill these in the installer. Hardening is on by default (local authentication and public network access disabled, all variables encrypted) and works without private endpoints. If a policy still blocks a step, the error says so (`RequestDisallowedByPolicy`). Cost: 500 job minutes per month are free; hourly runs stay at 0 to a few cents.

## Standalone

No local installation or `config.json` needed. After sign-in the wizard reads the licenses of the tenant live (Graph, with the Azure sign-in) and you pick:

- licenses to monitor, display names, thresholds and order (drag and drop)
- shortage alerts, report days and hour, time zone
- check interval: every 1, 2, 3, 4, 6, 12 or 24 hours or a custom number of hours, plus the time of the first check; the wizard shows the resulting check times and when the report goes out
- report only (alerts off): no interval needed, Azure runs only on the report days at the report hour, e.g. 4–5 runs per month for a weekly report

Running the wizard again updates licenses, schedule and webhook; the alert state is kept.

## Teams cards

A license is marked as soon as its available units **reach the threshold or drop below it** (threshold 3, 3 available = marked). The shortage alert is sent once per license and re-armed when the license recovers; the scheduled report lists all monitored licenses and marks the ones at or below their threshold.

| Shortage alert | Report with marked license |
|---|---|
| ![Shortage alert](docs/teams-alert.png) | ![Report](docs/teams-report.png) |

## The wizard

| | |
|---|---|
| ![Welcome](docs/wizard-welcome.png) | ![Sign in](docs/wizard-signin.png) |
| **Start** – deploy or remove, prerequisite check | **Sign in** – Azure sign-in, subscription |
| ![Licenses](docs/wizard-licenses.png) | ![Alerts and report](docs/wizard-schedule.png) |
| **Licenses** – read live from the tenant, threshold per license | **Alerts and report** – report days, hour, time zone |
| ![Check interval](docs/wizard-schedule-interval.png) | ![Resources](docs/wizard-resources.png) |
| **Check interval** – preview of all check times | **Resources** – region, naming template, single names |
| ![Tags and hardening](docs/wizard-resources-tags.png) | ![Summary](docs/wizard-summary.png) |
| **Tags and hardening** – policy findings, optional tags | **Summary** – pre-flight check by Azure Policy |

| ![Done](docs/wizard-done.png) | |
| **Run** – deployment log, test job, buttons for another report or a DryRun | |

After deployment the resource group contains only the Automation account and the runbook; the test job runs in about 30 seconds:

| | |
|---|---|
| ![Resource group](docs/portal-resource-group.png) | ![Jobs](docs/portal-jobs.png) |

## Naming

All names come from one template, so any naming convention fits: `{type}` becomes `rg`, `aa`, `rte`, `rb`, `sch`, `var-config`, `var-state`, `var-webhook`; `{region}` the short region code (`gwc`, `weu`, ...).

| Template | Result |
|---|---|
| `{type}-licreport-{region}-001` (default) | `rg-licreport-gwc-001`, `aa-licreport-gwc-001`, ... |
| `contoso-{type}-licreport-prd` | `contoso-rg-licreport-prd`, `contoso-aa-licreport-prd`, ... |

Every single name can still be overridden. The installer checks the Azure naming rules per resource type before anything is created. The runbook gets the variable names as parameters, so they can follow the template too.

## Files

| File | Purpose |
|---|---|
| `Install-M365LicenseReportAzureGui.ps1` | The installer (WPF wizard), same look as the scheduled-task wizard. No admin rights needed |
| `M365LicenseReport.Azure.psm1` | Shared logic (deployment, teardown, policy checks) |
| `Invoke-M365LicenseReport.Runbook.ps1` | The runbook (PowerShell 7.4 runtime environment) |
| `tests/` | Pester tests (names, schedule, policy parsing, runbook logic, installer-runbook contract); not part of the release ZIP |
| `docs/` | Screenshots |

## Works with your policies

After sign-in the wizard reads the policy assignments that apply to the subscription (including management groups and initiatives):

- **Required tags** are added to the tag list and must get a value; tags are optional otherwise.
- **Allowed regions** limit the region list to permitted regions (resource group and resources share one region, so all location policies apply).
- Before deploying, a **pre-flight check** lets Azure validate the planned resources against all Deny policies (same as *Review + create* in the portal), including custom rules like naming conventions. Nothing is created by the check.

## Remove

Start the wizard, choose **Remove**: the resource group is deleted, together with the managed identity and its Graph permission. Optionally the subscription is cancelled if nothing else is left in it.

## Requirements

- Modules: Az.Accounts (3.x+), Az.Resources; the wizard installs missing ones for the current user. No Microsoft.Graph module: the Graph permission is granted with the Azure sign-in
- Azure: Owner on the subscription
- Entra: Privileged Role Administrator or Global Administrator (Graph app role for the managed identity)
- Windows PowerShell 5.1 or PowerShell 7

> **Portal shows "Runtime version 5.1"?** Expected. The runbook is linked to a PowerShell 7.4 *runtime environment*; the old portal experience shows such runbooks as 5.1 ([known limitation](https://learn.microsoft.com/azure/automation/runtime-environment-overview)). Switch to the runtime environment experience (Automation account > Overview > *Try Runtime environment experience*) to see 7.4, or check the first line of the job output.

## Advanced: automated rollouts

The wizard is the only installer. All logic lives in `M365LicenseReport.Azure.psm1`, so pipelines can import the module and call the functions directly, e.g. `Get-AzLicReportDefault`, `New-ReportCloudConfig`, `Test-LicenseReportPreflight`, `Install-LicenseReportAzure`, `Remove-LicenseReportAzure`. Sign in with `Connect-AzAccount` first.
