# PowerShell-Toolbox

[![CI](https://github.com/PascalDonath/PowerShell-Toolbox/actions/workflows/ci.yml/badge.svg)](https://github.com/PascalDonath/PowerShell-Toolbox/actions/workflows/ci.yml)

Scripts from day-to-day Microsoft 365 operations, generalized for any tenant.

Every tool follows the same rules:

- **Least privilege** – app-only Graph access with the smallest permission that works
- **No secrets in code or config** – certificates with non-exportable keys, URLs and tokens in SecretManagement vaults
- **Tested** – Pester tests and PSScriptAnalyzer in CI on Windows PowerShell 5.1 and PowerShell 7

## Tools

| Tool | Description |
|---|---|
| [M365-License-Report-ScheduledTask](M365-License-Report-ScheduledTask/) | Runs locally as a scheduled task on a Windows host. License monitoring with Teams alerts on shortages and a scheduled report. Interactive installer creates certificate, app registration, admin consent and scheduled task. |
| [M365-License-Report-AzureAutomation](M365-License-Report-AzureAutomation/) | Same license monitoring as an Azure Automation runbook with a managed identity: no certificate, no secret, no server. GUI installer reads licenses and Azure policies live, checks the deployment with a pre-flight validation and works in locked-down subscriptions. |

## Run the tests

```powershell
Install-Module Pester -MinimumVersion 5.5.0 -Scope CurrentUser -Force -SkipPublisherCheck
Invoke-Pester -Path . -Output Detailed
```

## License

MIT – see [`LICENSE`](LICENSE). Use at your own risk; review scripts before running them in production.

More: [tools.pascal-donath.de](https://tools.pascal-donath.de/)
