<#
.SYNOPSIS
    Stores the Teams webhook URL in the SecretStore vault of the current user.

.DESCRIPTION
    SecretStore is per user (DPAPI). Run this as the account that runs the scheduled task.
    The installer calls it once through a temporary scheduled task. Run it manually
    (runas /user:<service account>) to rotate the webhook URL.

    Creates the vault if missing and configures it for unattended use (no password,
    no interaction), protected by the account's DPAPI key.

.PARAMETER InputFile
    Read the URL from this file instead of prompting. Used by the installer.

.NOTES
    Modules : Microsoft.PowerShell.SecretManagement, Microsoft.PowerShell.SecretStore
    Rights  : none beyond the run-as account itself

.EXAMPLE
    runas /user:CONTOSO\svc-licreport powershell.exe
    .\Set-M365LicenseReportSecret.ps1
#>
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '', Justification = 'URL is read from an ACL-protected file and stored encrypted right away.')]
[CmdletBinding()]
param(
    [string]$VaultName  = 'LicReportVault',
    [string]$SecretName = 'M365LicenseReport-Webhook',
    [string]$InputFile,
    [string]$LogFile
)

$ErrorActionPreference = 'Stop'

function Write-SetupLog {
    param([string]$Message, [string]$Level = 'INFO')
    $line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] [secret] {2}' -f (Get-Date), $Level, $Message
    Write-Host $line
    if ($LogFile) { Add-Content -Path $LogFile -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue }
}

try {
    Write-SetupLog "Running as $([Environment]::UserDomainName)\$([Environment]::UserName)"
    Import-Module Microsoft.PowerShell.SecretManagement, Microsoft.PowerShell.SecretStore

    # Store: create without password on first use. Set-SecretStoreConfiguration would prompt for the
    # password of a store that does not exist yet and hang in a non-interactive task.
    $storePath = Join-Path $env:LOCALAPPDATA 'Microsoft\PowerShell\secretmanagement\localstore'
    if (-not (Test-Path $storePath) -or -not (Get-ChildItem -Path $storePath -ErrorAction SilentlyContinue)) {
        Reset-SecretStore -Scope CurrentUser -Authentication None -Interaction None -Force
        Write-SetupLog 'SecretStore created (no password, protected by DPAPI of this account).'
    }
    elseif ((Get-SecretStoreConfiguration).Authentication -ne 'None') {
        throw "The SecretStore of this account uses a password. Run this script interactively as $([Environment]::UserName) or use another vault."
    }

    # Vault registration
    if (-not (Get-SecretVault -Name $VaultName -ErrorAction SilentlyContinue)) {
        Register-SecretVault -Name $VaultName -ModuleName Microsoft.PowerShell.SecretStore -DefaultVault
        Write-SetupLog "Vault '$VaultName' registered."
    }

    # URL: file (installer) or prompt (manual rotation)
    if ($InputFile) {
        $url = (Get-Content -Path $InputFile -Raw -Encoding UTF8).Trim()
    }
    else {
        $sec = Read-Host -Prompt 'Teams Workflows webhook URL' -AsSecureString
        $url = [System.Net.NetworkCredential]::new('', $sec).Password.Trim()
    }
    if ($url -notmatch '^https://\S+$') { throw 'Webhook URL must start with https:// and contain no spaces.' }

    $secure = ConvertTo-SecureString -String $url -AsPlainText -Force
    Set-Secret -Name $SecretName -Vault $VaultName -Secret $secure
    $url = $null

    # Read back to prove the run-as account can decrypt it
    $null = Get-Secret -Name $SecretName -Vault $VaultName -AsPlainText
    Write-SetupLog "Secret '$SecretName' stored in vault '$VaultName'."
    exit 0
}
catch {
    Write-SetupLog -Level ERROR -Message $_.Exception.Message
    exit 1
}
