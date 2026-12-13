<#
.SYNOPSIS
    Console installer for Invoke-M365LicenseReport.ps1 (for Server Core, remote sessions, automation).
    For a graphical wizard use Install-M365LicenseReportGui.ps1. Both share M365LicenseReport.Setup.psm1.

.DESCRIPTION
    Sets up the complete license monitor on a Windows host in one run:

      1. Checks prerequisites (admin, modules for the task engine)
      2. Uses an existing service account or creates a local one
      3. Signs in to Microsoft Graph (delegated, admin) and reads the tenant's SKUs
      4. Lets you pick the licenses to monitor, thresholds, priority order and the report schedule
      5. Creates a self-signed certificate (LocalMachine, non-exportable key)
      6. Creates the Entra app registration + service principal, grants Organization.Read.All
      7. Copies the scripts, writes config.json, sets NTFS permissions
      8. Stores the Teams webhook URL in the service account's SecretStore
      9. Registers the scheduled task and optionally runs a test

    Modes:
      (default)     full installation
      -Reconfigure  only re-select licenses / thresholds / priority / report schedule
      -Uninstall    remove task, app registration, certificate and folders

.NOTES
    Run as   : local administrator, elevated
    Modules  : Microsoft.Graph.Authentication (2.x) in this session
               Microsoft.Graph.Authentication, Microsoft.PowerShell.SecretManagement,
               Microsoft.PowerShell.SecretStore for the task engine (all users) - installer offers to install
    Graph    : delegated Application.ReadWrite.All, AppRoleAssignment.ReadWrite.All, Organization.Read.All
    Entra    : Privileged Role Administrator + Application Administrator, or Global Administrator
    Account  : existing service account with "Log on as a batch job", or a new local account
    PS       : Windows PowerShell 5.1 or PowerShell 7+ on Windows

.EXAMPLE
    .\Install-M365LicenseReport.ps1 -TenantId 'contoso.onmicrosoft.com'

.EXAMPLE
    .\Install-M365LicenseReport.ps1 -RenewCertificate

.EXAMPLE
    .\Install-M365LicenseReport.ps1 -Reconfigure
#>
[CmdletBinding(DefaultParameterSetName = 'Install')]
param(
    # --- Installation target ---
    [string]$InstallPath    = 'C:\Scripts\M365LicenseReport',
    [string]$DataPath       = 'C:\ProgramData\M365LicenseReport',
    [string]$ServiceAccount = '',                       # e.g. CONTOSO\svc-licreport; asked if empty

    # --- Entra / Graph ---
    [string]$TenantId       = '',                       # empty = tenant of the signed-in admin
    [string]$AppDisplayName = 'M365 License Report',
    [string]$CertSubject    = 'CN=M365LicenseReport',
    [ValidateRange(1, 5)]
    [int]$CertValidYears    = 2,
    [switch]$UseDeviceCode,                             # device code sign-in instead of browser
    [switch]$NewCertificate,                            # create a new certificate even if a valid one exists

    # --- Scheduled task ---
    [string]$TaskName       = 'M365 License Report',
    [ValidateRange(5, 60)]
    [ValidateRange(5, 44640)][int]$IntervalMinutes = 15,   # check interval, 5 minutes to 31 days (44640)
    [ValidateSet('powershell', 'pwsh')]
    [string]$Engine         = 'powershell',             # engine used by the scheduled task

    # --- Webhook secret ---
    [string]$VaultName      = 'LicReportVault',
    [string]$SecretName     = 'M365LicenseReport-Webhook',

    # --- UI ---
    [switch]$UseGridView,                               # Out-GridView for license selection

    # --- Modes ---
    [Parameter(ParameterSetName = 'Reconfigure')][switch]$Reconfigure,
    [Parameter(ParameterSetName = 'Uninstall')][switch]$Uninstall,
    [Parameter(ParameterSetName = 'Renew')][switch]$RenewCertificate
)

# --- Constants ---
$DefaultAccountName = 'svc-licreport'
$InstallScopes      = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'Organization.Read.All')
$ReconfigureScopes  = @('Organization.Read.All')
$UninstallScopes    = @('Application.ReadWrite.All')

$ErrorActionPreference = 'Stop'

# Started by double-click / "Run with PowerShell" / elevation: the window would close on exit, so pause there
$OwnWindow = [Environment]::CommandLine -like "*$([IO.Path]::GetFileName($PSCommandPath))*"

# Restart elevated in a new window instead of failing
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    foreach ($kv in $PSBoundParameters.GetEnumerator()) {
        if ($kv.Value -is [System.Management.Automation.SwitchParameter]) { if ($kv.Value.IsPresent) { $argList += "-$($kv.Key)" } }
        else { $argList += "-$($kv.Key)"; $argList += "`"$($kv.Value)`"" }
    }
    Write-Host 'Restarting elevated (administrator rights are required)...'
    Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $argList -Verb RunAs
    return
}

# Files extracted from a downloaded ZIP carry the "from the internet" mark; unblock the siblings once
Get-ChildItem -Path $PSScriptRoot -File -Include *.ps1, *.psm1 -Recurse -ErrorAction SilentlyContinue |
    Unblock-File -ErrorAction SilentlyContinue
Import-Module (Join-Path $PSScriptRoot 'M365LicenseReport.Setup.psm1') -Force

#region Console helpers

function Read-YesNo {
    param([string]$Prompt, [bool]$Default = $true)
    $hint = if ($Default) { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $answer = (Read-Host "   $Prompt $hint").Trim()
        if (-not $answer) { return $Default }
        if ($answer -match '^(y|yes|j|ja)$') { return $true }
        if ($answer -match '^(n|no|nein)$')  { return $false }
    }
}

function Read-Value {
    # Prompt with default; Validator returns $true for valid input
    param([string]$Prompt, [string]$Default, [scriptblock]$Validator = { $true })
    while ($true) {
        $suffix = if ($Default) { " [$Default]" } else { '' }
        $answer = (Read-Host "   $Prompt$suffix").Trim()
        if (-not $answer) { $answer = $Default }
        if ($answer -and (& $Validator $answer)) { return $answer }
        Write-SetupLog 'Invalid input, try again.' -Level Warn
    }
}

function Read-NewPassword {
    param([string]$Account)
    while ($true) {
        $p1 = Read-Host "   Password for $Account" -AsSecureString
        $p2 = Read-Host '   Repeat password' -AsSecureString
        $a = [System.Net.NetworkCredential]::new('', $p1).Password
        $b = [System.Net.NetworkCredential]::new('', $p2).Password
        if (-not $a) { Write-SetupLog 'Password must not be empty.' -Level Warn; continue }
        if ($a -ne $b) { Write-SetupLog 'Passwords do not match.' -Level Warn; continue }
        return $p1
    }
}

#endregion

#region Interactive selection

function Select-ServiceAccount {
    <# Returns @{ Credential; Create } - Create = local account still to be created. #>
    Write-SetupLog 'Service account' -Level Step
    Write-SetupLog 'The scheduled task runs as a dedicated account that needs "Log on as a batch job".'

    $exists = if ($ServiceAccount) { Test-ServiceAccount -Name $ServiceAccount } else { $null }
    if ($exists -eq $true) {
        $name = Resolve-ServiceAccountName -Name $ServiceAccount
        Write-SetupLog "Using existing account $name." -Level Success
        $cred = Get-Credential -UserName $name -Message "Password of $name (used for the scheduled task)"
        if (-not $cred) { throw 'No credential given.' }
        return [PSCustomObject]@{ Credential = $cred; Create = $false }
    }
    if ($exists -eq $false) { Write-SetupLog "Account '$ServiceAccount' was not found." -Level Warn }

    $useExisting = Read-YesNo -Prompt 'Does a service account already exist?' -Default $false
    if ($useExisting) {
        while ($true) {
            $name = Read-Value -Prompt 'Account (DOMAIN\user or COMPUTER\user)' -Default $ServiceAccount -Validator { param($v) Test-ServiceAccountName -Name $v }
            $name = Resolve-ServiceAccountName -Name $name
            if (Test-ServiceAccount -Name $name) { break }
            Write-SetupLog "Account '$name' not found." -Level Warn
        }
        $cred = Get-Credential -UserName $name -Message "Password of $name (used for the scheduled task)"
        if (-not $cred) { throw 'No credential given.' }
        return [PSCustomObject]@{ Credential = $cred; Create = $false }
    }

    Write-SetupLog 'A local account will be created (password never expires, user cannot change it).'
    Write-SetupLog 'Domain accounts are not created here - create them in Active Directory first.' -Level Detail
    $default = if ($ServiceAccount -and $ServiceAccount -notmatch '\\') { $ServiceAccount } else { $DefaultAccountName }
    while ($true) {
        $user = Read-Value -Prompt 'Name of the new local account' -Default $default -Validator { param($v) $v -notmatch '\\' -and (Test-ServiceAccountName -Name $v) }
        $full = Resolve-ServiceAccountName -Name $user
        if (-not (Test-ServiceAccount -Name $full)) { break }
        Write-SetupLog "'$full' already exists. Choose another name or use the existing account." -Level Warn
    }
    $pw = Read-NewPassword -Account $full
    return [PSCustomObject]@{ Credential = New-Object pscredential($full, $pw); Create = $true }
}

function Select-License {
    <#
        Returns ordered list of @{ Key; Name; Threshold } and the priority order.
        $Current: existing config (reconfigure) used for defaults.
    #>
    param([Parameter(Mandatory)]$Skus, [hashtable]$NameMap, $Current)

    $rows = @()
    $i = 0
    foreach ($s in $Skus) {
        $i++
        $key = [string]$s.skuPartNumber
        $enabled = [int]$s.prepaidUnits.enabled
        $rows += [PSCustomObject]@{
            No        = $i
            Sku       = $key
            Name      = Get-SkuDisplayName -SkuPartNumber $key -NameMap $NameMap
            Enabled   = $enabled
            Consumed  = [int]$s.consumedUnits
            Available = $enabled - [int]$s.consumedUnits
        }
    }
    $currentKeys = @()
    if ($Current -and $Current.Licenses) { $currentKeys = @($Current.Licenses.PSObject.Properties.Name) }

    # 1) Which SKUs
    Write-SetupLog 'Licenses to monitor' -Level Step
    if ($UseGridView -and (Get-Command Out-GridView -ErrorAction SilentlyContinue)) {
        $picked = @($rows | Out-GridView -Title 'Select licenses to monitor (Ctrl+Click), then OK' -PassThru)
        if ($picked.Count -eq 0) { throw 'No license selected.' }
    }
    else {
        foreach ($r in $rows) {
            $mark = if ($currentKeys -contains $r.Sku) { '*' } else { ' ' }
            Write-Host ('   {0}{1,3}  {2,-40} {3,-28} {4,7} avail / {5,7} total' -f $mark, $r.No, $r.Name, $r.Sku, $r.Available, $r.Enabled)
        }
        $default = ($rows | Where-Object { $currentKeys -contains $_.Sku } | ForEach-Object { $_.No }) -join ','
        Write-SetupLog 'Enter numbers, e.g. 1,3,5-7. * = currently monitored.'
        $sel = Read-Value -Prompt 'Selection' -Default $default -Validator {
            param($v) try { $null = ConvertTo-IndexSelection -InputString $v -Max $rows.Count; $true } catch { $false }
        }
        $numbers = ConvertTo-IndexSelection -InputString $sel -Max $rows.Count
        $picked = @($numbers | ForEach-Object { $n = $_; $rows | Where-Object { $_.No -eq $n } })
    }

    # 2) Name + threshold per SKU
    Write-SetupLog 'Display names and alert thresholds' -Level Step
    Write-SetupLog 'Alert when available <= threshold. -1 = report only, 0 = alert when none left.'
    $licenses = @()
    foreach ($p in $picked) {
        $old = if ($currentKeys -contains $p.Sku) { $Current.Licenses.($p.Sku) } else { $null }
        $defName = if ($old -and $old.Name) { [string]$old.Name } else { $p.Name }
        $defThr  = if ($old -and $null -ne $old.Threshold) { [string]$old.Threshold } else { [string](Get-SuggestedThreshold -Enabled $p.Enabled) }

        Write-Host ''
        Write-Host "   $($p.Sku)  ($($p.Available) of $($p.Enabled) available)" -ForegroundColor White
        $name = Read-Value -Prompt '  Name' -Default $defName
        $thr  = Read-Value -Prompt '  Threshold' -Default $defThr -Validator { param($v) $v -match '^-?\d+$' -and [int]$v -ge -1 }
        $licenses += [PSCustomObject]@{ Key = $p.Sku; Name = $name; Threshold = [int]$thr }
    }

    # 3) Priority order
    Write-SetupLog 'Priority (shown first in the report)' -Level Step
    for ($n = 0; $n -lt $licenses.Count; $n++) { Write-Host ('   {0,3}  {1}' -f ($n + 1), $licenses[$n].Name) }
    $defPrio = ''
    if ($Current -and $Current.SortOrder) {
        $defPrio = (@($Current.SortOrder) | ForEach-Object {
            $k = $_; $idx = [array]::IndexOf(@($licenses.Key), $k); if ($idx -ge 0) { $idx + 1 }
        }) -join ','
    }
    Write-SetupLog 'Numbers in priority order, e.g. 3,1. Empty = alphabetical, "-" = clear.'
    $sortOrder = @()
    while ($true) {
        $prioInput = (Read-Host "   Priority$(if ($defPrio) { " [$defPrio]" })").Trim()
        if (-not $prioInput) { $prioInput = $defPrio }
        if (-not $prioInput -or $prioInput -eq '-') { break }
        try {
            $prioNumbers = ConvertTo-IndexSelection -InputString $prioInput -Max $licenses.Count
            $sortOrder = @($prioNumbers | ForEach-Object { $licenses[$_ - 1].Key })
            break
        }
        catch { Write-SetupLog "Invalid input: $($_.Exception.Message)" -Level Warn }
    }

    return [PSCustomObject]@{ Licenses = $licenses; SortOrder = $sortOrder }
}

function Select-Schedule {
    param($Current)
    Write-SetupLog 'Shortage alerts and scheduled report' -Level Step

    $defAlert = if ($Current -and $null -ne $Current.Alert.Enabled) { [bool]$Current.Alert.Enabled } else { $true }
    $alert = Read-YesNo -Prompt 'Send shortage alerts?' -Default $defAlert

    $defRep = if ($Current -and $null -ne $Current.Report.Enabled) { [bool]$Current.Report.Enabled } else { $true }
    $report = Read-YesNo -Prompt 'Send a scheduled full report?' -Default $defRep
    $days = @('Monday'); $hour = 8
    if ($report) {
        $defDays = if ($Current -and $Current.Report.Days) { (@($Current.Report.Days)) -join ',' } else { 'Monday' }
        $dayInput = Read-Value -Prompt 'Days (e.g. Mo,Do or Monday,Thursday or 1,4)' -Default $defDays -Validator {
            param($v) try { $null = ConvertTo-DayOfWeekName -InputString $v; $true } catch { $false }
        }
        $days = ConvertTo-DayOfWeekName -InputString $dayInput
        $defHour = if ($Current -and $null -ne $Current.Report.Hour) { [string]$Current.Report.Hour } else { '8' }
        $hour = [int](Read-Value -Prompt 'Hour (0-23, local time of this host)' -Default $defHour -Validator {
            param($v) $v -match '^\d{1,2}$' -and [int]$v -le 23
        })
    }
    return [PSCustomObject]@{ AlertEnabled = $alert; ReportEnabled = $report; Days = $days; Hour = $hour }
}

#endregion

#region Modes

function Assert-Ready {
    param([switch]$CheckEngine)
    Write-SetupLog 'Prerequisites' -Level Step
    $pre = Test-SetupPrerequisite
    if (-not $pre.IsWindows)   { throw 'This installer requires Windows (certificate store, scheduled tasks).' }
    if (-not $pre.IsAdmin)     { throw 'Run this installer in an elevated PowerShell (Run as administrator).' }
    if (-not $pre.GraphModule) { throw 'Module Microsoft.Graph.Authentication missing: Install-Module Microsoft.Graph.Authentication -Repository PSGallery -Scope AllUsers' }
    if (-not $CheckEngine) { return }

    try { $null = Get-EngineExe -Engine $Engine }
    catch {
        if ($Engine -ne 'pwsh') { throw }
        Write-SetupLog $_.Exception.Message -Level Warn
        Write-SetupLog 'Run this in an elevated console, then start the installer again:' -Level Detail
        Write-Host "    $(Get-PowerShell7InstallCommand)" -ForegroundColor Cyan
        throw 'PowerShell 7 is not usable for the scheduled task. Install it machine-wide or use -Engine powershell.'
    }

    $missing = Get-MissingEngineModule -Engine $Engine
    if ($missing.Count -eq 0) { Write-SetupLog "Modules OK for $Engine." -Level Success; return }
    Write-SetupLog "Missing for ${Engine}: $($missing -join ', ')" -Level Warn
    if (-not (Read-YesNo -Prompt 'Install them now for all users from the PowerShell Gallery?')) {
        throw "Install manually: Install-Module $($missing -join ',') -Repository PSGallery -Scope AllUsers"
    }
    Install-EngineModule -Engine $Engine -Name $missing
}

function Invoke-Install {
    Assert-Ready -CheckEngine

    $configPath = Join-Path $InstallPath 'config.json'
    if ((Test-Path $configPath) -and -not (Read-YesNo -Prompt "Existing installation found ($configPath). Overwrite?" -Default $false)) {
        throw 'Aborted. Use -Reconfigure to change licenses or schedule only.'
    }
    $current = if (Test-Path $configPath) { Get-Content -Path $configPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }

    $account = Select-ServiceAccount
    $cred = $account.Credential

    Write-SetupLog 'Microsoft Graph sign-in (admin)' -Level Step
    $ctx = Connect-SetupGraph -Scopes $InstallScopes -TenantId $TenantId -UseDeviceCode:$UseDeviceCode

    $appPlan = Resolve-LicenseReportApp -Existing @(Find-LicenseReportApp -DisplayName $AppDisplayName)
    while ($appPlan.Conflict) {
        Write-SetupLog "An app registration named '$AppDisplayName' exists but was not created by this setup. It is left untouched." -Level Warn
        $AppDisplayName = (Read-Host '   Other name for the app registration').Trim()
        if (-not $AppDisplayName) { throw 'Aborted: no app name.' }
        $appPlan = Resolve-LicenseReportApp -Existing @(Find-LicenseReportApp -DisplayName $AppDisplayName)
    }
    if ($appPlan.Reuse) { Write-SetupLog "Existing app registration $($appPlan.Reuse.appId) is reused (same client ID)." }
    if ($appPlan.Others.Count) { Write-SetupLog "$($appPlan.Others.Count) more app(s) with this name exist from earlier runs. They are not changed." -Level Detail }

    $reuseCert = if (-not $NewCertificate) { Find-ReusableAuthCertificate -Subject $CertSubject -PreferThumbprint $(if ($current) { $current.CertificateThumbprint }) }
    if ($reuseCert -and -not (Read-YesNo -Prompt "Reuse certificate $($reuseCert.Thumbprint) (valid until $($reuseCert.NotAfter.ToString('yyyy-MM-dd')))? No = create a new one")) { $reuseCert = $null }

    $skus = @(Get-TenantSku)
    if ($skus.Count -eq 0) { throw 'No subscribed SKUs found in the tenant.' }
    $selection = Select-License -Skus $skus -NameMap (Get-SkuNameMap)
    $schedule  = Select-Schedule

    Write-SetupLog 'Teams webhook' -Level Step
    Write-SetupLog 'Teams channel > ... > Workflows > "Send webhook alerts to a channel" > copy URL.'
    $webhook = Read-Host '   Webhook URL (input hidden)' -AsSecureString
    if ([System.Net.NetworkCredential]::new('', $webhook).Password.Trim() -notmatch '^https://\S+$') { throw 'Webhook URL must start with https://' }

    Write-SetupLog 'Summary' -Level Step
    Write-SetupLog "Tenant        : $($ctx.TenantId)"
    Write-SetupLog "App           : $AppDisplayName (Graph Organization.Read.All, application)$(if ($appPlan.Reuse) { " - reuses $($appPlan.Reuse.appId)" })"
    Write-SetupLog "Certificate   : $(if ($reuseCert) { "reuse $($reuseCert.Thumbprint), valid until $($reuseCert.NotAfter.ToString('yyyy-MM-dd'))" } else { "new $CertSubject, LocalMachine, $CertValidYears years, non-exportable" })"
    Write-SetupLog "Account       : $($cred.UserName)$(if ($account.Create) { ' (new local account)' } else { ' (existing)' }), gets 'Log on as a batch job'"
    Write-SetupLog "Install path  : $InstallPath"
    Write-SetupLog "Data path     : $DataPath"
    Write-SetupLog "Task          : '$TaskName' $(Format-ReportTaskPlan -Plan (Get-ReportTaskPlan -AlertEnabled $schedule.AlertEnabled -ReportEnabled $schedule.ReportEnabled -IntervalMinutes $IntervalMinutes -ReportDays $schedule.Days -ReportHour $schedule.Hour)) ($Engine)"
    Write-SetupLog "Licenses      : $(($selection.Licenses | ForEach-Object { "$($_.Name) [$($_.Threshold)]" }) -join ', ')"
    Write-SetupLog "Priority      : $(if ($selection.SortOrder) { $selection.SortOrder -join ' > ' } else { 'alphabetical' })"
    Write-SetupLog "Alerts        : $($schedule.AlertEnabled)"
    Write-SetupLog "Report        : $(if ($schedule.ReportEnabled) { "$($schedule.Days -join ', ') from $($schedule.Hour):00" } else { 'off' })"
    if (-not (Read-YesNo -Prompt 'Create everything now?')) { throw 'Aborted by user.' }

    Write-SetupLog 'Service account' -Level Step
    if ($account.Create) { $null = New-LocalServiceAccount -Name $cred.UserName -Password $cred.Password }
    Grant-BatchLogonRight -Account $cred.UserName

    Write-SetupLog 'Certificate' -Level Step
    $cert = Get-AuthCertificate -Subject $CertSubject -Years $CertValidYears -Account $cred.UserName -ReuseThumbprint $(if ($reuseCert) { $reuseCert.Thumbprint })

    Write-SetupLog 'App registration' -Level Step
    $app = New-LicenseReportApp -DisplayName $AppDisplayName -Certificate $cert -CertificateName "$CertSubject $($cert.NotAfter.ToString('yyyy-MM-dd'))" -ExistingApp $appPlan.Reuse
    Remove-StaleAuthCertificate -Subject $CertSubject -KeepThumbprint $cert.Thumbprint

    Write-SetupLog 'Files and configuration' -Level Step
    Install-ReportFile -SourcePath $PSScriptRoot -InstallPath $InstallPath -DataPath $DataPath -Account $cred.UserName
    $config = New-ReportConfig -TenantId $ctx.TenantId -ClientId $app.appId -Thumbprint $cert.Thumbprint `
        -Licenses $selection.Licenses -SortOrder $selection.SortOrder `
        -ReportEnabled $schedule.ReportEnabled -ReportDays $schedule.Days -ReportHour $schedule.Hour `
        -AlertEnabled $schedule.AlertEnabled -DataPath $DataPath -VaultName $VaultName -SecretName $SecretName
    Save-ReportConfig -Config $config -Path $configPath

    Write-SetupLog 'Webhook secret (as service account)' -Level Step
    Set-WebhookSecret -Credential $cred -WebhookUrl $webhook -InstallPath $InstallPath -DataPath $DataPath `
        -TaskName $TaskName -Engine $Engine -VaultName $VaultName -SecretName $SecretName

    Write-SetupLog 'Scheduled task' -Level Step
    Register-ReportTask -Credential $cred -InstallPath $InstallPath -TaskName $TaskName -IntervalMinutes $IntervalMinutes -Engine $Engine `
        -AlertEnabled $schedule.AlertEnabled -ReportEnabled $schedule.ReportEnabled -ReportDays $schedule.Days -ReportHour $schedule.Hour

    Write-SetupLog 'Test' -Level Step
    $testArgs = @{ Credential = $cred; InstallPath = $InstallPath; DataPath = $DataPath; TaskName = $TaskName; Engine = $Engine }
    if (Read-YesNo -Prompt 'Run a DryRun as the service account now (Graph only, nothing posted)?') {
        $null = Invoke-ReportTest @testArgs -DryRun
    }
    if (Read-YesNo -Prompt 'Post a full report to Teams now?' -Default $false) {
        $null = Invoke-ReportTest @testArgs
    }

    Write-SetupLog 'Done' -Level Step
    Write-SetupLog "App (client) id : $($app.appId)"
    Write-SetupLog "Certificate     : $($cert.Thumbprint), renew before $($cert.NotAfter.ToString('yyyy-MM-dd'))"
    Write-SetupLog 'Change licenses : .\Install-M365LicenseReport.ps1 -Reconfigure'
    Write-SetupLog "Rotate webhook  : runas /user:$($cred.UserName) powershell.exe, then $(Join-Path $InstallPath 'Set-M365LicenseReportSecret.ps1')"
}

function Invoke-Reconfigure {
    Assert-Ready
    $configPath = Join-Path $InstallPath 'config.json'
    if (-not (Test-Path $configPath)) { throw "No installation found at $configPath." }
    $current = Get-Content -Path $configPath -Raw -Encoding UTF8 | ConvertFrom-Json

    Write-SetupLog 'Microsoft Graph sign-in' -Level Step
    $null = Connect-SetupGraph -Scopes $ReconfigureScopes -TenantId $current.TenantId -UseDeviceCode:$UseDeviceCode

    $selection = Select-License -Skus @(Get-TenantSku) -NameMap (Get-SkuNameMap) -Current $current
    $schedule  = Select-Schedule -Current $current

    $updated = Update-ReportConfig -Current $current -Licenses $selection.Licenses -SortOrder $selection.SortOrder `
        -AlertEnabled $schedule.AlertEnabled -ReportEnabled $schedule.ReportEnabled -ReportDays $schedule.Days -ReportHour $schedule.Hour
    Save-ReportConfig -Config $updated -Path $configPath -Backup
    Set-ReportTaskSchedule -TaskName $TaskName -IntervalMinutes $IntervalMinutes -AlertEnabled $schedule.AlertEnabled `
        -ReportEnabled $schedule.ReportEnabled -ReportDays $schedule.Days -ReportHour $schedule.Hour
    Write-SetupLog 'Done' -Level Step
    Write-SetupLog "Backup: $configPath.bak. Takes effect on the next task run."
}

function Invoke-Renew {
    Assert-Ready
    $configPath = Join-Path $InstallPath 'config.json'
    if (-not (Test-Path $configPath)) { throw "No installation found ($configPath)." }
    $current = Get-Content -Path $configPath -Raw -Encoding UTF8 | ConvertFrom-Json
    $old = Get-Item -Path "Cert:\LocalMachine\My\$($current.CertificateThumbprint)" -ErrorAction SilentlyContinue

    Write-SetupLog 'Renew certificate' -Level Step
    Write-SetupLog "App           : $($current.ClientId)"
    Write-SetupLog "Current       : $($current.CertificateThumbprint)$(if ($old) { ", valid until $($old.NotAfter.ToString('yyyy-MM-dd'))" } else { ' (not found on this computer)' })"
    Write-SetupLog "New           : $CertSubject, $CertValidYears years, non-exportable"
    Write-SetupLog 'The old certificate stops working as soon as the new one is set.' -Level Detail
    if (-not (Read-YesNo -Prompt 'Renew now?')) { throw 'Aborted by user.' }

    $null = Connect-SetupGraph -Scopes $UninstallScopes -TenantId $current.TenantId -UseDeviceCode:$UseDeviceCode
    $null = Update-AuthCertificate -Config $current -ConfigPath $configPath -TaskName $TaskName -Subject $CertSubject -Years $CertValidYears
}

function Invoke-Uninstall {
    Assert-Ready
    $configPath = Join-Path $InstallPath 'config.json'
    $current = if (Test-Path $configPath) { Get-Content -Path $configPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }

    Write-SetupLog 'Uninstall' -Level Step
    Write-SetupLog "Task          : $TaskName"
    if ($current) {
        Write-SetupLog "App           : $($current.ClientId)"
        Write-SetupLog "Certificate   : $($current.CertificateThumbprint)"
    }
    Write-SetupLog "Folders       : $InstallPath, $DataPath"
    Write-SetupLog 'Account       : deleted if this setup created it, otherwise it loses "Log on as a batch job"'
    if (-not (Read-YesNo -Prompt 'Remove all of this?' -Default $false)) { throw 'Aborted by user.' }

    if ($current) { $null = Connect-SetupGraph -Scopes $UninstallScopes -TenantId $current.TenantId -UseDeviceCode:$UseDeviceCode }
    Remove-LicenseReport -InstallPath $InstallPath -DataPath $DataPath -TaskName $TaskName -Config $current
}

#endregion

#region Main

$exitCode = 0
try {
    switch ($PSCmdlet.ParameterSetName) {
        'Reconfigure' { Invoke-Reconfigure }
        'Uninstall'   { Invoke-Uninstall }
        'Renew'       { Invoke-Renew }
        default       { Invoke-Install }
    }
}
catch {
    $exitCode = 1
    Write-Host ''
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    if ((Get-Command Get-MgContext -ErrorAction SilentlyContinue) -and (Get-MgContext)) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
    if ($OwnWindow) { $null = Read-Host "`nPress Enter to close this window" }
}
exit $exitCode

#endregion
