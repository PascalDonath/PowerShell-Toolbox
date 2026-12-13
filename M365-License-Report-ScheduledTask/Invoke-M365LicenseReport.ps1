<#
.SYNOPSIS
    Posts a Microsoft 365 license report to a Teams channel and alerts on license shortages.

.DESCRIPTION
    Reads subscribed SKUs via Microsoft Graph (app-only, certificate auth), compares available
    units against per-SKU thresholds and posts Adaptive Cards to a Teams Workflows webhook.

    - Shortage alert: sent once per SKU when it drops to/below its threshold. Re-armed after recovery.
    - Scheduled report: sent once per configured day at/after the configured hour.

    Designed to run every 5-15 minutes as a scheduled task. All settings live in config.json.

.PARAMETER ConfigPath
    Path to the JSON config. Default: config.json next to this script.

.PARAMETER ForceReport
    Send the full report now, regardless of schedule. Does not update the report state.

.PARAMETER DryRun
    Query Graph and print the card payloads, but do not post to Teams and do not write state.

.NOTES
    Modules : Microsoft.Graph.Authentication (2.x)
              Microsoft.PowerShell.SecretManagement (only if the webhook URL is stored in a vault)
    Graph   : Organization.Read.All (application permission, admin consent required)
    Auth    : Certificate with private key in CurrentUser\My or LocalMachine\My of the run-as account
    PS      : Windows PowerShell 5.1 or PowerShell 7+

.EXAMPLE
    .\Invoke-M365LicenseReport.ps1 -DryRun -ForceReport
#>
[CmdletBinding()]
param(
    [string]$ConfigPath,
    [switch]$ForceReport,
    [switch]$DryRun
)

# --- Constants ---
$GraphSkuUri      = 'v1.0/subscribedSkus'
$LogMaxBytes      = 5MB
$CertWarnDays     = 30
$CertWarnRepeatDays = 7       # certificate warning card at most once per week
$PostRetries      = 3
$PostRetryDelaySec = 10

$ErrorActionPreference = 'Stop'
$script:LogFile = $null

# Default config next to the script. Resolved here, not in param(): Windows PowerShell 5.1 leaves
# $PSScriptRoot empty in parameter defaults when started with -File (as the scheduled task does).
if (-not $ConfigPath) {
    $scriptDir  = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
    $ConfigPath = Join-Path -Path $scriptDir -ChildPath 'config.json'
}

#region Helpers

function Write-Log {
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO'
    )
    $line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Level, $Message
    Write-Host $line
    if ($script:LogFile) {
        try { Add-Content -Path $script:LogFile -Value $line -Encoding UTF8 } catch { Write-Host "Log write failed: $_" }
    }
}

function Initialize-Log {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    $dir = Split-Path -Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    # Simple rotation: keep one previous file
    if ((Test-Path $Path) -and (Get-Item $Path).Length -gt $LogMaxBytes) {
        Move-Item -Path $Path -Destination "$Path.old" -Force
    }
    $script:LogFile = $Path
}

function Get-Config {
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path $Path)) { throw "Config not found: $Path (copy config.example.json to config.json)" }
    $cfg = Get-Content -Path $Path -Raw -Encoding UTF8 | ConvertFrom-Json

    foreach ($key in 'TenantId', 'ClientId', 'CertificateThumbprint', 'StateFile', 'Licenses') {
        if (-not $cfg.$key) { throw "Config value missing: $key" }
    }
    if ($cfg.CertificateStore -and $cfg.CertificateStore -notin 'CurrentUser', 'LocalMachine') {
        throw "CertificateStore must be 'CurrentUser' or 'LocalMachine'."
    }
    if ($cfg.Report.Enabled) {
        foreach ($day in @($cfg.Report.Days)) {
            if (-not [Enum]::IsDefined([System.DayOfWeek], [string]$day)) { throw "Invalid day in Report.Days: $day" }
        }
        if ($cfg.Report.Hour -lt 0 -or $cfg.Report.Hour -gt 23) { throw 'Report.Hour must be 0-23.' }
    }
    return $cfg
}

function Get-AuthCertificate {
    param(
        [Parameter(Mandatory)][string]$Thumbprint,
        [string]$Store = 'CurrentUser'
    )
    $thumb = ($Thumbprint -replace '\s', '').ToUpperInvariant()
    $cert = Get-Item -Path "Cert:\$Store\My\$thumb" -ErrorAction SilentlyContinue
    if (-not $cert)              { throw "Certificate $thumb not found in Cert:\$Store\My." }
    if (-not $cert.HasPrivateKey) { throw "Certificate $thumb has no private key (or no access to it)." }
    if ($cert.NotAfter -lt (Get-Date)) { throw "Certificate $thumb expired on $($cert.NotAfter)." }
    if ($cert.NotAfter -lt (Get-Date).AddDays($CertWarnDays)) {
        Write-Log -Level WARN -Message "Certificate $thumb expires on $($cert.NotAfter). Renew it: wizard > Renew certificate, or Install-M365LicenseReport.ps1 -RenewCertificate."
    }
    return $cert
}

function Get-WebhookUrl {
    param([Parameter(Mandatory)]$WebhookConfig)

    if ($WebhookConfig.SecretName) {
        Import-Module Microsoft.PowerShell.SecretManagement -ErrorAction Stop
        $p = @{ Name = $WebhookConfig.SecretName; AsPlainText = $true }
        if ($WebhookConfig.Vault) { $p.Vault = $WebhookConfig.Vault }
        $url = Get-Secret @p
    }
    elseif ($WebhookConfig.Url) {
        Write-Log -Level WARN -Message 'Webhook URL is stored in plain text in config.json. Prefer Webhook.SecretName.'
        $url = $WebhookConfig.Url
    }
    else {
        throw 'No webhook configured (Webhook.SecretName or Webhook.Url).'
    }

    if ($url -notmatch '^https://') { throw 'Webhook URL must start with https://' }
    return $url
}

function Get-SubscribedSku {
    $result = New-Object System.Collections.Generic.List[object]
    $uri = $GraphSkuUri
    while ($uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject
        foreach ($sku in $resp.value) { $result.Add($sku) }
        $uri = $resp.'@odata.nextLink'
    }
    return $result
}

function Get-LicenseStatus {
    param(
        [Parameter(Mandatory)]$Skus,
        [Parameter(Mandatory)]$Config
    )

    # Build lookup from config
    $map = @{}
    foreach ($prop in $Config.Licenses.PSObject.Properties) { $map[$prop.Name] = $prop.Value }

    foreach ($sku in $Skus) {
        $key = [string]$sku.skuPartNumber
        if ($map.ContainsKey($key)) {
            $name      = if ($map[$key].Name) { [string]$map[$key].Name } else { $key }
            $threshold = if ($null -ne $map[$key].Threshold) { [int]$map[$key].Threshold } else { -1 }
        }
        elseif ($Config.IncludeUnmappedSkus) {
            $name = $key; $threshold = -1
        }
        else { continue }

        $enabled   = [int]$sku.prepaidUnits.enabled
        $consumed  = [int]$sku.consumedUnits
        $available = $enabled - $consumed

        [PSCustomObject]@{
            Key        = $key
            Name       = $name
            Available  = $available
            Consumed   = $consumed
            Enabled    = $enabled
            Threshold  = $threshold
            IsBreached = ($threshold -ge 0 -and $available -le $threshold)
        }
    }
}

function Get-SortedLicenseStatus {
    param($Items, $SortOrder)
    $order = @($SortOrder | Where-Object { $_ })
    foreach ($key in $order) { $Items | Where-Object { $_.Key -eq $key } }
    $Items | Where-Object { $order -notcontains $_.Key } | Sort-Object -Property Name
}

function Read-State {
    param([Parameter(Mandatory)][string]$Path)
    $state = [PSCustomObject]@{ AlertedSkus = @(); LastReportDate = $null; LastError = $null; LastErrorDate = $null; LastCertWarnDate = $null }
    if (Test-Path $Path) {
        try {
            $raw = Get-Content -Path $Path -Raw -Encoding UTF8 | ConvertFrom-Json
            $state.AlertedSkus      = @($raw.AlertedSkus | Where-Object { $_ })
            $state.LastReportDate   = $raw.LastReportDate
            $state.LastError        = $raw.LastError
            $state.LastErrorDate    = $raw.LastErrorDate
            $state.LastCertWarnDate = $raw.LastCertWarnDate
        }
        catch {
            Write-Log -Level WARN -Message "State file unreadable, starting fresh: $_"
        }
    }
    return $state
}

function Write-State {
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$State)
    $dir = Split-Path -Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    $json = @{
        AlertedSkus      = [string[]]@($State.AlertedSkus | Where-Object { $_ })
        LastReportDate   = $State.LastReportDate
        LastError        = $State.LastError
        LastErrorDate    = $State.LastErrorDate
        LastCertWarnDate = $State.LastCertWarnDate
    } | ConvertTo-Json
    Set-Content -Path $Path -Value $json -Encoding UTF8
}

function New-LicenseCard {
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Title,
        [switch]$AlertMode
    )

    $warnIcon = [char]::ConvertFromUtf32(0x26A0) + [char]0xFE0F
    $body = New-Object System.Collections.Generic.List[object]

    $body.Add(@{ type = 'TextBlock'; text = $Title; weight = 'Bolder'; size = 'Large'; wrap = $true })

    # Header row
    $body.Add(@{
        type    = 'ColumnSet'
        columns = @(
            @{ type = 'Column'; width = 'stretch'; items = @(@{ type = 'TextBlock'; text = 'License';   weight = 'Bolder' }) }
            @{ type = 'Column'; width = '60px';    items = @(@{ type = 'TextBlock'; text = 'Avail.';    weight = 'Bolder'; horizontalAlignment = 'Right' }) }
            @{ type = 'Column'; width = '70px';    items = @(@{ type = 'TextBlock'; text = 'Consumed';  weight = 'Bolder'; horizontalAlignment = 'Right' }) }
            @{ type = 'Column'; width = '65px';    items = @(@{ type = 'TextBlock'; text = 'All Units'; weight = 'Bolder'; horizontalAlignment = 'Right' }) }
        )
    })

    # Data rows
    foreach ($item in $Data) {
        $color  = if ($item.IsBreached) { 'Attention' } else { 'Default' }
        $weight = if ($item.IsBreached) { 'Bolder' } else { 'Default' }
        $label  = if ($item.IsBreached -and -not $AlertMode) { "$warnIcon $($item.Name)" } else { $item.Name }

        $body.Add(@{
            type      = 'ColumnSet'
            separator = $true
            columns   = @(
                @{ type = 'Column'; width = 'stretch'; items = @(@{ type = 'TextBlock'; text = [string]$label;          color = $color; weight = $weight; wrap = $true }) }
                @{ type = 'Column'; width = '60px';    items = @(@{ type = 'TextBlock'; text = [string]$item.Available; color = $color; weight = $weight; horizontalAlignment = 'Right' }) }
                @{ type = 'Column'; width = '70px';    items = @(@{ type = 'TextBlock'; text = [string]$item.Consumed;  horizontalAlignment = 'Right' }) }
                @{ type = 'Column'; width = '65px';    items = @(@{ type = 'TextBlock'; text = [string]$item.Enabled;   horizontalAlignment = 'Right' }) }
            )
        })
    }

    $body.Add(@{ type = 'TextBlock'; text = ('Generated {0:yyyy-MM-dd HH:mm}' -f (Get-Date)); size = 'Small'; isSubtle = $true; spacing = 'Medium' })

    return @{
        type        = 'message'
        attachments = @(
            @{
                contentType = 'application/vnd.microsoft.card.adaptive'
                content     = @{
                    '$schema' = 'http://adaptivecards.io/schemas/adaptive-card.json'
                    type      = 'AdaptiveCard'
                    version   = '1.4'
                    msteams   = @{ width = 'Full' }
                    body      = $body
                }
            }
        )
    } | ConvertTo-Json -Depth 20
}

function Get-ErrorHint {
    <# Pure: what to do about a failed run, based on the error text. #>
    param([AllowEmptyString()][string]$Message)
    switch -Regex ($Message) {
        'expired on|AADSTS700027|AADSTS7000274'  { return 'The certificate is expired or no longer set on the app registration. Renew it: wizard > Renew certificate, or Install-M365LicenseReport.ps1 -RenewCertificate.' }
        'not found in Cert:|no private key'       { return 'The certificate is missing on this host or the service account cannot read its key. Renew the certificate or run the installer again.' }
        'AADSTS700016|AADSTS7000215|invalid_client' { return 'The app registration was deleted or changed. Run the installer again.' }
        'Authorization_RequestDenied|Forbidden|403' { return 'Admin consent for Organization.Read.All is missing. Grant it on the app registration or run the installer again.' }
        'TooManyRequests|429|throttl'             { return 'Microsoft Graph is throttling. Usually resolves itself with the next run.' }
        'remote name could not be resolved|No such host|proxy|SSL|TLS|timed out|timeout' { return 'Network problem. Check internet access, proxy and firewall for graph.microsoft.com and login.microsoftonline.com.' }
        default                                   { return 'Check report.log in the data folder for details.' }
    }
}

function Get-ErrorKey {
    <# Pure: stable key for an error so the same problem is reported once per day, not every run. #>
    param([AllowEmptyString()][string]$Message)
    $text = ([string]$Message) -replace '[0-9a-fA-F]{8}-[0-9a-fA-F-]{27}', '<id>' -replace '\d{4}-\d{2}-\d{2}[ T][\d:.]+Z?', '<time>' -replace '\s+', ' '
    $text.Trim().Substring(0, [Math]::Min(160, $text.Trim().Length))
}

function New-StatusCard {
    <# Pure: small card for problems and recovery (style: attention, warning, good). #>
    param(
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][string[]]$Lines,
        [ValidateSet('attention', 'warning', 'good')][string]$Style = 'attention'
    )
    $body = New-Object System.Collections.Generic.List[object]
    $body.Add(@{ type = 'TextBlock'; text = $Title; weight = 'Bolder'; size = 'Medium'; color = $Style; wrap = $true })
    foreach ($l in $Lines) { $body.Add(@{ type = 'TextBlock'; text = $l; wrap = $true; spacing = 'Small' }) }
    $body.Add(@{ type = 'TextBlock'; text = ('{0} - {1:yyyy-MM-dd HH:mm}' -f $env:COMPUTERNAME, (Get-Date)); size = 'Small'; isSubtle = $true; spacing = 'Medium' })
    return @{
        type        = 'message'
        attachments = @(
            @{
                contentType = 'application/vnd.microsoft.card.adaptive'
                content     = @{
                    '$schema' = 'http://adaptivecards.io/schemas/adaptive-card.json'
                    type      = 'AdaptiveCard'
                    version   = '1.4'
                    msteams   = @{ width = 'Full' }
                    body      = $body
                }
            }
        )
    } | ConvertTo-Json -Depth 20
}

function Send-TeamsCard {
    param(
        [Parameter(Mandatory)][string]$Json,
        [string]$Uri,
        [switch]$DryRun
    )
    if ($DryRun) {
        Write-Log -Message 'DryRun: payload not sent.'
        Write-Output $Json
        return
    }
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Json)
    for ($i = 1; $i -le $PostRetries; $i++) {
        try {
            Invoke-RestMethod -Method Post -Uri $Uri -Body $bytes -ContentType 'application/json; charset=utf-8' | Out-Null
            return
        }
        catch {
            if ($i -eq $PostRetries) { throw }
            Write-Log -Level WARN -Message "Webhook post failed (attempt $i/$PostRetries): $($_.Exception.Message)"
            Start-Sleep -Seconds $PostRetryDelaySec
        }
    }
}

#endregion

#region Main

$exitCode = 0
$connected = $false
$webhookUrl = $null
$state = $null
$config = $null
try {
    $config = Get-Config -Path $ConfigPath
    Initialize-Log -Path $config.LogFile
    Write-Log -Message "Run started (DryRun=$DryRun, ForceReport=$ForceReport)"

    $reportTitle = if ($config.Report.Title) { $config.Report.Title } else { 'M365 License Report' }
    $alertTitle  = if ($config.Alert.Title)  { $config.Alert.Title }  else { 'M365 License Shortage Alert' }
    $alertOn     = ($null -eq $config.Alert.Enabled) -or [bool]$config.Alert.Enabled
    $certStore   = if ($config.CertificateStore) { $config.CertificateStore } else { 'CurrentUser' }

    # Webhook first: without it nothing can be reported, not even errors
    $webhookUrl = if ($DryRun) { $null } else { Get-WebhookUrl -WebhookConfig $config.Webhook }
    $state      = Read-State -Path $config.StateFile
    $now        = Get-Date
    $today      = $now.ToString('yyyy-MM-dd')

    # Graph auth (app-only)
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $cert = Get-AuthCertificate -Thumbprint $config.CertificateThumbprint -Store $certStore
    Connect-MgGraph -ClientId $config.ClientId -TenantId $config.TenantId -Certificate $cert -NoWelcome
    $connected = $true

    # Certificate expiry: Teams card at most once per week
    $daysLeft = [int][Math]::Floor(($cert.NotAfter - $now).TotalDays)
    $lastWarn = if ($state.LastCertWarnDate) { [datetime]::ParseExact($state.LastCertWarnDate, 'yyyy-MM-dd', $null) } else { [datetime]::MinValue }
    if ($daysLeft -le $CertWarnDays -and ($now.Date - $lastWarn).TotalDays -ge $CertWarnRepeatDays) {
        try {
            Send-TeamsCard -Uri $webhookUrl -DryRun:$DryRun -Json (New-StatusCard -Style warning -Title "M365 License Report: certificate expires in $daysLeft days" -Lines @(
                "Valid until $($cert.NotAfter.ToString('yyyy-MM-dd')). After that the license check stops.",
                'Renew it: wizard > Renew certificate, or Install-M365LicenseReport.ps1 -RenewCertificate.'))
            $state.LastCertWarnDate = $today
        }
        catch { Write-Log -Level WARN -Message "Certificate warning not delivered: $($_.Exception.Message)" }
    }

    $skus   = Get-SubscribedSku
    $status = @(Get-LicenseStatus -Skus $skus -Config $config)
    $status = @(Get-SortedLicenseStatus -Items $status -SortOrder $config.SortOrder)
    Write-Log -Message "SKUs in tenant: $($skus.Count), in report: $($status.Count)"

    # Working again after a reported error
    if ($state.LastError) {
        try {
            Send-TeamsCard -Uri $webhookUrl -DryRun:$DryRun -Json (New-StatusCard -Style good -Title 'M365 License Report: working again' -Lines @(
                "The license check runs again. Last error ($($state.LastErrorDate)): $($state.LastError)"))
            $state.LastError = $null; $state.LastErrorDate = $null
        }
        catch { Write-Log -Level WARN -Message "Recovery card not delivered: $($_.Exception.Message)" }
    }

    $breached = @($status | Where-Object { $_.IsBreached })
    $newBreaches = @($breached | Where-Object { $state.AlertedSkus -notcontains $_.Key })

    # Shortage alert: once per SKU until it recovers
    $alertDelivered = $true
    if ($alertOn -and $newBreaches.Count -gt 0) {
        Write-Log -Level WARN -Message "New shortages: $(($newBreaches.Name) -join ', ')"
        try {
            Send-TeamsCard -Json (New-LicenseCard -Data $newBreaches -Title $alertTitle -AlertMode) -Uri $webhookUrl -DryRun:$DryRun
        }
        catch {
            $alertDelivered = $false
            $exitCode = 1
            Write-Log -Level ERROR -Message "Alert delivery failed, will retry next run: $($_.Exception.Message)"
        }
    }

    $currentKeys = @($breached.Key)
    $state.AlertedSkus = if ($alertDelivered) {
        $currentKeys
    } else {
        # Keep only previously alerted SKUs so failed ones are retried
        @($state.AlertedSkus | Where-Object { $currentKeys -contains $_ })
    }

    # Scheduled report: once per configured day at/after configured hour
    $reportDue = $config.Report.Enabled -and
                 (@($config.Report.Days) -contains $now.DayOfWeek.ToString()) -and
                 ($now.Hour -ge [int]$config.Report.Hour) -and
                 ($state.LastReportDate -ne $today)

    if (($ForceReport -or $reportDue) -and $status.Count -gt 0) {
        Write-Log -Message 'Sending license report.'
        try {
            Send-TeamsCard -Json (New-LicenseCard -Data $status -Title $reportTitle) -Uri $webhookUrl -DryRun:$DryRun
            if ($reportDue) { $state.LastReportDate = $today }
        }
        catch {
            $exitCode = 1
            Write-Log -Level ERROR -Message "Report delivery failed, will retry next run: $($_.Exception.Message)"
        }
    }

    Write-Log -Message 'Run finished.'
}
catch {
    $exitCode = 1
    $message = $_.Exception.Message
    Write-Log -Level ERROR -Message $message

    # Error card: Graph or certificate problems can still be reported via the webhook, once per error and day
    if ($webhookUrl -and $state) {
        $key = Get-ErrorKey -Message $message
        if ($state.LastError -ne $key -or $state.LastErrorDate -ne (Get-Date).ToString('yyyy-MM-dd')) {
            try {
                Send-TeamsCard -Uri $webhookUrl -Json (New-StatusCard -Style attention -Title 'M365 License Report: license check failed' -Lines @(
                    "Error: $message", "What to do: $(Get-ErrorHint -Message $message)",
                    'No license alerts are sent until this is fixed. You get a message when it works again.'))
                $state.LastError = $key; $state.LastErrorDate = (Get-Date).ToString('yyyy-MM-dd')
            }
            catch { Write-Log -Level ERROR -Message "Error card not delivered: $($_.Exception.Message)" }
        }
    }
}
finally {
    if ($state -and $config -and -not $DryRun) {
        try { Write-State -Path $config.StateFile -State $state } catch { Write-Log -Level ERROR -Message "State not saved: $($_.Exception.Message)" }
    }
    if ($connected) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
}

exit $exitCode

#endregion
