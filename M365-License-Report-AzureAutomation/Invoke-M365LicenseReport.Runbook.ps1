<#
.SYNOPSIS
    Azure Automation runbook: posts the M365 license report and shortage alerts to Teams.

.DESCRIPTION
    Cloud version of Invoke-M365LicenseReport.ps1, built for locked-down subscriptions.
    - Auth    : system-assigned managed identity of the Automation account (no certificate, no secret)
    - Config  : encrypted Automation variable (JSON)
    - State   : encrypted Automation variable (JSON) instead of a state file
    - Webhook : encrypted Automation variable
    - No modules needed (REST only): nothing is imported from the PowerShell Gallery

.PARAMETER ForceReport
    Send the full report now, regardless of schedule. Does not update the report state.

.PARAMETER DryRun
    Query Graph and output the card payloads, but do not post to Teams and do not write state.

.PARAMETER ConfigVariable
    Names of the encrypted Automation variables (config, state, webhook). Passed by the installer.

.NOTES
    Runtime : PowerShell 7.4 runtime environment (Azure Automation cloud job)
    Graph   : LicenseAssignment.Read.All (application permission on the managed identity)
#>
param(
    [bool]$ForceReport = $false,
    [bool]$DryRun = $false,
    # Variable names follow the naming template; set by the schedule link and the installer
    [string]$ConfigVariable  = 'var-config-licreport',
    [string]$StateVariable   = 'var-state-licreport',
    [string]$WebhookVariable = 'var-webhook-licreport'
)

# --- Settings ---
$VarConfigName     = $ConfigVariable
$VarStateName      = $StateVariable
$VarWebhookName    = $WebhookVariable
$GraphBaseUri      = 'https://graph.microsoft.com'
$GraphSkuUri       = "$GraphBaseUri/v1.0/subscribedSkus"
$GraphRetries      = 4
$PostRetries       = 3
$PostRetryDelaySec = 10

$ErrorActionPreference = 'Stop'

#region Helpers

function Write-Log {
    # Only call from main scope: Write-Output would pollute function return values.
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO'
    )
    $line = '{0:yyyy-MM-dd HH:mm:ss}Z [{1}] {2}' -f [DateTime]::UtcNow, $Level, $Message
    if ($Level -eq 'INFO') { Write-Output $line } else { Write-Warning $line }
}

function Get-LocalNow {
    # Cloud jobs run in UTC; report schedule uses the configured time zone.
    param([string]$TimeZoneId)
    $utc = [DateTime]::UtcNow
    if ([string]::IsNullOrWhiteSpace($TimeZoneId)) { return $utc }
    try {
        $tz = [TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId)
    }
    catch {
        # IANA <-> Windows id fallback
        $alt = $null
        if ([TimeZoneInfo]::TryConvertIanaIdToWindowsId($TimeZoneId, [ref]$alt) -or
            [TimeZoneInfo]::TryConvertWindowsIdToIanaId($TimeZoneId, [ref]$alt)) {
            $tz = [TimeZoneInfo]::FindSystemTimeZoneById($alt)
        }
        else {
            Write-Warning "Unknown time zone '$TimeZoneId', using UTC."
            return $utc
        }
    }
    return [TimeZoneInfo]::ConvertTimeFromUtc($utc, $tz)
}

function Get-ReportConfig {
    $raw = Get-AutomationVariable -Name $VarConfigName
    if ([string]::IsNullOrWhiteSpace($raw)) { throw "Automation variable '$VarConfigName' is empty." }
    $cfg = $raw | ConvertFrom-Json

    if (-not $cfg.Licenses) { throw 'Config value missing: Licenses' }
    if ($cfg.Report.Enabled) {
        foreach ($day in @($cfg.Report.Days)) {
            if (-not [Enum]::IsDefined([System.DayOfWeek], [string]$day)) { throw "Invalid day in Report.Days: $day" }
        }
        if ($cfg.Report.Hour -lt 0 -or $cfg.Report.Hour -gt 23) { throw 'Report.Hour must be 0-23.' }
    }
    return $cfg
}

function Get-WebhookUrl {
    $url = Get-AutomationVariable -Name $VarWebhookName
    if ([string]::IsNullOrWhiteSpace($url)) { throw "Automation variable '$VarWebhookName' is empty." }
    if ($url -notmatch '^https://\S+$') { throw 'Webhook URL must start with https://' }
    return $url
}

function Get-GraphToken {
    # Managed identity endpoint of the Automation sandbox
    if (-not $env:IDENTITY_ENDPOINT -or -not $env:IDENTITY_HEADER) {
        throw 'Managed identity endpoint not available. Enable the system-assigned identity of the Automation account.'
    }
    $uri     = '{0}?resource={1}' -f $env:IDENTITY_ENDPOINT, [uri]::EscapeDataString("$GraphBaseUri/")
    $headers = @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER; 'Metadata' = 'True' }
    $resp    = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers
    if (-not $resp.access_token) { throw 'Managed identity endpoint returned no access token.' }
    return $resp.access_token
}

function Invoke-GraphGet {
    param([Parameter(Mandatory)][string]$Uri, [Parameter(Mandatory)][string]$Token)
    for ($i = 1; $i -le $GraphRetries; $i++) {
        try {
            return Invoke-RestMethod -Method Get -Uri $Uri -Headers @{ Authorization = "Bearer $Token" }
        }
        catch {
            $code = 0
            if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
            # Retry only throttling and server errors
            if ($i -eq $GraphRetries -or ($code -ne 429 -and $code -lt 500)) { throw }
            $wait = 5 * $i
            Write-Warning "Graph returned $code, retry in $wait s ($i/$GraphRetries)."
            Start-Sleep -Seconds $wait
        }
    }
}

function Get-SubscribedSku {
    param([Parameter(Mandatory)][string]$Token)
    $result = New-Object System.Collections.Generic.List[object]
    $uri = $GraphSkuUri
    while ($uri) {
        $resp = Invoke-GraphGet -Uri $uri -Token $Token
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
    $state = [PSCustomObject]@{ AlertedSkus = @(); LastReportDate = $null }
    try {
        $raw = Get-AutomationVariable -Name $VarStateName
        if (-not [string]::IsNullOrWhiteSpace($raw)) {
            $obj = $raw | ConvertFrom-Json
            $state.AlertedSkus = @($obj.AlertedSkus | Where-Object { $_ })
            # PS7 ConvertFrom-Json may turn the date string into [datetime]
            $state.LastReportDate = if ($obj.LastReportDate -is [datetime]) {
                $obj.LastReportDate.ToString('yyyy-MM-dd')
            } else { [string]$obj.LastReportDate }
        }
    }
    catch {
        Write-Warning "State unreadable, starting fresh: $($_.Exception.Message)"
    }
    return $state
}

function Write-State {
    param([Parameter(Mandatory)]$State)
    $json = @{
        AlertedSkus    = [string[]]@($State.AlertedSkus | Where-Object { $_ })
        LastReportDate = $State.LastReportDate
    } | ConvertTo-Json -Compress
    Set-AutomationVariable -Name $VarStateName -Value $json
}

function New-LicenseCard {
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Title,
        [Parameter(Mandatory)][datetime]$Now,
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

    $body.Add(@{ type = 'TextBlock'; text = ('Generated {0:yyyy-MM-dd HH:mm}' -f $Now); size = 'Small'; isSubtle = $true; spacing = 'Medium' })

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
        [bool]$DryRun
    )
    if ($DryRun) {
        Write-Output 'DryRun: payload not sent.'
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
            Write-Warning "Webhook post failed (attempt $i/$PostRetries): $($_.Exception.Message)"
            Start-Sleep -Seconds $PostRetryDelaySec
        }
    }
}

#endregion

#region Main

$failed = $false
try {
    $config = Get-ReportConfig
    $now    = Get-LocalNow -TimeZoneId $config.TimeZone
    Write-Log -Message ("Run started (DryRun=$DryRun, ForceReport=$ForceReport, local time {0:yyyy-MM-dd HH:mm}, PowerShell {1})" -f $now, $PSVersionTable.PSVersion)

    $reportTitle = if ($config.Report.Title) { $config.Report.Title } else { 'M365 License Report' }
    $alertTitle  = if ($config.Alert.Title)  { $config.Alert.Title }  else { 'M365 License Shortage Alert' }
    $alertOn     = ($null -eq $config.Alert.Enabled) -or [bool]$config.Alert.Enabled

    $webhookUrl = if ($DryRun) { $null } else { Get-WebhookUrl }

    $token  = Get-GraphToken
    $skus   = @(Get-SubscribedSku -Token $token)
    $status = @(Get-LicenseStatus -Skus $skus -Config $config)
    $status = @(Get-SortedLicenseStatus -Items $status -SortOrder $config.SortOrder)
    Write-Log -Message "SKUs in tenant: $($skus.Count), in report: $($status.Count)"

    $state       = Read-State
    $breached    = @($status | Where-Object { $_.IsBreached })
    $newBreaches = @($breached | Where-Object { $state.AlertedSkus -notcontains $_.Key })

    # Shortage alert: once per SKU until it recovers
    $alertDelivered = $true
    if ($alertOn -and $newBreaches.Count -gt 0) {
        Write-Log -Level WARN -Message "New shortages: $(($newBreaches.Name) -join ', ')"
        try {
            Send-TeamsCard -Json (New-LicenseCard -Data $newBreaches -Title $alertTitle -Now $now -AlertMode) -Uri $webhookUrl -DryRun $DryRun
        }
        catch {
            $alertDelivered = $false
            $failed = $true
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

    # Scheduled report: once per configured day at/after configured hour (local time)
    $today = $now.ToString('yyyy-MM-dd')
    $reportDue = $config.Report.Enabled -and
                 (@($config.Report.Days) -contains $now.DayOfWeek.ToString()) -and
                 ($now.Hour -ge [int]$config.Report.Hour) -and
                 ($state.LastReportDate -ne $today)

    if (($ForceReport -or $reportDue) -and $status.Count -gt 0) {
        Write-Log -Message 'Sending license report.'
        try {
            Send-TeamsCard -Json (New-LicenseCard -Data $status -Title $reportTitle -Now $now) -Uri $webhookUrl -DryRun $DryRun
            if ($reportDue) { $state.LastReportDate = $today }
        }
        catch {
            $failed = $true
            Write-Log -Level ERROR -Message "Report delivery failed, will retry next run: $($_.Exception.Message)"
        }
    }

    if (-not $DryRun) { Write-State -State $state }
    Write-Log -Message 'Run finished.'
}
catch {
    $failed = $true
    Write-Log -Level ERROR -Message $_.Exception.Message
}

# Mark the job as failed so it shows up in job history / alerts
if ($failed) { throw 'Run finished with errors. See warnings in the job output.' }

#endregion
