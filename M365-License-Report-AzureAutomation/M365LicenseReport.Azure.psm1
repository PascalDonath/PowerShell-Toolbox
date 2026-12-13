<#
.SYNOPSIS
    Shared logic for the Azure Automation variant of the M365 License Report.

.DESCRIPTION
    Used by the wizard (Install-M365LicenseReportAzureGui.ps1). Can also be imported and
    called directly, e.g. for automated rollouts (see README, Advanced).

      Deployment  : resource group + Automation account (managed identity, PowerShell 7.4 runbook,
                    encrypted variables, hourly schedule), Graph app role for the identity
      Teardown    : resource group, optional subscription cancel
      Policies    : reads assigned policies (tags, naming, locations) and runs a pre-flight validation

    Works with Windows PowerShell 5.1 and PowerShell 7. All ARM calls are plain REST.

.NOTES
    Modules : Az.Accounts (3.x+), Az.Resources (no Microsoft.Graph module: Graph calls use the Azure sign-in)
    Azure   : Owner on the subscription
    Entra   : Privileged Role Administrator or Global Administrator (Graph app role)
#>

# --- Constants ---
# Name parts: {type} is replaced per resource, {region} by the short region code
$script:NameTypes = [ordered]@{
    ResourceGroupName     = 'rg'
    AutomationAccountName = 'aa'
    RuntimeEnvName        = 'rte'
    RunbookName           = 'rb'
    ScheduleName          = 'sch'
    VarConfigName         = 'var-config'
    VarStateName          = 'var-state'
    VarWebhookName        = 'var-webhook'
}
$script:RegionShort = @{
    germanywestcentral = 'gwc'; germanynorth = 'gn'; westeurope = 'weu'; northeurope = 'neu'
    swedencentral = 'sdc'; switzerlandnorth = 'chn'; francecentral = 'frc'; austriaeast = 'ate'
    norwayeast = 'noe'; polandcentral = 'plc'; italynorth = 'itn'; spaincentral = 'esc'; uksouth = 'uks'; ukwest = 'ukw'
    eastus = 'eus'; eastus2 = 'eus2'; westus = 'wus'; westus2 = 'wus2'; westus3 = 'wus3'; centralus = 'cus'
    northcentralus = 'ncus'; southcentralus = 'scus'; westcentralus = 'wcus'; canadacentral = 'cac'; canadaeast = 'cae'
    brazilsouth = 'brs'; mexicocentral = 'mxc'; australiaeast = 'aue'; australiasoutheast = 'ause'
    southeastasia = 'sea'; eastasia = 'ea'; japaneast = 'jpe'; japanwest = 'jpw'; koreacentral = 'krc'
    centralindia = 'inc'; southindia = 'ins'; uaenorth = 'uaen'; southafricanorth = 'zan'; qatarcentral = 'qac'
}
# Suggested default region by the computer's country (two-letter code)
$script:RegionByCountry = @{
    DE = 'germanywestcentral'; AT = 'austriaeast'; CH = 'switzerlandnorth'; FR = 'francecentral'; GB = 'uksouth'
    NL = 'westeurope'; BE = 'westeurope'; LU = 'westeurope'; IE = 'northeurope'; SE = 'swedencentral'; NO = 'norwayeast'
    DK = 'swedencentral'; FI = 'swedencentral'; PL = 'polandcentral'; IT = 'italynorth'; ES = 'spaincentral'
    US = 'eastus'; CA = 'canadacentral'; MX = 'mexicocentral'; BR = 'brazilsouth'; AU = 'australiaeast'; NZ = 'australiaeast'
    JP = 'japaneast'; KR = 'koreacentral'; IN = 'centralindia'; SG = 'southeastasia'; AE = 'uaenorth'; ZA = 'southafricanorth'
}
$script:GraphAppId      = '00000003-0000-0000-c000-000000000000'
$script:ApiAutomation   = '2023-11-01'
$script:ApiRuntime      = '2024-10-23'
$script:ApiPolicy       = '2023-04-01'
$script:ApiSubscription = '2021-10-01'
$script:RequiredModules = @('Az.Accounts', 'Az.Resources')
$script:LogHandler      = $null
$script:SkuNameCsvUrl   = 'https://download.microsoft.com/download/e/3/e/e3e9faf2-f28b-490a-9ada-c6089a1fc5b0/Product%20names%20and%20service%20plan%20identifiers%20for%20licensing.csv'
# Windows time zone id -> IANA (Automation schedules use IANA; .NET 6+ converts itself)
$script:IanaMap = @{
    'W. Europe Standard Time' = 'Europe/Berlin'; 'Central Europe Standard Time' = 'Europe/Budapest'
    'Central European Standard Time' = 'Europe/Warsaw'; 'Romance Standard Time' = 'Europe/Paris'
    'GMT Standard Time' = 'Europe/London'; 'FLE Standard Time' = 'Europe/Helsinki'; 'GTB Standard Time' = 'Europe/Bucharest'
    'Russian Standard Time' = 'Europe/Moscow'; 'Turkey Standard Time' = 'Europe/Istanbul'; 'UTC' = 'UTC'
    'Eastern Standard Time' = 'America/New_York'; 'Central Standard Time' = 'America/Chicago'
    'Mountain Standard Time' = 'America/Denver'; 'Pacific Standard Time' = 'America/Los_Angeles'
    'India Standard Time' = 'Asia/Kolkata'; 'China Standard Time' = 'Asia/Shanghai'; 'Singapore Standard Time' = 'Asia/Singapore'
    'Tokyo Standard Time' = 'Asia/Tokyo'; 'AUS Eastern Standard Time' = 'Australia/Sydney'; 'Arabian Standard Time' = 'Asia/Dubai'
}

#region Logging

function Set-AzSetupLogHandler {
    <# Redirects log output, e.g. to the wizard's queue. Handler gets ($Message, $Level). #>
    param([scriptblock]$Handler)
    $script:LogHandler = $Handler
}

function Write-AzSetupLog {
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('Step', 'Info', 'Success', 'Warn', 'Error', 'Detail')][string]$Level = 'Info'
    )
    if ($script:LogHandler) { & $script:LogHandler $Message $Level; return }
    switch ($Level) {
        'Step'    { Write-Host "`n==> $Message" -ForegroundColor Cyan }
        'Success' { Write-Host "    OK  $Message" -ForegroundColor Green }
        'Warn'    { Write-Host "    !   $Message" -ForegroundColor Yellow }
        'Error'   { Write-Host "    ERR $Message" -ForegroundColor Red }
        'Detail'  { Write-Host "        $Message" -ForegroundColor DarkGray }
        default   { Write-Host "    $Message" }
    }
}

#endregion

#region Defaults and validation

function Get-AzLicReportDefaultRegion {
    try { $cc = [System.Globalization.RegionInfo]::CurrentRegion.TwoLetterISORegionName } catch { $cc = '' }
    if ($cc -and $script:RegionByCountry.ContainsKey($cc)) { return $script:RegionByCountry[$cc] }
    return 'westeurope'
}

function Get-AzLicReportRegion {
    <# Regions of the subscription where Azure Automation is available (Name, DisplayName). #>
    $display = New-Object System.Collections.Generic.List[string]
    try {
        foreach ($p in @(Get-AzResourceProvider -ProviderNamespace Microsoft.Automation)) {
            foreach ($rt in @($p.ResourceTypes)) {
                if ($rt.ResourceTypeName -eq 'automationAccounts') { foreach ($l in @($rt.Locations)) { $display.Add([string]$l) } }
            }
        }
    } catch { Write-AzSetupLog -Level Detail "Automation regions not readable: $($_.Exception.Message)" }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($loc in @(Get-AzLocation)) {
        $isPhysical = ($null -eq $loc.RegionType) -or ([string]$loc.RegionType -eq 'Physical')
        if (-not $isPhysical) { continue }
        if ($display.Count -and -not $display.Contains([string]$loc.DisplayName)) { continue }
        $list.Add([PSCustomObject]@{ Name = [string]$loc.Location; DisplayName = [string]$loc.DisplayName })
    }
    $sorted = @($list | Sort-Object DisplayName)
    Write-AzSetupLog -Level Detail "$($sorted.Count) region(s) with Azure Automation"
    return , $sorted
}

function Get-AzLicReportDefault {
    <#
        Default settings used by the wizard. Work in open and in locked-down subscriptions:
        names follow common conventions (rg-, aa-), tags are optional, hardening needs no extra resources.
    #>
    [ordered]@{
        TenantId                   = ''
        SubscriptionId             = ''
        Location                   = (Get-AzLicReportDefaultRegion)
        # Naming: template for all names, e.g. 'contoso-{type}-licreport-prd' or 'LR-{type}-{region}'.
        # The single names below are filled from it (Set-AzLicReportName) and can be overridden.
        NameTemplate               = '{type}-licreport-{region}-001'
        ResourceGroupName          = ''
        AutomationAccountName      = ''
        RuntimeEnvName             = ''
        RunbookName                = ''
        ScheduleName               = ''
        VarConfigName              = ''
        VarStateName               = ''
        VarWebhookName             = ''
        # Optional: empty = no tags. Fill in only if the environment requires tags.
        Tags                       = [ordered]@{}
        DisablePublicNetworkAccess = $true
        DisableLocalAuth           = $true
        ScheduleIntervalHours      = 1
        ScheduleStartTime          = '00:00'           # first slot of the day (HH:mm, report time zone)
        ScheduleWeekDays           = @()               # set = weekly on these days at ScheduleStartTime (report only, no alerts)
        ScheduleTimeZone           = ''                # IANA, derived from ReportTimeZone if empty
        ReportTimeZone             = [TimeZoneInfo]::Local.Id
        PowerShellVersion          = '7.4'
        AzPackageVersion           = '12.3.0'
        GraphAppRoles              = @('LicenseAssignment.Read.All')

    }
}

function Get-AzLicReportName {
    <# All resource names from a template. {type} = rg, aa, rte, rb, sch, var-config, ...; {region} = short code. #>
    param([Parameter(Mandatory)][string]$Template, [string]$Location = 'germanywestcentral')
    $region = if ($script:RegionShort.ContainsKey($Location)) { $script:RegionShort[$Location] } else { $Location }
    $names = [ordered]@{}
    foreach ($k in $script:NameTypes.Keys) {
        $n = $Template.Replace('{type}', $script:NameTypes[$k]).Replace('{region}', $region)
        if ($Template -notmatch '\{type\}') { $n = "$($script:NameTypes[$k])-$n" }   # keep names unique
        $names[$k] = $n
    }
    return , $names
}

function Set-AzLicReportName {
    <# Fills empty name fields of the settings from NameTemplate. Explicit names are kept. #>
    param([Parameter(Mandatory)]$Settings)
    $names = Get-AzLicReportName -Template $Settings.NameTemplate -Location $Settings.Location
    foreach ($k in $names.Keys) {
        if ([string]::IsNullOrWhiteSpace($Settings[$k])) { $Settings[$k] = $names[$k] }
    }
    return , $Settings
}

function Test-AzLicReportName {
    <# Azure naming rules per resource type. Returns findings (empty = OK). #>
    param([Parameter(Mandatory)]$Settings)
    $rules = [ordered]@{
        ResourceGroupName     = @('^[-\w\.\(\)]{1,89}[-\w\(\)]$', '1-90 chars: letters, digits, - _ . ( ), not ending with a dot')
        AutomationAccountName = @('^[A-Za-z][A-Za-z0-9-]{4,48}[A-Za-z0-9]$', '6-50 chars: letters, digits, hyphens; start with a letter, end with letter or digit')
        RuntimeEnvName        = @('^[A-Za-z][\w-]{0,62}$', '1-63 chars: letters, digits, - _; start with a letter')
        RunbookName           = @('^[A-Za-z][\w-]{0,62}$', '1-63 chars: letters, digits, - _; start with a letter')
        ScheduleName          = @('^[^<>*%&:\\?.+/]{1,128}$', '1-128 chars, none of < > * % & : \ ? . + /')
        VarConfigName         = @('^[^<>*%&:\\?.+/]{1,128}$', '1-128 chars, none of < > * % & : \ ? . + /')
        VarStateName          = @('^[^<>*%&:\\?.+/]{1,128}$', '1-128 chars, none of < > * % & : \ ? . + /')
        VarWebhookName        = @('^[^<>*%&:\\?.+/]{1,128}$', '1-128 chars, none of < > * % & : \ ? . + /')
    }
    foreach ($k in $rules.Keys) {
        $v = [string]$Settings[$k]
        if ($v -notmatch $rules[$k][0]) { "$k '$v': $($rules[$k][1])" }
    }
    $vars = @($Settings.VarConfigName, $Settings.VarStateName, $Settings.VarWebhookName)
    if (@($vars | Select-Object -Unique).Count -ne 3) { 'Variable names must be different.' }
}

function Get-SuggestedThreshold {
    <# 5 % of purchased units (min 1). Free/viral SKUs (>= 10000 units) are report-only (-1). #>
    param([Parameter(Mandatory)][int]$Enabled)
    if ($Enabled -ge 10000) { return -1 }
    return [int][math]::Max(1, [math]::Ceiling($Enabled * 0.05))
}

function ConvertTo-SkuNameMap {
    <# SkuPartNumber -> product name from Microsoft's licensing CSV (tolerates a BOM in the header). #>
    param([string]$CsvText)
    $rows = ($CsvText -replace '^[^A-Za-z]+', '') | ConvertFrom-Csv
    $map = @{}
    $first = @($rows | Select-Object -First 1)
    if (-not $first) { return $map }
    $props   = @($first[0].PSObject.Properties.Name)
    $nameCol = $props | Where-Object { $_ -like '*Product_Display_Name' } | Select-Object -First 1
    $idCol   = $props | Where-Object { $_ -like '*String_Id' } | Select-Object -First 1
    if (-not $nameCol -or -not $idCol) { return $map }
    foreach ($row in $rows) {
        $id = [string]$row.$idCol; $name = [string]$row.$nameCol
        if ($id -and $name -and -not $map.ContainsKey($id)) { $map[$id] = $name.Trim() }
    }
    return $map
}

function Get-SkuNameMap {
    try {
        # Decode bytes as UTF-8 ourselves: Windows PowerShell 5.1 guesses Latin-1 for text/csv
        $resp = Invoke-WebRequest -Uri $script:SkuNameCsvUrl -TimeoutSec 20 -UseBasicParsing
        $map = ConvertTo-SkuNameMap -CsvText ([Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()))
        if ($map.Count -eq 0) { throw 'CSV format not recognized.' }
        Write-AzSetupLog -Level Detail "Product names loaded ($($map.Count) SKUs)"
        return $map
    }
    catch {
        Write-AzSetupLog -Level Warn "Product name list not available, using SKU part numbers ($($_.Exception.Message))"
        return @{}
    }
}

function Get-AzLicReportSku {
    <# Licenses of the tenant via Graph (token of the Azure sign-in), with friendly product names. #>
    Write-AzSetupLog 'Reading the licenses of the tenant...'
    $skus = New-Object System.Collections.Generic.List[object]
    $uri = 'subscribedSkus'
    while ($uri) {
        $resp = Invoke-GraphRest -Method GET -Uri $uri
        foreach ($x in $resp.value) { $skus.Add($x) }
        $uri = $resp.'@odata.nextLink'
    }
    $names = Get-SkuNameMap
    $out = foreach ($x in $skus) {
        if ($x.appliesTo -ne 'User' -and $x.appliesTo) { continue }
        $part = [string]$x.skuPartNumber
        [PSCustomObject]@{
            Sku      = $part
            Name     = if ($names.ContainsKey($part)) { $names[$part] } else { $part }
            Total    = [int]$x.prepaidUnits.enabled
            Consumed = [int]$x.consumedUnits
            Status   = [string]$x.capabilityStatus
        }
    }
    Write-AzSetupLog -Level Success "$(@($out).Count) license(s) found"
    return , @($out | Sort-Object Sku)
}

function New-ReportCloudConfig {
    <# Report config (JSON) for the Automation variable, built from the wizard. $Licenses: Key, Name, Threshold. #>
    param(
        [Parameter(Mandatory)]$Licenses,
        [string[]]$SortOrder = @(),
        [bool]$ReportEnabled = $true,
        [string[]]$ReportDays = @('Monday'),
        [int]$ReportHour = 8,
        [bool]$AlertEnabled = $true,
        [string]$TimeZone = 'W. Europe Standard Time'
    )
    $chart = [char]::ConvertFromUtf32(0x1F4CA)
    $siren = [char]::ConvertFromUtf32(0x1F6A8)
    $map = [ordered]@{}
    foreach ($l in $Licenses) { $map[$l.Key] = [ordered]@{ Name = $l.Name; Threshold = [int]$l.Threshold } }
    [ordered]@{
        TimeZone            = $TimeZone
        Report              = [ordered]@{ Enabled = $ReportEnabled; Days = @($ReportDays); Hour = $ReportHour; Title = "$chart M365 License Report" }
        Alert               = [ordered]@{ Enabled = $AlertEnabled; Title = "$siren M365 License Shortage" }
        IncludeUnmappedSkus = $false
        SortOrder           = @($SortOrder)
        Licenses            = $map
    } | ConvertTo-Json -Depth 10 -Compress
}

function ConvertTo-IanaTimeZone {
    param([string]$Id)
    if (-not $Id) { return 'UTC' }
    if ($Id.Contains('/') -or $Id -eq 'UTC') { return $Id }
    try {
        $iana = $null
        if ([TimeZoneInfo]::TryConvertWindowsIdToIanaId($Id, [ref]$iana)) { return $iana }
    } catch { $null = $_ }   # .NET Framework (PS 5.1) has no converter
    if ($script:IanaMap.ContainsKey($Id)) { return $script:IanaMap[$Id] }
    Write-AzSetupLog -Level Warn "No IANA name for time zone '$Id', schedule uses UTC (times may shift with daylight saving)."
    return 'UTC'
}

function Get-ScheduleRun {
    <#
        Next start of the schedule (slot series from ScheduleStartTime every ScheduleIntervalHours, in the report
        time zone) as ISO string with offset, plus the IANA time zone for the Automation schedule.
    #>
    param([Parameter(Mandatory)]$Settings)
    try { $tz = [TimeZoneInfo]::FindSystemTimeZoneById($Settings.ReportTimeZone) } catch { $tz = [TimeZoneInfo]::Local }
    $now = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $tz)
    $t = [TimeSpan]::Parse($(if ($Settings.ScheduleStartTime) { $Settings.ScheduleStartTime } else { '00:00' }))
    $interval = [math]::Max(1, [int]$Settings.ScheduleIntervalHours)
    $days = @($Settings.ScheduleWeekDays | Where-Object { $_ })
    $next = $now.Date.Add($t)
    if ($days.Count) {
        # Weekly: next listed day at the start time
        while ($next -le $now.AddMinutes(6) -or $days -notcontains $next.DayOfWeek.ToString()) { $next = $next.AddDays(1) }
    }
    else {
        while ($next -le $now.AddMinutes(6)) { $next = $next.AddHours($interval) }   # Automation needs >= 5 min lead time
    }
    $dto = New-Object DateTimeOffset($next, $tz.GetUtcOffset($next))
    $ianaTz = if ($Settings.ScheduleTimeZone) { $Settings.ScheduleTimeZone } else { ConvertTo-IanaTimeZone -Id $tz.Id }
    [PSCustomObject]@{ StartTime = $dto.ToString('yyyy-MM-ddTHH:mm:sszzz'); TimeZone = $ianaTz; Local = $next }
}

function Get-ScheduleProperty {
    <# Automation schedule properties: hourly series, or weekly on the report days (report only, no alerts). #>
    param([Parameter(Mandatory)]$Settings, [Parameter(Mandatory)]$Run)
    $days = @($Settings.ScheduleWeekDays | Where-Object { $_ })
    $p = @{ startTime = $Run.StartTime; timeZone = $Run.TimeZone; description = 'License check' }
    if ($days.Count) {
        $p.frequency = 'Week'; $p.interval = 1
        $p.advancedSchedule = @{ weekDays = $days }
    }
    else { $p.frequency = 'Hour'; $p.interval = [int]$Settings.ScheduleIntervalHours }
    return $p
}

function Get-ScheduleText {
    param([Parameter(Mandatory)]$Settings)
    $days = @($Settings.ScheduleWeekDays | Where-Object { $_ })
    if ($days.Count) { return "weekly on $($days -join ', ') at $($Settings.ScheduleStartTime)" }
    "every $($Settings.ScheduleIntervalHours) h from $($Settings.ScheduleStartTime)"
}

function Test-AzSetupPrerequisite {
    <# Returns one object per required module. #>
    foreach ($m in $script:RequiredModules) {
        [PSCustomObject]@{ Name = $m; Present = [bool](Get-Module -ListAvailable -Name $m) }
    }
}

function Install-AzSetupModule {
    param(
        [Parameter(Mandatory)][string[]]$Name,
        [string]$Repository = 'PSGallery'
    )
    # Pin the repository: several registered repos pointing to the gallery make Install-Module ambiguous
    $repo = Get-PSRepository -Name $Repository -ErrorAction SilentlyContinue
    if (-not $repo) {
        $repo = Get-PSRepository -ErrorAction SilentlyContinue |
            Where-Object { $_.SourceLocation -match 'powershellgallery\.com' } | Select-Object -First 1
    }
    if (-not $repo) { throw "No PowerShell Gallery repository registered. Run: Register-PSRepository -Default" }
    Write-AzSetupLog -Level Detail "Repository: $($repo.Name) ($($repo.SourceLocation))"

    foreach ($m in $Name) {
        Write-AzSetupLog "Installing $m for the current user (no admin rights needed)..."
        Install-Module -Name $m -Repository $repo.Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop -WarningAction SilentlyContinue
        Write-AzSetupLog -Level Success "$m installed"
    }
}

function ConvertTo-ReportCloudConfig {
    <# Non-secret part of the local config.json as JSON for the Automation variable. #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$TimeZone = 'Europe/Berlin'
    )
    if (-not (Test-Path $Path)) { throw "Config not found: $Path" }
    $src = Get-Content -Path $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $src.Licenses) { throw "No 'Licenses' section in $Path" }
    # TenantId, ClientId, certificate, webhook and file paths are intentionally not uploaded
    [ordered]@{
        TimeZone            = $TimeZone
        Report              = $src.Report
        Alert               = $src.Alert
        IncludeUnmappedSkus = [bool]$src.IncludeUnmappedSkus
        SortOrder           = @($src.SortOrder)
        Licenses            = $src.Licenses
    } | ConvertTo-Json -Depth 10 -Compress
}

#endregion

#region ARM helpers

function Get-ArmToken {
    $t = (Get-AzAccessToken -ResourceUrl 'https://management.azure.com/' -WarningAction SilentlyContinue).Token
    if ($t -is [securestring]) { $t = (New-Object System.Net.NetworkCredential('', $t)).Password }
    return $t
}

function ConvertFrom-JToken {
    <# Newtonsoft JToken -> PSCustomObject / array / value. #>
    param($Token)
    switch ($Token.Type.ToString()) {
        'Object' {
            $o = [ordered]@{}
            foreach ($prop in $Token.Properties()) { $o[$prop.Name] = ConvertFrom-JToken -Token $prop.Value }
            return [PSCustomObject]$o
        }
        'Array' {
            $list = New-Object System.Collections.Generic.List[object]
            foreach ($item in $Token) { $list.Add((ConvertFrom-JToken -Token $item)) }
            return , $list.ToArray()
        }
        'Null'      { return $null }
        'Undefined' { return $null }
        default     { return $Token.ToObject([object]) }
    }
}

function ConvertFrom-ArmJson {
    <#
        JSON -> objects. Windows PowerShell 5.1's ConvertFrom-Json / Invoke-RestMethod fail on some ARM responses
        (policy assignments, deployment validation: "Argument types do not match"); then Newtonsoft.Json is used,
        which Az.Accounts loads anyway. PowerShell 7 uses Newtonsoft in ConvertFrom-Json already.
    #>
    param([string]$Json)
    if ([string]::IsNullOrWhiteSpace($Json)) { return $null }
    if ($PSVersionTable.PSVersion.Major -ge 6) { return ($Json | ConvertFrom-Json) }
    try { return ($Json | ConvertFrom-Json) }
    catch {
        $parseError = $_
        if (-not ('Newtonsoft.Json.Linq.JToken' -as [type])) { throw $parseError }
        $reader = New-Object Newtonsoft.Json.JsonTextReader((New-Object System.IO.StringReader($Json)))
        $reader.DateParseHandling = [Newtonsoft.Json.DateParseHandling]::None   # keep dates as strings
        return (ConvertFrom-JToken -Token ([Newtonsoft.Json.Linq.JToken]::ReadFrom($reader)))
    }
}

function Invoke-Arm {
    <# Plain ARM REST call. Throws with the ARM error message and Data['StatusCode']. #>
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'PUT', 'POST', 'PATCH', 'DELETE')][string]$Method,
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$ApiVersion,
        $Body,
        [string]$ContentType = 'application/json; charset=utf-8',
        [switch]$Raw
    )
    $sep = if ($Path.Contains('?')) { '&' } else { '?' }
    $p = @{
        Method          = $Method
        Uri             = "https://management.azure.com$Path$($sep)api-version=$ApiVersion"
        Headers         = @{ Authorization = "Bearer $(Get-ArmToken)" }
        UseBasicParsing = $true
    }
    if ($null -ne $Body) {
        $text = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 20 -Compress }
        $p.Body        = [System.Text.Encoding]::UTF8.GetBytes($text)
        $p.ContentType = $ContentType
    }
    try {
        $resp = Invoke-WebRequest @p
    }
    catch {
        $code = 0
        if ($_.Exception.Response) { try { $code = [int]$_.Exception.Response.StatusCode } catch { $code = 0 } }
        $detail = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
        try {
            $j = ConvertFrom-ArmJson -Json $detail
            if ($j.error.message) { $detail = "$($j.error.code): $($j.error.message)" }
            elseif ($j.message) { $detail = "$($j.code): $($j.message)" }
        } catch { $null = $_ }
        if ($detail -match 'RequestDisallowedByPolicy') {
            $detail += ' -> Blocked by Azure Policy. Adjust name, region or tags to the policy and run again.'
        }
        $ex = New-Object System.Exception("$Method $($Path.Split('?')[0].Split('/')[-1]) failed ($code): $detail")
        $ex.Data['StatusCode'] = $code
        throw $ex
    }
    # Decode as UTF-8 ourselves: Windows PowerShell 5.1 assumes ISO-8859-1 when no charset is sent (job output)
    $text = [System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())
    if ($Raw) { return $text }
    return (ConvertFrom-ArmJson -Json $text)
}

function Test-Arm {
    param([string]$Path, [string]$ApiVersion)
    try { $null = Invoke-Arm -Method GET -Path $Path -ApiVersion $ApiVersion; return $true }
    catch {
        if ($_.Exception.Data['StatusCode'] -eq 404) { return $false }
        throw
    }
}

function Wait-Until {
    param([scriptblock]$Condition, [int]$TimeoutSec = 300, [int]$IntervalSec = 10, [string]$What)
    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    while ((Get-Date) -lt $deadline) {
        if (& $Condition) { return }
        Start-Sleep -Seconds $IntervalSec
    }
    throw "Timeout waiting for: $What"
}

function Get-RunbookVariableParam {
    <# Runbook parameters with the variable names (they follow the naming template). #>
    param($Settings)
    @{
        ConfigVariable  = $Settings.VarConfigName
        StateVariable   = $Settings.VarStateName
        WebhookVariable = $Settings.VarWebhookName
    }
}

function Get-AaPath {
    param($Settings)
    "/subscriptions/$($Settings.SubscriptionId)/resourceGroups/$($Settings.ResourceGroupName)/providers/Microsoft.Automation/automationAccounts/$($Settings.AutomationAccountName)"
}

#endregion

#region Sign-in

function Connect-AzSetup {
    <#
        Interactive Azure sign-in. Returns the account and the enabled subscriptions of the tenant.
        Process-scoped config: no interactive subscription picker (would hang in the wizard).
    #>
    param([string]$TenantId, [string]$SubscriptionId, [switch]$UseBrowser)
    Import-Module Az.Accounts -ErrorAction Stop
    try { $null = Update-AzConfig -LoginExperienceV2 Off -Scope Process -WarningAction SilentlyContinue } catch { $null = $_ }
    if ($UseBrowser) {
        try { $null = Update-AzConfig -EnableLoginByWam $false -Scope Process -WarningAction SilentlyContinue } catch { $null = $_ }
    }
    $p = @{ ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
    if ($TenantId)       { $p.Tenant = $TenantId }
    if ($SubscriptionId) { $p.Subscription = $SubscriptionId }
    Write-AzSetupLog 'Signing in to Azure...'
    $ctx = (Connect-AzAccount @p).Context
    $tid = $ctx.Tenant.Id
    $subs = @(Get-AzSubscription -TenantId $tid -WarningAction SilentlyContinue | Where-Object { $_.State -eq 'Enabled' } |
        Sort-Object Name | ForEach-Object { [PSCustomObject]@{ Id = $_.Id; Name = $_.Name } })
    Write-AzSetupLog -Level Success "Signed in as $($ctx.Account.Id) ($($subs.Count) subscription(s))"
    [PSCustomObject]@{ Account = $ctx.Account.Id; TenantId = $tid; Subscriptions = $subs }
}

function Select-AzSetupSubscription {
    param([Parameter(Mandatory)][string]$SubscriptionId, [string]$TenantId)
    $p = @{ Subscription = $SubscriptionId; WarningAction = 'SilentlyContinue' }
    if ($TenantId) { $p.Tenant = $TenantId }
    $null = Set-AzContext @p
}

#endregion

#region Deployment

function Set-AaVariable {
    # All variables encrypted ("Automation account variables should be encrypted" policy)
    param($Settings, [string]$Name, [string]$Value, [string]$Description)
    $body = @{
        name       = $Name
        properties = @{
            value       = ($Value | ConvertTo-Json -Compress)   # value must be a JSON literal
            isEncrypted = $true
            description = $Description
        }
    }
    $null = Invoke-Arm -Method PUT -Path "$(Get-AaPath $Settings)/variables/$Name" -ApiVersion $script:ApiAutomation -Body $body
}

function Install-LicenseReportAzure {
    <#
        Creates or updates the deployment. Idempotent: keeps the alert/report state.
        WebhookUrl as SecureString; ReportConfigJson from ConvertTo-ReportCloudConfig.
    #>
    param(
        [Parameter(Mandatory)]$Settings,
        [Parameter(Mandatory)][string]$RunbookFile,
        [Parameter(Mandatory)][string]$ReportConfigJson,
        [Parameter(Mandatory)][securestring]$WebhookUrl
    )
    $s = Set-AzLicReportName -Settings $Settings
    $bad = @(Test-AzLicReportName -Settings $s)
    if ($bad.Count) { throw "Invalid names: $($bad -join '; ')" }
    $aaPath = Get-AaPath $s
    if (-not (Test-Path $RunbookFile)) { throw "Runbook file not found: $RunbookFile" }
    Select-AzSetupSubscription -SubscriptionId $s.SubscriptionId -TenantId $s.TenantId

    Write-AzSetupLog -Level Step 'Resource provider Microsoft.Automation'
    $rpState = (Get-AzResourceProvider -ProviderNamespace Microsoft.Automation | Select-Object -First 1).RegistrationState
    if ($rpState -ne 'Registered') {
        Write-AzSetupLog 'Registering (one-time, takes a few minutes)...'
        $null = Register-AzResourceProvider -ProviderNamespace Microsoft.Automation
        Wait-Until -What 'provider registration' -TimeoutSec 600 -Condition {
            (Get-AzResourceProvider -ProviderNamespace Microsoft.Automation | Select-Object -First 1).RegistrationState -eq 'Registered'
        }
    }
    Write-AzSetupLog -Level Success 'Registered'

    Write-AzSetupLog -Level Step "Resource group $($s.ResourceGroupName)"
    # Tags are optional: empty in open environments, filled where a policy requires them
    $tagHash = @{}
    if ($s.Tags) { foreach ($k in $s.Tags.Keys) { $tagHash[$k] = [string]$s.Tags[$k] } }
    if ($tagHash.Count) { Write-AzSetupLog -Level Detail "Tags: $(($tagHash.Keys | ForEach-Object { "$_=$($tagHash[$_])" }) -join ', ')" }
    else { Write-AzSetupLog -Level Detail 'Tags: none' }
    if (-not (Get-AzResourceGroup -Name $s.ResourceGroupName -ErrorAction SilentlyContinue)) {
        $rgParams = @{ Name = $s.ResourceGroupName; Location = $s.Location }
        if ($tagHash.Count) { $rgParams.Tag = $tagHash }
        $null = New-AzResourceGroup @rgParams
        Write-AzSetupLog -Level Success 'Created'
    }
    else {
        if ($tagHash.Count) {
            # Merge: existing tags stay, the installer's tags are set/updated
            $rgPath = "/subscriptions/$($s.SubscriptionId)/resourceGroups/$($s.ResourceGroupName)"
            $null = Invoke-Arm -Method PATCH -Path "$rgPath/providers/Microsoft.Resources/tags/default" -ApiVersion '2021-04-01' `
                -Body @{ operation = 'Merge'; properties = @{ tags = $tagHash } }
            Write-AzSetupLog -Level Success 'Exists, tags updated'
        }
        else { Write-AzSetupLog -Level Success 'Exists' }
    }

    Write-AzSetupLog -Level Step "Automation account $($s.AutomationAccountName)"
    $aaBody = @{
        location   = $s.Location
        tags       = $tagHash
        identity   = @{ type = 'SystemAssigned' }
        properties = @{
            sku                 = @{ name = 'Basic' }
            publicNetworkAccess = (-not $s.DisablePublicNetworkAccess)
            disableLocalAuth    = [bool]$s.DisableLocalAuth
        }
    }
    $null = Invoke-Arm -Method PUT -Path $aaPath -ApiVersion $script:ApiAutomation -Body $aaBody
    $script:MiPrincipalId = $null
    Wait-Until -What 'managed identity' -Condition {
        $aa = Invoke-Arm -Method GET -Path $aaPath -ApiVersion $script:ApiAutomation
        $script:MiPrincipalId = $aa.identity.principalId
        [bool]$script:MiPrincipalId
    }
    $principalId = $script:MiPrincipalId
    Write-AzSetupLog -Level Success "Managed identity $principalId"
    Write-AzSetupLog -Level Detail "Public network access: $(-not $s.DisablePublicNetworkAccess), local auth disabled: $([bool]$s.DisableLocalAuth)"

    Write-AzSetupLog -Level Step "Runtime environment $($s.RuntimeEnvName) (PowerShell $($s.PowerShellVersion))"
    $rtBody = @{
        location   = $s.Location
        tags       = $tagHash
        properties = @{
            runtime         = @{ language = 'PowerShell'; version = $s.PowerShellVersion }
            defaultPackages = @{ Az = $s.AzPackageVersion }
        }
    }
    $null = Invoke-Arm -Method PUT -Path "$aaPath/runtimeEnvironments/$($s.RuntimeEnvName)" -ApiVersion $script:ApiRuntime -Body $rtBody
    Write-AzSetupLog -Level Success 'Ready'

    Write-AzSetupLog -Level Step "Runbook $($s.RunbookName)"
    $rbPath = "$aaPath/runbooks/$($s.RunbookName)"
    $rbBody = @{
        location   = $s.Location
        tags       = $tagHash
        properties = @{
            runbookType        = 'PowerShell'
            runtimeEnvironment = $s.RuntimeEnvName
            logProgress        = $false
            logVerbose         = $false
            description        = 'Posts M365 license report and shortage alerts to Teams'
        }
    }
    $null = Invoke-Arm -Method PUT -Path $rbPath -ApiVersion $script:ApiRuntime -Body $rbBody
    $content = Get-Content -Path $RunbookFile -Raw -Encoding UTF8
    $null = Invoke-Arm -Method PUT -Path "$rbPath/draft/content" -ApiVersion $script:ApiRuntime -Body $content -ContentType 'text/powershell; charset=utf-8'
    Start-Sleep -Seconds 5
    $null = Invoke-Arm -Method POST -Path "$rbPath/publish" -ApiVersion $script:ApiRuntime
    Wait-Until -What 'runbook publish' -TimeoutSec 180 -IntervalSec 5 -Condition {
        (Invoke-Arm -Method GET -Path $rbPath -ApiVersion $script:ApiRuntime).properties.state -eq 'Published'
    }
    Write-AzSetupLog -Level Success 'Published'

    Write-AzSetupLog -Level Step 'Automation variables (encrypted)'
    $plain = (New-Object System.Net.NetworkCredential('', $WebhookUrl)).Password.Trim()
    if ($plain -notmatch '^https://\S+$') { throw 'Webhook URL must start with https:// and contain no spaces.' }
    Set-AaVariable -Settings $s -Name $s.VarConfigName  -Value $ReportConfigJson -Description 'Report config (JSON)'
    Set-AaVariable -Settings $s -Name $s.VarWebhookName -Value $plain            -Description 'Teams Workflows webhook URL'
    $plain = $null
    if (-not (Test-Arm -Path "$aaPath/variables/$($s.VarStateName)" -ApiVersion $script:ApiAutomation)) {
        Set-AaVariable -Settings $s -Name $s.VarStateName -Value '{}' -Description 'Runbook state (JSON), written by the runbook'
        Write-AzSetupLog -Level Success 'Config, webhook and state created'
    }
    else { Write-AzSetupLog -Level Success 'Config and webhook updated, state kept' }

    Write-AzSetupLog -Level Step "Schedule $($s.ScheduleName) ($(Get-ScheduleText -Settings $s))"
    $schPath = "$aaPath/schedules/$($s.ScheduleName)"
    # Recreate on every run so interval and start time changes take effect (schedules are immutable)
    $links = @((Invoke-Arm -Method GET -Path "$aaPath/jobSchedules" -ApiVersion $script:ApiAutomation).value |
        Where-Object { $_.properties.schedule.name -eq $s.ScheduleName })
    foreach ($l in $links) { $null = Invoke-Arm -Method DELETE -Path "$aaPath/jobSchedules/$($l.properties.jobScheduleId)" -ApiVersion $script:ApiAutomation }
    if (Test-Arm -Path $schPath -ApiVersion $script:ApiAutomation) {
        $null = Invoke-Arm -Method DELETE -Path $schPath -ApiVersion $script:ApiAutomation
    }
    $run = Get-ScheduleRun -Settings $s
    $schBody = @{
        name       = $s.ScheduleName
        properties = (Get-ScheduleProperty -Settings $s -Run $run)
    }
    $null = Invoke-Arm -Method PUT -Path $schPath -ApiVersion $script:ApiAutomation -Body $schBody
    $jsBody = @{ properties = @{ schedule = @{ name = $s.ScheduleName }; runbook = @{ name = $s.RunbookName }; parameters = (Get-RunbookVariableParam $s) } }
    $null = Invoke-Arm -Method PUT -Path "$aaPath/jobSchedules/$([guid]::NewGuid())" -ApiVersion $script:ApiAutomation -Body $jsBody
    Write-AzSetupLog -Level Success "First run $($run.StartTime) ($($run.TimeZone)), then $(Get-ScheduleText -Settings $s)"

    Grant-LicenseReportGraphRole -Settings $s -PrincipalId $principalId

    Write-AzSetupLog -Level Step 'Deployment finished'
    [PSCustomObject]@{
        PrincipalId = $principalId
        PortalUrl   = Get-LicenseReportPortalUrl -Settings $s
    }
}

function Get-GraphToken {
    <# Graph token from the existing Azure sign-in (no Microsoft.Graph module: its Azure.Core conflicts with Az.Accounts). #>
    $t = (Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com/' -WarningAction SilentlyContinue).Token
    if ($t -is [securestring]) { $t = (New-Object System.Net.NetworkCredential('', $t)).Password }
    return $t
}

function Invoke-GraphRest {
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST')][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        $Body
    )
    $full = if ($Uri -match '^https://') { $Uri } else { "https://graph.microsoft.com/v1.0/$Uri" }
    $p = @{ Method = $Method; Uri = $full; Headers = @{ Authorization = "Bearer $(Get-GraphToken)" }; UseBasicParsing = $true }
    if ($null -ne $Body) {
        $p.Body = [System.Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 10 -Compress))
        $p.ContentType = 'application/json; charset=utf-8'
    }
    try { $resp = Invoke-WebRequest @p }
    catch {
        $code = 0
        if ($_.Exception.Response) { try { $code = [int]$_.Exception.Response.StatusCode } catch { $code = 0 } }
        $detail = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
        try { $j = ConvertFrom-ArmJson -Json $detail; if ($j.error.message) { $detail = "$($j.error.code): $($j.error.message)" } } catch { $null = $_ }
        if ($code -eq 403) { $detail += ' -> Your account needs Privileged Role Administrator or Global Administrator in Entra ID.' }
        $ex = New-Object System.Exception("Graph $Method $($Uri.Split('?')[0]) failed ($code): $detail")
        $ex.Data['StatusCode'] = $code
        throw $ex
    }
    return (ConvertFrom-ArmJson -Json ([System.Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray())))
}

function Grant-LicenseReportGraphRole {
    <#
        Graph application permissions for the managed identity. Uses the Azure sign-in (Graph token of
        Azure PowerShell), so no second sign-in and no Microsoft.Graph module are needed.
    #>
    param([Parameter(Mandatory)]$Settings, [Parameter(Mandatory)][string]$PrincipalId)
    Write-AzSetupLog -Level Step "Graph app roles: $($Settings.GraphAppRoles -join ', ')"

    $graphSp = Invoke-GraphRest -Method GET -Uri "servicePrincipals(appId='$($script:GraphAppId)')?`$select=id,appRoles"

    # MI service principal can take a moment to replicate
    Wait-Until -What 'managed identity service principal in Entra' -TimeoutSec 300 -Condition {
        try { $null = Invoke-GraphRest -Method GET -Uri "servicePrincipals/$PrincipalId"; $true }
        catch { if ($_.Exception.Data['StatusCode'] -eq 403) { throw }; $false }
    }
    $assigned = @((Invoke-GraphRest -Method GET -Uri "servicePrincipals/$PrincipalId/appRoleAssignments").value)

    foreach ($roleName in $Settings.GraphAppRoles) {
        $role = $graphSp.appRoles | Where-Object { $_.value -eq $roleName -and $_.allowedMemberTypes -contains 'Application' }
        if (-not $role) { throw "Graph app role not found: $roleName" }
        if ($assigned | Where-Object { $_.appRoleId -eq $role.id -and $_.resourceId -eq $graphSp.id }) {
            Write-AzSetupLog -Level Success "$roleName already assigned"
            continue
        }
        $body = @{ principalId = $PrincipalId; resourceId = $graphSp.id; appRoleId = $role.id }
        $null = Invoke-GraphRest -Method POST -Uri "servicePrincipals/$PrincipalId/appRoleAssignments" -Body $body
        Write-AzSetupLog -Level Success "$roleName assigned"
    }
}

function Start-LicenseReportAzureJob {
    <# Starts a runbook job and waits for it. Returns status and output text. #>
    param(
        [Parameter(Mandatory)]$Settings,
        [switch]$ForceReport,
        [switch]$DryRun,
        [int]$TimeoutSec = 900
    )
    $Settings = Set-AzLicReportName -Settings $Settings
    Select-AzSetupSubscription -SubscriptionId $Settings.SubscriptionId -TenantId $Settings.TenantId
    $aaPath  = Get-AaPath $Settings
    $jobPath = "$aaPath/jobs/$([guid]::NewGuid())"
    $params  = Get-RunbookVariableParam $Settings
    if ($ForceReport) { $params.ForceReport = 'true' }
    if ($DryRun)      { $params.DryRun = 'true' }
    Write-AzSetupLog -Level Step "Runbook job (ForceReport=$([bool]$ForceReport), DryRun=$([bool]$DryRun))"
    $body = @{ properties = @{ runbook = @{ name = $Settings.RunbookName }; parameters = $params; runOn = '' } }
    $null = Invoke-Arm -Method PUT -Path $jobPath -ApiVersion $script:ApiRuntime -Body $body

    $final = 'Completed', 'Failed', 'Stopped', 'Suspended'
    $script:JobStatus = ''
    $script:JobLast = ''
    Wait-Until -What 'runbook job' -TimeoutSec $TimeoutSec -IntervalSec 15 -Condition {
        $script:JobStatus = (Invoke-Arm -Method GET -Path $jobPath -ApiVersion $script:ApiRuntime).properties.status
        if ($script:JobStatus -ne $script:JobLast) {
            Write-AzSetupLog -Level Detail "Status: $($script:JobStatus)"
            $script:JobLast = $script:JobStatus
        }
        $final -contains $script:JobStatus
    }
    $output = ''
    try { $output = [string](Invoke-Arm -Method GET -Path "$jobPath/output" -ApiVersion $script:ApiRuntime -Raw) } catch { $output = "Could not read job output: $($_.Exception.Message)" }
    foreach ($line in ($output -split "`r?`n" | Where-Object { $_ })) { Write-AzSetupLog -Level Detail $line }

    if ($script:JobStatus -eq 'Completed') { Write-AzSetupLog -Level Success 'Job completed' }
    else {
        try {
            $streams = @((Invoke-Arm -Method GET -Path "$jobPath/streams" -ApiVersion $script:ApiAutomation).value |
                Where-Object { $_.properties.streamType -in 'Warning', 'Error' })
            foreach ($st in $streams) { Write-AzSetupLog -Level Warn "$($st.properties.streamType): $($st.properties.summary)" }
        } catch { $null = $_ }
        Write-AzSetupLog -Level Warn "Job $($script:JobStatus). Check the job streams in the portal. A Graph 403 right after setup is role propagation: wait a few minutes and run the job again."
    }
    [PSCustomObject]@{ Status = $script:JobStatus; Output = $output }
}

function Get-LicenseReportPortalUrl {
    param([Parameter(Mandatory)]$Settings)
    $Settings = Set-AzLicReportName -Settings $Settings
    "https://portal.azure.com/#@$($Settings.TenantId)/resource/subscriptions/$($Settings.SubscriptionId)/resourceGroups/$($Settings.ResourceGroupName)/overview"
}

#endregion

#region Teardown

function Remove-LicenseReportAzure {
    <#
        Deletes the resource group. The managed identity and its Graph app role go with the account.
        The caller confirms. Returns what is left in the subscription.
    #>
    param([Parameter(Mandatory)]$Settings)
    $s = Set-AzLicReportName -Settings $Settings
    Select-AzSetupSubscription -SubscriptionId $s.SubscriptionId -TenantId $s.TenantId

    Write-AzSetupLog -Level Step "Resource group $($s.ResourceGroupName)"
    if (Get-AzResourceGroup -Name $s.ResourceGroupName -ErrorAction SilentlyContinue) {
        foreach ($r in @(Get-AzResource -ResourceGroupName $s.ResourceGroupName)) {
            Write-AzSetupLog -Level Detail "$($r.ResourceType)  $($r.Name)"
        }
        Write-AzSetupLog 'Deleting (takes a few minutes)...'
        $null = Remove-AzResourceGroup -Name $s.ResourceGroupName -Force
        if (Get-AzResourceGroup -Name $s.ResourceGroupName -ErrorAction SilentlyContinue) {
            throw "Resource group $($s.ResourceGroupName) still exists."
        }
        Write-AzSetupLog -Level Success 'Deleted (managed identity and Graph app role removed with it)'
    }
    else { Write-AzSetupLog -Level Success 'Not found, nothing to delete' }

    Write-AzSetupLog -Level Step 'Remaining resources in the subscription'
    $left = @(Get-AzResource)
    if ($left.Count -eq 0) { Write-AzSetupLog -Level Success 'None. Nothing left that can generate cost.' }
    else {
        foreach ($r in $left) { Write-AzSetupLog -Level Warn "$($r.ResourceGroupName) / $($r.ResourceType) / $($r.Name)" }
    }
    return , $left
}

function Stop-AzSetupSubscription {
    <# Cancels the subscription (disabled now, deleted by Azure after up to 90 days). Caller confirms. #>
    param([Parameter(Mandatory)][string]$SubscriptionId)
    Write-AzSetupLog -Level Step "Cancel subscription $SubscriptionId"
    $null = Invoke-Arm -Method POST -Path "/subscriptions/$SubscriptionId/providers/Microsoft.Subscription/cancel" -ApiVersion $script:ApiSubscription
    Write-AzSetupLog -Level Success 'Cancelled. Next: wait for the final invoice, then detach and delete the card.'
}

#endregion

#region Policy awareness (real assignments of the target subscription)

function Get-ArmParamValue {
    <# Value of an assignment/definition parameter object ({ name: { value } }). #>
    param($Parameters, [string]$Name)
    if (-not $Parameters) { return $null }
    $p = $Parameters.PSObject.Properties[$Name]
    if ($p) { return $p.Value.value }
    return $null
}

function Resolve-PolicySetParam {
    <# Resolves "[parameters('x')]" of a policy set member against the assignment and the set defaults. #>
    param($Value, $AssignmentParams, $SetParams)
    if ($Value -is [string] -and $Value -match "^\[parameters\('([^']+)'\)\]$") {
        $name = $Matches[1]
        $v = Get-ArmParamValue -Parameters $AssignmentParams -Name $name
        if ($null -ne $v) { return $v }
        if ($SetParams -and $SetParams.PSObject.Properties[$name]) { return $SetParams.PSObject.Properties[$name].Value.defaultValue }
        return $null
    }
    return $Value
}

function Resolve-PolicyValue {
    <# Resolves "[parameters('x')]" against the assignment values and the definition defaults. #>
    param($Value, [hashtable]$Params, $DefParams)
    if ($Value -is [string] -and $Value -match "^\[parameters\('([^']+)'\)\]$") {
        $n = $Matches[1]
        if ($Params -and $Params.ContainsKey($n) -and $null -ne $Params[$n]) { return $Params[$n] }
        if ($DefParams -and $DefParams.PSObject.Properties[$n]) { return $DefParams.PSObject.Properties[$n].Value.defaultValue }
        return $null
    }
    return $Value
}

function Get-PolicyNamingRule {
    <#
        Extracts naming rules from a (custom) policy definition: allOf of "type equals/in X" and
        "name notLike/notMatch/like/match P" with effect Deny. Covers the usual naming-convention policies.
    #>
    param($Definition, [hashtable]$Params, [string]$AssignmentName)
    $rule = $Definition.properties.policyRule
    if (-not $rule) { return }
    $dp = $Definition.properties.parameters
    $effect = [string](Resolve-PolicyValue -Value $rule.PSObject.Properties['then'].Value.effect -Params $Params -DefParams $dp)
    if ($effect -notin 'Deny', 'deny') { return }
    $cond = $rule.PSObject.Properties['if'].Value
    $leaves = @($cond)
    if ($cond.allOf) { $leaves = @($cond.allOf) }
    $types = @(); $conds = @()
    foreach ($l in $leaves) {
        if (-not $l.field) { continue }
        if ($l.field -eq 'type') {
            if ($null -ne $l.equals) { $types += [string](Resolve-PolicyValue -Value $l.equals -Params $Params -DefParams $dp) }
            elseif ($null -ne $l.in) { $types += @(Resolve-PolicyValue -Value $l.in -Params $Params -DefParams $dp) }
        }
        elseif ($l.field -eq 'name') {
            foreach ($op in 'notLike', 'like', 'notMatch', 'match', 'notMatchInsensitively', 'matchInsensitively') {
                if ($null -ne $l.$op) { $conds += @{ Op = $op; Pattern = [string](Resolve-PolicyValue -Value $l.$op -Params $Params -DefParams $dp) } }
            }
        }
    }
    foreach ($c in $conds) {
        if ($c.Pattern) { [PSCustomObject]@{ Types = @($types | Where-Object { $_ }); Op = $c.Op; Pattern = $c.Pattern; Policy = $AssignmentName } }
    }
}

function Test-PolicyNamePattern {
    <# True if the name is allowed by the rule (deny happens when the condition is true). #>
    param([string]$Name, [string]$Op, [string]$Pattern)
    $esc = ''
    switch -Regex ($Op) {
        'like' {
            # Azure 'like': only * is a wildcard, case-insensitive
            $esc = '^' + ([regex]::Escape($Pattern) -replace '\\\*', '.*') + '$'
            $hit = $Name -match $esc
        }
        'match' {
            # Azure 'match': # = digit, ? = letter, . = any character, rest literal
            $sb = New-Object System.Text.StringBuilder
            foreach ($ch in $Pattern.ToCharArray()) {
                switch ($ch) {
                    '#' { $null = $sb.Append('\d') }
                    '?' { $null = $sb.Append('[A-Za-z]') }
                    '.' { $null = $sb.Append('.') }
                    default { $null = $sb.Append([regex]::Escape([string]$ch)) }
                }
            }
            $rx = '^' + $sb.ToString() + '$'
            $hit = if ($Op -match 'Insensitively') { $Name -imatch $rx } else { $Name -cmatch $rx }
        }
    }
    # notLike / notMatch: denied when NOT matching -> allowed when matching
    if ($Op -like 'not*') { return [bool]$hit }
    return -not [bool]$hit
}

function Get-PolicyAssignmentMember {
    <# Definitions behind an assignment (one, or all of an initiative) with resolved parameter values. #>
    param($Assignment)
    $result = New-Object System.Collections.Generic.List[object]
    $aParams = $Assignment.properties.parameters
    $defId = [string]$Assignment.properties.policyDefinitionId
    if ($defId -match '/policySetDefinitions/') {
        $set = $null
        try { $set = Invoke-Arm -Method GET -Path $defId -ApiVersion $script:ApiPolicy }
        catch { Write-AzSetupLog -Level Detail "Initiative $defId not readable, skipped" }
        if ($null -eq $set) { return , $result }
        foreach ($m in @($set.properties.policyDefinitions)) {
            $resolved = @{}
            if ($m.parameters) {
                foreach ($pp in $m.parameters.PSObject.Properties) {
                    $resolved[$pp.Name] = Resolve-PolicySetParam -Value $pp.Value.value -AssignmentParams $aParams -SetParams $set.properties.parameters
                }
            }
            $result.Add(@{ Id = [string]$m.policyDefinitionId; Params = $resolved })
        }
    }
    else {
        $resolved = @{}
        if ($aParams) {
            foreach ($pp in $aParams.PSObject.Properties) { $resolved[$pp.Name] = $pp.Value.value }
        }
        $result.Add(@{ Id = $defId; Params = $resolved })
    }
    return , $result
}

function Get-PolicyDefinitionCached {
    param([string]$Id, [hashtable]$Cache)
    if (-not $Cache.ContainsKey($Id)) {
        $def = $null
        try { $def = Invoke-Arm -Method GET -Path $Id -ApiVersion $script:ApiPolicy }
        catch { Write-AzSetupLog -Level Detail "Definition $Id not readable" }
        $Cache[$Id] = $def
    }
    return $Cache[$Id]
}

function Get-AzPolicyRequirement {
    <#
        Reads the policy assignments that apply to the subscription (incl. inherited from management groups
        and inside initiatives) and returns what the installer can pre-fill or check: required tags,
        allowed regions, naming rules. Everything else is covered by Test-LicenseReportPreflight.
        Written in plain statements: Windows PowerShell 5.1 fails to compile some constructs here
        ("Argument types do not match").
    #>
    param([Parameter(Mandatory)]$Settings)
    Select-AzSetupSubscription -SubscriptionId $Settings.SubscriptionId -TenantId $Settings.TenantId

    # Well-known built-in definitions
    $tagDefs    = @('96670d01-0a4d-4649-9c89-2d3abc0a5025', '871b6d14-10aa-478d-b590-94f262ecfa99')   # require a tag
    $tagValDefs = @('8ce3da23-7156-49e4-b145-24f95f9dcb46', '1e30110a-5ceb-460c-a204-c1c3969c6d62')   # require a tag and its value
    $locDefs    = @('e56962a6-4747-49cd-b67b-bf8b01975c4c', 'e765b5de-1225-4ba3-bd56-1ac6695af988')   # allowed locations

    $tags      = [ordered]@{}
    $locations = New-Object System.Collections.Generic.List[string]
    $locSet    = $false
    $locSrc    = New-Object System.Collections.Generic.List[string]
    $naming    = New-Object System.Collections.Generic.List[object]
    $sources   = New-Object System.Collections.Generic.List[string]
    $defCache  = @{}

    $scope = "/subscriptions/$($Settings.SubscriptionId)"
    $resp = Invoke-Arm -Method GET -Path "$scope/providers/Microsoft.Authorization/policyAssignments?`$filter=atScope()" -ApiVersion $script:ApiPolicy
    $assignments = @($resp.value)
    Write-AzSetupLog -Level Detail "$($assignments.Count) policy assignment(s) apply to this subscription"

    foreach ($a in $assignments) {
        if ([string]$a.properties.enforcementMode -eq 'DoNotEnforce') { continue }
        $aName = [string]$a.properties.displayName
        if (-not $aName) { $aName = [string]$a.name }

        foreach ($m in (Get-PolicyAssignmentMember -Assignment $a)) {
            $guid = (([string]$m.Id) -split '/')[-1].ToLowerInvariant()
            $effect = [string]$m.Params['effect']
            if ($effect -eq 'Disabled' -or $effect -eq 'Audit') { continue }

            # Custom definitions (subscription / management group): naming rules
            if ($m.Id -match '^/(subscriptions|providers/Microsoft\.Management)/') {
                $def = Get-PolicyDefinitionCached -Id $m.Id -Cache $defCache
                if ($def) {
                    foreach ($nr in @(Get-PolicyNamingRule -Definition $def -Params $m.Params -AssignmentName $aName)) {
                        if (-not $nr) { continue }
                        $naming.Add($nr)
                        $what = 'all types'
                        if ($nr.Types.Count) { $what = (@($nr.Types | ForEach-Object { ($_ -split '/')[-1] })) -join ', ' }
                        $sources.Add("Naming: $what $($nr.Op) '$($nr.Pattern)' ($aName)")
                    }
                }
                continue
            }

            $tagName = [string]$m.Params['tagName']
            if ($tagDefs -contains $guid -and $tagName) {
                if (-not $tags.Contains($tagName)) { $tags[$tagName] = '' }
                $sources.Add("Tag '$tagName' required ($aName)")
            }
            elseif ($tagValDefs -contains $guid -and $tagName) {
                $tags[$tagName] = [string]$m.Params['tagValue']
                $sources.Add("Tag '$tagName=$($m.Params['tagValue'])' required ($aName)")
            }
            elseif ($locDefs -contains $guid -and $m.Params['listOfAllowedLocations']) {
                $list = New-Object System.Collections.Generic.List[string]
                foreach ($l in @($m.Params['listOfAllowedLocations'])) { $list.Add(([string]$l).ToLowerInvariant()) }
                if (-not $locSet) {
                    foreach ($l in $list) { $locations.Add($l) }
                    $locSet = $true
                }
                else {
                    # Intersection of all location policies
                    foreach ($l in @($locations.ToArray())) { if (-not $list.Contains($l)) { $null = $locations.Remove($l) } }
                }
                $sources.Add("Allowed regions: $($list -join ', ') ($aName)")
                $locSrc.Add("$aName`: $($list -join ', ')")
            }
        }
    }
    $unique = @($sources | Select-Object -Unique)
    foreach ($line in $unique) { Write-AzSetupLog -Level Detail $line }
    [PSCustomObject]@{
        RequiredTags     = $tags
        NamingRules      = $naming.ToArray()
        AllowedLocations = $locations.ToArray()
        LocationSources  = $locSrc.ToArray()
        AssignmentCount  = $assignments.Count
        Findings         = $unique
    }
}

function Test-AzPolicyNaming {
    <# Checks the planned names against detected naming rules. Returns findings (empty = OK). #>
    param([Parameter(Mandatory)]$Settings, $NamingRules)
    $map = [ordered]@{
        ResourceGroupName     = 'Microsoft.Resources/subscriptions/resourceGroups'
        AutomationAccountName = 'Microsoft.Automation/automationAccounts'
        RuntimeEnvName        = 'Microsoft.Automation/automationAccounts/runtimeEnvironments'
        RunbookName           = 'Microsoft.Automation/automationAccounts/runbooks'
        ScheduleName          = 'Microsoft.Automation/automationAccounts/schedules'
        VarConfigName         = 'Microsoft.Automation/automationAccounts/variables'
        VarStateName          = 'Microsoft.Automation/automationAccounts/variables'
        VarWebhookName        = 'Microsoft.Automation/automationAccounts/variables'
    }
    foreach ($k in $map.Keys) {
        $name = [string]$Settings[$k]
        foreach ($r in @($NamingRules)) {
            if (-not $r) { continue }
            if ($r.Types.Count -and -not ($r.Types | Where-Object { $_ -eq $map[$k] })) { continue }
            if (-not (Test-PolicyNamePattern -Name $name -Op $r.Op -Pattern $r.Pattern)) {
                $need = if ($r.Op -like 'not*') { "must match '$($r.Pattern)'" } else { "must not match '$($r.Pattern)'" }
                "$name $need (policy: $($r.Policy))"
            }
        }
    }
}

function Get-PreflightTemplate {
    <# Subscription-scope ARM template with the same resources the installer creates (for validation only). #>
    param([Parameter(Mandatory)]$Settings)
    $s = $Settings
    $tags = @{}
    if ($s.Tags) { foreach ($k in $s.Tags.Keys) { $tags[$k] = [string]$s.Tags[$k] } }
    $aa = $s.AutomationAccountName
    $run = Get-ScheduleRun -Settings $s
    $inner = @(
        @{
            type = 'Microsoft.Automation/automationAccounts'; apiVersion = $script:ApiAutomation; name = $aa
            location = $s.Location; tags = $tags; identity = @{ type = 'SystemAssigned' }
            properties = @{ sku = @{ name = 'Basic' }; publicNetworkAccess = (-not $s.DisablePublicNetworkAccess); disableLocalAuth = [bool]$s.DisableLocalAuth }
        }
        @{
            type = 'Microsoft.Automation/automationAccounts/runtimeEnvironments'; apiVersion = $script:ApiRuntime
            name = "$aa/$($s.RuntimeEnvName)"; location = $s.Location; tags = $tags
            dependsOn = @("[resourceId('Microsoft.Automation/automationAccounts', '$aa')]")
            properties = @{ runtime = @{ language = 'PowerShell'; version = $s.PowerShellVersion }; defaultPackages = @{ Az = $s.AzPackageVersion } }
        }
        @{
            type = 'Microsoft.Automation/automationAccounts/runbooks'; apiVersion = $script:ApiRuntime
            name = "$aa/$($s.RunbookName)"; location = $s.Location; tags = $tags
            dependsOn = @("[resourceId('Microsoft.Automation/automationAccounts/runtimeEnvironments', '$aa', '$($s.RuntimeEnvName)')]")
            properties = @{ runbookType = 'PowerShell'; runtimeEnvironment = $s.RuntimeEnvName }
        }
        @{
            type = 'Microsoft.Automation/automationAccounts/schedules'; apiVersion = $script:ApiAutomation
            name = "$aa/$($s.ScheduleName)"
            dependsOn = @("[resourceId('Microsoft.Automation/automationAccounts', '$aa')]")
            properties = (Get-ScheduleProperty -Settings $s -Run $run)
        }
    )
    foreach ($v in $s.VarConfigName, $s.VarStateName, $s.VarWebhookName) {
        $inner += @{
            type = 'Microsoft.Automation/automationAccounts/variables'; apiVersion = $script:ApiAutomation
            name = "$aa/$v"
            dependsOn = @("[resourceId('Microsoft.Automation/automationAccounts', '$aa')]")
            properties = @{ value = '"preflight"'; isEncrypted = $true }
        }
    }
    $rg = @{ type = 'Microsoft.Resources/resourceGroups'; apiVersion = '2022-09-01'; name = $s.ResourceGroupName; location = $s.Location; tags = $tags }
    $nested = @{
        type = 'Microsoft.Resources/deployments'; apiVersion = '2022-09-01'; name = 'licreport-preflight-inner'
        resourceGroup = $s.ResourceGroupName
        dependsOn = @("[resourceId('Microsoft.Resources/resourceGroups', '$($s.ResourceGroupName)')]")
        properties = @{
            mode                      = 'Incremental'
            # inner: resourceId()/dependsOn inside the nested template refer to its own resources
            expressionEvaluationOptions = @{ scope = 'inner' }
            template                  = @{ '$schema' = 'https://schema.management.azure.com/schemas/2019-04-01/deploymentTemplate.json#'; contentVersion = '1.0.0.0'; resources = $inner }
        }
    }
    @{
        '$schema'      = 'https://schema.management.azure.com/schemas/2018-05-01/subscriptionDeploymentTemplate.json#'
        contentVersion = '1.0.0.0'
        resources      = @($rg, $nested)
    }
}

function Get-PolicyViolation {
    <# Collects RequestDisallowedByPolicy entries from an ARM error tree (recursive). #>
    param($ErrorObject)
    if (-not $ErrorObject) { return }
    if ($ErrorObject.code -eq 'RequestDisallowedByPolicy') {
        $res = ''
        if ([string]$ErrorObject.message -match "Resource '([^']+)'") { $res = $Matches[1] }
        $policy = ''
        foreach ($ai in @($ErrorObject.additionalInfo)) {
            if ($ai -and $ai.type -eq 'PolicyViolation' -and $ai.info) {
                $policy = [string]$ai.info.policyAssignmentDisplayName
                if (-not $policy) { $policy = [string]$ai.info.policyDefinitionDisplayName }
            }
        }
        [PSCustomObject]@{ Resource = $res; Policy = $policy; Message = [string]$ErrorObject.message }
    }
    foreach ($d in @($ErrorObject.details)) { if ($d) { Get-PolicyViolation -ErrorObject $d } }
}

function Test-LicenseReportPreflight {
    <#
        Asks Azure to validate the deployment (same as "Review + create" in the portal) without creating anything.
        Deny policies of the subscription - also custom rules like naming conventions - show up here.
        Returns Status: Passed | Blocked | Inconclusive, plus the violations.
    #>
    param([Parameter(Mandatory)]$Settings)
    try {
        $s = Set-AzLicReportName -Settings $Settings
        Select-AzSetupSubscription -SubscriptionId $s.SubscriptionId -TenantId $s.TenantId
        Write-AzSetupLog -Level Step 'Pre-flight check (Azure validates against the assigned policies, nothing is created)'
        # Automation account names are unique per subscription: an account in another resource group blocks the deployment
        $conflict = @(Get-AzResource -ResourceType 'Microsoft.Automation/automationAccounts' -Name $s.AutomationAccountName -ErrorAction SilentlyContinue |
            Where-Object { $_.ResourceGroupName -ne $s.ResourceGroupName })
        if ($conflict.Count) {
            $other = $conflict[0].ResourceGroupName
            Write-AzSetupLog -Level Warn "Automation account name $($s.AutomationAccountName) already used in resource group $other"
            return [PSCustomObject]@{ Status = 'Blocked'; Message = ''
                Violations = @([PSCustomObject]@{ Resource = $s.AutomationAccountName; Policy = "name already used in resource group $other (unique per subscription) - use that resource group or another name"; Message = '' }) }
        }
        $template = Get-PreflightTemplate -Settings $s
        $body = @{ location = [string]$s.Location; properties = @{ mode = 'Incremental'; template = $template } }
        $uri = "https://management.azure.com/subscriptions/$($s.SubscriptionId)/providers/Microsoft.Resources/deployments/licreport-preflight/validate?api-version=2021-04-01"
        $json = $body | ConvertTo-Json -Depth 30 -Compress
    }
    catch {
        $msg = "$($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim()))"
        Write-AzSetupLog -Level Warn "Pre-flight could not be prepared: $msg"
        return [PSCustomObject]@{ Status = 'Inconclusive'; Violations = @(); Message = $msg }
    }
    # Invoke-WebRequest + own parsing: Windows PowerShell 5.1 fails on the large validation response
    # ("Argument types do not match") when Invoke-RestMethod converts it
    $status = 0; $raw = ''
    try {
        $resp = Invoke-WebRequest -Method POST -Uri $uri -UseBasicParsing -Headers @{ Authorization = "Bearer $(Get-ArmToken)" } `
            -Body ([System.Text.Encoding]::UTF8.GetBytes($json)) -ContentType 'application/json; charset=utf-8'
        $status = [int]$resp.StatusCode
    }
    catch {
        if ($_.Exception.Response) { try { $status = [int]$_.Exception.Response.StatusCode } catch { $status = 0 } }
        $raw = if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { '' }
        if (-not $raw -and $_.Exception.Response) {
            try {
                $reader = New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())
                $raw = $reader.ReadToEnd(); $reader.Dispose()
            } catch { $raw = '' }
        }
        if (-not $status -and -not $raw) {
            $msg = "Request failed: $($_.Exception.Message)"
            Write-AzSetupLog -Level Warn "Not conclusive: $msg"
            return [PSCustomObject]@{ Status = 'Inconclusive'; Violations = @(); Message = $msg }
        }
    }
    if ($status -ge 200 -and $status -lt 300) {
        Write-AzSetupLog -Level Success 'Passed: no policy blocks this deployment'
        return [PSCustomObject]@{ Status = 'Passed'; Violations = @(); Message = '' }
    }

    # Failed validation: find policy violations (object parsing first, regex as fallback)
    $violations = @()
    $err = $null
    try { $err = (ConvertFrom-ArmJson -Json $raw).error } catch { $err = $null }
    if ($err) { $violations = @(Get-PolicyViolation -ErrorObject $err) }
    if ($violations.Count -eq 0 -and $raw -match 'RequestDisallowedByPolicy') {
        foreach ($m in [regex]::Matches($raw, "Resource '([^']+)' was disallowed by (?:Azure: )?policy")) {
            $pol = ''
            $tail = $raw.Substring($m.Index)
            if ($tail -match '"policyAssignmentDisplayName"\s*:\s*"([^"]+)"') { $pol = $Matches[1] }
            elseif ($tail -match 'policyAssignment[^{]*\{[^}]*"name"\s*:\s*"([^"]+)"') { $pol = $Matches[1] }
            $violations += [PSCustomObject]@{ Resource = $m.Groups[1].Value; Policy = $pol; Message = '' }
        }
    }
    if ($violations.Count) {
        foreach ($v in $violations) { Write-AzSetupLog -Level Warn "$($v.Resource): blocked by '$($v.Policy)'" }
        return [PSCustomObject]@{ Status = 'Blocked'; Violations = $violations; Message = '' }
    }
    $msg = if ($err) { "$($err.code): $($err.message)" } elseif ($raw) { $raw.Substring(0, [math]::Min(400, $raw.Length)) } else { "HTTP $status" }
    Write-AzSetupLog -Level Warn "Not conclusive: $msg"
    return [PSCustomObject]@{ Status = 'Inconclusive'; Violations = @(); Message = $msg }
}

#endregion

Export-ModuleMember -Function Set-AzSetupLogHandler, Write-AzSetupLog, Get-AzLicReportDefault,
    Get-AzLicReportName, Set-AzLicReportName, Test-AzLicReportName, Test-AzSetupPrerequisite,
    Install-AzSetupModule, ConvertTo-ReportCloudConfig, Connect-AzSetup, Select-AzSetupSubscription,
    Install-LicenseReportAzure, Grant-LicenseReportGraphRole, Start-LicenseReportAzureJob, Get-LicenseReportPortalUrl,
    Remove-LicenseReportAzure, Stop-AzSetupSubscription,
    Get-AzPolicyRequirement, Test-LicenseReportPreflight,
    Get-AzLicReportSku, Get-AzLicReportRegion, Get-SuggestedThreshold, Test-AzPolicyNaming, New-ReportCloudConfig, Get-ScheduleRun, ConvertTo-IanaTimeZone
