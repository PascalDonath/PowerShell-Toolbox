<#
    Shared setup core for Install-M365LicenseReport.ps1 (console) and Install-M365LicenseReportGui.ps1 (WPF).
    No prompts in here: every function takes explicit parameters, progress goes through Write-SetupLog.

    Requires : Windows, elevated session for the system functions
    Modules  : Microsoft.Graph.Authentication (2.x)
    Graph    : delegated Application.ReadWrite.All, AppRoleAssignment.ReadWrite.All, Organization.Read.All
#>

# --- Constants ---
$script:GraphAppId       = '00000003-0000-0000-c000-000000000000'
$script:GraphAppRole     = 'Organization.Read.All'
$script:SkuNameCsvUrl    = 'https://download.microsoft.com/download/e/3/e/e3e9faf2-f28b-490a-9ada-c6089a1fc5b0/Product%20names%20and%20service%20plan%20identifiers%20for%20licensing.csv'
$script:ServiceAccountDescription = 'Runs the M365 License Report scheduled task'   # marks accounts created by setup
$script:EngineModules    = @('Microsoft.Graph.Authentication', 'Microsoft.PowerShell.SecretManagement', 'Microsoft.PowerShell.SecretStore')
$script:ReportScript     = 'Invoke-M365LicenseReport.ps1'
$script:SecretScript     = 'Set-M365LicenseReportSecret.ps1'
$script:SidAdmins        = '*S-1-5-32-544'      # locale independent (Administrators/Administratoren)
$script:SidSystem        = '*S-1-5-18'
$script:HelperTimeoutSec = 180
$script:SetupLogHandler  = $null

$ErrorActionPreference = 'Stop'

#region Logging

function Set-SetupLogHandler {
    <# GUI hook: scriptblock receives ($Message, $Level). $null restores console output. #>
    param([scriptblock]$Handler)
    $script:SetupLogHandler = $Handler
}

function Write-SetupLog {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Message,
        [ValidateSet('Step', 'Info', 'Detail', 'Success', 'Warn', 'Error')][string]$Level = 'Info'
    )
    if ($script:SetupLogHandler) { & $script:SetupLogHandler $Message $Level; return }
    switch ($Level) {
        'Step'    { Write-Host ''; Write-Host "== $Message" -ForegroundColor Cyan }
        'Detail'  { Write-Host "   $Message" -ForegroundColor DarkGray }
        'Success' { Write-Host "   $Message" -ForegroundColor Green }
        'Warn'    { Write-Host "   $Message" -ForegroundColor Yellow }
        'Error'   { Write-Host "   $Message" -ForegroundColor Red }
        default   { Write-Host "   $Message" -ForegroundColor Gray }
    }
}

#endregion

#region Pure helpers (unit tested)

function ConvertTo-IndexSelection {
    <# Parses "1,3,5-7" into distinct 1-based numbers, keeping input order. #>
    param([Parameter(Mandatory)][string]$InputString, [Parameter(Mandatory)][int]$Max)
    $result = New-Object System.Collections.Generic.List[int]
    foreach ($part in ($InputString -split '[,;\s]+' | Where-Object { $_ })) {
        if ($part -match '^(\d+)-(\d+)$') {
            $from = [int]$Matches[1]; $to = [int]$Matches[2]
            if ($from -gt $to) { throw "Invalid range: $part" }
            $numbers = $from..$to
        }
        elseif ($part -match '^\d+$') { $numbers = @([int]$part) }
        else { throw "Invalid entry: $part" }

        foreach ($n in $numbers) {
            if ($n -lt 1 -or $n -gt $Max) { throw "Out of range (1-$Max): $n" }
            if (-not $result.Contains($n)) { $result.Add($n) }
        }
    }
    if ($result.Count -eq 0) { throw 'Nothing selected.' }
    return , $result.ToArray()
}

function ConvertTo-DayOfWeekName {
    <# Accepts English/German names or abbreviations and ISO numbers (1=Monday). Returns English names. #>
    param([Parameter(Mandatory)][string]$InputString)
    $map = @{
        'monday' = 'Monday'; 'mon' = 'Monday'; 'mo' = 'Monday'; 'montag' = 'Monday'; '1' = 'Monday'
        'tuesday' = 'Tuesday'; 'tue' = 'Tuesday'; 'di' = 'Tuesday'; 'dienstag' = 'Tuesday'; '2' = 'Tuesday'
        'wednesday' = 'Wednesday'; 'wed' = 'Wednesday'; 'mi' = 'Wednesday'; 'mittwoch' = 'Wednesday'; '3' = 'Wednesday'
        'thursday' = 'Thursday'; 'thu' = 'Thursday'; 'do' = 'Thursday'; 'donnerstag' = 'Thursday'; '4' = 'Thursday'
        'friday' = 'Friday'; 'fri' = 'Friday'; 'fr' = 'Friday'; 'freitag' = 'Friday'; '5' = 'Friday'
        'saturday' = 'Saturday'; 'sat' = 'Saturday'; 'sa' = 'Saturday'; 'samstag' = 'Saturday'; '6' = 'Saturday'
        'sunday' = 'Sunday'; 'sun' = 'Sunday'; 'so' = 'Sunday'; 'sonntag' = 'Sunday'; '7' = 'Sunday'
    }
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($part in ($InputString -split '[,;\s]+' | Where-Object { $_ })) {
        $key = $part.ToLowerInvariant().TrimEnd('.')
        if (-not $map.ContainsKey($key)) { throw "Unknown day: $part" }
        if (-not $result.Contains($map[$key])) { $result.Add($map[$key]) }
    }
    if ($result.Count -eq 0) { throw 'No day given.' }
    return , $result.ToArray()
}

function Get-SuggestedThreshold {
    <# 5 % of purchased units (min 1). Free/viral SKUs (>= 10000 units) are report-only (-1). #>
    param([Parameter(Mandatory)][int]$Enabled)
    if ($Enabled -ge 10000) { return -1 }
    return [int][math]::Max(1, [math]::Ceiling($Enabled * 0.05))
}

function Get-SkuDisplayName {
    param([Parameter(Mandatory)][string]$SkuPartNumber, [hashtable]$NameMap)
    if ($NameMap -and $NameMap.ContainsKey($SkuPartNumber) -and $NameMap[$SkuPartNumber]) {
        return [string]$NameMap[$SkuPartNumber]
    }
    return $SkuPartNumber
}

function ConvertTo-SkuNameMap {
    <#
        Builds SkuPartNumber -> product name from Microsoft's licensing CSV.
        Accepts raw CSV text or parsed rows. Tolerates a BOM or mis-decoded BOM in the header.
    #>
    param($Rows, [string]$CsvText)
    if ($CsvText) {
        # Strip anything before the first header letter (UTF-8 BOM, or its Latin-1 form)
        $Rows = ($CsvText -replace '^[^A-Za-z]+', '') | ConvertFrom-Csv
    }
    $map = @{}
    $first = @($Rows | Select-Object -First 1)
    if (-not $first) { return $map }
    $props   = @($first[0].PSObject.Properties.Name)
    $nameCol = $props | Where-Object { $_ -like '*Product_Display_Name' } | Select-Object -First 1
    $idCol   = $props | Where-Object { $_ -like '*String_Id' } | Select-Object -First 1
    if (-not $nameCol -or -not $idCol) { return $map }
    foreach ($row in $Rows) {
        $id = [string]$row.$idCol
        $name = [string]$row.$nameCol
        if ($id -and $name -and -not $map.ContainsKey($id)) { $map[$id] = $name.Trim() }
    }
    return $map
}

function Test-ServiceAccountName {
    <# Accepts DOMAIN\user, COMPUTER\user, .\user or user. #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Name)
    return [bool]($Name -match '^(?:[A-Za-z0-9._-]{1,15}\\|\.\\)?[A-Za-z0-9._ -]{1,20}$' -and $Name -notmatch '\s$')
}

function Resolve-ServiceAccountName {
    <# Normalizes "user" and ".\user" to "COMPUTER\user". #>
    param([Parameter(Mandatory)][string]$Name, [string]$ComputerName = $env:COMPUTERNAME)
    if ($Name -match '^\.\\(.+)$') { return "$ComputerName\$($Matches[1])" }
    if ($Name -notmatch '\\') { return "$ComputerName\$Name" }
    return $Name
}

function Remove-PrivilegeSid {
    <# Pure: returns the SeBatchLogonRight value without the SID, or $null if it was not granted. #>
    param([AllowEmptyString()][string]$CurrentValue, [Parameter(Mandatory)][string]$Sid)
    $entries = @($CurrentValue -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($entries -notcontains "*$Sid") { return $null }
    return (@($entries | Where-Object { $_ -ne "*$Sid" })) -join ','
}

function Resolve-LicenseReportApp {
    <#
        Pure: decides what to do with app registrations that already carry the chosen name.
        Reuse   = first one created by these installers (gets the new certificate)
        Conflict = only foreign apps with that name exist (pick another name)
    #>
    param([AllowEmptyCollection()][object[]]$Existing = @())
    $own     = @($Existing | Where-Object { $_ -and (Test-LicenseReportAppOrigin -App $_) })
    $foreign = @($Existing | Where-Object { $_ -and -not (Test-LicenseReportAppOrigin -App $_) })
    [PSCustomObject]@{
        Reuse    = if ($own.Count) { $own[0] } else { $null }
        Others   = @($own | Select-Object -Skip 1)
        Conflict = ($own.Count -eq 0 -and $foreign.Count -gt 0)
    }
}

function Select-ReusableCertificate {
    <#
        Pure: picks a certificate that can be reused: same subject, private key present and still valid
        for at least MinDaysLeft. Prefers the thumbprint of the current installation, then the newest.
    #>
    param(
        [AllowEmptyCollection()][object[]]$Certificates = @(),
        [Parameter(Mandatory)][string]$Subject,
        [string]$PreferThumbprint,
        [datetime]$Now = (Get-Date),
        [int]$MinDaysLeft = 30
    )
    $Certificates |
        Where-Object { $_ -and $_.Subject -eq $Subject -and $_.HasPrivateKey -and $_.NotAfter -gt $Now.AddDays($MinDaysLeft) } |
        Sort-Object -Property @{ Expression = { $_.Thumbprint -eq $PreferThumbprint }; Descending = $true }, @{ Expression = 'NotAfter'; Descending = $true } |
        Select-Object -First 1
}

function ConvertTo-IntervalMinute {
    <# Pure: check interval from user input ("15", "90 minutes"); 5 minutes to 31 days (Task Scheduler limit). #>
    param([AllowEmptyString()][string]$Text)
    $m = [regex]::Match([string]$Text, '^\s*(\d{1,5})\s*(min|minutes?)?\s*$')
    if (-not $m.Success) { throw 'Enter the check interval in minutes (5 to 44640, i.e. up to 31 days).' }
    $value = [int]$m.Groups[1].Value
    if ($value -lt 5 -or $value -gt 44640) { throw 'The check interval must be between 5 minutes and 31 days (44640 minutes).' }
    return $value
}

function Get-ReportTaskPlan {
    <#
        Pure: which triggers the task needs.
        Alerts on  -> repeat every IntervalMinutes.
        Report on  -> also weekly on the report days at HH:01, so the report is never missed with long intervals.
        Report only -> weekly trigger alone: a handful of runs per month instead of one every few minutes.
    #>
    param(
        [bool]$AlertEnabled = $true,
        [bool]$ReportEnabled = $false,
        [ValidateRange(5, 44640)][int]$IntervalMinutes = 15,
        [string[]]$ReportDays = @(),
        [ValidateRange(0, 23)][int]$ReportHour = 8
    )
    $weekly = $ReportEnabled -and @($ReportDays).Count -gt 0
    if (-not $AlertEnabled -and -not $weekly) { throw 'Enable alerts, the report, or both.' }
    [PSCustomObject]@{
        RepeatMinutes = if ($AlertEnabled) { $IntervalMinutes } else { $null }
        WeeklyDays    = if ($weekly) { @($ReportDays) } else { @() }
        WeeklyAt      = if ($weekly) { '{0:D2}:01' -f $ReportHour } else { $null }
    }
}

function ConvertFrom-RepetitionInterval {
    <# Pure: ISO 8601 duration of a task trigger (PT15M, PT1H30M) in minutes, or $null. #>
    param([AllowEmptyString()][string]$Interval)
    if (-not $Interval) { return $null }
    try { [int][Xml.XmlConvert]::ToTimeSpan($Interval).TotalMinutes } catch { $null }
}

function Test-StoreAppAlias {
    <# True for Microsoft Store app execution aliases (...\WindowsApps\...). #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Path)
    return [bool]($Path -match '\\WindowsApps\\')
}

function ConvertTo-TaskResultText {
    <# Scheduled task result (UInt32) as hex plus a hint for common codes. #>
    param([Parameter(Mandatory)][long]$Code)
    # Signed codes (e.g. winget's -1978334957) map to their unsigned 32-bit value
    $unsigned = if ($Code -lt 0) { $Code + 4294967296 } else { $Code }
    $hex = '0x{0:X8}' -f [uint32]$unsigned
    $hint = switch ($hex) {
        '0x00000000' { 'success' }
        '0x00000001' { 'script error, see log' }
        '0x80070002' { 'file not found (engine or script path)' }
        '0x80070005' { 'access denied' }
        '0x8007052E' { 'wrong user name or password' }
        '0x80070569' { "missing right 'Log on as a batch job'" }
        '0x00041301' { 'still running' }
        '0x00041303' { 'not yet run' }
        '0x800710E0' { 'refused by Task Scheduler (conditions or policy)' }
        '0xC000013A' { 'terminated' }
        '0x8A150113' { 'winget: package not supported on this system configuration' }
        default      { $null }
    }
    if ($hint) { return "$hex ($hint)" }
    return $hex
}

function New-AppRegistrationBody {
    param(
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$CertificateBase64,
        [Parameter(Mandatory)][string]$CertificateName,
        [Parameter(Mandatory)][string]$AppRoleId
    )
    return @{
        displayName            = $DisplayName
        description            = 'Reads subscribed SKUs for license monitoring (Invoke-M365LicenseReport.ps1). App-only, certificate auth.'
        signInAudience         = 'AzureADMyOrg'
        keyCredentials         = @(@{
            type        = 'AsymmetricX509Cert'
            usage       = 'Verify'
            key         = $CertificateBase64
            displayName = $CertificateName
        })
        requiredResourceAccess = @(@{
            resourceAppId  = $script:GraphAppId
            resourceAccess = @(@{ id = $AppRoleId; type = 'Role' })
        })
    }
}

function New-ReportConfig {
    <# Returns the config.json object. $Licenses: ordered list of objects with Key, Name, Threshold. #>
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][string]$Thumbprint,
        [Parameter(Mandatory)]$Licenses,
        [string[]]$SortOrder = @(),
        [bool]$ReportEnabled = $true,
        [string[]]$ReportDays = @('Monday'),
        [int]$ReportHour = 8,
        [bool]$AlertEnabled = $true,
        [string]$DataPath = 'C:\ProgramData\M365LicenseReport',
        [string]$VaultName = 'LicReportVault',
        [string]$SecretName = 'M365LicenseReport-Webhook'
    )
    $chart = [char]::ConvertFromUtf32(0x1F4CA)
    $siren = [char]::ConvertFromUtf32(0x1F6A8)

    $licenseMap = [ordered]@{}
    foreach ($l in $Licenses) { $licenseMap[$l.Key] = [ordered]@{ Name = $l.Name; Threshold = [int]$l.Threshold } }

    return [ordered]@{
        TenantId              = $TenantId
        ClientId              = $ClientId
        CertificateThumbprint = $Thumbprint
        CertificateStore      = 'LocalMachine'
        Webhook               = [ordered]@{ SecretName = $SecretName; Vault = $VaultName; Url = '' }
        StateFile             = Join-Path $DataPath 'state.json'
        LogFile               = Join-Path $DataPath 'report.log'
        Report                = [ordered]@{ Enabled = $ReportEnabled; Days = @($ReportDays); Hour = $ReportHour; Title = "$chart M365 License Report" }
        Alert                 = [ordered]@{ Enabled = $AlertEnabled; Title = "$siren M365 License Shortage" }
        IncludeUnmappedSkus   = $false
        SortOrder             = @($SortOrder)
        Licenses              = $licenseMap
    }
}

function Update-ReportConfig {
    <# Applies license/schedule changes to an existing config object; keeps everything else. #>
    param(
        [Parameter(Mandatory)]$Current,
        [Parameter(Mandatory)]$Licenses,
        [string[]]$SortOrder = @(),
        [bool]$AlertEnabled = $true,
        [bool]$ReportEnabled = $true,
        [string[]]$ReportDays = @('Monday'),
        [int]$ReportHour = 8
    )
    foreach ($section in 'Alert', 'Report') {
        if (-not $Current.$section) { $Current | Add-Member -NotePropertyName $section -NotePropertyValue ([PSCustomObject]@{}) -Force }
    }
    foreach ($prop in 'Enabled', 'Days', 'Hour') {
        if ($Current.Report.PSObject.Properties.Name -notcontains $prop) { $Current.Report | Add-Member -NotePropertyName $prop -NotePropertyValue $null }
    }
    if ($Current.Alert.PSObject.Properties.Name -notcontains 'Enabled') { $Current.Alert | Add-Member -NotePropertyName Enabled -NotePropertyValue $true }
    foreach ($prop in 'SortOrder', 'Licenses') {
        if ($Current.PSObject.Properties.Name -notcontains $prop) { $Current | Add-Member -NotePropertyName $prop -NotePropertyValue $null }
    }

    $licenseMap = [ordered]@{}
    foreach ($l in $Licenses) { $licenseMap[$l.Key] = [ordered]@{ Name = $l.Name; Threshold = [int]$l.Threshold } }

    $Current.Licenses       = [PSCustomObject]$licenseMap
    $Current.SortOrder      = @($SortOrder)
    $Current.Alert.Enabled  = $AlertEnabled
    $Current.Report.Enabled = $ReportEnabled
    $Current.Report.Days    = @($ReportDays)
    $Current.Report.Hour    = $ReportHour
    return $Current
}

#endregion

#region Prerequisites and Graph

function Test-SetupPrerequisite {
    $isWin = [Environment]::OSVersion.Platform -eq 'Win32NT'
    $isAdmin = $false
    if ($isWin) {
        $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
        $isAdmin = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    [PSCustomObject]@{
        IsWindows   = $isWin
        IsAdmin     = $isAdmin
        GraphModule = [bool](Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)
    }
}

function Get-EngineExe {
    <#
        Path of the engine for the scheduled task. PowerShell 7 must be a machine-wide install:
        the Microsoft Store version is an app alias that only works for the user who installed it.
    #>
    param([ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell')
    if ($Engine -eq 'powershell') { return Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe' }

    $candidates = @(
        (Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe'),
        (Join-Path $env:ProgramFiles 'PowerShell\7-preview\pwsh.exe')
    )
    $cmd = Get-Command pwsh.exe -ErrorAction SilentlyContinue
    if ($cmd) { $candidates += $cmd.Source }
    $path = $candidates | Where-Object { $_ -and (Test-Path $_) -and -not (Test-StoreAppAlias -Path $_) } | Select-Object -First 1
    if ($path) { return $path }
    if ($cmd -and (Test-StoreAppAlias -Path $cmd.Source)) {
        throw "Only a per-user PowerShell 7 (Microsoft Store or MSIX, the only format since 7.7) is installed. A service account cannot start it. Install PowerShell 7.6 LTS for all users (MSI) or use Windows PowerShell 5.1."
    }
    throw "PowerShell 7 (pwsh.exe) was not found for all users. Install PowerShell 7.6 LTS (MSI) or use Windows PowerShell 5.1."
}

function Get-PowerShell7InstallCommand {
    <#
        Pure: one-liner for an elevated console. Since 7.7 PowerShell ships only as MSIX (per user),
        so it installs the newest 7.6 LTS MSI for all users. winget download verifies the hash and
        also works when 7.7 is already installed (winget install would only try to upgrade it).
    #>
    '$v = (winget show --id Microsoft.PowerShell --source winget --versions | Select-String ''^\s*7\.6\.'' | Select-Object -First 1).Line.Trim(); ' +
    '$d = "$env:TEMP\pwsh-lts"; winget download --id Microsoft.PowerShell --source winget --installer-type wix --version $v -d $d; ' +
    'Start-Process msiexec.exe -Wait -ArgumentList "/i `"$((Get-ChildItem $d\*.msi)[0].FullName)`" /qb ADD_PATH=1 USE_MU=1 ENABLE_MU=1"'
}

function Test-PowerShell7Usable {
    <# True if a machine-wide PowerShell 7 exists that a service account can start. #>
    try { $null = Get-EngineExe -Engine pwsh; $true } catch { $false }
}

function Get-MissingEngineModule {
    <# Module paths differ between powershell.exe and pwsh.exe, so check with the task's engine. #>
    param([ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell')
    $exe = Get-EngineExe -Engine $Engine
    $names = ($script:EngineModules | ForEach-Object { "'$_'" }) -join ','
    # powershell.exe started from pwsh inherits pwsh module paths; reset to what the task will see
    $prefix = if ($Engine -eq 'powershell') { "`$env:PSModulePath = [Environment]::GetEnvironmentVariable('PSModulePath','Machine'); " } else { '' }
    $missing = & $exe -NoProfile -NonInteractive -Command "$prefix@($names) | Where-Object { -not (Get-Module -ListAvailable -Name `$_) }"
    return @($missing | Where-Object { $_ })
}

function Install-EngineModule {
    param([ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell', [Parameter(Mandatory)][string[]]$Name)
    $exe = Get-EngineExe -Engine $Engine
    $list = ($Name | ForEach-Object { "'$_'" }) -join ','
    Write-SetupLog "Installing $($Name -join ', ') for $Engine (all users)..."
    # Pin the repository: hosts with a duplicate gallery registration fail with "multiple packages match"
    $out = & $exe -NoProfile -NonInteractive -Command "Install-Module -Name $list -Repository PSGallery -Scope AllUsers -Force -ErrorAction Stop" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Module installation failed: $out" }
    Write-SetupLog 'Modules installed.' -Level Success
}

function Invoke-Graph {
    param([string]$Method = 'GET', [Parameter(Mandatory)][string]$Uri, $Body)
    $p = @{ Method = $Method; Uri = $Uri; OutputType = 'PSObject' }
    if ($null -ne $Body) { $p.Body = ($Body | ConvertTo-Json -Depth 10); $p.ContentType = 'application/json' }
    Invoke-MgGraphRequest @p
}

function Connect-SetupGraph {
    param([Parameter(Mandatory)][string[]]$Scopes, [string]$TenantId, [switch]$UseDeviceCode)
    Import-Module Microsoft.Graph.Authentication
    # System browser instead of WAM: works from background runspaces and without a parent window
    try { Set-MgGraphOption -DisableLoginByWAM $true -ErrorAction Stop } catch { Write-SetupLog 'WAM option not available in this module version.' -Level Detail }

    $p = @{ Scopes = $Scopes; NoWelcome = $true; ContextScope = 'Process' }
    if ($TenantId) { $p.TenantId = $TenantId }
    if ($UseDeviceCode) { $p.UseDeviceCode = $true }
    Connect-MgGraph @p
    $ctx = Get-MgContext
    $missing = @($Scopes | Where-Object { @($ctx.Scopes) -notcontains $_ })
    if ($missing.Count) { throw "Consent missing for scope(s): $($missing -join ', ')" }
    Write-SetupLog "Signed in as $($ctx.Account) (tenant $($ctx.TenantId))." -Level Success
    return $ctx
}

function Get-TenantSku {
    $result = New-Object System.Collections.Generic.List[object]
    $uri = 'v1.0/subscribedSkus'
    while ($uri) {
        $resp = Invoke-Graph -Uri $uri
        foreach ($s in $resp.value) { $result.Add($s) }
        $uri = $resp.'@odata.nextLink'
    }
    return $result | Sort-Object skuPartNumber
}

function Get-SkuNameMap {
    try {
        # Decode bytes as UTF-8 ourselves: Windows PowerShell 5.1 guesses Latin-1 for text/csv
        $resp = Invoke-WebRequest -Uri $script:SkuNameCsvUrl -TimeoutSec 20 -UseBasicParsing
        $bytes = $resp.RawContentStream.ToArray()
        $map = ConvertTo-SkuNameMap -CsvText ([Text.Encoding]::UTF8.GetString($bytes))
        if ($map.Count -eq 0) { throw 'CSV format not recognized.' }
        Write-SetupLog "Product names loaded ($($map.Count) SKUs)." -Level Detail
        return $map
    }
    catch {
        Write-SetupLog "Product name list not available, using SKU part numbers. ($($_.Exception.Message))" -Level Warn
        return @{}
    }
}

#endregion

#region Service account

function Test-ServiceAccount {
    <# True if the account resolves to a SID (local or domain). #>
    param([Parameter(Mandatory)][string]$Name)
    try {
        $null = (New-Object Security.Principal.NTAccount((Resolve-ServiceAccountName -Name $Name))).Translate([Security.Principal.SecurityIdentifier])
        return $true
    }
    catch { return $false }
}

function New-LocalServiceAccount {
    <# Creates a local account for the task. Domain accounts must exist beforehand. #>
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][securestring]$Password)
    $full = Resolve-ServiceAccountName -Name $Name
    $domain, $user = $full -split '\\', 2
    if ($domain -ne $env:COMPUTERNAME) { throw "Only local accounts can be created here. Create '$full' in Active Directory first." }
    if (Get-LocalUser -Name $user -ErrorAction SilentlyContinue) { throw "Local account '$user' already exists." }
    New-LocalUser -Name $user -Password $Password -PasswordNeverExpires -UserMayNotChangePassword `
        -Description $script:ServiceAccountDescription | Out-Null
    Write-SetupLog "Local account $full created." -Level Success
    return $full
}

function Add-PrivilegeSid {
    <# Pure: returns the SeBatchLogonRight value with the SID added (secedit INF format, *SID entries). #>
    param([AllowEmptyString()][string]$CurrentValue, [Parameter(Mandatory)][string]$Sid)
    $entries = @($CurrentValue -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($entries -contains "*$Sid") { return $null }   # already granted
    return (@($entries) + "*$Sid") -join ','
}

function Set-BatchLogonRight {
    <#
        Grants or revokes "Log on as a batch job" (SeBatchLogonRight) via secedit.
        Required for scheduled tasks that run whether the user is logged on or not.
        On domain-joined hosts a GPO may overwrite local user rights.
    #>
    param([Parameter(Mandatory)][string]$Account, [switch]$Revoke)
    $sid = (New-Object Security.Principal.NTAccount((Resolve-ServiceAccountName -Name $Account))).Translate([Security.Principal.SecurityIdentifier]).Value
    $tmp = Join-Path $env:TEMP ('lr-secedit-' + [guid]::NewGuid().ToString('N'))
    New-Item -Path $tmp -ItemType Directory -Force | Out-Null
    try {
        $export = Join-Path $tmp 'export.inf'
        $null = & secedit.exe /export /cfg $export /areas USER_RIGHTS 2>&1
        if ($LASTEXITCODE -ne 0) { throw 'secedit export failed.' }
        $line = Select-String -Path $export -Pattern '^\s*SeBatchLogonRight\s*=\s*(.*)$' | Select-Object -First 1
        $current = if ($line) { $line.Matches[0].Groups[1].Value } else { '' }
        # secedit exports resolvable accounts by name (svc-licreport) and others as *SID: normalize to *SID
        $current = (@($current -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | ForEach-Object {
            if ($_.StartsWith('*')) { $_ }
            else {
                try { '*' + (New-Object Security.Principal.NTAccount($_)).Translate([Security.Principal.SecurityIdentifier]).Value }
                catch { $_ }
            }
        })) -join ','
        $newValue = if ($Revoke) { Remove-PrivilegeSid -CurrentValue $current -Sid $sid } else { Add-PrivilegeSid -CurrentValue $current -Sid $sid }
        if ($null -eq $newValue) {
            $state = if ($Revoke) { 'does not have' } else { 'already has' }
            Write-SetupLog "$Account $state 'Log on as a batch job'." -Level Detail
            return
        }

        $inf = Join-Path $tmp 'apply.inf'
        @(
            '[Unicode]', 'Unicode=yes',
            '[Version]', 'signature="$CHICAGO$"', 'Revision=1',
            '[Privilege Rights]', "SeBatchLogonRight = $newValue"
        ) | Set-Content -Path $inf -Encoding Unicode
        $out = & secedit.exe /configure /db (Join-Path $tmp 'apply.sdb') /cfg $inf /areas USER_RIGHTS /quiet 2>&1
        if ($LASTEXITCODE -ne 0) { throw "secedit configure failed: $out" }
        if ($Revoke) { Write-SetupLog "Revoked 'Log on as a batch job' from $Account." -Level Success; return }
        Write-SetupLog "Granted 'Log on as a batch job' to $Account." -Level Success
        if ((Get-CimInstance Win32_ComputerSystem).PartOfDomain) {
            Write-SetupLog 'Domain-joined host: a GPO for user rights may overwrite this. Grant it there if the task stops working.' -Level Warn
        }
    }
    finally {
        Remove-Item -Path $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Grant-BatchLogonRight {
    param([Parameter(Mandatory)][string]$Account)
    Set-BatchLogonRight -Account $Account
}

function Register-ProfileCleanupTask {
    <#
        Windows often keeps the profile of a batch logon loaded until the next restart.
        A one-shot SYSTEM task removes it at startup and then deletes itself.
    #>
    param([Parameter(Mandatory)][string]$Sid, [Parameter(Mandatory)][string]$ProfilePath)
    if ($Sid -notmatch '^S-1-5-21-[\d-]+$') { throw "Unexpected SID: $Sid" }
    $taskName = "M365 License Report profile cleanup $Sid"
    $script = "Get-CimInstance Win32_UserProfile -Filter `"SID='$Sid'`" | Remove-CimInstance; " +
              "Unregister-ScheduledTask -TaskName '$taskName' -Confirm:`$false"
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script))
    $action    = New-ScheduledTaskAction -Execute (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') `
        -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand $encoded"
    $trigger   = New-ScheduledTaskTrigger -AtStartup
    $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
    Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Force | Out-Null
    Write-SetupLog "Profile $ProfilePath is still in use. It is removed automatically at the next restart." -Level Warn
}

function Remove-ServiceAccountAccess {
    <#
        Uninstall: a local account created by this setup is deleted together with its profile
        (and with it the SecretStore). Any other account only loses the batch logon right.
    #>
    param([Parameter(Mandatory)][string]$Account)
    $full = Resolve-ServiceAccountName -Name $Account
    $domain, $user = $full -split '\\', 2
    try { Set-BatchLogonRight -Account $full -Revoke }
    catch { Write-SetupLog "Batch logon right not revoked: $($_.Exception.Message)" -Level Warn }

    $local = if ($domain -eq $env:COMPUTERNAME) { Get-LocalUser -Name $user -ErrorAction SilentlyContinue }
    if ($local -and $local.Description -eq $script:ServiceAccountDescription) {
        $sid = $local.SID.Value
        Remove-LocalUser -SID $sid
        Write-SetupLog "Local account $full deleted (created by this setup)." -Level Success
        $userProfile = Get-CimInstance Win32_UserProfile -Filter "SID='$sid'" -ErrorAction SilentlyContinue
        if ($userProfile) {
            # The hive of a recent task run can stay loaded for a while: retry before giving up
            $removed = $false
            for ($try = 1; $try -le 6 -and -not $removed; $try++) {
                try { $userProfile | Remove-CimInstance -ErrorAction Stop; $removed = $true }
                catch { if ($try -lt 6) { Start-Sleep -Seconds 10 } }
            }
            if ($removed) { Write-SetupLog 'Profile and its SecretStore removed.' -Level Success }
            else { Register-ProfileCleanupTask -Sid $sid -ProfilePath $userProfile.LocalPath }
        }
        return $true
    }
    Write-SetupLog "$full was not created by this setup and was kept. Disable or delete it yourself if nothing else uses it." -Level Warn
    return $false
}

#endregion

#region Installation steps

function Set-FolderAcl {
    <# Admins/SYSTEM full control, service account read or modify, no inheritance. #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$Account, [ValidateSet('R', 'M')][string]$Right = 'R')
    if (-not (Test-Path $Path)) { New-Item -Path $Path -ItemType Directory -Force | Out-Null }
    $out = & icacls.exe $Path /inheritance:r /grant:r "$($script:SidAdmins):(OI)(CI)F" "$($script:SidSystem):(OI)(CI)F" "${Account}:(OI)(CI)$Right" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "icacls failed on ${Path}: $out" }
}

function Grant-CertificateKeyAccess {
    <# Grants the service account read access to the CNG private key of the certificate. #>
    param([Parameter(Mandatory)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate, [Parameter(Mandatory)][string]$Account)
    $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
    if (-not ($rsa -is [System.Security.Cryptography.RSACng])) { throw 'The private key is not a CNG key. Create a new certificate.' }
    $keyFile = Join-Path $env:ProgramData "Microsoft\Crypto\Keys\$($rsa.Key.UniqueName)"
    if (-not (Test-Path $keyFile)) { throw "Private key file not found: $keyFile" }
    $out = & icacls.exe $keyFile /grant "${Account}:R" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "Could not grant key access: $out" }
    Write-SetupLog "$Account can read the private key." -Level Detail
}

function Find-ReusableAuthCertificate {
    <# Reusable certificate in LocalMachine\My (see Select-ReusableCertificate), or $null. #>
    param([Parameter(Mandatory)][string]$Subject, [string]$PreferThumbprint)
    Select-ReusableCertificate -Certificates @(Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue) `
        -Subject $Subject -PreferThumbprint $PreferThumbprint
}

function New-AuthCertificate {
    param([Parameter(Mandatory)][string]$Subject, [int]$Years = 2, [Parameter(Mandatory)][string]$Account)
    $cert = New-SelfSignedCertificate -Subject $Subject -CertStoreLocation 'Cert:\LocalMachine\My' `
        -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -KeyUsage DigitalSignature `
        -KeyExportPolicy NonExportable -Provider 'Microsoft Software Key Storage Provider' `
        -NotAfter (Get-Date).AddYears($Years)
    Grant-CertificateKeyAccess -Certificate $cert -Account $Account
    Write-SetupLog "Certificate $($cert.Thumbprint) created, valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))." -Level Success
    return $cert
}

function Get-AuthCertificate {
    <# Reuses the certificate with the given thumbprint, or creates a new one. Grants key access either way. #>
    param([Parameter(Mandatory)][string]$Subject, [int]$Years = 2, [Parameter(Mandatory)][string]$Account, [string]$ReuseThumbprint)
    if ($ReuseThumbprint) {
        $cert = Get-Item -Path "Cert:\LocalMachine\My\$ReuseThumbprint" -ErrorAction SilentlyContinue
        if (-not $cert -or -not $cert.HasPrivateKey) { throw "Certificate $ReuseThumbprint to reuse was not found (with private key) in LocalMachine\My." }
        Grant-CertificateKeyAccess -Certificate $cert -Account $Account
        Write-SetupLog "Certificate $($cert.Thumbprint) reused, valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))." -Level Success
        return $cert
    }
    New-AuthCertificate -Subject $Subject -Years $Years -Account $Account
}

function Find-LicenseReportApp {
    param([Parameter(Mandatory)][string]$DisplayName)
    $filter = [uri]::EscapeDataString("displayName eq '$($DisplayName -replace "'", "''")'")
    return @((Invoke-Graph -Uri "v1.0/applications?`$select=id,appId,displayName,description&`$filter=$filter").value)
}

function Test-LicenseReportAppOrigin {
    <# True if the app registration was created by these installers (matching description). #>
    param([Parameter(Mandatory)]$App)
    return [bool]($App.description -like 'Reads subscribed SKUs for license monitoring*')
}

function Remove-LicenseReportApp {
    <# Deletes app registrations (Entra recycle bin, 30 days). #>
    param([Parameter(Mandatory)]$App)
    foreach ($a in @($App)) {
        Invoke-Graph -Method DELETE -Uri "v1.0/applications/$($a.id)" | Out-Null
        Write-SetupLog "Removed existing app registration $($a.appId) (Entra recycle bin, 30 days)." -Level Success
    }
}

function Remove-StaleAuthCertificate {
    <# Removes older certificates with the same subject from LocalMachine\My, keeping the given one. #>
    param([Parameter(Mandatory)][string]$Subject, [Parameter(Mandatory)][string]$KeepThumbprint)
    Get-ChildItem Cert:\LocalMachine\My | Where-Object { $_.Subject -eq $Subject -and $_.Thumbprint -ne $KeepThumbprint } | ForEach-Object {
        Remove-Item -Path $_.PSPath -DeleteKey -Force
        Write-SetupLog "Removed old certificate $($_.Thumbprint)." -Level Detail
    }
}

function Get-GraphReadRole {
    $filter = [uri]::EscapeDataString("appId eq '$($script:GraphAppId)'")
    $graphSp = (Invoke-Graph -Uri "v1.0/servicePrincipals?`$select=id,appRoles&`$filter=$filter").value[0]
    $role = $graphSp.appRoles | Where-Object { $_.value -eq $script:GraphAppRole -and $_.allowedMemberTypes -contains 'Application' }
    if (-not $role) { throw "App role $($script:GraphAppRole) not found on Microsoft Graph." }
    [PSCustomObject]@{ GraphSpId = $graphSp.id; RoleId = $role.id }
}

function Grant-LicenseReportConsent {
    <# Ensures service principal + admin consent (app role assignment) for the app. Idempotent. #>
    param([Parameter(Mandatory)][string]$AppId, [Parameter(Mandatory)]$Role)
    $filter = [uri]::EscapeDataString("appId eq '$AppId'")
    $sp = (Invoke-Graph -Uri "v1.0/servicePrincipals?`$select=id&`$filter=$filter").value | Select-Object -First 1
    if (-not $sp) { $sp = Invoke-Graph -Method POST -Uri 'v1.0/servicePrincipals' -Body @{ appId = $AppId; tags = @('HideApp') } }

    $assigned = @((Invoke-Graph -Uri "v1.0/servicePrincipals/$($sp.id)/appRoleAssignments").value |
        Where-Object { $_.appRoleId -eq $Role.RoleId -and $_.resourceId -eq $Role.GraphSpId })
    if ($assigned.Count) { Write-SetupLog "Admin consent for $($script:GraphAppRole) already present." -Level Detail; return }

    # Retry while a new service principal replicates
    for ($try = 1; $try -le 6; $try++) {
        try {
            Invoke-Graph -Method POST -Uri "v1.0/servicePrincipals/$($Role.GraphSpId)/appRoleAssignedTo" -Body @{
                principalId = $sp.id; resourceId = $Role.GraphSpId; appRoleId = $Role.RoleId
            } | Out-Null
            break
        }
        catch {
            if ($try -eq 6) { throw "Admin consent failed: $($_.Exception.Message)" }
            Start-Sleep -Seconds 5
        }
    }
    Write-SetupLog "Admin consent granted for $($script:GraphAppRole)." -Level Success
}

function New-LicenseReportApp {
    <#
        App registration + service principal + admin consent for Organization.Read.All.
        With -ExistingApp the registration is reused: certificate, permission and consent are
        updated in place, so the client ID, sign-in logs and owners stay the same.
    #>
    param(
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
        [string]$CertificateName = $Certificate.Subject,
        $ExistingApp
    )
    $role = Get-GraphReadRole
    $body = New-AppRegistrationBody -DisplayName $DisplayName -CertificateBase64 ([Convert]::ToBase64String($Certificate.RawData)) `
        -CertificateName $CertificateName -AppRoleId $role.RoleId

    if ($ExistingApp) {
        # keyCredentials is replaced as a whole: the old certificate stops working
        $body.Remove('signInAudience')
        Invoke-Graph -Method PATCH -Uri "v1.0/applications/$($ExistingApp.id)" -Body $body | Out-Null
        Write-SetupLog "Existing app registration reused: appId $($ExistingApp.appId) (certificate set, any other one removed)." -Level Success
        $app = $ExistingApp
    }
    else {
        $app = Invoke-Graph -Method POST -Uri 'v1.0/applications' -Body $body
        Write-SetupLog "Application created: appId $($app.appId)" -Level Success
        try {
            $me = Invoke-Graph -Uri 'v1.0/me?$select=id'
            Invoke-Graph -Method POST -Uri "v1.0/applications/$($app.id)/owners/`$ref" -Body @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($me.id)" } | Out-Null
            Write-SetupLog 'You were added as owner.' -Level Detail
        }
        catch { Write-SetupLog "Owner not set (may already be owner): $($_.Exception.Message)" -Level Detail }
    }

    Grant-LicenseReportConsent -AppId $app.appId -Role $role
    return $app
}

function Install-ReportFile {
    param(
        [Parameter(Mandatory)][string]$SourcePath,
        [Parameter(Mandatory)][string]$InstallPath,
        [Parameter(Mandatory)][string]$DataPath,
        [Parameter(Mandatory)][string]$Account
    )
    foreach ($f in $script:ReportScript, $script:SecretScript) {
        if (-not (Test-Path (Join-Path $SourcePath $f))) { throw "$f not found in $SourcePath." }
    }
    Set-FolderAcl -Path $InstallPath -Account $Account -Right R
    Set-FolderAcl -Path $DataPath    -Account $Account -Right M
    foreach ($f in $script:ReportScript, $script:SecretScript) {
        Copy-Item -Path (Join-Path $SourcePath $f) -Destination $InstallPath -Force
        Unblock-File -Path (Join-Path $InstallPath $f)
    }
    Write-SetupLog "Scripts copied to $InstallPath, permissions set." -Level Success
}

function Save-ReportConfig {
    param([Parameter(Mandatory)]$Config, [Parameter(Mandatory)][string]$Path, [switch]$Backup)
    if ($Backup -and (Test-Path $Path)) { Copy-Item -Path $Path -Destination "$Path.bak" -Force }
    $Config | ConvertTo-Json -Depth 10 | Set-Content -Path $Path -Encoding UTF8
    Write-SetupLog "Config written: $Path" -Level Success
}

function Invoke-AsServiceAccount {
    <#
        Runs a script once as the service account via a temporary scheduled task.
        Same logon type (batch) as the real task, so it also validates the account setup.
    #>
    param(
        [Parameter(Mandatory)][pscredential]$Credential,
        [Parameter(Mandatory)][string]$Arguments,
        [Parameter(Mandatory)][string]$TaskName,
        [ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell',
        [string]$Label = 'Setup'
    )
    $tempTask = "$TaskName - $Label"
    $action   = New-ScheduledTaskAction -Execute (Get-EngineExe -Engine $Engine) -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass $Arguments"
    # Task Scheduler kills the helper itself if it ever hangs
    $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Seconds $script:HelperTimeoutSec) -MultipleInstances IgnoreNew `
        -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries   # default "AC power only" silently skips the start on laptops
    try {
        Register-ScheduledTask -TaskName $tempTask -Action $action -Settings $settings -User $Credential.UserName `
            -Password $Credential.GetNetworkCredential().Password -RunLevel Limited -Force | Out-Null
        Start-ScheduledTask -TaskName $tempTask
        Write-SetupLog "Running as $($Credential.UserName) (usually 10-60 s, first run of a new account can take longer)..." -Level Detail
        $started  = Get-Date
        $deadline = $started.AddSeconds($script:HelperTimeoutSec)
        $everRan  = $false
        do {
            Start-Sleep -Seconds 2
            $info  = Get-ScheduledTaskInfo -TaskName $tempTask
            $state = (Get-ScheduledTask -TaskName $tempTask).State
            if ($state -eq 'Running' -or $info.LastTaskResult -ne 267011) { $everRan = $true }
            # Never started after 30 s: logon problem, fail fast
            if (-not $everRan -and ((Get-Date) - $started).TotalSeconds -gt 30) {
                throw "Helper task did not start as $($Credential.UserName). Most likely the right 'Log on as a batch job' is missing or the password is wrong. Task history: Microsoft-Windows-TaskScheduler/Operational."
            }
            # 267009 = running, 267011 = not yet run
        } while (($state -eq 'Running' -or $info.LastTaskResult -in 267009, 267011) -and (Get-Date) -lt $deadline)
        if ((Get-Date) -ge $deadline) { throw "Helper task '$tempTask' timed out after $($script:HelperTimeoutSec) s." }
        return [long]$info.LastTaskResult
    }
    finally {
        Stop-ScheduledTask -TaskName $tempTask -ErrorAction SilentlyContinue
        Unregister-ScheduledTask -TaskName $tempTask -Confirm:$false -ErrorAction SilentlyContinue
    }
}

function Set-WebhookSecret {
    <# Stores the webhook URL in the service account's SecretStore through a one-shot task. #>
    param(
        [Parameter(Mandatory)][pscredential]$Credential,
        [Parameter(Mandatory)][securestring]$WebhookUrl,
        [Parameter(Mandatory)][string]$InstallPath,
        [Parameter(Mandatory)][string]$DataPath,
        [Parameter(Mandatory)][string]$TaskName,
        [ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell',
        [string]$VaultName = 'LicReportVault',
        [string]$SecretName = 'M365LicenseReport-Webhook'
    )
    $setupLog = Join-Path $DataPath 'setup.log'
    $tmpDir   = Join-Path $DataPath 'setup'
    $tmpFile  = Join-Path $tmpDir ([guid]::NewGuid().ToString('N') + '.tmp')
    try {
        # Temp file readable by admins, SYSTEM and the service account only; deleted right after
        Set-FolderAcl -Path $tmpDir -Account $Credential.UserName -Right R
        $plain = [System.Net.NetworkCredential]::new('', $WebhookUrl).Password.Trim()
        if ($plain -notmatch '^https://\S+$') { throw 'Webhook URL must start with https://' }
        [IO.File]::WriteAllText($tmpFile, $plain, (New-Object Text.UTF8Encoding($false)))
        $plain = $null
        $secretArgs = "-File `"$(Join-Path $InstallPath $script:SecretScript)`" -VaultName `"$VaultName`" -SecretName `"$SecretName`" -InputFile `"$tmpFile`" -LogFile `"$setupLog`""
        $rc = Invoke-AsServiceAccount -Credential $Credential -Arguments $secretArgs -TaskName $TaskName -Engine $Engine -Label 'Secret'
    }
    finally {
        Remove-Item -Path $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($rc -ne 0) {
        if (Test-Path $setupLog) { Get-Content $setupLog -Tail 5 | ForEach-Object { Write-SetupLog $_ -Level Detail } }
        throw "Storing the secret failed: $(ConvertTo-TaskResultText -Code $rc). Log: $setupLog"
    }
    Write-SetupLog "Webhook stored in vault '$VaultName' of $($Credential.UserName)." -Level Success
}

function New-ReportTaskTrigger {
    param([Parameter(Mandatory)]$Plan)
    $triggers = @()
    if ($Plan.RepeatMinutes) {
        $triggers += New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes $Plan.RepeatMinutes)
    }
    if ($Plan.WeeklyAt) {
        $triggers += New-ScheduledTaskTrigger -Weekly -DaysOfWeek $Plan.WeeklyDays -At ([datetime]::ParseExact($Plan.WeeklyAt, 'HH:mm', $null))
    }
    return $triggers
}

function Format-ReportTaskPlan {
    param([Parameter(Mandatory)]$Plan)
    $parts = @()
    if ($Plan.RepeatMinutes) { $parts += "every $($Plan.RepeatMinutes) min" }
    if ($Plan.WeeklyAt) { $parts += "$(($Plan.WeeklyDays | ForEach-Object { $_.Substring(0, 3) }) -join ', ') at $($Plan.WeeklyAt)" }
    $parts -join ' + '
}

function Register-ReportTask {
    param(
        [Parameter(Mandatory)][pscredential]$Credential,
        [Parameter(Mandatory)][string]$InstallPath,
        [Parameter(Mandatory)][string]$TaskName,
        [ValidateRange(5, 44640)][int]$IntervalMinutes = 15,
        [ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell',
        [bool]$AlertEnabled = $true,
        [bool]$ReportEnabled = $false,
        [string[]]$ReportDays = @(),
        [int]$ReportHour = 8
    )
    $plan = Get-ReportTaskPlan -AlertEnabled $AlertEnabled -ReportEnabled $ReportEnabled -IntervalMinutes $IntervalMinutes -ReportDays $ReportDays -ReportHour $ReportHour
    $scriptPath = Join-Path $InstallPath $script:ReportScript
    $configPath = Join-Path $InstallPath 'config.json'
    $action   = New-ScheduledTaskAction -Execute (Get-EngineExe -Engine $Engine) `
        -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$scriptPath`" -ConfigPath `"$configPath`""
    $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 10) -MultipleInstances IgnoreNew -StartWhenAvailable `
        -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger (New-ReportTaskTrigger -Plan $plan) -Settings $settings `
        -User $Credential.UserName -Password $Credential.GetNetworkCredential().Password -RunLevel Limited `
        -Description "M365 license monitor. Config: $(Join-Path $InstallPath 'config.json')" -Force | Out-Null
    Write-SetupLog "Task '$TaskName' registered ($(Format-ReportTaskPlan -Plan $plan), $Engine)." -Level Success
}

function Invoke-ReportTest {
    <# Runs the report as the service account. -DryRun posts nothing. Returns the exit code. #>
    param(
        [Parameter(Mandatory)][pscredential]$Credential,
        [Parameter(Mandatory)][string]$InstallPath,
        [Parameter(Mandatory)][string]$DataPath,
        [Parameter(Mandatory)][string]$TaskName,
        [ValidateSet('powershell', 'pwsh')][string]$Engine = 'powershell',
        [switch]$DryRun
    )
    $scriptPath = Join-Path $InstallPath $script:ReportScript
    $mode = if ($DryRun) { '-DryRun -ForceReport' } else { '-ForceReport' }
    # Capture all output streams of the run, so errors before logging starts are visible too
    $outFile = Join-Path $DataPath 'test-run.log'
    Remove-Item -Path $outFile -Force -ErrorAction SilentlyContinue
    $configPath = Join-Path $InstallPath 'config.json'
    $command = "& '$scriptPath' -ConfigPath '$configPath' $mode *>&1 | Out-File -FilePath '$outFile' -Encoding utf8; exit `$LASTEXITCODE"
    $rc = Invoke-AsServiceAccount -Credential $Credential -Arguments "-Command `"$command`"" -TaskName $TaskName -Engine $Engine -Label 'Test'

    $label = if ($DryRun) { 'DryRun' } else { 'Report' }
    if (Test-Path $outFile) {
        # DryRun prints the card JSON; show log lines only
        Get-Content $outFile | Where-Object { $_ -match '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} \[' -or ($rc -ne 0 -and $_.Trim()) } |
            Select-Object -Last 12 | ForEach-Object { Write-SetupLog $_ -Level Detail }
    }
    if ($rc -eq 0) { Write-SetupLog "$label succeeded." -Level Success }
    else {
        Write-SetupLog "$label failed: $(ConvertTo-TaskResultText -Code $rc). Full output: $outFile" -Level Error
        Write-SetupLog 'If the error mentions AADSTS700027/700016: a new app can take a few minutes until the certificate is accepted.' -Level Warn
    }
    return $rc
}

function Get-ReportTaskInterval {
    <# Check interval of the installed task in minutes, or $null (no repeating trigger). #>
    param([Parameter(Mandatory)][string]$TaskName)
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if (-not $task) { return $null }
    foreach ($t in @($task.Triggers)) {
        $m = ConvertFrom-RepetitionInterval -Interval ([string]$t.Repetition.Interval)
        if ($m) { return $m }
    }
    return $null
}

function Set-ReportTaskSchedule {
    <#
        Reconfigure: replaces the triggers of the existing task (account and action unchanged).
        Windows may require the account password to save a task with stored credentials;
        then the schedule stays unchanged and the caller gets a warning.
    #>
    param(
        [Parameter(Mandatory)][string]$TaskName,
        [ValidateRange(5, 44640)][int]$IntervalMinutes = 15,
        [bool]$AlertEnabled = $true,
        [bool]$ReportEnabled = $false,
        [string[]]$ReportDays = @(),
        [int]$ReportHour = 8
    )
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if (-not $task) { Write-SetupLog "Task '$TaskName' not found, schedule not changed." -Level Warn; return }
    $plan = Get-ReportTaskPlan -AlertEnabled $AlertEnabled -ReportEnabled $ReportEnabled -IntervalMinutes $IntervalMinutes -ReportDays $ReportDays -ReportHour $ReportHour
    try {
        $task.Triggers = @(New-ReportTaskTrigger -Plan $plan)
        $null = Set-ScheduledTask -InputObject $task -ErrorAction Stop
        if ((Get-ReportTaskInterval -TaskName $TaskName) -ne $plan.RepeatMinutes) { throw 'Windows did not apply the new schedule.' }
        Write-SetupLog "Task schedule: $(Format-ReportTaskPlan -Plan $plan)." -Level Success
    }
    catch {
        Write-SetupLog "Task schedule not changed ($($_.Exception.Message)). Run Install again to change it." -Level Warn
    }
}

function Invoke-ReportTask {
    <# Starts the scheduled task (stored credentials, no password needed) and returns its LastTaskResult. #>
    param([Parameter(Mandatory)][string]$TaskName, [int]$TimeoutSeconds = 180)
    Start-ScheduledTask -TaskName $TaskName
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    Start-Sleep -Seconds 3
    while ((Get-ScheduledTask -TaskName $TaskName).State -eq 'Running' -and (Get-Date) -lt $deadline) { Start-Sleep -Seconds 3 }
    return [long](Get-ScheduledTaskInfo -TaskName $TaskName).LastTaskResult
}

function Update-AuthCertificate {
    <#
        Renewal: new certificate for the existing app registration. The task keeps running as the same
        account; config.json gets the new thumbprint (backup kept). Verified by a real task run.
        The old certificate is removed from the app at once and locally after a successful run.
    #>
    param(
        [Parameter(Mandatory)]$Config,
        [Parameter(Mandatory)][string]$ConfigPath,
        [Parameter(Mandatory)][string]$TaskName,
        [Parameter(Mandatory)][string]$Subject,
        [int]$Years = 2
    )
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if (-not $task) { throw "Scheduled task '$TaskName' not found. Install first." }
    $account = Resolve-ServiceAccountName -Name $task.Principal.UserId

    $app = Invoke-Graph -Uri "v1.0/applications(appId='$($Config.ClientId)')?`$select=id,appId,displayName"
    Write-SetupLog "App registration $($app.appId) ($($app.displayName))." -Level Detail

    $cert = New-AuthCertificate -Subject $Subject -Years $Years -Account $account
    $null = New-LicenseReportApp -DisplayName $app.displayName -Certificate $cert `
        -CertificateName "$Subject $($cert.NotAfter.ToString('yyyy-MM-dd'))" -ExistingApp $app

    $Config.CertificateThumbprint = $cert.Thumbprint
    Save-ReportConfig -Config $Config -Path $ConfigPath -Backup

    # New key credentials need a moment until Entra accepts them
    Write-SetupLog 'Test run of the scheduled task (waits for Entra to accept the new certificate)...'
    $code = $null
    foreach ($wait in 20, 40, 60) {
        Start-Sleep -Seconds $wait
        $code = Invoke-ReportTask -TaskName $TaskName
        if ($code -eq 0) { break }
        Write-SetupLog "Task result $(ConvertTo-TaskResultText -Code $code), retrying..." -Level Detail
    }
    if ($code -ne 0) { throw "Task run failed after renewal: $(ConvertTo-TaskResultText -Code $code). See the report log in the data folder." }
    Write-SetupLog 'Task run with the new certificate succeeded.' -Level Success

    Remove-StaleAuthCertificate -Subject $Subject -KeepThumbprint $cert.Thumbprint
    Write-SetupLog "Certificate renewed, valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))." -Level Success
    return $cert
}

function Remove-LicenseReport {
    <# Removes task, app registration (if Graph is connected), certificate and folders. #>
    param(
        [Parameter(Mandatory)][string]$InstallPath,
        [Parameter(Mandatory)][string]$DataPath,
        [Parameter(Mandatory)][string]$TaskName,
        $Config
    )
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    $account = if ($task) { $task.Principal.UserId }
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-SetupLog 'Task removed.' -Level Success

    if ($Config) {
        try {
            Invoke-Graph -Method DELETE -Uri "v1.0/applications(appId='$($Config.ClientId)')" | Out-Null
            Write-SetupLog 'App registration deleted (Entra recycle bin, 30 days).' -Level Success
        }
        catch { Write-SetupLog "App registration not deleted: $($_.Exception.Message)" -Level Warn }

        $certPath = "Cert:\LocalMachine\My\$($Config.CertificateThumbprint)"
        if (Test-Path $certPath) { Remove-Item -Path $certPath -DeleteKey -Force; Write-SetupLog 'Certificate and key removed.' -Level Success }
    }

    Remove-Item -Path $InstallPath, $DataPath -Recurse -Force -ErrorAction SilentlyContinue
    Write-SetupLog 'Folders removed.' -Level Success

    $deleted = $false
    if ($account) { $deleted = Remove-ServiceAccountAccess -Account $account }
    else { Write-SetupLog 'Service account unknown (task not found). Check accounts with "Log on as a batch job" yourself.' -Level Warn }
    if (-not $deleted) { Write-SetupLog "The webhook secret stays in the service account's vault (Remove-Secret as that account)." -Level Warn }
    Write-SetupLog 'Delete the Teams workflow as well, otherwise the webhook URL stays valid.' -Level Warn
}

#endregion

Export-ModuleMember -Function *-*
