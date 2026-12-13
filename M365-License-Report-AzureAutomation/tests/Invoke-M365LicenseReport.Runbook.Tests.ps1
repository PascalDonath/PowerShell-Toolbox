#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Unit tests for the pure logic of the runbook, plus a contract test: the config written by the
# installer must be accepted by the runbook. The runbook runs its main block on load, so only the
# function definitions are imported via AST.

BeforeAll {
    $root = Split-Path $PSScriptRoot -Parent
    $scriptPath = Join-Path $root 'Invoke-M365LicenseReport.Runbook.ps1'
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw "Parse errors in $scriptPath" }
    $functions = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)
    foreach ($f in $functions) { . ([scriptblock]::Create($f.Extent.Text)) }

    Import-Module (Join-Path $root 'M365LicenseReport.Azure.psm1') -Force

    # Stand-in for the Azure Automation cmdlet (only exists inside cloud jobs)
    $script:AutomationVariables = @{}
    function Get-AutomationVariable { param([string]$Name) $script:AutomationVariables[$Name] }
    $VarConfigName = 'var-config-test'

    function New-Sku {
        param([string]$Part, [int]$Enabled, [int]$Consumed)
        [PSCustomObject]@{ skuPartNumber = $Part; consumedUnits = $Consumed; prepaidUnits = [PSCustomObject]@{ enabled = $Enabled } }
    }

    $config = [PSCustomObject]@{
        IncludeUnmappedSkus = $false
        Licenses            = [PSCustomObject]@{
            SPE_E5     = [PSCustomObject]@{ Name = 'Microsoft 365 E5'; Threshold = 3 }
            SPE_F1     = [PSCustomObject]@{ Name = 'Microsoft 365 F3'; Threshold = 0 }
            FLOW_FREE  = [PSCustomObject]@{ Name = 'Power Automate Free'; Threshold = -1 }
        }
    }
}

Describe 'Get-LicenseStatus' {
    It 'calculates available units as enabled minus consumed' {
        $s = Get-LicenseStatus -Skus @(New-Sku SPE_E5 25 20) -Config $config
        $s.Available | Should -Be 5
        $s.Name | Should -Be 'Microsoft 365 E5'
    }

    It 'marks a license when available units reach the threshold' {
        (Get-LicenseStatus -Skus @(New-Sku SPE_E5 25 22) -Config $config).IsBreached | Should -BeTrue
        (Get-LicenseStatus -Skus @(New-Sku SPE_E5 25 21) -Config $config).IsBreached | Should -BeFalse
    }

    It 'breaches threshold 0 only when nothing is left' {
        (Get-LicenseStatus -Skus @(New-Sku SPE_F1 10 9) -Config $config).IsBreached | Should -BeFalse
        (Get-LicenseStatus -Skus @(New-Sku SPE_F1 10 10) -Config $config).IsBreached | Should -BeTrue
    }

    It 'never breaches report-only licenses (threshold -1)' {
        (Get-LicenseStatus -Skus @(New-Sku FLOW_FREE 10000 10000) -Config $config).IsBreached | Should -BeFalse
    }

    It 'skips licenses that are not monitored' {
        @(Get-LicenseStatus -Skus @(New-Sku OTHER_SKU 10 1) -Config $config).Count | Should -Be 0
    }
}

Describe 'Get-SortedLicenseStatus' {
    It 'keeps the configured order and appends the rest by name' {
        $items = @(
            [PSCustomObject]@{ Key = 'A'; Name = 'Zeta' }
            [PSCustomObject]@{ Key = 'B'; Name = 'Alpha' }
            [PSCustomObject]@{ Key = 'C'; Name = 'Beta' }
        )
        (Get-SortedLicenseStatus -Items $items -SortOrder @('C')).Key -join ',' | Should -Be 'C,B,A'
    }
}

Describe 'New-LicenseCard' {
    BeforeAll {
        $data = @(
            [PSCustomObject]@{ Name = 'Microsoft 365 E5'; Available = 3; Consumed = 22; Enabled = 25; IsBreached = $true }
            [PSCustomObject]@{ Name = 'Power Automate Free'; Available = 9980; Consumed = 20; Enabled = 10000; IsBreached = $false }
        )
        $now = [datetime]'2026-12-13 22:40'
    }

    It 'builds an Adaptive Card with one row per license' {
        $card = New-LicenseCard -Data $data -Title 'Report' -Now $now | ConvertFrom-Json
        $content = $card.attachments[0].content
        $card.attachments[0].contentType | Should -Be 'application/vnd.microsoft.card.adaptive'
        $content.type | Should -Be 'AdaptiveCard'
        # title, header row, two license rows, footer
        @($content.body).Count | Should -Be 5
        $content.body[4].text | Should -Be 'Generated 2026-12-13 22:40'
    }

    It 'marks breached licenses red with a warning icon in the report' {
        $card = New-LicenseCard -Data $data -Title 'Report' -Now $now | ConvertFrom-Json
        $cell = $card.attachments[0].content.body[2].columns[0].items[0]
        $cell.color | Should -Be 'Attention'
        $cell.text  | Should -BeLike '*Microsoft 365 E5'
        $cell.text  | Should -Not -Be 'Microsoft 365 E5'
        $card.attachments[0].content.body[3].columns[0].items[0].color | Should -Be 'Default'
    }

    It 'shows the plain name in alert mode' {
        $card = New-LicenseCard -Data @($data[0]) -Title 'Alert' -Now $now -AlertMode | ConvertFrom-Json
        $card.attachments[0].content.body[2].columns[0].items[0].text | Should -Be 'Microsoft 365 E5'
    }
}

Describe 'Get-LocalNow' {
    It 'returns UTC without a time zone' {
        $before = [DateTime]::UtcNow
        $n = Get-LocalNow -TimeZoneId ''
        ($n - $before).TotalSeconds | Should -BeLessThan 5
    }

    It 'converts to the configured Windows time zone' {
        $tz = [TimeZoneInfo]::FindSystemTimeZoneById('W. Europe Standard Time')
        $expected = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $tz)
        $n = Get-LocalNow -TimeZoneId 'W. Europe Standard Time'
        [math]::Abs(($n - $expected).TotalSeconds) | Should -BeLessThan 5
    }
}

Describe 'Contract: installer config -> runbook' {
    It 'accepts the config written by New-ReportCloudConfig' {
        $lic = @(
            [PSCustomObject]@{ Key = 'SPE_E5'; Name = 'Microsoft 365 E5'; Threshold = 3 }
            [PSCustomObject]@{ Key = 'FLOW_FREE'; Name = 'Power Automate Free'; Threshold = -1 }
        )
        $script:AutomationVariables[$VarConfigName] = New-ReportCloudConfig -Licenses $lic -SortOrder @('SPE_E5', 'FLOW_FREE') `
            -ReportDays @('Monday') -ReportHour 8 -TimeZone 'W. Europe Standard Time'

        $cfg = Get-ReportConfig
        $status = @(Get-LicenseStatus -Skus @((New-Sku SPE_E5 25 22), (New-Sku FLOW_FREE 10000 20)) -Config $cfg)
        $sorted = @(Get-SortedLicenseStatus -Items $status -SortOrder $cfg.SortOrder)

        $sorted.Key -join ',' | Should -Be 'SPE_E5,FLOW_FREE'
        $sorted[0].IsBreached | Should -BeTrue
        $sorted[1].IsBreached | Should -BeFalse
        $cfg.Report.Title | Should -BeLike '*M365 License Report'
    }

    It 'rejects an invalid report day' {
        $script:AutomationVariables[$VarConfigName] = '{"Licenses":{"X":{"Name":"X","Threshold":1}},"Report":{"Enabled":true,"Days":["Funday"],"Hour":8}}'
        { Get-ReportConfig } | Should -Throw '*Funday*'
    }
}
