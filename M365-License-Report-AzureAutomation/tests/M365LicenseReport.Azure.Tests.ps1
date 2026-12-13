#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Unit tests for the pure helpers of the Azure setup module: names, schedule, report config, policy parsing.
# No Azure sign-in needed; nothing here calls ARM or Graph.

BeforeAll {
    Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'M365LicenseReport.Azure.psm1') -Force
}

Describe 'Get-AzLicReportName' {
    It 'builds all names from the default template' {
        $n = Get-AzLicReportName -Template '{type}-licreport-{region}-001' -Location 'germanywestcentral'
        $n.ResourceGroupName     | Should -Be 'rg-licreport-gwc-001'
        $n.AutomationAccountName | Should -Be 'aa-licreport-gwc-001'
        $n.RuntimeEnvName        | Should -Be 'rte-licreport-gwc-001'
        $n.VarWebhookName        | Should -Be 'var-webhook-licreport-gwc-001'
    }

    It 'supports prefix and suffix conventions' {
        $n = Get-AzLicReportName -Template 'contoso-{type}-licreport-prd' -Location 'eastus'
        $n.ResourceGroupName | Should -Be 'contoso-rg-licreport-prd'
        $n.ScheduleName      | Should -Be 'contoso-sch-licreport-prd'
    }

    It 'uses the short code for US regions' {
        (Get-AzLicReportName -Template '{type}-{region}' -Location 'eastus').ResourceGroupName | Should -Be 'rg-eus'
    }

    It 'keeps unknown regions as they are' {
        (Get-AzLicReportName -Template '{type}-{region}' -Location 'newregion').ResourceGroupName | Should -Be 'rg-newregion'
    }

    It 'keeps names unique when the template has no {type}' {
        $n = Get-AzLicReportName -Template 'licreport' -Location 'westeurope'
        $n.ResourceGroupName | Should -Be 'rg-licreport'
        @($n.Values | Select-Object -Unique).Count | Should -Be $n.Count
    }
}

Describe 'Set-AzLicReportName' {
    It 'fills empty names and keeps explicit ones' {
        $s = @{ NameTemplate = '{type}-licreport-{region}-001'; Location = 'westeurope'; ResourceGroupName = 'my-rg' }
        $s = Set-AzLicReportName -Settings $s
        $s.ResourceGroupName     | Should -Be 'my-rg'
        $s.AutomationAccountName | Should -Be 'aa-licreport-weu-001'
    }
}

Describe 'Test-AzLicReportName' {
    BeforeAll {
        function New-NameSetting {
            $s = @{ NameTemplate = '{type}-licreport-{region}-001'; Location = 'germanywestcentral' }
            Set-AzLicReportName -Settings $s
        }
    }

    It 'accepts the default names' {
        @(Test-AzLicReportName -Settings (New-NameSetting)).Count | Should -Be 0
    }

    It 'rejects an Automation account name that is <Case>' -TestCases @(
        @{ Case = 'too short';               Value = 'aa-1' }
        @{ Case = 'starting with a digit';   Value = '1aa-licreport' }
        @{ Case = 'ending with a hyphen';    Value = 'aa-licreport-' }
        @{ Case = 'using an underscore';     Value = 'aa_licreport' }
    ) {
        $s = New-NameSetting
        $s.AutomationAccountName = $Value
        @(Test-AzLicReportName -Settings $s) -join ' ' | Should -BeLike '*AutomationAccountName*'
    }

    It 'rejects a resource group name ending with a dot' {
        $s = New-NameSetting
        $s.ResourceGroupName = 'rg-licreport.'
        @(Test-AzLicReportName -Settings $s) -join ' ' | Should -BeLike '*ResourceGroupName*'
    }

    It 'rejects identical variable names' {
        $s = New-NameSetting
        $s.VarStateName = $s.VarConfigName
        @(Test-AzLicReportName -Settings $s) -join ' ' | Should -BeLike '*must be different*'
    }
}

Describe 'Get-SuggestedThreshold' {
    It 'suggests <Expected> for <Enabled> units' -TestCases @(
        @{ Enabled = 100;   Expected = 5 }
        @{ Enabled = 25;    Expected = 2 }
        @{ Enabled = 5;     Expected = 1 }
        @{ Enabled = 0;     Expected = 1 }
        @{ Enabled = 10000; Expected = -1 }
    ) {
        Get-SuggestedThreshold -Enabled $Enabled | Should -Be $Expected
    }
}

Describe 'New-ReportCloudConfig' {
    It 'writes a config the runbook can read' {
        $lic = @(
            [PSCustomObject]@{ Key = 'DEVELOPERPACK_E5'; Name = 'Microsoft 365 E5 Developer'; Threshold = 2 }
            [PSCustomObject]@{ Key = 'FLOW_FREE'; Name = 'Power Automate Free'; Threshold = -1 }
        )
        $json = New-ReportCloudConfig -Licenses $lic -SortOrder @('FLOW_FREE', 'DEVELOPERPACK_E5') -ReportDays @('Monday', 'Sunday') `
            -ReportHour 8 -AlertEnabled $false -TimeZone 'W. Europe Standard Time'
        $cfg = $json | ConvertFrom-Json
        $cfg.TimeZone                          | Should -Be 'W. Europe Standard Time'
        $cfg.Report.Enabled                    | Should -BeTrue
        @($cfg.Report.Days) -join ','          | Should -Be 'Monday,Sunday'
        $cfg.Report.Hour                       | Should -Be 8
        $cfg.Alert.Enabled                     | Should -BeFalse
        @($cfg.SortOrder) -join ','            | Should -Be 'FLOW_FREE,DEVELOPERPACK_E5'
        $cfg.Licenses.DEVELOPERPACK_E5.Name    | Should -Be 'Microsoft 365 E5 Developer'
        $cfg.Licenses.FLOW_FREE.Threshold      | Should -Be -1
    }
}

Describe 'ConvertTo-IanaTimeZone' {
    It 'maps <Id> to <Expected>' -TestCases @(
        @{ Id = 'W. Europe Standard Time'; Expected = 'Europe/Berlin' }
        @{ Id = 'Eastern Standard Time';   Expected = 'America/New_York' }
        @{ Id = 'Europe/Berlin';           Expected = 'Europe/Berlin' }
        @{ Id = '';                        Expected = 'UTC' }
    ) {
        ConvertTo-IanaTimeZone -Id $Id | Should -Be $Expected
    }
}

Describe 'Get-ScheduleRun' {
    It 'starts an hourly series in the future on the slot grid' {
        $s = @{ ReportTimeZone = 'W. Europe Standard Time'; ScheduleStartTime = '00:30'; ScheduleIntervalHours = 2; ScheduleWeekDays = @() }
        $run = Get-ScheduleRun -Settings $s
        $tz  = [TimeZoneInfo]::FindSystemTimeZoneById('W. Europe Standard Time')
        $now = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow, $tz)
        $run.TimeZone       | Should -Be 'Europe/Berlin'
        $run.Local.Minute   | Should -Be 30
        ($run.Local.Hour % 2) | Should -Be 0
        $run.Local          | Should -BeGreaterThan $now.AddMinutes(5)
        $run.Local          | Should -BeLessOrEqual $now.AddHours(2).AddMinutes(7)
        $run.StartTime      | Should -Match '^\d{4}-\d{2}-\d{2}T\d{2}:30:00[+-]\d{2}:\d{2}$'
    }

    It 'starts a weekly schedule on a report day at the report hour' {
        $s = @{ ReportTimeZone = 'W. Europe Standard Time'; ScheduleStartTime = '08:00'; ScheduleIntervalHours = 1; ScheduleWeekDays = @('Wednesday') }
        $run = Get-ScheduleRun -Settings $s
        $run.Local.DayOfWeek | Should -Be 'Wednesday'
        $run.Local.Hour      | Should -Be 8
        $run.Local.Minute    | Should -Be 0
        $run.Local           | Should -BeLessOrEqual ([DateTime]::UtcNow.AddDays(8))
    }
}

Describe 'Schedule properties' {
    It 'uses an hourly recurrence when alerts are on' {
        InModuleScope M365LicenseReport.Azure {
            $s   = @{ ScheduleIntervalHours = 3; ScheduleStartTime = '00:00'; ScheduleWeekDays = @() }
            $run = [PSCustomObject]@{ StartTime = '2030-01-01T00:00:00+01:00'; TimeZone = 'Europe/Berlin' }
            $p = Get-ScheduleProperty -Settings $s -Run $run
            $p.frequency | Should -Be 'Hour'
            $p.interval  | Should -Be 3
            $p.ContainsKey('advancedSchedule') | Should -BeFalse
            Get-ScheduleText -Settings $s | Should -Be 'every 3 h from 00:00'
        }
    }

    It 'uses a weekly recurrence on the report days when only the report is sent' {
        InModuleScope M365LicenseReport.Azure {
            $s   = @{ ScheduleIntervalHours = 1; ScheduleStartTime = '08:00'; ScheduleWeekDays = @('Monday', 'Sunday') }
            $run = [PSCustomObject]@{ StartTime = '2030-01-06T08:00:00+01:00'; TimeZone = 'Europe/Berlin' }
            $p = Get-ScheduleProperty -Settings $s -Run $run
            $p.frequency | Should -Be 'Week'
            $p.interval  | Should -Be 1
            @($p.advancedSchedule.weekDays) -join ',' | Should -Be 'Monday,Sunday'
            Get-ScheduleText -Settings $s | Should -Be 'weekly on Monday, Sunday at 08:00'
        }
    }
}

Describe 'Policy name patterns' {
    It '<Op> <Pattern>: <Name> allowed = <Allowed>' -TestCases @(
        @{ Name = 'rg-licreport';  Op = 'notLike';  Pattern = 'rg-*';  Allowed = $true }
        @{ Name = 'RG-licreport';  Op = 'notLike';  Pattern = 'rg-*';  Allowed = $true }
        @{ Name = 'licreport';     Op = 'notLike';  Pattern = 'rg-*';  Allowed = $false }
        @{ Name = 'aa-report-prd'; Op = 'notLike';  Pattern = '*-prd'; Allowed = $true }
        @{ Name = 'rg-licreport';  Op = 'like';     Pattern = 'rg-*';  Allowed = $false }
        @{ Name = 'ab12';          Op = 'notMatch'; Pattern = '??##';  Allowed = $true }
        @{ Name = 'a123';          Op = 'notMatch'; Pattern = '??##';  Allowed = $false }
    ) {
        InModuleScope M365LicenseReport.Azure -Parameters $_ {
            param($Name, $Op, $Pattern, $Allowed)
            Test-PolicyNamePattern -Name $Name -Op $Op -Pattern $Pattern | Should -Be $Allowed
        }
    }
}

Describe 'Get-PolicyNamingRule' {
    BeforeAll {
        $script:definitionJson = @'
{
  "properties": {
    "parameters": { "pattern": { "type": "String", "defaultValue": "rg-*" } },
    "policyRule": {
      "if": { "allOf": [
        { "field": "type", "equals": "Microsoft.Resources/subscriptions/resourceGroups" },
        { "field": "name", "notLike": "[parameters('pattern')]" }
      ] },
      "then": { "effect": "deny" }
    }
  }
}
'@
    }

    It 'reads type, operator and the default pattern' {
        InModuleScope M365LicenseReport.Azure -Parameters @{ Json = $script:definitionJson } {
            param($Json)
            $r = @(Get-PolicyNamingRule -Definition ($Json | ConvertFrom-Json) -Params @{} -AssignmentName 'Naming')
            $r.Count    | Should -Be 1
            $r[0].Types | Should -Be 'Microsoft.Resources/subscriptions/resourceGroups'
            $r[0].Op    | Should -Be 'notLike'
            $r[0].Pattern | Should -Be 'rg-*'
            $r[0].Policy  | Should -Be 'Naming'
        }
    }

    It 'prefers the assignment parameter over the default' {
        InModuleScope M365LicenseReport.Azure -Parameters @{ Json = $script:definitionJson } {
            param($Json)
            $r = @(Get-PolicyNamingRule -Definition ($Json | ConvertFrom-Json) -Params @{ pattern = '*-prd' })
            $r[0].Pattern | Should -Be '*-prd'
        }
    }

    It 'ignores audit-only definitions' {
        InModuleScope M365LicenseReport.Azure -Parameters @{ Json = ($script:definitionJson -replace '"deny"', '"audit"') } {
            param($Json)
            @(Get-PolicyNamingRule -Definition ($Json | ConvertFrom-Json) -Params @{}).Count | Should -Be 0
        }
    }
}

Describe 'Get-PolicyViolation' {
    It 'collects nested RequestDisallowedByPolicy errors' {
        InModuleScope M365LicenseReport.Azure {
            $err = @'
{
  "code": "InvalidTemplateDeployment",
  "message": "The template deployment failed because of policy violation.",
  "details": [
    {
      "code": "RequestDisallowedByPolicy",
      "message": "Resource 'aa-licreport' was disallowed by policy.",
      "additionalInfo": [ { "type": "PolicyViolation", "info": { "policyAssignmentDisplayName": "Naming: Automation" } } ]
    }
  ]
}
'@ | ConvertFrom-Json
            $v = @(Get-PolicyViolation -ErrorObject $err)
            $v.Count       | Should -Be 1
            $v[0].Resource | Should -Be 'aa-licreport'
            $v[0].Policy   | Should -Be 'Naming: Automation'
        }
    }
}
