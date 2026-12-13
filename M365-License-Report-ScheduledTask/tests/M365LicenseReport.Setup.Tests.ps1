#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Unit tests for the pure helpers of the shared setup module (used by console and GUI installer),
# plus a contract test: the config written by the installer must be accepted by the report script.

BeforeAll {
    Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'M365LicenseReport.Setup.psm1') -Force
}

Describe 'ConvertTo-IndexSelection' {
    It 'parses lists and ranges in input order' {
        (ConvertTo-IndexSelection -InputString '3,1,5-7' -Max 10) -join ',' | Should -Be '3,1,5,6,7'
    }

    It 'accepts spaces and semicolons as separators' {
        (ConvertTo-IndexSelection -InputString '1; 2 4' -Max 5) -join ',' | Should -Be '1,2,4'
    }

    It 'removes duplicates' {
        (ConvertTo-IndexSelection -InputString '2,2,1-3' -Max 5) -join ',' | Should -Be '2,1,3'
    }

    It 'returns an array for a single entry' {
        $r = ConvertTo-IndexSelection -InputString '4' -Max 5
        $r.GetType().IsArray | Should -BeTrue
        $r.Count | Should -Be 1
    }

    It 'rejects <Value>' -TestCases @(
        @{ Value = '0' }, @{ Value = '6' }, @{ Value = '5-3' }, @{ Value = 'abc' }, @{ Value = '1,x' }, @{ Value = ' ' }
    ) {
        { ConvertTo-IndexSelection -InputString $Value -Max 5 } | Should -Throw
    }
}

Describe 'ConvertTo-DayOfWeekName' {
    It 'maps <Value> to <Expected>' -TestCases @(
        @{ Value = 'Mo,Do';            Expected = 'Monday,Thursday' }
        @{ Value = 'Monday, Thursday'; Expected = 'Monday,Thursday' }
        @{ Value = '1,7';              Expected = 'Monday,Sunday' }
        @{ Value = 'fri';              Expected = 'Friday' }
        @{ Value = 'Mi.';              Expected = 'Wednesday' }
        @{ Value = 'Mo,mo,Montag';     Expected = 'Monday' }
    ) {
        (ConvertTo-DayOfWeekName -InputString $Value) -join ',' | Should -Be $Expected
    }

    It 'returns valid System.DayOfWeek names' {
        foreach ($d in (ConvertTo-DayOfWeekName -InputString '1,2,3,4,5,6,7')) {
            [Enum]::IsDefined([System.DayOfWeek], $d) | Should -BeTrue
        }
    }

    It 'rejects unknown days' {
        { ConvertTo-DayOfWeekName -InputString 'Mo,Funday' } | Should -Throw '*Funday*'
    }
}

Describe 'Get-SuggestedThreshold' {
    It 'suggests <Expected> for <Enabled> units' -TestCases @(
        @{ Enabled = 100;   Expected = 5 }
        @{ Enabled = 1000;  Expected = 50 }
        @{ Enabled = 30;    Expected = 2 }
        @{ Enabled = 5;     Expected = 1 }
        @{ Enabled = 0;     Expected = 1 }
        @{ Enabled = 10000; Expected = -1 }
    ) {
        Get-SuggestedThreshold -Enabled $Enabled | Should -Be $Expected
    }
}

Describe 'SKU display names' {
    It 'builds a map from the Microsoft CSV, first entry wins' {
        $rows = @(
            [PSCustomObject]@{ String_Id = 'SPE_E5'; Product_Display_Name = ' Microsoft 365 E5 ' }
            [PSCustomObject]@{ String_Id = 'SPE_E5'; Product_Display_Name = 'Duplicate' }
            [PSCustomObject]@{ String_Id = '';       Product_Display_Name = 'No id' }
        )
        $map = ConvertTo-SkuNameMap -Rows $rows
        $map.Count | Should -Be 1
        $map['SPE_E5'] | Should -Be 'Microsoft 365 E5'
    }

    It 'parses raw CSV text with a UTF-8 BOM in the header' {
        $text = [char]0xFEFF + "Product_Display_Name,String_Id,GUID`r`nMicrosoft 365 E5 Developer,DEVELOPERPACK_E5,c42b9cae`r`n"
        (ConvertTo-SkuNameMap -CsvText $text)['DEVELOPERPACK_E5'] | Should -Be 'Microsoft 365 E5 Developer'
    }

    It 'parses raw CSV text with a BOM mis-decoded as Latin-1' {
        $bom = [string]([char]0xEF) + [char]0xBB + [char]0xBF
        $text = $bom + "Product_Display_Name,String_Id`nPower Automate Free,FLOW_FREE`n"
        (ConvertTo-SkuNameMap -CsvText $text)['FLOW_FREE'] | Should -Be 'Power Automate Free'
    }

    It 'returns an empty map for an unknown format' {
        (ConvertTo-SkuNameMap -CsvText "a,b`n1,2`n").Count | Should -Be 0
    }

    It 'falls back to the part number' {
        Get-SkuDisplayName -SkuPartNumber 'FLOW_FREE' -NameMap @{} | Should -Be 'FLOW_FREE'
        Get-SkuDisplayName -SkuPartNumber 'SPE_E5' -NameMap @{ SPE_E5 = 'E5' } | Should -Be 'E5'
    }
}

Describe 'Service account names' {
    It 'accepts <Value>' -TestCases @(
        @{ Value = 'CONTOSO\svc-licreport' }, @{ Value = 'PC01\svc-licreport' }, @{ Value = '.\svc' }, @{ Value = 'svc.lic_report' }
    ) {
        Test-ServiceAccountName -Name $Value | Should -BeTrue
    }

    It 'rejects <Value>' -TestCases @(
        @{ Value = '' }, @{ Value = 'a\b\c' }, @{ Value = 'svc/report' }, @{ Value = 'name-that-is-far-too-long-for-sam' }, @{ Value = 'svc ' }
    ) {
        Test-ServiceAccountName -Name $Value | Should -BeFalse
    }

    It 'resolves <Value> to <Expected>' -TestCases @(
        @{ Value = 'svc';          Expected = 'PC01\svc' }
        @{ Value = '.\svc';        Expected = 'PC01\svc' }
        @{ Value = 'CONTOSO\svc';  Expected = 'CONTOSO\svc' }
    ) {
        Resolve-ServiceAccountName -Name $Value -ComputerName 'PC01' | Should -Be $Expected
    }
}

Describe 'Update-ReportConfig' {
    BeforeAll {
        $licenses = @([PSCustomObject]@{ Key = 'SPE_E3'; Name = 'E3'; Threshold = 7 })
    }

    It 'replaces licenses and schedule but keeps identity and webhook settings' {
        $current = '{"TenantId":"t","ClientId":"c","CertificateThumbprint":"x","Webhook":{"SecretName":"s"},"Licenses":{"SPE_E5":{"Name":"E5","Threshold":1}},"SortOrder":["SPE_E5"],"Alert":{"Enabled":true},"Report":{"Enabled":true,"Days":["Monday"],"Hour":8}}' | ConvertFrom-Json
        $u = Update-ReportConfig -Current $current -Licenses $licenses -SortOrder @('SPE_E3') -AlertEnabled $false -ReportEnabled $true -ReportDays @('Friday') -ReportHour 14
        $u.ClientId | Should -Be 'c'
        $u.Webhook.SecretName | Should -Be 's'
        ($u.Licenses.PSObject.Properties.Name -join ',') | Should -Be 'SPE_E3'
        $u.Licenses.SPE_E3.Threshold | Should -Be 7
        $u.SortOrder[0] | Should -Be 'SPE_E3'
        $u.Alert.Enabled | Should -BeFalse
        (@($u.Report.Days) -join ',') | Should -Be 'Friday'
        $u.Report.Hour | Should -Be 14
    }

    It 'adds missing sections of a hand-written config' {
        $current = '{"TenantId":"t","ClientId":"c","CertificateThumbprint":"x","Licenses":{}}' | ConvertFrom-Json
        $u = Update-ReportConfig -Current $current -Licenses $licenses -ReportDays @('Monday') -ReportHour 6
        $u.Report.Hour | Should -Be 6
        $u.Alert.Enabled | Should -BeTrue
        @($u.SortOrder).Count | Should -Be 0
    }

    It 'round-trips through JSON' {
        $current = '{"TenantId":"t","ClientId":"c","CertificateThumbprint":"x","Licenses":{}}' | ConvertFrom-Json
        $json = Update-ReportConfig -Current $current -Licenses $licenses | ConvertTo-Json -Depth 10
        ($json | ConvertFrom-Json).Licenses.SPE_E3.Name | Should -Be 'E3'
    }
}

Describe 'Add-PrivilegeSid' {
    It 'appends the SID to existing entries' {
        Add-PrivilegeSid -CurrentValue '*S-1-5-32-544,*S-1-5-32-551' -Sid 'S-1-5-21-1-2-3-1001' | Should -Be '*S-1-5-32-544,*S-1-5-32-551,*S-1-5-21-1-2-3-1001'
    }

    It 'creates the value when the right has no entries yet' {
        Add-PrivilegeSid -CurrentValue '' -Sid 'S-1-5-21-1-2-3-1001' | Should -Be '*S-1-5-21-1-2-3-1001'
    }

    It 'returns nothing when the SID is already granted' {
        Add-PrivilegeSid -CurrentValue '*S-1-5-32-544, *S-1-5-21-1-2-3-1001' -Sid 'S-1-5-21-1-2-3-1001' | Should -BeNullOrEmpty
    }
}

Describe 'Check interval helpers' {
    It 'accepts plain and suffixed minutes' {
        ConvertTo-IntervalMinute -Text '90' | Should -Be 90
        ConvertTo-IntervalMinute -Text ' 30 minutes ' | Should -Be 30
    }

    It 'rejects values outside 5 to 44640 and text' {
        { ConvertTo-IntervalMinute -Text '4' } | Should -Throw
        { ConvertTo-IntervalMinute -Text '44641' } | Should -Throw
        ConvertTo-IntervalMinute -Text '10080' | Should -Be 10080
        { ConvertTo-IntervalMinute -Text 'hourly' } | Should -Throw
    }

    It 'reads task trigger durations' {
        ConvertFrom-RepetitionInterval -Interval 'PT15M' | Should -Be 15
        ConvertFrom-RepetitionInterval -Interval 'PT1H30M' | Should -Be 90
        ConvertFrom-RepetitionInterval -Interval 'P1D' | Should -Be 1440
        ConvertFrom-RepetitionInterval -Interval '' | Should -BeNullOrEmpty
    }
}

Describe 'Get-ReportTaskPlan' {
    It 'alerts only: repeat, no weekly trigger' {
        $p = Get-ReportTaskPlan -AlertEnabled $true -ReportEnabled $false -IntervalMinutes 30
        $p.RepeatMinutes | Should -Be 30
        $p.WeeklyAt | Should -BeNullOrEmpty
    }

    It 'report only: weekly trigger at HH:01, no repeat' {
        $p = Get-ReportTaskPlan -AlertEnabled $false -ReportEnabled $true -ReportDays @('Monday', 'Thursday') -ReportHour 8
        $p.RepeatMinutes | Should -BeNullOrEmpty
        $p.WeeklyAt | Should -Be '08:01'
        $p.WeeklyDays.Count | Should -Be 2
    }

    It 'both: repeat plus weekly so long intervals never miss the report' {
        $p = Get-ReportTaskPlan -AlertEnabled $true -ReportEnabled $true -IntervalMinutes 1440 -ReportDays @('Sunday') -ReportHour 17
        $p.RepeatMinutes | Should -Be 1440
        $p.WeeklyAt | Should -Be '17:01'
    }

    It 'refuses a plan without any trigger' {
        { Get-ReportTaskPlan -AlertEnabled $false -ReportEnabled $true -ReportDays @() } | Should -Throw
    }
}

Describe 'Remove-PrivilegeSid' {
    It 'removes the SID and keeps the others' {
        Remove-PrivilegeSid -CurrentValue '*S-1-5-32-544, *S-1-5-21-1-2-3-1001,*S-1-5-32-551' -Sid 'S-1-5-21-1-2-3-1001' | Should -Be '*S-1-5-32-544,*S-1-5-32-551'
    }

    It 'returns nothing when the SID was not granted' {
        Remove-PrivilegeSid -CurrentValue '*S-1-5-32-544' -Sid 'S-1-5-21-1-2-3-1001' | Should -BeNullOrEmpty
    }
}

Describe 'Select-ReusableCertificate' {
    BeforeAll {
        $now = [datetime]'2026-12-13'
        $mk = { param($t, $days, $key = $true, $subj = 'CN=M365LicenseReport') [PSCustomObject]@{ Thumbprint = $t; Subject = $subj; HasPrivateKey = $key; NotAfter = $now.AddDays($days) } }
    }

    It 'prefers the certificate of the current installation' {
        $r = Select-ReusableCertificate -Certificates @((& $mk 'NEWER' 700), (& $mk 'CURRENT' 400)) -Subject 'CN=M365LicenseReport' -PreferThumbprint 'CURRENT' -Now $now
        $r.Thumbprint | Should -Be 'CURRENT'
    }

    It 'otherwise takes the one valid the longest' {
        $r = Select-ReusableCertificate -Certificates @((& $mk 'A' 100), (& $mk 'B' 700)) -Subject 'CN=M365LicenseReport' -Now $now
        $r.Thumbprint | Should -Be 'B'
    }

    It 'skips certificates that expire soon, lack a key or have another subject' {
        $certs = @((& $mk 'SOON' 10), (& $mk 'NOKEY' 500 $false), (& $mk 'OTHER' 500 $true 'CN=Other'))
        Select-ReusableCertificate -Certificates $certs -Subject 'CN=M365LicenseReport' -Now $now | Should -BeNullOrEmpty
    }
}

Describe 'Resolve-LicenseReportApp' {
    BeforeAll {
        $own     = [PSCustomObject]@{ appId = 'own-1'; description = 'Reads subscribed SKUs for license monitoring (x)' }
        $own2    = [PSCustomObject]@{ appId = 'own-2'; description = 'Reads subscribed SKUs for license monitoring (y)' }
        $foreign = [PSCustomObject]@{ appId = 'foreign'; description = 'Something else' }
    }

    It 'creates a new app when none exists' {
        $r = Resolve-LicenseReportApp -Existing @()
        $r.Reuse | Should -BeNullOrEmpty
        $r.Conflict | Should -BeFalse
    }

    It 'reuses the first app created by this setup and reports the rest' {
        $r = Resolve-LicenseReportApp -Existing @($own, $own2)
        $r.Reuse.appId | Should -Be 'own-1'
        $r.Others.Count | Should -Be 1
        $r.Conflict | Should -BeFalse
    }

    It 'prefers an own app over a foreign one with the same name' {
        $r = Resolve-LicenseReportApp -Existing @($foreign, $own)
        $r.Reuse.appId | Should -Be 'own-1'
        $r.Conflict | Should -BeFalse
    }

    It 'flags a conflict when only foreign apps exist' {
        $r = Resolve-LicenseReportApp -Existing @($foreign)
        $r.Reuse | Should -BeNullOrEmpty
        $r.Conflict | Should -BeTrue
    }
}

Describe 'Engine and task result helpers' {
    It 'detects Microsoft Store app aliases' {
        Test-StoreAppAlias -Path 'C:\Users\Pascal\AppData\Local\Microsoft\WindowsApps\pwsh.exe' | Should -BeTrue
        Test-StoreAppAlias -Path 'C:\Program Files\PowerShell\7\pwsh.exe' | Should -BeFalse
    }

    It 'formats <Code> as <Expected>' -TestCases @(
        @{ Code = 0;          Expected = '0x00000000 (success)' }
        @{ Code = 2147942402; Expected = '0x80070002 (file not found (engine or script path))' }
        @{ Code = 2147943785; Expected = "0x80070569 (missing right 'Log on as a batch job')" }
        @{ Code = 3221225786; Expected = '0xC000013A (terminated)' }
        @{ Code = 42;         Expected = '0x0000002A' }
        @{ Code = -1978334957; Expected = '0x8A150113 (winget: package not supported on this system configuration)' }
        @{ Code = -1;         Expected = '0xFFFFFFFF' }
    ) {
        ConvertTo-TaskResultText -Code $Code | Should -Be $Expected
    }
}

Describe 'Get-PowerShell7InstallCommand' {
    It 'installs the 7.6 LTS MSI from the official winget package' {
        $cmd = Get-PowerShell7InstallCommand
        $cmd | Should -Match '--id Microsoft\.PowerShell --source winget --installer-type wix'
        $cmd | Should -Match '7\\\.6'
    }

    It 'is valid PowerShell' {
        $err = $null
        [System.Management.Automation.Language.Parser]::ParseInput((Get-PowerShell7InstallCommand), [ref]$null, [ref]$err) | Out-Null
        $err.Count | Should -Be 0
    }
}

Describe 'New-AppRegistrationBody' {
    BeforeAll {
        $body = New-AppRegistrationBody -DisplayName 'Test' -CertificateBase64 'QUJD' -CertificateName 'CN=Test' -AppRoleId 'role-id'
    }

    It 'is single tenant' {
        $body.signInAudience | Should -Be 'AzureADMyOrg'
    }

    It 'requests exactly one Graph application permission' {
        $body.requiredResourceAccess.Count | Should -Be 1
        $body.requiredResourceAccess[0].resourceAppId | Should -Be '00000003-0000-0000-c000-000000000000'
        $body.requiredResourceAccess[0].resourceAccess.Count | Should -Be 1
        $body.requiredResourceAccess[0].resourceAccess[0].type | Should -Be 'Role'
        $body.requiredResourceAccess[0].resourceAccess[0].id | Should -Be 'role-id'
    }

    It 'uses a certificate, no client secret' {
        $body.keyCredentials[0].type | Should -Be 'AsymmetricX509Cert'
        $body.keyCredentials[0].usage | Should -Be 'Verify'
        $body.ContainsKey('passwordCredentials') | Should -BeFalse
    }

    It 'serializes to JSON' {
        { $body | ConvertTo-Json -Depth 10 | ConvertFrom-Json } | Should -Not -Throw
    }
}

Describe 'Config contract between installer and report script' {
    BeforeAll {
        # Load Get-Config and Get-LicenseStatus from the report script via AST
        $reportPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-M365LicenseReport.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($reportPath, [ref]$null, [ref]$null)
        foreach ($f in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
            if ($f.Name -in 'Get-Config', 'Get-LicenseStatus', 'Get-SortedLicenseStatus') { . ([scriptblock]::Create($f.Extent.Text)) }
        }

        $licenses = @(
            [PSCustomObject]@{ Key = 'SPE_F1'; Name = 'Microsoft 365 F3'; Threshold = 20 }
            [PSCustomObject]@{ Key = 'SPE_E5'; Name = 'Microsoft 365 E5'; Threshold = 5 }
        )
        $cfgObject = New-ReportConfig -TenantId 'tid' -ClientId 'cid' -Thumbprint 'ABC' -Licenses $licenses `
            -SortOrder @('SPE_E5') -ReportDays @('Monday', 'Thursday') -ReportHour 7 -DataPath $TestDrive
        $path = Join-Path $TestDrive 'config.json'
        $cfgObject | ConvertTo-Json -Depth 10 | Set-Content -Path $path -Encoding UTF8
        $loaded = Get-Config -Path $path
    }

    It 'is accepted by Get-Config' {
        $loaded.ClientId | Should -Be 'cid'
        $loaded.CertificateStore | Should -Be 'LocalMachine'
        $loaded.Webhook.SecretName | Should -Be 'M365LicenseReport-Webhook'
        $loaded.Webhook.Url | Should -BeNullOrEmpty
    }

    It 'keeps license order, names and thresholds' {
        ($loaded.Licenses.PSObject.Properties.Name -join ',') | Should -Be 'SPE_F1,SPE_E5'
        $loaded.Licenses.SPE_E5.Threshold | Should -Be 5
    }

    It 'keeps the report schedule' {
        (@($loaded.Report.Days) -join ',') | Should -Be 'Monday,Thursday'
        $loaded.Report.Hour | Should -Be 7
    }

    It 'keeps SortOrder as an array, also with a single entry' {
        @($loaded.SortOrder).Count | Should -Be 1
        $loaded.SortOrder[0] | Should -Be 'SPE_E5'
    }

    It 'drives the report logic end to end' {
        $skus = @(
            [PSCustomObject]@{ skuPartNumber = 'SPE_E5'; consumedUnits = 97; prepaidUnits = [PSCustomObject]@{ enabled = 100 } }
            [PSCustomObject]@{ skuPartNumber = 'SPE_F1'; consumedUnits = 10; prepaidUnits = [PSCustomObject]@{ enabled = 100 } }
            [PSCustomObject]@{ skuPartNumber = 'FLOW_FREE'; consumedUnits = 1; prepaidUnits = [PSCustomObject]@{ enabled = 10000 } }
        )
        $status = @(Get-SortedLicenseStatus -Items @(Get-LicenseStatus -Skus $skus -Config $loaded) -SortOrder $loaded.SortOrder)
        ($status.Key -join ',') | Should -Be 'SPE_E5,SPE_F1'
        $status[0].IsBreached | Should -BeTrue
        $status[1].IsBreached | Should -BeFalse
    }
}
