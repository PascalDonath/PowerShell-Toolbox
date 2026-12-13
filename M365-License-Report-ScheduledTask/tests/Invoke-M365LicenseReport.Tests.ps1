#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Unit tests for the pure logic of Invoke-M365LicenseReport.ps1.
# The script runs its main block on load, so only the function definitions are imported via AST.

BeforeAll {
    $scriptPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-M365LicenseReport.ps1'
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw "Parse errors in $scriptPath" }
    $functions = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)
    foreach ($f in $functions) { . ([scriptblock]::Create($f.Extent.Text)) }

    # Script-level constants used by the functions
    $script:LogFile = $null
    $CertWarnDays = 30
    $LogMaxBytes  = 5MB

    function New-Sku {
        param([string]$Part, [int]$Enabled, [int]$Consumed)
        [PSCustomObject]@{ skuPartNumber = $Part; consumedUnits = $Consumed; prepaidUnits = [PSCustomObject]@{ enabled = $Enabled } }
    }

    $config = [PSCustomObject]@{
        IncludeUnmappedSkus = $false
        Licenses            = [PSCustomObject]@{
            SPE_E5     = [PSCustomObject]@{ Name = 'Microsoft 365 E5'; Threshold = 10 }
            SPE_F1     = [PSCustomObject]@{ Name = 'Microsoft 365 F3'; Threshold = 0 }
            EMSPREMIUM = [PSCustomObject]@{ Name = 'EMS E5'; Threshold = -1 }
        }
    }
}

Describe 'Get-LicenseStatus' {
    It 'calculates available units as enabled minus consumed' {
        $s = Get-LicenseStatus -Skus @(New-Sku SPE_E5 100 60) -Config $config
        $s.Available | Should -Be 40
        $s.Name | Should -Be 'Microsoft 365 E5'
    }

    It 'marks a SKU as breached when available equals the threshold' {
        $s = Get-LicenseStatus -Skus @(New-Sku SPE_E5 100 90) -Config $config
        $s.IsBreached | Should -BeTrue
    }

    It 'does not breach above the threshold' {
        $s = Get-LicenseStatus -Skus @(New-Sku SPE_E5 100 89) -Config $config
        $s.IsBreached | Should -BeFalse
    }

    It 'breaches threshold 0 only when nothing is left' {
        (Get-LicenseStatus -Skus @(New-Sku SPE_F1 10 9) -Config $config).IsBreached | Should -BeFalse
        (Get-LicenseStatus -Skus @(New-Sku SPE_F1 10 10) -Config $config).IsBreached | Should -BeTrue
    }

    It 'never breaches report-only SKUs (threshold -1)' {
        $s = Get-LicenseStatus -Skus @(New-Sku EMSPREMIUM 10 10) -Config $config
        $s.IsBreached | Should -BeFalse
    }

    It 'skips unmapped SKUs by default' {
        $s = @(Get-LicenseStatus -Skus @(New-Sku FLOW_FREE 10000 3) -Config $config)
        $s.Count | Should -Be 0
    }

    It 'includes unmapped SKUs as report-only when IncludeUnmappedSkus is set' {
        $cfg = $config.PSObject.Copy(); $cfg.IncludeUnmappedSkus = $true
        $s = @(Get-LicenseStatus -Skus @(New-Sku FLOW_FREE 10000 3) -Config $cfg)
        $s.Count | Should -Be 1
        $s[0].Threshold | Should -Be -1
        $s[0].IsBreached | Should -BeFalse
    }
}

Describe 'Get-SortedLicenseStatus' {
    It 'puts priority SKUs first in the given order, the rest alphabetically' {
        $items = @(
            [PSCustomObject]@{ Key = 'A'; Name = 'Zulu' }
            [PSCustomObject]@{ Key = 'B'; Name = 'Alpha' }
            [PSCustomObject]@{ Key = 'C'; Name = 'Mike' }
            [PSCustomObject]@{ Key = 'D'; Name = 'Bravo' }
        )
        $sorted = @(Get-SortedLicenseStatus -Items $items -SortOrder @('C', 'A'))
        ($sorted.Key -join ',') | Should -Be 'C,A,B,D'
    }

    It 'ignores priority entries that are not present' {
        $items = @([PSCustomObject]@{ Key = 'A'; Name = 'Alpha' })
        $sorted = @(Get-SortedLicenseStatus -Items $items -SortOrder @('X', 'A'))
        ($sorted.Key -join ',') | Should -Be 'A'
    }
}

Describe 'State handling' {
    It 'round-trips alerted SKUs and report date' {
        $path = Join-Path $TestDrive 'state.json'
        Write-State -Path $path -State ([PSCustomObject]@{ AlertedSkus = @('SPE_E5', '', 'SPE_F1'); LastReportDate = '2026-12-14' })
        $s = Read-State -Path $path
        ($s.AlertedSkus -join ',') | Should -Be 'SPE_E5,SPE_F1'
        $s.LastReportDate | Should -Be '2026-12-14'
    }

    It 'round-trips error and certificate warning state' {
        $path = Join-Path $TestDrive 'state2.json'
        Write-State -Path $path -State ([PSCustomObject]@{ AlertedSkus = @(); LastReportDate = $null; LastError = 'boom'; LastErrorDate = '2026-12-14'; LastCertWarnDate = '2026-12-10' })
        $s = Read-State -Path $path
        $s.LastError | Should -Be 'boom'
        $s.LastErrorDate | Should -Be '2026-12-14'
        $s.LastCertWarnDate | Should -Be '2026-12-10'
    }

    It 'starts fresh when the state file is corrupt' {
        $path = Join-Path $TestDrive 'broken.json'
        Set-Content -Path $path -Value '{ not json'
        $s = Read-State -Path $path 6>$null
        @($s.AlertedSkus).Count | Should -Be 0
        $s.LastReportDate | Should -BeNullOrEmpty
    }

    It 'starts fresh when no state file exists' {
        $s = Read-State -Path (Join-Path $TestDrive 'missing.json')
        @($s.AlertedSkus).Count | Should -Be 0
    }
}

Describe 'Error cards' {
    It 'maps known errors to a hint' {
        Get-ErrorHint -Message 'Certificate ABC expired on 01/01/2026' | Should -Match 'Renew'
        Get-ErrorHint -Message 'AADSTS700016: Application not found' | Should -Match 'installer again'
        Get-ErrorHint -Message 'Authorization_RequestDenied' | Should -Match 'consent'
        Get-ErrorHint -Message 'something odd' | Should -Match 'report.log'
    }

    It 'builds the same key for the same error with other IDs and times' {
        $a = Get-ErrorKey -Message 'AADSTS700027 Trace ID: 0e1b2c3d-1111-2222-3333-444455556666 Timestamp: 2026-12-14 10:00:01Z'
        $b = Get-ErrorKey -Message 'AADSTS700027 Trace ID: 9f8e7d6c-aaaa-bbbb-cccc-ddddeeeeffff Timestamp: 2026-12-15 11:22:33Z'
        $a | Should -Be $b
    }

    It 'creates a valid Adaptive Card with title and lines' {
        $json = New-StatusCard -Title 'check failed' -Lines @('line one', 'line two') -Style attention
        $card = ($json | ConvertFrom-Json).attachments[0].content
        $card.type | Should -Be 'AdaptiveCard'
        $card.body[0].text | Should -Be 'check failed'
        $card.body[0].color | Should -Be 'attention'
        $card.body[2].text | Should -Be 'line two'
    }
}

Describe 'Get-Config' {
    BeforeAll {
        $base = @{
            TenantId = 't'; ClientId = 'c'; CertificateThumbprint = 'x'; StateFile = 's.json'
            Licenses = @{ SPE_E5 = @{ Name = 'E5'; Threshold = 5 } }
            Report   = @{ Enabled = $true; Days = @('Monday'); Hour = 8 }
        }
        function Save-Config([hashtable]$Data) {
            $p = Join-Path $TestDrive ('{0}.json' -f [guid]::NewGuid())
            $Data | ConvertTo-Json -Depth 5 | Set-Content -Path $p
            return $p
        }
    }

    It 'loads a valid config' {
        (Get-Config -Path (Save-Config $base)).ClientId | Should -Be 'c'
    }

    It 'fails on a missing required value' {
        $c = $base.Clone(); $c.Remove('ClientId')
        { Get-Config -Path (Save-Config $c) } | Should -Throw '*ClientId*'
    }

    It 'fails on a non-English weekday' {
        $c = $base.Clone(); $c.Report = @{ Enabled = $true; Days = @('Montag'); Hour = 8 }
        { Get-Config -Path (Save-Config $c) } | Should -Throw '*Montag*'
    }

    It 'fails on an invalid hour' {
        $c = $base.Clone(); $c.Report = @{ Enabled = $true; Days = @('Monday'); Hour = 24 }
        { Get-Config -Path (Save-Config $c) } | Should -Throw '*Hour*'
    }

    It 'fails on an unknown certificate store' {
        $c = $base.Clone(); $c.CertificateStore = 'Machine'
        { Get-Config -Path (Save-Config $c) } | Should -Throw '*CertificateStore*'
    }

    It 'fails when the file does not exist' {
        { Get-Config -Path (Join-Path $TestDrive 'nope.json') } | Should -Throw '*not found*'
    }
}

Describe 'New-LicenseCard' {
    BeforeAll {
        $data = @(
            [PSCustomObject]@{ Name = 'E5'; Available = 2; Consumed = 98; Enabled = 100; IsBreached = $true }
            [PSCustomObject]@{ Name = 'F3'; Available = 50; Consumed = 50; Enabled = 100; IsBreached = $false }
        )
        $warn = [char]::ConvertFromUtf32(0x26A0)
    }

    It 'produces a Teams message with an Adaptive Card' {
        $msg = New-LicenseCard -Data $data -Title 'Report' | ConvertFrom-Json
        $msg.type | Should -Be 'message'
        $msg.attachments[0].contentType | Should -Be 'application/vnd.microsoft.card.adaptive'
        $msg.attachments[0].content.type | Should -Be 'AdaptiveCard'
    }

    It 'has title, header, one row per license and footer' {
        $body = (New-LicenseCard -Data $data -Title 'Report' | ConvertFrom-Json).attachments[0].content.body
        @($body).Count | Should -Be 5
        $body[0].text | Should -Be 'Report'
    }

    It 'highlights breached rows and marks them with a warning icon in report mode' {
        $body = (New-LicenseCard -Data $data -Title 'Report' | ConvertFrom-Json).attachments[0].content.body
        $body[2].columns[0].items[0].color | Should -Be 'Attention'
        $body[2].columns[0].items[0].text | Should -Match $warn
        $body[3].columns[0].items[0].color | Should -Be 'Default'
    }

    It 'omits the warning icon in alert mode' {
        $body = (New-LicenseCard -Data $data -Title 'Alert' -AlertMode | ConvertFrom-Json).attachments[0].content.body
        $body[2].columns[0].items[0].text | Should -Be 'E5'
    }
}

Describe 'Script parameters' {
    It 'does not use the script root variable in parameter defaults (empty under powershell.exe -File)' {
        $path = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-M365LicenseReport.ps1'
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
        $ast.ParamBlock.Extent.Text | Should -Not -Match 'PSScriptRoot'
    }
}
