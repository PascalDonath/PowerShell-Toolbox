@{
    Severity     = @('Error', 'Warning')
    ExcludeRules = @(
        # Interactive installer and console logging intentionally write to the host
        'PSAvoidUsingWriteHost',
        # Internal helpers, not exported cmdlets; -WhatIf support adds no value here
        'PSUseShouldProcessForStateChangingFunctions',
        # False positive: script parameters used inside nested functions are not detected
        'PSReviewUnusedParameter',
        # Write-Log is a script-local helper, there is no built-in Write-Log on Windows PowerShell 5.1/7.x
        'PSAvoidOverwritingBuiltInCmdlets'
    )
}
