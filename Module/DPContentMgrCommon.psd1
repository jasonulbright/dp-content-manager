@{
    RootModule        = 'DPContentMgrCommon.psm1'
    ModuleVersion     = '2026.12.07.0031'
    GUID              = 'b2c3d4e5-f6a7-8901-bcde-f23456789012'
    Author            = 'Jason Ulbright'
    Description       = 'Configuration Manager distribution point content status, redistribution, validation, and orphan detection.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Logging and CM connection come from the vendored SuiteCommon
        # module (Lib\SuiteCommon), imported globally by the root module.

        # Content Retrieval
        'Get-AllDistributionPoints'
        'Get-AllContentObjects'
        'Get-ContentApplications'
        'Get-ContentPackages'
        'Get-ContentSUDPs'
        'Get-ContentBootImages'
        'Get-ContentOSImages'
        'Get-ContentDriverPackages'
        'Get-ContentTaskSequenceRefs'

        # Status Queries
        'Get-BulkDistributionStatus'
        'Get-ContentDistributionStatus'
        'ConvertTo-ContentStatusSummary'
        'ConvertTo-DPStatusSummary'

        # Actions
        'Invoke-RedistributeContent'
        'Remove-ContentFromDP'
        'Invoke-ContentValidation'
        'Assert-ContentActionResult'
        'Invoke-DpBulkOperation'
        'Get-RollupGlyph'
        'Get-StatusRowGlyph'
        'Format-ContentSize'
        'ConvertTo-DPRows'
        'ConvertTo-ContentRows'
        'ConvertTo-StatusIssueRows'
        'ConvertTo-ContentPerDPRows'
        'Format-StatusDate'
        'Find-OrphanedContent'
        'Get-DPStorageAnalysis'

        # Site data
        'Resolve-DpcmReportsPath'

        # Export
        'Export-ContentStatusCsv'
        'Export-ContentStatusHtml'
        'New-ContentStatusSummary'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @()
}
