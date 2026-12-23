@{
    RootModule        = 'SuiteCommon.psm1'
    ModuleVersion = '2026.12.23.0149'
    GUID              = '7c1f2a9e-4b3d-4f8a-9c6e-2d5b8e1a7f40'
    Author            = 'Jason Ulbright'
    Description       = 'Shared core for the Configuration Manager tool suite: logging, CM site connection, settings persistence, window chrome, theming, dialogs.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Logging
        'Initialize-Logging'
        'Write-Log'
        'Write-LogErrorRecord'

        # CM Connection
        'Resolve-ConfigurationManagerModulePath'
        'Connect-CMSite'
        'Disconnect-CMSite'
        'Test-CMConnection'
        'Test-SuiteCMDriveProvider'
        'Get-CMConnectionInfo'
        'Test-CMSiteCodeMatchesProvider'

        # Settings
        'Read-SuiteSettings'
        'Save-SuiteSettings'

        # Identity
        'Get-SuiteCommonVersion'
        'Get-SuiteErrorText'
        'Repair-WindowsPowerShellModulePath'

        # Site data contract
        'Test-SuiteSiteCode'
        'Test-SuiteSiteName'
        'ConvertFrom-SuiteSiteFolderName'
        'Get-SuiteFreeSiteFolderName'
        'Get-SuiteDataRoot'
        'Get-SuiteSiteFolder'
        'Get-SuiteActiveSite'
        'Get-SuiteSiteList'
        'ConvertTo-SuiteSettingsTable'
        'Enter-SuiteFileLock'
        'Exit-SuiteFileLock'
        'Set-SuiteSiteIdentity'
        'Set-SuiteActiveSite'
        'Resolve-SuiteToolSite'
        'Resolve-SuiteToolPath'
        'Read-SuiteToolPrefs'
        'Save-SuiteToolPrefs'
        'Set-SuiteFooterNote'
        'Start-SuiteSiteWatch'
        'Invoke-SuiteSiteMigration'
        'Format-SuiteSiteMigrationReport'

        # Handoff files
        'Get-SuiteHandoffPath'
        'Write-SuiteHandoff'
        'Read-SuiteHandoff'
        'ConvertTo-SuiteStaleHours'
        'Format-SuiteAge'
        'Get-SuiteDataAge'
        'ConvertFrom-SuiteUtcText'

        # Window chrome
        'Get-TitleBarDragHeight'
        'Get-InputAncestors'
        'Test-IsWindowCommandPoint'
        'Add-NativeTitleBarHitTestHook'
        'Remove-NativeTitleBarHitTestHook'
        'Switch-WindowMaximized'
        'Install-TitleBarDragFallback'
        'Save-WindowState'
        'Restore-WindowState'

        # Theming
        'Initialize-SuiteTheme'
        'Update-TitleBarBrushes'
        'Set-SuiteTitleForeground'
        'Set-SuiteAccentButtonResource'
        'Register-SuiteTitleForeground'
        'Update-SidebarButtonTheme'
        'Set-ButtonTheme'
        'Set-DialogTheme'
        'Add-SuiteImplicitStyle'
        'Get-SuiteFooterStyle'
        'Format-SuiteFooterSite'
        'Initialize-SuiteFooter'
        'Update-SuiteFooter'

        # Dialogs
        'Show-ThemedMessage'
        'Show-ConfirmDialog'

        # Background work
        'New-SuiteBgRunspace'
        'Stop-SuiteBgWork'
        'Close-SuiteBgRunspace'
        'Start-SuiteBgWork'
        'Receive-SuiteBgWork'
        'Test-SuiteTransientFault'
        'Invoke-SuiteCMRead'
        'Get-SuiteCollectionMemberPlan'
        'Get-SuiteCollectionMemberChunk'
        'Read-SuiteCollectionMember'
        'Invoke-SuiteUiWork'
        'Add-SuiteWorkItem'
        'Test-SuiteWorkCancel'
        'Test-SuiteUiWorkActive'

        # Window test helpers
        'Get-SuiteContrastRatio'
        'Get-SuiteVisualDescendant'
        'Test-SuiteVisibleInTree'
        'Get-SuiteButtonRow'
        'Get-SuiteWindowChrome'
        'Get-SuiteWindowBody'
        'Get-SuiteTitleBarContrast'
        'Close-SuiteOpenWindow'
        'Get-SuiteRelativeLuminance'
        'Get-SuiteButtonStateReport'

        # CM widgets
        'Build-CollectionTree'
        'Show-CollectionPickerDialog'

        # Suite update
        'Get-SuiteInstallInfo'
        'Get-SuiteUpdateCachePath'
        'Read-SuiteUpdateCache'
        'Save-SuiteUpdateCache'
        'Test-SuiteUpdateDue'
        'ConvertFrom-SuiteReleaseTag'
        'Compare-SuiteVersion'
        'Invoke-SuiteHttpGet'
        'Get-SuiteLatestRelease'
        'Get-SuiteUpdateState'
        'Get-SuiteUpdateDownload'
        'Start-SuiteUpdateInstaller'
        'Start-SuiteUpdateNotice'

        # CSV export and STA relaunch
        'ConvertTo-SuiteNativeArgument'
        'ConvertTo-SuiteCsvSafeValue'
        'Export-SuiteCsv'
        'Get-SuiteStaRelaunchArgument'
    )

    CmdletsToExport   = @()
    VariablesToExport  = @()
    AliasesToExport    = @()
}
