@{
    RootModule        = 'AppPackagerDiscovery.psm1'
    ModuleVersion     = '0.2.0'
    GUID              = '55db0b0c-9651-4da6-934c-8d42c7631cbf'
    Author            = 'AppPackager'
    Description       = 'Reads Add or Remove Programs inventory from the ConfigMgr site database and finds hidden packagers that clients already have installed.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        'Resolve-CMDatabaseTarget'
        'Split-CMSqlServerName'
        'Join-CMSqlServerName'
        'Get-CMInventorySnapshot'
        'Get-DiscoveryAdminServiceInventorySnapshot'
        'Find-DiscoveryCandidate'
        'Get-DiscoveryStatusText'
        'Test-MecmApplicationTitle'
        'Get-MecmApplicationNamePattern'
        'Get-MecmAppTitle'
        'Get-MecmTitleExtraWordCount'
        'Select-MecmApplicationMatch'
        'Test-MecmTitleStartsWith'
        'Find-MecmApplicationByName'
        'Get-VersionOrderKey'
        'Test-VersionIsPreRelease'
        'Remove-VersionPreReleaseWord'
        'ConvertTo-PythonReleaseVersion'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
