@{
    RootModule        = 'AppPackagerWsus.psm1'
    ModuleVersion     = '0.1.0'
    GUID              = 'edadf35c-ae15-4ded-b15c-c44b22fe95b5'
    Author            = 'AppPackager'
    Description       = 'Publishes staged AppPackager installers to WSUS as locally published updates.'
    PowerShellVersion = '5.1'

    FunctionsToExport = @(
        # Settings and identity
        'Get-WsusClassificationNames'
        'ConvertTo-WsusPublishSettings'
        'Get-WsusIdentityTag'
        'Get-WsusIdentityLine'
        'Get-WsusUpdateIdentity'
        'ConvertFrom-WsusCatalogInput'

        # Mapping
        'ConvertTo-WsusMsiCommandLine'
        'ConvertTo-WsusApplicabilityRules'
        'Get-WsusCompatibilityFindings'

        # Server
        'Test-WsusAdministrationApi'
        'Test-WsusBrokerNeeded'
        'Invoke-WsusWindowsPowerShell'
        'Get-WsusServerStatus'
        'New-WsusSelfSignedSigningCertificate'
        'Set-WsusSigningCertificate'
        'Export-WsusSigningCertificate'
        'Get-WsusComputerGroupNames'

        # Publishing and server content
        'Publish-WsusSoftwareUpdate'
        'Get-WsusPublishedUpdates'
        'Set-WsusPublishedUpdateState'
        'Get-WsusPlanDigest'
        'Invoke-WsusExpireSuperseded'
        'Update-WsusPublishedUpdateText'
        'Get-WsusOrphanPackageFolders'
        'Invoke-WsusServerCleanup'
        'Export-WsusPublishedUpdateList'
        'Invoke-WsusUpdateCommand'
        'Import-WsusCatalogUpdate'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
