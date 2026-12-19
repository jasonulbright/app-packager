#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Import PFX: the checks of Set-WsusSigningCertificate on a certificate with an RSA 4096 key in a CNG key storage provider (Q-241, issue 192).

.DESCRIPTION
    The case makes a test certificate (RSA 4096, Microsoft Software Key Storage Provider, code signing) with a password that the test
    generates, writes it to a PFX file in a scratch folder, and runs the real Set-WsusSigningCertificate with the server calls replaced.
    The certificate and the folder are removed at the end. The password is a SecureString at every step and is never written to the output.
#>

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    $script:SavedBroker = $env:APP_PACKAGER_WSUS_NO_BROKER
    $env:APP_PACKAGER_WSUS_NO_BROKER = '1'
    Import-Module (Join-Path $script:Root 'Packagers\AppPackagerWsus.psd1') -Force -DisableNameChecking
    $script:Cert = $null
    $script:Work = Join-Path ([System.IO.Path]::GetTempPath()) ('q241-pfx-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $script:Work -Force | Out-Null
    $script:Pfx = Join-Path $script:Work 'signing.pfx'
    $script:Password = ConvertTo-SecureString -String ('Tp1-' + [guid]::NewGuid().ToString('N')) -AsPlainText -Force
    $script:WrongPassword = ConvertTo-SecureString -String ('Wr0-' + [guid]::NewGuid().ToString('N')) -AsPlainText -Force
    $script:CanMake = [bool](Get-Command New-SelfSignedCertificate -ErrorAction SilentlyContinue) -and [bool](Get-Command Export-PfxCertificate -ErrorAction SilentlyContinue)
    if ($script:CanMake) {
        $script:Cert = New-SelfSignedCertificate -Subject 'CN=Q241 Test Signing' -Type CodeSigningCert -KeyAlgorithm RSA -KeyLength 4096 `
            -Provider 'Microsoft Software Key Storage Provider' -KeyExportPolicy Exportable -CertStoreLocation 'Cert:\CurrentUser\My' -NotAfter (Get-Date).AddDays(2)
        [void](Export-PfxCertificate -Cert $script:Cert -FilePath $script:Pfx -Password $script:Password)
    }
}

AfterAll {
    if ($script:Cert) { Remove-Item -LiteralPath ('Cert:\CurrentUser\My\' + $script:Cert.Thumbprint) -DeleteKey -Force -ErrorAction SilentlyContinue }
    if ($script:Work -and (Test-Path -LiteralPath $script:Work)) { Remove-Item -LiteralPath $script:Work -Recurse -Force -ErrorAction SilentlyContinue }
    $env:APP_PACKAGER_WSUS_NO_BROKER = $script:SavedBroker
}

Describe 'Set-WsusSigningCertificate with an RSA 4096 CNG certificate' -Skip:(-not (Get-Command New-SelfSignedCertificate -ErrorAction SilentlyContinue)) {
    BeforeEach {
        Mock -ModuleName AppPackagerWsus Get-WsusServerConnection { [pscustomobject]@{ Name = 'WSUS-TEST' } }
        Mock -ModuleName AppPackagerWsus Assert-WsusAdministrator { }
        Mock -ModuleName AppPackagerWsus Set-WsusSigningCertificateCore { }
        Mock -ModuleName AppPackagerWsus Get-WsusServerStatus { 'status' }
        Mock -ModuleName AppPackagerWsus Write-WsusLog { }
    }

    It 'makes the test certificate with a 4096 bit key in the CNG provider' {
        $script:Cert.HasPrivateKey | Should -BeTrue
        $script:Cert.PublicKey.Key.KeySize | Should -Be 4096
    }

    It 'accepts the PFX file and gives the file and the SecureString to the server call' {
        $status = Set-WsusSigningCertificate -Settings @{} -PfxPath $script:Pfx -Password $script:Password
        $status | Should -Be 'status'
        Should -Invoke -ModuleName AppPackagerWsus Set-WsusSigningCertificateCore -Times 1 -Exactly -ParameterFilter { $Password -is [System.Security.SecureString] -and $PfxPath -like '*signing.pfx' }
    }

    It 'refuses a wrong password before the configuration of the server changes' {
        { Set-WsusSigningCertificate -Settings @{} -PfxPath $script:Pfx -Password $script:WrongPassword } | Should -Throw '*could not be opened*'
        Should -Invoke -ModuleName AppPackagerWsus Set-WsusSigningCertificateCore -Times 0 -Exactly
    }

    It 'refuses a password that is not a SecureString (the array that the prompt returned before the fix)' {
        { Set-WsusSigningCertificate -Settings @{} -PfxPath $script:Pfx -Password @([pscustomobject]@{ Name = 'Theme' }, $script:Password) } | Should -Throw
        Should -Invoke -ModuleName AppPackagerWsus Set-WsusSigningCertificateCore -Times 0 -Exactly
    }
}
