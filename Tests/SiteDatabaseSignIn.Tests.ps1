#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The site database account: the password stays protected and bound, and the signed-in account is never used
    in place of another one.

.DESCRIPTION
    No SQL Server and no ConfigMgr. The data root and the preferences file are temp folders, the site code is AB1
    and the hosts use example.com. The functions of the window are lifted out of start-apppackager.ps1 by AST.
#>

BeforeDiscovery {
    $script:Unreadable = @(
        @{ Name = 'a damaged preferences file'; Damage = 'preferences' }
        @{ Name = 'a damaged settings file of the site'; Damage = 'site' }
        @{ Name = 'a locked settings file of the site'; Damage = 'locked' }
        @{ Name = 'a missing settings file with a copy that names another account'; Damage = 'sidecar' }
    )
}

BeforeAll {
    Add-Type -AssemblyName System.Security
    # A network logon, for example a remote session, can have no DPAPI user key. Each test that protects a password
    # asks when it runs: the answer can change during a long run.
    function script:Skip-WithoutDpapi {
        try { [void][System.Security.Cryptography.ProtectedData]::Protect([byte[]](1, 2), $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser) }
        catch { Set-ItResult -Skipped -Because ('DPAPI cannot protect in this session: ' + $_.Exception.GetBaseException().Message) }
    }

    $script:RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:RepoRoot 'Packagers\AppPackagerCommon.psd1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:RepoRoot 'Packagers\SiteDatabaseSignIn.psm1') -Force -DisableNameChecking -Global
    Import-Module (Join-Path $script:RepoRoot 'Packagers\AppPackagerDiscovery.psm1') -Force -DisableNameChecking -Global

    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
    if ($errors) { throw ($errors.Message -join '; ') }
    foreach ($name in 'Read-Preferences', 'Write-PreferenceFile', 'Save-Preferences', 'Enable-AppSite', 'Get-LegacySiteSource', 'Set-ActiveSiteHint', 'Resolve-FirstRunCompleted',
        'Get-DeploymentTargetNames', 'Get-KnownDeploymentTarget', 'Set-DeploymentTypeContentEnvironment', 'Get-PackagerPreferenceMirror',
        'Get-AppSiteDatabaseSetting', 'Get-AppSiteDatabaseTarget', 'Get-AppSiteDatabaseStoredPassword', 'Get-AppSiteDatabaseSignIn', 'Save-AppSiteDatabasePassword',
        'Sync-AppSiteDatabasePreference', 'Save-AppPreferenceEdit') {
        $fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }.GetNewClosure(), $false)
        if (-not $fn) { throw "start-apppackager.ps1 no longer defines $name." }
        . ([scriptblock]::Create($fn.Extent.Text))
    }
    function Get-PreferencesPath { $script:PrefsFile }

    function script:New-TestSecret {
        param([string]$Text = ('Pw-' + [guid]::NewGuid().ToString('N')))
        $secure = New-Object System.Security.SecureString
        foreach ($c in $Text.ToCharArray()) { $secure.AppendChar($c) }
        [pscustomobject]@{ Text = $Text; Secure = $secure }
    }

    function script:New-Fixture {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ('sqlsignin-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path (Join-Path $root 'app\Packagers'), (Join-Path $root 'out'), (Join-Path $root 'local') -Force | Out-Null
        $script:Saved = @{}
        foreach ($n in 'APP_PACKAGER_DATA_ROOT', 'APP_PACKAGER_SITE', 'SUITE_CM_SITECODE', 'LOCALAPPDATA') { $script:Saved[$n] = [Environment]::GetEnvironmentVariable($n) }
        $env:APP_PACKAGER_DATA_ROOT = Join-Path $root 'data'
        $env:APP_PACKAGER_SITE = 'AB1'
        $env:SUITE_CM_SITECODE = $null
        $env:LOCALAPPDATA = Join-Path $root 'local'
        $script:PrefsFile = Join-Path $root 'app\AppPackager.preferences.json'
        $folder = Get-SuiteSiteFolder -SiteCode 'AB1'
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        Update-AppSiteIdentity -SiteName 'AB1' -Provider 'cm01.example.com'
        $script:SiteSettings = Join-Path $folder 'settings.json'
        $root
    }
    function script:Remove-Fixture {
        param([string]$Root)
        foreach ($n in $script:Saved.Keys) { [Environment]::SetEnvironmentVariable($n, $script:Saved[$n]) }
        Remove-Item -LiteralPath $Root -Recurse -Force -ErrorAction SilentlyContinue
    }

    # Saves AB1 with another account and its password, as Options does.
    function script:Save-TestAccount {
        param([string]$Account = 'WindowsAccount', [string]$UserName = 'EXAMPLE\reader', [securestring]$Password, [string]$SqlServer = 'sql01.example.com')
        $prefs = Read-Preferences
        $prefs.SiteCode = 'AB1'
        $prefs.ProviderMachineName = 'cm01.example.com'
        $prefs.DiscoverySqlServer = $SqlServer
        $prefs.SiteDatabaseSignIn.Account = $Account
        $prefs.SiteDatabaseSignIn.UserName = $UserName
        $prefs.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
        Save-AppSiteDatabasePassword -Prefs $prefs -Password $Password
        Save-Preferences -Prefs $prefs
    }
}

Describe 'Account kind and user name' {
    It 'reads "<Value>" as <Expected>' -ForEach @(
        @{ Value = ''; Expected = 'SignedInAccount' }
        @{ Value = 'windowsaccount'; Expected = 'WindowsAccount' }
        @{ Value = 'SqlLogin'; Expected = 'SqlLogin' }
    ) {
        Get-SiteDatabaseAccountKind -Value $Value | Should -BeExactly $Expected
    }

    It 'reads no kind from "<Value>"' -ForEach @(@{ Value = 'ManagedIdentity' }, @{ Value = 'Unreadable' }, @{ Value = '1' }) {
        Get-SiteDatabaseAccountKind -Value $Value | Should -BeNullOrEmpty
    }

    It 'accepts the user name "<User>" for <Account>' -ForEach @(
        @{ Account = 'WindowsAccount'; User = 'EXAMPLE\reader' }
        @{ Account = 'WindowsAccount'; User = 'reader@example.com' }
        @{ Account = 'SqlLogin'; User = 'reader' }
    ) {
        Get-SiteDatabaseUserNameProblem -Account $Account -UserName $User | Should -BeExactly ''
    }

    It 'refuses the user name "<User>" for <Account>' -ForEach @(
        @{ Account = 'WindowsAccount'; User = 'reader' }
        @{ Account = 'WindowsAccount'; User = '' }
        @{ Account = 'WindowsAccount'; User = '@example.com' }
        @{ Account = 'SqlLogin'; User = '   ' }
    ) {
        Get-SiteDatabaseUserNameProblem -Account $Account -UserName $User | Should -Not -BeNullOrEmpty
    }
}

Describe 'The stored password is bound' {
    BeforeAll {
        $script:Secret = New-TestSecret
        $script:Bound = @{ SiteCode = 'AB1'; Account = 'WindowsAccount'; UserName = 'EXAMPLE\reader'; SqlServer = 'sql01.example.com'; ProviderMachineName = 'cm01.example.com' }
        $script:Stored = $null
    }
    BeforeEach {
        Skip-WithoutDpapi
        if (-not $script:Stored) { $script:Stored = Protect-SiteDatabasePassword -Password $script:Secret.Secure -Binding (Get-SiteDatabasePasswordBinding @script:Bound) }
    }

    It 'holds no plain text' {
        $script:Stored | Should -Not -BeNullOrEmpty
        $script:Stored | Should -Not -BeLike "*$($script:Secret.Text)*"
        [System.Text.Encoding]::Unicode.GetString([Convert]::FromBase64String($script:Stored)) | Should -Not -BeLike "*$($script:Secret.Text)*"
    }

    It 'opens for the same site, account, user name and server, whatever the case' {
        $same = $script:Bound.Clone(); $same.UserName = 'example\READER'; $same.SqlServer = 'SQL01.example.com'
        $secure = Unprotect-SiteDatabasePassword -Value $script:Stored -Binding (Get-SiteDatabasePasswordBinding @same)
        (New-Object System.Management.Automation.PSCredential('u', $secure)).GetNetworkCredential().Password | Should -BeExactly $script:Secret.Text
    }

    It 'does not open for another <Part>' -ForEach @(
        @{ Part = 'SiteCode'; Value = 'CD2' }
        @{ Part = 'Account'; Value = 'SqlLogin' }
        @{ Part = 'UserName'; Value = 'EXAMPLE\other' }
        @{ Part = 'SqlServer'; Value = 'sql02.example.com' }
    ) {
        $other = $script:Bound.Clone(); $other[$Part] = $Value
        Unprotect-SiteDatabasePassword -Value $script:Stored -Binding (Get-SiteDatabasePasswordBinding @other) | Should -BeNullOrEmpty
    }

    It 'binds to the SMS Provider while the SQL server is empty' {
        $byProvider = $script:Bound.Clone(); $byProvider.SqlServer = ''
        $other = $byProvider.Clone(); $other.ProviderMachineName = 'cm02.example.com'
        $stored = Protect-SiteDatabasePassword -Password $script:Secret.Secure -Binding (Get-SiteDatabasePasswordBinding @byProvider)
        Unprotect-SiteDatabasePassword -Value $stored -Binding (Get-SiteDatabasePasswordBinding @byProvider) | Should -Not -BeNullOrEmpty
        Unprotect-SiteDatabasePassword -Value $stored -Binding (Get-SiteDatabasePasswordBinding @other) | Should -BeNullOrEmpty
    }

    It 'reads a damaged value as no password' {
        Unprotect-SiteDatabasePassword -Value 'not-base64!' -Binding (Get-SiteDatabasePasswordBinding @script:Bound) | Should -BeNullOrEmpty
        Unprotect-SiteDatabasePassword -Value 'AAAA' -Binding (Get-SiteDatabasePasswordBinding @script:Bound) | Should -BeNullOrEmpty
    }
}

Describe 'Get-SiteDatabaseSignIn never falls back to the signed-in account' {
    BeforeAll {
        $script:Call = @{ SiteCode = 'AB1'; SqlServer = 'sql01.example.com'; ProviderMachineName = 'cm01.example.com'; SettingsLocation = 'Options, Connections, ConfigMgr' }
    }

    It 'gives no sign-in for the signed-in account' {
        Get-SiteDatabaseSignIn @script:Call -Account '' -UserName '' -ProtectedValue '' | Should -BeNullOrEmpty
        Get-SiteDatabaseSignIn @script:Call -Account 'SignedInAccount' -UserName '' -ProtectedValue '' | Should -BeNullOrEmpty
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'an unknown account kind'; Account = 'ManagedIdentity'; User = 'x'; Problem = ''; Like = '*does not know*' }
        @{ Name = 'settings that were not read'; Account = 'Unreadable'; User = ''; Problem = ''; Like = '*could not be read*' }
        @{ Name = 'a settings problem'; Account = ''; User = ''; Problem = 'the preferences file is damaged or locked'; Like = '*cannot be read*' }
        @{ Name = 'a user name without a domain'; Account = 'WindowsAccount'; User = 'reader'; Problem = ''; Like = '*DOMAIN\user*' }
        @{ Name = 'no stored password'; Account = 'SqlLogin'; User = 'reader'; Problem = ''; Like = '*signed-in account is not used instead*' }
    ) {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account $Account -UserName $User -ProtectedValue '' -SettingsProblem $Problem
        $signIn | Should -Not -BeNullOrEmpty
        $signIn.Refusal | Should -BeLike $Like
    }

    It 'does not open a connection for a refused sign-in' {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account 'ManagedIdentity' -UserName 'x' -ProtectedValue ''
        $connection = [pscustomobject]@{ Opened = $false }
        $connection | Add-Member -MemberType ScriptMethod -Name Open -Value { $this.Opened = $true }
        { Open-SiteDatabaseConnection -Connection $connection -SignIn $signIn } | Should -Throw '*does not know*'
        $connection.Opened | Should -BeFalse
    }

    It 'throws the refusal from Get-CMInventorySnapshot and opens no connection' {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account 'SqlLogin' -UserName 'reader' -ProtectedValue ''
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery { throw 'a connection was opened' }
        { Get-CMInventorySnapshot -Server 'sql01.example.com' -Database 'CM_AB1' -SignIn $signIn } | Should -Throw '*No password is stored*'
        Should -Invoke -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery -Times 0
    }
}

Describe 'The connection string holds no credential' {
    BeforeAll {
        $script:Secret = New-TestSecret
        $script:Base = 'Data Source=sql01.example.com;Initial Catalog=CM_AB1;Integrated Security=True'
    }

    It 'has no user and no password for <Account>, and no connection pool' -ForEach @(
        @{ Account = 'WindowsAccount'; User = 'EXAMPLE\reader'; Integrated = $true }
        @{ Account = 'SqlLogin'; User = 'readerlogin'; Integrated = $false }
    ) {
        $signIn = Get-SiteDatabaseSignIn -Account $Account -UserName $User -TypedPassword $script:Secret.Secure -SiteCode 'AB1' -SqlServer 'sql01.example.com' -SettingsLocation 'Options'
        $connection = New-SiteDatabaseConnection -ConnectionString $script:Base -SignIn $signIn
        try {
            $text = $connection.ConnectionString
            $text | Should -Not -BeLike "*$($script:Secret.Text)*"
            $text | Should -Not -BeLike "*$User*"
            $text | Should -Not -Match 'Password=|Pwd=|User ID='
            $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder -ArgumentList $text
            $builder['Integrated Security'] | Should -Be $Integrated
            $builder['Pooling'] | Should -BeFalse
        }
        finally { $connection.Dispose() }
    }

    It 'keeps the connection string of the signed-in account' {
        $connection = New-SiteDatabaseConnection -ConnectionString $script:Base
        try { $connection.ConnectionString | Should -BeExactly $script:Base }
        finally { $connection.Dispose() }
    }

    It 'gives no password in the message of a failed connection' {
        $signIn = Get-SiteDatabaseSignIn -Account 'SqlLogin' -UserName 'reader' -TypedPassword $script:Secret.Secure -SiteCode 'AB1' -SqlServer '127.0.0.1,9' -SettingsLocation 'Options'
        $caught = $null
        try { Get-CMInventorySnapshot -Server '127.0.0.1,9' -Database 'CM_AB1' -TimeoutSeconds 2 -SignIn $signIn } catch { $caught = $_ }
        $caught | Should -Not -BeNullOrEmpty
        ($caught | Out-String) | Should -Not -BeLike "*$($script:Secret.Text)*"
        $caught.Exception.ToString() | Should -Not -BeLike "*$($script:Secret.Text)*"
    }
}

Describe 'The check of the account that SQL Server saw' {
    It 'fails when SQL Server saw the signed-in account in place of the other account' {
        InModuleScope SiteDatabaseSignIn {
            $signIn = [pscustomobject]@{ Account = 'WindowsAccount'; UserName = 'EXAMPLE\reader' }
            $sid = 'S-1-5-21-1-2-3-1001'
            $caught = $null
            try { Assert-SiteDatabaseLogin -ServerSid (ConvertTo-SiteDatabaseSidText -Sid $sid) -ServerLogin 'EXAMPLE\me' -SignIn $signIn -OwnName 'EXAMPLE\me' -OwnSid $sid }
            catch { $caught = $_ }
            $caught.Exception.Data['SiteDatabaseSignIn'] | Should -BeExactly 'sameLogin'
        }
    }

    It 'passes when SQL Server saw another account, and when the entered account is the signed-in account' {
        InModuleScope SiteDatabaseSignIn {
            $sid = 'S-1-5-21-1-2-3-1001'
            { Assert-SiteDatabaseLogin -ServerSid '0x0105' -ServerLogin 'EXAMPLE\reader' -SignIn ([pscustomobject]@{ Account = 'WindowsAccount'; UserName = 'EXAMPLE\reader' }) -OwnName 'EXAMPLE\me' -OwnSid $sid } | Should -Not -Throw
            { Assert-SiteDatabaseLogin -ServerSid (ConvertTo-SiteDatabaseSidText -Sid $sid) -ServerLogin 'EXAMPLE\me' -SignIn ([pscustomobject]@{ Account = 'WindowsAccount'; UserName = 'example\me' }) -OwnName 'EXAMPLE\me' -OwnSid $sid } | Should -Not -Throw
        }
    }
}

Describe 'Sign-in failures' {
    It 'counts SQL error <Number> as <Expected>' -ForEach @(
        @{ Number = 18456; Expected = $true }
        @{ Number = 18486; Expected = $true }
        @{ Number = 4060; Expected = $false }
        @{ Number = 53; Expected = $false }
    ) {
        $failure = New-Object System.Exception -ArgumentList 'SQL error'
        $failure | Add-Member -NotePropertyName Number -NotePropertyValue $Number
        Test-SiteDatabaseSignInFailure -Exception $failure | Should -Be $Expected
    }
}

Describe 'The account of a site in the files' {
    BeforeEach {
        $script:Root = New-Fixture
        $script:Secret = New-TestSecret
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'stores the account with the site and the password only in the preferences file' {
        Skip-WithoutDpapi
        Save-TestAccount -Password $script:Secret.Secure

        $site = Get-Content -LiteralPath $script:SiteSettings -Raw
        $prefs = Get-Content -LiteralPath $script:PrefsFile -Raw
        $site | Should -Not -BeLike "*$($script:Secret.Text)*"
        $prefs | Should -Not -BeLike "*$($script:Secret.Text)*"
        $site | Should -Not -Match 'Protected'
        $saved = $site | ConvertFrom-Json
        $saved.SiteDatabaseSignIn.Account | Should -BeExactly 'WindowsAccount'
        @($saved.SiteDatabaseSignIn.PSObject.Properties.Name) | Should -Be @('Account', 'UserName')

        $signIn = Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)
        $signIn.Refusal | Should -BeExactly ''
        $signIn.Account | Should -BeExactly 'WindowsAccount'
    }

    It 'does not use the password for another SQL Server' {
        Skip-WithoutDpapi
        Save-TestAccount -Password $script:Secret.Secure
        $prefs = Read-Preferences
        $prefs.DiscoverySqlServer = 'sql02.example.com'
        (Get-AppSiteDatabaseSignIn -Prefs $prefs).Refusal | Should -BeLike '*No password is stored*'
    }

    It 'removes the password when the signed-in account is saved' {
        Skip-WithoutDpapi
        Save-TestAccount -Password $script:Secret.Secure
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
        (Read-Preferences).SiteDatabasePasswordsProtected.PSObject.Properties['AB1'] | Should -BeNullOrEmpty
        Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences) | Should -BeNullOrEmpty
    }

    It 'does not put an old value in memory over a change of the other app' {
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
        $old = Read-Preferences
        $site = Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json
        $site.SiteDatabaseSignIn = [pscustomobject]@{ Account = 'SqlLogin'; UserName = 'reader' }
        $site | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:SiteSettings -Encoding UTF8

        Save-Preferences -Prefs $old

        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'SqlLogin'
    }

    It 'keeps an account kind that this version does not know' {
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
        $site = Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json
        $site.SiteDatabaseSignIn = [pscustomobject]@{ Account = 'LaterKind'; UserName = 'x' }
        $site | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:SiteSettings -Encoding UTF8

        Save-Preferences -Prefs (Read-Preferences)

        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'LaterKind'
        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -BeLike '*does not know*'
    }

    It 'refuses the signed-in account for <Name>' -ForEach $script:Unreadable {
        Save-TestAccount
        $lock = $null
        try {
            if ($Damage -eq 'preferences') { Set-Content -LiteralPath $script:PrefsFile -Value '{ broken' }
            elseif ($Damage -eq 'site') { Set-Content -LiteralPath $script:SiteSettings -Value '{ broken' }
            elseif ($Damage -eq 'locked') { $lock = [System.IO.File]::Open($script:SiteSettings, 'Open', 'ReadWrite', 'None') }
            else { Move-Item -LiteralPath $script:SiteSettings -Destination ($script:SiteSettings + '.bak') }

            $signIn = Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)

            $signIn | Should -Not -BeNullOrEmpty
            $signIn.Refusal | Should -Not -BeNullOrEmpty
        }
        finally { if ($lock) { $lock.Dispose() } }
    }

    It 'does not write the signed-in account over a damaged settings file of the site' {
        Save-TestAccount
        Set-Content -LiteralPath $script:SiteSettings -Value '{ broken'

        Save-Preferences -Prefs (Read-Preferences)

        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'Unreadable'
    }

    It 'leaves the account and the password out of a site file' {
        Skip-WithoutDpapi
        Save-TestAccount -Password $script:Secret.Secure
        $zip = Join-Path $script:Root 'out\site.zip'
        (Export-AppSiteFile -SiteName 'AB1' -Path $zip).Ok | Should -BeTrue
        $out = Join-Path $script:Root 'out\open'
        Expand-Archive -LiteralPath $zip -DestinationPath $out
        $all = (Get-ChildItem -LiteralPath $out -Recurse -File | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }) -join "`n"
        $all | Should -Not -BeLike "*$($script:Secret.Text)*"
        $all | Should -Not -Match 'SiteDatabase|EXAMPLE\\\\reader'
    }
}

Describe 'A save of a second window (<Layout> layout)' -ForEach @(@{ Layout = 'site' }, @{ Layout = 'single-site' }) {
    BeforeAll {
        # What another window left in the files: the account, and the protected password of each site.
        function script:Set-OtherWindowSave {
            param([string]$Layout, [string]$Account, [string]$UserName, [hashtable]$ProtectedValues = @{})
            $signIn = [pscustomobject]@{ Account = $Account; UserName = $UserName }
            $files = @($script:PrefsFile)
            if ($Layout -eq 'site') { $files += $script:SiteSettings }
            foreach ($file in $files) {
                $data = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
                $data | Add-Member -NotePropertyName SiteDatabaseSignIn -NotePropertyValue $signIn -Force
                if ($file -eq $script:PrefsFile) { $data | Add-Member -NotePropertyName SiteDatabasePasswordsProtected -NotePropertyValue ([pscustomobject]$ProtectedValues) -Force }
                $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $file -Encoding UTF8
            }
        }
        function script:Get-StoredMap { (Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json).SiteDatabasePasswordsProtected }
    }
    BeforeEach {
        $script:Root = New-Fixture
        if ($Layout -eq 'single-site') { $env:APP_PACKAGER_SITE = $null }
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'keeps the account and the passwords that the other window saved' {
        Set-OtherWindowSave -Layout $Layout -Account 'SignedInAccount' -UserName '' -ProtectedValues @{ AB1 = 'old' }
        $first = Read-Preferences
        Set-OtherWindowSave -Layout $Layout -Account 'SqlLogin' -UserName 'reader' -ProtectedValues @{ AB1 = 'new'; CD2 = 'other' }

        $first.CompanyName = 'theme switch'
        Save-Preferences -Prefs $first

        $setting = Get-AppSiteDatabaseSetting
        $setting.Account | Should -BeExactly 'SqlLogin'
        $setting.UserName | Should -BeExactly 'reader'
        (Get-StoredMap).AB1 | Should -BeExactly 'new'
        (Get-StoredMap).CD2 | Should -BeExactly 'other'
        (Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'SqlLogin'
    }

    It 'changes only the password entry of its own site when its account changed' {
        Set-OtherWindowSave -Layout $Layout -Account 'SqlLogin' -UserName 'reader' -ProtectedValues @{ AB1 = 'old' }
        $first = Read-Preferences
        Set-OtherWindowSave -Layout $Layout -Account 'SqlLogin' -UserName 'reader' -ProtectedValues @{ AB1 = 'old'; CD2 = 'other' }

        $first.SiteDatabaseSignIn.Account = 'SignedInAccount'
        $first.SiteDatabaseSignIn.UserName = ''
        $first.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
        Save-AppSiteDatabasePassword -Prefs $first
        Save-Preferences -Prefs $first

        (Get-AppSiteDatabaseSetting).Account | Should -BeExactly 'SignedInAccount'
        (Get-StoredMap).PSObject.Properties['AB1'] | Should -BeNullOrEmpty
        (Get-StoredMap).CD2 | Should -BeExactly 'other'
    }

    It 'does not write its own change a second time' {
        $first = Read-Preferences
        $first.SiteDatabaseSignIn.Account = 'WindowsAccount'
        $first.SiteDatabaseSignIn.UserName = 'EXAMPLE\reader'
        $first.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
        Save-Preferences -Prefs $first
        Set-OtherWindowSave -Layout $Layout -Account 'SqlLogin' -UserName 'reader'

        Save-Preferences -Prefs $first

        (Get-AppSiteDatabaseSetting).Account | Should -BeExactly 'SqlLogin'
    }

    It 'does not write the signed-in account while the files cannot be read' {
        $first = Read-Preferences
        $damaged = $(if ($Layout -eq 'site') { $script:SiteSettings } else { $script:PrefsFile })
        Set-Content -LiteralPath $damaged -Value '{ broken'

        Save-Preferences -Prefs $first

        (Get-Content -LiteralPath $damaged -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'Unreadable'
    }
}

Describe 'A value that names no account (<Layout> layout)' -ForEach @(@{ Layout = 'site' }, @{ Layout = 'single-site' }) {
    BeforeAll {
        # The file that holds the account in this layout.
        function script:Get-AccountFile { param([string]$Layout) if ($Layout -eq 'site') { $script:SiteSettings } else { $script:PrefsFile } }
        # Replaces the SiteDatabaseSignIn value of the account file with a JSON text, or removes it.
        function script:Set-AccountValue {
            param([string]$Layout, [string]$Json, [switch]$Remove)
            $file = Get-AccountFile -Layout $Layout
            $data = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
            if ($Remove) { $data.PSObject.Properties.Remove('SiteDatabaseSignIn') }
            else { $data | Add-Member -NotePropertyName SiteDatabaseSignIn -NotePropertyValue (ConvertFrom-Json -InputObject ('{"v":' + $Json + '}')).v -Force }
            $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $file -Encoding UTF8
        }
        # A protected value in the preferences file. No test opens it.
        function script:Add-StoredValue {
            $data = Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json
            $data | Add-Member -NotePropertyName SiteDatabasePasswordsProtected -NotePropertyValue ([pscustomobject]@{ AB1 = 'kept' }) -Force
            $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        }
    }
    BeforeEach {
        $script:Root = New-Fixture
        if ($Layout -eq 'single-site') { $env:APP_PACKAGER_SITE = $null }
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'refuses the value <Json>' -ForEach @(
        @{ Json = '"WindowsAccount"' }
        @{ Json = '5' }
        @{ Json = '["SignedInAccount"]' }
        @{ Json = '{"Account":["SignedInAccount"]}' }
        @{ Json = '{"Account":"","UserName":"EXAMPLE\\reader"}' }
    ) {
        Set-AccountValue -Layout $Layout -Json $Json

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
        Save-Preferences -Prefs (Read-Preferences)
        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'refuses an account file that holds no object' {
        Set-Content -LiteralPath (Get-AccountFile -Layout $Layout) -Value '"text"'

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'refuses when the account is lost and a password is stored' {
        Set-AccountValue -Layout $Layout -Remove
        Add-StoredValue

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -BeLike '*password is stored*'
        Save-Preferences -Prefs (Read-Preferences)
        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'keeps the default when no account is named and no password is stored' {
        Set-AccountValue -Layout $Layout -Remove

        Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences) | Should -BeNullOrEmpty
    }

    It 'keeps an explicit signed-in account beside a stored password' {
        Add-StoredValue

        Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences) | Should -BeNullOrEmpty
    }
}

Describe 'A settings file of the site that loses or holds back the account' {
    BeforeEach { $script:Root = New-Fixture }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'refuses when the file is gone, a password is stored and the folder holds nothing else' {
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
        $data = Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json
        $data | Add-Member -NotePropertyName SiteDatabasePasswordsProtected -NotePropertyValue ([pscustomobject]@{ AB1 = 'kept' }) -Force
        $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        Get-ChildItem -LiteralPath (Split-Path $script:SiteSettings) -File -Recurse | Where-Object { $_.Name -ne 'site.json' } | Remove-Item -Force

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'does not write, and says so, while another program holds the file' {
        Save-TestAccount -Account 'SqlLogin' -UserName 'reader'
        $prefs = Read-Preferences
        $prefs.SiteDatabaseSignIn.Account = 'SignedInAccount'
        $prefs.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
        $lock = [System.IO.File]::Open($script:SiteSettings, 'Open', 'ReadWrite', 'None')
        try { { Save-Preferences -Prefs $prefs } | Should -Throw }
        finally { $lock.Dispose() }

        $prefs.SiteDatabaseSignIn.Changed | Should -BeTrue
        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'SqlLogin'

        Save-Preferences -Prefs $prefs
        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'SignedInAccount'
    }

    It 'says that the preferences file was not written, and keeps the change' {
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
        $prefs = Read-Preferences
        $prefs.SiteDatabaseSignIn.Account = 'SqlLogin'
        $prefs.SiteDatabaseSignIn.UserName = 'reader'
        $prefs.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
        Set-ItemProperty -LiteralPath $script:PrefsFile -Name IsReadOnly -Value $true
        try { { Save-Preferences -Prefs $prefs } | Should -Throw }
        finally { Set-ItemProperty -LiteralPath $script:PrefsFile -Name IsReadOnly -Value $false }

        $prefs.SiteDatabaseSignIn.Changed | Should -BeTrue
    }

    It 'gives Discover the password that another window saved' {
        Skip-WithoutDpapi
        Save-TestAccount -Password (New-TestSecret -Text 'first-one').Secure
        $old = Read-Preferences
        Save-TestAccount -Password (New-TestSecret -Text 'second-one').Secure

        $signIn = Get-AppSiteDatabaseSignIn -Prefs $old

        $signIn.Refusal | Should -BeExactly ''
        (New-Object System.Net.NetworkCredential('', $signIn.Password)).Password | Should -BeExactly 'second-one'
    }
}

Describe 'The start of the window' {
    It 'defines every function of the first save before the save' {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'start-apppackager.ps1'), [ref]$tokens, [ref]$errors)
        $defined = @{}
        foreach ($fn in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $defined[$fn.Name] = $fn }
        # The first save of the script itself, not one inside a function.
        $first = @($ast.EndBlock.Statements | Where-Object { $_ -isnot [System.Management.Automation.Language.FunctionDefinitionAst] -and $_.Extent.Text -match '\bSave-Preferences\b' })[0]
        $first | Should -Not -BeNullOrEmpty

        $seen = @{}
        $queue = New-Object System.Collections.Generic.Queue[string]
        $queue.Enqueue('Write-PreferenceFile')
        $late = @()
        while ($queue.Count -gt 0) {
            $name = $queue.Dequeue()
            if ($seen.ContainsKey($name)) { continue }
            $seen[$name] = $true
            $fn = $defined[$name]
            if ($fn.Extent.StartOffset -gt $first.Extent.StartOffset) { $late += $name }
            foreach ($command in $fn.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $called = $command.GetCommandName()
                if ($called -and $defined.ContainsKey($called)) { $queue.Enqueue($called) }
            }
        }
        $late | Should -BeNullOrEmpty
    }
}

Describe 'A save beside another writer' {
    BeforeAll {
        # Holds the file lock of the shared library for a path in a second thread. While it holds the lock it can
        # write a text to the file, and it records what the file held before it let go.
        function script:Start-LockHolder {
            param([string]$Path, [int]$HoldMs = 1500)
            $state = [hashtable]::Synchronized(@{ Seen = $null })
            $held = New-Object System.Threading.ManualResetEventSlim
            $shell = [powershell]::Create()
            [void]$shell.AddScript({
                    param($Library, $Path, $HoldMs, $State, $Held)
                    Import-Module $Library -DisableNameChecking
                    $lock = Enter-SuiteFileLock -Path $Path
                    $Held.Set()
                    Start-Sleep -Milliseconds $HoldMs
                    $State.Seen = [System.IO.File]::ReadAllText($Path)
                    Exit-SuiteFileLock -Lock $lock
                }).AddArgument((Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psd1')).AddArgument($Path).AddArgument($HoldMs).AddArgument($state).AddArgument($held)
            $run = $shell.BeginInvoke()
            if (-not $held.Wait(30000)) { throw 'The holder did not take the lock.' }
            [pscustomobject]@{ Shell = $shell; Run = $run; State = $state }
        }
        function script:Stop-LockHolder { param($Holder) [void]$Holder.Shell.EndInvoke($Holder.Run); $Holder.Shell.Dispose() }
    }
    BeforeEach {
        $script:Root = New-Fixture
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'does not replace the <Name> while another writer holds its lock' -ForEach @(
        @{ Name = 'settings file of the site'; File = 'site' }
        @{ Name = 'preferences file'; File = 'preferences' }
    ) {
        $path = $(if ($File -eq 'site') { $script:SiteSettings } else { $script:PrefsFile })
        $prefs = Read-Preferences
        $prefs.FileShareRoot = '\\server\changed'
        $prefs.CompanyName = 'changed'
        $before = [System.IO.File]::ReadAllText($path)

        $holder = Start-LockHolder -Path $path
        try { Save-Preferences -Prefs $prefs }
        finally { Stop-LockHolder -Holder $holder }

        $holder.State.Seen | Should -BeExactly $before
        [System.IO.File]::ReadAllText($path) | Should -Not -BeExactly $before
    }

    It 'writes nothing when the preferences file cannot be read' {
        $data = Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json
        $data | Add-Member -NotePropertyName SiteDatabasePasswordsProtected -NotePropertyValue ([pscustomobject]@{ AB1 = 'first' }) -Force
        $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        $prefs = Read-Preferences
        $data.SiteDatabasePasswordsProtected.AB1 = 'second'
        $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        Mock Get-Content { throw 'another program holds the file' } -ParameterFilter { $LiteralPath -eq $script:PrefsFile }

        { Save-Preferences -Prefs $prefs } | Should -Throw

        ([System.IO.File]::ReadAllText($script:PrefsFile) | ConvertFrom-Json).SiteDatabasePasswordsProtected.AB1 | Should -BeExactly 'second'
    }

    It 'takes the passwords from the read that succeeds after a failed one' {
        $data = Get-Content -LiteralPath $script:PrefsFile -Raw | ConvertFrom-Json
        $data | Add-Member -NotePropertyName SiteDatabasePasswordsProtected -NotePropertyValue ([pscustomobject]@{ AB1 = 'first' }) -Force
        $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        $prefs = Read-Preferences
        $data.SiteDatabasePasswordsProtected.AB1 = 'second'
        $data | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $script:PrefsFile -Encoding UTF8
        $script:Reads = 0
        Mock Get-Content {
            $script:Reads++
            if ($script:Reads -eq 1) { throw 'another program holds the file' }
            [System.IO.File]::ReadAllText($script:PrefsFile)
        } -ParameterFilter { $LiteralPath -eq $script:PrefsFile }

        Save-Preferences -Prefs $prefs

        ([System.IO.File]::ReadAllText($script:PrefsFile) | ConvertFrom-Json).SiteDatabasePasswordsProtected.AB1 | Should -BeExactly 'second'
    }
}

Describe 'A copy that stands for a missing settings file' {
    BeforeEach {
        $script:Root = New-Fixture
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'refuses the signed-in account for a copy of the site file with <Name>' -ForEach @(
        @{ Name = 'a user name and no account'; Value = '{ "UserName": "EXAMPLE\\reader" }' }
        @{ Name = 'a text as the value'; Value = '"SqlLogin"' }
        @{ Name = 'a number as the account'; Value = '{ "Account": 1 }' }
    ) {
        Remove-Item -LiteralPath $script:SiteSettings
        Set-Content -LiteralPath ($script:SiteSettings + '.bak') -Value ('{ "SiteDatabaseSignIn": ' + $Value + ' }')

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'refuses the signed-in account for a copy of the preferences file that names another account (no site folder)' {
        $env:APP_PACKAGER_SITE = $null
        Remove-Item -LiteralPath (Split-Path -Path $script:SiteSettings -Parent) -Recurse -Force
        Remove-Item -LiteralPath $script:PrefsFile
        Set-Content -LiteralPath ($script:PrefsFile + '.bak') -Value '{ "SiteDatabaseSignIn": { "Account": "SqlLogin", "UserName": "reader" } }'

        (Get-AppSiteDatabaseSetting).Problem | Should -BeLike '*a copy of it names another site database account*'
    }

    It 'keeps the signed-in account for a copy that names no account' {
        Remove-Item -LiteralPath $script:SiteSettings
        Set-Content -LiteralPath ($script:SiteSettings + '.bak') -Value '{ "SiteDatabaseSignIn": { "Account": "SignedInAccount", "UserName": "" } }'

        (Get-AppSiteDatabaseSetting).Problem | Should -BeNullOrEmpty
    }

    It 'does not lose the refusal when an import creates the settings file' {
        Remove-Item -LiteralPath $script:SiteSettings
        Set-Content -LiteralPath ($script:SiteSettings + '.bak') -Value '{ "SiteDatabaseSignIn": { "Account": "SqlLogin", "UserName": "reader" } }'
        $content = [pscustomobject]@{ SiteCode = 'AB1'; Label = ''; Settings = [pscustomobject]@{ FileShareRoot = '\\server\share' } }

        (Invoke-AppSiteFileImport -Content $content -TargetSite 'AB1' -ItemId 'apd.share-root').Outcome | Should -Be 'Done'

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }

    It 'does not lose the refusal when a start adds the missing keys to a new settings file' {
        Remove-Item -LiteralPath $script:SiteSettings
        Set-Content -LiteralPath ($script:SiteSettings + '.bak') -Value '{ "SiteDatabaseSignIn": { "Account": "SqlLogin", "UserName": "reader" } }'
        $legacy = [pscustomobject]@{ FileShareRoot = '\\server\share'; SiteDatabaseSignIn = [pscustomobject]@{ Account = 'SignedInAccount'; UserName = '' } }

        (Initialize-AppSiteData -SiteName 'AB1' -AppRoot (Split-Path -Path $script:PrefsFile -Parent) -MigrateLegacy -LegacySiteCode 'AB1' -LegacyPrefs $legacy -LocalRoot (Join-Path $script:Root 'local')).Ok | Should -BeTrue

        (Get-AppSiteDatabaseSignIn -Prefs (Read-Preferences)).Refusal | Should -Not -BeNullOrEmpty
    }
}

Describe 'A save that takes both files' {
    BeforeEach {
        $script:Root = New-Fixture
        Save-TestAccount -Account 'SignedInAccount' -UserName ''
    }
    AfterEach { Remove-Fixture -Root $script:Root }

    It 'holds the lock of the preferences file until the settings file of the site is written' {
        $state = [hashtable]::Synchronized(@{ Free = $null })
        $held = New-Object System.Threading.ManualResetEventSlim
        $shell = [powershell]::Create()
        [void]$shell.AddScript({
                param($Library, $SitePath, $PrefsPath, $State, $Held)
                Import-Module $Library -DisableNameChecking
                $site = Enter-SuiteFileLock -Path $SitePath
                $Held.Set()
                Start-Sleep -Milliseconds 2000
                $prefs = Enter-SuiteFileLock -Path $PrefsPath -TimeoutMs 100
                $State.Free = [bool]$prefs
                Exit-SuiteFileLock -Lock $prefs
                Exit-SuiteFileLock -Lock $site
            }).AddArgument((Join-Path $script:RepoRoot 'Lib\SuiteCommon\SuiteCommon.psd1')).AddArgument($script:SiteSettings).AddArgument($script:PrefsFile).AddArgument($state).AddArgument($held)
        $prefs = Read-Preferences
        $run = $shell.BeginInvoke()
        try {
            if (-not $held.Wait(30000)) { throw 'The holder did not take the lock.' }
            Save-Preferences -Prefs $prefs
        }
        finally { [void]$shell.EndInvoke($run); $shell.Dispose() }

        $state.Free | Should -BeFalse
    }

    It 'leaves the preferences file as it was when the settings file of the site cannot be written' {
        $prefs = Read-Preferences
        $prefs.CompanyName = 'changed'
        $before = [System.IO.File]::ReadAllText($script:PrefsFile)
        $open = [System.IO.File]::Open($script:SiteSettings, 'Open', 'Read', 'Read')
        try { { Save-Preferences -Prefs $prefs } | Should -Throw }
        finally { $open.Dispose() }

        [System.IO.File]::ReadAllText($script:PrefsFile) | Should -BeExactly $before
    }

    It 'keeps a pending Office configuration after a failed save, so that the next save records its name and size' {
        $start = Get-Command -Name (Join-Path $script:RepoRoot 'start-apppackager.ps1')
        $section = $start.ScriptBlock.Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Initialize-OptionsM365Section' }, $false)
        $add = $section.Find({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Extent.Text -like '$Page.Group.ExtraCommit.Add(*' }, $true)
        $body = $add.Find({ param($n) $n -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true).ScriptBlock.Extent.Text
        $commit = [scriptblock]::Create($body.Substring(1, $body.Length - 2))
        $stored = Join-Path $script:Root 'out\m365.xml'
        function Get-M365CustomConfigPath { $stored }
        $state = @{ Name = 'mine.xml'; Size = 3L; Pending = @{ Bytes = [byte[]](60, 97, 62); Text = '<a>' }; Removed = $false; HasStored = $false }
        $prefs = Read-Preferences
        Save-Preferences -Prefs $prefs
        $open = [System.IO.File]::Open($script:SiteSettings, 'Open', 'Read', 'Read')
        try { { Save-AppPreferenceEdit -Prefs $prefs -Edit { & $commit ([pscustomobject]@{ Prefs = $prefs }) } } | Should -Throw }
        finally { $open.Dispose() }

        Save-AppPreferenceEdit -Prefs $prefs -Edit { & $commit ([pscustomobject]@{ Prefs = $prefs }) }

        $prefs.M365CustomConfig.FileName | Should -BeExactly 'mine.xml'
        $prefs.M365CustomConfig.SizeBytes | Should -Be 3
    }

    It 'puts the live preferences back when the save of an edit fails, so that a later save does not write the edit' {
        $prefs = Read-Preferences
        $prefs.DiscoverySqlServer = 'sql01.example.com'
        Save-Preferences -Prefs $prefs
        $open = [System.IO.File]::Open($script:SiteSettings, 'Open', 'Read', 'Read')
        try {
            {
                Save-AppPreferenceEdit -Prefs $prefs -Edit {
                    $prefs.DiscoverySqlServer = 'sql02.example.com'
                    $prefs.SiteDatabaseSignIn.Account = 'SqlLogin'
                    $prefs.SiteDatabaseSignIn | Add-Member -NotePropertyName Changed -NotePropertyValue $true -Force
                }
            } | Should -Throw
        }
        finally { $open.Dispose() }

        $prefs.DiscoverySqlServer | Should -BeExactly 'sql01.example.com'
        Save-Preferences -Prefs $prefs
        (Get-Content -LiteralPath $script:SiteSettings -Raw | ConvertFrom-Json).SiteDatabaseSignIn.Account | Should -BeExactly 'SignedInAccount'
    }
}
