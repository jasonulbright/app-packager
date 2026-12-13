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
    # DPAPI has no user key in some remote sessions; the tests that store a password need it.
    Add-Type -AssemblyName System.Security
    $script:NoDpapi = $false
    try { [void][System.Security.Cryptography.ProtectedData]::Protect([byte[]](1, 2), $null, [System.Security.Cryptography.DataProtectionScope]::CurrentUser) }
    catch { $script:NoDpapi = $true }
    $script:Unreadable = @(
        @{ Name = 'a damaged preferences file'; Damage = 'preferences' }
        @{ Name = 'a damaged settings file of the site'; Damage = 'site' }
        @{ Name = 'a locked settings file of the site'; Damage = 'locked' }
        @{ Name = 'a missing settings file with a copy that names another account'; Damage = 'sidecar' }
    )
}

BeforeAll {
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
        'Get-AppSiteDatabaseSetting', 'Get-AppSiteDatabaseTarget', 'Get-AppSiteDatabaseStoredPassword', 'Get-AppSiteDatabaseSignIn', 'Save-AppSiteDatabasePassword') {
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
        param([string]$Account = 'WindowsAccount', [string]$UserName = 'EXAMPLE\reader', $Password, [string]$SqlServer = 'sql01.example.com')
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

Describe 'The stored password is bound' -Skip:$script:NoDpapi {
    BeforeAll {
        $script:Secret = New-TestSecret
        $script:Bound = @{ SiteCode = 'AB1'; Account = 'WindowsAccount'; UserName = 'EXAMPLE\reader'; SqlServer = 'sql01.example.com'; ProviderMachineName = 'cm01.example.com' }
        $binding = Get-SiteDatabasePasswordBinding @script:Bound
        $script:Stored = Protect-SiteDatabasePassword -Password $script:Secret.Secure -Binding $binding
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
        Get-SiteDatabaseSignIn @script:Call -Account '' -UserName '' -StoredPassword '' | Should -BeNullOrEmpty
        Get-SiteDatabaseSignIn @script:Call -Account 'SignedInAccount' -UserName '' -StoredPassword '' | Should -BeNullOrEmpty
    }

    It 'refuses <Name>' -ForEach @(
        @{ Name = 'an unknown account kind'; Account = 'ManagedIdentity'; User = 'x'; Problem = ''; Like = '*does not know*' }
        @{ Name = 'settings that were not read'; Account = 'Unreadable'; User = ''; Problem = ''; Like = '*could not be read*' }
        @{ Name = 'a settings problem'; Account = ''; User = ''; Problem = 'the preferences file is damaged or locked'; Like = '*cannot be read*' }
        @{ Name = 'a user name without a domain'; Account = 'WindowsAccount'; User = 'reader'; Problem = ''; Like = '*DOMAIN\user*' }
        @{ Name = 'no stored password'; Account = 'SqlLogin'; User = 'reader'; Problem = ''; Like = '*signed-in account is not used instead*' }
    ) {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account $Account -UserName $User -StoredPassword '' -SettingsProblem $Problem
        $signIn | Should -Not -BeNullOrEmpty
        $signIn.Refusal | Should -BeLike $Like
    }

    It 'does not open a connection for a refused sign-in' {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account 'ManagedIdentity' -UserName 'x' -StoredPassword ''
        $connection = [pscustomobject]@{ Opened = $false }
        $connection | Add-Member -MemberType ScriptMethod -Name Open -Value { $this.Opened = $true }
        { Open-SiteDatabaseConnection -Connection $connection -SignIn $signIn } | Should -Throw '*does not know*'
        $connection.Opened | Should -BeFalse
    }

    It 'throws the refusal from Get-CMInventorySnapshot and opens no connection' {
        $signIn = Get-SiteDatabaseSignIn @script:Call -Account 'SqlLogin' -UserName 'reader' -StoredPassword ''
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

    It 'stores the account with the site and the password only in the preferences file' -Skip:$script:NoDpapi {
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

    It 'does not use the password for another SQL Server' -Skip:$script:NoDpapi {
        Save-TestAccount -Password $script:Secret.Secure
        $prefs = Read-Preferences
        $prefs.DiscoverySqlServer = 'sql02.example.com'
        (Get-AppSiteDatabaseSignIn -Prefs $prefs).Refusal | Should -BeLike '*No password is stored*'
    }

    It 'removes the password when the signed-in account is saved' -Skip:$script:NoDpapi {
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

    It 'leaves the account and the password out of a site file' -Skip:$script:NoDpapi {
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
