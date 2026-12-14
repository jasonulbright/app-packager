#Requires -Version 5.1
<#
    The account of the site database connection when it is not the signed-in Windows account: another
    Windows account or a SQL Server login. App Packager and Site Hygiene carry the same copy of this file.

    The password is a SecureString in this process. It is stored with DPAPI for the Windows user, bound to
    the site, the account, the user name and the SQL Server. It is never in a connection string, a script,
    a command line, a log or a message. A sign-in that cannot be used is refused: the signed-in account is
    never used in its place.
#>

Set-StrictMode -Version 2.0

$script:SiteDatabasePurpose = 'ApplicationPackager.SiteDatabase.Password'
$script:SiteDatabaseMaxSqlLength = 128
$script:SiteDatabaseAccountKinds = @('SignedInAccount', 'WindowsAccount', 'SqlLogin')
# The text that an app keeps as the account when it could not read the settings. It names no account kind.
$script:SiteDatabaseUnreadableKind = 'Unreadable'
$script:SiteDatabaseLoginErrors = @(18452, 18456, 18470, 18486, 18487, 18488)
$script:SiteDatabaseDatabaseErrors = @(911, 4060)
$script:SiteDatabasePermissionErrors = @(229, 230)

function Get-SiteDatabaseUnreadableKind { return $script:SiteDatabaseUnreadableKind }

function Get-SiteDatabaseAccountKind {
    <#
    .SYNOPSIS
        The account kind that a stored text names. No text is the signed-in account. $null for a text that names
        no known kind: such a setting is never read as another kind.
    #>
    param([AllowNull()][AllowEmptyString()]$Value)
    $text = ([string]$Value).Trim()
    if (-not $text) { return 'SignedInAccount' }
    foreach ($kind in $script:SiteDatabaseAccountKinds) { if ($kind -ieq $text) { return $kind } }
    return $null
}

function Get-SiteDatabaseUserNameProblem {
    # What is wrong with the user name, or ''. The signed-in account needs none.
    param([string]$Account, [AllowNull()][AllowEmptyString()][string]$UserName)
    if ($Account -eq 'SignedInAccount') { return '' }
    $user = ([string]$UserName).Trim()
    if (-not $user) { return 'Enter the user name of the site database account.' }
    foreach ($c in $user.ToCharArray()) { if ([char]::IsControl($c)) { return 'The user name of the site database account holds a control character.' } }
    if ($Account -eq 'SqlLogin') {
        if ($user.Length -gt $script:SiteDatabaseMaxSqlLength) { return ('A SQL Server login name has at most {0} characters.' -f $script:SiteDatabaseMaxSqlLength) }
        return ''
    }
    if ($user -match '^[^\\]+\\[^\\]+$') { return '' }
    $at = $user.IndexOf('@')
    if ($user.IndexOf('\') -lt 0 -and $at -gt 0 -and $at -lt $user.Length - 1) { return '' }
    return 'Enter a Windows user name as DOMAIN\user or user@domain.'
}

function Get-SiteDatabaseAccountDescription {
    param([string]$Account, [string]$UserName)
    if ($Account -eq 'SqlLogin') { return "the SQL Server login $UserName" }
    return "the Windows account $UserName"
}

function Get-SiteDatabasePasswordBinding {
    # The DPAPI entropy of a stored password: the password opens only for the same site, account, user name and server.
    param(
        [AllowEmptyString()][AllowNull()][string]$SiteCode,
        [Parameter(Mandatory)][string]$Account,
        [AllowEmptyString()][AllowNull()][string]$UserName,
        [AllowEmptyString()][AllowNull()][string]$SqlServer,
        [AllowEmptyString()][AllowNull()][string]$ProviderMachineName
    )
    $server = ([string]$SqlServer).Trim()
    $target = if ($server) { "server=$server" } else { 'provider=' + ([string]$ProviderMachineName).Trim() }
    $text = @($script:SiteDatabasePurpose, ([string]$SiteCode).Trim().ToUpperInvariant(), $Account, ([string]$UserName).Trim().ToUpperInvariant(), $target.ToUpperInvariant()) -join "`n"
    return , [System.Text.Encoding]::UTF8.GetBytes($text)
}

function Protect-SiteDatabasePassword {
    # The stored form of a password: DPAPI for the current Windows user, with the binding as entropy. Nothing is trimmed.
    param([Parameter(Mandatory)][securestring]$Password, [Parameter(Mandatory)][byte[]]$Binding)
    Add-Type -AssemblyName System.Security
    $chars = New-Object char[] $Password.Length
    $bytes = $null
    $pointer = [System.Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($Password)
    try {
        if ($chars.Length -gt 0) { [System.Runtime.InteropServices.Marshal]::Copy($pointer, $chars, 0, $chars.Length) }
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($chars)
        return [Convert]::ToBase64String([System.Security.Cryptography.ProtectedData]::Protect($bytes, $Binding, [System.Security.Cryptography.DataProtectionScope]::CurrentUser))
    }
    finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer)
        [Array]::Clear($chars, 0, $chars.Length)
        if ($null -ne $bytes) { [Array]::Clear($bytes, 0, $bytes.Length) }
    }
}

function Unprotect-SiteDatabasePassword {
    # The password, or $null when none is stored or the stored one belongs to another Windows user, computer, site, account or server.
    param([AllowNull()][AllowEmptyString()][string]$Value, [Parameter(Mandatory)][byte[]]$Binding)
    if ([string]::IsNullOrEmpty($Value)) { return $null }
    Add-Type -AssemblyName System.Security
    $plain = $null
    $chars = $null
    try {
        $plain = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($Value), $Binding, [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
        $chars = [System.Text.Encoding]::UTF8.GetChars($plain)
        $secure = New-Object System.Security.SecureString
        foreach ($c in $chars) { $secure.AppendChar($c) }
        $secure.MakeReadOnly()
        return $secure
    }
    catch [System.FormatException] { return $null }
    catch [System.Security.Cryptography.CryptographicException] { return $null }
    catch [System.Management.Automation.MethodInvocationException] {
        if ($_.Exception.InnerException -is [System.FormatException] -or $_.Exception.InnerException -is [System.Security.Cryptography.CryptographicException]) { return $null }
        throw
    }
    finally {
        if ($null -ne $plain) { [Array]::Clear($plain, 0, $plain.Length) }
        if ($null -ne $chars) { [Array]::Clear($chars, 0, $chars.Length) }
    }
}

function Get-SiteDatabaseSettingProblem {
    <#
    .SYNOPSIS
        Why a stored account setting cannot say which account the site database uses, or ''.
    .DESCRIPTION
        Setting is the stored object with Account and UserName, or $null when the file names none. No named account
        means the signed-in account only while no password is stored for the site.
    #>
    param($Setting, [bool]$ProtectedValueStored)
    $account = $null
    $user = $null
    if ($null -ne $Setting) {
        if ($Setting -isnot [System.Management.Automation.PSCustomObject]) { return 'the site database account in the settings has a wrong form' }
        if ($Setting.PSObject.Properties['Account']) { $account = $Setting.Account }
        if ($Setting.PSObject.Properties['UserName']) { $user = $Setting.UserName }
    }
    if (($null -ne $account -and $account -isnot [string]) -or ($null -ne $user -and $user -isnot [string])) { return 'the site database account in the settings has a wrong form' }
    if (([string]$account).Trim()) { return '' }
    if ($ProtectedValueStored) { return 'a password is stored for the site, and the settings name no site database account' }
    if (([string]$user).Trim()) { return 'the settings name a user name and no site database account' }
    return ''
}

function Test-SiteDatabaseCopySetting {
    <#
    .SYNOPSIS
        Whether a copy of a settings file does not say that the site uses the signed-in account.
    .DESCRIPTION
        For a settings file that is missing. Setting is the object of the copy, as Get-SiteDatabaseSettingProblem
        takes it. A value that the file itself would refuse counts, and so does another account.
    #>
    [OutputType([bool])]
    param($Setting)
    if (Get-SiteDatabaseSettingProblem -Setting $Setting -ProtectedValueStored $false) { return $true }
    if ($null -eq $Setting -or -not $Setting.PSObject.Properties['Account']) { return $false }
    return (Get-SiteDatabaseAccountKind -Value $Setting.Account) -cne 'SignedInAccount'
}

function New-SiteDatabaseSignInObject {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a new object. It changes no state.')]
    param([string]$Account, [string]$UserName, [securestring]$Password, [string]$Refusal, [string]$Key)
    return [pscustomobject]@{ Account = $Account; UserName = $UserName; Password = $Password; Refusal = $Refusal; Key = $Key }
}

function Get-SiteDatabaseSignIn {
    <#
    .SYNOPSIS
        The sign-in of the site database connection, or $null for the signed-in Windows account.
    .DESCRIPTION
        Settings that cannot be read, an account kind that this version does not know, a wrong user name, no
        server to bind to or no stored password give a sign-in with a Refusal. A connection with it fails before
        it starts. Key changes with the account, the user name, the server and the stored password.
    #>
    param(
        [AllowNull()][AllowEmptyString()][string]$Account,
        [AllowNull()][AllowEmptyString()][string]$UserName,
        # The stored password as DPAPI protected it.
        [AllowNull()][AllowEmptyString()][string]$ProtectedValue,
        # A password that the user typed and has not saved.
        [securestring]$TypedPassword,
        [AllowNull()][AllowEmptyString()][string]$SiteCode,
        [AllowNull()][AllowEmptyString()][string]$SqlServer,
        [AllowNull()][AllowEmptyString()][string]$ProviderMachineName,
        [AllowNull()][AllowEmptyString()][string]$SettingsProblem,
        [Parameter(Mandatory)][string]$SettingsLocation
    )
    $refuse = { param($Reason) New-SiteDatabaseSignInObject -Account 'Refused' -UserName '' -Password $null -Refusal $Reason -Key ('refused|' + $Reason) }
    if ($SettingsProblem) {
        return (& $refuse ("The settings cannot be read ($SettingsProblem), so the account of the site database connection is not known. Nothing was read from the site database. If a program holds the file, close it. If the file is damaged, repair it. Then select the Site database account in $SettingsLocation and save."))
    }
    if (([string]$Account).Trim() -ieq $script:SiteDatabaseUnreadableKind) {
        return (& $refuse ("The settings could not be read, so the account of the site database connection is not known. Nothing was read from the site database. Select the Site database account in $SettingsLocation and save."))
    }
    $kind = Get-SiteDatabaseAccountKind -Value $Account
    if (-not $kind) {
        return (& $refuse ("The site settings name the site database account kind '$(([string]$Account).Trim())', which this version does not know. Nothing was read from the site database. The stored account and password stay. Use the version that saved them, or select a Site database account in $SettingsLocation and save."))
    }
    if ($kind -eq 'SignedInAccount') { return $null }

    $server = ([string]$SqlServer).Trim()
    if (-not $server -and -not ([string]$ProviderMachineName).Trim()) {
        return (& $refuse ("Another site database account needs the name of the SQL Server or of the SMS Provider: enter one of the two in $SettingsLocation. The password is stored for that name. Nothing was read from the site database."))
    }
    $user = ([string]$UserName).Trim()
    $problem = Get-SiteDatabaseUserNameProblem -Account $kind -UserName $user
    if ($problem) { return (& $refuse ("$problem Correct it in $SettingsLocation.")) }

    $password = $null
    if ($TypedPassword -and $TypedPassword.Length -gt 0) {
        $password = $TypedPassword.Copy()
        $password.MakeReadOnly()
    }
    else {
        $binding = Get-SiteDatabasePasswordBinding -SiteCode $SiteCode -Account $kind -UserName $user -SqlServer $server -ProviderMachineName $ProviderMachineName
        $password = Unprotect-SiteDatabasePassword -Value $ProtectedValue -Binding $binding
    }
    $description = Get-SiteDatabaseAccountDescription -Account $kind -UserName $user
    if (-not $password -or $password.Length -eq 0) {
        $target = if ($server) { $server } else { ([string]$ProviderMachineName).Trim() }
        return (& $refuse ("No password is stored for $description on SQL Server $target. A stored password is for one account and one SQL Server only. Enter it in $SettingsLocation. Nothing was read: the signed-in account is not used instead."))
    }
    if ($kind -eq 'SqlLogin' -and $password.Length -gt $script:SiteDatabaseMaxSqlLength) {
        return (& $refuse ("A SQL Server password has at most $($script:SiteDatabaseMaxSqlLength) characters. Correct it in $SettingsLocation."))
    }
    $key = @($kind, $user.ToUpperInvariant(), $server.ToUpperInvariant(), ([string]$ProviderMachineName).Trim().ToUpperInvariant(), ([string]$ProtectedValue)) -join '|'
    return (New-SiteDatabaseSignInObject -Account $kind -UserName $user -Password $password -Refusal '' -Key $key)
}

function New-SiteDatabaseError {
    # An error with a text that is written for the user. Reason is refused, logon, sameLogin or setup.
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a new error object. It changes no state.')]
    param([Parameter(Mandatory)][string]$Message, [Parameter(Mandatory)][string]$Reason)
    $failure = New-Object System.InvalidOperationException -ArgumentList $Message
    $failure.Data['UserMessage'] = '1'
    $failure.Data['SiteDatabaseSignIn'] = $Reason
    return $failure
}

function New-SiteDatabaseConnection {
    <#
    .SYNOPSIS
        A SqlConnection for the sign-in, not open. The connection string never holds a user name or a password.
    .DESCRIPTION
        Without a sign-in the connection string stays as it is. With another account the connection is not pooled
        and does not reconnect by itself: a pool is keyed by the local identity, which a new-credentials sign-in
        does not change.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification='Returns a connection object that is not open. It changes no state.')]
    param([Parameter(Mandatory)][string]$ConnectionString, $SignIn)
    if (-not $SignIn) { return (New-Object System.Data.SqlClient.SqlConnection -ArgumentList $ConnectionString) }
    # The builder is an IDictionary: keywords go through the indexer.
    $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder -ArgumentList $ConnectionString
    [void]$builder.Remove('User ID')
    [void]$builder.Remove('Password')
    $builder['Integrated Security'] = ($SignIn.Account -ne 'SqlLogin')
    $builder['Pooling'] = $false
    $builder['ConnectRetryCount'] = 0
    $builder['Persist Security Info'] = $false
    return (New-Object System.Data.SqlClient.SqlConnection -ArgumentList $builder.ConnectionString)
}

function Initialize-SiteDatabaseLogonType {
    if (-not ('AppPackager.SiteDatabaseLogon' -as [type])) {
        Add-Type -Namespace AppPackager -Name SiteDatabaseLogon -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("advapi32.dll", EntryPoint = "LogonUserW", SetLastError = true, CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern bool LogonUser(string user, string domain, System.IntPtr secret, int logonType, int logonProvider, out System.IntPtr token);

[System.Runtime.InteropServices.DllImport("advapi32.dll", SetLastError = true)]
public static extern bool ImpersonateLoggedOnUser(System.IntPtr token);

[System.Runtime.InteropServices.DllImport("advapi32.dll", SetLastError = true)]
public static extern bool RevertToSelf();

[System.Runtime.InteropServices.DllImport("kernel32.dll")]
public static extern bool CloseHandle(System.IntPtr handle);
'@
    }
}

function Enter-SiteDatabaseImpersonation {
    # Signs in with LOGON32_LOGON_NEW_CREDENTIALS and impersonates that token on this thread: the process keeps its
    # own local identity, and only network connections (the SQL Server connection) use the other account.
    # Returns the token.
    param([Parameter(Mandatory)]$SignIn)
    $pointer = [System.IntPtr]::Zero
    $token = [System.IntPtr]::Zero
    try {
        Initialize-SiteDatabaseLogonType
        $user = [string]$SignIn.UserName
        # A user principal name goes with a null domain; DOMAIN\user is split.
        $domain = [System.Management.Automation.Language.NullString]::Value
        $split = $user.IndexOf('\')
        if ($split -ge 0) {
            $domain = $user.Substring(0, $split)
            $user = $user.Substring($split + 1)
        }
        $pointer = [System.Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode($SignIn.Password)
        # 9 = LOGON32_LOGON_NEW_CREDENTIALS, 3 = LOGON32_PROVIDER_WINNT50.
        $signedIn = [AppPackager.SiteDatabaseLogon]::LogonUser($user, $domain, $pointer, 9, 3, [ref]$token)
        $code = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
        if (-not $signedIn) {
            throw (New-SiteDatabaseError -Reason 'logon' -Message ("Windows did not accept the sign-in of the Windows account $($SignIn.UserName) (Windows error $code). Check the user name and the password."))
        }
        if (-not [AppPackager.SiteDatabaseLogon]::ImpersonateLoggedOnUser($token)) {
            $code = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
            [void][AppPackager.SiteDatabaseLogon]::CloseHandle($token)
            throw (New-SiteDatabaseError -Reason 'setup' -Message ("The sign-in of the Windows account $($SignIn.UserName) could not be prepared (Windows error $code)."))
        }
        return $token
    }
    catch {
        if ($_.Exception.Data.Contains('SiteDatabaseSignIn')) { throw }
        throw (New-SiteDatabaseError -Reason 'setup' -Message ("The sign-in of the Windows account $($SignIn.UserName) could not be prepared. Check that application control allows Windows PowerShell to compile code."))
    }
    finally {
        if ($pointer -ne [System.IntPtr]::Zero) { [System.Runtime.InteropServices.Marshal]::ZeroFreeGlobalAllocUnicode($pointer) }
    }
}

function Exit-SiteDatabaseImpersonation {
    param([System.IntPtr]$Token)
    if ($Token -eq [System.IntPtr]::Zero) { return }
    $reverted = [AppPackager.SiteDatabaseLogon]::RevertToSelf()
    [void][AppPackager.SiteDatabaseLogon]::CloseHandle($Token)
    if (-not $reverted) { throw 'Windows did not return the thread to the signed-in account. Restart the app.' }
}

function Test-SiteDatabaseSameAccount {
    param([string]$Name, [string]$OwnName, [string]$OwnSid)
    if ([string]::Equals($Name, $OwnName, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    try {
        $sid = (New-Object System.Security.Principal.NTAccount -ArgumentList $Name).Translate([System.Security.Principal.SecurityIdentifier])
        return [string]::Equals($sid.Value, $OwnSid, [System.StringComparison]::OrdinalIgnoreCase)
    }
    catch { return $false }
}

function ConvertTo-SiteDatabaseSidText {
    # The SID as SQL Server writes a binary value with style 1.
    param([string]$Sid)
    $value = New-Object System.Security.Principal.SecurityIdentifier -ArgumentList $Sid
    $bytes = New-Object byte[] $value.BinaryLength
    $value.GetBinaryForm($bytes, 0)
    return '0x' + [System.BitConverter]::ToString($bytes).Replace('-', '')
}

function Assert-SiteDatabaseLogin {
    # Windows does not check a new-credentials sign-in, and it uses those credentials only for network
    # authentication. A connection that SQL Server authenticates with the signed-in account is a failure, not a
    # quiet use of that account. The security context (SUSER_SID, SUSER_SNAME) decides this.
    param([string]$ServerSid, [string]$ServerLogin, [Parameter(Mandatory)]$SignIn, [string]$OwnName, [string]$OwnSid)
    if ($SignIn.Account -ne 'WindowsAccount') { return }
    $own = [string]::Equals($ServerSid, (ConvertTo-SiteDatabaseSidText -Sid $OwnSid), [System.StringComparison]::OrdinalIgnoreCase) -or
        [string]::Equals($ServerLogin, $OwnName, [System.StringComparison]::OrdinalIgnoreCase)
    if ($own -and -not (Test-SiteDatabaseSameAccount -Name $SignIn.UserName -OwnName $OwnName -OwnSid $OwnSid)) {
        throw (New-SiteDatabaseError -Reason 'sameLogin' -Message ("SQL Server saw the account $ServerLogin, not the Windows account $($SignIn.UserName). Windows did not use that account for this connection, and SQL Server saw the signed-in account. Nothing was read. Check the user name, the password and the SQL Server name, use a SQL Server login, or run the app as that account."))
    }
}

function Get-SiteDatabaseConnectionLogin {
    param([Parameter(Mandatory)]$Connection)
    $command = $Connection.CreateCommand()
    try {
        $command.CommandText = "SELECT ISNULL(CONVERT(nvarchar(200), SUSER_SID(), 1), N'') + N'|' + ISNULL(SUSER_SNAME(), N'')"
        $command.CommandTimeout = 30
        $answer = [string]$command.ExecuteScalar()
    }
    finally { $command.Dispose() }
    $split = $answer.IndexOf('|')
    return [pscustomobject]@{ Sid = $answer.Substring(0, [Math]::Max(0, $split)); Login = $answer.Substring($split + 1) }
}

function Open-SiteDatabaseConnection {
    <#
    .SYNOPSIS
        Opens a connection from New-SiteDatabaseConnection with the account of the sign-in. Returns the account
        that SQL Server authorizes, or '' without a sign-in.
    .DESCRIPTION
        The open is synchronous: the impersonation of another Windows account is on this thread only, and it ends
        before the function returns. The open connection keeps the account.
    #>
    param([Parameter(Mandatory)]$Connection, $SignIn)
    if (-not $SignIn) { $Connection.Open(); return '' }
    if ($SignIn.Refusal) { throw (New-SiteDatabaseError -Reason 'refused' -Message $SignIn.Refusal) }

    $token = [System.IntPtr]::Zero
    $ownName = ''
    $ownSid = ''
    try {
        if ($SignIn.Account -eq 'SqlLogin') {
            $Connection.Credential = New-Object System.Data.SqlClient.SqlCredential -ArgumentList ([string]$SignIn.UserName), $SignIn.Password
        }
        elseif ($SignIn.Account -eq 'WindowsAccount') {
            $own = [System.Security.Principal.WindowsIdentity]::GetCurrent()
            $ownName = $own.Name
            $ownSid = $own.User.Value
            $token = Enter-SiteDatabaseImpersonation -SignIn $SignIn
        }
        else { throw (New-SiteDatabaseError -Reason 'refused' -Message 'The site database account is not known. Nothing was read from the site database.') }
        $Connection.Open()
        $seen = Get-SiteDatabaseConnectionLogin -Connection $Connection
    }
    finally { Exit-SiteDatabaseImpersonation -Token $token }
    try { Assert-SiteDatabaseLogin -ServerSid $seen.Sid -ServerLogin $seen.Login -SignIn $SignIn -OwnName $ownName -OwnSid $ownSid }
    catch { $Connection.Close(); throw }
    return $seen.Login
}

function Get-SiteDatabaseErrorInfo {
    # The SQL error numbers, the messages and the sign-in reason of an exception and its inner exceptions.
    param([System.Exception]$Exception)
    $numbers = New-Object System.Collections.Generic.List[int]
    $messages = New-Object System.Collections.Generic.List[string]
    $reason = ''
    $current = $Exception
    while ($current) {
        $messages.Add([string]$current.Message)
        if ($current.Data.Contains('SiteDatabaseSignIn')) { $reason = [string]$current.Data['SiteDatabaseSignIn'] }
        $errors = $current.PSObject.Properties['Errors']
        $number = $current.PSObject.Properties['Number']
        if ($errors -and $errors.Value -is [System.Collections.IEnumerable]) {
            foreach ($e in $errors.Value) { $n = $e.PSObject.Properties['Number']; if ($n) { $numbers.Add([int]$n.Value) } }
        }
        if ($number -and $numbers.Count -eq 0) { $numbers.Add([int]$number.Value) }
        $current = $current.InnerException
    }
    return [pscustomobject]@{ Numbers = @($numbers.ToArray()); Message = ($messages.ToArray() -join ' '); Reason = $reason }
}

function Test-SiteDatabaseSignInFailure {
    <#
    .SYNOPSIS
        True when Windows or SQL Server refused the account. A repeat gives the same result and can lock the
        account, so a timer does not try it again. A database that the account cannot open is not such a failure.
    #>
    param([System.Exception]$Exception)
    $info = Get-SiteDatabaseErrorInfo -Exception $Exception
    if ($info.Reason) { return ($info.Reason -eq 'logon' -or $info.Reason -eq 'sameLogin') }
    if (@($info.Numbers | Where-Object { $script:SiteDatabaseDatabaseErrors -contains $_ }).Count -gt 0) { return $false }
    if (@($info.Numbers | Where-Object { $script:SiteDatabaseLoginErrors -contains $_ }).Count -gt 0) { return $true }
    return ($info.Message -match 'SSPI')
}

function Get-SiteDatabaseErrorMessage {
    <#
    .SYNOPSIS
        The text for a failure of a connection with another account, or '' when the caller has to word it.
    #>
    param([System.Exception]$Exception, $SignIn, [string]$Server, [string]$Database, [System.Management.Automation.ErrorRecord]$ErrorRecord)
    if (-not $SignIn) { return '' }
    if ($ErrorRecord) { $Exception = $ErrorRecord.Exception }
    $info = Get-SiteDatabaseErrorInfo -Exception $Exception
    if ($info.Reason) { return [string]$Exception.GetBaseException().Message }
    $has = { param($set) @($info.Numbers | Where-Object { $set -contains $_ }).Count -gt 0 }
    $description = Get-SiteDatabaseAccountDescription -Account $SignIn.Account -UserName $SignIn.UserName
    if (& $has $script:SiteDatabaseDatabaseErrors) {
        return "Database $Database does not exist on SQL Server $Server, or the account cannot open it. Check the database name."
    }
    if ((& $has $script:SiteDatabaseLoginErrors) -or $info.Message -match 'SSPI') {
        if ($SignIn.Account -eq 'SqlLogin') {
            return "SQL Server on $Server denied $description. Check the SQL Server login name and the password, and that SQL Server permits SQL Server authentication. The SQL Server login needs the db_datareader role on $Database."
        }
        return "The sign-in of $description to SQL Server $Server failed. Check the user name and the password, and that SQL Server admits the account with the db_datareader role on $Database. Wrong passwords count toward the account lockout of the domain."
    }
    if (& $has $script:SiteDatabasePermissionErrors) {
        return "$($description.Substring(0, 1).ToUpperInvariant() + $description.Substring(1)) cannot read the site database views in $Database on $Server. It needs the db_datareader role on $Database."
    }
    return ''
}

function Invoke-SiteDatabaseQuery {
    # The rows of one query with another account. The signed-in account does not come here.
    param(
        [Parameter(Mandatory)][string]$ConnectionString,
        [Parameter(Mandatory)][string]$Query,
        [Parameter(Mandatory)]$SignIn,
        [int]$TimeoutSeconds = 30
    )
    $connection = New-SiteDatabaseConnection -ConnectionString $ConnectionString -SignIn $SignIn
    $command = $null
    $adapter = $null
    try {
        [void](Open-SiteDatabaseConnection -Connection $connection -SignIn $SignIn)
        $command = $connection.CreateCommand()
        $command.CommandText = $Query
        # 0 means no limit.
        $command.CommandTimeout = [Math]::Max(0, $TimeoutSeconds)
        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter -ArgumentList $command
        $table = New-Object System.Data.DataTable
        [void]$adapter.Fill($table)
        foreach ($row in $table.Rows) { $row }
    }
    finally {
        if ($adapter) { $adapter.Dispose() }
        if ($command) { $command.Dispose() }
        $connection.Dispose()
    }
}

Export-ModuleMember -Function Get-SiteDatabaseSettingProblem, Test-SiteDatabaseCopySetting, Get-SiteDatabaseUnreadableKind, Get-SiteDatabaseAccountKind, Get-SiteDatabaseUserNameProblem,
    Get-SiteDatabaseAccountDescription, Get-SiteDatabasePasswordBinding, Protect-SiteDatabasePassword, Unprotect-SiteDatabasePassword,
    Get-SiteDatabaseSignIn, New-SiteDatabaseConnection, Open-SiteDatabaseConnection, Get-SiteDatabaseErrorInfo,
    Test-SiteDatabaseSignInFailure, Get-SiteDatabaseErrorMessage, Invoke-SiteDatabaseQuery
