#Requires -Version 5.1
<#
    The site database views are outside ConfigMgr role-based administration.
    Discovery reads distinct software titles, never per-client inventory.
#>

Set-StrictMode -Version 2.0

Import-Module (Join-Path $PSScriptRoot 'SiteDatabaseSignIn.psm1') -DisableNameChecking

$script:DiscoveryInventoryQuery = @'
SET NOCOUNT ON;

SELECT DISTINCT DisplayName0 AS DisplayName, Version0 AS Version, @Arch32 AS Architecture
FROM dbo.v_GS_ADD_REMOVE_PROGRAMS
WHERE DisplayName0 IS NOT NULL AND DisplayName0 <> N''
UNION ALL
SELECT DISTINCT DisplayName0, Version0, @Arch64
FROM dbo.v_GS_ADD_REMOVE_PROGRAMS_64
WHERE DisplayName0 IS NOT NULL AND DisplayName0 <> N'';

SELECT DISTINCT app.DisplayName
FROM dbo.v_Applications AS app
JOIN dbo.v_ConfigurationItems AS ci ON ci.ModelId = app.ModelId AND ci.IsLatest = 1
WHERE app.ObjectTypeID = @AppObjectType AND ci.IsExpired = 0 AND ci.IsTombstoned = 0;
'@

$script:SqlLoginErrors   = @(18452, 18456, 18470, 18486, 18487, 18488)
$script:SqlDatabaseErrors = @(911, 4060)
$script:SqlPermissionErrors = @(229, 230)
$script:SqlNetworkErrors = @(-1, 2, 26, 40, 53, 64, 121, 1225, 10053, 10054, 10060, 10061, 11001, 11004)
$script:SqlTimeoutErrors = @(-2)

# ---------------------------------------------------------------------------
# Target resolution
# ---------------------------------------------------------------------------

function Get-DiscoveryProviderMachineName {
    <#
    .SYNOPSIS
        The SMS Provider of the current session: the SuiteCommon connection
        first, then the AppPackagerCommon provider resolution.
    #>
    $info = Get-Command -Name 'Get-CMConnectionInfo' -ErrorAction SilentlyContinue
    if ($info) {
        $connection = & $info
        if ($connection -and -not [string]::IsNullOrWhiteSpace([string]$connection.SMSProvider)) {
            return ([string]$connection.SMSProvider).Trim()
        }
    }
    $resolver = Get-Command -Name 'Resolve-CMProviderMachineName' -ErrorAction SilentlyContinue
    if ($resolver) {
        $provider = & $resolver
        if (-not [string]::IsNullOrWhiteSpace([string]$provider)) { return ([string]$provider).Trim() }
    }
    return $null
}

function New-DiscoveryCimSession {
    param(
        [Parameter(Mandatory)][string]$ComputerName,
        [Parameter(Mandatory)][ValidateSet('Dcom', 'Wsman')][string]$Protocol
    )
    $splat = @{
        ComputerName        = $ComputerName
        SessionOption       = (New-CimSessionOption -Protocol $Protocol)
        OperationTimeoutSec = 30
        ErrorAction         = 'Stop'
    }
    return (New-CimSession @splat)
}

function Get-DiscoveryCimSiteDefinition {
    param(
        [Parameter(Mandatory)]$CimSession,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9]{3}$')][string]$SiteCode
    )
    $splat = @{
        CimSession          = $CimSession
        Namespace           = "root\sms\site_$SiteCode"
        ClassName           = 'SMS_SCI_SiteDefinition'
        Filter              = "SiteCode='$SiteCode'"
        OperationTimeoutSec = 30
        ErrorAction         = 'Stop'
    }
    return (Get-CimInstance @splat | Select-Object -First 1)
}

function Get-DiscoverySiteDefinition {
    <#
    .SYNOPSIS
        Reads SMS_SCI_SiteDefinition (SQLServerName, SQLDatabaseName) from
        the SMS Provider, over DCOM first and WinRM second.
    #>
    param(
        [Parameter(Mandatory)][string]$ProviderMachineName,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9]{3}$')][string]$SiteCode
    )
    # WinRM to the provider requires local Administrators or Remote Management
    # Users membership; a ConfigMgr administrator without either gets "Access
    # is denied" there and reaches the SMS Provider only through DCOM.
    foreach ($protocol in 'Dcom', 'Wsman') {
        $session = $null
        try {
            $session = New-DiscoveryCimSession -ComputerName $ProviderMachineName -Protocol $protocol
            $definition = Get-DiscoveryCimSiteDefinition -CimSession $session -SiteCode $SiteCode
            # A protocol that answers with no instance is not an answer; the
            # next protocol is tried.
            if ($null -ne $definition) { return $definition }
            Write-Verbose "Site definition lookup over $protocol returned no instance."
        }
        catch {
            Write-Verbose "Site definition lookup over $protocol failed."
        }
        finally {
            if ($null -ne $session) { $session.Dispose() }
        }
    }
    throw "The site definition could not be read from the SMS Provider $ProviderMachineName. Enter the SQL server and database in Options, Connections, ConfigMgr."
}

function Split-CMSqlServerName {
    <#
    .SYNOPSIS
        Splits a SQL Server name of the form host, host\instance, host,port or
        host\instance,port into its parts. A text of another form stays whole
        in Server.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Name = '')

    $text = ([string]$Name).Trim()
    $parts = [pscustomobject]@{ Server = $text; Instance = ''; Port = 0 }
    if ($text -match '^(?<host>[^\\,]+)(?:\\(?<instance>[^\\,]+))?(?:,(?<port>\d{1,5}))?$') {
        $port = 0
        if ($Matches['port']) { $port = [int]([string]$Matches['port']) }
        $parts.Server = ([string]$Matches['host']).Trim()
        $parts.Instance = ([string]$Matches['instance']).Trim()
        $parts.Port = $port
    }
    return $parts
}

function Join-CMSqlServerName {
    <#
    .SYNOPSIS
        Builds the SQL Server name host\instance,port. An empty instance and a
        port of 0 are left out.
    #>
    param(
        [AllowNull()][AllowEmptyString()][string]$Server = '',
        [AllowNull()][AllowEmptyString()][string]$Instance = '',
        [int]$Port = 0
    )

    $hostName = ([string]$Server).Trim()
    if (-not $hostName) { return '' }
    $name = $hostName
    if (([string]$Instance).Trim()) { $name += '\' + ([string]$Instance).Trim() }
    if ($Port -gt 0) { $name += ',' + $Port }
    return $name
}

function Resolve-CMDatabaseTarget {
    <#
    .SYNOPSIS
        Returns the SQL Server and database of a site: overrides first, then
        the site definition on the SMS Provider, with CM_<SiteCode> as the
        database default. Server is host\instance,port; the instance and the
        port are left out when empty. Throws a plain message when no server
        is known.
    #>
    param(
        [AllowEmptyString()][AllowNull()][ValidatePattern('^(?:[A-Za-z0-9]{3})?$')][string]$SiteCode = '',
        [string]$ServerOverride = '',
        [string]$DatabaseOverride = '',
        [string]$ProviderMachineName = '',
        [string]$InstanceOverride = '',
        [ValidateRange(0, 65535)][int]$PortOverride = 0
    )

    $code = ([string]$SiteCode).ToUpperInvariant()
    # A name of the form host\instance,port in the server override fills the parts that the other overrides leave empty.
    $overrideParts = Split-CMSqlServerName -Name $ServerOverride
    $server = $overrideParts.Server
    $instance = ([string]$InstanceOverride).Trim()
    if (-not $instance) { $instance = $overrideParts.Instance }
    $port = $PortOverride
    if ($port -le 0) { $port = $overrideParts.Port }
    $database = ([string]$DatabaseOverride).Trim()
    $lookupError = ''

    if ($server -and $database) {
        return [pscustomobject]@{ Server = (Join-CMSqlServerName -Server $server -Instance $instance -Port $port); Database = $database }
    }
    if (-not $code) {
        throw 'A site code or SQL overrides are required. Set the site code, or the SQL server and database, in Options, Connections, ConfigMgr.'
    }

    if (-not $server -or -not $database) {
        $provider = ([string]$ProviderMachineName).Trim()
        if (-not $provider) { $provider = [string](Get-DiscoveryProviderMachineName) }

        $definition = $null
        if ($provider) {
            try { $definition = Get-DiscoverySiteDefinition -ProviderMachineName $provider -SiteCode $code }
            catch { $lookupError = "the SMS Provider $provider did not return the site definition" }
        }
        else {
            $lookupError = 'no SMS Provider is configured'
        }

        if ($definition) {
            $siteServer = ([string]$definition.SQLServerName).Trim()
            $siteDatabase = ([string]$definition.SQLDatabaseName).Trim()
            # A named instance is stored as INSTANCE\CM_<code> in SQLDatabaseName.
            if ($siteDatabase -match '^(?<instance>[^\\]+)\\(?<db>[^\\]+)$') {
                $siteDatabase = $Matches['db']
                if ($siteServer -and $Matches['instance'] -ne 'MSSQLSERVER') { $siteServer = "$siteServer\$($Matches['instance'])" }
            }
            if (-not $siteServer) { $lookupError = 'the site definition has no SQL Server name' }
            if (-not $server) {
                $siteParts = Split-CMSqlServerName -Name $siteServer
                $server = $siteParts.Server
                # The site definition supplies the instance and the port only for the server that it names.
                if (-not $instance) { $instance = $siteParts.Instance }
                if ($port -le 0) { $port = $siteParts.Port }
            }
            if (-not $database) { $database = $siteDatabase }
        }
        elseif ($provider -and -not $lookupError) {
            $lookupError = "the SMS Provider $provider has no site definition for $code"
        }
    }

    if (-not $database) { $database = "CM_$code" }
    if (-not $server) {
        throw "The SQL Server for site $code is not known ($lookupError). Enter the SQL server in Options, Connections, ConfigMgr."
    }

    return [pscustomobject]@{ Server = (Join-CMSqlServerName -Server $server -Instance $instance -Port $port); Database = $database }
}

# ---------------------------------------------------------------------------
# SQL access
# ---------------------------------------------------------------------------

function New-DiscoveryConnectionString {
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][string]$Database,
        [int]$TimeoutSeconds = 30
    )
    # The builder is an IDictionary: PowerShell resolves $builder.DataSource as a
    # dictionary key, which the builder rejects. Keywords go through the indexer.
    $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $builder['Data Source'] = $Server
    $builder['Initial Catalog'] = $Database
    $builder['Integrated Security'] = $true
    $builder['ApplicationIntent'] = 'ReadOnly'
    $builder['Application Name'] = 'AppPackager Discovery'
    $builder['Connect Timeout'] = [Math]::Max(1, $TimeoutSeconds)
    return $builder.ConnectionString
}

function New-DiscoverySqlCommand {
    param(
        [Parameter(Mandatory)][System.Data.SqlClient.SqlConnection]$Connection,
        [Parameter(Mandatory)][string]$CommandText,
        [System.Collections.IDictionary]$Parameters = @{},
        [int]$TimeoutSeconds = 30
    )
    $command = $Connection.CreateCommand()
    $command.CommandText = $CommandText
    $command.CommandType = [System.Data.CommandType]::Text
    $command.CommandTimeout = [Math]::Max(1, $TimeoutSeconds)
    foreach ($key in $Parameters.Keys) {
        $value = $Parameters[$key]
        $name = '@' + ([string]$key).TrimStart('@')
        if ($value -is [int]) {
            $p = $command.Parameters.Add($name, [System.Data.SqlDbType]::Int)
        }
        elseif ($value -is [string]) {
            $p = $command.Parameters.Add($name, [System.Data.SqlDbType]::NVarChar, [Math]::Max(1, $value.Length))
        }
        else {
            $command.Dispose()
            throw "Parameter $name has an unsupported type."
        }
        $p.Value = $value
    }
    return $command
}

function Invoke-DiscoverySqlQuery {
    <#
    .SYNOPSIS
        Runs one command and returns every result set as a DataSet. This is
        the only function of the scan that opens a SQL connection. SignIn is
        the site database account when it is not the signed-in account.
    #>
    param(
        [Parameter(Mandatory)][string]$ConnectionString,
        [Parameter(Mandatory)][string]$CommandText,
        [System.Collections.IDictionary]$Parameters = @{},
        [int]$TimeoutSeconds = 30,
        [hashtable]$OperationState,
        $SignIn
    )
    $connection = New-SiteDatabaseConnection -ConnectionString $ConnectionString -SignIn $SignIn
    $command = $null
    $adapter = $null
    try {
        $command = New-DiscoverySqlCommand -Connection $connection -CommandText $CommandText -Parameters $Parameters -TimeoutSeconds $TimeoutSeconds
        if ($OperationState) {
            $OperationState.Command = $command
            $token = $OperationState.Cancellation.Token
            $token.ThrowIfCancellationRequested()
            # Another account opens on this thread: the impersonation does not follow an asynchronous open.
            if ($SignIn) { [void](Open-SiteDatabaseConnection -Connection $connection -SignIn $SignIn) }
            else { $connection.OpenAsync($token).GetAwaiter().GetResult() }
            $token.ThrowIfCancellationRequested()
        }
        else { [void](Open-SiteDatabaseConnection -Connection $connection -SignIn $SignIn) }
        $adapter = New-Object System.Data.SqlClient.SqlDataAdapter $command
        $dataSet = New-Object System.Data.DataSet
        [void]$adapter.Fill($dataSet)
        return , $dataSet
    }
    finally {
        if ($OperationState) { $OperationState.Command = $null }
        if ($adapter) { $adapter.Dispose() }
        if ($command) { $command.Dispose() }
        $connection.Dispose()
    }
}

function Get-DiscoverySqlErrorInfo {
    param([System.Exception]$Exception)
    $numbers = New-Object System.Collections.Generic.List[int]
    $messages = New-Object System.Collections.Generic.List[string]
    $current = $Exception
    while ($current) {
        $messages.Add([string]$current.Message)
        $errorsProperty = $current.PSObject.Properties['Errors']
        $numberProperty = $current.PSObject.Properties['Number']
        if ($errorsProperty -and $errorsProperty.Value -is [System.Collections.IEnumerable]) {
            foreach ($e in $errorsProperty.Value) {
                $n = $e.PSObject.Properties['Number']
                if ($n) { $numbers.Add([int]$n.Value) }
            }
        }
        if ($numberProperty -and $numbers.Count -eq 0) { $numbers.Add([int]$numberProperty.Value) }
        $current = $current.InnerException
    }
    return [pscustomobject]@{ Numbers = @($numbers); Message = ($messages -join ' ') }
}

function ConvertTo-DiscoverySqlMessage {
    param(
        [Parameter(Mandatory)][System.Exception]$Exception,
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][string]$Database,
        [int]$TimeoutSeconds = 30
    )
    $info = Get-DiscoverySqlErrorInfo -Exception $Exception
    $has = { param($set) @($info.Numbers | Where-Object { $set -contains $_ }).Count -gt 0 }

    if (& $has $script:SqlDatabaseErrors) {
        return "Database $Database does not exist on SQL Server $Server, or the Windows login cannot open it. Check the database name."
    }
    if (& $has $script:SqlLoginErrors) {
        if ($info.Message -match 'ANONYMOUS LOGON') {
            return "SQL Server on $Server received an anonymous login. Windows credentials do not pass through a second remoting hop without Kerberos delegation. Run the query from a session that holds your own logon."
        }
        return "SQL Server on $Server denied the Windows login. The account needs the db_datareader role on $Database."
    }
    if ($info.Message -match 'SSPI') {
        return "Windows authentication to SQL Server $Server failed. Run the app as a domain account on a domain-joined computer, and check the SQL Server service principal name."
    }
    if (& $has $script:SqlPermissionErrors) {
        return "The Windows login cannot read the inventory views in $Database on $Server. The account needs the db_datareader role on $Database."
    }
    if (& $has $script:SqlTimeoutErrors) {
        return "SQL Server $Server did not answer within $TimeoutSeconds seconds."
    }
    if (& $has $script:SqlNetworkErrors) {
        return "Cannot reach SQL Server $Server. Check the server name, the network path and the SQL Server firewall port."
    }
    $first = ([string]$Exception.Message -split "`r?`n")[0]
    return "The site database query on $Server failed: $first"
}

function Get-DiscoveryCellValue {
    param($Row, [string]$Column)
    $value = $Row[$Column]
    if ($value -is [System.DBNull]) { return $null }
    return $value
}

function Get-DiscoveryResultTable {
    <#
    .SYNOPSIS
        The result tables of a query result, in order. The result may arrive
        as a DataSet, as its tables, or inside an array that also holds other
        pipeline output; reading .Tables from the raw value throws under
        strict mode when it is not exactly one DataSet.
    #>
    param($Result)
    $tables = New-Object 'System.Collections.Generic.List[System.Data.DataTable]'
    foreach ($item in @($Result)) {
        if ($item -is [System.Data.DataSet]) {
            foreach ($table in $item.Tables) { [void]$tables.Add($table) }
        }
        elseif ($item -is [System.Data.DataTable]) { [void]$tables.Add($item) }
    }
    return ,$tables
}

function Get-CMInventorySnapshot {
    <#
    .SYNOPSIS
        Reads distinct Add or Remove Programs titles (32-bit and 64-bit
        views) and current ConfigMgr Application names. Throws a plain message
        on a denied sign-in, an unreachable server or a wrong database.
    #>
    param(
        [Parameter(Mandatory)][string]$Server,
        [Parameter(Mandatory)][string]$Database,
        [ValidateRange(1, 600)][int]$TimeoutSeconds = 30,
        [hashtable]$OperationState,
        # The site database account from Get-SiteDatabaseSignIn; $null is the signed-in account.
        $SignIn
    )

    if ($SignIn -and $SignIn.Refusal) {
        $refused = New-Object System.InvalidOperationException -ArgumentList ([string]$SignIn.Refusal)
        $refused.Data['UserMessage'] = '1'
        throw $refused
    }
    $connectionString = New-DiscoveryConnectionString -Server $Server -Database $Database -TimeoutSeconds $TimeoutSeconds
    $parameters = [ordered]@{ Arch32 = 'x86'; Arch64 = 'x64'; AppObjectType = 31 }

    try {
        $dataSet = Invoke-DiscoverySqlQuery -ConnectionString $connectionString -CommandText $script:DiscoveryInventoryQuery -Parameters $parameters -TimeoutSeconds $TimeoutSeconds -OperationState $OperationState -SignIn $SignIn
    }
    catch {
        $message = Get-SiteDatabaseErrorMessage -Exception $_.Exception -SignIn $SignIn -Server $Server -Database $Database
        if (-not $message) { $message = ConvertTo-DiscoverySqlMessage -Exception $_.Exception -Server $Server -Database $Database -TimeoutSeconds $TimeoutSeconds }
        # UserMessage marks the text as written for the user. The window shows it, and shows a fixed sentence for any other error.
        $failure = New-Object System.InvalidOperationException -ArgumentList $message, $_.Exception
        $failure.Data['UserMessage'] = '1'
        throw $failure
    }

    $tables = Get-DiscoveryResultTable -Result $dataSet
    if ($tables.Count -lt 2) {
        $shape = if ($null -eq $dataSet) { 'nothing' } else { (@($dataSet | ForEach-Object { if ($null -eq $_) { 'null' } else { $_.GetType().Name } }) -join ', ') }
        throw "The site database query on $Server returned an unexpected result: $($tables.Count) result table(s) found, received $shape."
    }

    $rows = @(foreach ($r in $tables[0].Rows) {
        [pscustomobject]@{
            DisplayName  = [string](Get-DiscoveryCellValue $r 'DisplayName')
            Version      = [string](Get-DiscoveryCellValue $r 'Version')
            Architecture = [string](Get-DiscoveryCellValue $r 'Architecture')
        }
    })

    $applications = @(foreach ($r in $tables[1].Rows) {
            $name = [string](Get-DiscoveryCellValue $r 'DisplayName')
            if ($name) { $name }
        })

    return [pscustomobject]@{
        Rows         = $rows
        Applications = $applications
    }
}

# ---------------------------------------------------------------------------
# Administration Service access
# ---------------------------------------------------------------------------

function Invoke-DiscoveryAdminServiceRequest {
    param([Parameter(Mandatory)][Uri]$Uri, [ValidateRange(1, 600)][int]$TimeoutSeconds = 30)
    $request = [System.Net.HttpWebRequest]::Create($Uri)
    $request.Method = 'GET'
    $request.UseDefaultCredentials = $true
    $request.AllowAutoRedirect = $false
    $request.Timeout = [int][Math]::Min([int]::MaxValue, ([long]$TimeoutSeconds * 1000L))
    $request.ReadWriteTimeout = $request.Timeout
    $response = $null
    $stream = $null
    $buffer = $null
    $memory = $null
    try {
        try { $response = $request.GetResponse() }
        catch [System.Net.WebException] {
            if ($_.Exception.Response) {
                $response = $_.Exception.Response
                return [pscustomobject]@{ Status = [int]$response.StatusCode; Body = '' }
            }
            throw
        }
        $stream = $response.GetResponseStream()
        $memory = New-Object System.IO.MemoryStream
        $buffer = New-Object byte[] 81920
        $limit = 64MB
        while (($read = $stream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            if ($memory.Length + $read -gt $limit) {
                $tooLarge = New-Object System.InvalidOperationException -ArgumentList 'The administration service response exceeds 64 MiB.'
                $tooLarge.Data['ResponseTooLarge'] = '1'
                throw $tooLarge
            }
            $memory.Write($buffer, 0, $read)
        }
        $memory.Position = 0
        $reader = New-Object System.IO.StreamReader($memory, [System.Text.Encoding]::UTF8, $true, 1024, $true)
        try { $body = $reader.ReadToEnd() } finally { $reader.Dispose() }
        return [pscustomobject]@{ Status = [int]$response.StatusCode; Body = $body }
    }
    finally {
        if ($stream) { $stream.Dispose() }
        if ($memory) { $memory.Dispose() }
        if ($response) { $response.Dispose() }
    }
}

function Get-DiscoveryAdminServiceItems {
    param([Parameter(Mandatory)][string]$ProviderMachineName, [Parameter(Mandatory)][string]$RelativeUri,
        [Parameter(Mandatory)][string]$ClassName, [ValidateRange(1, 600)][int]$TimeoutSeconds = 30,
        [hashtable]$OperationState, [scriptblock]$ItemConsumer)
    $hostName = $ProviderMachineName.Trim().TrimEnd('/')
    if ($hostName -match '^https?://') { throw 'Enter the SMS Provider computer name, without a URL scheme.' }
    if ($hostName -match '[/\\?#@]') { throw 'The SMS Provider computer name is not valid.' }
    $base = 'https://' + $hostName + '/AdminService/'
    $next = $RelativeUri
    $items = New-Object System.Collections.Generic.List[object]
    $totalCount = 0
    for ($page = 0; $page -lt 1000; $page++) {
        if ($OperationState) { $OperationState.Cancellation.Token.ThrowIfCancellationRequested() }
        $uri = [Uri]::new([Uri]$base, $next)
        if ($uri.Scheme -ne 'https' -or $uri.Host -ne $hostName -or $uri.Port -ne 443 -or -not $uri.AbsolutePath.StartsWith('/AdminService/', [StringComparison]::OrdinalIgnoreCase)) {
            throw 'The administration service returned a page outside the configured SMS Provider. The scan has no result.'
        }
        try {
            $response = Invoke-DiscoveryAdminServiceRequest -Uri $uri -TimeoutSeconds $TimeoutSeconds
        }
        catch {
            if ($OperationState -and $OperationState.Cancellation.Token.IsCancellationRequested) { throw }
            $status = 0
            try { $status = [int]$_.Exception.Response.StatusCode } catch { $null = $_ }
            $isTooLarge = $null -ne $_.Exception.Data -and $_.Exception.Data.Contains('ResponseTooLarge')
            if ($isTooLarge) { $status = 413 }
            if ($status -eq 401 -or $status -eq 403) {
                throw "The signed-in Windows account cannot read $ClassName through the administration service on $hostName. Check its ConfigMgr role and scope."
            }
            if ($status -ge 400 -and $status -lt 500 -and $status -notin @(408, 413, 429)) { throw "The administration service on $hostName rejected the $ClassName query (HTTP $status). Check the SMS Provider and ConfigMgr role." }
            $failure = New-Object System.InvalidOperationException -ArgumentList "The administration service on $hostName could not read $ClassName. Check the provider host, HTTPS certificate, account role, AdminService.log and SMSProv.log.", $_.Exception
            $failure.Data['UserMessage'] = '1'
            if ($status -eq 408 -or $status -eq 413 -or $status -eq 429 -or $status -ge 500) { $failure.Data['CanSplit'] = '1' }
            elseif ($status -eq 0) {
                $cause = $_.Exception
                while ($cause) {
                    if ($cause -is [System.OperationCanceledException] -or $cause -is [System.TimeoutException]) { $failure.Data['CanSplit'] = '1'; break }
                    if ($cause -is [System.Net.WebException] -and $cause.Status -in @([System.Net.WebExceptionStatus]::Timeout, [System.Net.WebExceptionStatus]::ConnectFailure, [System.Net.WebExceptionStatus]::ReceiveFailure, [System.Net.WebExceptionStatus]::ConnectionClosed)) { $failure.Data['CanSplit'] = '1'; break }
                    $cause = $cause.InnerException
                }
            }
            throw $failure
        }
        $status = [int]$response.Status
        if ($status -lt 200 -or $status -gt 299) {
            if ($status -eq 401 -or $status -eq 403) { throw "The signed-in Windows account cannot read $ClassName through the administration service on $hostName. Check its ConfigMgr role and scope." }
            if ($status -ge 400 -and $status -lt 500 -and $status -notin @(408, 413, 429)) { throw "The administration service on $hostName rejected the $ClassName query (HTTP $status). Check the SMS Provider and ConfigMgr role." }
            $failure = New-Object System.InvalidOperationException -ArgumentList "The administration service on $hostName rejected the $ClassName query (HTTP $status). Check AdminService.log and SMSProv.log.", $null
            $failure.Data['UserMessage'] = '1'
            if ($status -eq 408 -or $status -eq 413 -or $status -eq 429 -or $status -ge 500) { $failure.Data['CanSplit'] = '1' }
            throw $failure
        }
        try { $answer = ConvertFrom-Json -InputObject ([string]$response.Body) -ErrorAction Stop }
        catch { throw "The administration service on $hostName returned an unreadable answer for $ClassName. The scan has no result." }
        if ($null -eq $answer -or $null -eq $answer.PSObject.Properties['value']) {
            throw "The administration service on $hostName returned an unexpected answer for $ClassName. The scan has no result."
        }
        $pageItems = $answer.value
        if ($null -eq $pageItems -or $pageItems -isnot [System.Array]) {
            throw "The administration service on $hostName returned an unexpected answer for $ClassName. The scan has no result."
        }
        foreach ($item in $pageItems) {
            if ($null -eq $item -or $item -is [string] -or $item -is [ValueType] -or ($item -is [System.Collections.IEnumerable] -and $item -isnot [System.Collections.IDictionary])) {
                throw "The administration service on $hostName returned an unexpected answer for $ClassName. The scan has no result."
            }
            if ($ItemConsumer) { & $ItemConsumer $item | Out-Null } else { [void]$items.Add($item) }
            $totalCount++
        }
        $link = ''
        $nextProperty = $answer.PSObject.Properties['@odata.nextLink']
        if ($nextProperty) { $link = [string]$nextProperty.Value }
        if (-not $link) { if ($ItemConsumer) { return $totalCount }; return $items.ToArray() }
        $nextUri = $null
        if (-not [Uri]::TryCreate([Uri]$uri, $link, [ref]$nextUri) -or $nextUri.Scheme -ne 'https' -or $nextUri.Host -ne $hostName -or $nextUri.Port -ne 443 -or -not $nextUri.AbsolutePath.StartsWith('/AdminService/', [StringComparison]::OrdinalIgnoreCase)) {
            throw 'The administration service returned a page outside the configured SMS Provider. The scan has no result.'
        }
        $next = $nextUri.PathAndQuery.Substring('/AdminService/'.Length)
    }
    throw "The administration service returned more than 1000 pages for $ClassName. The scan has no result."
}

function Get-DiscoveryAdminServiceInventorySnapshot {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$ProviderMachineName, [Parameter(Mandatory)][ValidatePattern('^[A-Za-z0-9]{3}$')][string]$SiteCode,
        [ValidateRange(1, 600)][int]$TimeoutSeconds = 30, [hashtable]$OperationState, [switch]$TestOnly)

    $provider = $ProviderMachineName.Trim().TrimEnd('/')
    if (-not $provider) { throw 'Set the SMS Provider host in Options, Connections, ConfigMgr.' }
    $siteUri = 'wmi/SMS_Identification?$select=ThisSiteCode'
    $site = @(Get-DiscoveryAdminServiceItems -ProviderMachineName $provider -RelativeUri $siteUri -ClassName 'SMS_Identification' -TimeoutSeconds $TimeoutSeconds -OperationState $OperationState)
    $served = @($site | ForEach-Object { [string]$_.ThisSiteCode } | Where-Object { $_.Trim() })
    if ($served.Count -ne 1 -or $served[0].Trim() -ine $SiteCode.Trim()) {
        if ($served.Count -eq 1) { throw "The SMS Provider $provider serves site $($served[0]), but the site code in Options is $SiteCode. The scan has no result." }
        throw "The administration service on $provider did not name its site. Check the provider host and ConfigMgr role."
    }

    $appFilter = [Uri]::EscapeDataString('IsExpired eq false')
    $applications = @(Get-DiscoveryAdminServiceItems -ProviderMachineName $provider -RelativeUri "wmi/SMS_ApplicationLatest?`$select=LocalizedDisplayName&`$filter=$appFilter$(if ($TestOnly) { '&$top=1' })" -ClassName 'SMS_ApplicationLatest' -TimeoutSeconds $TimeoutSeconds -OperationState $OperationState)
    $applicationNames = @($applications | ForEach-Object { [string]$_.LocalizedDisplayName } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($TestOnly) {
        foreach ($className in 'SMS_G_System_ADD_REMOVE_PROGRAMS', 'SMS_G_System_ADD_REMOVE_PROGRAMS_64') {
            $filter = [Uri]::EscapeDataString("DisplayName ne '' and ResourceID ge 16777216 and ResourceID lt 16777217")
            $null = @(Get-DiscoveryAdminServiceItems -ProviderMachineName $provider -RelativeUri "wmi/${className}?`$select=DisplayName,Version&`$filter=$filter&`$top=1" -ClassName $className -TimeoutSeconds $TimeoutSeconds -OperationState $OperationState)
        }
        return [pscustomobject]@{ Rows = @(); Applications = @() }
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $classes = @(@{ Name = 'SMS_G_System_ADD_REMOVE_PROGRAMS'; Architecture = 'x86' }, @{ Name = 'SMS_G_System_ADD_REMOVE_PROGRAMS_64'; Architecture = 'x64' })
    foreach ($entry in $classes) {
        foreach ($band in @(@{ Start = [long]0; End = 16777216L; Width = 16777216L }, @{ Start = 16777216L; End = 4294967296L; Width = 4096L })) {
          $cursor = [long]$band.Start; $end = [long]$band.End; $width = [long]$band.Width; $ceiling = [long]::MaxValue
          while ($cursor -lt $end) {
            if ($OperationState) { $OperationState.Cancellation.Token.ThrowIfCancellationRequested() }
            $span = [Math]::Min($width, $end - $cursor)
            $filterText = "DisplayName ne '' and ResourceID ge $cursor"
            if ($cursor + $span -lt 4294967296L) { $filterText += " and ResourceID lt $($cursor + $span)" }
            $filter = [Uri]::EscapeDataString($filterText)
            $consumeItem = {
                param($item)
                $name = [string]$item.DisplayName; $version = [string]$item.Version
                if (-not $name.Trim()) { return }
                $key = $entry.Architecture + [char]0 + $name + [char]0 + $version
                if ($seen.Add($key)) { $rows.Add([pscustomobject]@{ DisplayName = $name; Version = $version; Architecture = $entry.Architecture }) }
            }.GetNewClosure()
            try {
                $itemCount = Get-DiscoveryAdminServiceItems -ProviderMachineName $provider -RelativeUri "wmi/$($entry.Name)?`$select=DisplayName,Version&`$filter=$filter" -ClassName $entry.Name -TimeoutSeconds $TimeoutSeconds -OperationState $OperationState -ItemConsumer $consumeItem
            }
            catch {
                # Only provider capacity/time failures justify splitting. Authentication, query and certificate errors fail closed.
                if ($OperationState -and $OperationState.Cancellation.Token.IsCancellationRequested) { throw }
                if ($null -eq $_.Exception.Data -or -not $_.Exception.Data.Contains('CanSplit') -or $span -le 1) { throw }
                $width = [Math]::Max(1, [long][Math]::Floor($span / 2)); $ceiling = $width; continue
            }
            $cursor += $span
            if ($itemCount -lt 1000) { $ceiling = [long]::MaxValue }
            if ($itemCount -lt 10000) { $width = [Math]::Min($span * 2, $ceiling) } else { $width = $span }
          }
        }
    }
    return [pscustomobject]@{ Rows = $rows.ToArray(); Applications = $applicationNames }
}

# ---------------------------------------------------------------------------
# Matching
# ---------------------------------------------------------------------------

function Get-DiscoveryArpPatterns {
    param($ArpName, [string]$Script = '', [string]$Tag = 'ArpName')
    $options = [System.Management.Automation.WildcardOptions]::IgnoreCase -bor [System.Management.Automation.WildcardOptions]::CultureInvariant
    $patterns = New-Object System.Collections.Generic.List[System.Management.Automation.WildcardPattern]
    foreach ($value in @($ArpName)) {
        foreach ($part in ([string]$value -split '\|')) {
            $text = $part.Trim()
            if (-not $text -or $text -eq 'none') { continue }
            $pattern = New-Object System.Management.Automation.WildcardPattern -ArgumentList $text, $options
            # WildcardPattern parses on first use; an unclosed [ throws there.
            try { [void]$pattern.IsMatch('') }
            catch { throw "Packager $Script has a $Tag pattern that is not a valid wildcard: $text" }
            $patterns.Add($pattern)
        }
    }
    return , $patterns.ToArray()
}

$script:MecmQualifierPattern = '(?i)(?<![a-z0-9])(exe|msi|x64|x86|arm64|amd64|32-bit|64-bit)(?![a-z0-9])'
$script:MecmTitleTokenPattern = '\([^)]*\)|\S+'
# A "." suffix group must not start with a digit, or "2.3D" passes as "2" plus ".3D".
# The group (?>...) does not go back into a suffix: "_" is a separator and also a word character, and without the group a
# title such as "1_a_a_a_a!" is tried in every division, which doubles the time for each "_a".
$script:MecmVersionPattern = 'v?\d+(\.\d+)*(?>[-+_]\w+|\.[a-z_]\w*)*'
# PowerShell -match, -like and -replace fold case with the current culture;
# under tr-TR "MSI" does not match "msi".
$script:MecmRegexOptions = [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant'

function Test-MecmMatch {
    param([string]$Text, [string]$Pattern)
    return [regex]::IsMatch($Text, $Pattern, $script:MecmRegexOptions)
}

function Get-MecmTitleQualifier {
    # Class name -> sorted distinct values. amd64 and 64-bit are x64;
    # 32-bit is x86.
    param([string]$Text)
    $classes = @{}
    foreach ($m in [regex]::Matches([string]$Text, $script:MecmQualifierPattern, $script:MecmRegexOptions)) {
        $value = $m.Value.ToLowerInvariant()
        $class = 'arch'
        switch ($value) {
            'exe' { $class = 'method' }
            'msi' { $class = 'method' }
            'amd64' { $value = 'x64' }
            '64-bit' { $value = 'x64' }
            '32-bit' { $value = 'x86' }
        }
        if (-not $classes.ContainsKey($class)) { $classes[$class] = New-Object System.Collections.Generic.SortedSet[string] }
        [void]$classes[$class].Add($value)
    }
    return $classes
}

function Test-MecmQualifierWord {
    # True when the word holds only installer-method and architecture
    # qualifiers: "(x64)", "(EXE)", "(x86+x64)", "ARM64".
    param([string]$Word)
    if (-not (Test-MecmMatch $Word $script:MecmQualifierPattern)) { return $false }
    return ([regex]::Replace([regex]::Replace($Word, $script:MecmQualifierPattern, '', $script:MecmRegexOptions), '[\s()+,/]', '')).Length -eq 0
}

function Test-MecmQualifierEqual {
    # True when the token carries every qualifier class of the word with the
    # same normalized values, so "(x64)" equals "(64-bit)".
    param([string]$Word, [string]$Token)
    $wordQualifier = Get-MecmTitleQualifier $Word
    $tokenQualifier = Get-MecmTitleQualifier $Token
    foreach ($class in $wordQualifier.Keys) {
        if (-not $tokenQualifier.ContainsKey($class) -or -not $tokenQualifier[$class].SetEquals($wordQualifier[$class])) { return $false }
    }
    return $true
}

function Get-MecmApplicationNamePattern {
    <#
    .SYNOPSIS
        Get-CMApplication -Name wildcard that returns every title
        Test-MecmApplicationTitle can accept for CMName.
    #>
    param([Parameter(Mandatory)][string]$CMName)
    $words = @([regex]::Matches($CMName.Trim(), $script:MecmTitleTokenPattern) | ForEach-Object { $_.Value })
    $kept = @($words | Where-Object { -not (Test-MecmQualifierWord $_) })
    if ($kept.Count -eq 0) { $kept = $words }
    return (($kept -join '*') + '*')
}

function Test-MecmApplicationTitle {
    <#
    .SYNOPSIS
        True when a ConfigMgr Application title is a packaged title of
        CMName. Check ConfigMgr and Discover share this rule.
    #>
    # A packaged title holds the words of CMName in order, with only release
    # details around them: a version, qualifiers in parentheses, an
    # architecture, and after the last word optionally " - <detail>", where
    # the first token of <detail> is a whole version ("26.03", "v2",
    # "1.2.3-beta", or "Latest"), a parenthetical or a qualifier word, and
    # any text may follow it. "2FA" or "3D" is a word, not a version. When
    # the last word continues as a dotted version right before the dash,
    # <detail> may also be "Windows Server Hosting" followed only by release
    # details: the vendor title of the ASP.NET hosting bundle. Qualifier
    # words of CMName may stand after the dash part ("Foo (x64)" accepts
    # "Foo - 1.2 (x64)"). A
    # word of CMName that ends in a number may continue as a version
    # ("18" as "18.5.1.1") or carry an architecture ("7" as "7-x64"); vendor
    # product names put these in the middle ("Microsoft ODBC Driver
    # 18.5.1.1 for SQL Server") or glue them on ("PowerShell 7-x64"). Any
    # other word names a different product: "Git" must not find
    # "Git Extensions", "Git - Extensions" or "GitHub Desktop", and "Mozilla Firefox" must not
    # find "Mozilla Firefox ESR".
    # Installer method (EXE, MSI) and architecture are variant classes. When
    # CMName and the title both carry a class, the values must be equal, or
    # "OpenJDK 17 (EXE)" counts as managed by "OpenJDK 17 (MSI) (EXE)". A
    # CMName word that holds only qualifiers of classes the title does not
    # carry is optional ("Foo (x64)" accepts "Foo 1.2").
    param(
        [Parameter(Mandatory)][string]$CMName,
        [AllowEmptyString()][string]$Title
    )
    if ([string]::IsNullOrWhiteSpace($Title) -or [string]::IsNullOrWhiteSpace($CMName)) { return $false }
    $nameQualifier = Get-MecmTitleQualifier $CMName
    $titleQualifier = Get-MecmTitleQualifier $Title
    foreach ($class in $nameQualifier.Keys) {
        if ($titleQualifier.ContainsKey($class) -and -not $titleQualifier[$class].SetEquals($nameQualifier[$class])) { return $false }
    }
    $arch = '(-(x64|x86|arm64|amd64))?'
    $detail = '^(\([^)]*\)|' + $script:MecmVersionPattern + '|x64|x86|arm64|amd64)$'
    $dashDetail = '^(' + $script:MecmVersionPattern + '|\([^)]*\)|latest)$'
    $allWords = @([regex]::Matches($CMName.Trim(), $script:MecmTitleTokenPattern) | ForEach-Object { $_.Value })
    $words = @($allWords | Where-Object {
            if (-not (Test-MecmQualifierWord $_)) { return $true }
            foreach ($class in (Get-MecmTitleQualifier $_).Keys) { if ($titleQualifier.ContainsKey($class)) { return $true } }
            return $false
        })
    if ($words.Count -eq 0) { $words = $allWords }
    $next = 0
    $lastContinued = $false
    $tokens = @([regex]::Matches($Title, $script:MecmTitleTokenPattern) | ForEach-Object { $_.Value })
    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $token = $tokens[$i]
        # Words that are left over and hold only qualifiers stand after the dash part; the class check above compared their values.
        if ($token -eq '-' -and $next -gt 0 -and @($words | Select-Object -Skip $next | Where-Object { -not (Test-MecmQualifierWord $_) }).Count -eq 0) {
            $rest = @($tokens | Select-Object -Skip ($i + 1))
            if ($rest.Count -eq 0) { return $false }
            if ($lastContinued -and $rest.Count -ge 3 -and [string]::Equals(($rest[0..2] -join ' '), 'Windows Server Hosting', [System.StringComparison]::OrdinalIgnoreCase)) {
                foreach ($tail in @($rest | Select-Object -Skip 3)) { if (-not (Test-MecmMatch $tail $detail)) { return $false } }
                return $true
            }
            if (Test-MecmMatch $rest[0] $dashDetail) { return $true }
            # Test-MecmQualifierWord ignores parentheses, so an unclosed "(x64" passes it.
            return ((Test-MecmQualifierWord $rest[0]) -and $rest[0].IndexOfAny([char[]]'()') -lt 0)
        }
        $lastContinued = $false
        if ($next -lt $words.Count) {
            if ((Test-MecmQualifierWord $words[$next]) -and (Test-MecmQualifierWord $token)) {
                if (Test-MecmQualifierEqual -Word $words[$next] -Token $token) { $next++; continue }
            }
            $continuation = if ([regex]::IsMatch($words[$next], '\d$')) { '(?<version>(\.\d+)+(?>[-+_]\w+|\.[a-z_]\w*)*)?' } else { '' }
            $wordMatch = [regex]::Match($token, ('^' + [regex]::Escape($words[$next]) + $continuation + $arch + '$'), $script:MecmRegexOptions)
            if ($wordMatch.Success) {
                $next++
                $lastContinued = ($next -eq $words.Count -and $wordMatch.Groups['version'].Success)
                continue
            }
        }
        if (Test-MecmMatch $token $detail) { continue }
        return $false
    }
    return ($next -eq $words.Count)
}

function Test-DiscoveryApplicationManaged {
    param([string]$CMName, [string[]]$Application)
    # Every title that the rule accepts contains the first word of CMName;
    # the substring test skips the per-title rule for all other titles.
    $first = @($CMName.Trim() -split '\s+')[0]
    foreach ($title in $Application) {
        if ([string]::Equals($CMName, $title, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($title.IndexOf($first, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        if (Test-MecmApplicationTitle -CMName $CMName -Title $title) { return $true }
    }
    return $false
}

function Get-DiscoveryPackagerValue {
    param($Packager, [string]$Name)
    $property = $Packager.PSObject.Properties[$Name]
    if (-not $property -or $null -eq $property.Value) { return '' }
    return ([string]$property.Value).Trim()
}

function Find-DiscoveryCandidate {
    <#
    .SYNOPSIS
        Returns the hidden, not dismissed packagers whose ArpName (and
        ArpVersion and ArpArch, when set) matches at least one inventory row
        and whose CMName has no current ConfigMgr Application (the Check
        ConfigMgr title rule of Test-MecmApplicationTitle). With -All the
        hidden, dismissed and ConfigMgr filters are off: every packager that
        matches an inventory row comes back, with InGrid and InConfigMgr.
        Throws when a pattern is not a valid wildcard.
    #>
    param(
        [Parameter(Mandatory)]$Snapshot,
        [AllowEmptyCollection()][object[]]$Packager = @(),
        [AllowEmptyCollection()][AllowNull()][string[]]$HiddenScript = @(),
        [AllowEmptyCollection()][AllowNull()][string[]]$DismissedScript = @(),
        # Every packager that matches an inventory row, hidden or not, dismissed or not, with or without a ConfigMgr application.
        [switch]$All
    )

    $rows = @($Snapshot.Rows | Where-Object { $_ -and -not [string]::IsNullOrWhiteSpace([string]$_.DisplayName) })
    if ($rows.Count -eq 0) { return }

    $comparer = [System.StringComparer]::OrdinalIgnoreCase
    $hidden = New-Object System.Collections.Generic.HashSet[string] -ArgumentList $comparer
    foreach ($s in @($HiddenScript)) { if ($s) { [void]$hidden.Add($s.Trim()) } }
    $dismissed = New-Object System.Collections.Generic.HashSet[string] -ArgumentList $comparer
    foreach ($s in @($DismissedScript)) { if ($s) { [void]$dismissed.Add($s.Trim()) } }
    $applications = @(foreach ($a in @($Snapshot.Applications)) { if ($a) { ([string]$a).Trim() } })

    $candidates = foreach ($p in @($Packager)) {
        if (-not $p) { continue }
        $scriptName = ([string]$p.Script).Trim()
        if (-not $scriptName) { continue }
        if (-not $All -and (-not $hidden.Contains($scriptName) -or $dismissed.Contains($scriptName))) { continue }

        $cmName = ([string]$p.CMName).Trim()
        $managed = [bool]($cmName -and (Test-DiscoveryApplicationManaged -CMName $cmName -Application $applications))
        if (-not $All -and $managed) { continue }

        $patterns = Get-DiscoveryArpPatterns -ArpName (Get-DiscoveryPackagerValue $p 'ArpName') -Script $scriptName
        if ($patterns.Count -eq 0) { continue }
        $versionPatterns = Get-DiscoveryArpPatterns -ArpName (Get-DiscoveryPackagerValue $p 'ArpVersion') -Script $scriptName -Tag 'ArpVersion'
        $arch = Get-DiscoveryPackagerValue $p 'ArpArch'

        $match = $null
        foreach ($row in $rows) {
            if ($arch -and -not [string]::Equals($arch, [string]$row.Architecture, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
            if ($versionPatterns.Count -gt 0) {
                $version = [string]$row.Version
                $versionHit = $false
                foreach ($pattern in $versionPatterns) { if ($pattern.IsMatch($version)) { $versionHit = $true; break } }
                if (-not $versionHit) { continue }
            }
            $name = [string]$row.DisplayName
            $hit = $false
            foreach ($pattern in $patterns) { if ($pattern.IsMatch($name)) { $hit = $true; break } }
            if (-not $hit) { continue }
            $match = $row
            break
        }
        if (-not $match) { continue }

        if ($All) {
            [pscustomobject]@{
                Script      = $scriptName
                CMName      = $cmName
                Vendor      = [string]$p.Vendor
                MatchedName = [string]$match.DisplayName
                InGrid      = [bool](-not $hidden.Contains($scriptName))
                InConfigMgr = $managed
            }
        }
        else {
            [pscustomobject]@{
                Script      = $scriptName
                CMName      = $cmName
                Vendor      = [string]$p.Vendor
                MatchedName = [string]$match.DisplayName
            }
        }
    }

    if ($candidates) { @($candidates) | Sort-Object -Property CMName }
}

# ---------------------------------------------------------------------------
# Status text
# ---------------------------------------------------------------------------

function Get-DiscoveryStatusText {
    <#
    .SYNOPSIS
        One line for the log and the prompt: candidate count, or the
        no-inventory-data text for zero rows.
    #>
    param(
        [Parameter(Mandatory)]$Snapshot,
        [Parameter(Mandatory)][int]$CandidateCount,
        [switch]$All,
        [switch]$AdminService
    )

    if (@($Snapshot.Rows).Count -eq 0) {
        if ($AdminService) { return 'No inventory data: the administration service returned no Add or Remove Programs rows for the account role scope. Check that hardware inventory collects Add or Remove Programs and that the ConfigMgr role can read it.' }
        return 'No inventory data: the site database has no Add or Remove Programs rows. Check that hardware inventory collects Add or Remove Programs.'
    }

    $appWord = if ($CandidateCount -eq 1) { 'app' } else { 'apps' }
    if ($All) { return "Discovered $CandidateCount supported $appWord installed on devices, with or without a ConfigMgr application." }
    return "Discovered $CandidateCount $appWord."
}

function Get-MecmAppTitle {
    # The title of a ConfigMgr application object. A site object has LocalizedDisplayName and no Name; strict mode refuses a missing property.
    param([Parameter(Mandatory)]$App)
    foreach ($property in 'LocalizedDisplayName', 'Name') {
        if ($App.PSObject.Properties[$property] -and $App.$property) { return [string]$App.$property }
    }
    return ''
}

function Get-MecmTitleExtraWordCount {
    <#
    .SYNOPSIS
        The number of words after CMName in a title that are not release details.
    .DESCRIPTION
        A version, an architecture, a dash, Latest and a parenthesis that holds only architecture, installer method, language or version
        are release details. Any other word makes the title a longer name. A title that does not start with CMName counts none.
    #>
    param([Parameter(Mandatory)][string]$CMName, [Parameter(Mandatory)][AllowEmptyString()][string]$Title)
    $lead = $CMName.Trim()
    if (-not $Title.StartsWith($lead, [System.StringComparison]::OrdinalIgnoreCase)) { return 0 }
    $inner = '^(x64|x86|arm64|amd64|32-bit|64-bit|exe|msi|v?\d+(?>[.\-+_]\w+)*|[a-z]{2}-[a-z]{2}|latest)$'
    $extra = 0
    foreach ($m in [regex]::Matches($Title.Substring($lead.Length), '\([^)]*\)|\S+')) {
        $t = $m.Value
        if ($t -match '^\((.*)\)$') {
            $words = @($Matches[1] -split '[\s,+/]+' | Where-Object { $_ })
            if (@($words | Where-Object { $_ -notmatch $inner }).Count -gt 0) { $extra++ }
            continue
        }
        if ($t -match '^-?(x64|x86|arm64|amd64|latest)?$' -or $t -match '^-?v?\d+(?>[.\-+_]\w+)*$') { continue }
        $extra++
    }
    return $extra
}

function Get-NaturalOrderKey {
    # Each run of digits padded to one width, so that text order reads "3.15" after "3.7".
    param([AllowNull()][AllowEmptyString()][string]$Text)
    $plain = ([string]$Text).ToLowerInvariant() -replace '[^0-9a-z]+', ' '
    return [regex]::Replace($plain, '\d+', [System.Text.RegularExpressions.MatchEvaluator] { param($m) $m.Value.TrimStart('0').PadLeft(20, '0') })
}

# The one rule for a pre-release in a version text, for the order key, the supersedence compare and the text that [version] reads.
# A pre-release is a letter after a hyphen (1.2.3-beta; an architecture or a bit width after the hyphen is none), or alpha, beta,
# preview or rc after white space (1.2.3 beta). Case does not count, and the culture does not change what counts.
$script:PreReleaseMarkerPattern = '-(?!(x64|x86|amd64|arm64|bit)(?![A-Za-z]))[A-Za-z]|\s(alpha|beta|preview|rc)(?![A-Za-z])'
$script:SpacedPreReleaseWordPattern = '\s+(alpha|beta|preview|rc)(?![A-Za-z]).*$'

function Test-VersionIsPreRelease {
    <#
    .SYNOPSIS
        True when a version text names a pre-release.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Version)
    return [regex]::IsMatch(([string]$Version).Trim(), $script:PreReleaseMarkerPattern, 'IgnoreCase,CultureInvariant')
}

function Remove-VersionPreReleaseWord {
    <#
    .SYNOPSIS
        A version text without a pre-release word that follows white space, and without what follows that word (2.5 beta 2 is 2.5).
    #>
    param([AllowNull()][AllowEmptyString()][string]$Version)
    return [regex]::Replace([string]$Version, $script:SpacedPreReleaseWordPattern, '', 'IgnoreCase,CultureInvariant')
}

function ConvertTo-PythonReleaseVersion {
    <#
    .SYNOPSIS
        A Python installer version written as the Python release, when another version names the same release line.
    .DESCRIPTION
        The Python installer and the Add or Remove Programs entries of Python write the third number as micro * 1000 + 150 and the
        fourth number as 0 ("3.15.3150.0" for Python 3.15.3). python.exe and the vendor feed write "3.15.3". The text is read as the
        release only when one of the other versions has three numbers and the same first two numbers. The micro number has one or two digits.
        The rule does not know the product: the text of another product with the same shape (10.0.150.0 against 10.0.9) reads as the Python form too.
        Any other text is returned as it is.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Value, [AllowNull()][string[]]$Others = @())
    $own = [regex]::Match(([string]$Value).Trim(), '^(\d+\.\d+)\.(\d{0,2})150\.0$')
    if (-not $own.Success) { return $Value }
    foreach ($other in @($Others)) {
        $peer = [regex]::Match(([string]$other).Trim(), '^(\d+\.\d+)\.\d+$')
        if ($peer.Success -and $peer.Groups[1].Value -eq $own.Groups[1].Value) {
            $micro = $own.Groups[2].Value
            if ($micro -eq '') { $micro = '0' }
            return ('{0}.{1}' -f $own.Groups[1].Value, $micro)
        }
    }
    return $Value
}

function Get-VersionOrderKey {
    <#
    .SYNOPSIS
        A text whose text order is the version order: the sort key of a version column and of a version pick.
    .DESCRIPTION
        The first four numbers of the version count, each of any size, and a missing number counts as zero ("3.7.4" is before
        "3.15.2-x64"). At the same numbers a pre-release ("1.2.3-beta", or alpha, beta, preview or rc after white space) is first;
        an architecture suffix is no pre-release.
        The whole text then decides. A text that starts with no number is before every version. -NumbersOnly leaves out the
        whole text, so that two forms of one version have the same key.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Version, [switch]$NumbersOnly)
    $text = ([string]$Version).Trim()
    $match = [regex]::Match($text, '^[vV]?(\d+(?:\.\d+)*)')
    $key = '0'
    if ($match.Success) {
        $parts = @($match.Groups[1].Value.Split('.'))
        $numbers = foreach ($i in 0..3) { $(if ($i -lt $parts.Count) { $parts[$i].TrimStart('0') } else { '' }).PadLeft(20, '0') }
        $release = $(if (Test-VersionIsPreRelease -Version $text) { '0' } else { '1' })
        $key = '1' + ($numbers -join '') + $release
    }
    if ($NumbersOnly) { return $key }
    return ($key + ' ' + (Get-NaturalOrderKey -Text $text))
}

function Get-ReleaseOrderKey {
    <#
    .SYNOPSIS
        The two sort keys of the release details of a version, without the architecture label.
    .DESCRIPTION
        Fields: all dotted numbers without trailing zero fields, so that "24.09.0.0" is "24.09" and "1.0.0.0.3" is after
        "1.0.0.0". Suffix: the text after them, read by number ("2024.10-10" is after "2024.10-9", "3.15.2-x64" is
        "3.15.2"). Fields rank before Suffix: "1.0.0.0.3" is after "1.0.0.0-2".
    #>
    param([AllowNull()][AllowEmptyString()][string]$Version)
    $plain = ([string]$Version).Trim() -replace '(?i)[-_ ]\(?(x86_64|x64|x86|amd64|arm64|64-bit|32-bit)\)?(?![A-Za-z0-9])', ''
    $match = [regex]::Match($plain, '(?s)^[vV]?(\d+(?:\.\d+)*)(.*)$')
    if (-not $match.Success) { return [pscustomobject]@{ Fields = ''; Suffix = (Get-NaturalOrderKey -Text $plain) } }
    return [pscustomobject]@{
        Fields = (Get-NaturalOrderKey -Text ($match.Groups[1].Value -replace '(\.0+)+$', ''))
        Suffix = (Get-NaturalOrderKey -Text $match.Groups[2].Value)
    }
}

function Select-MecmApplicationMatch {
    <#
    .SYNOPSIS
        Picks one application from the applications that match a CMName.
    .DESCRIPTION
        The title with the fewest words after CMName that are not release details wins ("PowerShell 7-x64" before
        "PowerShell 7 (Devolutions)"), then the newest version and release, read by number; at the same release the title that equals CMName.
        The caller logs the other matches.
    #>
    param([Parameter(Mandatory)][object[]]$Apps, [Parameter(Mandatory)][string]$CMName)
    $allVersions = @($Apps | ForEach-Object { [string]$_.SoftwareVersion })
    $scored = foreach ($a in $Apps) {
        $title = Get-MecmAppTitle -App $a
        $exact = $title -eq $CMName
        $siteVersion = ConvertTo-PythonReleaseVersion -Value ([string]$a.SoftwareVersion) -Others $allVersions
        $release = Get-ReleaseOrderKey -Version $siteVersion
        [pscustomobject]@{
            App = $a; Exact = [int]$exact
            Extra = $(if ($exact) { 0 } else { Get-MecmTitleExtraWordCount -CMName $CMName -Title $title })
            Version = (Get-VersionOrderKey -Version $siteVersion -NumbersOnly)
            Fields = $release.Fields
            ReleaseText = $release.Suffix
            VersionText = (Get-VersionOrderKey -Version $siteVersion)
            Title = (Get-NaturalOrderKey -Text $title)
        }
    }
    return (@($scored | Sort-Object @{ Expression = 'Extra'; Descending = $false }, @{ Expression = 'Version'; Descending = $true },
                @{ Expression = 'Fields'; Descending = $true }, @{ Expression = 'ReleaseText'; Descending = $true }, @{ Expression = 'Exact'; Descending = $true },
                @{ Expression = 'VersionText'; Descending = $true }, @{ Expression = 'Title'; Descending = $true }) |
            Select-Object -First 1).App
}

function Test-MecmTitleStartsWith {
    <#
    .SYNOPSIS
        True when the title starts with the words of CMName and the next character ends the word ("Git" is not "GitHub Desktop").
    #>
    param([Parameter(Mandatory)][string]$CMName, [Parameter(Mandatory)][AllowEmptyString()][string]$Title)
    $lead = $CMName.Trim()
    if ($lead.Length -eq 0) { return $false }
    return ($Title.StartsWith($lead, [System.StringComparison]::OrdinalIgnoreCase) -and ($Title.Length -eq $lead.Length -or -not [char]::IsLetterOrDigit($Title[$lead.Length])))
}

function Find-MecmApplicationByName {
    <#
    .SYNOPSIS
        Finds the ConfigMgr applications of one packager, in four tiers; the first tier with a match decides.
    .DESCRIPTION
        1 name: the title equals CMName; the titles that add only release details to CMName are matches of this tier too, so
        that the exact title does not hide a newer application. 2 rule: CMName words with release details (Test-MecmApplicationTitle).
        3 prefix: the title starts with the words of CMName, any words after them ("PuTTY release 0.85 (64-bit)").
        4 arp: the Add/Remove Programs name of the packager (ArpName header, patterns joined by " | ") as a -like pattern
        ("Microsoft Azure PowerShell - *"). Needs the ConfigMgr cmdlets and a site drive.
        Returns the matches and the tier; the tier is empty when nothing matches.
    #>
    param([Parameter(Mandatory)][string]$CMName, [AllowEmptyString()][string]$ArpName = '')
    $named = @(Get-CMApplication -Name $CMName -ErrorAction SilentlyContinue)
    $titled = @(Get-CMApplication -Name (Get-MecmApplicationNamePattern -CMName $CMName) -ErrorAction SilentlyContinue | Where-Object {
            $title = Get-MecmAppTitle -App $_
            Test-MecmApplicationTitle -CMName $CMName -Title $title
        })
    if ($named.Count -gt 0) {
        $newer = @($titled | Where-Object {
                $title = Get-MecmAppTitle -App $_
                $title -ne $CMName -and (Get-MecmTitleExtraWordCount -CMName $CMName -Title $title) -eq 0
            })
        return [pscustomobject]@{ Apps = @($named + $newer); Tier = 'name' }
    }
    $apps = $titled
    if ($apps.Count -gt 0) { return [pscustomobject]@{ Apps = $apps; Tier = 'rule' } }
    $apps = @(Get-CMApplication -Name ($CMName.Trim() + '*') -ErrorAction SilentlyContinue | Where-Object {
            $title = Get-MecmAppTitle -App $_
            Test-MecmTitleStartsWith -CMName $CMName -Title $title
        })
    if ($apps.Count -gt 0) { return [pscustomobject]@{ Apps = $apps; Tier = 'prefix' } }
    $found = @()
    foreach ($pattern in @($ArpName -split '\s*\|\s*' | Where-Object { $_ -and $_ -ne 'none' })) {
        $head = ($pattern -split '[*?\[]')[0].TrimEnd()
        if ($head.Length -lt 3) { continue }
        $found += @(Get-CMApplication -Name ($head + '*') -ErrorAction SilentlyContinue | Where-Object {
                $title = Get-MecmAppTitle -App $_
                $title -like $pattern
            })
    }
    $found = @($found | Sort-Object { Get-MecmAppTitle -App $_ } -Unique)
    if ($found.Count -gt 0) { return [pscustomobject]@{ Apps = $found; Tier = 'arp' } }
    return [pscustomobject]@{ Apps = @(); Tier = '' }
}

Export-ModuleMember -Function @(
    'Resolve-CMDatabaseTarget', 'Split-CMSqlServerName', 'Join-CMSqlServerName', 'Get-CMInventorySnapshot', 'Get-DiscoveryAdminServiceInventorySnapshot', 'Find-DiscoveryCandidate', 'Get-DiscoveryStatusText',
    'Test-MecmApplicationTitle', 'Get-MecmApplicationNamePattern',
    'Get-MecmAppTitle', 'Get-MecmTitleExtraWordCount', 'Select-MecmApplicationMatch', 'Test-MecmTitleStartsWith', 'Find-MecmApplicationByName',
    'Get-VersionOrderKey', 'Test-VersionIsPreRelease', 'Remove-VersionPreReleaseWord', 'ConvertTo-PythonReleaseVersion'
)
