#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot 'AppPackagerDiscovery.psd1') -Force

    if (-not ('DiscoveryTestSqlError' -as [type])) {
        Add-Type -TypeDefinition @'
public class DiscoveryTestSqlError : System.Exception {
    public int Number;
    public DiscoveryTestSqlError(int number, string message) : base(message) { Number = number; }
}
'@
    }

    # Input fixture rows may repeat a title on multiple clients. The SQL
    # boundary returns distinct software metadata only.
    function New-ArpTable {
        param([object[]]$Rows)
        $t = New-Object System.Data.DataTable
        foreach ($c in 'DisplayName', 'Publisher', 'Version', 'Architecture') { [void]$t.Columns.Add($c, [string]) }
        $seen = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($r in $Rows) {
            $values = @($r[1], $r[2], $r[3], $r[4])
            if (-not $seen.Add(($values -join [char]0))) { continue }
            $row = $t.NewRow()
            for ($i = 0; $i -lt 4; $i++) {
                $row[$i] = if ($null -eq $values[$i]) { [DBNull]::Value } else { $values[$i] }
            }
            $t.Rows.Add($row)
        }
        return , $t
    }

    function New-SnapshotDataSet {
        param([object[]]$ArpRows = @(), [string[]]$Applications = @())
        $ds = New-Object System.Data.DataSet
        $ds.Tables.Add((New-ArpTable -Rows $ArpRows))
        $a = New-Object System.Data.DataTable
        [void]$a.Columns.Add('DisplayName', [string])
        foreach ($n in $Applications) { $r = $a.NewRow(); $r.DisplayName = $n; $a.Rows.Add($r) }
        $ds.Tables.Add($a)
        return , $ds
    }

    function New-Snapshot {
        param([object[]]$Rows = @(), [string[]]$Applications = @())
        $script:FixtureArpRows = @(foreach ($r in @($Rows)) { , @(0, $r[0], $r[1], $r[2], $r[3]) })
        $script:FixtureApplications = $Applications
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            New-SnapshotDataSet -ArpRows $script:FixtureArpRows -Applications $script:FixtureApplications
        }
        Get-CMInventorySnapshot -Server 's' -Database 'd'
    }

    function Get-AllValueText {
        # Every property value of an object graph, as text, depth first.
        param($Value, [int]$Depth = 0)
        if ($null -eq $Value -or $Depth -gt 6) { return }
        if ($Value -is [string] -or $Value -is [ValueType]) { return [string]$Value }
        if ($Value -is [System.Collections.IEnumerable]) {
            foreach ($item in $Value) { Get-AllValueText -Value $item -Depth ($Depth + 1) }
            return
        }
        foreach ($p in $Value.PSObject.Properties) {
            "@name:$($p.Name)"
            Get-AllValueText -Value $p.Value -Depth ($Depth + 1)
        }
    }

    function New-Packager {
        param([string]$Script, [string]$CMName, [string]$ArpName, [string]$Vendor = 'Vendor', [string]$App = 'App', [string]$ArpVersion = '', [string]$ArpArch = '')
        [pscustomobject]@{ Script = $Script; Vendor = $Vendor; App = $App; CMName = $CMName; ArpName = $ArpName; ArpVersion = $ArpVersion; ArpArch = $ArpArch }
    }
}

Describe 'Resolve-CMDatabaseTarget' {
    It 'uses both overrides without asking the site' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ServerOverride ' sql01.contoso.com ' -DatabaseOverride ' CM_ALT '
        $t.Server | Should -Be 'sql01.contoso.com'
        $t.Database | Should -Be 'CM_ALT'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 0
    }

    It 'reads the server and database from the site definition on the SMS Provider' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ProviderMachineName 'cm01.contoso.com'
        $t.Server | Should -Be 'CM01.contoso.com'
        $t.Database | Should -Be 'CM_MCM'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 1 -ParameterFilter {
            $ProviderMachineName -eq 'cm01.contoso.com' -and $SiteCode -eq 'MCM'
        }
    }

    It 'moves a named instance from the database name to the server' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'SQL01.contoso.com'; SQLDatabaseName = 'CMINST\CM_ABC' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'ABC' -ProviderMachineName 'cm01'
        $t.Server | Should -Be 'SQL01.contoso.com\CMINST'
        $t.Database | Should -Be 'CM_ABC'
    }

    It 'lets the server override win over the site definition' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ProviderMachineName 'cm01' -ServerOverride 'aglistener.contoso.com'
        $t.Server | Should -Be 'aglistener.contoso.com'
        $t.Database | Should -Be 'CM_MCM'
    }

    It 'defaults the database to CM_<SiteCode> when the site lookup fails and a server override exists' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'Access denied' }
        $t = Resolve-CMDatabaseTarget -SiteCode 'mcm' -ProviderMachineName 'cm01' -ServerOverride 'sql01'
        $t.Server | Should -Be 'sql01'
        $t.Database | Should -Be 'CM_MCM'
    }

    It 'throws a plain message without the raw provider error when no server is known' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'RPC server unavailable (HRESULT 0x800706BA)' }
        $message = $null
        try { Resolve-CMDatabaseTarget -SiteCode 'MCM' -ProviderMachineName 'cm01' } catch { $message = $_.Exception.Message }
        $message | Should -BeLike '*SQL Server for site MCM*SMS Provider cm01*'
        $message | Should -Not -BeLike '*RPC server*'
        $message | Should -Not -BeLike '*HRESULT*'
    }

    It 'uses both overrides without a site code' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        InModuleScope AppPackagerDiscovery { Mock Get-DiscoveryProviderMachineName { throw 'must not be called' } }
        $t = Resolve-CMDatabaseTarget -SiteCode '' -ServerOverride 'sql01' -DatabaseOverride 'CM_ALT'
        $t.Server | Should -Be 'sql01'
        $t.Database | Should -Be 'CM_ALT'
        $t = Resolve-CMDatabaseTarget -ServerOverride 'sql01' -DatabaseOverride 'CM_ALT'
        $t.Database | Should -Be 'CM_ALT'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 0
    }

    It 'throws a plain message with no site code and only one override' -ForEach @(
        @{ Server = 'sql01'; Database = '' }
        @{ Server = ''; Database = 'CM_ALT' }
        @{ Server = ''; Database = '' }
    ) {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        { Resolve-CMDatabaseTarget -SiteCode '' -ServerOverride $Server -DatabaseOverride $Database } |
            Should -Throw -ExpectedMessage '*site code or SQL overrides are required*'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 0
    }

    It 'finds the SMS Provider of the session when no provider is passed' {
        InModuleScope AppPackagerDiscovery { Mock Get-DiscoveryProviderMachineName { 'cm01.contoso.com' } }
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'SQL02.contoso.com'; SQLDatabaseName = 'CM_MCM' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM'
        $t.Server | Should -Be 'SQL02.contoso.com'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 1 -ParameterFilter { $ProviderMachineName -eq 'cm01.contoso.com' }
    }

    It 'throws a plain message when no SMS Provider and no override exist' {
        InModuleScope AppPackagerDiscovery { Mock Get-DiscoveryProviderMachineName { $null } }
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        { Resolve-CMDatabaseTarget -SiteCode 'MCM' } | Should -Throw -ExpectedMessage '*SQL Server for site MCM*'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition -Times 0
    }

    It 'rejects a site code that is not three letters or digits' {
        { Resolve-CMDatabaseTarget -SiteCode "M';--" -ServerOverride 'x' } | Should -Throw
    }
}

Describe 'SQL Server name: instance and port' {
    It 'splits <Name> into server, instance and port' -ForEach @(
        @{ Name = 'sql01'; Server = 'sql01'; Instance = ''; Port = 0 }
        @{ Name = 'sql01\INST'; Server = 'sql01'; Instance = 'INST'; Port = 0 }
        @{ Name = 'sql01,1444'; Server = 'sql01'; Instance = ''; Port = 1444 }
        @{ Name = ' sql01.contoso.com\INST,1444 '; Server = 'sql01.contoso.com'; Instance = 'INST'; Port = 1444 }
        @{ Name = ''; Server = ''; Instance = ''; Port = 0 }
    ) {
        $parts = Split-CMSqlServerName -Name $Name
        $parts.Server | Should -Be $Server
        $parts.Instance | Should -Be $Instance
        $parts.Port | Should -Be $Port
    }

    It 'leaves a name of another form whole' {
        (Split-CMSqlServerName -Name 'a\b\c').Server | Should -Be 'a\b\c'
        (Split-CMSqlServerName -Name 'sql01,port').Server | Should -Be 'sql01,port'
    }

    It 'joins server, instance and port in the order that SQL Server reads them' {
        Join-CMSqlServerName -Server 'sql01' -Instance 'INST' -Port 1444 | Should -Be 'sql01\INST,1444'
        Join-CMSqlServerName -Server 'sql01' | Should -Be 'sql01'
        Join-CMSqlServerName -Server 'sql01' -Port 1444 | Should -Be 'sql01,1444'
        Join-CMSqlServerName -Server 'sql01' -Instance 'INST' | Should -Be 'sql01\INST'
        Join-CMSqlServerName -Server '' -Instance 'INST' -Port 1444 | Should -Be ''
    }

    It 'builds server\instance,port from the instance and port overrides' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ServerOverride 'sql01' -DatabaseOverride 'CM_ALT' -InstanceOverride 'INST' -PortOverride 1444
        $t.Server | Should -Be 'sql01\INST,1444'
        $t.Database | Should -Be 'CM_ALT'
    }

    It 'still works with server\instance in the old server field' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ServerOverride 'sql01\INST' -DatabaseOverride 'CM_ALT'
        $t.Server | Should -Be 'sql01\INST'
    }

    It 'lets the instance and port fields win over a name in the old server field' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition { throw 'must not be called' }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ServerOverride 'sql01\OLD,1433' -DatabaseOverride 'CM_ALT' -InstanceOverride 'NEW' -PortOverride 1500
        $t.Server | Should -Be 'sql01\NEW,1500'
    }

    It 'applies the instance and port overrides to the server of the site definition' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'MCM' -ProviderMachineName 'cm01' -PortOverride 1444
        $t.Server | Should -Be 'CM01.contoso.com,1444'
        $t.Database | Should -Be 'CM_MCM'
    }

    It 'keeps the instance of the site definition when only the port is overridden' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoverySiteDefinition {
            [pscustomobject]@{ SQLServerName = 'SQL01.contoso.com'; SQLDatabaseName = 'CMINST\CM_ABC' }
        }
        $t = Resolve-CMDatabaseTarget -SiteCode 'ABC' -ProviderMachineName 'cm01' -PortOverride 1444
        $t.Server | Should -Be 'SQL01.contoso.com\CMINST,1444'
    }

    It 'rejects a port outside 0 to 65535' {
        { Resolve-CMDatabaseTarget -SiteCode 'MCM' -ServerOverride 'x' -DatabaseOverride 'y' -PortOverride 70000 } | Should -Throw
    }
}

Describe 'Get-DiscoverySiteDefinition' {
    BeforeEach {
        $script:Disposed = New-Object System.Collections.Generic.List[string]
        $script:NewFakeSession = {
            param($Protocol, $ComputerName, $Disposed)
            $session = [pscustomobject]@{ Protocol = $Protocol; ComputerName = $ComputerName; Disposed = $Disposed }
            $session | Add-Member -MemberType ScriptMethod -Name Dispose -Value { $this.Disposed.Add($this.Protocol) }
            $session
        }
        Mock -ModuleName AppPackagerDiscovery New-DiscoveryCimSession {
            & $script:NewFakeSession $Protocol $ComputerName $script:Disposed
        }
    }

    It 'reads the site definition over DCOM without a WinRM session' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition {
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM'; Via = $CimSession.Protocol }
        }
        $d = InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'CM01.contoso.com' -SiteCode 'MCM' }
        $d.SQLServerName | Should -Be 'CM01.contoso.com'
        $d.Via | Should -Be 'Dcom'
        Should -Invoke -ModuleName AppPackagerDiscovery New-DiscoveryCimSession -Times 1 -Exactly -ParameterFilter { $Protocol -eq 'Dcom' -and $ComputerName -eq 'CM01.contoso.com' }
        Should -Invoke -ModuleName AppPackagerDiscovery New-DiscoveryCimSession -Times 0 -ParameterFilter { $Protocol -eq 'Wsman' }
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition -Times 1 -Exactly -ParameterFilter { $SiteCode -eq 'MCM' }
        @($script:Disposed) | Should -Be @('Dcom')
    }

    It 'falls back to WinRM when the DCOM query fails' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition {
            if ($CimSession.Protocol -eq 'Dcom') { throw 'Access is denied.' }
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM'; Via = $CimSession.Protocol }
        }
        $d = InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'CM01.contoso.com' -SiteCode 'MCM' }
        $d.SQLDatabaseName | Should -Be 'CM_MCM'
        $d.Via | Should -Be 'Wsman'
        @($script:Disposed) | Should -Be @('Dcom', 'Wsman')
    }

    It 'falls back to WinRM when the DCOM session cannot be created' {
        Mock -ModuleName AppPackagerDiscovery New-DiscoveryCimSession -ParameterFilter { $Protocol -eq 'Dcom' } { throw 'The RPC server is unavailable.' }
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition {
            [pscustomobject]@{ SQLServerName = 'CM01.contoso.com'; SQLDatabaseName = 'CM_MCM'; Via = $CimSession.Protocol }
        }
        $d = InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'CM01.contoso.com' -SiteCode 'MCM' }
        $d.Via | Should -Be 'Wsman'
        @($script:Disposed) | Should -Be @('Wsman')
    }

    It 'throws one plain message when DCOM and WinRM both fail' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition { throw 'Access is denied. (HRESULT 0x80070005)' }
        $message = $null
        try { InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'CM01.contoso.com' -SiteCode 'MCM' } }
        catch { $message = $_.Exception.Message }
        $message | Should -BeLike '*site definition*SMS Provider CM01.contoso.com*'
        $message | Should -BeLike '*SQL server and database*Options*'
        $message | Should -Not -BeLike '*Access is denied*'
        $message | Should -Not -BeLike '*HRESULT*'
        @($script:Disposed) | Should -Be @('Dcom', 'Wsman')
    }

    It 'keeps the raw provider error out of the verbose stream' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition { throw 'Access is denied. (HRESULT 0x80070005) CM01.contoso.com' }
        $verbose = InModuleScope AppPackagerDiscovery {
            $VerbosePreference = 'Continue'
            $records = & { try { Get-DiscoverySiteDefinition -ProviderMachineName 'CM01.contoso.com' -SiteCode 'MCM' } catch { <# The test expects a throw and only checks the verbose stream. #> $null = $_ } } 4>&1
            @($records | Where-Object { $_ -is [System.Management.Automation.VerboseRecord] } | ForEach-Object { $_.Message })
        }
        @($verbose).Count | Should -Be 2
        ($verbose -join ' ') | Should -BeLike '*over Dcom failed*over Wsman failed*'
        ($verbose -join ' ') | Should -Not -BeLike '*Access is denied*'
        ($verbose -join ' ') | Should -Not -BeLike '*HRESULT*'
        ($verbose -join ' ') | Should -Not -BeLike '*contoso*'
    }

    It 'throws the plain message when no session can be created' {
        Mock -ModuleName AppPackagerDiscovery New-DiscoveryCimSession { throw 'WinRM cannot complete the operation.' }
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition { throw 'must not be called' }
        $message = $null
        try { InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'cm01' -SiteCode 'MCM' } }
        catch { $message = $_.Exception.Message }
        $message | Should -BeLike '*SMS Provider cm01*'
        $message | Should -Not -BeLike '*WinRM cannot*'
        Should -Invoke -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition -Times 0
    }

    It 'tries WinRM after DCOM returns no definition and disposes both sessions' {
        Mock -ModuleName AppPackagerDiscovery Get-DiscoveryCimSiteDefinition { }
        { InModuleScope AppPackagerDiscovery { Get-DiscoverySiteDefinition -ProviderMachineName 'cm01' -SiteCode 'MCM' } } | Should -Throw '*could not be read*'
        Should -Invoke -ModuleName AppPackagerDiscovery New-DiscoveryCimSession -Times 1 -ParameterFilter { $Protocol -eq 'Wsman' }
        @($script:Disposed) | Should -Be @('Dcom', 'Wsman')
    }
}

Describe 'Connection and command shape' {
    It 'does not open SQL when cancellation was already requested' {
        InModuleScope AppPackagerDiscovery {
            $source = New-Object System.Threading.CancellationTokenSource
            $source.Cancel()
            $state = [hashtable]::Synchronized(@{ Cancellation = $source; Command = $null })
            try {
                { Invoke-DiscoverySqlQuery -ConnectionString 'Data Source=unused;Initial Catalog=unused;Integrated Security=True' -CommandText 'SELECT 1' -OperationState $state } |
                    Should -Throw -ExpectedMessage '*canceled*'
                $state.Command | Should -BeNullOrEmpty
            }
            finally { $source.Dispose() }
        }
    }

    It 'builds a Windows-auth, read-intent connection string without string concatenation' {
        InModuleScope AppPackagerDiscovery {
            $cs = New-DiscoveryConnectionString -Server 'sql01;User ID=sa' -Database 'CM_MCM;Integrated Security=false' -TimeoutSeconds 30
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder $cs
            $b['Data Source'] | Should -Be 'sql01;User ID=sa'
            $b['Initial Catalog'] | Should -Be 'CM_MCM;Integrated Security=false'
            $b['Integrated Security'] | Should -BeTrue
            $b['User ID'] | Should -BeNullOrEmpty
            [string]$b['ApplicationIntent'] | Should -Be 'ReadOnly'
            $cs | Should -Not -Match 'Encrypt'
            $cs | Should -Not -Match 'Password'
        }
    }

    It 'binds every value as a typed SqlParameter and sets the command timeout' {
        InModuleScope AppPackagerDiscovery {
            $cn = New-Object System.Data.SqlClient.SqlConnection
            $cmd = New-DiscoverySqlCommand -Connection $cn -CommandText 'SELECT @A, @B' -Parameters ([ordered]@{ A = 'x86'; B = 31 }) -TimeoutSeconds 45
            $cmd.CommandTimeout | Should -Be 45
            $cmd.CommandText | Should -Be 'SELECT @A, @B'
            $cmd.Parameters.Count | Should -Be 2
            $cmd.Parameters['@A'].SqlDbType | Should -Be ([System.Data.SqlDbType]::NVarChar)
            $cmd.Parameters['@A'].Value | Should -Be 'x86'
            $cmd.Parameters['@B'].SqlDbType | Should -Be ([System.Data.SqlDbType]::Int)
            $cmd.Parameters['@B'].Value | Should -Be 31
            $cmd.Dispose(); $cn.Dispose()
        }
    }
}

Describe 'Get-CMInventorySnapshot' {
    BeforeEach {
        $script:Captured = $null
    }

    It 'sends a parameterized read-only query over the v_ views and passes the timeout' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            $script:Captured = [pscustomobject]@{ ConnectionString = $ConnectionString; CommandText = $CommandText; Parameters = $Parameters; TimeoutSeconds = $TimeoutSeconds }
            New-SnapshotDataSet
        }
        $null = Get-CMInventorySnapshot -Server 'CM01.contoso.com' -Database 'CM_MCM' -TimeoutSeconds 12
        $c = $script:Captured
        $c.TimeoutSeconds | Should -Be 12
        $c.ConnectionString | Should -Match 'Integrated Security=True'
        $c.ConnectionString | Should -Match 'ApplicationIntent=ReadOnly'
        $c.CommandText | Should -Not -Match 'CM01|CM_MCM'
        $c.CommandText | Should -Not -Match "'x86'|'x64'"
        $c.CommandText | Should -Match '@Arch32'
        $c.CommandText | Should -Match '@Arch64'
        $c.Parameters['Arch32'] | Should -Be 'x86'
        $c.Parameters['Arch64'] | Should -Be 'x64'
        $c.CommandText | Should -Not -Match '(?i)\b(insert|update|delete|merge|exec|execute|drop|alter|create|truncate|grant)\b'
        $targets = [regex]::Matches($c.CommandText, '(?i)\b(?:from|join)\s+([\w\.\[\]]+)') | ForEach-Object { $_.Groups[1].Value }
        $targets.Count | Should -BeGreaterThan 0
        foreach ($t in $targets) { $t | Should -Match '^(dbo\.)?v_' }
        $c.CommandText | Should -Match 'v_GS_ADD_REMOVE_PROGRAMS\b'
        $c.CommandText | Should -Match 'v_GS_ADD_REMOVE_PROGRAMS_64\b'
        $c.CommandText | Should -Match 'v_Applications\b'
        $c.CommandText | Should -Not -Match '(?i)SELECT\s+(?:DISTINCT\s+)?\w+\.ResourceID|COUNT\s*\(|TimeStamp'
        Should -Invoke -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery -Times 1 -Exactly
    }

    It 'never selects machine names' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            $script:Captured = $CommandText
            New-SnapshotDataSet
        }
        $null = Get-CMInventorySnapshot -Server 's' -Database 'd'
        ($script:Captured -split ';' | Where-Object { $_ -match 'v_GS_ADD_REMOVE_PROGRAMS' }) | Should -Not -Match '(?i)\bName0\b|Netbios|ResourceName|MachineName|User_Name'
    }

    It 'returns distinct titles without per-client keys or counts' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            New-SnapshotDataSet -ArpRows @(
                , @(16777301, 'Git', 'Git', '2.51', 'x64')
                , @(16777305, 'Git', 'Git', '2.51', 'x64')
            )
        }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        $text = ($s | ConvertTo-Json -Depth 6)
        $text | Should -Not -Match '1677730[15]'
        @($s.Rows).Count | Should -Be 1
    }

    It 'returns no per-client key in any property of the snapshot or the candidates' {
        # Multiple inventory names can match a single catalog product.
        $snap = New-Snapshot -Rows @(
            , @('Java 8 Update 471', 'Oracle', '8.0.4710', 'x86')
            , @('Java 8 Update 471 (64-bit)', 'Oracle', '8.0.4710', 'x64')
            , @('Notepad++ (64-bit x64)', 'Notepad++ Team', '8.8', 'x64')
        )
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-java8.ps1' 'Java 8' 'Java 8 Update *') -HiddenScript 'package-java8.ps1')
        $c.Count | Should -Be 1

        foreach ($object in @($snap) + @($snap.Rows) + $c) {
            $values = @(Get-AllValueText -Value $object)
            $values | Should -Not -Contain '@name:ClientKeys'
            $values | Should -Not -Contain '@name:ResourceID'
            $values | Should -Not -Contain '@name:ClientCount'
            # Software rows and candidates contain no lists of client keys.
            foreach ($p in $object.PSObject.Properties) {
                if ($p.Value -is [System.Collections.IEnumerable] -and $p.Value -isnot [string]) {
                    @($p.Value | Where-Object { $_ -is [int] -or $_ -is [long] }).Count | Should -Be 0 -Because "property $($p.Name) must not list client keys"
                }
            }
        }
        @($snap.Rows[0].PSObject.Properties.Name) | Should -Be @('DisplayName', 'Version', 'Architecture')
    }

    It 'receives one software row regardless of how many clients have it' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            New-SnapshotDataSet -ArpRows @(
                , @(1, 'Git', 'Git', '2.51', 'x64')
                , @(1, 'Git', 'Git', '2.51', 'x64')
                , @(2, 'Git', 'Git', '2.51', 'x64')
            )
        }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        @($s.Rows).Count | Should -Be 1
    }

    It 'reads software views only, with no client table and no client filter' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            $script:Captured = $CommandText
            New-SnapshotDataSet
        }
        $null = Get-CMInventorySnapshot -Server 's' -Database 'd'
        ($script:Captured -split ';' | Where-Object { $_ -match 'v_GS_ADD_REMOVE_PROGRAMS' }) | Should -Not -Match '(?i)v_R_System|JOIN|ResourceID|Obsolete|Decommissioned|Publisher'
    }

    It 'reads distinct 32-bit and 64-bit titles and application names' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            New-SnapshotDataSet -ArpRows @(
                , @(1, '7-Zip 26.03', 'Igor Pavlov', '26.03', 'x86')
                , @(2, '7-Zip 26.03 (x64)', 'Igor Pavlov', '26.03', 'x64')
                , @(3, '7-Zip 26.03 (x64)', 'Igor Pavlov', '26.03', 'x64')
                , @(4, '7-Zip 26.03 (x64)', 'Igor Pavlov', '26.03', 'x64')
                , @(2, 'Notepad++ (64-bit x64)', $null, $null, 'x64')
                , @(3, 'Notepad++ (64-bit x64)', $null, $null, 'x64')
            ) -Applications @('Audacity 3.7.9', 'CMTrace Open')
        }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        @($s.Rows).Count | Should -Be 3
        @($s.Rows | Where-Object Architecture -eq 'x86').Count | Should -Be 1
        @($s.Rows | Where-Object Architecture -eq 'x64').Count | Should -Be 2
        $s.Applications | Should -Be @('Audacity 3.7.9', 'CMTrace Open')
    }

    It 'returns only the contract properties' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            New-SnapshotDataSet -ArpRows @(, @(1, 'A', 'P', '1', 'x86'))
        }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        @($s.PSObject.Properties.Name) | Should -Be @('Rows', 'Applications')
        @($s.Rows[0].PSObject.Properties.Name) | Should -Be @('DisplayName', 'Version', 'Architecture')
    }

    It 'returns an empty snapshot for zero inventory rows' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery { New-SnapshotDataSet }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        @($s.Rows).Count | Should -Be 0
        @($s.Applications).Count | Should -Be 0
    }

    It 'reads the result tables when the query result arrives with other pipeline output' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            2
            New-SnapshotDataSet -ArpRows @(, @(0, 'TortoiseGit', 'Pub', '2.19.1.0', 'x64')) -Applications @('TortoiseGit 2.19.1.0 (64 bit)')
        }
        $s = Get-CMInventorySnapshot -Server 's' -Database 'd'
        @($s.Rows).Count | Should -Be 1
        @($s.Applications) | Should -Be @('TortoiseGit 2.19.1.0 (64 bit)')
    }

    It 'names what it received when the query result holds no result tables' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery { 'oops' }
        { Get-CMInventorySnapshot -Server 's' -Database 'd' } |
            Should -Throw -ExpectedMessage '*0 result table(s)*received String*'
    }

    It 'reports a denied login in plain words' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(18456, "Login failed for user 'CONTOSO\jdoe'.")
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_MCM' } |
            Should -Throw -ExpectedMessage '*CM01 denied the Windows login*db_datareader*CM_MCM*'
    }

    It 'reports an anonymous login from a second remoting hop as a delegation problem' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(18456, "Login failed for user 'NT AUTHORITY\ANONYMOUS LOGON'.")
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_MCM' } |
            Should -Throw -ExpectedMessage '*anonymous*delegat*'
    }

    It 'reports a failed Windows authentication handshake in plain words' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(0, 'The target principal name is incorrect.  Cannot generate SSPI context.')
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_MCM' } |
            Should -Throw -ExpectedMessage '*Windows authentication to SQL Server CM01 failed*domain*'
    }

    It 'reports an unreachable server in plain words' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(53, 'A network-related or instance-specific error occurred while establishing a connection to SQL Server.')
        }
        { Get-CMInventorySnapshot -Server 'SQLX' -Database 'CM_MCM' } |
            Should -Throw -ExpectedMessage '*Cannot reach SQL Server SQLX*'
    }

    It 'reports a wrong database in plain words' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(4060, 'Cannot open database "CM_XYZ" requested by the login. The login failed.')
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_XYZ' } |
            Should -Throw -ExpectedMessage '*Database CM_XYZ*CM01*'
    }

    It 'reports a timeout in plain words' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [DiscoveryTestSqlError]::new(-2, 'Execution Timeout Expired.')
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_MCM' -TimeoutSeconds 5 } |
            Should -Throw -ExpectedMessage '*did not answer within 5 seconds*'
    }

    It 'finds the SQL error number on an inner exception' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoverySqlQuery {
            throw [System.Management.Automation.MethodInvocationException]::new('Exception calling "Open"', [DiscoveryTestSqlError]::new(18456, 'Login failed'))
        }
        { Get-CMInventorySnapshot -Server 'CM01' -Database 'CM_MCM' } | Should -Throw -ExpectedMessage '*denied the Windows login*'
    }
}

Describe 'Find-DiscoveryCandidate' {
    BeforeAll {
        $script:Rows = @(
            , @('7-Zip 26.03', 'Igor Pavlov', '26.03', 'x86')
            , @('7-Zip 26.03 (x64)', 'Igor Pavlov', '26.03', 'x64')
            , @('Notepad++ (64-bit x64)', 'Notepad++ Team', '8.8', 'x64')
            , @('Mozilla Firefox (x64 en-US)', 'Mozilla', '144.0', 'x64')
            , @('Mozilla Maintenance Service', 'Mozilla', '144.0', 'x64')
            , @('Audacity 3.7.9', 'Audacity Team', '3.7.9', 'x64')
            , @('Java 8 Update 471', 'Oracle', '8.0.4710', 'x86')
            , @('Java 8 Update 471 (64-bit)', 'Oracle', '8.0.4710', 'x64')
        )
    }

    It 'offers one candidate when both architectures match' {
        $snap = New-Snapshot -Rows $script:Rows
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip *') -HiddenScript 'package-7zip.ps1' -DismissedScript @())
        $c.Count | Should -Be 1
        $c[0].Script | Should -Be 'package-7zip.ps1'
        $c[0].CMName | Should -Be '7-Zip'
        $c[0].MatchedName | Should -Be '7-Zip 26.03'
    }

    It 'matches a wildcard case-insensitively' {
        $snap = New-Snapshot -Rows $script:Rows
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-npp.ps1' 'Notepad++' 'NOTEPAD++*') -HiddenScript 'package-npp.ps1')
        $c.Count | Should -Be 1
    }

    It 'matches any pattern of a multi-pattern ArpName' {
        $snap = New-Snapshot -Rows $script:Rows
        $p = New-Packager 'package-java8.ps1' 'Java 8' 'Java 8 Update * (64-bit) | Java 8 Update ?*'
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript 'package-java8.ps1')
        $c.Count | Should -Be 1
    }

    It 'offers a title once when multiple patterns match it' {
        $snap = New-Snapshot -Rows $script:Rows
        $p = New-Packager 'package-ff.ps1' 'Firefox' 'Mozilla Firefox* | Mozilla Firefox (x64*'
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript 'package-ff.ps1')
        $c.Count | Should -Be 1
    }

    It 'skips an ArpName of none or an empty ArpName' {
        $snap = New-Snapshot -Rows $script:Rows
        $pk = @(
            (New-Packager 'package-portable.ps1' 'Portable' 'none')
            (New-Packager 'package-portable2.ps1' 'Portable2' ' NONE ')
            (New-Packager 'package-blank.ps1' 'Blank' '')
            [pscustomobject]@{ Script = 'package-noprop.ps1'; Vendor = 'V'; App = 'A'; CMName = 'NoProp' }
        )
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager $pk -HiddenScript @('package-portable.ps1', 'package-portable2.ps1', 'package-blank.ps1', 'package-noprop.ps1')).Count | Should -Be 0
    }

    It 'skips a dismissed packager' {
        $snap = New-Snapshot -Rows $script:Rows
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip*') -HiddenScript 'package-7zip.ps1' -DismissedScript 'PACKAGE-7ZIP.PS1').Count | Should -Be 0
    }

    It 'skips a packager that is not hidden' {
        $snap = New-Snapshot -Rows $script:Rows
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip*') -HiddenScript 'package-other.ps1').Count | Should -Be 0
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip*') -HiddenScript @()).Count | Should -Be 0
    }

    It 'skips a packager whose CMName is already a ConfigMgr Application, ignoring case' {
        $snap = New-Snapshot -Rows $script:Rows -Applications @('audacity 3.7.9', 'CMTrace Open')
        $p = New-Packager 'package-audacity.ps1' 'Audacity 3.7.9' 'Audacity*'
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript 'package-audacity.ps1').Count | Should -Be 0
    }

    It 'skips <Script> when ConfigMgr has the packaged title <Title>' -ForEach @(
        @{ Script = 'package-m365apps-x64.ps1'; CMName = 'M365 Apps for Enterprise'; Arp = 'Microsoft 365 Apps for enterprise - *'; Title = 'M365 Apps for Enterprise (x64) (MEC)' }
        @{ Script = 'package-m365apps-x64.ps1'; CMName = 'M365 Apps for Enterprise'; Arp = 'Microsoft 365 Apps for enterprise - *'; Title = 'M365 Apps for Enterprise - 16.0.19127.20264 (x64) (MEC)' }
        @{ Script = 'package-m365apps-x64.ps1'; CMName = 'M365 Apps for Enterprise'; Arp = 'Microsoft 365 Apps for enterprise - *'; Title = 'M365 Apps for Enterprise - Latest (x64) (MEC)' }
        @{ Script = 'package-audacity.ps1'; CMName = 'Audacity'; Arp = 'Audacity [0-9]*'; Title = 'Audacity 3.7.9' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-Zip' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-zip 26.03 (x64)' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-Zip (x64 edition) - 26.03' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-Zip - v26' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-Zip - x64' }
        @{ Script = 'package-7zip.ps1'; CMName = '7-Zip'; Arp = '7-Zip [0-9]*'; Title = '7-Zip - (en-US)' }
        @{ Script = 'package-notepadplusplus.ps1'; CMName = 'Notepad++'; Arp = 'Notepad++ (64-bit x64)'; Title = 'Notepad++ (64-bit x64)' }
        @{ Script = 'package-firefox.ps1'; CMName = 'Mozilla Firefox'; Arp = 'Mozilla Firefox (x64 *)'; Title = 'Mozilla Firefox (en-US)' }
    ) {
        $snap = New-Snapshot -Rows @(
            , @('Microsoft 365 Apps for enterprise - en-us', 'Microsoft Corporation', '16.0.19127.20264', 'x64')
            , @('Audacity 3.7.9', 'Audacity Team', '3.7.9', 'x64')
            , @('7-Zip 26.03 (x64)', 'Igor Pavlov', '26.03', 'x64')
            , @('Notepad++ (64-bit x64)', 'Notepad++ Team', '8.8', 'x64')
            , @('Mozilla Firefox (x64 en-US)', 'Mozilla', '144.0', 'x64')
        ) -Applications @('CMTrace Open', $Title)
        $p = New-Packager $Script $CMName $Arp
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript $Script).Count | Should -Be 0
    }

    It 'keeps <Script> when ConfigMgr only has another product that starts with the same words: <Title>' -ForEach @(
        @{ Script = 'package-git.ps1'; CMName = 'Git'; Arp = 'Git'; Row = 'Git'; Title = 'Git Extensions 4.3' }
        @{ Script = 'package-git.ps1'; CMName = 'Git'; Arp = 'Git'; Row = 'Git'; Title = 'GitHub Desktop' }
        @{ Script = 'package-git.ps1'; CMName = 'Git'; Arp = 'Git'; Row = 'Git'; Title = 'Git - Extensions' }
        @{ Script = 'package-foo.ps1'; CMName = 'Foo'; Arp = 'Foo'; Row = 'Foo'; Title = 'Foo - Bar' }
        @{ Script = 'package-foo.ps1'; CMName = 'Foo'; Arp = 'Foo'; Row = 'Foo'; Title = 'Foo - Pro 2' }
        @{ Script = 'package-firefox.ps1'; CMName = 'Mozilla Firefox'; Arp = 'Mozilla Firefox (x64 *)'; Row = 'Mozilla Firefox (x64 en-US)'; Title = 'Mozilla Firefox ESR (x64 en-US)' }
        @{ Script = 'package-m365apps-x64.ps1'; CMName = 'M365 Apps for Enterprise'; Arp = 'Microsoft 365 Apps for enterprise - *'; Row = 'Microsoft 365 Apps for enterprise - en-us'; Title = 'M365 Apps for Enterprise Project (x64)' }
        @{ Script = 'package-ms-openjdk17-exe.ps1'; CMName = 'Microsoft OpenJDK 17 (EXE)'; Arp = 'Microsoft Build of OpenJDK with Hotspot 17*'; Row = 'Microsoft Build of OpenJDK with Hotspot 17.0.16+8 (x64)'; Title = 'Microsoft OpenJDK 17 (MSI) (EXE)' }
        @{ Script = 'package-corretto-jdk11-x64.ps1'; CMName = 'Amazon Corretto 11 (x64)'; Arp = 'Amazon Corretto 11*'; Row = 'Amazon Corretto 11.0.28 (x64)'; Title = 'Amazon Corretto 11 (x86) (x64)' }
    ) {
        $snap = New-Snapshot -Rows @(, @($Row, 'P', '1.0', 'x64')) -Applications @($Title)
        $p = New-Packager $Script $CMName $Arp
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript $Script)
        $c.Count | Should -Be 1
    }

    It 'returns nothing for zero inventory rows' {
        $snap = New-Snapshot -Rows @()
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '*') -HiddenScript 'package-7zip.ps1').Count | Should -Be 0
    }

    It 'skips a hidden packager with no matching inventory row' {
        $snap = New-Snapshot -Rows $script:Rows
        @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-vlc.ps1' 'VLC' 'VLC media player*') -HiddenScript 'package-vlc.ps1').Count | Should -Be 0
    }

    It 'throws a plain message that names the packager for a malformed <Tag> pattern <Pattern>' -ForEach @(
        @{ Tag = 'ArpName'; Pattern = 'Odd [Name' }
        @{ Tag = 'ArpName'; Pattern = '[' }
        @{ Tag = 'ArpName'; Pattern = 'Git | Odd[' }
        @{ Tag = 'ArpVersion'; Pattern = '17.[0' }
    ) {
        $snap = New-Snapshot -Rows @(, @('Odd [Name', 'P', '17.0', 'x86'))
        $p = if ($Tag -eq 'ArpName') { New-Packager 'package-odd.ps1' 'Odd' $Pattern } else { New-Packager 'package-odd.ps1' 'Odd' 'Odd*' -ArpVersion $Pattern }
        { Find-DiscoveryCandidate -Snapshot $snap -Packager @($p) -HiddenScript 'package-odd.ps1' } |
            Should -Throw -ExpectedMessage "Packager package-odd.ps1 has a $Tag pattern that is not a valid wildcard*"
    }

    It 'emits nothing, not one null, when no packager matches' {
        $snap = New-Snapshot -Rows $script:Rows
        $seen = New-Object System.Collections.ArrayList
        Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-vlc.ps1' 'VLC' 'VLC media player*') -HiddenScript 'package-vlc.ps1' |
            ForEach-Object { [void]$seen.Add($_) }
        $seen.Count | Should -Be 0
        $direct = Find-DiscoveryCandidate -Snapshot $snap -Packager @() -HiddenScript @()
        $direct.Count | Should -Be 0
        $null -eq $direct | Should -BeTrue
    }

    It 'matches title rows without any client metadata' {
        $snap = [pscustomobject]@{
            Rows         = @(
                [pscustomobject]@{ DisplayName = 'Java 8 Update 471'; Publisher = 'Oracle'; Version = '8.0.4710'; Architecture = 'x86' }
                [pscustomobject]@{ DisplayName = 'Java 8 Update 471 (64-bit)'; Publisher = 'Oracle'; Version = '8.0.4710'; Architecture = 'x64' }
            )
            Applications = @()
        }
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-java8.ps1' 'Java 8' 'Java 8 Update *') -HiddenScript 'package-java8.ps1')
        $c.Count | Should -Be 1
    }

    It 'matches with invariant culture rules' {
        $before = [System.Threading.Thread]::CurrentThread.CurrentCulture
        try {
            [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo('tr-TR')
            $snap = New-Snapshot -Rows @(, @('INKSCAPE 1.4', 'Inkscape', '1.4', 'x64'))
            @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-inkscape.ps1' 'Inkscape' 'inkscape*') -HiddenScript 'package-inkscape.ps1').Count | Should -Be 1
        }
        finally { [System.Threading.Thread]::CurrentThread.CurrentCulture = $before }
    }

    It 'limits matches to ArpVersion and ArpArch when the packager sets them' {
        $snap = New-Snapshot -Rows @(
            , @('Amazon Corretto (x64)', 'Amazon', '17.0.16.8', 'x64')
            , @('Amazon Corretto (x64)', 'Amazon', '21.0.8.9', 'x64')
            , @('Amazon Corretto (x86)', 'Amazon', '17.0.16.8', 'x86')
        )
        $pk = @(
            (New-Packager 'package-c17.ps1' 'Corretto 17' 'Amazon Corretto (x??)' -ArpVersion '17.*' -ArpArch 'x64')
            (New-Packager 'package-c21.ps1' 'Corretto 21' 'Amazon Corretto (x64)' -ArpVersion '21.*')
            (New-Packager 'package-c25.ps1' 'Corretto 25' 'Amazon Corretto (x64)' -ArpVersion '25.*')
            (New-Packager 'package-c17x86.ps1' 'Corretto 17 x86' 'Amazon Corretto*' -ArpArch 'X86')
            (New-Packager 'package-carm.ps1' 'Corretto arm64' 'Amazon Corretto*' -ArpArch 'arm64')
        )
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $pk -HiddenScript @($pk.Script))
        @($c.Script) | Should -Be @('package-c17.ps1', 'package-c17x86.ps1', 'package-c21.ps1')
    }

    It 'returns only the contract properties, with no machine names' {
        $snap = New-Snapshot -Rows $script:Rows
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager @(New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip*' -Vendor 'Igor Pavlov') -HiddenScript 'package-7zip.ps1')
        @($c[0].PSObject.Properties.Name) | Should -Be @('Script', 'CMName', 'Vendor', 'MatchedName')
        $c[0].Vendor | Should -Be 'Igor Pavlov'
    }

    It 'sorts candidates by CMName' {
        $snap = New-Snapshot -Rows $script:Rows
        $pk = @(
            (New-Packager 'package-npp.ps1' 'Notepad++' 'Notepad++*')
            (New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip*')
            (New-Packager 'package-ff.ps1' 'Firefox' 'Mozilla Firefox*')
        )
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $pk -HiddenScript @('package-npp.ps1', 'package-7zip.ps1', 'package-ff.ps1'))
        @($c.CMName) | Should -Be @('7-Zip', 'Firefox', 'Notepad++')
    }
}

Describe 'Find-DiscoveryCandidate -All (Discover all supported software)' {
    BeforeAll {
        $script:AllRows = @(
            , @('7-Zip 26.03', 'Igor Pavlov', '26.03', 'x64')
            , @('Notepad++ (64-bit x64)', 'Notepad++ Team', '8.8', 'x64')
            , @('Audacity 3.7.9', 'Audacity Team', '3.7.9', 'x64')
        )
        $script:AllPackagers = @(
            (New-Packager 'package-7zip.ps1' '7-Zip' '7-Zip *')
            (New-Packager 'package-npp.ps1' 'Notepad++' 'NOTEPAD++*')
            (New-Packager 'package-audacity.ps1' 'Audacity' 'Audacity*')
            (New-Packager 'package-absent.ps1' 'Absent' 'No Such Product*')
        )
    }

    It 'without -All keeps the not-packaged rule: hidden, not dismissed, no ConfigMgr application' {
        $snap = New-Snapshot -Rows $script:AllRows -Applications @('7-Zip')
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $script:AllPackagers -HiddenScript @('package-7zip.ps1', 'package-npp.ps1', 'package-audacity.ps1') -DismissedScript @('package-audacity.ps1'))
        @($c.Script) | Should -Be @('package-npp.ps1')
        $c[0].PSObject.Properties['InGrid'] | Should -BeNullOrEmpty
    }

    It 'with -All returns every packager that matches the inventory: visible, hidden, dismissed, managed or not' {
        $snap = New-Snapshot -Rows $script:AllRows -Applications @('7-Zip')
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $script:AllPackagers -HiddenScript @('package-npp.ps1', 'package-audacity.ps1') -DismissedScript @('package-audacity.ps1') -All)
        @($c.Script | Sort-Object) | Should -Be @('package-7zip.ps1', 'package-audacity.ps1', 'package-npp.ps1')
    }

    It 'with -All reports whether each app is in the grid and in ConfigMgr' {
        $snap = New-Snapshot -Rows $script:AllRows -Applications @('7-Zip')
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $script:AllPackagers -HiddenScript @('package-npp.ps1') -All)
        $zip = $c | Where-Object { $_.Script -eq 'package-7zip.ps1' }
        $npp = $c | Where-Object { $_.Script -eq 'package-npp.ps1' }
        $zip.InGrid | Should -BeTrue
        $zip.InConfigMgr | Should -BeTrue
        $npp.InGrid | Should -BeFalse
        $npp.InConfigMgr | Should -BeFalse
    }

    It 'with -All still needs an inventory match' {
        $snap = New-Snapshot -Rows $script:AllRows
        $c = @(Find-DiscoveryCandidate -Snapshot $snap -Packager $script:AllPackagers -All)
        @($c.Script) | Should -Not -Contain 'package-absent.ps1'
        $c.Count | Should -Be 3
    }

    It 'words the all-supported status line' {
        $snap = New-Snapshot -Rows $script:AllRows
        Get-DiscoveryStatusText -Snapshot $snap -CandidateCount 3 -All | Should -Be 'Discovered 3 supported apps installed on devices, with or without a ConfigMgr application.'
        Get-DiscoveryStatusText -Snapshot $snap -CandidateCount 3 | Should -Be 'Discovered 3 apps.'
    }
}

Describe 'Get-DiscoveryStatusText' {
    It 'reports no inventory data for zero rows' {
        $snap = New-Snapshot -Rows @()
        Get-DiscoveryStatusText -Snapshot $snap -CandidateCount 0 | Should -Match '^No inventory data'
    }

    It 'reports <Count> candidate(s) without client statistics' -ForEach @(
        @{ Count = 0; Expected = 'Discovered 0 apps.' }
        @{ Count = 1; Expected = 'Discovered 1 app.' }
        @{ Count = 3; Expected = 'Discovered 3 apps.' }
    ) {
        $snap = New-Snapshot -Rows @(, @('A', 'P', '1', 'x86'))
        Get-DiscoveryStatusText -Snapshot $snap -CandidateCount $Count | Should -Be $Expected
    }
}

Describe 'Get-DiscoveryAdminServiceInventorySnapshot' {
    function New-AdminHttpAnswer {
        param([object[]]$Items)
        [pscustomobject]@{ Status = 200; Body = (ConvertTo-Json -InputObject ([ordered]@{ value = @($Items) }) -Depth 8 -Compress) }
    }
    BeforeEach {
        $script:AdminUris = @()
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoveryAdminServiceRequest {
            $script:AdminUris += [string]$Uri.AbsoluteUri
            if ($Uri.AbsoluteUri -match '/SMS_Identification\?') { return [pscustomobject]@{ Status = 200; Body = '{"value":[{"ThisSiteCode":"MCM"}]}' } }
            if ($Uri.AbsoluteUri -match '/SMS_ApplicationLatest\?') { return [pscustomobject]@{ Status = 200; Body = '{"value":[{"LocalizedDisplayName":"Managed App"}]}' } }
            $title = if ($Uri.AbsoluteUri -match 'ADD_REMOVE_PROGRAMS_64') { '64-bit title' } else { '32-bit title' }
            $rows = @([pscustomobject]@{ DisplayName = $title; Version = '1.2'; ResourceID = 16777221 }, [pscustomobject]@{ DisplayName = $title; Version = '1.2'; ResourceID = 16777222 })
            [pscustomobject]@{ Status = 200; Body = (ConvertTo-Json -InputObject ([ordered]@{ value = @($rows) }) -Depth 8 -Compress) }
        }
    }

    It 'verifies the site, uses the signed-in Windows account, and returns only distinct title metadata and app names' {
        $snapshot = Get-DiscoveryAdminServiceInventorySnapshot -ProviderMachineName 'cm01.contoso.com' -SiteCode MCM
        @($snapshot.Rows | ForEach-Object { '{0}|{1}|{2}' -f $_.DisplayName, $_.Version, $_.Architecture } | Sort-Object) | Should -Be @('32-bit title|1.2|x86', '64-bit title|1.2|x64')
        @($snapshot.Applications) | Should -Be @('Managed App')
        foreach ($uri in $script:AdminUris) { $uri | Should -Match '^https://cm01\.contoso\.com/AdminService/wmi/' }
        foreach ($uri in $script:AdminUris) { $uri | Should -Not -Match 'ResourceID%20ge%20(16777221|16777222)' }
        Should -Invoke -ModuleName AppPackagerDiscovery Invoke-DiscoveryAdminServiceRequest -Times $script:AdminUris.Count -Exactly
        $decodedUris = @($script:AdminUris | ForEach-Object { [Uri]::UnescapeDataString($_) })
        @($decodedUris | Where-Object { $_ -match 'ResourceID ge 0 and ResourceID lt 16777216' }).Count | Should -Be 2
        @($decodedUris | Where-Object { $_ -match 'ResourceID ge 16777216 and ResourceID lt 16781312' }).Count | Should -Be 2
    }

    It 'refuses a provider that names a different site before reading inventory' {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoveryAdminServiceRequest { [pscustomobject]@{ Status = 200; Body = '{"value":[{"ThisSiteCode":"ABC"}]}' } } -ParameterFilter { $Uri.AbsoluteUri -match '/SMS_Identification\?' }
        { Get-DiscoveryAdminServiceInventorySnapshot -ProviderMachineName 'cm01.contoso.com' -SiteCode MCM } | Should -Throw '*serves site ABC*'
        Should -Invoke -ModuleName AppPackagerDiscovery Invoke-DiscoveryAdminServiceRequest -Times 1 -Exactly
    }

    It 'rejects a URL scheme in the configured provider rather than accepting a nonstandard endpoint' {
        { Get-DiscoveryAdminServiceInventorySnapshot -ProviderMachineName 'http://cm01.contoso.com' -SiteCode MCM } | Should -Throw '*without a URL scheme*'
    }

    It 'tests the Admin Service with bounded reads only' {
        $null = Get-DiscoveryAdminServiceInventorySnapshot -ProviderMachineName 'cm01.contoso.com' -SiteCode MCM -TestOnly
        $script:AdminUris | Should -Contain 'https://cm01.contoso.com/AdminService/wmi/SMS_Identification?$select=ThisSiteCode'
        @($script:AdminUris | Where-Object { $_ -match 'SMS_G_System_ADD_REMOVE_PROGRAMS' }).Count | Should -Be 2
        foreach ($uri in @($script:AdminUris | Where-Object { $_ -notmatch 'SMS_Identification' })) { $uri | Should -Match '\$top=1' }
    }

    It 'rejects null, singleton and non-object page rows without returning a partial inventory' -ForEach @(
        @{ Json = '{"value":null}' }
        @{ Json = '{"value":{"DisplayName":"one"}}' }
        @{ Json = '{"value":[null]}' }
        @{ Json = '{"value":[1]}' }
    ) {
        Mock -ModuleName AppPackagerDiscovery Invoke-DiscoveryAdminServiceRequest { [pscustomobject]@{ Status = 200; Body = $Json } }
        { Get-DiscoveryAdminServiceInventorySnapshot -ProviderMachineName 'cm01.contoso.com' -SiteCode MCM } | Should -Throw '*unexpected answer*'
    }
}
