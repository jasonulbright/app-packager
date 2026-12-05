#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    Verifies that the GUI ConfigMgr version lookup finds the application
    that each packager's Package phase creates.

.DESCRIPTION
    The Package phase names the ConfigMgr application from the stage
    manifest AppName (Get-PackagedApplicationName, Default title mode).
    The GUI lookup (Get-MecmCurrentVersionByCMName) searches for the header
    CMName (default: App) as a Get-CMApplication name, where * is a
    wildcard, and then for "<CMName>*" filtered by Test-MecmApplicationTitle
    (AppPackagerDiscovery module; release details only after CMName). A packager is found only when its
    created name passes one of the two.

    The created name is resolved statically from the manifest AppName
    expression and checked with sample values: a dynamic segment from a
    variable named for a version becomes a dotted version, and any other
    dynamic segment becomes an architecture, language, or channel.
#>

BeforeAll {
    $script:PackagersRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'Packagers'
    $script:Wild = [char]0x2217
    $script:VersionWild = [char]0x2218

    # The created name comes from the installer ProductName or the ARP
    # DisplayName at Stage time, so no static check applies. A vendor rename
    # of that value makes the GUI lookup miss the application.
    $script:VendorDerivedNames = @(
        'package-7zip.ps1'
        'package-azurepowershell.ps1'
        'package-chromeremotedesktophost.ps1'
        'package-gcpw.ps1'
        'package-intunedebugtoolkit.ps1'
        'package-keepass.ps1'
        'package-msodbcsql18.ps1'
        'package-msoledb.ps1'
        'package-nodejs.ps1'
        'package-paintdotnet.ps1'
        'package-powershell7.ps1'
        'package-putty.ps1'
        'package-tortoisegit.ps1'
        'package-tortoisesvn.ps1'
        'package-vlc.ps1'
        'package-webex.ps1'
        'package-windirstat.ps1'
        'package-wireshark.ps1'
    )

    function Get-HeaderCMName {
        param([string[]]$Lines)
        $app = $null; $cm = $null
        foreach ($l in ($Lines | Select-Object -First 40)) {
            if (-not $app -and $l -match '^\s*(?:#\s*)?App\s*:\s*(.+?)\s*$')    { $app = $Matches[1].Trim(); continue }
            if (-not $cm  -and $l -match '^\s*(?:#\s*)?CMName\s*:\s*(.+?)\s*$') { $cm  = $Matches[1].Trim(); continue }
        }
        if ($cm) { return $cm }
        return $app
    }

    function Resolve-NameExpression {
        param($Ast, $Root, [int]$Depth = 0)
        $w = [string]$script:Wild
        if ($Depth -gt 6 -or $null -eq $Ast) { return ,@($w) }
        switch ($Ast.GetType().Name) {
            'StringConstantExpressionAst' { return ,@([string]$Ast.Value) }
            'ConstantExpressionAst' { return ,@([string]$Ast.Value) }
            'ExpandableStringExpressionAst' {
                $parts = @('')
                $pos = 0
                $nested = @($Ast.NestedExpressions | Sort-Object { $_.Extent.StartOffset })
                $base = $Ast.Extent.StartOffset + 1
                foreach ($n in $nested) {
                    $rel = $n.Extent.StartOffset - $base
                    $lit = $Ast.Extent.Text.Substring(1 + $pos, $rel - $pos)
                    $sub = Resolve-NameExpression -Ast $n -Root $Root -Depth ($Depth + 1)
                    $next = @()
                    foreach ($p in $parts) { foreach ($s in $sub) { $next += ($p + $lit + $s) } }
                    $parts = $next
                    $pos = $rel + $n.Extent.Text.Length
                }
                $tail = $Ast.Extent.Text.Substring(1 + $pos, $Ast.Extent.Text.Length - 2 - $pos)
                return ,@($parts | ForEach-Object { $_ + $tail } | ForEach-Object { $_ -replace '`', '' })
            }
            'VariableExpressionAst' {
                $name = $Ast.VariablePath.UserPath
                $values = @()
                $assigns = @($Root.FindAll({
                    param($a)
                    $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                    $a.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                    $a.Left.VariablePath.UserPath -eq $name
                }, $true))
                foreach ($a in $assigns) { $values += Resolve-NameExpression -Ast $a.Right -Root $Root -Depth ($Depth + 1) }
                $params = @($Root.FindAll({
                    param($p)
                    $p -is [System.Management.Automation.Language.ParameterAst] -and $p.Name.VariablePath.UserPath -eq $name
                }, $true))
                foreach ($p in $params) {
                    if ($p.DefaultValue) { $values += Resolve-NameExpression -Ast $p.DefaultValue -Root $Root -Depth ($Depth + 1) }
                    else { $values += $w }
                }
                if ($values.Count -eq 0) { $values = @($w) }
                if ($name -match '(?i)version') { $values = @($values | ForEach-Object { if ($_ -eq $w) { [string]$script:VersionWild } else { $_ } }) }
                return ,@($values | Select-Object -Unique)
            }
            'CommandExpressionAst' { return Resolve-NameExpression -Ast $Ast.Expression -Root $Root -Depth $Depth }
            'PipelineAst' {
                if ($Ast.PipelineElements.Count -eq 1) { return Resolve-NameExpression -Ast $Ast.PipelineElements[0] -Root $Root -Depth $Depth }
                return ,@($w)
            }
            'ParenExpressionAst' { return Resolve-NameExpression -Ast $Ast.Pipeline -Root $Root -Depth $Depth }
            'SubExpressionAst' {
                if ($Ast.SubExpression.Statements.Count -eq 1) { return Resolve-NameExpression -Ast $Ast.SubExpression.Statements[0] -Root $Root -Depth $Depth }
                return ,@($w)
            }
            'InvokeMemberExpressionAst' {
                # "$($ImageType.ToUpper())" and similar case changes of a known value.
                $member = [string]$Ast.Member.Extent.Text
                if (($null -eq $Ast.Arguments -or $Ast.Arguments.Count -eq 0) -and $member -in @('ToUpper', 'ToLower', 'ToUpperInvariant', 'ToLowerInvariant')) {
                    $inner = Resolve-NameExpression -Ast $Ast.Expression -Root $Root -Depth ($Depth + 1)
                    return ,@($inner | ForEach-Object { if ($member -like 'ToUpper*') { $_.ToUpperInvariant() } else { $_.ToLowerInvariant() } })
                }
                return ,@($w)
            }
            'IfStatementAst' {
                $values = @()
                foreach ($c in $Ast.Clauses) { foreach ($s in $c.Item2.Statements) { $values += Resolve-NameExpression -Ast $s -Root $Root -Depth ($Depth + 1) } }
                if ($Ast.ElseClause) { foreach ($s in $Ast.ElseClause.Statements) { $values += Resolve-NameExpression -Ast $s -Root $Root -Depth ($Depth + 1) } }
                return ,@($values)
            }
            default { return ,@($w) }
        }
    }

    function Get-CreatedNameCandidates {
        param([string]$Path)
        $tokens = $null; $errors = $null
        $root = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$errors)
        $tables = @($root.FindAll({
            param($h)
            $h -is [System.Management.Automation.Language.HashtableAst] -and
            @($h.KeyValuePairs | Where-Object { $_.Item1.Extent.Text -eq 'AppName' }).Count -gt 0 -and
            @($h.KeyValuePairs | Where-Object { $_.Item1.Extent.Text -eq 'SoftwareVersion' }).Count -gt 0
        }, $true))
        $out = @()
        foreach ($t in $tables) {
            $pair = $t.KeyValuePairs | Where-Object { $_.Item1.Extent.Text -eq 'AppName' } | Select-Object -First 1
            $out += Resolve-NameExpression -Ast $pair.Item2 -Root $root
        }
        return ,@($out | Select-Object -Unique)
    }

    # The GUI lookup and Discover both use the module's title rule.
    Import-Module (Join-Path $script:PackagersRoot 'AppPackagerDiscovery.psd1') -Force

    function Get-NameSamples {
        # Concrete titles for a created name. A version segment is a dotted
        # version; when CMName ends with a major, one sample continues it.
        param([string]$Created, [string]$CMName)
        $versions = @('1.2.3', '24.08')
        if ($CMName -match '(\d+)$') { $versions += ($Matches[1] + '.0.1') }
        $others = @('x64', 'en-US', 'Current Channel')
        $samples = @('')
        foreach ($ch in $Created.ToCharArray()) {
            $options = if ($ch -eq $script:VersionWild) { $versions } elseif ($ch -eq $script:Wild) { $others } else { @([string]$ch) }
            $samples = @(foreach ($s in $samples) { foreach ($o in $options) { $s + $o } })
        }
        return $samples
    }

    function Test-LookupFindsName {
        param([string]$CMName, [string]$Created)
        if ($Created.StartsWith([string]$script:Wild) -or $Created.StartsWith([string]$script:VersionWild)) { return $null }
        $pattern = New-Object System.Management.Automation.WildcardPattern($CMName, [System.Management.Automation.WildcardOptions]::IgnoreCase)
        foreach ($title in (Get-NameSamples -Created $Created -CMName $CMName)) {
            if ($pattern.IsMatch($title) -or (Test-MecmApplicationTitle -CMName $CMName -Title $title)) { return $true }
        }
        return $false
    }
    $script:Audit = foreach ($file in Get-ChildItem -LiteralPath $script:PackagersRoot -Filter 'package-*.ps1' | Sort-Object Name) {
        $cmName = Get-HeaderCMName -Lines (Get-Content -LiteralPath $file.FullName -TotalCount 40)
        $candidates = Get-CreatedNameCandidates -Path $file.FullName
        foreach ($c in $candidates) {
            [pscustomobject]@{
                Script  = $file.Name
                CMName  = $cmName
                Created = $c
                Found   = Test-LookupFindsName -CMName $cmName -Created $c
            }
        }
        if ($candidates.Count -eq 0) {
            [pscustomobject]@{ Script = $file.Name; CMName = $cmName; Created = $null; Found = $null }
        }
    }
}

Describe 'ConfigMgr name lookup matches the Package phase name' {
    It 'finds a manifest AppName in every packager' {
        $missing = @($script:Audit | Where-Object { $null -eq $_.Created } | ForEach-Object { $_.Script })
        ($missing -join [Environment]::NewLine) | Should -BeNullOrEmpty -Because 'the created ConfigMgr name comes from the manifest AppName'
    }

    It 'resolves a literal leading segment for every created name outside the vendor-derived list' {
        $open = @($script:Audit | Where-Object { $_.Created -and $null -eq $_.Found -and $script:VendorDerivedNames -notcontains $_.Script } | ForEach-Object { '{0}: CMName=''{1}'' created=''{2}''' -f $_.Script, $_.CMName, $_.Created })
        ($open -join [Environment]::NewLine) | Should -BeNullOrEmpty -Because 'an unresolved prefix cannot be proven to match the lookup'
    }

    It 'lists only packagers whose created name is still vendor-derived' {
        $unresolved = @($script:Audit | Where-Object { $_.Created -and $null -eq $_.Found } | ForEach-Object { $_.Script })
        $stale = @($script:VendorDerivedNames | Where-Object { $unresolved -notcontains $_ })
        ($stale -join [Environment]::NewLine) | Should -BeNullOrEmpty -Because 'a resolvable name must be checked by the CMName rule'
    }

    It 'finds every created name through the GUI lookup' {
        $bad = @($script:Audit | Where-Object { $_.Found -eq $false } | ForEach-Object { '{0}: CMName=''{1}'' created=''{2}''' -f $_.Script, $_.CMName, $_.Created })
        ($bad -join [Environment]::NewLine) | Should -BeNullOrEmpty -Because 'the GUI lookup searches "<CMName>" and then "<CMName> - *"'
    }

    It 'keeps release details after CMName and rejects a longer product name' {
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 1' -Title 'Microsoft .NET 10.0.12 - Windows Server Hosting' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Audacity' -Title 'Audacity 3.7.5' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'AIMP' -Title 'AIMP (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'WinMerge' -Title 'WinMerge x64' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Contoso Tool' -Title 'Contoso Tool - 5.4.2' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Git' -Title 'Git Extensions 4.3' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Git' -Title 'GitHub Desktop' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Mozilla Firefox' -Title 'Mozilla Firefox ESR (x64 en-US)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft Edge' -Title 'Microsoft Edge WebView2 Runtime' | Should -BeFalse
    }

    It 'accepts after a dash only a version, a parenthetical or a qualifier word' {
        Test-MecmApplicationTitle -CMName '7-Zip' -Title '7-Zip (x64 edition) - 26.03' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'M365 Apps for Enterprise' -Title 'M365 Apps for Enterprise (x64) (MEC)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 1.2.3' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - v2' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - V2' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - x64' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 64-bit' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - msi' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - (en-US)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Git' -Title 'Git - Extensions' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - Bar' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - Pro 2' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - version' | Should -BeFalse
    }

    It 'accepts the qualifier words of CMName after the dash part' {
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt - 3.1.41.0 (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt - 3.1.41.0 (64-bit)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt (x64) - 3.1.41.0 (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo (x64) (MSI)' -Title 'Foo - 1.2 (x64) (MSI)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt - 3.1.41.0 (x86)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt - Viewer (x64)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'AxCrypt Viewer (x64)' -Title 'AxCrypt - 3.1.41.0 (x64)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'AxCrypt (x64)' -Title 'AxCrypt Viewer - 1.0 (x64)' | Should -BeFalse
    }

    It 'accepts after a dash only a closed parenthetical' {
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - (MEC)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - (open' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - (x64' | Should -BeFalse
    }

    It 'matches titles with invariant culture rules under tr-TR' {
        $before = [System.Threading.Thread]::CurrentThread.CurrentCulture
        try {
            [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo('tr-TR')
            Test-MecmApplicationTitle -CMName 'Microsoft Foo' -Title 'MICROSOFT FOO - 1.2' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - MSI' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - X64 build' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Foo' -Title 'FOO - LATEST' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'MICROSOFT .NET 8.0.31 - WINDOWS SERVER HOSTING' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (MSI)' -Title 'Microsoft OpenJDK 17 (msi) 17.0.12' | Should -BeTrue
            Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'MICROSOFT OPENJDK 17 (MSI)' | Should -BeFalse
            Test-MecmApplicationTitle -CMName 'Git' -Title 'GIT - EXTENSIONS' | Should -BeFalse
            Test-MecmApplicationTitle -CMName 'Foo' -Title 'FOO - 2FA TOOL' | Should -BeFalse
            Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'MICROSOFT .NET 8.0.31 - DESKTOP RUNTIME' | Should -BeFalse
            Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo -' | Should -BeFalse
            Get-MecmApplicationNamePattern -CMName 'Amazon Corretto 11 (X64)' | Should -Be 'Amazon*Corretto*11*'
            Get-MecmApplicationNamePattern -CMName 'Microsoft OpenJDK 17 (MSI)' | Should -Be 'Microsoft*OpenJDK*17*'
        }
        finally { [System.Threading.Thread]::CurrentThread.CurrentCulture = $before }
    }

    It 'folds case like a .NET regex with IgnoreCase and CultureInvariant' {
        $dottedCapitalI = [string][char]0x130
        $dotlessI = [string][char]0x131
        $sharpS = [string][char]0xDF
        $capitalSharpS = [string][char]0x1E9E
        Test-MecmApplicationTitle -CMName $dottedCapitalI -Title 'i' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'i' -Title $dottedCapitalI | Should -BeFalse
        Test-MecmApplicationTitle -CMName $dotlessI -Title 'I' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'I' -Title $dotlessI | Should -BeFalse
        Test-MecmApplicationTitle -CMName $sharpS -Title 'SS' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'ss' -Title $sharpS | Should -BeFalse
        # .NET Framework has no case pair for U+00DF and U+1E9E; .NET does.
        Test-MecmApplicationTitle -CMName $sharpS -Title $capitalSharpS | Should -Be ($PSVersionTable.PSEdition -eq 'Core')
    }

    It 'accepts only a whole version as a release detail without a dash' {
        Test-MecmApplicationTitle -CMName 'Git' -Title 'Git 2FA' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Git' -Title 'Git 3D' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo 7zip' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo 2.3D' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting 2FA' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo 1.2.3.beta' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo v2 1.2.3-rc1' | Should -BeTrue
    }

    It 'accepts only numeric dotted groups as the version that continues the last CMName word' {
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2.3D - Windows Server Hosting' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2.3x - Windows Server Hosting' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2.3D' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2.3.1-beta' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo 17' -Title 'Foo 17.0.16+8' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting' | Should -BeTrue
    }

    It 'rejects a title that ends in a bare dash' {
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo -' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - ' | Should -BeFalse
    }

    It 'accepts after a dash only a whole version shape, not a word that starts with a digit' {
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 26.03' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 1.2.3-beta' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 2024.1' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 1.2.3+build_7' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 2FA Tool' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 3D Viewer' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Git' -Title 'Git - 3D Viewer' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - 7zip' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - v2beta' | Should -BeFalse
    }

    It 'accepts Latest as the version after a dash' {
        Test-MecmApplicationTitle -CMName 'M365 Apps for Enterprise' -Title 'M365 Apps for Enterprise - Latest (x64) (MEC)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'M365 Visio' -Title 'M365 Visio - latest (x86) (Current)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - Latest' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo' -Title 'Foo - Latestware' | Should -BeFalse
    }

    It 'accepts Windows Server Hosting after a dash only when the last CMName word continues as a version before it' {
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 10' -Title 'Microsoft .NET 10.0.12 - Windows Server Hosting' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - windows server hosting (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting 8.0.31.26421' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - 8.0.31.26421' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Desktop Runtime' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 - Windows Server Hosting Tools' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2.1 - Pro' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8 - Windows Server Hosting' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft .NET 8' -Title 'Microsoft .NET 8.0.31 (x64) - Windows Server Hosting' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Foo 2' -Title 'Foo 2 - Pro' | Should -BeFalse
    }

    It 'finds vendor titles with the version in the middle or the architecture glued on' {
        Test-MecmApplicationTitle -CMName 'PowerShell 7' -Title 'PowerShell 7-x64' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'PowerShell 7' -Title 'PowerShell 7.5.3' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'PowerShell 7' -Title 'PowerShell 7-preview' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft ODBC Driver 18 for SQL Server' -Title 'Microsoft ODBC Driver 18.5.1.1 for SQL Server' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft ODBC Driver 18 for SQL Server' -Title 'Microsoft ODBC Driver 18 for SQL Server 18.5.1.1' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft ODBC Driver 18 for SQL Server' -Title 'Microsoft ODBC Driver 17 for SQL Server' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft ODBC Driver 18 for SQL Server' -Title 'Microsoft ODBC Driver 18 for SQL Server Tools' | Should -BeFalse
    }
    It 'rejects a title whose installer method differs from the CMName method' {
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'Microsoft OpenJDK 17 (MSI)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (MSI)' -Title 'Microsoft OpenJDK 17 (EXE)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'Microsoft OpenJDK 17 (MSI) (EXE)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (MSI)' -Title 'Microsoft OpenJDK 17 (EXE) 17.0.12 (MSI)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'Microsoft OpenJDK 17 (EXE, per user)' | Should -BeFalse
    }

    It 'rejects a title whose architecture differs from the CMName architecture' {
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (x64)' -Title 'Amazon Corretto 11 (x86)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (x86)' -Title 'Amazon Corretto 11 (x64)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (x64)' -Title 'Amazon Corretto 11 (x86) (x64)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (x64)' -Title 'Amazon Corretto 11.0.25 x86' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Citrix Workspace LTSR x86' -Title 'Citrix Workspace LTSR ARM64 2402' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Citrix Workspace LTSR ARM64' -Title 'Citrix Workspace LTSR x86 2402' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Citrix Workspace LTSR ARM64' -Title 'Citrix Workspace LTSR 2402 (x86) ARM64' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft Visual C++ v14 Redistributable (x64)' -Title 'Microsoft Visual C++ v14 Redistributable (x86+x64) - 14.44' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft Visual C++ v14 Redistributable (x86+x64)' -Title 'Microsoft Visual C++ v14 Redistributable (x64) - 14.44' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x64)' -Title 'Eclipse Temurin JDK 11 (32-bit)' | Should -BeFalse
    }

    It 'accepts the same qualifier, a qualifier class absent from CMName, and a title without the qualifier class' {
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'Microsoft OpenJDK 17 (EXE) 17.0.12' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE, per user)' -Title 'Microsoft OpenJDK 17 (EXE, per user) 17.0.12' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (X64)' -Title 'amazon corretto 11 (x64) 11.0.25' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Amazon Corretto 11 (x64)' -Title 'Amazon Corretto 11 (x64) (MSI)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Foo (x64)' -Title 'Foo 1.2' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE)' -Title 'Microsoft OpenJDK 17 17.0.12' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'M365 Apps for Enterprise' -Title 'M365 Apps for Enterprise (x64) (MEC)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'M365 Apps for Enterprise' -Title 'M365 Apps for Enterprise 16.0.17928.20156 (x86)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName '7-Zip' -Title '7-Zip (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Firefox' -Title 'Firefox (en-US)' | Should -BeTrue
    }

    It 'accepts an architecture alias for the CMName architecture in either direction' {
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x64)' -Title 'Eclipse Temurin JDK 11 (64-bit)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (64-bit)' -Title 'Eclipse Temurin JDK 11 (x64)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x64)' -Title 'Eclipse Temurin JDK 11 (amd64) 11.0.25' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (amd64)' -Title 'Eclipse Temurin JDK 11 (64-bit)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x86)' -Title 'Eclipse Temurin JDK 11 (32-bit)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (32-bit)' -Title 'Eclipse Temurin JDK 11 (x86)' | Should -BeTrue
        Test-MecmApplicationTitle -CMName 'Microsoft Visual C++ v14 Redistributable (x86+x64)' -Title 'Microsoft Visual C++ v14 Redistributable (32-bit+64-bit) - 14.44' | Should -BeTrue
    }

    It 'rejects a different architecture or installer method written as an alias' {
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x64)' -Title 'Eclipse Temurin JDK 11 (x86)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (64-bit)' -Title 'Eclipse Temurin JDK 11 (32-bit)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (32-bit)' -Title 'Eclipse Temurin JDK 11 (amd64)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Eclipse Temurin JDK 11 (x86)' -Title 'Eclipse Temurin JDK 11 (64-bit)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (exe)' -Title 'Microsoft OpenJDK 17 (MSI)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (MSI)' -Title 'Microsoft OpenJDK 17 (exe)' | Should -BeFalse
        Test-MecmApplicationTitle -CMName 'Microsoft OpenJDK 17 (EXE) (x64)' -Title 'Microsoft OpenJDK 17 (EXE) (32-bit)' | Should -BeFalse
    }

    It 'finds the created title of every packager whose CMName carries an installer method or architecture' {
        $qualified = @($script:Audit | Where-Object { $_.Created -and $_.CMName -match '(?i)(?<![a-z0-9])(exe|msi|x64|x86|arm64|amd64|32-bit|64-bit)(?![a-z0-9])' })
        $qualified.Count | Should -BeGreaterThan 30
        $bad = foreach ($row in $qualified) {
            $hit = $false
            foreach ($title in (Get-NameSamples -Created $row.Created -CMName $row.CMName)) {
                if (Test-MecmApplicationTitle -CMName $row.CMName -Title $title) { $hit = $true; break }
            }
            if (-not $hit) { '{0}: CMName=''{1}'' created=''{2}''' -f $row.Script, $row.CMName, $row.Created }
        }
        ($bad -join [Environment]::NewLine) | Should -BeNullOrEmpty
    }

    It 'searches ConfigMgr with a pattern that omits CMName qualifier words' {
        Get-MecmApplicationNamePattern -CMName 'Amazon Corretto 11 (x64)' | Should -Be 'Amazon*Corretto*11*'
        Get-MecmApplicationNamePattern -CMName 'Citrix Workspace LTSR ARM64' | Should -Be 'Citrix*Workspace*LTSR*'
        Get-MecmApplicationNamePattern -CMName 'Microsoft OpenJDK 17 (EXE, per user)' | Should -Be 'Microsoft*OpenJDK*17*(EXE, per user)*'
        Get-MecmApplicationNamePattern -CMName 'Mozilla Thunderbird (x64 en-US)' | Should -Be 'Mozilla*Thunderbird*(x64 en-US)*'
        Get-MecmApplicationNamePattern -CMName 'M365 Apps for Enterprise' | Should -Be 'M365*Apps*for*Enterprise*'
    }

    It 'names RStudio so that the lookup finds it' {
        $rows = @($script:Audit | Where-Object { $_.Script -eq 'package-rstudio.ps1' })
        $rows | Should -Not -BeNullOrEmpty
        @($rows | Where-Object { $_.Found -ne $true }) | Should -BeNullOrEmpty
    }
}

Describe 'ConfigMgr name lookup prefix safety' {
    It 'never lets one CMName match another CMName through the titled-name wildcard' {
        $names = @(Get-ChildItem "$PSScriptRoot\..\Packagers" -Filter 'package-*.ps1' | ForEach-Object {
            $line = Select-String -Path $_.FullName -Pattern '^CMName:\s*(.+?)\s*$' | Select-Object -First 1
            if ($line) { $line.Matches[0].Groups[1].Value }
        } | Sort-Object -Unique)
        $collisions = foreach ($a in $names) { foreach ($b in $names) { if ($b -ne $a -and $b.StartsWith($a + ' - ', [StringComparison]::OrdinalIgnoreCase)) { "'$a' matches '$b'" } } }
        ($collisions -join [Environment]::NewLine) | Should -BeNullOrEmpty
    }

    It 'never lets one packager''s lookup find another packager''s application' {
        # Packagers that share a CMName are variants of one product by design.
        $rows = @($script:Audit | Where-Object { $_.Created -and $null -ne $_.Found })
        $collisions = foreach ($owner in @($rows | Select-Object Script, CMName -Unique)) {
            $prefix = ($owner.CMName -split '\*')[0]
            foreach ($other in @($rows | Where-Object { $_.Script -ne $owner.Script -and $_.CMName -ne $owner.CMName -and $_.Created.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) })) {
                if (Test-LookupFindsName -CMName $owner.CMName -Created $other.Created) { "'{0}' ({1}) finds '{2}' ({3})" -f $owner.CMName, $owner.Script, $other.Created, $other.Script }
            }
        }
        ($collisions -join [Environment]::NewLine) | Should -BeNullOrEmpty
    }}
