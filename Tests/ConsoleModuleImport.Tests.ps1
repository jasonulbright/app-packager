#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
<#
.SYNOPSIS
    The ConfigMgr version lookup loads the console module although the module reports a drive that exists already.

.DESCRIPTION
    The console saves one site twice in its recent list (full and short server name). The module then reports
    "A drive with the name '<code>' already exists" while it loads. The lookup runs in a clean runspace with a
    stand-in Import-Module that reports the same error.
#>

BeforeAll {
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot '..\start-apppackager.ps1'), [ref]$null, [ref]$null)
}

Describe 'Get-MecmCurrentVersionByCMName and the console module' {
    It 'goes on to the site connection after the drive error of the module' {
        $node = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-MecmCurrentVersionByCMName' }, $false)
        $bin = Join-Path $TestDrive 'bin'
        New-Item -ItemType Directory -Force -Path (Join-Path $bin 'i386') | Out-Null
        Set-Content -LiteralPath (Join-Path $bin 'ConfigurationManager.psd1') -Encoding Ascii -Value '@{ }'

        $saved = $env:SMS_ADMIN_UI_PATH
        $shell = [powershell]::Create()
        try {
            $env:SMS_ADMIN_UI_PATH = Join-Path $bin 'i386'
            [void]$shell.AddScript({
                    param($Definition)
                    $PSModuleAutoLoadingPreference = 'None'
                    $ErrorActionPreference = 'Stop'
                    # The stand-in answers as the console module does: an error that ends the import only under
                    # -ErrorAction Stop, and then the cmdlets are missing.
                    function Import-Module {
                        [CmdletBinding()] param([Parameter(Position = 0)]$Name, [switch]$Force)
                        Write-Error "A drive with the name 'ZZQ' already exists."
                        function global:Get-CMApplication { }
                    }
                    . ([scriptblock]::Create($Definition))
                    try { Get-MecmCurrentVersionByCMName -SiteCode 'ZZQ' -CMName 'zzq'; 'no error' }
                    catch { $_.Exception.Message }
                }).AddArgument($node.Extent.Text)
            $answer = @($shell.Invoke()) -join ' '
        }
        finally {
            $env:SMS_ADMIN_UI_PATH = $saved
            $shell.Dispose()
        }

        $answer | Should -Match "Failed to connect to ConfigMgr site PSDrive 'ZZQ:'"
    }
}
