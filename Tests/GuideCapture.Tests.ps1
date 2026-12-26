#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.1.0' }
# Parse-only tests of the capture tool: the lab lock, the own folder and task, the cleanup order. Nothing runs.

BeforeAll {
    $script:Root = Split-Path -Parent $PSScriptRoot
    $script:CapturePath = Join-Path $script:Root 'tools\guide-capture\Invoke-GuideCapture.ps1'
    $script:Text = Get-Content -LiteralPath $script:CapturePath -Raw
    $script:Ast = [System.Management.Automation.Language.Parser]::ParseFile($script:CapturePath, [ref]$null, [ref]$null)
    $script:Code = [regex]::Replace($script:Text, '(?s)<#.*?#>', '')
}

Describe 'The capture tool takes the lab lock and keeps to its own folder' {
    It 'parses without an error' {
        $errors = $null
        [void][System.Management.Automation.Language.Parser]::ParseFile($script:CapturePath, [ref]$null, [ref]$errors)
        @($errors) | Should -BeNullOrEmpty
    }

    It 'works in its own folder with its own task name and never in C:\guide\ui' {
        $script:Code | Should -Match "\`$app = 'app-packager'"
        $script:Code | Should -Match '\$root = "C:\\guide\\\$app"'
        $script:Code | Should -Match '\$taskName = "GuideShots-\$app"'
        $script:Code | Should -Not -Match 'C:\\guide\\ui'
        $script:Code | Should -Not -Match 'C:\\guide\\dl'
    }

    It 'never deletes the C:\guide folder' {
        $script:Code | Should -Not -Match "Remove-Item\s+['""]?C:\\guide['""]?(\s|$)"
        $script:Code | Should -Not -Match 'Remove-Item[^\r\n]*\$lockPath[^\r\n]*-Recurse'
    }

    It 'takes the lock with New-Item and an IOException catch' {
        $script:Code | Should -Match 'New-Item -ItemType File -Path \$path -Value \$token -ErrorAction Stop'
        $script:Code | Should -Match 'catch \[System\.IO\.IOException\]'
        $script:Code | Should -Match "\`$lockPath = 'C:\\guide\\capture\.lock'"
    }

    It 'writes the text owner|pid|start' {
        $script:Code | Should -Match "\`$lockToken = '\{0\}\|\{1\}\|\{2\}' -f \`$app, \`$PID, \(Get-Date\)\.ToString\('o'\)"
    }

    It 'sleeps in every retry of the lock loop, so that the loop never spins' {
        $loop = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.WhileStatementAst] }, $true)
        $loop | Should -Not -BeNullOrEmpty
        $loop.Extent.Text | Should -Match 'Start-Sleep -Seconds 15'
        $loop.Extent.Text | Should -Not -Match '\bcontinue\b'
    }

    It 'touches the lock while it polls and removes only its own lock' {
        $script:Code | Should -Match '\.LastWriteTime = Get-Date'
        $script:Code | Should -Match '-eq \$token'
    }

    It 'handles an empty lock file as a lock' {
        # The holder creates the file first and writes its token second. An empty file is a lock, never an error.
        $script:Code | Should -Match '\[string\]\(Get-Content -LiteralPath \$path -Raw'
        $script:Code | Should -Match 'New-Item -ItemType File -Path \$path -Value \$token -ErrorAction Stop'
        $script:Code | Should -Not -Match 'Set-Content -LiteralPath \$path -Value \$token'
    }

    It 'never renames, removes or rewrites the lock of another owner, whatever its age' {
        $loop = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.WhileStatementAst] }, $true)
        $loop.Extent.Text | Should -Not -Match '(Move|Rename|Remove|Set|Clear)-(Item|Content)'
        $script:Code | Should -Not -Match '\.stale\.|staleMinutes'
        $script:Code | Should -Match "\.Trim\(\) -ne \`$token\) \{ throw 'The capture lock is lost\.' \}\s+\`$lock\.LastWriteTime = Get-Date"
        ([regex]::Matches($script:Code, 'LastWriteTime = Get-Date')).Count | Should -Be 1
    }

    It 'opens the session inside the try block' {
        $try = $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $false) | Select-Object -First 1
        $try.Body.Extent.Text | Should -Match 'New-PSSession'
        $script:Code | Should -Not -Match '(?m)^\$session = New-PSSession'
    }

    It 'cleans up in order: stop the task, stop the recorded processes, unregister, delete the folder, release the lock' {
        $try = $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $false) | Select-Object -First 1
        $finally = $try.Finally.Extent.Text
        $order = @('Stop-ScheduledTask', 'stopRecorded', 'Unregister-ScheduledTask', 'Remove-Item $r', 'Remove-Item -LiteralPath $path') | ForEach-Object { $finally.IndexOf($_) }
        $order | Should -Not -Contain -1
        $sorted = @($order | Sort-Object)
        ($order -join ',') | Should -Be ($sorted -join ',')
    }

    It 'stops no task, stops no process and deletes no folder when it never got the lock' {
        $try = $script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $false) | Select-Object -First 1
        $guard = @($try.Finally.FindAll({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -eq '$haveLock' }, $true))
        $guarded = ($guard | ForEach-Object { $_.Extent.Text }) -join "`n"
        foreach ($text in 'Stop-ScheduledTask', 'stopRecorded', 'Unregister-ScheduledTask', 'Remove-Item $r') {
            $guarded.Contains($text) | Should -BeTrue -Because $text
            ([regex]::Matches($try.Finally.Extent.Text, [regex]::Escape($text))).Count | Should -Be ([regex]::Matches($guarded, [regex]::Escape($text))).Count -Because $text
        }
    }

    It 'stops only its own processes after a lost lock, and no task when the new holder is this app' {
        $ast = $script:Ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$stopOwnRun' }, $true)
        $stop = $ast.Right.Expression.ScriptBlock.GetScriptBlock()
        Mock Stop-ScheduledTask { }
        $own = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        $other = Start-Process powershell.exe -ArgumentList '-NoProfile', '-Command', 'Start-Sleep 60' -WindowStyle Hidden -PassThru
        try {
            $lock = Join-Path $TestDrive 'capture.lock'
            $ledger = Join-Path $TestDrive 'run.pids'
            # The ledger holds the process of the new holder. The run knows its own id.
            Set-Content -LiteralPath $ledger -Value ('{0}|{1}' -f $other.Id, $other.StartTime.Ticks)
            Set-Content -LiteralPath $lock -Value 'this-app|1|2026-01-01T00:00:00'
            & $stop @(('{0}|{1}' -f $own.Id, $own.StartTime.Ticks)) $ledger 'GuideShots-this-app' $lock 'this-app'
            $own.WaitForExit(10000) | Should -BeTrue
            $other.HasExited | Should -BeFalse
            Should -Invoke Stop-ScheduledTask -Times 0 -Exactly
            Set-Content -LiteralPath $lock -Value 'another-app|1|2026-01-01T00:00:00'
            & $stop @() (Join-Path $TestDrive 'none.pids') 'GuideShots-this-app' $lock 'this-app'
            Should -Invoke Stop-ScheduledTask -Times 1 -Exactly
            $other.HasExited | Should -BeFalse
        }
        finally { foreach ($p in $own, $other) { if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force } } }
    }

    It 'collects the process ids in the run and checks the lock before the cleanup and before it deletes the folder' {
        $script:Code | Should -Match '\[void\]\$ownIds\.Add\('
        $finally = ($script:Ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.TryStatementAst] }, $false) | Select-Object -First 1).Finally.Extent.Text
        $finally | Should -Match 'if \(\$held -ne \$lock(Text|Token)\) \{ \$haveLock = \$false; \$lockLost = \$true \}'
        $finally | Should -Match 'Invoke-Command \$session \$stopOwnRun'
        ([regex]::Matches($script:Code, "throw 'The capture lock is lost\.'")).Count | Should -Be 2
    }

    It 'types only a content share that does not exist, except in the supersedence proof' {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $script:Root 'tools\guide-capture') -Filter 'steps-*.ps1' | Where-Object Name -ne 'steps-supersedence.ps1')
        $shares = @($files | ForEach-Object { [regex]::Matches((Get-Content -LiteralPath $_.FullName -Raw), "(?:'cm\.fileShare'\) |FileShareRoot = )'([^']*)'") } | ForEach-Object { $_.Groups[1].Value })
        $shares.Count | Should -BeGreaterThan 5
        foreach ($share in $shares) { $share | Should -Match '^\\\\[^\\]+\.invalid\\' }
    }

    It 'filters the copied files by names at the repository root and leaves out .claude' {
        $script:Code | Should -Match "-notin '\.git', '\.claude'"
        $script:Code | Should -Match 'Get-ChildItem -LiteralPath \$repo -Force'
    }

    It 'installs the latest icon pack into the lab copy before every run except the grid icon proof' {
        $script:Code | Should -Match 'install-iconpack\.ps1'
        $script:Code | Should -Match 'if \(-not \$OnlyGridIcons\)'
        $script:Code.IndexOf('install-iconpack.ps1') | Should -BeGreaterThan $script:Code.IndexOf("Get-ChildItem -LiteralPath `$repo -Force")
    }

    It 'the icon pack script checks the SHA-256 of the zip and fails when no icon is extracted' {
        $text = Get-Content -LiteralPath (Join-Path $script:Root 'tools\guide-capture\install-iconpack.ps1') -Raw
        $text | Should -Match 'jasonulbright/app-packager-icons'
        $text | Should -Match 'Get-FileHash'
        $text | Should -Match 'checksum did not match'
        $text | Should -Match 'holds no icon'
    }
}
