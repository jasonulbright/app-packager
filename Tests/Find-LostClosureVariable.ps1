# Parses PowerShell files and lists each variable that a nested GetNewClosure block cannot see.
# GetNewClosure copies only the local variables of the scope that calls it. A block that calls it from inside another
# closure block therefore loses each variable that the outer closure captured and the calling block does not assign.
param([Parameter(Mandatory)][string[]]$Path)

$automatic = '_', 'this', 'args', 'null', 'true', 'false', 'PSItem', 'input', 'PSCmdlet', 'MyInvocation', 'PSScriptRoot', 'PSCommandPath', 'sender', 'e_', 'matches', 'error', 'ErrorActionPreference', 'Host', 'PID', 'HOME', 'LASTEXITCODE', '?', 'StackTrace', 'PSBoundParameters', 'ExecutionContext'

function Get-ClosureBlock($ast) {
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member)" -eq 'GetNewClosure' }, $true) | ForEach-Object {
        $e = $_.Expression
        while ($e -is [System.Management.Automation.Language.ParenExpressionAst]) { $e = $e.Pipeline.PipelineElements[0].Expression }
        if ($e -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) { $e }
    }
}

# True when the node belongs to $block itself and to no script block inside it.
function Test-Own($node, $block) {
    $p = $node.Parent
    while ($p -and $p -isnot [System.Management.Automation.Language.ScriptBlockAst]) { $p = $p.Parent }
    [object]::ReferenceEquals($p, $block)
}

function Get-LocalName($scriptBlockAst) {
    $names = @()
    $params = @()
    if ($scriptBlockAst.ParamBlock) { $params = @($scriptBlockAst.ParamBlock.Parameters) }
    $names += $params | ForEach-Object { $_.Name.VariablePath.UserPath }
    foreach ($a in $scriptBlockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
        if (-not (Test-Own $a $scriptBlockAst)) { continue }
        $l = $a.Left
        while ($l -is [System.Management.Automation.Language.ConvertExpressionAst]) { $l = $l.Child }
        if ($l -is [System.Management.Automation.Language.VariableExpressionAst]) { $names += $l.VariablePath.UserPath }
    }
    foreach ($f in $scriptBlockAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.ForEachStatementAst] }, $true)) {
        if (Test-Own $f $scriptBlockAst) { $names += $f.Variable.VariablePath.UserPath }
    }
    $names
}

foreach ($file in $Path) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file, [ref]$tokens, [ref]$errors)
    $closures = @(Get-ClosureBlock $ast)
    foreach ($inner in $closures) {
        # The nearest closure block around this one.
        $p = $inner.Parent; $outer = $null
        while ($p) {
            if ($p -is [System.Management.Automation.Language.ScriptBlockExpressionAst] -and ($closures | Where-Object { [object]::ReferenceEquals($_, $p) })) { $outer = $p; break }
            $p = $p.Parent
        }
        if (-not $outer) { continue }
        # Locals of every block from the one that calls GetNewClosure: only that scope is copied.
        $caller = $inner.Parent
        while ($caller -isnot [System.Management.Automation.Language.ScriptBlockAst]) { $caller = $caller.Parent }
        $known = @(Get-LocalName $caller) + @(Get-LocalName $inner.ScriptBlock)
        $used = $inner.ScriptBlock.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] }, $true)
        $lost = $used | Where-Object {
            $v = $_.VariablePath
            -not $v.IsGlobal -and -not $v.IsScript -and -not $v.DriveName -and ($v.UserPath -notin $known) -and ($v.UserPath -notin $automatic) -and (Test-Own $_ $inner.ScriptBlock)
        } | ForEach-Object { $_.VariablePath.UserPath } | Sort-Object -Unique
        if ($lost) { [pscustomobject]@{ File = $file; Line = $inner.Extent.StartLineNumber; Lost = $lost -join ', ' } }
    }
}
