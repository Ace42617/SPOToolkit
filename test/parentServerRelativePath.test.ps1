# Locks Get-ParentServerRelativePath and the FileRef parent walk.
# A missing file used to walk up to "/sites" or "/Shared Documents" and then
# call the parent helper forever, because that helper returned the same path.
$ErrorActionPreference = 'Stop'

$scriptPath = Join-Path $PSScriptRoot '..' 'scripts' 'Invoke-PermissionsMatrixRemediation.ps1'
$scriptPath = (Resolve-Path -LiteralPath $scriptPath).Path

$parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$null, [ref]$parseErrors)
if ($parseErrors -and @($parseErrors).Count -gt 0) {
    throw "Failed to parse remediation script: $($parseErrors[0])"
}

$wanted = @(
    'Get-ServerRelativePath',
    'Normalize-ServerRelativePath',
    'Get-ParentServerRelativePath',
    'Get-ListItemContextFromPath-ByFileRef'
)
$funcs = $ast.FindAll({
    param($node)
    $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and
        $wanted -contains $node.Name
}, $true)
foreach ($name in $wanted) {
    if (-not ($funcs | Where-Object { $_.Name -eq $name })) {
        throw "Missing function $name"
    }
}
foreach ($func in $funcs) {
    Invoke-Expression $func.Extent.Text
}

$failures = [System.Collections.Generic.List[string]]::new()
function Assert-Equal([string] $Name, $Actual, $Expected) {
    if ([string]$Actual -ne [string]$Expected) {
        $script:failures.Add("${Name}: expected [$Expected] but got [$Actual]")
    }
}

Assert-Equal 'library parent' (Get-ParentServerRelativePath '/sites/contoso/Shared Documents/a.docx') '/sites/contoso/Shared Documents'
Assert-Equal 'absolute url parent' (Get-ParentServerRelativePath 'https://contoso.sharepoint.com/sites/team/lib/a.docx') '/sites/team/lib'
Assert-Equal 'root managed path' (Get-ParentServerRelativePath '/sites') ''
Assert-Equal 'root library' (Get-ParentServerRelativePath '/Shared Documents') ''
Assert-Equal 'site collection root' (Get-ParentServerRelativePath '/') ''
Assert-Equal 'empty' (Get-ParentServerRelativePath '') ''
Assert-Equal 'trailing slash' (Get-ParentServerRelativePath '/sites/contoso/lib/') '/sites/contoso'

function Assert-WalkEnds([string] $Start) {
    $current = $Start
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $steps = 0
    while ($current -and $current.Length -gt 1) {
        if (-not $seen.Add($current)) {
            $script:failures.Add("walk repeated [$current] from [$Start]")
            return
        }
        $current = Get-ParentServerRelativePath $current
        $steps++
        if ($steps -gt 16) {
            $script:failures.Add("walk did not finish from [$Start] (still [$current])")
            return
        }
    }
    if ($steps -lt 1) {
        $script:failures.Add("walk from [$Start] took no steps")
    }
}

Assert-WalkEnds '/sites/contoso/Shared Documents/missing.docx'
Assert-WalkEnds '/Shared Documents/missing.docx'
Assert-WalkEnds '/teams/hr/Policies/old.pdf'

# Deleted file: every ancestor resolves as a list, but the item id is 0.
# Before the fix this called SharePoint forever at the root segment.
function Resolve-PnPListFromPath {
    param([string] $ListPathOrTitle)
    return [pscustomobject]@{ Title = 'Docs'; Id = [guid]'11111111-1111-1111-1111-111111111111' }
}
function Resolve-ListItemId {
    param([string] $ListTitle, [string] $ServerRelativePath)
    return 0
}

foreach ($missing in @(
    '/sites/contoso/Shared Documents/missing.docx',
    '/Shared Documents/missing.docx'
)) {
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $threw = $false
    $message = ''
    try {
        Get-ListItemContextFromPath-ByFileRef -ServerRelativePath $missing | Out-Null
    }
    catch {
        $threw = $true
        $message = [string]$_.Exception.Message
    }
    $sw.Stop()
    if (-not $threw) {
        $failures.Add("ByFileRef returned for missing path $missing")
    }
    elseif ($message -notlike 'Could not resolve list item by FileRef*') {
        $failures.Add("ByFileRef for $missing threw unexpected message: $message")
    }
    elseif ($sw.Elapsed.TotalSeconds -gt 5) {
        $failures.Add("ByFileRef for $missing took $($sw.Elapsed.TotalSeconds)s")
    }
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Host "FAIL: $_" -ForegroundColor Red }
    exit 1
}

Write-Host 'parentServerRelativePath tests passed'
exit 0
