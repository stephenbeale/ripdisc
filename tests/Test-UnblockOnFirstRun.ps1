#Requires -Version 5.1
<#
.SYNOPSIS
    Logic tests for the first-run Unblock-File step in setup.ps1 and Start.bat.

.DESCRIPTION
    A GitHub ZIP download tags every extracted file with Windows' "Mark of the Web",
    which makes PowerShell refuse to load a .ps1/.psm1 later ("... is not digitally
    signed. You cannot run this script on the current system.") under the common
    RemoteSigned policy. setup.ps1 and Start.bat both clear this on first run.

    Extracts the real setup.ps1 Unblock-File block and runs it against a temp
    directory (never the repo itself) so the test exercises the shipped logic
    rather than a reimplementation of it. Also checks Start.bat and README.md
    reference Unblock-File, as a tripwire against the three drifting apart.

    No disc, no MakeMKV and no HandBrake are needed.

.EXAMPLE
    .\tests\Test-UnblockOnFirstRun.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$setupPath = Join-Path $repoRoot 'setup.ps1'
$startBatPath = Join-Path $repoRoot 'Start.bat'
$readmePath = Join-Path $repoRoot 'README.md'

foreach ($p in @($setupPath, $startBatPath, $readmePath)) {
    if (-not (Test-Path $p)) { throw "Cannot find $p - run this from inside the repo." }
}

# ---------- tiny assertion harness ----------

$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        $script:Passed++
    } else {
        $script:Failed++
        Write-Host "FAIL: $Message" -ForegroundColor Red
    }
}

function Assert-Equal {
    param($Actual, $Expected, [string]$Message)
    if ($Actual -eq $Expected) {
        $script:Passed++
    } else {
        $script:Failed++
        Write-Host "FAIL: $Message" -ForegroundColor Red
        Write-Host "  expected: '$Expected'" -ForegroundColor Red
        Write-Host "  actual:   '$Actual'" -ForegroundColor Red
    }
}

# ---------- extract the real setup.ps1 block via the PowerShell parser ----------

function Get-UnblockTryStatement {
    param([string]$ScriptPath)

    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) {
        throw "$ScriptPath has $($parseErrors.Count) parse error(s); fix those before testing."
    }

    $tryStatement = $ast.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.TryStatementAst] -and
            $node.Extent.Text -match 'Unblock-File'
    }, $true) | Select-Object -First 1

    if (-not $tryStatement) { throw "Could not find the Unblock-File try/catch block in $ScriptPath" }
    return $tryStatement.Extent.Text
}

$unblockBlock = Get-UnblockTryStatement -ScriptPath $setupPath

# ---------- setup.ps1: the block exists, is non-fatal, and targets the right files ----------

Write-Host "`nsetup.ps1 Unblock-File block" -ForegroundColor Cyan

Assert-True ($unblockBlock -match 'Get-ChildItem') "block uses Get-ChildItem to enumerate files"
Assert-True ($unblockBlock -match '\*\.ps1') "block includes *.ps1"
Assert-True ($unblockBlock -match '\*\.psm1') "block includes *.psm1"
Assert-True ($unblockBlock -match '(?s)^try\s*\{.*\}\s*catch\s*\{') "block is wrapped in try/catch (non-fatal if Unblock-File errors or isn't supported)"

# Run the extracted block for real, against a throwaway temp directory - never the
# repo itself. $PSScriptRoot inside the extracted text must resolve to that temp dir.
$tempDir = Join-Path ([System.IO.Path]::GetTempPath()) ("ripdisc-unblock-test-" + [guid]::NewGuid())
New-Item -ItemType Directory -Path $tempDir | Out-Null
New-Item -ItemType Directory -Path (Join-Path $tempDir 'sub') | Out-Null
try {
    'Write-Host hi' | Set-Content (Join-Path $tempDir 'a.ps1')
    'Write-Host hi2' | Set-Content (Join-Path $tempDir 'sub/b.ps1')
    'function f {}' | Set-Content (Join-Path $tempDir 'c.psm1')
    'not a script' | Set-Content (Join-Path $tempDir 'd.txt')

    # $PSScriptRoot is an automatic variable bound to where a scriptblock was
    # DEFINED, not something a caller can override dynamically - a scriptblock
    # rebuilt from extracted text via [scriptblock]::Create() always sees it as
    # empty. Swap in an ordinary variable instead, which normal PowerShell scope
    # inheritance DOES carry into an invoked scriptblock.
    $testableText = $unblockBlock -replace '\$PSScriptRoot', '$tempDirForTest'
    $sb = [scriptblock]::Create($testableText)
    $tempDirForTest = $tempDir
    $threw = $false
    try {
        & $sb
    } catch {
        $threw = $true
        Write-Host "  extracted block raised: $_" -ForegroundColor Red
    }
    Assert-True (-not $threw) "running the real block against a temp dir doesn't halt the caller (platform-unsupported Unblock-File included - this host is Linux)"

    $matched = Get-ChildItem -Path $tempDir -Recurse -Include *.ps1, *.psm1 |
        Select-Object -ExpandProperty Name | Sort-Object
    Assert-Equal ($matched -join ',') 'a.ps1,b.ps1,c.psm1' "the *.ps1/*.psm1 glob matches exactly the 3 script files, not the .txt"
} finally {
    Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue
}

# ---------- Start.bat: unblocks before launching setup.ps1, not after ----------

Write-Host "`nStart.bat" -ForegroundColor Cyan

$batLines = Get-Content $startBatPath
$unblockLineIndex = ($batLines | Select-String 'Unblock-File' | Select-Object -First 1).LineNumber
$setupLineIndex = ($batLines | Select-String 'setup\.ps1' | Select-Object -First 1).LineNumber

Assert-True ($null -ne $unblockLineIndex) "Start.bat calls Unblock-File"
Assert-True ($null -ne $setupLineIndex) "Start.bat launches setup.ps1"
if ($unblockLineIndex -and $setupLineIndex) {
    Assert-True ($unblockLineIndex -lt $setupLineIndex) "the unblock step runs BEFORE setup.ps1 is launched (so setup.ps1 itself is never blocked when run via Start.bat)"
}

$unblockLine = $batLines[$unblockLineIndex - 1]
Assert-True ($unblockLine -match '\*\.ps1' -and $unblockLine -match '\*\.psm1') "Start.bat's unblock command covers both *.ps1 and *.psm1"
Assert-True ($unblockLine -match '-ExecutionPolicy Bypass') "Start.bat's unblock command runs under -ExecutionPolicy Bypass, consistent with how it launches setup.ps1"

# ---------- README.md documents the manual fallback for the "skip setup" path ----------

Write-Host "`nREADME.md" -ForegroundColor Cyan

$readme = Get-Content $readmePath -Raw
Assert-True ($readme -match 'not digitally signed') "README documents the exact PowerShell error text (so it's findable by search)"
Assert-True ($readme -match 'Unblock-File') "README gives the manual Unblock-File fallback for users who skip setup.ps1/Start.bat entirely"

# ---------- summary ----------

Write-Host ""
Write-Host "Passed: $script:Passed" -ForegroundColor Green
if ($script:Failed -gt 0) {
    Write-Host "Failed: $script:Failed" -ForegroundColor Red
    exit 1
} else {
    Write-Host "All tests passed." -ForegroundColor Green
}
