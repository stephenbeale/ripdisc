#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for the MakeMKV stall watch in rip-disc.ps1 (Get-RipStallState, Get-RipStallMessage,
    Get-RipFolderBytes) and for the non-blocking read it relies on.

.DESCRIPTION
    The helpers are lifted out of rip-disc.ps1 with the PowerShell parser, so the tests run the
    shipped code. The read loop itself is inline in Step 1; its building block (ReadLineAsync
    plus Wait, the same calls) is checked here against a child process that goes quiet, as
    MakeMKV did on 2026-12-21. A real stalled drive is a manual test.

.EXAMPLE
    .\tests\Test-RipStallWatch.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$ripDiscPath = Join-Path $repoRoot 'rip-disc.ps1'

$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($ripDiscPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) { throw "rip-disc.ps1 has $($parseErrors.Count) parse error(s)" }
foreach ($name in 'Get-RipStallState', 'Get-RipStallMessage', 'Get-RipFolderBytes') {
    $fn = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true) | Select-Object -First 1
    if (-not $fn) { throw "Function '$name' not found in rip-disc.ps1" }
    . ([scriptblock]::Create($fn.Extent.Text))
}

$script:Passed = 0
$script:Failed = 0
function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($Expected -ceq $Actual) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Because`n        expected: [$Expected]`n        actual:   [$Actual]" -ForegroundColor Red }
}

Write-Host "`nGet-RipStallState" -ForegroundColor Cyan
$t0 = Get-Date '2026-12-21 18:00'
Assert-Equal 'ok' (Get-RipStallState -LastActivity $t0 -Now $t0.AddSeconds(299) -StallSeconds 300 -Warned $false) "under 5 minutes is fine"
Assert-Equal 'stalled' (Get-RipStallState -LastActivity $t0 -Now $t0.AddSeconds(300) -StallSeconds 300 -Warned $false) "5 minutes with nothing: warn"
Assert-Equal 'warned' (Get-RipStallState -LastActivity $t0 -Now $t0.AddHours(3) -StallSeconds 300 -Warned $true) "warned once, not again every poll"
Assert-Equal 'ok' (Get-RipStallState -LastActivity $t0 -Now $t0.AddSeconds(10) -StallSeconds 300 -Warned $true) "activity again after a warning: ok (the loop says it is working again)"

Write-Host "`nGet-RipStallMessage" -ForegroundColor Cyan
$before = (Get-RipStallMessage -RipStarted $false -Drive 'D:' -Minutes 5) -join ' '
Assert-Equal $true ($before -match 'checks every drive first') "before copying: says another drive can hold it up"
Assert-Equal $true ($before -match 'Press S') "says how to stop"
$during = (Get-RipStallMessage -RipStarted $true -Drive 'G:' -Minutes 5) -join ' '
Assert-Equal $true ($during -match 'G: has probably stopped answering') "while copying: names this drive"

Write-Host "`nGet-RipFolderBytes" -ForegroundColor Cyan
$dir = Join-Path ([IO.Path]::GetTempPath()) ("ripdisc-stall-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $dir | Out-Null
try {
    Assert-Equal ([long]0) (Get-RipFolderBytes -Folder $dir) "empty folder: 0"
    Assert-Equal ([long]0) (Get-RipFolderBytes -Folder (Join-Path $dir 'missing')) "missing folder: 0, no error"
    [IO.File]::WriteAllBytes((Join-Path $dir 'title_t00.mkv'), (New-Object byte[] 1500))
    [IO.File]::WriteAllBytes((Join-Path $dir 'notes.txt'), (New-Object byte[] 99))
    Assert-Equal ([long]1500) (Get-RipFolderBytes -Folder $dir) "counts MKV bytes only"

    Write-Host "`nNon-blocking read of a process that goes quiet" -ForegroundColor Cyan
    $child = Join-Path $dir 'quiet.cmd'
    Set-Content -LiteralPath $child -Encoding ASCII -Value '@echo first line', '@ping -n 5 127.0.0.1 >nul', '@echo after the quiet'
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo.FileName = $env:ComSpec
    $p.StartInfo.Arguments = "/c `"$child`""
    $p.StartInfo.UseShellExecute = $false
    $p.StartInfo.RedirectStandardOutput = $true
    $p.StartInfo.CreateNoWindow = $true
    $p.Start() | Out-Null
    $task = $p.StandardOutput.ReadLineAsync()
    Assert-Equal $true ($task.Wait(5000)) "first line arrives"
    Assert-Equal 'first line' $task.Result "and reads correctly"
    $task = $p.StandardOutput.ReadLineAsync()
    Assert-Equal $false ($task.Wait(1500)) "while the process is quiet, Wait returns instead of blocking"
    Assert-Equal $true ($task.Wait(10000)) "the pending read still gets the next line"
    Assert-Equal 'after the quiet' $task.Result "nothing lost across the quiet spell"
    $task = $p.StandardOutput.ReadLineAsync()
    Assert-Equal $true ($task.Wait(5000) -and $null -eq $task.Result) "end of output gives null"
    $p.WaitForExit(); $p.Dispose()
} finally {
    Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n$script:Passed passed, $script:Failed failed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
