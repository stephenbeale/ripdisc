#Requires -Version 5.1
<#
.SYNOPSIS
    Logic tests for the MakeMKV progress display helpers (--progress=-same parsing, duration
    formatting and ETA).

.DESCRIPTION
    Runs against the real function bodies lifted out of rip-disc.ps1 at run time via the
    PowerShell AST parser, so the tests cannot drift from the shipped code without failing.

.EXAMPLE
    .\tests\Test-MakeMkvProgress.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$ripDiscPath = Join-Path $repoRoot 'rip-disc.ps1'

if (-not (Test-Path $ripDiscPath)) { throw "Cannot find $ripDiscPath - run this from inside the repo." }

function Import-FunctionFromScript {
    param([string]$ScriptPath, [string]$FunctionName)

    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) {
        throw "$ScriptPath has $($parseErrors.Count) parse error(s); fix those before testing."
    }

    $fn = $ast.FindAll({
        param($node)
        $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $FunctionName
    }, $true) | Select-Object -First 1

    if (-not $fn) { throw "Function '$FunctionName' not found in $ScriptPath" }
    return $fn.Extent.Text
}

foreach ($fnName in 'ConvertFrom-MakeMkvProgressLine', 'Format-RipDuration', 'Get-RipEta', 'Format-RipEtaText') {
    . ([scriptblock]::Create((Import-FunctionFromScript -ScriptPath $ripDiscPath -FunctionName $fnName)))
}

$script:Passed = 0
$script:Failed = 0

function Assert-Equal {
    param($Expected, $Actual, [string]$Because)

    if ($Expected -ceq $Actual) {
        $script:Passed++
        Write-Host "  PASS  $Because" -ForegroundColor Green
    } else {
        $script:Failed++
        Write-Host "  FAIL  $Because" -ForegroundColor Red
        Write-Host "        expected: [$Expected]" -ForegroundColor Red
        Write-Host "        actual:   [$Actual]" -ForegroundColor Red
    }
}

function Assert-True {
    param([bool]$Condition, [string]$Because)
    Assert-Equal $true $Condition $Because
}

Write-Host "`nConvertFrom-MakeMkvProgressLine" -ForegroundColor Cyan

$p = ConvertFrom-MakeMkvProgressLine -Line "Current progress - 42%  , Total progress - 17% "
Assert-Equal 42 $p.Current "parses the current-title percentage"
Assert-Equal 17 $p.Total "parses the total percentage"
$p = ConvertFrom-MakeMkvProgressLine -Line "Current progress - 100%, Total progress - 100%"
Assert-Equal 100 $p.Total "tolerates tighter spacing and 100%"
Assert-Equal $null (ConvertFrom-MakeMkvProgressLine -Line "Current operation: Saving to MKV file") "returns null for an operation line"
Assert-Equal $null (ConvertFrom-MakeMkvProgressLine -Line "Title #1 was added (7 cell(s), 0:28:27)") "returns null for ordinary MakeMKV output"
Assert-Equal $null (ConvertFrom-MakeMkvProgressLine -Line "Error 'Scsi error' occurred while reading 'X' at offset '123'") "returns null for an error line"

Write-Host "`nFormat-RipDuration" -ForegroundColor Cyan

Assert-Equal "<1m" (Format-RipDuration ([TimeSpan]::FromSeconds(45))) "under a minute, no seconds"
Assert-Equal "12m" (Format-RipDuration ([TimeSpan]::FromSeconds(723))) "minutes only, no seconds"
Assert-Equal "1h 05m" (Format-RipDuration ([TimeSpan]::FromMinutes(65))) "hours with zero-padded minutes"
Assert-Equal "<1m" (Format-RipDuration ([TimeSpan]::Zero)) "zero duration"

Write-Host "`nGet-RipEta" -ForegroundColor Cyan

Assert-Equal $null (Get-RipEta -Elapsed ([TimeSpan]::FromMinutes(1)) -TotalPercent 0) "no ETA at 0% (would divide by zero)"
Assert-Equal $null (Get-RipEta -Elapsed ([TimeSpan]::FromMinutes(30)) -TotalPercent 100) "no ETA once complete"
Assert-Equal 1800 ([int](Get-RipEta -Elapsed ([TimeSpan]::FromMinutes(10)) -TotalPercent 25).TotalSeconds) "10 min for 25% leaves 30 min"
Assert-Equal 600 ([int](Get-RipEta -Elapsed ([TimeSpan]::FromMinutes(10)) -TotalPercent 50).TotalSeconds) "10 min for 50% leaves 10 min"

Write-Host "`nFormat-RipEtaText (24-hour clock, no seconds)" -ForegroundColor Cyan

$now = [datetime]'2026-12-01 13:57:40'
Assert-Equal "~35m | will finish at about 14:32" (Format-RipEtaText -Remaining ([TimeSpan]::FromMinutes(35)) -Now $now) "clock time plus minutes left"
Assert-Equal "~1h 05m | will finish at about 15:02" (Format-RipEtaText -Remaining ([TimeSpan]::FromMinutes(65)) -Now $now) "over an hour reads as h/m"
Assert-Equal "<1m | will finish at about 13:58" (Format-RipEtaText -Remaining ([TimeSpan]::FromSeconds(20)) -Now $now) "under a minute left"
Assert-Equal "~5m | will finish at about 14:02" (Format-RipEtaText -Remaining ([TimeSpan]::FromSeconds(270)) -Now $now) "part minutes round up"
Assert-Equal "~40m | will finish at about 00:15 tomorrow" (Format-RipEtaText -Remaining ([TimeSpan]::FromMinutes(40)) -Now ([datetime]'2026-12-01 23:35:00')) "finish after midnight says tomorrow"
Assert-Equal "~6h 02m | will finish at about 19:59" (Format-RipEtaText -Remaining ([TimeSpan]::FromMinutes(362)) -Now $now) "24-hour clock, not 8 PM"
Assert-True ((Format-RipEtaText -Remaining ([TimeSpan]::FromMinutes(35)) -Now $now) -notmatch '\d:\d\d:\d\d') "no seconds in the clock time"

Write-Host "`nETA once per 10% block" -ForegroundColor Cyan
$loopText = Get-Content $ripDiscPath -Raw
Assert-True ($loopText -match '(?s)if \(\$newBlock\) \{\s*\$eta = Get-RipEta') "ETA is worked out only when a new 10% block starts"
Assert-True ($loopText -notmatch 'ETA \$etaText') "bar no longer recomputes the ETA on every progress line"
Assert-True ($loopText -match '\| Left \$ripEtaText') "bar shows the held ETA text"

Write-Host "`nWatchdog regression guard" -ForegroundColor Cyan

$ripDiscText = Get-Content $ripDiscPath -Raw
Assert-True ($ripDiscText -match '--progress=-same') "MakeMKV is launched with --progress=-same"
Assert-True ($ripDiscText -notmatch 'Saving \d\+ titles\|Current progress') "progress lines no longer mark the rip as started (they also appear during the disc scan)"

Write-Host "`nRip bar hidden before console lines (no ghost bars in Windows Terminal)" -ForegroundColor Cyan
. ([scriptblock]::Create((Import-FunctionFromScript -ScriptPath $ripDiscPath -FunctionName 'Hide-RipProgressBar')))
$script:ProgressCalls = @()
function Write-Progress { param([int]$Id, [string]$Activity, [switch]$Completed) $script:ProgressCalls += "$Id|$Completed" }
$script:RipBarShown = $true
Hide-RipProgressBar
Assert-Equal '1|True' ($script:ProgressCalls -join ',') 'a showing bar is completed (Id 1)'
Assert-Equal $false $script:RipBarShown 'the bar is marked hidden'
Hide-RipProgressBar
Assert-Equal 1 $script:ProgressCalls.Count 'an already hidden bar is left alone'
Remove-Item Function:\Write-Progress

# Every Write-Host inside the MakeMKV read loop must hide the bar first (the line before it,
# or the line before a multi-line Write-Host's first line).
$ripLines = Get-Content -LiteralPath $ripDiscPath
$loopStart = [array]::FindIndex([string[]]$ripLines, [Predicate[string]]{ param($l) $l -match '^while \(\$null -ne \(\$line = \$proc\.StandardOutput\.ReadLine\(\)\)\)' })
$loopEnd = [array]::FindIndex([string[]]$ripLines, [Predicate[string]]{ param($l) $l -match '^try \{ \$proc\.WaitForExit\(\) \}' })
Assert-True ($loopStart -gt 0 -and $loopEnd -gt $loopStart) 'found the MakeMKV read loop'
$unguarded = @()
$writes = 0
$shownAfterUpdate = $false
for ($i = $loopStart; $i -lt $loopEnd; $i++) {
    if ($ripLines[$i] -match 'Write-Progress -Id 1 -Activity \$activity') {
        for ($j = $i; $j -lt $i + 6; $j++) { if ($ripLines[$j] -match '\$script:RipBarShown = \$true') { $shownAfterUpdate = $true } }
    }
    if ($ripLines[$i] -match '^\s*Write-Host\b') {
        $writes++
        $prev = $i - 1
        while ($prev -gt $loopStart -and $ripLines[$prev] -match '^\s*Write-Host\b') { $prev-- }
        if ($ripLines[$prev] -notmatch 'Hide-RipProgressBar') { $unguarded += "line $($i + 1): $($ripLines[$i].Trim())" }
    }
}
Assert-True ($writes -ge 6) "the loop writes console lines ($writes found)"
Assert-Equal '' ($unguarded -join '; ') 'every Write-Host in the loop hides the bar first'
Assert-True $shownAfterUpdate 'drawing the bar marks it shown'

$total = $script:Passed + $script:Failed
Write-Host "`n$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
exit 0
