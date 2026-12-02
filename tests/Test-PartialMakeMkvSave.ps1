#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for the "MakeMKV saved only some of the titles" check after Step 1.

.DESCRIPTION
    The reading and the prompt live in Load-Config.ps1. The Step 1 block in rip-disc.ps1 is
    lifted out of the real script and run against a temp folder with stubs, so the hook itself
    is tested and not just its helpers.

.EXAMPLE
    .\tests\Test-PartialMakeMkvSave.ps1
#>
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $repoRoot 'Load-Config.ps1')

$script:Passed = 0
$script:Failed = 0
function Assert-Equal {
    param($Expected, $Actual, [string]$What)
    if ("$Expected" -ceq "$Actual") { $script:Passed++; Write-Host "  PASS $What" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL $What`n       expected: $Expected`n       actual:   $Actual" -ForegroundColor Red }
}
function New-Answers {
    param([object[]]$Values)
    $q = New-Object System.Collections.Queue
    foreach ($v in $Values) { $q.Enqueue($v) }
    return { param($p) if ($q.Count) { $q.Dequeue() } else { $null } }.GetNewClosure()
}

$partial = @(
    'Saving 6 titles into directory C:\Video\Extras\Season2\Disc1'
    'Failed to save title 2 to file C:\Video\Extras\Season2\Disc1\title_t02.mkv'
    'Failed to save title 4 to file title_t04.mkv'
    'Failed to save title 5 to file title_t05.mkv'
    '3 titles saved, 3 failed'
    'Copy complete. 3 titles saved, 3 failed.'
) -join "`n"
$clean = "Saving 2 titles into directory C:\Video\X`nCopy complete. 2 titles saved."

Write-Host "`nReading MakeMKV's output" -ForegroundColor Cyan
$s = Get-MakeMkvSaveSummary -OutputText $partial
Assert-Equal 3 $s.Saved 'saved count'
Assert-Equal 3 $s.Failed 'failed count'
Assert-Equal 'title_t02.mkv,title_t04.mkv,title_t05.mkv' ($s.FailedFiles -join ',') 'failed file names, full path or bare'
Assert-Equal 'MakeMKV saved only 3 of 6 titles - not saved: title_t02.mkv, title_t04.mkv, title_t05.mkv' (Get-PartialRipWarning $s) 'warning text'
Assert-Equal '' (Get-PartialRipWarning (Get-MakeMkvSaveSummary -OutputText $clean)) 'a clean rip gives no warning'
Assert-Equal '' (Get-PartialRipWarning (Get-MakeMkvSaveSummary -OutputText '2 titles saved, 0 failed')) '0 failed gives no warning'
Assert-Equal '' (Get-PartialRipWarning (Get-MakeMkvSaveSummary -OutputText '')) 'no output gives no warning'

Write-Host "`nKilled at a bad sector (no summary line)" -ForegroundColor Cyan
$k = Get-MakeMkvSaveSummary -OutputText 'Saving 6 titles into directory X' -Killed -FileNames 'a.mkv', 'b.mkv'
Assert-Equal 'MakeMKV saved only 2 of 6 titles - b.mkv is probably cut short' (Get-PartialRipWarning $k) 'missing titles and the cut-short one'
$k = Get-MakeMkvSaveSummary -OutputText 'Saving 1 titles into directory X' -Killed -FileNames 'a.mkv'
Assert-Equal 'MakeMKV was stopped at a bad sector - a.mkv is probably cut short' (Get-PartialRipWarning $k) 'killed on the last title still warns'

Write-Host "`nPrompt" -ForegroundColor Cyan
Assert-Equal 'carry' (Read-PartialRipChoice -Summary $s -ReadInput (New-Answers 'c') 6>$null) 'C carries on'
Assert-Equal 'stop' (Read-PartialRipChoice -Summary $s -ReadInput (New-Answers 'S') 6>$null) 'S stops'
Assert-Equal 'stop' (Read-PartialRipChoice -Summary $s -ReadInput (New-Answers '', 'x', 's') 6>$null) 'Enter and other keys ask again'
Assert-Equal 'carry' (Read-PartialRipChoice -Summary $s -ReadInput { param($p) $null } 6>$null) 'end of input carries on'

Write-Host "`nThe Step 1 block in rip-disc.ps1" -ForegroundColor Cyan
$src = [System.IO.File]::ReadAllText((Join-Path $repoRoot 'rip-disc.ps1'))
$from = $src.IndexOf('$newMkvNames = @(')
if ($from -lt 0) { throw 'Step 1 block not found in rip-disc.ps1' }
$to = $src.IndexOf('Complete-CurrentStep', $from)
$block = [scriptblock]::Create($src.Substring($from, $to - $from))

function Write-Log { param($m) $script:Log += "$m`n" }
function Stop-WithError { param($Step, $Message) throw "STOPPED: $Message" }
function Read-Host { param($Prompt) $script:Asked++; return $script:Answer }
$temp = Join-Path ([System.IO.Path]::GetTempPath()) "ripdisc-partial-$([guid]::NewGuid().ToString('N'))"
function Invoke-Block {
    param([string]$Output, [string[]]$Files, [string]$Choice, [bool]$Killed = $false)
    if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force }
    New-Item -ItemType Directory -Path $temp | Out-Null
    $Files | ForEach-Object { Set-Content -LiteralPath (Join-Path $temp $_) -Value 'x' }
    $script:Log = ''; $script:Asked = 0; $script:Answer = $Choice
    $makemkvOutputDir = $temp; $makemkvOutputText = $Output; $wasKilledForStuck = $Killed
    $mkvFilesBeforeAttempt = @(); $NoSound = $true; $Series = $true; $windowTitle = 'test'
    $rippedFiles = Get-ChildItem -Path $temp -Filter '*.mkv'
    $result = 'carried on'
    try { . $block 6>$null } catch { $result = "$_" }
    return [pscustomobject]@{ Result = $result; Files = (@($rippedFiles | ForEach-Object { $_.Name }) -join ',') }
}
try {
    $r = Invoke-Block $clean @('a.mkv', 'b.mkv') 'S'
    Assert-Equal 'carried on' $r.Result 'clean rip goes straight on'
    Assert-Equal 0 $script:Asked 'clean rip asks nothing'

    $r = Invoke-Block $partial @('title_t00.mkv', 'title_t01.mkv', 'title_t03.mkv', 'title_t04.mkv') 'C'
    Assert-Equal 'carried on' $r.Result 'C carries on'
    Assert-Equal 1 $script:Asked 'asked once'
    Assert-Equal 'title_t00.mkv,title_t01.mkv,title_t03.mkv' $r.Files 'part-written title is not encoded'
    Assert-Equal True (Test-Path -LiteralPath (Join-Path $temp 'title_t04.mkv.failed')) 'part-written title kept as .failed'
    Assert-Equal True ($script:Log -match 'WARNING: MakeMKV saved only 3 of 6 titles') 'warning logged'

    $r = Invoke-Block $partial @('title_t00.mkv', 'title_t01.mkv', 'title_t03.mkv') 'S'
    Assert-Equal True ($r.Result -match '^STOPPED: MakeMKV saved only 3 of 6') 'S stops before encoding'
    Assert-Equal 3 @(Get-ChildItem -LiteralPath $temp -Filter '*.mkv').Count 'S keeps the saved MKVs'

    $r = Invoke-Block $partial @('title_t04.mkv') 'C'
    Assert-Equal True ($r.Result -match 'Nothing usable') 'only a part-written file: stops'
    Assert-Equal 0 $script:Asked 'and does not ask'

    $r = Invoke-Block 'Saving 6 titles into directory X' @('a.mkv') 'C' $true
    Assert-Equal 1 $script:Asked 'watchdog kill asks'
    Assert-Equal 'a.mkv' $r.Files 'watchdog kill keeps the cut-short file'
} finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}

$total = $script:Passed + $script:Failed
Write-Host "`n$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
exit 0
