#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for films split across discs (-FilmPart / the "Part N of the film?" question).

.DESCRIPTION
    Trigger: 1900 (1976) Disc 2 (a 2:27:28 title, the second half of the film) was ripped
    as a special-features disc into a separate "1900 (1976) - Disc 2" folder (2026-12-12).
    Covers Test-ShouldAskFilmPart, Read-FilmPartChoice and Rename-FeatureToPartOne
    (Load-Config.ps1, lifted with the AST parser), and checks rip-disc.ps1 asks the
    question before the existing-folder check. Filesystem cases use a temp folder.

.EXAMPLE
    .\tests\Test-FilmPart.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$cfgPath = Join-Path $repoRoot 'Load-Config.ps1'
$ripPath = Join-Path $repoRoot 'rip-disc.ps1'

$ast = [System.Management.Automation.Language.Parser]::ParseFile($cfgPath, [ref]$null, [ref]$null)
foreach ($name in 'Get-FeatureNamePattern', 'Get-ExistingFeatureFile', 'Test-ShouldAskFilmPart', 'Read-FilmPartChoice', 'Rename-FeatureToPartOne') {
    $fn = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true) | Select-Object -First 1
    if (-not $fn) { throw "Function '$name' not found in Load-Config.ps1" }
    . ([scriptblock]::Create($fn.Extent.Text))
}
$minLine = (Select-String -LiteralPath $cfgPath -Pattern '^\$script:FilmPartMinSeconds = ' | Select-Object -First 1).Line
Invoke-Expression $minLine

$script:Passed = 0; $script:Failed = 0
function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ("$Expected" -ceq "$Actual") { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Because`n        expected: [$Expected]`n        actual:   [$Actual]" -ForegroundColor Red }
}
function New-InputQueue {
    param([string[]]$Answers)
    $q = New-Object System.Collections.Queue
    foreach ($a in $Answers) { $q.Enqueue($a) }
    return { param($p) if ($q.Count -gt 0) { $q.Dequeue() } else { $null } }.GetNewClosure()
}

Write-Host "`nTest-ShouldAskFilmPart" -ForegroundColor Cyan
$film = 2 * 3600 + 27 * 60 + 28   # 1900 Disc 2's title
Assert-Equal $true  (Test-ShouldAskFilmPart -Disc 2 -LongestSeconds $film) 'Disc 2 with a 2:27:28 title asks'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 2 -LongestSeconds (20 * 60)) 'Disc 2 with only 20-minute featurettes does not ask'
Assert-Equal $true  (Test-ShouldAskFilmPart -Disc 3 -LongestSeconds (45 * 60)) 'exactly 45 minutes asks (Disc 3 too)'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 1 -LongestSeconds $film) 'Disc 1 never asks'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 2 -LongestSeconds $film -Extras) '-Extras never asks'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 2 -LongestSeconds $film -Series) '-Series never asks'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 2 -LongestSeconds $film -FeaturePart) 'already a part (-FilmPart / -Documentary -Disc) does not ask'
Assert-Equal $false (Test-ShouldAskFilmPart -Disc 2) 'no lengths read (0) does not ask'

Write-Host "`nRead-FilmPartChoice" -ForegroundColor Cyan
Assert-Equal 'part'   (Read-FilmPartChoice -Disc 2 -LongestSeconds $film -Title '1900 (1976)' -ReadInput (New-InputQueue @('p')) 6>$null) 'P = part'
Assert-Equal 'extras' (Read-FilmPartChoice -Disc 2 -LongestSeconds $film -ReadInput (New-InputQueue @('')) 6>$null) 'Enter = special features, as before'
Assert-Equal 'abort'  (Read-FilmPartChoice -Disc 2 -LongestSeconds $film -ReadInput (New-InputQueue @('a')) 6>$null) 'A = abort'
Assert-Equal 'abort'  (Read-FilmPartChoice -Disc 2 -LongestSeconds $film -ReadInput (New-InputQueue @()) 6>$null) 'end of input aborts (never silently rips)'
Assert-Equal 'part'   (Read-FilmPartChoice -Disc 2 -LongestSeconds $film -ReadInput (New-InputQueue @('x', ' P ')) 6>$null) 'a wrong answer asks again'

Write-Host "`nRename-FeatureToPartOne" -ForegroundColor Cyan
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("filmpart-" + [guid]::NewGuid().ToString('N'))
$dir = Join-Path $tmp '1900 (1976)'
New-Item -ItemType Directory -Path $dir -Force | Out-Null
$mk = { param($n) [IO.File]::WriteAllText((Join-Path $dir $n), 'x') }
$names = { @(Get-ChildItem -LiteralPath $dir -File | Sort-Object Name | ForEach-Object Name) -join ',' }
try {
    & $mk '1900 (1976)-Feature.mp4'; & $mk '1900 (1976)-Part 2.mp4'
    Assert-Equal '1900 (1976)-Feature.mp4 -> 1900 (1976)-Part 1.mp4' (Rename-FeatureToPartOne -FolderPath $dir) 'Disc 1 Feature becomes -Part 1'
    Assert-Equal '1900 (1976)-Part 1.mp4,1900 (1976)-Part 2.mp4' (& $names) 'folder holds Part 1 and Part 2 (Jellyfin stacks them)'
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath $dir)" 'a second call does nothing'

    Get-ChildItem -LiteralPath $dir -File | Remove-Item
    & $mk '1900 (1976)-Part 1.mp4'; & $mk '1900 (1976)-Feature.mp4'
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath $dir)" 'an existing Part 1 is never overwritten; the Feature is left'
    Assert-Equal '1900 (1976)-Feature.mp4,1900 (1976)-Part 1.mp4' (& $names) '... both files untouched'

    Get-ChildItem -LiteralPath $dir -File | Remove-Item
    & $mk '1900 (1976)-Feature-BluRay.mkv'
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath $dir)" 'a DVD Part 2 leaves the Blu-ray version alone'
    Assert-Equal '1900 (1976)-Feature-BluRay.mkv -> 1900 (1976)-Part 1.mkv' (Rename-FeatureToPartOne -FolderPath $dir -Bluray) 'a Blu-ray Part 2 renames the Blu-ray Feature, keeping .mkv'

    Get-ChildItem -LiteralPath $dir -File | Remove-Item
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath $dir)" 'no Feature: nothing to do'
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath (Join-Path $tmp 'missing'))" 'missing folder: nothing to do'

    # Brackets in the folder name must not act as wildcards
    $dir = Join-Path $tmp 'Film [Restored]'
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    & $mk 'Film [Restored]-Feature.mp4'
    Assert-Equal 'Film [Restored]-Feature.mp4 -> Film [Restored]-Part 1.mp4' (Rename-FeatureToPartOne -FolderPath $dir) 'brackets in names are handled literally'
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`nrip-disc.ps1 wiring" -ForegroundColor Cyan
$src = Get-Content -Raw -LiteralPath $ripPath
$ask = $src.IndexOf('$partChoice = Read-FilmPartChoice')
$cmp = $src.IndexOf('Show-DiscFolderComparison -Comparison $comparison')
$clash = $src.IndexOf('# ========== NEVER RIP A FILM INTO ANOTHER FILM')
Assert-Equal $true ($ask -gt 0 -and $ask -lt $cmp) 'the Part question comes before the existing-folder table (no [E] edition detour)'
Assert-Equal $true ($ask -lt $clash) '... and before the folder clash check, which then looks for -Part N'
Assert-Equal $true ($src.Contains("`$script:LaunchParams['FilmPart'] = `$true")) 'answering P survives an [E] Edit restart'
Assert-Equal $true ($src.Contains('elseif ($script:FeaturePart) { "Part $Disc of the film" }')) 'Ready to rip says "Part N of the film"'
foreach ($s in 'rip-disc.ps1', 'continue-rip.ps1') {
    $body = Get-Content -Raw -LiteralPath (Join-Path $repoRoot $s)
    Assert-Equal $true ($body.Contains('Rename-FeatureToPartOne -FolderPath $finalOutputDir -Bluray:$Bluray')) "$s renames Disc 1's Feature at Step 3"
    Assert-Equal $true ($body -match '\[switch\]\$FilmPart') "$s takes -FilmPart"
}

$total = $script:Passed + $script:Failed
Write-Host "`n$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
exit 0
