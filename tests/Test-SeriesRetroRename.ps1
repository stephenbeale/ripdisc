#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for rename-series.ps1's engine (SeriesRetroRename.ps1): folder discovery, dry run
    that changes nothing, apply with manifest + undo, numbering across discs, idempotence.

.DESCRIPTION
    Dot-sources the real SeriesEpisodes.ps1 and SeriesRetroRename.ps1 - nothing is
    reimplemented. Video durations are injected (-GetDuration) and TMDb is replaced by an
    injected lookup, so no network, no video tools, no disc and no optical drive. Filesystem
    cases use a temp directory of empty placeholder files, removed afterwards. Nothing under
    a real media drive is touched.

.EXAMPLE
    .\tests\Test-SeriesRetroRename.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$undoPath = Join-Path $repoRoot 'undo-rename.ps1'
. (Join-Path $repoRoot 'SeriesEpisodes.ps1')
. (Join-Path $repoRoot 'SeriesRetroRename.ps1')

function Write-Log { param([string]$Message) }

$script:Passed = 0
$script:Failed = 0
function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($Expected -ceq $Actual) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else {
        $script:Failed++
        Write-Host "  FAIL  $Because" -ForegroundColor Red
        Write-Host "        expected: [$Expected]" -ForegroundColor Red
        Write-Host "        actual:   [$Actual]" -ForegroundColor Red
    }
}
function Assert-True {
    param([bool]$Condition, [string]$Because)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Because" -ForegroundColor Red }
}

# Video files below a folder as relative paths (Season 0\ / extras\ included), sorted.
function Get-RelNames {
    param([string]$Dir)
    $root = (Resolve-Path -LiteralPath $Dir).ProviderPath.TrimEnd('\') + '\'
    (Get-ChildItem -LiteralPath $Dir -File -Recurse | Where-Object { $_.Extension -in '.mp4', '.mkv' } |
        ForEach-Object { $_.FullName.Substring($root.Length) } | Sort-Object) -join ','
}

# Builds a disc folder of empty files and records each one's pretend duration (minutes).
$script:Durations = @{}
function New-DiscFolder {
    param([string]$Dir, [hashtable]$FilesAndMinutes)
    New-Item -ItemType Directory -Path $Dir -Force | Out-Null
    foreach ($name in $FilesAndMinutes.Keys) {
        New-Item -ItemType File -Path (Join-Path $Dir $name) | Out-Null
        $script:Durations[(Join-Path $Dir $name)] = $FilesAndMinutes[$name] * 60
    }
}
$getDuration = { param($path) $script:Durations[$path] }

$tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("ripdisc-retro-test-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tempRoot | Out-Null

try {
    # ---------------------------------------------------------------------------
    Write-Host "`nFolder discovery" -ForegroundColor Cyan

    $series = Join-Path $tempRoot 'Show A'
    New-DiscFolder (Join-Path $series 'Season 2\Disc2') @{ 'a_t00.mkv' = 25 }
    New-DiscFolder (Join-Path $series 'Season 2\Disc10') @{ 'a_t00.mkv' = 25 }
    New-DiscFolder (Join-Path $series 'Season 2\Disc1') @{ 'a_t00.mkv' = 25 }
    New-DiscFolder (Join-Path $series 'Season 1\Disc1') @{ 'a_t00.mkv' = 25 }
    New-Item -ItemType Directory -Path (Join-Path $series 'Season 2\Disc1\extras') | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $series 'Season 2\Notes') | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $series 'Season 0') | Out-Null

    New-Item -ItemType File -Path (Join-Path $series 'Season 0\Show A-S00-E01.mkv') | Out-Null
    $units = @(Get-SeriesRenameUnits -Root $series)
    Assert-Equal 'S1D1,S2D1,S2D2,S2D10' (($units | ForEach-Object { "S$($_.Season)D$($_.Disc)" }) -join ',') 'series root: seasons in order, discs in NUMERIC order (Disc10 after Disc2), Season 0/extras/other folders ignored (Season 0 matches the season pattern as season 0 but is never a unit)'
    Assert-True (@($units | Where-Object { $_.Title -ne 'Show A' }).Count -eq 0) 'title comes from the series folder name'

    Assert-Equal 0 @(Get-SeriesRenameUnits -Root (Join-Path $series 'Season 0')).Count 'pointing rename-series at the Season 0 folder itself yields no units'
    Assert-True ($null -ne (Get-SeasonFolderNumber 'Season 0') -and 0 -eq (Get-SeasonFolderNumber 'Season 0')) 'Get-SeasonFolderNumber still reads Season 0 as 0 (callers filter it)'
    $units = @(Get-SeriesRenameUnits -Root (Join-Path $series 'Season 2'))
    Assert-Equal 'Show A' $units[0].Title 'season folder: title is the folder above'
    Assert-Equal '2' "$($units[0].Season)" 'season folder: season parsed from "Season 2"'
    Assert-Equal 3 $units.Count 'season folder: its three disc folders'

    $units = @(Get-SeriesRenameUnits -Root (Join-Path $series 'Season 2\Disc2'))
    Assert-Equal 1 $units.Count 'disc folder: exactly one unit'
    Assert-Equal 'Show A|2|2' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") 'disc folder: title/season/disc inferred from the path'

    $units = @(Get-SeriesRenameUnits -Root $series -Title 'Better Name')
    Assert-True (@($units | Where-Object { $_.Title -ne 'Better Name' }).Count -eq 0) '-Title overrides the folder name'

    $noSeason = Join-Path $tempRoot 'Fargo'
    New-DiscFolder (Join-Path $noSeason 'Disc1') @{ 'f_t00.mkv' = 40 }
    $units = @(Get-SeriesRenameUnits -Root $noSeason)
    Assert-Equal 'Fargo|0|1' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") 'no Season folder: Disc folder directly under the series, season 0 (S01 fallback)'

    $flat = Join-Path $tempRoot 'Flat\Season 3'
    New-DiscFolder $flat @{ 'x.mkv' = 30 }
    $units = @(Get-SeriesRenameUnits -Root $flat)
    Assert-Equal 'Flat|3|0' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") 'Season folder with files and no Disc folders is itself the unit'

    # Parks and Recreation on F:: "S1", "S01", "Season 4" and "season 5" folders side by side.
    $parks = Join-Path $tempRoot 'Parks'
    New-DiscFolder (Join-Path $parks 'Parks S1') @{ 'a.mp4' = 21 }
    New-DiscFolder (Join-Path $parks 'Parks S02') @{ 'a.mp4' = 21 }
    New-DiscFolder (Join-Path $parks 'Parks Season 4') @{ 'a.mp4' = 21 }
    New-DiscFolder (Join-Path $parks 'Parks season 5') @{ 'a.mp4' = 21 }
    New-DiscFolder (Join-Path $parks 'S6') @{ 'a.mp4' = 21 }
    $units = @(Get-SeriesRenameUnits -Root $parks)
    Assert-Equal 'S1D0,S2D0,S4D0,S5D0,S6D0' (($units | ForEach-Object { "S$($_.Season)D$($_.Disc)" }) -join ',') 'series root: "<Title> S1", "<Title> S02", "S6" short season folders found beside "Season 4" / "season 5"'
    $units = @(Get-SeriesRenameUnits -Root (Join-Path $parks 'Parks S1'))
    Assert-Equal 'Parks|1|0' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") 'an "S1" folder given directly is a season folder'
    Assert-Equal '..\Season 0' (Get-SeriesSpecialsRelativeDir -Directory (Join-Path $parks 'Parks S1')) 'extras from an "S1" folder go to the series-level Season 0, not S1\Season 0'
    Assert-True ($null -eq (Get-SeasonFolderNumber 'Parks and Recs')) 'a name ending in "s" with no number is not a season'
    Assert-True ($null -eq (Get-SeasonFolderNumber 'Studios 54')) 'a word ending in s then a spaced number is not a season'
    Assert-True ($null -eq (Get-SeasonFolderNumber 'Show S 1')) '"S 1" (space after S) is not read as a season'

    # macOS "._" AppleDouble files beside the real videos are not videos and get no name.
    $apple = Join-Path $tempRoot 'Apple\Season 1'
    New-DiscFolder $apple @{ 'Ep One.mp4' = 21; 'Ep Two.mp4' = 21; '._Ep One.mp4' = 0; '._Ep Two.mp4' = 0 }
    $s = Invoke-SeriesRetroRename -Root $apple -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Ep One.mp4,Ep Two.mp4' (@($s.Results[0].Result.Plan | ForEach-Object { $_.OriginalName }) -join ',') '"._" AppleDouble files are left out of the plan'

    # ---------------------------------------------------------------------------
    Write-Host "`nDry run changes nothing and numbers across discs" -ForegroundColor Cyan

    $show = Join-Path $tempRoot 'Silicon Test'
    $d1 = Join-Path $show 'Season 3\Disc1'
    $d2 = Join-Path $show 'Season 3\Disc2'
    New-DiscFolder $d1 @{ 'SV_t00.mkv' = 27; 'SV_t01.mkv' = 28; 'SV_t02.mkv' = 27; 'SV_t03.mkv' = 5 }
    New-DiscFolder $d2 @{ 'SV_t00.mkv' = 28; 'SV_t01.mkv' = 27 }
    $before1 = Get-RelNames $d1
    $before2 = Get-RelNames $d2

    $s = Invoke-SeriesRetroRename -Root $show -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal $before1 (Get-RelNames $d1) 'dry run: Disc1 file names unchanged'
    Assert-Equal $before2 (Get-RelNames $d2) 'dry run: Disc2 file names unchanged'
    Assert-True (-not (Test-Path (Join-Path $d1 'rename-manifest.csv'))) 'dry run: no manifest written'
    Assert-True (-not (Test-Path (Join-Path $d1 'undo-rename.ps1'))) 'dry run: no undo script copied'
    Assert-True (-not (Test-Path (Join-Path $show 'Season 0'))) 'dry run: no Season 0 folder created'
    Assert-Equal 6 $s.Planned 'dry run: reports 6 files planned'
    Assert-Equal 0 $s.Renamed 'dry run: reports 0 renamed'
    $plan2 = @($s.Results[1].Result.Plan | Where-Object { $_.Kind -eq 'Episode' } | ForEach-Object { $_.NewName }) -join ','
    Assert-Equal 'Silicon Test-S03-E04.mkv,Silicon Test-S03-E05.mkv' $plan2 'dry run: Disc2 planned from E04 (continues after the PLANNED Disc1 episodes E01-E03)'
    Assert-Equal '..\..\Season 0\Silicon Test-S03-D1-Extra01.mkv' (@($s.Results[0].Result.Plan | Where-Object { $_.Kind -eq 'Extra' })[0].NewName) 'dry run: the 5-minute title is planned as <Series>\Season 0\...-S03-D1-Extra01'

    # ---------------------------------------------------------------------------
    Write-Host "`nApply: rename, manifest before move, undo copied" -ForegroundColor Cyan

    $s = Invoke-SeriesRetroRename -Root $show -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Silicon Test-S03-E01.mkv,Silicon Test-S03-E02.mkv,Silicon Test-S03-E03.mkv' (Get-RelNames $d1) 'apply: Disc1 episodes renamed in place'
    Assert-Equal 'Silicon Test-S03-D1-Extra01.mkv' (Get-RelNames (Join-Path $show 'Season 0')) 'apply: the extra moved to the series-level Season 0 folder'
    Assert-Equal 'Silicon Test-S03-E04.mkv,Silicon Test-S03-E05.mkv' (Get-RelNames $d2) 'apply: Disc2 continues at E04'
    Assert-Equal 6 $s.Renamed 'apply: reports 6 renamed'
    foreach ($d in @($d1, $d2)) {
        $leaf = Split-Path $d -Leaf
        Assert-True (Test-Path (Join-Path $d 'rename-manifest.csv')) "apply: $leaf has rename-manifest.csv"
        Assert-True (Test-Path (Join-Path $d 'undo-rename.ps1')) "apply: $leaf has undo-rename.ps1 copied in"
    }
    $rows = @(Import-Csv -LiteralPath (Join-Path $d1 'rename-manifest.csv'))
    Assert-Equal 'OriginalName,NewName,Kind,OriginalPath,NewPath,Timestamp' ($rows[0].PSObject.Properties.Name -join ',') 'manifest uses the ripdisc column format'
    Assert-Equal 4 $rows.Count 'Disc1 manifest has a row per renamed file'
    Assert-Equal 'SV_t00.mkv' $rows[0].OriginalName 'manifest records the ORIGINAL file name'
    Assert-Equal '..\..\Season 0\Silicon Test-S03-D1-Extra01.mkv' (($rows | Where-Object { $_.Kind -eq 'Extra' }).NewName) 'manifest records the extra as ..\..\Season 0\<name>'

    # ---------------------------------------------------------------------------
    Write-Host "`nRe-running is a no-op (already-renamed files left alone)" -ForegroundColor Cyan

    $afterApply1 = Get-RelNames $d1
    $manifestLines = (Get-Content (Join-Path $d1 'rename-manifest.csv')).Count
    $s = Invoke-SeriesRetroRename -Root $show -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 0 $s.Renamed 're-run: nothing renamed'
    Assert-Equal $afterApply1 (Get-RelNames $d1) 're-run: names unchanged'
    Assert-Equal $manifestLines (Get-Content (Join-Path $d1 'rename-manifest.csv')).Count 're-run: manifest not appended to'

    # ---------------------------------------------------------------------------
    Write-Host "`nUndo restores the original disc names" -ForegroundColor Cyan

    & (Join-Path $d1 'undo-rename.ps1') *> $null
    & (Join-Path $d2 'undo-rename.ps1') *> $null
    Assert-Equal $before1 (Get-RelNames $d1) 'undo: Disc1 back to original names (extra moved back from Season 0)'
    Assert-Equal $before2 (Get-RelNames $d2) 'undo: Disc2 back to original names'
    Assert-True (-not (Test-Path (Join-Path $show 'Season 0'))) 'undo: emptied Season 0 folder removed'
    Assert-True (-not (Test-Path (Join-Path $d1 'rename-manifest.csv'))) 'undo: a fully undone manifest is retired, so the next rename starts a fresh one'
    Assert-Equal 1 @(Get-ChildItem -LiteralPath $d1 -Filter 'rename-manifest.undone-*.csv').Count 'undo: ...and kept as rename-manifest.undone-<timestamp>.csv'

    # Re-apply after undo: the new manifest holds only the new rows (no stale ones to replay).
    $null = Invoke-SeriesRetroRename -Root $d1 -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1
    Assert-Equal 4 @(Import-Csv -LiteralPath (Join-Path $d1 'rename-manifest.csv')).Count 're-apply after undo: fresh manifest with only this run''s 4 rows'
    & (Join-Path $d1 'undo-rename.ps1') *> $null
    Assert-Equal $before1 (Get-RelNames $d1) 're-apply then undo: original names again'

    # ---------------------------------------------------------------------------
    Write-Host "`nDeclining leaves a folder alone; a single Disc2 can continue from renamed Disc1" -ForegroundColor Cyan

    $answers = New-Object System.Collections.Queue
    'n' | ForEach-Object { $answers.Enqueue($_) }
    $readNo = { param($p) if ($answers.Count -gt 0) { $answers.Dequeue() } else { $null } }.GetNewClosure()
    $s = Invoke-SeriesRetroRename -Root $d1 -Apply -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath -ReadInput $readNo 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 1 $s.Declined 'answering n declines the folder'
    Assert-Equal $before1 (Get-RelNames $d1) 'declined: files keep their names'
    Assert-True (-not (Test-Path (Join-Path $d1 'rename-manifest.csv'))) 'declined: no manifest written'

    # rename Disc1 for real, then point at Disc2 alone: it should start after Disc1's last episode.
    $null = Invoke-SeriesRetroRename -Root $d1 -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1
    $s = Invoke-SeriesRetroRename -Root $d2 -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Silicon Test-S03-E04.mkv,Silicon Test-S03-E05.mkv' (@($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ',') 'Disc2 alone starts at E04 from the renamed Disc1 on disk'

    # ---------------------------------------------------------------------------
    Write-Host "`n-StartEpisode and no earlier discs" -ForegroundColor Cyan

    $lone = Join-Path $tempRoot 'Lone\Season 1\Disc2'
    New-DiscFolder $lone @{ 'L_t00.mkv' = 40; 'L_t01.mkv' = 41 }
    $s = Invoke-SeriesRetroRename -Root $lone -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Lone-S01-E01.mkv,Lone-S01-E02.mkv' (@($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ',') 'Disc2 with no earlier discs and no -StartEpisode starts at E01 (with a warning)'
    $s = Invoke-SeriesRetroRename -Root $lone -NoTmdb -StartEpisode 7 -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Lone-S01-E07.mkv,Lone-S01-E08.mkv' (@($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ',') '-StartEpisode 7 numbers from E07'

    # ---------------------------------------------------------------------------
    Write-Host "`nNever overwrites" -ForegroundColor Cyan

    $clash = Join-Path $tempRoot 'Clash\Season 1\Disc1'
    New-DiscFolder $clash @{ 'C_t00.mkv' = 40; 'C_t01.mkv' = 41 }
    $target = Join-Path $clash 'Clash-S01-E01.mkv'
    $s = Invoke-SeriesRetroRename -Root $clash -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Clash-S01-E01.mkv,Clash-S01-E02.mkv' (@($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ',') 'baseline plan for the clash folder'
    Set-Content -LiteralPath $target -Value 'precious' -Encoding ASCII
    # E01 now exists, so it counts as already renamed (taken): the two originals must take
    # E02 and E03, and the existing file is neither touched nor reused.
    $null = Invoke-SeriesRetroRename -Root $clash -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1
    Assert-Equal 'precious' ((Get-Content -LiteralPath $target -Raw).Trim()) 'an existing target file is left byte-for-byte untouched'
    Assert-Equal 'Clash-S01-E01.mkv,Clash-S01-E02.mkv,Clash-S01-E03.mkv' (Get-RelNames $clash) 'originals took the next free numbers instead of overwriting'

    # ---------------------------------------------------------------------------
    Write-Host "`nOlder rip layouts (Joking Apart): Series N folders, several discs in one folder" -ForegroundColor Cyan

    Assert-Equal '1' "$(Get-SeasonFolderNumber 'Series 1')" 'season name: "Series 1"'
    Assert-Equal '2' "$(Get-SeasonFolderNumber 'Season 2')" 'season name: "Season 2"'
    Assert-Equal '1' "$(Get-SeasonFolderNumber 'Joking Apart-Series 1')" 'season name: "<anything>-Series 1"'
    Assert-Equal '3' "$(Get-SeasonFolderNumber 'Joking Apart Series 3')" 'season name: "<anything> Series 3"'
    Assert-Equal '4' "$(Get-SeasonFolderNumber 'Joking Apart-Season 4')" 'season name: "<anything>-Season 4"'
    Assert-Equal '12' "$(Get-SeasonFolderNumber 'show - SERIES 12')" 'season name: case-insensitive, two digits'
    Assert-Equal '5' "$(Get-SeasonFolderNumber 'series5')" 'season name: no space'
    Assert-True ($null -eq (Get-SeasonFolderNumber 'Joking Apart')) 'a plain series folder is not a season'
    Assert-True ($null -eq (Get-SeasonFolderNumber 'Series 1 Extras')) 'a folder merely containing "Series 1" is not a season'
    Assert-Equal '2' "$(Get-DiscFolderNumber 'Disc 2')" 'disc folder: "Disc 2" (with space)'
    Assert-Equal '3' "$(Get-DiscFolderNumber 'disc3')" 'disc folder: "disc3"'
    Assert-Equal '1' "$(Get-DiscNumberFromFileName 'Joking Apart-Series 2 Disc 1-B1_t06.mp4')" 'file token: "Series 2 Disc 1-..."'
    Assert-True ($null -eq (Get-DiscNumberFromFileName 'Joking Apart-Series 1-C1_t00.mp4')) 'file token: none when the name has no Disc N'

    $ja = Join-Path $tempRoot 'Joking Apart'
    $ja1 = Join-Path $ja 'Joking Apart-Series 1'
    $ja2 = Join-Path $ja 'Joking Apart-Series 2'
    $s1Files = @{}
    foreach ($n in 'C1_t00','C1_t01','C1_t02','C1_t03','C1_t04','C1_t06') { $s1Files["Joking Apart-Series 1-$n.mp4"] = 30 }
    New-DiscFolder $ja1 $s1Files
    New-DiscFolder (Join-Path $ja1 'extras') @{ 'Joking Apart-Series 1-B1_t05.mp4' = 4 }
    $s2Files = @{ 'Joking Apart-Series 2 Disc 1-B1_t06.mp4' = 5 }
    foreach ($n in 1..6) { $s2Files["Joking Apart-Series 2 Disc 1-C$($n)_t0$($n - 1).mp4"] = 30 }
    $s2Files['Joking Apart-Series 2 Disc 2-D1_t00.mp4'] = 30
    New-DiscFolder $ja2 $s2Files
    $beforeJa1 = Get-RelNames $ja1
    $beforeJa2 = Get-RelNames $ja2

    $units = @(Get-SeriesRenameUnits -Root $ja)
    Assert-Equal 'S1D0,S2D0' (($units | ForEach-Object { "S$($_.Season)D$($_.Disc)" }) -join ',') 'series root: each season folder is ONE unit, even when its files carry Disc 1 / Disc 2 tokens'
    Assert-True (@($units | Where-Object { $_.Title -ne 'Joking Apart' }).Count -eq 0) 'title is the series folder (Joking Apart), not the season folder name'
    Assert-True ($units[1].Directory -eq $ja2) 'the Series 2 unit is the folder itself (nothing moved into Disc folders)'
    Assert-True (@($units | Where-Object { $_.Directory -like '*extras*' }).Count -eq 0) 'an existing extras folder is never a unit'

    $units = @(Get-SeriesRenameUnits -Root $ja1)
    Assert-Equal 'Joking Apart|1|0' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") 'pointing straight at "Joking Apart-Series 1": title is the parent folder'
    $units = @(Get-SeriesRenameUnits -Root $ja2)
    Assert-Equal 1 $units.Count 'pointing straight at Series 2: one unit for both discs'

    $spaced = Join-Path $tempRoot 'Spaced\Series 3\Disc 2'
    New-DiscFolder $spaced @{ 's_t00.mkv' = 40 }
    $units = @(Get-SeriesRenameUnits -Root (Join-Path $tempRoot 'Spaced'))
    Assert-Equal 'Spaced|3|2' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") '"Series 3\Disc 2" (space) is found from the series root'
    $units = @(Get-SeriesRenameUnits -Root $spaced)
    Assert-Equal 'Spaced|3|2' ("$($units[0].Title)|$($units[0].Season)|$($units[0].Disc)") '"Disc 2" folder pointed at directly: season/title inferred'

    # Dry run
    $s = Invoke-SeriesRetroRename -Root $ja -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal $beforeJa1 (Get-RelNames $ja1) 'dry run: Series 1 untouched'
    Assert-Equal $beforeJa2 (Get-RelNames $ja2) 'dry run: Series 2 untouched'
    Assert-True (-not (Test-Path (Join-Path $ja2 'rename-manifest.csv'))) 'dry run: no manifest'
    $p1 = @($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ','
    Assert-Equal 'Joking Apart-S01-E01.mp4,Joking Apart-S01-E02.mp4,Joking Apart-S01-E03.mp4,Joking Apart-S01-E04.mp4,Joking Apart-S01-E05.mp4,Joking Apart-S01-E06.mp4' $p1 'Series 1: six files -> E01-E06 (existing extras\ file ignored)'
    $s2plan = @($s.Results[1].Result.Plan)
    Assert-Equal 8 $s2plan.Count 'Series 2: one plan covering both discs (8 files)'
    Assert-Equal '..\Season 0\Joking Apart-S02-Extra01.mp4' (($s2plan | Where-Object { $_.Kind -eq 'Extra' }).NewName) 'the 5-minute Disc 1 title is planned as an extra'
    Assert-Equal 'Joking Apart-S02-E07.mp4' (($s2plan | Where-Object { $_.OriginalName -like '*Disc 2*' }).NewName) 'the Disc 2 file comes after the Disc 1 episodes (E07)'

    # Apply
    $s = Invoke-SeriesRetroRename -Root $ja -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Joking Apart-S02-E01.mp4,Joking Apart-S02-E02.mp4,Joking Apart-S02-E03.mp4,Joking Apart-S02-E04.mp4,Joking Apart-S02-E05.mp4,Joking Apart-S02-E06.mp4,Joking Apart-S02-E07.mp4' (Get-RelNames $ja2) 'apply: Series 2 episodes E01-E07 across both discs, extra moved to extras\'
    Assert-Equal 'Joking Apart-S02-Extra01.mp4' (Get-RelNames (Join-Path $ja 'Season 0')) 'apply: the Series 2 extra moved to the series-level Season 0 folder, beside the season folders'
    Assert-True (Test-Path -LiteralPath (Join-Path $ja1 'extras\Joking Apart-Series 1-B1_t05.mp4')) 'apply: the pre-existing extras file is left exactly where it was, under its old name'
    $rows = @(Import-Csv -LiteralPath (Join-Path $ja2 'rename-manifest.csv'))
    Assert-Equal 8 $rows.Count 'one manifest holding a row for every file of both discs'
    Assert-Equal 8 @($rows | Select-Object -ExpandProperty OriginalName -Unique).Count 'manifest rows are distinct (every original name recorded once)'
    Assert-True (Test-Path (Join-Path $ja2 'undo-rename.ps1')) 'undo script copied next to the shared manifest'
    & (Join-Path $ja2 'undo-rename.ps1') *> $null
    Assert-Equal $beforeJa2 (Get-RelNames $ja2) 'undo of the shared manifest restores BOTH discs original names'
    & (Join-Path $ja1 'undo-rename.ps1') *> $null
    Assert-Equal $beforeJa1 (Get-RelNames $ja1) 'undo in Series 1 restores its names and keeps the existing extras file'

    # The real driver in its own process: the disc-token lookup (GroupOf) is passed as a
    # function reference, so it must still work when rename-series.ps1 is run as a script.
    $cliOut = powershell.exe -NoProfile -File (Join-Path $repoRoot 'rename-series.ps1') $ja -NoTmdb *>&1 | Out-String
    Assert-True ($cliOut -notmatch 'CommandNotFoundException|not\s+recognized') 'rename-series.ps1 run as a script: disc-token lookup works (no "not recognized" error)'
    Assert-True ($cliOut -match 'Joking Apart-S02-E07') 'rename-series.ps1 run as a script: Disc 2 file is planned'
    Assert-Equal $beforeJa2 (Get-RelNames $ja2) 'rename-series.ps1 dry run as a script: nothing renamed'

    # -WhatIf is accepted (users expect it, as undo-rename.ps1 has it) and always means dry run.
    $cliOut = powershell.exe -NoProfile -File (Join-Path $repoRoot 'rename-series.ps1') $ja -NoTmdb -Apply -Yes -WhatIf *>&1 | Out-String
    Assert-True ($cliOut -notmatch 'parameter cannot be found') 'rename-series.ps1 accepts -WhatIf'
    Assert-True ($cliOut -match 'DRY RUN') '-WhatIf with -Apply still runs as a dry run'
    Assert-Equal $beforeJa2 (Get-RelNames $ja2) '-WhatIf -Apply -Yes: nothing renamed'
    Assert-True (-not (Test-Path (Join-Path $ja2 'rename-manifest.csv'))) '-WhatIf -Apply -Yes: no manifest written'

    # Two units sharing a folder never plan the same Extra number, and a later run continues
    $x = Join-Path $tempRoot 'Xtra\Xtra-Series 1'
    New-DiscFolder $x @{ 'Xtra-Series 1 Disc 1-A_t00.mkv' = 30; 'Xtra-Series 1 Disc 1-A_t01.mkv' = 30; 'Xtra-Series 1 Disc 1-A_t03.mkv' = 30; 'Xtra-Series 1 Disc 1-A_t02.mkv' = 4; 'Xtra-Series 1 Disc 2-B_t00.mkv' = 30; 'Xtra-Series 1 Disc 2-B_t01.mkv' = 30; 'Xtra-Series 1 Disc 2-B_t03.mkv' = 30; 'Xtra-Series 1 Disc 2-B_t02.mkv' = 4 }
    $s = Invoke-SeriesRetroRename -Root $x -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $xe = @($s.Results[0].Result.Plan | Where-Object { $_.Kind -eq 'Extra' } | ForEach-Object { $_.NewName }) -join ','
    Assert-Equal '..\Season 0\Xtra-S01-Extra01.mkv,..\Season 0\Xtra-S01-Extra02.mkv' $xe 'dry run: the two discs extras are Extra01 and Extra02, never a second Extra01'
    $xep = @($s.Results[0].Result.Plan | Where-Object { $_.Kind -eq 'Episode' } | ForEach-Object { $_.OriginalName }) -join ','
    Assert-Equal 'Xtra-Series 1 Disc 1-A_t00.mkv,Xtra-Series 1 Disc 1-A_t01.mkv,Xtra-Series 1 Disc 1-A_t03.mkv,Xtra-Series 1 Disc 2-B_t00.mkv,Xtra-Series 1 Disc 2-B_t01.mkv,Xtra-Series 1 Disc 2-B_t03.mkv' $xep 'episodes numbered in disc-then-title order'

    $r = Join-Path $tempRoot 'Resume\Resume-Series 1'
    New-DiscFolder $r @{ 'Resume-S01-E01.mkv' = 30; 'Resume-S01-E02.mkv' = 30; 'Resume-Series 1 Disc 2-B_t00.mkv' = 30 }
    $s = Invoke-SeriesRetroRename -Root $r -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Resume-S01-E03.mkv' (@($s.Results[0].Result.Plan)[0].NewName) 'a Disc 2 file whose Disc 1 is already renamed in the same folder starts at E03'

    # ---------------------------------------------------------------------------
    Write-Host "`nOne classification per folder: a lone token-less extra is judged with the rest (Boys from the Black Stuff)" -ForegroundColor Cyan

    Assert-Equal '2' "$(Get-DiscFolderNumber 'Boys from the Black Stuff-Disc 2')" 'disc folder: "<Show>-Disc 2"'
    Assert-Equal '3' "$(Get-DiscFolderNumber 'Show Disc 3')" 'disc folder: "<Show> Disc 3"'
    Assert-True ($null -eq (Get-DiscFolderNumber 'Disc 2 extras')) 'a folder merely containing "Disc 2" is not a disc folder'

    $boys = Join-Path $tempRoot 'Boys from the Black Stuff'
    New-DiscFolder (Join-Path $boys 'Season 1') @{ 'B1_T00-1.mp4' = 4.4; 'Boys from the Black Stuff-Disc 1 - E01.mp4' = 60 }
    New-DiscFolder (Join-Path $boys 'Boys from the Black Stuff-Disc 2') @{ 'Boys from the Black Stuff-Disc 2 - E01.mp4' = 54; 'Boys from the Black Stuff-Disc 2 - E02.mp4' = 57 }
    New-DiscFolder (Join-Path $boys 'Boys from the Black Stuff-Disc 3') @{ 'Boys from the Black Stuff-Disc 3 - E01.mp4' = 67; 'Boys from the Black Stuff-Disc 3 - E02.mp4' = 67 }

    $units = @(Get-SeriesRenameUnits -Root $boys)
    Assert-Equal 'S1D0,S1D2,S1D3' (($units | ForEach-Object { "S$($_.Season)D$($_.Disc)" }) -join ',') 'Season 1 folder is one unit; "<Show>-Disc N" folders beside it are found and belong to Season 1'

    $s = Invoke-SeriesRetroRename -Root $boys -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 3 $s.Units 'three units: Season 1 plus the two Disc folders'
    $sp = @($s.Results[0].Result.Plan)
    Assert-Equal '..\Season 0\Boys from the Black Stuff-S01-Extra01.mp4' (($sp | Where-Object { $_.OriginalName -eq 'B1_T00-1.mp4' }).NewName) 'the 4-minute token-less file is an EXTRA (judged against the Disc 1 title, not alone)'
    Assert-Equal 'Boys from the Black Stuff-S01-E01.mp4' (($sp | Where-Object { $_.OriginalName -like '*Disc 1*' }).NewName) 'the Disc 1 title is E01'
    Assert-Equal 'Boys from the Black Stuff-S01-E02.mp4,Boys from the Black Stuff-S01-E03.mp4' (@($s.Results[1].Result.Plan | ForEach-Object { $_.NewName }) -join ',') '"-Disc 2" folder continues the season at E02'
    Assert-Equal 'Boys from the Black Stuff-S01-E04.mp4,Boys from the Black Stuff-S01-E05.mp4' (@($s.Results[2].Result.Plan | ForEach-Object { $_.NewName }) -join ',') '"-Disc 3" folder continues at E04'

    $null = Invoke-SeriesRetroRename -Root (Join-Path $boys 'Boys from the Black Stuff-Disc 2') -StartEpisode 2 -Apply -Yes -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1
    $s = Invoke-SeriesRetroRename -Root (Join-Path $boys 'Boys from the Black Stuff-Disc 3') -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Boys from the Black Stuff-S01-E04.mp4' (@($s.Results[0].Result.Plan)[0].NewName) '"-Disc 3" pointed at alone continues after the renamed "-Disc 2" folder'

    # ---------------------------------------------------------------------------
    Write-Host "`nNumbers in names sort as numbers (Blackadder: 'S01E (1)' .. 'S01E (12)')" -ForegroundColor Cyan

    $bl = Join-Path $tempRoot 'Blackadder\Season 1'
    $blFiles = @{}
    foreach ($n in 1..12) { $blFiles["Blackadder-S01E ($n).mp4"] = 30 + ($n % 3) }
    New-DiscFolder $bl $blFiles
    $s = Invoke-SeriesRetroRename -Root $bl -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $byOrig = @{}; foreach ($p in $s.Results[0].Result.Plan) { $byOrig[$p.OriginalName] = $p.NewName }
    Assert-Equal 'Blackadder-S01-E02.mp4' $byOrig['Blackadder-S01E (2).mp4'] '"(2)" becomes E02, not E05'
    Assert-Equal 'Blackadder-S01-E10.mp4' $byOrig['Blackadder-S01E (10).mp4'] '"(10)" becomes E10, not E02'
    Assert-Equal 'Blackadder-S01-E12.mp4' $byOrig['Blackadder-S01E (12).mp4'] '"(12)" becomes E12'

    # ---------------------------------------------------------------------------
    Write-Host "`nPlay-all check runs per disc when one folder holds several discs" -ForegroundColor Cyan

    $pa = Join-Path $tempRoot 'PlayAll\Series 1'
    New-DiscFolder $pa @{ 'P-Series 1 Disc 1-t00.mkv' = 30; 'P-Series 1 Disc 1-t01.mkv' = 30; 'P-Series 1 Disc 1-t02.mkv' = 30; 'P-Series 1 Disc 1-t03.mkv' = 90
                          'P-Series 1 Disc 2-t00.mkv' = 30; 'P-Series 1 Disc 2-t01.mkv' = 30; 'P-Series 1 Disc 2-t02.mkv' = 30; 'P-Series 1 Disc 2-t03.mkv' = 90 }
    $s = Invoke-SeriesRetroRename -Root $pa -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $paExtras = @($s.Results[0].Result.Plan | Where-Object { $_.Kind -eq 'Extra' } | ForEach-Object { $_.OriginalName }) -join ','
    Assert-Equal 'P-Series 1 Disc 1-t03.mkv,P-Series 1 Disc 2-t03.mkv' $paExtras 'each disc has its own play-all, and both are extras (neither is the sum of the whole folder)'
    Assert-Equal 6 @($s.Results[0].Result.Plan | Where-Object { $_.Kind -eq 'Episode' }).Count 'the six 30-minute titles are episodes'

    # ---------------------------------------------------------------------------
    Write-Host "`nSeason 0 (S00): flagged when much too long, made only on request" -ForegroundColor Cyan

    $sp = Join-Path $tempRoot 'Black Stuff'
    $sp1 = Join-Path $sp 'Season 1'
    $sp2 = Join-Path $sp 'Black Stuff-Disc 2'
    $sp3 = Join-Path $sp 'Black Stuff-Disc 3'
    New-DiscFolder $sp1 @{ 'B1_T00-1.mp4' = 4.4; 'Black Stuff-Disc 1 - E01.mp4' = 102 }
    New-DiscFolder $sp2 @{ 'Black Stuff-Disc 2 - E01.mp4' = 54; 'Black Stuff-Disc 2 - E02.mp4' = 57 }
    New-DiscFolder $sp3 @{ 'Black Stuff-Disc 3 - E01.mp4' = 68; 'Black Stuff-Disc 3 - E02.mp4' = 68 }
    $beforeSp1 = Get-RelNames $sp1

    $s = Invoke-SeriesRetroRename -Root $sp1 -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $long = @($s.Results[0].Result.Plan | Where-Object { $_.OriginalName -like '*Disc 1*' })[0]
    Assert-Equal 'Episode' $long.Kind 'a much-too-long title is NOT made a special on its own (a double episode looks the same)'
    Assert-True ($long.Note -match 'special\?') '...but its note asks whether it is a special'

    $s = Invoke-SeriesRetroRename -Root $sp -NoTmdb -MarkKinds @{ '*Disc 1 - E01*' = 'Special' } -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $p1 = @($s.Results[0].Result.Plan)
    Assert-Equal '..\Season 0\Black Stuff-S00-E01.mp4' (($p1 | Where-Object { $_.Kind -eq 'Special' }).NewName) '-MarkKinds Special: <Title>-S00-E01 in the series Season 0 folder'
    Assert-Equal '..\Season 0\Black Stuff-S01-Extra01.mp4' (($p1 | Where-Object { $_.Kind -eq 'Extra' }).NewName) 'the short title is still an extra'
    Assert-Equal 'Black Stuff-S01-E01.mp4,Black Stuff-S01-E02.mp4' (@($s.Results[1].Result.Plan | ForEach-Object { $_.NewName }) -join ',') 'a special uses no episode number: Disc 2 starts at E01'

    # An episode missing from the rip: -StartEpisode on the folder after the gap wins over the suggestion.
    $s = Invoke-SeriesRetroRename -Root $sp3 -NoTmdb -StartEpisode 4 -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Black Stuff-S01-E04.mp4,Black Stuff-S01-E05.mp4' (@($s.Results[0].Result.Plan | ForEach-Object { $_.NewName }) -join ',') '-StartEpisode 4 on a lone Disc 3 wins (E03 was never ripped)'

    # Apply the special, check undo brings it back and retires the manifest.
    $null = Invoke-SeriesRetroRename -Root $sp1 -Apply -Yes -NoTmdb -MarkKinds @{ '*Disc 1 - E01*' = 'Special' } -GetDuration $getDuration -UndoScriptSource $undoPath 6>&1
    Assert-Equal 'Black Stuff-S00-E01.mp4,Black Stuff-S01-Extra01.mp4' (Get-RelNames (Join-Path $sp 'Season 0')) 'apply: special and extra both in Season 0'
    Assert-Equal 'Special' (@(Import-Csv -LiteralPath (Join-Path $sp1 'rename-manifest.csv') | Where-Object { $_.NewName -like '*S00-E01*' })[0].Kind) 'manifest records Kind Special'
    $s = Invoke-SeriesRetroRename -Root $sp2 -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 'Black Stuff-S01-E01.mp4' (@($s.Results[0].Result.Plan)[0].NewName) 'a renamed special is not counted as an earlier episode'
    & (Join-Path $sp1 'undo-rename.ps1') *> $null
    Assert-Equal $beforeSp1 (Get-RelNames $sp1) 'undo: special and extra back under their original names'

    # A second special in the same Season 0 folder takes S00-E02.
    New-Item -ItemType Directory -Path (Join-Path $sp 'Season 0') -Force | Out-Null
    New-Item -ItemType File -Path (Join-Path $sp 'Season 0\Black Stuff-S00-E01.mp4') | Out-Null
    $s = Invoke-SeriesRetroRename -Root $sp1 -NoTmdb -MarkKinds @{ '*Disc 1 - E01*' = 'Special' } -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal '..\Season 0\Black Stuff-S00-E02.mp4' ((@($s.Results[0].Result.Plan) | Where-Object { $_.Kind -eq 'Special' }).NewName) 'an existing S00-E01 in Season 0 pushes the new special to S00-E02'
    Remove-Item -LiteralPath (Join-Path $sp 'Season 0') -Recurse -Force

    # Edit at the prompt: "e" then "2s" makes row 2 a special.
    $answers = New-Object System.Collections.Queue
    'e', '2s', 'y' | ForEach-Object { $answers.Enqueue($_) }
    $readEdit = { param($p) if ($answers.Count -gt 0) { $answers.Dequeue() } else { $null } }.GetNewClosure()
    $null = Invoke-SeriesRetroRename -Root $sp1 -Apply -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath -ReadInput $readEdit 6>&1
    Assert-True (Test-Path -LiteralPath (Join-Path $sp 'Season 0\Black Stuff-S00-E01.mp4')) 'prompt edit "2s": row 2 renamed as special S00-E01'
    & (Join-Path $sp1 'undo-rename.ps1') *> $null

    # ---------------------------------------------------------------------------
    Write-Host "`nNo answer (end of input) at the prompt renames nothing" -ForegroundColor Cyan

    $readEof = { param($p) $null }
    $s = Invoke-SeriesRetroRename -Root $sp2 -Apply -NoTmdb -GetDuration $getDuration -UndoScriptSource $undoPath -ReadInput $readEof 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 1 $s.Declined 'end of input declines the folder'
    Assert-Equal 0 $s.Renamed 'end of input: nothing renamed'
    Assert-True (-not (Test-Path (Join-Path $sp2 'rename-manifest.csv'))) 'end of input: no manifest written'

    # ---------------------------------------------------------------------------
    Write-Host "`nLoose video files in a series folder with no Season / Disc folders" -ForegroundColor Cyan

    $flatDur = { param($path) 50 * 60 }
    $newLoose = {
        param([string]$Name)
        $dir = Join-Path $tempRoot $Name
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        foreach ($n in 'Lakers Episode 01.mp4', 'Lakers Episode 02.mp4', 'Lakers Episode 03.mp4', '._Lakers Episode 01.mp4', 'notes.txt') {
            New-Item -ItemType File -Path (Join-Path $dir $n) | Out-Null
        }
        $dir
    }

    $lk = & $newLoose 'Lakers'
    Assert-Equal 3 @(Get-SeriesLooseVideoFiles -Root $lk).Count 'loose files: mp4/mkv only, ._ files ignored'
    Assert-Equal 0 @(Get-SeriesLooseVideoFiles -Root (Join-Path $tempRoot 'Show A\Season 0')).Count 'loose files: never from a Season 0 folder'

    # Dry run: plans S01 names, moves nothing, asks nothing.
    $readY = { param($p) $script:askedLoose += $p; 'y' }
    $script:askedLoose = @()
    $s = Invoke-SeriesRetroRename -Root $lk -NoTmdb -GetDuration $flatDur -ReadInput $readY 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 1 $s.Units 'loose dry run: one unit'
    Assert-Equal 3 $s.Planned 'loose dry run: three files planned'
    Assert-Equal 'Lakers-S01-E01.mp4' (@($s.Results[0].Result.Plan)[0].NewName) 'loose dry run: named as Season 1'
    Assert-True (-not (Test-Path (Join-Path $lk 'Season 1'))) 'loose dry run: no Season 1 folder made'
    Assert-True (Test-Path (Join-Path $lk 'Lakers Episode 01.mp4')) 'loose dry run: files not moved'
    Assert-Equal 0 $script:askedLoose.Count 'loose dry run: no confirmation asked'

    # Apply, declined: nothing moved.
    $readN = { param($p) 'n' }
    $s = Invoke-SeriesRetroRename -Root $lk -Apply -NoTmdb -GetDuration $flatDur -UndoScriptSource $undoPath -ReadInput $readN 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 1 $s.Declined 'loose apply declined: counted as declined'
    Assert-True (-not (Test-Path (Join-Path $lk 'Season 1'))) 'loose apply declined: no Season 1 folder'
    Assert-True (Test-Path (Join-Path $lk 'Lakers Episode 03.mp4')) 'loose apply declined: files left in place'

    # Apply, end of input: declines too.
    $s = Invoke-SeriesRetroRename -Root $lk -Apply -NoTmdb -GetDuration $flatDur -UndoScriptSource $undoPath -ReadInput { param($p) $null } 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 1 $s.Declined 'loose apply EOF: declined'
    Assert-True (-not (Test-Path (Join-Path $lk 'Season 1'))) 'loose apply EOF: no Season 1 folder'

    # Apply, confirmed: moved into Season 1 then renamed (y to the move, Enter accepts the table).
    $script:answers = @('y', '')
    $readSeq = { param($p) $a = $script:answers[0]; $script:answers = @($script:answers | Select-Object -Skip 1); $a }
    $s = Invoke-SeriesRetroRename -Root $lk -Apply -NoTmdb -GetDuration $flatDur -UndoScriptSource $undoPath -ReadInput $readSeq 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $s1 = Join-Path $lk 'Season 1'
    Assert-Equal 3 $s.Renamed 'loose apply: three files renamed'
    Assert-True (Test-Path (Join-Path $s1 'Lakers-S01-E03.mp4')) 'loose apply: E03 in Season 1'
    Assert-True (Test-Path (Join-Path $s1 'rename-manifest.csv')) 'loose apply: manifest in Season 1'
    Assert-True (Test-Path (Join-Path $lk '._Lakers Episode 01.mp4')) 'loose apply: ._ file left in the series folder'
    Assert-True (Test-Path (Join-Path $lk 'notes.txt')) 'loose apply: non-video file left in the series folder'
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $lk -File -Filter *.mp4 | Where-Object { -not $_.Name.StartsWith('._') }).Count 'loose apply: no videos left loose'

    # -Yes skips the move question; -Season 2 picks the folder and S02 names.
    $lk2 = & $newLoose 'Lakers Two'
    $s = Invoke-SeriesRetroRename -Root $lk2 -Season 2 -Apply -Yes -NoTmdb -GetDuration $flatDur -UndoScriptSource $undoPath -ReadInput { param($p) throw "asked: $p" } 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 3 $s.Renamed 'loose -Yes -Season 2: renamed without asking'
    Assert-True (Test-Path (Join-Path $lk2 'Season 2\Lakers Two-S02-E01.mp4')) 'loose -Season 2: Season 2 folder, S02 names'

    # An empty series folder still just says nothing found.
    $emptyDir = Join-Path $tempRoot 'Nothing Here'
    New-Item -ItemType Directory -Path $emptyDir | Out-Null
    $s = Invoke-SeriesRetroRename -Root $emptyDir -Apply -NoTmdb -ReadInput { param($p) throw "asked: $p" } 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal 0 $s.Units 'empty folder: no units, no prompt'

    # ---------------------------------------------------------------------------
    Write-Host "`n-Renumber: discs that repeat each other's numbers (Fred Dibnah, 2026-11-29)" -ForegroundColor Cyan
    $fred = Join-Path $tempRoot 'Fred (2006)'
    $fs = Join-Path $fred 'Season 1'
    New-DiscFolder (Join-Path $fs 'Disc1') @{ 'Fred-S01-E01.mp4' = 29; 'Fred-S01-E02.mp4' = 29 }
    New-DiscFolder (Join-Path $fs 'Disc2') @{ 'Fred (2006)-S01-E02.mp4' = 29; 'Fred (2006)-S01-E03.mp4' = 29 }
    New-DiscFolder (Join-Path $fs 'Disc3') @{ 'Fred (2006)-S01-E03.mp4' = 29; 'Fred (2006)-S01-E04.mp4' = 29 }
    New-DiscFolder (Join-Path $fs 'Disc4') @{ 'Fred (2006)-S01-E04.mp4' = 29; 'Fred (2006)-S01-E05.mp4' = 29 }
    $before = Get-RelNames $fred
    $undoSrc = Join-Path $repoRoot 'undo-rename.ps1'

    $plain = Invoke-SeriesRetroRename -Root $fred -NoTmdb -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    Assert-Equal $before (Get-RelNames $fred) 'dry run changes nothing'

    $dry = Invoke-SeriesRetroRename -Root $fred -NoTmdb -Renumber -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $planned = @($dry.Results | ForEach-Object { $_.Result.Plan } | Where-Object { $_.Kind -eq 'Episode' } | ForEach-Object { $_.FileName -replace '^Fred \(2006\)-S01-', '' }) -join ','
    Assert-Equal 'E01.mp4,E02.mp4,E03.mp4,E04.mp4,E05.mp4,E06.mp4,E07.mp4,E08.mp4' $planned '-Renumber plans E01-E08 across the four discs'
    Assert-Equal $before (Get-RelNames $fred) '-Renumber dry run changes nothing'

    $applied = Invoke-SeriesRetroRename -Root $fred -NoTmdb -Renumber -Apply -Yes -GetDuration $getDuration -UndoScriptSource $undoSrc 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $expected = (1..8 | ForEach-Object { "Season 1\Disc$([math]::Ceiling($_ / 2))\Fred (2006)-S01-E{0:D2}.mp4" -f $_ }) -join ','
    Assert-Equal $expected (Get-RelNames $fred) 'applied: E01-E08, two per disc, all with the year, no repeats'
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $fred -Recurse -File -Filter '*.tmp').Count 'no temporary names left behind'
    Assert-Equal 8 $applied.Renamed 'eight files renamed'

    $again = Invoke-SeriesRetroRename -Root $fred -NoTmdb -Renumber -GetDuration $getDuration 6>&1 | Where-Object { $_ -is [pscustomobject] } | Select-Object -Last 1
    $unch = @($again.Results | ForEach-Object { $_.Result.Plan } | Where-Object { $_.Unchanged }).Count
    Assert-Equal 8 $unch 'a second -Renumber finds every file unchanged'
    Assert-Equal 0 $again.Planned 'and plans nothing'

    foreach ($d in 1..4) {
        & (Join-Path $fs "Disc$d\undo-rename.ps1") 6>$null 3>$null | Out-Null
    }
    Assert-Equal $before (Get-RelNames $fred) 'every folder''s undo restores the original (repeated) names, temporary names included'

    # ---------------------------------------------------------------------------
    Write-Host "`nEpisodes' own names (TVmaze, mocked)" -ForegroundColor Cyan

    $script:Asked = @()
    function Invoke-TvMazeRequest {
        param([string]$Path)
        $script:Asked += $Path
        $show = { param($id, $name, $date) [pscustomobject]@{ id = $id; name = $name; premiered = $date } }
        if ($Path -like '/lookup/shows*') { return (& $show 7 'World' '1973-10-31') }
        if ($Path -like '*q=Offline*') { throw 'no connection' }
        if ($Path -like '/search/*World*') { return @([pscustomobject]@{ show = (& $show 7 'The World' '1973-10-31') }, [pscustomobject]@{ show = (& $show 8 'World Cup' '1998-01-01') }) }
        if ($Path -like '/search/*Office*') { return @([pscustomobject]@{ show = (& $show 526 'The Office' '2005-03-24') }, [pscustomobject]@{ show = (& $show 1292 'The Office' '2001-07-09') }) }
        if ($Path -like '/search/*') { return @([pscustomobject]@{ show = (& $show 9 'Something Else' '2000-01-01') }) }
        return @(
            [pscustomobject]@{ season = 1; number = 1; name = 'A New: Germany? (1933 - 1939)' }
            [pscustomobject]@{ season = 1; number = 2; name = 'Mr. E05. Two' }
            [pscustomobject]@{ season = 1; number = 3; name = 'Episode 3' }
            [pscustomobject]@{ season = 1; number = 4; name = 'Alone' }
            [pscustomobject]@{ season = 1; number = $null; name = 'A special' }
            [pscustomobject]@{ season = 2; number = 1; name = 'Wrong season' }
        )
    }
    $world = Join-Path $tempRoot 'World (1973)'
    New-DiscFolder (Join-Path $world 'Season 1\Disc1') @{ 'a_t00.mp4' = 50; 'a_t01.mp4' = 50 }
    New-DiscFolder (Join-Path $world 'Season 1\Disc2') @{ 'a_t00.mp4' = 50; 'a_t01.mp4' = 50 }
    $before = Get-RelNames $world
    $r = Invoke-SeriesRetroRename -Root $world -NoTmdb -EpisodeNames -GetDuration $getDuration
    Assert-Equal $before (Get-RelNames $world) "a preview with names changes nothing"
    Assert-Equal 'Episode names: The World (1973), from TVmaze.' $r.Names.Message "says which series the names are from"

    $null = Invoke-SeriesRetroRename -Root (Join-Path $world 'Season 1\Disc1') -NoTmdb -Apply -Yes -EpisodeNames -GetDuration $getDuration -UndoScriptSource $undoPath
    Assert-Equal 'World (1973)-S01-E01 - A New Germany (1933 - 1939).mp4,World (1973)-S01-E02 - Mr. E05. Two.mp4' (Get-RelNames (Join-Path $world 'Season 1\Disc1')) "names go after the number, without forbidden characters"
    $null = Invoke-SeriesRetroRename -Root (Join-Path $world 'Season 1\Disc2') -NoTmdb -Apply -Yes -GetDuration $getDuration -UndoScriptSource $undoPath
    Assert-Equal 'World (1973)-S01-E03.mp4,World (1973)-S01-E04.mp4' (Get-RelNames (Join-Path $world 'Season 1\Disc2')) "the next disc counts on from named episodes"

    foreach ($f in 'E03', 'E04') { $script:Durations[(Join-Path $world "Season 1\Disc2\World (1973)-S01-$f.mp4")] = 3000 }
    $null = Invoke-SeriesRetroRename -Root $world -NoTmdb -Apply -Yes -EpisodeNames -GetDuration $getDuration -UndoScriptSource $undoPath
    Assert-Equal 'World (1973)-S01-E03.mp4,World (1973)-S01-E04 - Alone.mp4' (Get-RelNames (Join-Path $world 'Season 1\Disc2')) "a numbered episode gets its name and keeps its number; 'Episode 3' is no name"
    $named = Get-RelNames $world
    $r = Invoke-SeriesRetroRename -Root $world -NoTmdb -Apply -Yes -EpisodeNames -GetDuration $getDuration
    Assert-Equal 0 $r.Renamed "running it again renames nothing"
    foreach ($f in @(Get-ChildItem $world -Recurse -Filter *.mp4)) { $script:Durations[$f.FullName] = 3000 }
    $null = Invoke-SeriesRetroRename -Root $world -NoTmdb -Apply -Yes -Renumber -GetDuration $getDuration
    Assert-Equal $named (Get-RelNames $world) "-Renumber without names keeps the names of episodes whose number stays"
    & $undoPath -ManifestPath (Join-Path $world 'Season 1\Disc1\rename-manifest.csv') *> $null
    Assert-Equal 'a_t00.mp4,a_t01.mp4' (Get-RelNames (Join-Path $world 'Season 1\Disc1')) "undo brings the first names back"

    $x = Find-TvMazeShow -Title 'The Office'
    Assert-True ($null -eq $x.Show -and $x.Choices.Count -eq 2) "a title two series share is not guessed"
    Assert-Equal 1292 (Find-TvMazeShow -Title 'The Office (2001)').Show.Id "the year decides"
    Assert-True ($null -eq (Find-TvMazeShow -Title 'The Office (1999)').Show) "a year that fits neither picks neither"
    Assert-Equal 526 (Find-TvMazeShow -Title 'The Office' -ShowId 526).Show.Id "the chosen series is used"
    Assert-True ($null -eq (Find-TvMazeShow -Title 'Nothing Like It').Show) "a different title is never used"
    Assert-True ((Find-TvMazeShow -Title 'Offline').Message -like '*could not be asked*') "no connection: says so, does not stop"
    $script:Asked = @()
    $x = Find-TvMazeShow -Title 'Whatever' -ImdbId 'tt0071075'
    Assert-Equal '/lookup/shows?imdb=tt0071075 7' "$($script:Asked -join ',') $($x.Show.Id)" "an IMDb id in the folder name finds the series"

    Write-Host "`nBonus discs:" -ForegroundColor Cyan
    $bonus = Join-Path $tempRoot 'World (1973) copy\World (1973)'
    New-DiscFolder (Join-Path $bonus 'Season 1\Disc1') @{ 'a_t00.mp4' = 29; 'a_t01.mp4' = 29; 'a_t02.mp4' = 28; 'a_t03.mp4' = 29 }
    New-DiscFolder (Join-Path $bonus 'Season 1\Disc2') @{ 'b_t00.mp4' = 29; 'b_t01.mp4' = 6; 'b_t02.mp4' = 12; 'b_t03.mp4' = 7 }
    $bonusKinds = { param($r) (@($r.Results[-1].Result.Plan | ForEach-Object { "$($_.Kind)" }) -join ',') }
    $r = Invoke-SeriesRetroRename -Root (Join-Path $bonus 'Season 1\Disc2') -NoTmdb -EpisodeNames -GetDuration $getDuration
    Assert-Equal 'Special,Extra,Extra,Extra' (& $bonusKinds $r) "disc 2 alone: the unnamed disc 1 holds the whole season, so nothing here is an episode"
    $r = Invoke-SeriesRetroRename -Root $bonus -NoTmdb -EpisodeNames -GetDuration $getDuration
    Assert-Equal 'Special,Extra,Extra,Extra' (& $bonusKinds $r) "the same when both discs are named together"
    $r = Invoke-SeriesRetroRename -Root (Join-Path $bonus 'Season 1\Disc2') -NoTmdb -StartEpisode 1 -GetDuration $getDuration
    Assert-Equal 'Episode,Extra,Extra,Extra' (& $bonusKinds $r) "without a look-up the first disc's lengths still sort out the clips"

    Write-Host "`nA rip is still running:" -ForegroundColor Cyan
    $busyShow = Join-Path $tempRoot 'Busy Show'
    New-DiscFolder (Join-Path $busyShow 'Season 1\Disc1') @{ 'a_t00.mp4' = 50 }
    New-DiscFolder (Join-Path $busyShow 'Season 1\Disc3') @{ 'c_t00.mp4' = 50 }
    New-DiscFolder (Join-Path $busyShow 'Season 2\Disc1') @{ 'd_t00.mp4' = 50 }
    $r = Invoke-SeriesRetroRename -Root $busyShow -NoTmdb -Apply -Yes -GetDuration $getDuration -UndoScriptSource $undoPath -Busy (Join-Path $busyShow 'season 1\disc2\')
    Assert-Equal 'Season 1\Disc1\Busy Show-S01-E01.mp4,Season 1\Disc3\c_t00.mp4,Season 2\Disc1\Busy Show-S02-E01.mp4' (Get-RelNames $busyShow) "a disc whose folder is not there yet still holds back the later discs of its season only"
    Assert-Equal 'After' (@($r.LeftOut).Why -join ',') "says why the later disc is left out"
    $r = Invoke-SeriesRetroRename -Root (Join-Path $busyShow 'Season 1') -NoTmdb -GetDuration $getDuration -Busy (Join-Path $busyShow 'Season 2\Disc1')
    Assert-Equal 0 @($r.LeftOut).Count "a rip in another season holds nothing back"

    $flat = Join-Path $tempRoot 'Flat Show'
    New-DiscFolder $flat @{ 'a.mp4' = 50 }
    $r = Invoke-SeriesRetroRename -Root $flat -NoTmdb -Apply -Yes -GetDuration $getDuration -Busy (Join-Path $flat 'Season 1\Disc2')
    Assert-Equal 'a.mp4' (Get-RelNames $flat) "loose files are not moved into a season a rip is filling"

    Write-Host "`nLoose files, one open in another program" -ForegroundColor Cyan
    $openRoot = Join-Path $tempRoot 'Open Show'
    New-Item -ItemType Directory -Path $openRoot -Force | Out-Null
    'a.mp4', 'b.mp4' | ForEach-Object { Set-Content -LiteralPath (Join-Path $openRoot $_) -Value $_ }
    $lock = [System.IO.File]::Open((Join-Path $openRoot 'b.mp4'), 'Open', 'Read', 'Read')
    try { $s = Invoke-SeriesRetroRename -Root $openRoot -Apply -Yes -NoTmdb -GetDuration { param($p) 2640 } 6>$null } finally { $lock.Close() }
    Assert-Equal 'a.mp4,b.mp4' ((Get-ChildItem -LiteralPath $openRoot).Name -join ',') 'nothing is left half moved, and no empty season folder'
    Assert-Equal 'b.mp4' $s.Locked[0].Name 'and the open one is named'
    Assert-Equal 'Ripping' (@($r.LeftOut).Why -join ',') "and it says so"
}
finally {
    Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ""
Write-Host "Passed: $script:Passed  Failed: $script:Failed" -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
if ($script:Failed -gt 0) { exit 1 }
