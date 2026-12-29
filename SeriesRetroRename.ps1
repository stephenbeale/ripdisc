# SeriesRetroRename.ps1 - folder discovery and orchestration for rename-series.ps1, the
# standalone series rename utility for episodes that are ALREADY ripped on disk.
#
# Dot-sourced by rename-series.ps1 AFTER SeriesEpisodes.ps1. It adds no naming, no
# classification and no manifest logic of its own: every folder goes through the same
# Invoke-SeriesEpisodeRename a live -Series rip uses (episode vs extra criteria, TMDb
# runtimes, <Title>-S##-E## / Season 0\<Title>-S##-D#-Extra## names, the confirmation table,
# rename-manifest.csv written BEFORE any file moves, undo-rename.ps1 copied next to it,
# never overwriting). This file only works out WHICH folders to run it on, in what order,
# and where each folder's episode numbering starts.
#
# Layout it understands (the one rip-disc.ps1 produces):
#   <root>\<Title>\Season N\DiscN\*.mkv|mp4
#   <root>\<Title>\DiscN\...            (a series ripped without -Season: S01 fallback)
# plus older layouts: "Disc 2" / "<Title>-Disc 2" folders, and a Season folder holding
# the files directly. It accepts the root at any level: the series folder, one Season
# folder, or one Disc folder.

# Season number from a folder name, or $null. Accepts "Season 2", "Series 1", and a
# trailing form after any prefix: "Joking Apart-Series 1", "Joking Apart Series 1",
# "Show - Season 3" (case-insensitive, "Series1" too). Also the short form "S1" / "S01"
# ("Parks and Recreation S1"), with no space between the S and the number.
function Get-SeasonFolderNumber {
    param([string]$Name)
    if ($Name -match '(?i)(?:^|[\s\-_.])(?:(?:series|season)\s*|s)(\d+)$') { return [int]$Matches[1] }
    return $null
}

# Disc number from a Disc folder name, or $null. Accepts "Disc1", "Disc 1" and a trailing
# form after any prefix: "Boys from the Black Stuff-Disc 2", "Show Disc 3".
function Get-DiscFolderNumber {
    param([string]$Name)
    if ($Name -match '(?i)(?:^|[\s\-_.])disc\s*(\d+)$') { return [int]$Matches[1] }
    return $null
}

# Disc number from a "Disc N" token inside a FILE name ("Joking Apart-Series 2 Disc 1-C1_t00.mp4"), or $null.
function Get-DiscNumberFromFileName {
    param([string]$Name)
    if ($Name -match '(?i)\bdisc\s*(\d+)(?!\d)') { return [int]$Matches[1] }
    return $null
}

# Finds the folders to process. Only season / Disc folders become units, so a folder
# named "Season 0" (the extras/specials folder), "Specials" (its PR #152 name) or "extras"
# (already-moved extras) is never treated as one and its files are never renamed here.
# "Season 0" matches the season-folder pattern as season number 0, so season 0 is
# excluded explicitly: it is never a season to rename.
#
# A season folder with no Disc subfolders holds its files directly and is ONE unit, even
# when the names carry "Disc N" tokens (older rips put several discs in one folder): one
# table, one classification over all its files, numbered in disc-then-name order. The
# play-all check still runs per disc (GroupOf). Nothing is moved into new Disc folders.
#
# Disc folders sitting directly under the series folder NEXT TO a single Season folder
# (Boys from the Black Stuff: Season 1 holding disc 1, then "<Title>-Disc 2", "-Disc 3")
# belong to that season, so numbering carries on from it.
function Get-SeriesRenameUnits {
    param(
        [string]$Root,
        # Overrides the title taken from the folder name (the series folder, or the folder
        # above the season / Disc folder).
        [string]$Title = "",
        # Season to use when the path does not say (no season folder). 0 = fall back to S01.
        [int]$Season = 0
    )

    $Root = (Resolve-Path -LiteralPath $Root).ProviderPath.TrimEnd('')
    $units = New-Object System.Collections.Generic.List[object]

    $addDiscUnits = {
        param([string]$ParentDir, [string]$UnitTitle, [int]$UnitSeason)
        $discs = @(Get-ChildItem -LiteralPath $ParentDir -Directory -ErrorAction SilentlyContinue |
            Where-Object { $null -ne (Get-DiscFolderNumber $_.Name) } |
            Sort-Object { Get-DiscFolderNumber $_.Name })
        foreach ($d in $discs) {
            $units.Add([pscustomobject]@{
                Directory = $d.FullName
                Title     = $UnitTitle
                Season    = $UnitSeason
                Disc      = (Get-DiscFolderNumber $d.Name)
                SeasonDir = $ParentDir
            })
        }
        return $discs.Count
    }

    # A season folder with no Disc subfolders: one unit for all its files.
    $addFlatSeasonUnit = {
        param([string]$Dir, [string]$UnitTitle, [int]$UnitSeason)
        $units.Add([pscustomobject]@{ Directory = $Dir; Title = $UnitTitle; Season = $UnitSeason; Disc = 0; SeasonDir = $Dir })
    }

    $leaf = Split-Path $Root -Leaf
    $parent = Split-Path $Root -Parent
    $parentLeaf = if ($parent) { Split-Path $parent -Leaf } else { "" }
    $leafSeason = Get-SeasonFolderNumber $leaf
    $leafDisc = Get-DiscFolderNumber $leaf

    if ($null -ne $leafDisc) {
        # A single Disc folder: season from a season-folder parent, title from the folder above that.
        $parentSeason = Get-SeasonFolderNumber $parentLeaf
        if ($null -ne $parentSeason) {
            $s = $parentSeason
            $t = if ($Title) { $Title } else { Split-Path (Split-Path $parent -Parent) -Leaf }
        } else {
            $s = $Season
            $t = if ($Title) { $Title } else { $parentLeaf }
        }
        $units.Add([pscustomobject]@{ Directory = $Root; Title = $t; Season = $s; Disc = $leafDisc; SeasonDir = $parent })
    } elseif ($leafSeason -eq 0 -and $null -ne $leafSeason) {
        # The Season 0 extras folder itself: nothing to rename.
    } elseif ($null -ne $leafSeason) {
        $t = if ($Title) { $Title } else { $parentLeaf }
        $found = & $addDiscUnits $Root $t $leafSeason
        if ($found -eq 0) { & $addFlatSeasonUnit $Root $t $leafSeason }
    } else {
        # A series folder: season children (and/or Disc children when there is no season folder).
        $t = if ($Title) { $Title } else { $leaf }
        $seasonDirs = @(Get-ChildItem -LiteralPath $Root -Directory -ErrorAction SilentlyContinue |
            Where-Object { $n = Get-SeasonFolderNumber $_.Name; $null -ne $n -and $n -gt 0 } |
            Sort-Object { Get-SeasonFolderNumber $_.Name })
        foreach ($sd in $seasonDirs) {
            $s = Get-SeasonFolderNumber $sd.Name
            $found = & $addDiscUnits $sd.FullName $t $s
            if ($found -eq 0) { & $addFlatSeasonUnit $sd.FullName $t $s }
        }
        # Disc folders beside the season folder(s): with exactly one season, they continue it.
        $rootSeason = $Season
        if ($rootSeason -eq 0 -and $seasonDirs.Count -eq 1) { $rootSeason = Get-SeasonFolderNumber $seasonDirs[0].Name }
        [void](& $addDiscUnits $Root $t $rootSeason)
    }

    $out = @()
    foreach ($x in $units) { $out += $x }
    return $out
}

# Video files (mp4/mkv, not macOS "._" files) sitting directly in a SERIES folder - one
# that is not itself a Season (including Season 0) or Disc folder. Empty otherwise.
function Get-SeriesLooseVideoFiles {
    param([string]$Root)
    $leaf = Split-Path ((Resolve-Path -LiteralPath $Root).ProviderPath) -Leaf
    if ($null -ne (Get-SeasonFolderNumber $leaf) -or $null -ne (Get-DiscFolderNumber $leaf)) { return @() }
    return @(Get-ChildItem -LiteralPath $Root -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Extension -match '^\.(mp4|mkv)$' -and -not $_.Name.StartsWith('._') } |
        Sort-Object Name)
}

# Highest episode number among files in $Directory already in final <Title>-S##-E## shape
# (0 when none), so numbering carries on after episodes renamed by an earlier run.
function Get-SeriesFolderMaxEpisode {
    param([string]$Directory, [string]$Title, [int]$Season)
    $pattern = Get-SeriesNamePattern -Title $Title -Season $Season
    $max = 0
    foreach ($f in @(Get-ChildItem -LiteralPath $Directory -File -ErrorAction SilentlyContinue)) {
        if ($f.Name -match $pattern -and $Matches['ep']) {
            $n = [int]$Matches['ep']
            if ($n -gt $max) { $max = $n }
        }
    }
    return $max
}

# Splits units into the ones to rename now and the ones to leave out because of a running rip.
# -Busy: the folders rips are saving into (they may not exist yet). A later disc of the same
# season is left out too: its episode numbers depend on the disc that is not finished.
function Split-SeriesUnitsByBusy {
    param([object[]]$Units = @(), [string[]]$Busy = @())
    $keep = @(); $leftOut = @()
    foreach ($u in $Units) {
        $why = ""
        $mine = $u.Directory.TrimEnd('\') + '\'
        foreach ($b in $Busy) {
            if (-not $b) { continue }
            $its = $b.TrimEnd('\') + '\'
            if ($its.StartsWith($mine, [StringComparison]::OrdinalIgnoreCase) -or $mine.StartsWith($its, [StringComparison]::OrdinalIgnoreCase)) { $why = 'Ripping'; break }
            $disc = Get-DiscFolderNumber (Split-Path $b.TrimEnd('\') -Leaf)
            if ($null -ne $disc -and $u.Disc -gt $disc -and "$($u.SeasonDir)".TrimEnd('\') -ieq (Split-Path $b.TrimEnd('\') -Parent)) { $why = 'After' }
        }
        if ($why) { $leftOut += [pscustomobject]@{ Folder = $u.Directory; Why = $why } } else { $keep += $u }
    }
    return [pscustomobject]@{ Units = $keep; LeftOut = $leftOut }
}

# What the season's earlier discs say about this one: TypicalSec (the length of their episodes,
# 0 = not known) and Unnamed (episode-length files there without an episode number yet).
function Get-SeriesEarlierDiscEpisodes {
    param([string]$SeasonDir, [int]$Disc, [string]$Title, [int]$Season, [scriptblock]$GetDuration = $null)
    $pattern = Get-SeriesNamePattern -Title $Title -Season $Season
    $lengths = @(); $unnamed = 0
    foreach ($dir in @(Get-ChildItem -LiteralPath $SeasonDir -Directory -ErrorAction SilentlyContinue)) {
        $n = Get-DiscFolderNumber $dir.Name
        if ($null -eq $n -or $n -ge $Disc) { continue }
        $raw = @()
        foreach ($f in @(Get-ChildItem -LiteralPath $dir.FullName -File | Where-Object { $_.Extension -match '^\.(mp4|mkv)$' -and -not $_.Name.StartsWith('._') })) {
            # No HandBrake scan here: it is slow, and a file still being written has no length yet
            $d = if ($GetDuration) { & $GetDuration $f.FullName } else { Get-VideoDurationSeconds -Path $f.FullName }
            if (-not $d) { continue }
            if ($f.Name -match $pattern) { if ($Matches['ep']) { $lengths += [double]$d } }
            else { $raw += [pscustomobject]@{ Name = $f.Name; DurationSec = [double]$d } }
        }
        if ($raw.Count) {
            $episodes = @((Get-SeriesTitleClassification -Titles $raw).Items | Where-Object { $_.Kind -eq 'Episode' })
            $unnamed += $episodes.Count
            $lengths += @($episodes | ForEach-Object { $_.DurationSec })
        }
    }
    $typical = Get-Median -Values $lengths
    return [pscustomobject]@{ TypicalSec = $(if ($typical) { [double]$typical } else { 0 }); Unnamed = $unnamed }
}

# Runs every unit under -Root through Invoke-SeriesEpisodeRename, in season then disc
# order. Dry run (no -Apply): shows each folder's planned names and changes nothing.
# Episode numbers continue across the discs of a season - from the earlier discs' renamed
# files / manifests when they are already renamed, and from the plan itself when they are
# only planned (a dry run, or an apply that was declined for an earlier disc).
function Invoke-SeriesRetroRename {
    param(
        [Parameter(Mandatory)][string]$Root,
        [string]$Title = "",
        [int]$Season = 0,
        # Starting episode for the first folder of each season (default: 1).
        [int]$StartEpisode = 0,
        [switch]$Apply,
        # With -Apply: accept every folder's confirmation table without asking.
        [switch]$Yes,
        [switch]$NoTmdb,
        # Wildcard on original file names -> 'Episode'|'Extra'|'Special' (rename-series.ps1
        # -MarkEpisode / -MarkExtra / -MarkSpecial).
        [hashtable]$MarkKinds = @{},
        [string]$HandBrakePath = "",
        [string]$UndoScriptSource = "",
        [scriptblock]$ReadInput = { param($p) Read-Host $p },
        [scriptblock]$GetDuration = $null,
        # Injectable TMDb season lookup (tests); default is the real one.
        [scriptblock]$GetTmdbSeason = $null,
        # Number every episode again, in disc order, ignoring the numbers already in the
        # names (rename-series.ps1 -Renumber). Each disc then starts after the previous
        # disc's planned episodes, never after numbers read from disk (those are what is wrong).
        [switch]$Renumber,
        # Put each episode's own name in its file name (looked up at TVmaze).
        [switch]$EpisodeNames,
        # The TVmaze series to use, when several share the title.
        [int]$TvMazeId = 0,
        # Folders running rips are saving into: left out, as are the later discs of that season.
        [string[]]$Busy = @()
    )

    $units = @(Get-SeriesRenameUnits -Root $Root -Title $Title -Season $Season)
    $looseMove = $null
    if ($units.Count -eq 0) {
        $empty = [pscustomobject]@{ Units = 0; Planned = 0; Renamed = 0; Skipped = 0; Declined = 0; Results = @(); Locked = @() }
        $loose = @(Get-SeriesLooseVideoFiles -Root $Root)
        if ($loose.Count -eq 0) {
            Write-Host "No Season / DiscN folders found under $Root" -ForegroundColor Yellow
            return $empty
        }
        $inside = (Resolve-Path -LiteralPath $Root).ProviderPath.TrimEnd('\') + '\'
        if (@($Busy | Where-Object { $_ -and ($_.TrimEnd('\') + '\').StartsWith($inside, [StringComparison]::OrdinalIgnoreCase) }).Count) {
            # Moving them into a season folder a rip is about to fill would mix the two
            Write-Host "A rip is still saving into $Root. Run this again when it has finished." -ForegroundColor Yellow
            $empty | Add-Member LeftOut @([pscustomobject]@{ Folder = $inside.TrimEnd('\'); Why = 'Ripping' })
            return $empty
        }
        # A series folder holding the episodes itself: offer to treat it as one season,
        # which means a "Season N" folder (Season 1 unless -Season says otherwise).
        $seasonNo = if ($Season -gt 0) { $Season } else { 1 }
        $seasonDir = Join-Path ((Resolve-Path -LiteralPath $Root).ProviderPath) "Season $seasonNo"
        $t = if ($Title) { $Title } else { Split-Path ((Resolve-Path -LiteralPath $Root).ProviderPath) -Leaf }
        Write-Host "No Season / DiscN folders found under $Root, but it holds $($loose.Count) video file(s) directly." -ForegroundColor Yellow
        Write-Host "To rename them as a single series they need a season folder: they will be moved into" -ForegroundColor Yellow
        Write-Host "  $seasonDir" -ForegroundColor Yellow
        Write-Host ("and named {0}-{1}-E##. Not a single series, or not season {2}? Answer n and pass -Season N, or make the Season folders yourself." -f $t, (Get-SeriesSeasonTag $seasonNo), $seasonNo) -ForegroundColor Yellow
        if ($Apply) {
            $ok = [bool]$Yes
            if (-not $ok) {
                $answer = & $ReadInput "Continue as Season $seasonNo? [y]es / [N]o (default)"
                $ok = ($null -ne $answer -and "$answer".Trim() -match '^(?i)y(es)?$')
            }
            if (-not $ok) {
                Write-Host "Nothing moved or renamed." -ForegroundColor Gray
                $empty.Declined = 1
                return $empty
            }
            New-Item -ItemType Directory -Path $seasonDir -Force | Out-Null
            $moved = @()
            foreach ($f in $loose) {
                $target = Join-Path $seasonDir $f.Name
                try {
                    if (Test-Path -LiteralPath $target) { throw "already exists: $target" }
                    Move-Item -LiteralPath $f.FullName -Destination $target -ErrorAction Stop
                    Write-Log "MOVED $($f.FullName) -> $target"
                    $moved += $f.Name
                } catch {
                    # Numbering the others without it would give them wrong numbers: put them back
                    Write-Host "Could not move $($f.Name) into $seasonDir ($($_.Exception.Message)). Nothing was renamed." -ForegroundColor Red
                    foreach ($name in $moved) {
                        try { Move-Item -LiteralPath (Join-Path $seasonDir $name) -Destination (Join-Path $Root $name) -ErrorAction Stop }
                        catch { Write-Host "  $name is still in $seasonDir ($($_.Exception.Message))" -ForegroundColor Red }
                    }
                    if (-not (Get-ChildItem -LiteralPath $seasonDir -Force | Select-Object -First 1)) { Remove-Item -LiteralPath $seasonDir -ErrorAction SilentlyContinue }
                    $empty.Locked = @([pscustomobject]@{ Folder = (Resolve-Path -LiteralPath $Root).ProviderPath; Name = $f.Name; Kind = '' })
                    return $empty
                }
            }
            Write-Host "Moved $($moved.Count) file(s) into $seasonDir" -ForegroundColor Green
            $units = @(Get-SeriesRenameUnits -Root $Root -Title $Title -Season $Season)
        } else {
            # Dry run: plan them where they are, as season N; nothing moves.
            Write-Host "Dry run: files are NOT moved; with -Apply you will be asked to confirm the move first." -ForegroundColor Cyan
            $units = @([pscustomobject]@{ Directory = (Resolve-Path -LiteralPath $Root).ProviderPath; Title = $t; Season = $seasonNo; Disc = 0; SeasonDir = $Root })
        }
    }

    $split = Split-SeriesUnitsByBusy -Units $units -Busy $Busy
    $units = @($split.Units)
    foreach ($x in $split.LeftOut) {
        $because = if ($x.Why -eq 'Ripping') { "a rip is still saving into it" } else { "its episode numbers depend on an earlier disc that is still being ripped" }
        Write-Host "Left out: $($x.Folder) - $because." -ForegroundColor Yellow
    }

    $mode = if ($Apply) { "APPLY" } else { "DRY RUN - nothing will be renamed (add -Apply to rename)" }
    Write-Host "`n$mode" -ForegroundColor $(if ($Apply) { 'Yellow' } else { 'Cyan' })
    Write-Host "$($units.Count) folder(s) to process under $Root" -ForegroundColor Gray

    $nextBySeason = @{}
    $startUsed = @{}
    $plannedSpecials = @()
    $tmdbBySeason = @{}
    $showByTitle = @{}
    $namesBySeason = @{}
    $lookup = $null
    $results = @()
    foreach ($u in $units) {
        $seasonText = if ($u.Season -gt 0) { "Season $($u.Season)" } else { "no season (S01)" }
        Write-Host "`n=== $($u.Title) - $seasonText - $(Split-Path $u.Directory -Leaf) ===" -ForegroundColor Cyan
        Write-Host "  $($u.Directory)" -ForegroundColor Gray

        # Season 0 is named S01, so it shares S01's numbering.
        $key = "$([math]::Max(1, $u.Season))"
        $start = 0
        $fromWhere = ""
        if ($nextBySeason.ContainsKey($key)) { $start = $nextBySeason[$key]; $fromWhere = "continuing after the previous folder" }
        if ($u.Disc -ge 2 -and -not $Renumber) {
            $suggested = Get-SuggestedStartEpisode -SeasonDir $u.SeasonDir -Disc $u.Disc
            if ($suggested -and [int]$suggested -gt $start) { $start = [int]$suggested; $fromWhere = "after the episodes on earlier discs" }
        }
        $earlier = $null
        if ($u.Disc -ge 2) {
            $earlier = Get-SeriesEarlierDiscEpisodes -SeasonDir $u.SeasonDir -Disc $u.Disc -Title $u.Title -Season $u.Season -GetDuration $GetDuration
            # Earlier discs not named yet, and not part of this run: count their episodes
            if ($earlier.Unnamed -gt 0 -and -not $nextBySeason.ContainsKey($key) -and -not $Renumber) {
                $start = [math]::Max(1, $start) + $earlier.Unnamed
                $fromWhere = "after $($earlier.Unnamed) episode(s) on earlier discs that have no names yet"
            }
        }
        if ($StartEpisode -ge 1 -and -not $startUsed.ContainsKey($key)) {
            # Said on the command line: wins for the first folder of each season, even over
            # earlier discs (an episode missing from the rip leaves a gap they cannot know).
            $start = $StartEpisode
            $fromWhere = "-StartEpisode"
        }
        $startUsed[$key] = $true
        if ($start -eq 0) {
            $start = 1
            if ($u.Disc -ge 2 -and -not $Renumber) {
                Write-Host "  WARNING: no episodes found on earlier discs - numbering starts at E01. Pass -StartEpisode N if this disc continues a season." -ForegroundColor Yellow
            }
        }
        if ($fromWhere) { Write-Host ("  Starting at E{0:D2} ({1})" -f $start, $fromWhere) -ForegroundColor Gray }

        $tmdb = $null
        if (-not $NoTmdb) {
            if (-not $tmdbBySeason.ContainsKey($key)) {
                $tmdbBySeason[$key] = if ($GetTmdbSeason) { & $GetTmdbSeason $u.Title $u.Season } else { Get-SeriesTmdbSeason -Title $u.Title -Season $u.Season }
            }
            $tmdb = $tmdbBySeason[$key]
        }

        $names = @{}
        $seasonInfo = $null
        if ($EpisodeNames) {
            if (-not $showByTitle.ContainsKey($u.Title)) {
                $imdb = if ($u.Directory -match '\[imdbid-(tt\d+)\]') { $Matches[1] } else { "" }
                $showByTitle[$u.Title] = Find-TvMazeShow -Title $u.Title -ImdbId $imdb -ShowId $TvMazeId
            }
            $lookup = $showByTitle[$u.Title]
            if ($lookup.Show) {
                $namesKey = "$($lookup.Show.Id) $key"
                if (-not $namesBySeason.ContainsKey($namesKey)) {
                    try {
                        $namesBySeason[$namesKey] = Get-TvMazeSeason -ShowId $lookup.Show.Id -Season $u.Season
                        $lookup.Message = if ($namesBySeason[$namesKey].Names.Count) { "Episode names: $($lookup.Show.Text), from TVmaze." } else { "No episode names: TVmaze has none for season $key of $($lookup.Show.Text)." }
                    } catch {
                        $namesBySeason[$namesKey] = [pscustomobject]@{ Names = @{}; Count = 0; SlotSec = 0 }
                        $lookup.Message = "No episode names: TVmaze could not be asked ($($_.Exception.Message))."
                    }
                }
                $seasonInfo = $namesBySeason[$namesKey]
                $names = $seasonInfo.Names
            }
            Write-Host "  $($lookup.Message)" -ForegroundColor $(if ($names.Count) { 'Gray' } else { 'Yellow' })
            if (-not $lookup.Show) { foreach ($c in $lookup.Choices) { Write-Host "    -TvMazeId $($c.Id)   $($c.Text)" -ForegroundColor Yellow } }
        }

        $renameArgs = @{
            EpisodeNames     = $names
            Directory        = $u.Directory
            Title            = $u.Title
            Season           = $u.Season
            StartEpisode     = $start
            TmdbSeason       = $tmdb
            HandBrakePath    = $HandBrakePath
            UndoScriptSource = $UndoScriptSource
            ReadInput        = $ReadInput
            AutoAccept       = [bool]$Yes
            DryRun           = (-not $Apply)
            GroupOf          = ${function:Get-DiscNumberFromFileName}
            MarkKinds        = $MarkKinds
            ReservedSpecials = [int[]]$plannedSpecials
            Renumber         = [bool]$Renumber
        }
        if ($seasonInfo) { $renameArgs.SeasonEpisodeCount = $seasonInfo.Count }
        # The earlier discs' episodes are the best measure. The broadcast slot only helps on a
        # later disc: disc 1 holds episodes, and its own lengths say more than the slot.
        if ($earlier -and $earlier.TypicalSec -gt 0) { $renameArgs.TypicalSec = $earlier.TypicalSec }
        elseif ($u.Disc -ge 2 -and $seasonInfo -and $seasonInfo.SlotSec -gt 0) { $renameArgs.TypicalSec = $seasonInfo.SlotSec; $renameArgs.TypicalIsSlot = $true }
        if ($GetDuration) { $renameArgs.GetDuration = $GetDuration }
        $r = Invoke-SeriesEpisodeRename @renameArgs
        $results += [pscustomobject]@{ Unit = $u; Result = $r }

        # Carry numbering forward: planned (not skipped) episodes plus anything already renamed.
        $planMax = 0
        foreach ($p in @($r.Plan | Where-Object { $_.Kind -eq 'Episode' -and (-not $_.Skip -or $_.Unchanged) })) {
            $m = [regex]::Match($p.NewName, '-E(\d+)(?: - .+)?\.[^.\\]+$')
            if ($m.Success -and [int]$m.Groups[1].Value -gt $planMax) { $planMax = [int]$m.Groups[1].Value }
        }
        foreach ($p in @($r.Plan | Where-Object { $_.Kind -eq 'Special' -and -not $_.Skip })) {
            $sm = [regex]::Match($p.NewName, '-S00-E(\d+)(?: - .+)?\.[^.\\]+$')
            if ($sm.Success) { $plannedSpecials += [int]$sm.Groups[1].Value }
        }
        $folderMax = if ($Renumber) { 0 } else { Get-SeriesFolderMaxEpisode -Directory $u.Directory -Title $u.Title -Season $u.Season }
        $next = [math]::Max($planMax, $folderMax) + 1
        if ($next -gt 1 -and (-not $nextBySeason.ContainsKey($key) -or $next -gt $nextBySeason[$key])) { $nextBySeason[$key] = $next }
    }

    $planned = 0; $renamed = 0; $skipped = 0; $declined = 0; $failed = 0; $locked = @()
    foreach ($x in $results) {
        $planned += @($x.Result.Plan | Where-Object { -not $_.Skip }).Count
        $renamed += [int]$x.Result.Renamed
        $skipped += [int]$x.Result.Skipped
        if ($x.Result.DryRun) { $skipped += @($x.Result.Plan | Where-Object { $_.Skip -and -not $_.Unchanged }).Count }
        if ($x.Result.Declined) { $declined++ }
        if ($x.Result.Failed) { $failed++ }
        foreach ($p in $x.Result.Locked) { $locked += [pscustomobject]@{ Folder = $x.Unit.Directory; Name = $p.OriginalName; Kind = $p.Kind } }
    }
    Write-Host ""
    if ($Apply) {
        $tail = ""
        if ($skipped) { $tail += ", skipped $skipped" }
        if ($locked.Count) { $tail += ", $($locked.Count) NOT renamed because another program has them open" }
        if ($declined) { $tail += ", $declined folder(s) declined" }
        if ($failed) { $tail += ", $failed folder(s) NOT renamed (manifest could not be written)" }
        Write-Host "Done: renamed $renamed file(s) in $($units.Count) folder(s)$tail." -ForegroundColor $(if ($locked.Count -or $failed) { 'Yellow' } else { 'Green' })
    } else {
        $tail = if ($skipped) { " ($skipped would be skipped - target exists)" } else { "" }
        Write-Host "Dry run complete: $planned file(s) would be renamed in $($units.Count) folder(s)$tail. Nothing was changed." -ForegroundColor Cyan
        Write-Host "Re-run with -Apply to rename; each folder gets rename-manifest.csv + undo-rename.ps1 first." -ForegroundColor Gray
    }
    return [pscustomobject]@{ Units = $units.Count; Planned = $planned; Renamed = $renamed; Skipped = $skipped; Declined = $declined; Results = $results; Names = $lookup; LeftOut = @($split.LeftOut); Locked = $locked }
}
