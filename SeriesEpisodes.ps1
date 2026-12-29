# SeriesEpisodes.ps1 - plain -Series episode numbering, extras classification,
# rename manifest and optional TMDb season lookup.
#
# Dot-sourced by both rip-disc.ps1 and continue-rip.ps1 (same pattern as
# Load-Config.ps1), so a resumed rip names episodes exactly like the original run
# would have. Genre series (-Series plus -Documentary etc.) does NOT use this file -
# it keeps its own numbering and move-up logic in Step 3 of each script.
#
# Final names (episodes stay in the per-disc DiscN folder):
#   episodes: <Series>\Season 2\Disc1\<Title>-S02-E05.mkv
#   extras:   <Series>\Season 0\<Title>-S02-D1-Extra01.mkv (or -Extra01-<TheDiscDB name>)
#   specials: <Series>\Season 0\<Title>-S00-E01.mkv         (feature-length one-offs)
# With no -Season the season tag falls back to S01.
#
# Extras go in ONE "Season 0" folder at series level, alongside the Season folders -
# Jellyfin did not pick up the earlier DiscN\extras\ (PR #143), and reads a series-level
# "Season 0" (or "Specials") folder as Season 00. The user chose "Season 0" on 2026-10-06. Every disc of every season shares that folder, so an
# extra's name carries its season AND disc (-S02-D1-): Extra## is numbered per disc, and
# the disc part keeps two discs' -Extra01 apart. Concurrent rips of different discs only
# ever create distinct names there, and renames never overwrite. The manifest stays in
# the DiscN folder, recording each extra's path relative to it (..\..\Season 0\<name>).

# Series-level folder for extras. Must match undo-rename.ps1's NewName whitelist.
$script:SeriesExtrasFolder = 'Season 0'
# What PR #152 called it. Still read (numbers stay reserved) and still accepted by
# undo-rename.ps1, but nothing new is written there.
$script:SeriesLegacySpecialsFolder = 'Specials'
# Where PR #143 put extras (DiscN\extras\). Still read so extras moved there by an older
# run keep their numbers, and still accepted by undo-rename.ps1 for older manifests.
$script:SeriesLegacyExtrasFolder = 'extras'

# The "Season 0" folder for a folder of episodes, as a path RELATIVE to it: up past DiscN,
# then up past Season N, to the series folder. "..\..\Season 0" for Season N\DiscN,
# "..\Season 0" for a DiscN or Season N folder directly under the series. A folder that
# is itself "Season 0" is not counted as a Season level (it is the target, not a season).
function Get-SeriesSpecialsRelativeDir {
    param([string]$Directory, [string]$Folder = $script:SeriesExtrasFolder)
    $dir = $Directory.TrimEnd('\', '/')
    $ups = 0
    if ((Split-Path $dir -Leaf) -match '^Disc\s*\d+$') { $dir = Split-Path $dir -Parent; $ups++ }
    # Same season-folder forms rename-series.ps1 accepts: Season 2, Series 1, <Title>-Series 1, <Title> S1.
    if ($dir -and (Split-Path $dir -Leaf) -match '(?i)(?:^|[\s\-_.])(?:(?:series|season)\s*|s)([1-9]\d*|0+[1-9]\d*)$') { $ups++ }
    $prefix = ('..\' * $ups)
    return "$prefix$Folder"
}

# Disc number from a DiscN folder name, 0 when the folder is not a DiscN folder (a Season
# folder that holds the files itself) - the name then has no -D# part.
function Get-SeriesDiscFromDirectory {
    param([string]$Directory)
    if ((Split-Path $Directory.TrimEnd('\', '/') -Leaf) -match '^Disc\s*(\d+)$') { return [int]$Matches[1] }
    return 0
}

# ---------------------------------------------------------------------------
# Naming
# ---------------------------------------------------------------------------

# A special: a one-off much longer than the episodes (a pilot film, a Christmas special,
# the play a series grew out of). Jellyfin reads <Title>-S00-E## in the series-level
# Season 0 folder as Season 00, episode ##.
function Get-SeriesSpecialFileName {
    param([string]$Title, [int]$Special, [string]$Extension)
    return "{0}-S00-E{1:D2}{2}" -f $Title, $Special, $Extension
}

# Special numbers already used in a Season 0 / Specials folder for this title.
function Get-SeriesTakenSpecials {
    param([string]$SpecialsDir, [string]$Title)
    if (-not (Test-Path -LiteralPath $SpecialsDir -PathType Container)) { return @() }
    $pattern = '^' + [regex]::Escape($Title) + '-S00-E(\d+)(?: - [^\\/]+)?\.(?:mp4|mkv)$'
    return @(Get-ChildItem -LiteralPath $SpecialsDir -File | Where-Object { $_.Name -match $pattern } |
        ForEach-Object { [int]([regex]::Match($_.Name, $pattern).Groups[1].Value) })
}

function Get-SeriesSeasonTag {
    param([int]$Season)
    # No -Season: fall back to S01 rather than omit the tag, so every file matches the
    # one documented <Title>-S##-E## shape and Jellyfin always sees a season.
    if ($Season -gt 0) { return "S{0:D2}" -f $Season }
    return "S01"
}

function Get-SeriesEpisodeFileName {
    param([string]$Title, [int]$Season, [int]$Episode, [string]$Extension, [string]$EpisodeName = "")
    # The episode's own name goes last: <Title>-S01-E05 - Barbarossa.mp4
    $suffix = if ($EpisodeName) { " - $EpisodeName" } else { "" }
    return "{0}-{1}-E{2:D2}{3}{4}" -f $Title, (Get-SeriesSeasonTag $Season), $Episode, $suffix, $Extension
}

function Get-SeriesExtraFileName {
    param([string]$Title, [int]$Season, [int]$Extra, [string]$Extension, [string]$Label = "", [int]$Disc = 0)
    # -Label is TheDiscDB's published name for the extra (already made filename-safe by
    # Get-SeriesExtraLabel). It goes AFTER the number, so sorting and uniqueness are
    # still decided by D#-Extra## alone: <Title>-S02-D1-Extra01-Making Of.mkv
    # -Disc 0 (files not in a DiscN folder) leaves the -D# part out.
    $suffix = if ($Label) { "-$Label" } else { "" }
    $discPart = if ($Disc -gt 0) { "D$Disc-" } else { "" }
    return "{0}-{1}-{2}Extra{3:D2}{4}{5}" -f $Title, (Get-SeriesSeasonTag $Season), $discPart, $Extra, $suffix, $Extension
}

# Turns a published extra name into something safe to put in a filename: characters
# Windows forbids (\ / : * ? " < > |) and control characters become spaces, runs of
# whitespace collapse, leading/trailing spaces, dots and hyphens go (Windows silently
# strips trailing dots/spaces), and the result is capped at -MaxLength characters,
# cut at a word boundary where possible. Returns "" when nothing usable is left.
function Get-SeriesExtraLabel {
    param([string]$Name, [int]$MaxLength = 50)
    if ([string]::IsNullOrWhiteSpace($Name)) { return "" }
    $label = $Name -replace '[\\/:*?"<>|\x00-\x1F\x7F]', ' '
    $label = ($label -replace '\s+', ' ').Trim(' ', '.', '-')
    if ($label.Length -gt $MaxLength) {
        $cut = $label.Substring(0, $MaxLength)
        $lastSpace = $cut.LastIndexOf(' ')
        if ($lastSpace -ge [int]($MaxLength / 2)) { $cut = $cut.Substring(0, $lastSpace) }
        $label = $cut.Trim(' ', '.', '-')
    }
    return $label
}

# Regex matching a file already in the final shape for this title and season. Used to
# leave already-renamed files alone (e.g. re-running organize after a failure part-way
# through) and to reserve their numbers so nothing is ever numbered twice. Extras may
# carry a disc part (-D2-, absent on PR #143-era names) and a TheDiscDB name after the
# number (-Extra01-Making Of).
function Get-SeriesNamePattern {
    param([string]$Title, [int]$Season)
    $tag = Get-SeriesSeasonTag $Season
    return '^' + [regex]::Escape($Title) + '-' + $tag + '-(?:E(?<ep>\d+)(?<name> - [^\\/]+)?|(?:D(?<disc>\d+)-)?Extra(?<extra>\d+)(?:-[^\\/]+)?)\.(?:mp4|mkv)$'
}

# ---------------------------------------------------------------------------
# Starting episode (prompted at the start of the run for Disc 2+)
# ---------------------------------------------------------------------------

function Test-ShouldPromptStartEpisode {
    param(
        [switch]$Series,
        [switch]$GenreSeries,
        [switch]$Extras,
        [int]$Disc = 1,
        [switch]$StartEpisodeExplicit
    )
    # Only plain -Series, only Disc 2+, and only when the user has not already said
    # where numbering starts. Disc 1 keeps the old behaviour (start at -StartEpisode,
    # default 1) with no prompt; genre series has its own auto-detection.
    return [bool]($Series -and -not $GenreSeries -and -not $Extras -and $Disc -ge 2 -and -not $StartEpisodeExplicit)
}

# Highest episode number already on an EARLIER disc of this season, plus one. Reads
# both the renamed files and any rename-manifest.csv in sibling DiscN folders (also
# "Disc N" and "<Show>-Disc N", as older rips named them).
# Returns $null when nothing can be inferred.
function Get-SuggestedStartEpisode {
    param([string]$SeasonDir, [int]$Disc)

    if ([string]::IsNullOrWhiteSpace($SeasonDir) -or -not (Test-Path -LiteralPath $SeasonDir)) { return $null }

    $max = 0
    $discDirs = @(Get-ChildItem -LiteralPath $SeasonDir -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '(?i)(?:^|[\s\-_.])disc\s*(\d+)$' -and [int]$Matches[1] -lt $Disc })

    foreach ($dir in $discDirs) {
        $names = @(Get-ChildItem -LiteralPath $dir.FullName -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        $manifest = Join-Path $dir.FullName 'rename-manifest.csv'
        if (Test-Path -LiteralPath $manifest) {
            try {
                $names += @(Import-Csv -LiteralPath $manifest | Where-Object { $_.Kind -notin @('Extra', 'Special') } | ForEach-Object { $_.NewName })
            } catch { }
        }
        foreach ($name in $names) {
            if ($name -match '-S\d+-E(\d+)(?: - [^\\/]+)?\.(?:mp4|mkv)$') {
                $n = [int]$Matches[1]
                if ($n -gt $max) { $max = $n }
            }
        }
    }

    if ($max -gt 0) { return $max + 1 }
    return $null
}

# Earlier discs of this series that exist but have no numbered episodes yet: still being
# ripped or encoded in the staging folder, or in the final folder but not renamed (e.g.
# Disc 1 ripped without a season into <Series>\Disc1). 2026-11-29: Disc 2 of Fred Dibnah
# was asked "type the number" with no hint while Disc 1 was still encoding in C:\Video,
# and the user typed 1, a clash with Disc 1's E01. -Roots are the folders to look in
# (final season folder, final series folder, staging folders). Returns the disc folders
# found, nearest disc first.
function Get-EarlierSeriesDiscFolders {
    param([string[]]$Roots = @(), [int]$Disc)
    $found = @(foreach ($root in @($Roots | Where-Object { $_ } | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue | Where-Object {
            $_.Name -match '(?i)(?:^|[\s\-_.])disc\s*(\d+)$' -and [int]$Matches[1] -lt $Disc -and [int]$Matches[1] -ge 1
        } | ForEach-Object {
            $null = $_.Name -match '(?i)disc\s*(\d+)$'
            [pscustomobject]@{ Disc = [int]$Matches[1]; Path = $_.FullName }
        }
    })
    return @($found | Sort-Object -Property @{ Expression = 'Disc'; Descending = $true }, Path)
}

function Read-StartEpisode {
    param(
        [int]$Disc,
        $Suggested = $null,
        # Injectable so tests can drive the prompt without a console.
        [scriptblock]$ReadInput = { param($p) Read-Host $p }
    )

    $prompt = if ($Suggested) { "Starting episode number for Disc $Disc [$Suggested]" } else { "Starting episode number for Disc $Disc" }
    for ($attempt = 1; $attempt -le 20; $attempt++) {
        $answer = & $ReadInput $prompt
        if ($null -eq $answer) {
            # Non-interactive input: take the suggestion if there is one, otherwise stop
            # rather than spin forever.
            if ($Suggested) { return [int]$Suggested }
            throw "No input available for the starting episode number - pass -StartEpisode N on the command line."
        }
        $answer = "$answer".Trim()
        if ($answer -eq '' -and $Suggested) { return [int]$Suggested }
        if ($answer -match '^\d+$' -and [int]$answer -ge 1) { return [int]$answer }
        Write-Host "Please enter a whole number of 1 or more." -ForegroundColor Red
    }
    throw "No valid starting episode number entered - pass -StartEpisode N on the command line."
}

# Non-interactive answer to the start-episode question (continue-rip.ps1 -Yes): the
# suggested default when there is one (TheDiscDB's first episode, or the next number
# after earlier discs), otherwise -Fallback (the current -StartEpisode, normally 1) -
# a non-interactive run must not stop to ask. Returns the number and a one-line reason
# for the log, flagged when it is only the fallback.
function Get-AutoStartEpisode {
    param($Suggested = $null, [int]$Fallback = 1, [string]$SuggestedFrom = "suggested default")
    if ($Suggested -and [int]$Suggested -ge 1) {
        return [pscustomobject]@{ Episode = [int]$Suggested; Reason = "$SuggestedFrom (-Yes, not asked)"; IsGuess = $false }
    }
    $n = [math]::Max(1, $Fallback)
    return [pscustomobject]@{ Episode = $n; Reason = "no suggestion available - defaulted to E{0:D2} (-Yes, not asked) - check the names" -f $n; IsGuess = $true }
}

# ---------------------------------------------------------------------------
# Durations
# ---------------------------------------------------------------------------

function ConvertFrom-HandBrakeScanDuration {
    param([string[]]$Lines)
    foreach ($line in $Lines) {
        if ("$line" -match '\+\s*duration:\s*(\d+):(\d{2}):(\d{2})') {
            return ([int]$Matches[1] * 3600) + ([int]$Matches[2] * 60) + [int]$Matches[3]
        }
    }
    return $null
}

# Reads a video file's running time in seconds. The disc has already been ejected by
# Step 3, so durations come from the encoded files themselves (the encode keeps the
# title's running time). Windows' own property system first (fast, no extra tools),
# then a HandBrakeCLI scan. Returns $null when neither works.
function Get-VideoDurationSeconds {
    param([string]$Path, [string]$HandBrakePath = "")

    try {
        $shell = New-Object -ComObject Shell.Application
        $folder = $shell.Namespace((Split-Path -Parent $Path))
        if ($folder) {
            $item = $folder.ParseName((Split-Path -Leaf $Path))
            if ($item) {
                # System.Media.Duration is in 100-nanosecond units and locale-independent.
                $ticks = $item.ExtendedProperty('System.Media.Duration')
                if ($ticks -and [double]$ticks -gt 0) { return [math]::Round([double]$ticks / 1e7) }
            }
        }
    } catch { }

    if ($HandBrakePath -and (Test-Path -LiteralPath $HandBrakePath)) {
        try {
            $scan = & $HandBrakePath --scan -i $Path 2>&1 | ForEach-Object { "$_" }
            $seconds = ConvertFrom-HandBrakeScanDuration -Lines $scan
            if ($seconds) { return $seconds }
        } catch { }
    }
    return $null
}

function Format-SeriesDuration {
    param($Seconds)
    if ($null -eq $Seconds -or $Seconds -le 0) { return "?" }
    $ts = [TimeSpan]::FromSeconds([double]$Seconds)
    if ($ts.TotalHours -ge 1) { return "{0}:{1:D2}:{2:D2}" -f [int][math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds }
    return "{0}:{1:D2}" -f $ts.Minutes, $ts.Seconds
}

function Get-Median {
    param([double[]]$Values)
    $sorted = @($Values | Sort-Object)
    if ($sorted.Count -eq 0) { return $null }
    $mid = [int][math]::Floor($sorted.Count / 2)
    if ($sorted.Count % 2 -eq 1) { return [double]$sorted[$mid] }
    return ([double]$sorted[$mid - 1] + [double]$sorted[$mid]) / 2
}

# Episode number written in a file name by whoever named it before - "S04E21",
# "S01 Ep02", "s1.e3", "S02 Episode 4", "4x21" - as @{ Season; Episode }, or $null.
# The S / x forms must stand alone (not inside a word), so MakeMKV names (title_t00),
# "Disc 2" and "Series 2" tokens never match.
function Get-SeriesEpisodeFromFileName {
    param([string]$Name)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($Name)
    if ($base -match '(?i)(?<![a-z0-9])s(?<s>\d{1,2})[\s._-]*e(?:p(?:isode)?)?[\s._-]*(?<e>\d{1,3})(?![a-z0-9])') {
        return @{ Season = [int]$Matches['s']; Episode = [int]$Matches['e'] }
    }
    if ($base -match '(?i)(?<![a-z0-9])(?<s>\d{1,2})x(?<e>\d{2,3})(?![a-z0-9])') {
        return @{ Season = [int]$Matches['s']; Episode = [int]$Matches['e'] }
    }
    return $null
}

# ---------------------------------------------------------------------------
# Episode / extra classification
# ---------------------------------------------------------------------------

# Decides which titles on a disc are episodes and which are extras, and numbers them.
#
#   1. Play-all / composite: with 3+ titles, a title whose length is 70-130% of the sum
#      of the others is an extra (same threshold as the Step 2 composite check).
#   2. With TMDb season data: each title is compared with the published runtime of the
#      episode it would become (E<next>), within max(15%, 3 min). A match is an
#      episode. A title under 60% of that runtime is an extra and does not use up the
#      episode number. Anything else stays an episode but is flagged as a mismatch.
#   3. Without TMDb data (no key, no match, offline) or beyond the season's last
#      episode: the median heuristic - under 60% of the median title length is an extra.
#   Either way, a title at least 1.6x the expected length (TMDb runtime, else the median)
#   stays an episode but is flagged as a possible SPECIAL (S00). It is never made one
#   automatically: a double episode looks the same by length. Specials come only from
#   the prompt's edit (2s) or rename-series.ps1 -MarkSpecial (-Overrides 'Special').
#   4. A title with no readable duration stays an episode, flagged.
#
# TheDiscDB comes before all of that: -DiscDbMap (OriginalName -> TheDiscDB title, from
# Get-DiscDbTitleMatches) gives a file its published episode number, or marks it as a
# named extra. Its episode numbers are reserved up front so the sequential numbering of
# any file TheDiscDB does not cover skips them. A TheDiscDB episode number that is
# already taken falls back to the steps above instead of being used twice.
#
# Next come episode numbers already in the file names (Get-SeriesEpisodeFromFileName:
# "S04E21", "S01 Ep02"): such a file is an episode with that number, so a missing
# episode leaves a gap instead of shifting every later number down. Used only when the
# name's season matches -Season, the number is free, and no other file in the folder
# claims it - otherwise the file is numbered in sequence and flagged. These numbers are
# reserved up front too, so files without one fill the numbers left over.
#
# -Overrides (OriginalName -> 'Episode'|'Extra'|'Special') comes from the confirmation prompt's
# edit option and always wins. Numbers in -TakenEpisodes / -TakenExtras (files already
# renamed in this folder) are skipped so nothing is numbered twice.
function Get-SeriesTitleClassification {
    param(
        [object[]]$Titles = @(),
        [int]$StartEpisode = 1,
        [object[]]$TmdbEpisodes = @(),
        [int]$TmdbEpisodeCount = 0,
        [int[]]$TakenEpisodes = @(),
        [int[]]$TakenExtras = @(),
        # S00 numbers already used in the Season 0 folder (or planned by an earlier folder).
        [int[]]$TakenSpecials = @(),
        [hashtable]$Overrides = @{},
        [switch]$AllExtras,
        [hashtable]$DiscDbMap = @{},
        # Name -> disc number, when one folder holds several discs' files (older rips).
        # The play-all check then runs per disc, since each disc has its own play-all.
        [hashtable]$Groups = @{},
        # The season the files are being named for - a TheDiscDB title from a different
        # season is still used, but flagged for checking.
        [int]$Season = 0,
        # rename-series.ps1 -Renumber: episode numbers in the file names are ignored (they
        # are the wrong numbers being fixed), so files are numbered in order from -StartEpisode.
        [switch]$IgnoreNameNumbers,
        # How long this season's episodes are, known from its earlier discs or (-TypicalIsSlot)
        # from the broadcast slot at TVmaze. A disc of clips says nothing about that itself.
        [double]$TypicalSec = 0,
        [switch]$TypicalIsSlot,
        # Episodes in the season (TVmaze); 0 = not known. An episode-length title past the last
        # one is a special.
        [int]$SeasonEpisodeCount = 0,
        [double]$ShortRatio = 0.6,
        [double]$LongRatio = 1.6,
        [double]$TolerancePct = 0.15,
        [double]$ToleranceMinSec = 180
    )
    if (-not $DiscDbMap) { $DiscDbMap = @{} }
    if (-not $Overrides) { $Overrides = @{} }
    if (-not $Groups) { $Groups = @{} }

    $items = @(foreach ($t in $Titles) {
        $d = if ($null -ne $t.DurationSec -and [double]$t.DurationSec -gt 0) { [double]$t.DurationSec } else { $null }
        [pscustomobject]@{
            Name          = $t.Name
            DurationSec   = $d
            Kind          = $null
            EpisodeNumber = $null
            ExtraNumber   = $null
            SpecialNumber = $null
            ExpectedSec   = $null
            Note          = ""
            Mismatch      = $false
            # Where the episode/extra decision came from: TheDiscDB, TMDb, Length
            # (median / play-all heuristics), You (edited at the prompt), -Extras, or
            # '-' (no duration to go on).
            Source        = ""
            # TheDiscDB's published name for an extra, filename-safe; "" otherwise.
            Label         = ""
        }
    })

    # --- 1. play-all / composite ---
    $known = @($items | Where-Object { $null -ne $_.DurationSec })
    foreach ($group in @($known | Group-Object { "$($Groups[$_.Name])" })) {
        $members = @($group.Group)
        if ($members.Count -lt 3) { continue }
        $largest = $members | Sort-Object DurationSec -Descending | Select-Object -First 1
        # Two episodes and a short clip (44, 44, 5) also add up: a real play-all is far longer
        # than the longest title it plays.
        $second = ($members | Where-Object { $_ -ne $largest } | Measure-Object -Property DurationSec -Maximum).Maximum
        if ($largest.DurationSec -lt ($second * 1.5)) { continue }
        # As long as this season's episodes: it is one, though the clips beside it add up to that
        if ($TypicalSec -gt 0 -and $largest.DurationSec -lt ($TypicalSec * 1.3)) { continue }
        $sumOthers = ($members | Where-Object { $_ -ne $largest } | Measure-Object -Property DurationSec -Sum).Sum
        if ($largest.DurationSec -ge ($sumOthers * 0.7) -and $largest.DurationSec -le ($sumOthers * 1.3)) {
            $largest.Kind = 'Extra'
            $largest.Note = 'play-all / composite (about the sum of the others)'
        }
    }

    $medianSec = Get-Median -Values @($known | Where-Object { $_.Kind -ne 'Extra' } | ForEach-Object { $_.DurationSec })

    if ($TypicalSec -gt 0 -and $null -ne $medianSec -and $medianSec -lt ($TypicalSec * $LongRatio)) {
        # Several titles of about the same length are episodes, whatever the slot was
        $middle = $medianSec
        $alike = @($known | Where-Object { [math]::Abs($_.DurationSec - $middle) -le ($middle * 0.2) }).Count
        if (-not ($TypicalIsSlot -and $alike -ge 3 -and $medianSec -ge ($TypicalSec * 0.4))) { $medianSec = $TypicalSec }
    }

    $runtimeByEpisode = @{}
    foreach ($ep in $TmdbEpisodes) {
        if ($ep -and [int]$ep.Runtime -gt 0) { $runtimeByEpisode[[int]$ep.Number] = [int]$ep.Runtime * 60 }
    }
    $method = if ($runtimeByEpisode.Count -gt 0) { 'TMDb' } elseif ($null -ne $medianSec) { 'Median' } else { 'None' }

    $nextEpisode = [math]::Max(1, $StartEpisode)
    $nextExtra = 1
    $takenEp = @{}; foreach ($n in $TakenEpisodes) { $takenEp[[int]$n] = $true }
    $takenEx = @{}; foreach ($n in $TakenExtras) { $takenEx[[int]$n] = $true }
    $nextSpecial = 1
    $takenSp = @{}; foreach ($n in $TakenSpecials) { $takenSp[[int]$n] = $true }

    # --- 0. TheDiscDB episode numbers, reserved before any sequential numbering ---
    $discDbEpisode = @{}
    if ($DiscDbMap.Count -gt 0 -and -not $AllExtras) {
        $reserved = @{}
        foreach ($item in $items) {
            if ($Overrides.ContainsKey($item.Name)) { continue }
            $dd = $DiscDbMap[$item.Name]
            if (-not $dd -or $dd.ItemType -ne 'Episode' -or $null -eq $dd.Episode -or [int]$dd.Episode -lt 1) { continue }
            $n = [int]$dd.Episode
            if ($takenEp.ContainsKey($n) -or $reserved.ContainsKey($n)) { continue }
            $discDbEpisode[$item.Name] = $n
            $reserved[$n] = $true
        }
        foreach ($n in $reserved.Keys) { $takenEp[$n] = $true }
    }

    # --- 0b. episode numbers already in the file names, also reserved up front ---
    $nameEpisode = @{}
    $nameNote = @{}
    if (-not $AllExtras -and -not $IgnoreNameNumbers) {
        $claims = @{}
        foreach ($item in $items) {
            if ($Overrides.ContainsKey($item.Name) -and $Overrides[$item.Name] -ne 'Episode') { continue }
            # A file looking like a play-all by length is still the episode its name says.
            if ($discDbEpisode.ContainsKey($item.Name)) { continue }
            $fromName = Get-SeriesEpisodeFromFileName $item.Name
            if (-not $fromName -or $fromName.Episode -lt 1) { continue }
            $said = "S{0:D2}E{1:D2}" -f $fromName.Season, $fromName.Episode
            if ($Season -gt 0 -and $fromName.Season -ne $Season) {
                $nameNote[$item.Name] = "file name says $said, not season $Season - check"
            } elseif ($takenEp.ContainsKey($fromName.Episode)) {
                $nameNote[$item.Name] = "file name says $said, already used - check"
            } else {
                if (-not $claims.ContainsKey($fromName.Episode)) { $claims[$fromName.Episode] = @() }
                $claims[$fromName.Episode] += $item.Name
            }
        }
        foreach ($n in $claims.Keys) {
            if ($claims[$n].Count -eq 1) {
                $nameEpisode[$claims[$n][0]] = $n
                $takenEp[$n] = $true
            } else {
                foreach ($name in $claims[$n]) { $nameNote[$name] = "file name says E{0:D2}, as does another file - check" -f $n }
            }
        }
    }

    foreach ($item in $items) {
        while ($takenEp.ContainsKey($nextEpisode)) { $nextEpisode++ }
        $expected = if ($runtimeByEpisode.ContainsKey($nextEpisode)) { $runtimeByEpisode[$nextEpisode] } else { $null }
        $dd = $DiscDbMap[$item.Name]
        $ddExtraLabel = if ($dd -and $dd.ItemType -and $dd.ItemType -ne 'Episode') { Get-SeriesExtraLabel $dd.Name } else { "" }

        if ($Overrides.ContainsKey($item.Name)) {
            $item.Kind = $Overrides[$item.Name]
            $item.Note = 'set by you'
            $item.Source = 'You'
            if ($item.Kind -eq 'Extra') { $item.Label = $ddExtraLabel }
        } elseif ($AllExtras) {
            $item.Kind = 'Extra'
            $item.Note = '-Extras disc'
            $item.Source = '-Extras'
            $item.Label = $ddExtraLabel
        } elseif ($discDbEpisode.ContainsKey($item.Name)) {
            $item.Kind = 'Episode'
            $item.Source = 'TheDiscDB'
            $item.Note = if ($dd.Name) { "TheDiscDB: $($dd.Name)" } else { 'TheDiscDB' }
            if ($Season -gt 0 -and $null -ne $dd.Season -and [int]$dd.Season -ne $Season) {
                $item.Note = "TheDiscDB lists this as S{0:D2}E{1:D2} - check" -f [int]$dd.Season, [int]$dd.Episode
                $item.Mismatch = $true
            }
        } elseif ($dd -and $dd.ItemType -and $dd.ItemType -ne 'Episode') {
            $item.Kind = 'Extra'
            $item.Source = 'TheDiscDB'
            $item.Label = $ddExtraLabel
            $item.Note = "TheDiscDB: $($dd.ItemType)"
        } elseif ($nameEpisode.ContainsKey($item.Name)) {
            # The name wins on the number and the kind; length only adds a flag.
            $item.Kind = 'Episode'
            $item.Source = 'Name'
            $item.Note = ""
            $n = $nameEpisode[$item.Name]
            $typical = if ($runtimeByEpisode.ContainsKey($n)) { $runtimeByEpisode[$n] } else { $medianSec }
            if ($null -ne $item.DurationSec -and $null -ne $typical -and $item.DurationSec -lt ($typical * $ShortRatio)) {
                $item.Note = "short (under 60% of typical {0}) - an extra? - check" -f (Format-SeriesDuration $typical)
                $item.Mismatch = $true
            } elseif ($null -ne $item.DurationSec -and $null -ne $typical -and $item.DurationSec -ge ($typical * $LongRatio)) {
                $item.Note = "much longer than typical {0} - a special? To mark it: [e]dit, then type {{row}}s - check" -f (Format-SeriesDuration $typical)
                $item.Mismatch = $true
            }
        } elseif ($item.Kind -eq 'Extra') {
            # composite, already decided
            $item.Source = 'Length'
        } elseif ($null -eq $item.DurationSec) {
            $item.Kind = 'Episode'
            $item.Note = 'duration unknown - check'
            $item.Mismatch = $true
            $item.Source = '-'
        } elseif ($null -ne $expected) {
            $item.Source = 'TMDb'
            $tolerance = [math]::Max($expected * $TolerancePct, $ToleranceMinSec)
            if ([math]::Abs($item.DurationSec - $expected) -le $tolerance) {
                $item.Kind = 'Episode'
                $item.Note = 'matches TMDb'
            } elseif ($item.DurationSec -ge ($expected * $LongRatio)) {
                $item.Kind = 'Episode'
                $item.Note = "much longer than E{0:D2} (TMDb ~{1}) - a special? To mark it: [e]dit, then type {{row}}s - check" -f $nextEpisode, (Format-SeriesDuration $expected)
                $item.Mismatch = $true
            } elseif ($item.DurationSec -lt ($expected * $ShortRatio)) {
                $item.Kind = 'Extra'
                $item.Note = "too short for E{0:D2} (TMDb ~{1})" -f $nextEpisode, (Format-SeriesDuration $expected)
            } else {
                $item.Kind = 'Episode'
                $item.Note = "differs from TMDb E{0:D2} runtime - check" -f $nextEpisode
                $item.Mismatch = $true
            }
        } else {
            $item.Source = 'Length'
            if ($null -ne $medianSec -and $item.DurationSec -lt ($medianSec * $ShortRatio)) {
                $item.Kind = 'Extra'
                $item.Note = "short (under 60% of typical {0})" -f (Format-SeriesDuration $medianSec)
            } elseif ($SeasonEpisodeCount -gt 0 -and $nextEpisode -gt $SeasonEpisodeCount) {
                $item.Kind = 'Special'
                $item.Note = "the season has only $SeasonEpisodeCount episodes - a special? - check"
                $item.Mismatch = $true
            } elseif ($null -ne $medianSec -and $item.DurationSec -ge ($medianSec * $LongRatio)) {
                $item.Kind = 'Episode'
                $item.Note = "much longer than typical {0} - a special? To mark it: [e]dit, then type {{row}}s - check" -f (Format-SeriesDuration $medianSec)
                $item.Mismatch = $true
            } else {
                $item.Kind = 'Episode'
                if ($TmdbEpisodeCount -gt 0 -and $nextEpisode -gt $TmdbEpisodeCount) {
                    $item.Note = "past TMDb's $TmdbEpisodeCount episodes - check"
                    $item.Mismatch = $true
                }
            }
        }

        # The disc WAS found in TheDiscDB but this episode-length file matched none of
        # its titles - the sequential number it gets is a guess, so say so.
        if ($DiscDbMap.Count -gt 0 -and $item.Kind -eq 'Episode' -and $item.Source -in @('TMDb', 'Length') -and -not $item.Mismatch) {
            $item.Note = (@($item.Note, 'not matched in TheDiscDB - check') | Where-Object { $_ }) -join '; '
            $item.Mismatch = $true
        }
        # A number in the name that could not be used: say why it was numbered in sequence.
        if ($nameNote.ContainsKey($item.Name)) {
            $item.Note = (@($item.Note, $nameNote[$item.Name]) | Where-Object { $_ }) -join '; '
            $item.Mismatch = $true
        }

        if ($item.Kind -eq 'Episode' -and $item.Source -eq 'TheDiscDB') {
            # Published number - does not use up the sequential counter.
            $item.EpisodeNumber = $discDbEpisode[$item.Name]
            $item.ExpectedSec = $dd.DurationSec
        } elseif ($item.Kind -eq 'Episode' -and $nameEpisode.ContainsKey($item.Name)) {
            # Number from the file name (also when set to Episode at the prompt).
            $n = $nameEpisode[$item.Name]
            $item.EpisodeNumber = $n
            $item.ExpectedSec = if ($runtimeByEpisode.ContainsKey($n)) { $runtimeByEpisode[$n] } else { $null }
        } elseif ($item.Kind -eq 'Episode') {
            $item.EpisodeNumber = $nextEpisode
            $item.ExpectedSec = $expected
            $nextEpisode++
        } elseif ($item.Kind -eq 'Special') {
            # Its own S00 sequence - does not use up an episode or an extra number.
            while ($takenSp.ContainsKey($nextSpecial)) { $nextSpecial++ }
            $item.SpecialNumber = $nextSpecial
            $nextSpecial++
        } else {
            if ($item.Source -eq 'TheDiscDB') { $item.ExpectedSec = $dd.DurationSec }
            while ($takenEx.ContainsKey($nextExtra)) { $nextExtra++ }
            $item.ExtraNumber = $nextExtra
            $nextExtra++
        }
    }

    $warnings = @()
    $episodeItems = @($items | Where-Object { $_.Kind -eq 'Episode' })
    if ($TmdbEpisodeCount -gt 0 -and $episodeItems.Count -gt 0) {
        $remaining = [math]::Max(0, $TmdbEpisodeCount - [math]::Max(1, $StartEpisode) + 1)
        $lastNumber = ($episodeItems | Measure-Object -Property EpisodeNumber -Maximum).Maximum
        if ($episodeItems.Count -gt $remaining -or [int]$lastNumber -gt $TmdbEpisodeCount) {
            $warnings += "This disc has $($episodeItems.Count) episode-length title(s) but TMDb lists only $remaining episode(s) left in the season from E{0:D2} (season has $TmdbEpisodeCount) - numbering would run past the end of the season." -f [math]::Max(1, $StartEpisode)
        }
    }
    $mismatches = @($items | Where-Object { $_.Mismatch })
    if ($mismatches.Count -gt 0) {
        $warnings += "$($mismatches.Count) title(s) flagged for checking - see the Note column."
    }

    $discDbCount = @($items | Where-Object { $_.Source -eq 'TheDiscDB' }).Count
    return [pscustomobject]@{
        Items        = $items
        Warnings     = $warnings
        # The fallback used for files TheDiscDB does not cover (TMDb / Median / None).
        Method       = $method
        MedianSec    = $medianSec
        DiscDbCount  = $discDbCount
    }
}

# Turns a classification into concrete renames. A target that already exists is
# marked Skip (never overwritten) and left out of the manifest.
function New-SeriesRenamePlan {
    param([object]$Classification, [string]$Title, [int]$Season, [string]$Directory,
        # -Renumber: a target held by another file of this plan is not a clash (that file
        # moves too; Invoke-SeriesEpisodeRename then renames via temporary names), and a
        # file already carrying its new name is kept as Unchanged (Skip, not in the manifest).
        [switch]$Renumber,
        # Episode number -> the episode's own name
        [hashtable]$EpisodeNames = @{})

    $planOriginals = @{}
    if ($Renumber) {
        foreach ($item in $Classification.Items) { $planOriginals[[System.IO.Path]::GetFullPath((Join-Path $Directory $item.Name)).ToLowerInvariant()] = $true }
    }

    $specialsRel = Get-SeriesSpecialsRelativeDir -Directory $Directory
    $disc = Get-SeriesDiscFromDirectory -Directory $Directory
    $namePattern = Get-SeriesNamePattern -Title $Title -Season $Season
    $plan = @(foreach ($item in $Classification.Items) {
        $ext = [System.IO.Path]::GetExtension($item.Name)
        # NewName is the path RELATIVE to $Directory (what the manifest records and
        # undo-rename.ps1 resolves): a bare name for episodes, ..\..\Season 0\<name> for
        # extras and specials.
        if ($item.Kind -eq 'Episode') {
            $episodeName = if ($EpisodeNames) { "$($EpisodeNames[[int]$item.EpisodeNumber])" } else { "" }
            # No name known now: a file that already has one for this same episode keeps it
            if (-not $episodeName -and $item.Name -match $namePattern -and $Matches['name'] -and [int]$Matches['ep'] -eq $item.EpisodeNumber) {
                $episodeName = $Matches['name'].Substring(3)
            }
            $fileName = Get-SeriesEpisodeFileName -Title $Title -Season $Season -Episode $item.EpisodeNumber -Extension $ext -EpisodeName $episodeName
            $newName = $fileName
        } elseif ($item.Kind -eq 'Special') {
            $fileName = Get-SeriesSpecialFileName -Title $Title -Special $item.SpecialNumber -Extension $ext
            $newName = "$specialsRel\$fileName"
        } else {
            $fileName = Get-SeriesExtraFileName -Title $Title -Season $Season -Extra $item.ExtraNumber -Extension $ext -Label $item.Label -Disc $disc
            $newName = "$specialsRel\$fileName"
        }
        # GetFullPath folds the ..\ segments so NewPath (manifest, messages) is a clean path.
        $newPath = [System.IO.Path]::GetFullPath((Join-Path $Directory $newName))
        $unchanged = ($newName -ceq $item.Name)
        $skip = $unchanged -or ((Test-Path -LiteralPath $newPath) -and -not $planOriginals.ContainsKey($newPath.ToLowerInvariant()))
        [pscustomobject]@{
            OriginalName = $item.Name
            NewName      = $newName
            FileName     = $fileName
            Kind         = $item.Kind
            Source       = $item.Source
            DurationSec  = $item.DurationSec
            ExpectedSec  = $item.ExpectedSec
            Note         = if ($unchanged) { "unchanged" } elseif ($skip) { "TARGET EXISTS - will not overwrite" } else { $item.Note }
            OriginalPath = Join-Path $Directory $item.Name
            NewPath      = $newPath
            Skip         = $skip
            Unchanged    = $unchanged
        }
    })
    return ,$plan
}

function Show-SeriesRenamePlan {
    param([object[]]$Plan, [object]$Classification, [object]$TmdbSeason = $null, [object]$DiscDbDisc = $null)

    $methodText = switch ($Classification.Method) {
        'TMDb'   { "TMDb runtimes$(if ($TmdbSeason -and $TmdbSeason.ShowName) { " for $($TmdbSeason.ShowName)" })" }
        'Median' { "median title length ($(Format-SeriesDuration $Classification.MedianSec)) - no TMDb data" }
        default  { "no durations available" }
    }
    if ($Classification.DiscDbCount -gt 0) {
        $discText = if ($DiscDbDisc -and $DiscDbDisc.Description) { " ($($DiscDbDisc.Description))" } else { "" }
        $rest = $Plan.Count - $Classification.DiscDbCount
        $methodText = "TheDiscDB$discText for $($Classification.DiscDbCount) of $($Plan.Count) title(s)$(if ($rest -gt 0) { "; the rest by $methodText" })"
    }
    Write-Host "`nPlanned names (episodes vs extras by $methodText):" -ForegroundColor Cyan
    $nameWidth = [math]::Max(8, (($Plan | ForEach-Object { $_.OriginalName.Length } | Measure-Object -Maximum).Maximum))
    $newWidth = [math]::Max(8, (($Plan | ForEach-Object { $_.NewName.Length } | Measure-Object -Maximum).Maximum))
    $row = "  {0,-3} {1} {2,8} {3,8}  {4,-7} {5,-9} {6} {7}"
    Write-Host ($row -f '#', 'Original'.PadRight($nameWidth), 'Actual', 'Expected', 'Kind', 'Source', 'New name'.PadRight($newWidth), 'Note') -ForegroundColor Gray
    for ($i = 0; $i -lt $Plan.Count; $i++) {
        $p = $Plan[$i]
        $expected = if ($p.ExpectedSec) { Format-SeriesDuration $p.ExpectedSec } else { '-' }
        $color = if ($p.Unchanged) { 'DarkGray' } elseif ($p.Skip) { 'Red' } elseif ($p.Kind -eq 'Extra') { 'DarkYellow' } elseif ($p.Kind -eq 'Special') { 'Cyan' } elseif ($p.Note -match 'check') { 'Yellow' } else { 'White' }
        Write-Host ($row -f ($i + 1), $p.OriginalName.PadRight($nameWidth), (Format-SeriesDuration $p.DurationSec), $expected, $p.Kind, $p.Source, $p.NewName.PadRight($newWidth), ($p.Note -replace '\{row\}', ($i + 1))) -ForegroundColor $color
    }
    foreach ($w in $Classification.Warnings) {
        Write-Host "  WARNING: $w" -ForegroundColor Yellow
    }
}

# Help block shown before the "Row(s) to change" prompt. Mirrors exactly what the parser in
# Confirm-SeriesRenamePlan accepts: tokens separated by spaces/commas, each a row number
# optionally followed by s / x / e (any case); a bare number toggles episode <-> extra.
# Examples use real row numbers from the table (first flagged row when there is one).
function Write-SeriesEditHelp {
    param([object[]]$Plan)

    $count = $Plan.Count
    $a = 1
    for ($i = 0; $i -lt $count; $i++) { if ($Plan[$i].Note -match 'check') { $a = $i + 1; break } }
    $b = if ($a -lt $count) { $a + 1 } else { [math]::Max(1, $a - 1) }
    Write-Host ""
    Write-Host "Type the row number (the # column) of the file to change, then a letter for what it is:" -ForegroundColor Cyan
    Write-Host "    e = episode      s = special      x = extra" -ForegroundColor Cyan
    Write-Host "  Examples:" -ForegroundColor Cyan
    Write-Host "    ${a}s          make row $a a special" -ForegroundColor Gray
    if ($count -gt 1) {
        Write-Host "    ${a}s ${b}s       make rows $a and $b specials (separate several with spaces)" -ForegroundColor Gray
        Write-Host "    ${a}s ${b}x       make row $a a special and row $b an extra" -ForegroundColor Gray
    }
    Write-Host "    ${a}x          make row $a an extra" -ForegroundColor Gray
    Write-Host "    ${a}e          make row $a an episode" -ForegroundColor Gray
    Write-Host "    $a           no letter: switch row $a between episode and extra" -ForegroundColor Gray
    Write-Host "  Press Enter with nothing typed to change nothing." -ForegroundColor Cyan
}

# Shows the plan and asks: Enter/Y accepts (the default), N leaves every file with its
# current name, E lets the user change rows (episode / extra / special) and re-plans.
# No answer at all (end of input) declines: nothing is renamed without a yes.
# Returns @{ Classification; Plan } or $null when declined.
function Confirm-SeriesRenamePlan {
    param(
        [hashtable]$ClassifyArgs,
        [string]$Title,
        [int]$Season,
        [string]$Directory,
        [object]$TmdbSeason = $null,
        [object]$DiscDbDisc = $null,
        [scriptblock]$ReadInput = { param($p) Read-Host $p },
        # Non-interactive (continue-rip.ps1 -Yes): show the table, then accept it as-is.
        [switch]$AutoAccept,
        # OriginalName -> Kind decided before the prompt (rename-series.ps1 -MarkSpecial etc.).
        [hashtable]$InitialOverrides = @{},
        [hashtable]$EpisodeNames = @{}
    )

    $overrides = @{}
    if ($InitialOverrides) { foreach ($k in $InitialOverrides.Keys) { $overrides[$k] = $InitialOverrides[$k] } }
    for ($round = 1; $round -le 50; $round++) {
        $classification = Get-SeriesTitleClassification @ClassifyArgs -Overrides $overrides
        $plan = New-SeriesRenamePlan -Classification $classification -Title $Title -Season $Season -Directory $Directory -Renumber:([bool]$ClassifyArgs.IgnoreNameNumbers) -EpisodeNames $EpisodeNames
        Show-SeriesRenamePlan -Plan $plan -Classification $classification -TmdbSeason $TmdbSeason -DiscDbDisc $DiscDbDisc

        if ($AutoAccept) {
            Write-Host "Accepted automatically (-Yes) - undo-rename.ps1 reverses it if it is wrong." -ForegroundColor Gray
            return @{ Classification = $classification; Plan = $plan; AutoAccepted = $true }
        }

        $answer = & $ReadInput "Accept these names? [Y]es (default) / [n]o, leave files as they are / [e]dit"
        # No input available (end of input, redirected stdin): never rename on silence.
        if ($null -eq $answer) {
            Write-Host "No answer (end of input) - leaving these files as they are. Use -Yes to accept without asking." -ForegroundColor Yellow
            return $null
        }

        switch -Regex ("$answer".Trim().ToLower()) {
            '^(|y|yes)$' { return @{ Classification = $classification; Plan = $plan } }
            '^(n|no)$'   { return $null }
            '^(e|edit)$' {
                Write-SeriesEditHelp -Plan $plan
                $rows = & $ReadInput "Row(s) to change"
                foreach ($token in ("$rows" -split '[\s,]+' | Where-Object { $_ })) {
                    if ($token -match '^(\d+)([sxe]?)$' -and [int]$Matches[1] -ge 1 -and [int]$Matches[1] -le $plan.Count) {
                        $row = $plan[[int]$Matches[1] - 1]
                        $overrides[$row.OriginalName] = switch ($Matches[2].ToLower()) {
                            's' { 'Special' }
                            'x' { 'Extra' }
                            'e' { 'Episode' }
                            default { if ($row.Kind -eq 'Episode') { 'Extra' } else { 'Episode' } }
                        }
                    } else {
                        Write-Host "  Ignoring '$token' - expected a row number 1-$($plan.Count), optionally followed by s, x or e (e.g. 3x)" -ForegroundColor Red
                    }
                }
            }
            default { Write-Host "Please answer Y, N or E." -ForegroundColor Red }
        }
    }
    return $null
}

# ---------------------------------------------------------------------------
# Manifest and renaming
# ---------------------------------------------------------------------------

# Written BEFORE any file is renamed, so it survives a failure part-way through.
# Appends when a manifest already exists (e.g. organize re-run after a failure), so
# undo-rename.ps1 always sees every rename ever made in the folder.
function Write-RenameManifest {
    param([object[]]$Plan, [string]$ManifestPath)

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $rows = @($Plan | Where-Object { -not $_.Skip } | ForEach-Object {
        [pscustomobject]@{
            OriginalName = $_.OriginalName
            NewName      = $_.NewName
            Kind         = $_.Kind
            OriginalPath = $_.OriginalPath
            NewPath      = $_.NewPath
            Timestamp    = $timestamp
        }
    })
    if ($rows.Count -eq 0) { return 0 }
    $append = Test-Path -LiteralPath $ManifestPath
    if ($append) {
        # An existing manifest may have other columns (a hand-written one with
        # IntermediateName/Notes - real case: F:\Series\Silicon Valley\Season 3\Disc1,
        # 2026-11-01, where the append failed and the files were renamed anyway). Give our
        # rows the file's extra columns, empty; -Force then lets the append through.
        # OriginalName/NewName must be there, or undo-rename.ps1 could not use our rows.
        $header = @((Import-Csv -LiteralPath $ManifestPath | Select-Object -First 1).PSObject.Properties.Name)
        if ($header.Count -eq 0) {
            $line = Get-Content -LiteralPath $ManifestPath -TotalCount 1
            $header = @(("$line" -split ',') | ForEach-Object { $_.Trim().Trim('"') } | Where-Object { $_ })
        }
        if ($header.Count -gt 0 -and ($header -notcontains 'OriginalName' -or $header -notcontains 'NewName')) {
            throw "$ManifestPath has no OriginalName/NewName columns - not appending to it"
        }
        foreach ($r in $rows) {
            foreach ($col in $header) { if (-not $r.PSObject.Properties[$col]) { $r | Add-Member -NotePropertyName $col -NotePropertyValue '' } }
        }
    }
    $rows | Export-Csv -LiteralPath $ManifestPath -NoTypeInformation -Encoding UTF8 -Append:$append -Force:$append -ErrorAction Stop
    return $rows.Count
}

# Takes rows out of the manifest whose rename never happened (the file was locked). Left in,
# undo-rename.ps1 could later apply them to another file that got that name. When the file
# cannot be rewritten the rows stay: undo then only warns about them in the normal case.
function Remove-RenameManifestRows {
    param([object[]]$Plan, [string]$ManifestPath)

    $temp = "$ManifestPath.tmp"
    try {
        $rows = [System.Collections.ArrayList]@(Import-Csv -LiteralPath $ManifestPath)
        foreach ($p in $Plan) {
            # The newest matching row is this run's; older ones are records of real renames
            for ($i = $rows.Count - 1; $i -ge 0; $i--) {
                if ($rows[$i].OriginalName -eq $p.OriginalName -and $rows[$i].NewName -eq $p.NewName) { $rows.RemoveAt($i); break }
            }
        }
        if ($rows.Count -eq 0) { Remove-Item -LiteralPath $ManifestPath -ErrorAction Stop; return }
        $rows | Export-Csv -LiteralPath $temp -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
        Move-Item -LiteralPath $temp -Destination $ManifestPath -Force -ErrorAction Stop
    } catch {
        Write-Log "WARNING: could not take the unused rows out of ${ManifestPath}: $($_.Exception.Message)"
        Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }
}

# Renames each planned file. Never overwrites: a target that already exists is skipped
# with a warning. A file another program has open does not hold up the others: they are
# renamed first, the locked ones are tried again a few times, and what is still locked
# keeps its name and comes back in Locked.
function Invoke-SeriesRenamePlan {
    param([object[]]$Plan, [int]$MaxRetries = 4, [int]$RetryDelaySec = 5)

    $renamed = 0
    $skipped = 0
    $waiting = @($Plan | Where-Object { -not $_.Unchanged })
    for ($attempt = 1; $waiting.Count -gt 0; $attempt++) {
        $locked = @()
        foreach ($p in $waiting) {
            if ($p.Skip -or (Test-Path -LiteralPath $p.NewPath)) {
                Write-Host "  SKIPPED $($p.OriginalName): $($p.NewName) already exists - not overwriting" -ForegroundColor Red
                Write-Log "WARNING: Not renaming $($p.OriginalName) - target $($p.NewName) already exists"
                $skipped++
                continue
            }
            if (-not (Test-Path -LiteralPath $p.OriginalPath)) {
                Write-Host "  SKIPPED $($p.OriginalName): file not found" -ForegroundColor Red
                Write-Log "WARNING: Not renaming $($p.OriginalName) - file not found"
                $skipped++
                continue
            }
            try {
                # Extras move into the series-level Season 0 folder; create it on first use only,
                # so a series with no extras gets no empty folder.
                $targetDir = Split-Path -Parent $p.NewPath
                if (-not (Test-Path -LiteralPath $targetDir)) {
                    New-Item -ItemType Directory -Path $targetDir -Force -ErrorAction Stop | Out-Null
                }
                # Move-Item, not Rename-Item, so extras can change folder. Same volume, so
                # it is still a rename on disk; it never overwrites (no -Force).
                Move-Item -LiteralPath $p.OriginalPath -Destination $p.NewPath -ErrorAction Stop
            } catch {
                if ($_.Exception -isnot [System.IO.IOException] -and $_.Exception -isnot [System.UnauthorizedAccessException]) { throw }
                Write-Log "Not renamed yet (attempt $attempt/$MaxRetries): $($p.OriginalName) - $($_.Exception.Message)"
                $locked += $p
                continue
            }
            Write-Host "  $($p.OriginalName) -> $($p.NewName)" -ForegroundColor Gray
            Write-Log "Renamed ($($p.Kind)): $($p.OriginalName) -> $($p.NewName)"
            $renamed++
        }
        $waiting = @($locked)
        if ($waiting.Count -eq 0 -or $attempt -ge $MaxRetries) { break }
        Write-Host "  In use: $(@($waiting | ForEach-Object { $_.OriginalName }) -join ', ') - trying again in ${RetryDelaySec}s (attempt $attempt/$MaxRetries)..." -ForegroundColor Yellow
        Start-Sleep -Seconds $RetryDelaySec
    }
    foreach ($p in $waiting) {
        Write-Host "  NOT RENAMED $($p.OriginalName): another program has it open" -ForegroundColor Red
        Write-Log "WARNING: Not renamed, still in use after $attempt attempt(s): $($p.OriginalName)"
    }
    return [pscustomobject]@{ Renamed = $renamed; Skipped = $skipped; Locked = @($waiting) }
}

# Episode numbers missing between -StartEpisode and the highest already-named episode
# (E01 deleted by hand, E02-E07 left). Empty when the numbers run on without a hole.
function Get-SeriesEpisodeGaps {
    param([int[]]$Taken = @(), [int]$StartEpisode = 1)
    $nums = @($Taken | Sort-Object -Unique)
    if ($nums.Count -eq 0) { return @() }
    $from = [math]::Min($StartEpisode, $nums[0])
    return @($from..$nums[-1] | Where-Object { $nums -notcontains $_ })
}

# Step 3 entry point for plain -Series. Works on the files in $Directory (the DiscN
# folder) and leaves them there.
# Highest episode number already on an EARLIER disc of this season (lower disc number),
# or 0. A disc's episodes must come after it. Later discs never count: concurrent rips can
# finish out of order, and Disc 1 renamed after Disc 2 must still start at E01.
# 2026-11-29 (Fred Dibnah, two episodes per disc): Discs 2-4 were started at E02, E03,
# E04 by guess, giving E02 twice, E03 twice and E04 twice. The title matches with or
# without a trailing " (YYYY)" (Disc 1 was "Title", later discs "Title (2006)").
# Only for a disc folder (DiscN, "Disc N", "<Show>-Disc N"); 0 otherwise.
function Get-SeriesEarlierDiscMaxEpisode {
    param([string]$Directory, [string]$Title, [int]$Season)
    $discRx = '(?i)(?:^|[\s\-_.])disc\s*(\d+)$'
    $full = [System.IO.Path]::GetFullPath($Directory).TrimEnd('\', '/')
    if ((Split-Path $full -Leaf) -notmatch $discRx) { return 0 }
    $thisDisc = [int]$Matches[1]
    $parent = Split-Path $full -Parent
    if (-not $parent -or -not (Test-Path -LiteralPath $parent)) { return 0 }
    $base = ("$Title" -replace '\s*\(\d{4}\)\s*$', '').Trim()
    $epRx = '^' + [regex]::Escape($base) + '(?: \(\d{4}\))?-' + (Get-SeriesSeasonTag $Season) + '-E(\d+)(?: - [^\\/]+)?\.(?:mp4|mkv)$'
    $max = 0
    foreach ($d in @(Get-ChildItem -LiteralPath $parent -Directory -ErrorAction SilentlyContinue)) {
        if ($d.Name -notmatch $discRx -or [int]$Matches[1] -ge $thisDisc) { continue }
        $names = @(Get-ChildItem -LiteralPath $d.FullName -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        foreach ($n in $names) {
            if ($n -match $epRx -and [int]$Matches[1] -gt $max) { $max = [int]$Matches[1] }
        }
    }
    return $max
}
function Invoke-SeriesEpisodeRename {
    param(
        [string]$Directory,
        [string]$Title,
        [int]$Season,
        [int]$StartEpisode = 1,
        [object]$TmdbSeason = $null,
        # TheDiscDB disc record from Get-SeriesDiscDbLookup (captured while the disc was
        # still in the drive). $null = not found / offline / -NoDiscDb.
        [object]$DiscDbDisc = $null,
        [switch]$AllExtras,
        [string]$UndoScriptSource = "",
        [string]$HandBrakePath = "",
        [scriptblock]$ReadInput = { param($p) Read-Host $p },
        # Injectable so tests do not need real video files.
        [scriptblock]$GetDuration = $null,
        # Accept the confirmation table without asking (continue-rip.ps1 -Yes).
        [switch]$AutoAccept,
        # Preview only (rename-series.ps1 without -Apply): classify and show the planned
        # names, then stop - no prompt, no manifest, no undo script, no file touched.
        # The returned Plan is what an apply run would do.
        [switch]$DryRun,
        # File name -> disc number or $null (rename-series.ps1: several discs' files in one
        # folder, told apart by a "Disc N" token in the name). The folder is still one table
        # and one classification; this only makes the play-all check run per disc.
        [scriptblock]$GroupOf = $null,
        # Wildcard on the ORIGINAL file name -> 'Episode'|'Extra'|'Special', applied before
        # classification as if chosen at the prompt (rename-series.ps1 -MarkSpecial etc.).
        [hashtable]$MarkKinds = @{},
        # S00 numbers an earlier folder in the same run has planned but not yet created.
        [int[]]$ReservedSpecials = @(),
        # rename-series.ps1 -Renumber: episodes already named <Title>[ (YYYY)]-S##-E## are
        # numbered again in order from -StartEpisode (the caller carries numbering across
        # discs), instead of being left alone. Fixes discs that repeat each other's numbers
        # (Fred Dibnah, 2026-11-29). Extras are still left alone.
        [switch]$Renumber,
        # Episode number -> name for this season (Get-TvMazeEpisodeNames). An episode that has
        # its number but no name yet is renamed to get it, keeping the number.
        [hashtable]$EpisodeNames = @{},
        # See Get-SeriesTitleClassification.
        [double]$TypicalSec = 0,
        [switch]$TypicalIsSlot,
        [int]$SeasonEpisodeCount = 0,
        # Live rips: the names this run made. Any other unnamed file in the folder is left
        # alone. Not given (rename-series.ps1) = every file in the folder.
        [AllowEmptyCollection()][string[]]$OnlyFiles
    )

    $limitToOwn = $PSBoundParameters.ContainsKey('OnlyFiles')
    $pattern = Get-SeriesNamePattern -Title $Title -Season $Season
    $baseTitle = ("$Title" -replace '\s*\(\d{4}\)\s*$', '').Trim()
    $anyYearEpisode = '^' + [regex]::Escape($baseTitle) + '(?: \(\d{4}\))?-' + (Get-SeriesSeasonTag $Season) + '-E\d+(?: - [^\\/]+)?\.(?:mp4|mkv)$'
    # Numbers in names compare as numbers, so "Show (2)" comes before "Show (10)".
    # "._" files are macOS AppleDouble metadata (resource forks), not video.
    $videoFiles = @(Get-ChildItem -LiteralPath $Directory -File |
        Where-Object { $_.Extension -match '^\.(mp4|mkv)$' -and -not $_.Name.StartsWith('._') } |
        Sort-Object { [regex]::Replace($_.Name, '\d+', { param($m) $m.Value.PadLeft(10, '0') }) })

    $takenEpisodes = @()
    $takenExtras = @()
    $candidates = @()
    foreach ($f in $videoFiles) {
        if ($Renumber -and $f.Name -match $anyYearEpisode) {
            $candidates += $f
        } elseif ($f.Name -match $pattern -and $Matches['ep'] -and -not $Matches['name'] -and -not $limitToOwn -and $EpisodeNames[[int]$Matches['ep']]) {
            $candidates += $f
        } elseif ($f.Name -match $pattern) {
            if ($Matches['ep']) { $takenEpisodes += [int]$Matches['ep'] } else { $takenExtras += [int]$Matches['extra'] }
        } elseif (-not $limitToOwn -or $OnlyFiles -contains $f.Name) {
            $candidates += $f
        }
    }
    # Extras already moved out by an earlier run keep their numbers: this disc's own
    # (-D#-) extras in the shared Season 0 folder (or a PR #152-era Specials folder), and
    # anything in a PR #143-era DiscN\extras\ folder (no disc part: they belong to this disc).
    $disc = Get-SeriesDiscFromDirectory -Directory $Directory
    $extrasDir = [System.IO.Path]::GetFullPath((Join-Path $Directory (Get-SeriesSpecialsRelativeDir -Directory $Directory)))
    $legacySpecialsDir = [System.IO.Path]::GetFullPath((Join-Path $Directory (Get-SeriesSpecialsRelativeDir -Directory $Directory -Folder $script:SeriesLegacySpecialsFolder)))
    $legacyExtrasDir = Join-Path $Directory $script:SeriesLegacyExtrasFolder
    foreach ($dir in @($extrasDir, $legacySpecialsDir, $legacyExtrasDir)) {
        if (-not (Test-Path -LiteralPath $dir -PathType Container)) { continue }
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -File | Where-Object { $_.Extension -match '^\.(mp4|mkv)$' })) {
            if (-not ($f.Name -match $pattern) -or -not $Matches['extra']) { continue }
            $fileDisc = if ($Matches['disc']) { [int]$Matches['disc'] } else { 0 }
            if ($dir -eq $legacyExtrasDir -or $fileDisc -eq $disc) { $takenExtras += [int]$Matches['extra'] }
        }
    }
    $takenSpecials = @(Get-SeriesTakenSpecials -SpecialsDir $extrasDir -Title $Title) + @(Get-SeriesTakenSpecials -SpecialsDir $legacySpecialsDir -Title $Title) + @($ReservedSpecials)
    # Never repeat an earlier disc's episode numbers: this disc starts after the highest
    # episode on any lower-numbered disc of the season (see Get-SeriesEarlierDiscMaxEpisode).
    $ownRenamed = $takenEpisodes.Count + $takenExtras.Count
    # (-Renumber: the caller's numbering is the fix; the earlier discs' names on disk may be the wrong ones)
    $earlierMax = if ($Renumber) { 0 } else { Get-SeriesEarlierDiscMaxEpisode -Directory $Directory -Title $Title -Season $Season }
    if ($earlierMax -ge $StartEpisode) {
        $was = $StartEpisode
        $StartEpisode = $earlierMax + 1
        Write-Host ("  Earlier discs already go up to E{0:D2} - starting this disc at E{1:D2}, not E{2:D2}" -f $earlierMax, $StartEpisode, $was) -ForegroundColor Yellow
        Write-Log ("Series rename: earlier discs reach E{0:D2}; start moved from E{1:D2} to E{2:D2}" -f $earlierMax, $was, $StartEpisode)
    }
    if ($ownRenamed -gt 0) {
        Write-Host "  $ownRenamed file(s) already renamed - leaving them alone and skipping their numbers" -ForegroundColor Gray
        Write-Log "Series rename: $ownRenamed file(s) already in final format, left unchanged"
    }
    if ($candidates.Count -eq 0) {
        Write-Host "  No files to rename" -ForegroundColor Gray
        Write-Log "Series rename: no files to rename in $Directory"
        # Already-named episodes with a hole (E01 deleted, E02-E07 left): say so, or the run
        # just looks stuck. Only -Renumber shifts files that already have final names.
        # A hole before the first named file only counts when the start is known: Disc 1 /
        # a folder that is not a disc, or a start set by the earlier discs. On a later disc
        # whose earlier discs are not renamed, E05-E06 alone are not "missing E01-E04".
        $gapStart = if ($disc -le 1 -or $earlierMax -gt 0) { $StartEpisode } else { [int]::MaxValue }
        $gaps = @(Get-SeriesEpisodeGaps -Taken $takenEpisodes -StartEpisode $gapStart)
        if ($gaps.Count -gt 0) {
            $sorted = @($takenEpisodes | Sort-Object -Unique)
            $missing = ($gaps | ForEach-Object { 'E{0:D2}' -f $_ }) -join ', '
            Write-Host ("  Missing: {0} (the named files run E{1:D2}-E{2:D2}). Files already named keep their numbers;" -f $missing, $sorted[0], $sorted[-1]) -ForegroundColor Yellow
            Write-Host "  to close the gap, re-run rename-series.ps1 with -Renumber (preview first, then add -Apply)" -ForegroundColor Yellow
            Write-Log "Series rename: episode numbers missing in ${Directory}: $missing"
        }
        return [pscustomobject]@{ Renamed = 0; Skipped = 0; Declined = $false; ManifestPath = $null; Plan = @(); DryRun = [bool]$DryRun }
    }

    Write-Host "  Reading durations of $($candidates.Count) file(s)..." -ForegroundColor Gray
    $titles = @(foreach ($f in $candidates) {
        $d = if ($GetDuration) { & $GetDuration $f.FullName } else { Get-VideoDurationSeconds -Path $f.FullName -HandBrakePath $HandBrakePath }
        [pscustomobject]@{ Name = $f.Name; DurationSec = $d }
    })

    # TheDiscDB first: line the files up with the disc's published titles. Any problem
    # here just means no TheDiscDB rows - classification carries on with TMDb / median.
    $discDbMap = @{}
    if ($DiscDbDisc) {
        try {
            $discDbMap = Get-DiscDbTitleMatches -Titles $titles -DiscDbDisc $DiscDbDisc
        } catch {
            $discDbMap = @{}
            Write-Host "  TheDiscDB matching failed ($($_.Exception.Message)) - using TMDb / title lengths" -ForegroundColor DarkGray
        }
        $identified = @($discDbMap.Values | Where-Object { $_.ItemType }).Count
        Write-Log "TheDiscDB: $($discDbMap.Count) of $($titles.Count) file(s) lined up with $($DiscDbDisc.Description) ($identified identified)"
        if ($discDbMap.Count -eq 0) {
            Write-Host "  TheDiscDB: no file matched the disc's published title lengths - using TMDb / title lengths" -ForegroundColor DarkGray
        }
    }

    $classifyArgs = @{
        Titles           = $titles
        StartEpisode     = $StartEpisode
        TmdbEpisodes     = if ($TmdbSeason) { @($TmdbSeason.Episodes) } else { @() }
        TmdbEpisodeCount = if ($TmdbSeason) { [int]$TmdbSeason.EpisodeCount } else { 0 }
        TakenEpisodes    = $takenEpisodes
        TakenExtras      = $takenExtras
        TakenSpecials    = [int[]]$takenSpecials
        AllExtras        = [bool]$AllExtras
        DiscDbMap        = $discDbMap
        Season           = $Season
        IgnoreNameNumbers = [bool]$Renumber
        TypicalSec       = $TypicalSec
        TypicalIsSlot    = [bool]$TypicalIsSlot
        SeasonEpisodeCount = $SeasonEpisodeCount
    }
    if ($GroupOf) {
        $groups = @{}
        foreach ($t in $titles) { $groups[$t.Name] = & $GroupOf $t.Name }
        $classifyArgs.Groups = $groups
    }
    $marked = @{}
    if ($MarkKinds) {
        foreach ($t in $titles) {
            foreach ($pat in $MarkKinds.Keys) {
                if ($t.Name -like $pat) { $marked[$t.Name] = $MarkKinds[$pat] }
            }
        }
    }
    if ($DryRun) {
        $classification = Get-SeriesTitleClassification @classifyArgs -Overrides $marked
        $plan = New-SeriesRenamePlan -Classification $classification -Title $Title -Season $Season -Directory $Directory -Renumber:$Renumber -EpisodeNames $EpisodeNames
        Show-SeriesRenamePlan -Plan $plan -Classification $classification -TmdbSeason $TmdbSeason -DiscDbDisc $DiscDbDisc
        return [pscustomobject]@{ Renamed = 0; Skipped = 0; Declined = $false; ManifestPath = $null; Plan = @($plan); DryRun = $true }
    }

    $result = Confirm-SeriesRenamePlan -ClassifyArgs $classifyArgs -Title $Title -Season $Season -Directory $Directory -TmdbSeason $TmdbSeason -DiscDbDisc $DiscDbDisc -ReadInput $ReadInput -AutoAccept:$AutoAccept -InitialOverrides $marked -EpisodeNames $EpisodeNames
    if (-not $result) {
        Write-Host "  Rename declined - files keep their current names. Re-run later with: continue-rip.ps1 ... -FromStep organize" -ForegroundColor Yellow
        Write-Log "Series rename: declined at the confirmation prompt - files left unchanged"
        return [pscustomobject]@{ Renamed = 0; Skipped = 0; Declined = $true; ManifestPath = $null; Plan = @(); DryRun = $false }
    }

    $plan = @($result.Plan)
    if ($result.AutoAccepted) {
        $autoEpisodes = @($plan | Where-Object { $_.Kind -eq 'Episode' }).Count
        Write-Log "Series rename: confirmation table accepted automatically (-Yes) - $autoEpisodes episode(s), $($plan.Count - $autoEpisodes) extra(s) as planned"
    }
    Write-Log "Series rename: classification by $(if ($result.Classification.DiscDbCount -gt 0) { "TheDiscDB ($($result.Classification.DiscDbCount) title(s)), then " })$($result.Classification.Method); start episode $StartEpisode"
    foreach ($w in $result.Classification.Warnings) { Write-Log "Series rename WARNING: $w" }

    # -Renumber shuffles names inside the folder (E02 -> E03 while E03 -> E04): when any new
    # name is still held by a file of this plan, every move goes through a temporary name
    # first. Both steps are manifest rows, so undo-rename.ps1 (last row first) walks back
    # through the temporary names for any shuffle, swaps included.
    $runPlan = $plan
    $shuffle = $false
    if ($Renumber -and @($plan | Where-Object { -not $_.Skip -and (Test-Path -LiteralPath $_.NewPath) }).Count -gt 0) {
        $stamp = Get-Date -Format 'yyyyMMddHHmmss'
        $moving = @($plan | Where-Object { -not $_.Skip })
        $toTemp = @(foreach ($p in $moving) {
            $tmp = "$($p.OriginalName).renumber-$stamp.tmp"
            [pscustomobject]@{ OriginalName = $p.OriginalName; NewName = $tmp; FileName = $tmp; Kind = $p.Kind
                OriginalPath = $p.OriginalPath; NewPath = (Join-Path $Directory $tmp); Skip = $false; Unchanged = $false }
        })
        $fromTemp = @(for ($i = 0; $i -lt $moving.Count; $i++) {
            $p = $moving[$i]
            [pscustomobject]@{ OriginalName = $toTemp[$i].NewName; NewName = $p.NewName; FileName = $p.FileName; Kind = $p.Kind
                OriginalPath = $toTemp[$i].NewPath; NewPath = $p.NewPath; Skip = $false; Unchanged = $false }
        })
        $runPlan = @($toTemp) + @($fromTemp)
        $shuffle = $true
        Write-Log "Series rename (-Renumber): new names overlap current ones - renaming via temporary names ($($moving.Count) file(s))"
    }

    $manifestPath = Join-Path $Directory 'rename-manifest.csv'
    # No manifest, no rename: without it undo-rename.ps1 cannot restore the old names.
    try {
        $rowCount = Write-RenameManifest -Plan $runPlan -ManifestPath $manifestPath
    } catch {
        Write-Host "  ERROR: could not write the rename manifest ($manifestPath): $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "  Nothing was renamed - files keep their current names." -ForegroundColor Yellow
        Write-Log "ERROR: rename manifest not written ($($_.Exception.Message)) - nothing renamed"
        return [pscustomobject]@{ Renamed = 0; Skipped = 0; Declined = $false; Failed = $true; ManifestPath = $manifestPath; Plan = $plan; DryRun = $false }
    }
    Write-Host "  Rename manifest: $manifestPath ($rowCount row(s))" -ForegroundColor Gray
    Write-Log "Rename manifest written before renaming: $manifestPath ($rowCount row(s))"

    if ($UndoScriptSource -and (Test-Path -LiteralPath $UndoScriptSource)) {
        $undoTarget = Join-Path $Directory 'undo-rename.ps1'
        try {
            Copy-Item -LiteralPath $UndoScriptSource -Destination $undoTarget -Force -ErrorAction Stop
            Write-Log "Undo script copied: $undoTarget"
        } catch {
            # Open in an editor, say: the one already there does the job
            Write-Log "WARNING: undo script not copied to ${undoTarget}: $($_.Exception.Message)"
        }
    } elseif ($UndoScriptSource) {
        Write-Host "  WARNING: undo script not found at $UndoScriptSource - use the repo's undo-rename.ps1 -ManifestPath `"$manifestPath`"" -ForegroundColor Yellow
        Write-Log "WARNING: undo script not found at $UndoScriptSource"
    }

    if ($shuffle) {
        # Two steps per file. The files swap names among themselves, so one that cannot move
        # would leave another without its name: then all of them keep the names they had.
        $outcome = Invoke-SeriesRenamePlan -Plan $toTemp
        if ($outcome.Locked.Count -gt 0) {
            $stuck = @($outcome.Locked)
            $back = @($toTemp | Where-Object { $stuck -notcontains $_ -and (Test-Path -LiteralPath $_.NewPath) } | ForEach-Object {
                [pscustomobject]@{ OriginalName = $_.NewName; NewName = $_.OriginalName; Kind = $_.Kind; OriginalPath = $_.NewPath; NewPath = $_.OriginalPath; Skip = $false; Unchanged = $false }
            })
            $undone = if ($back.Count) { Invoke-SeriesRenamePlan -Plan $back } else { [pscustomobject]@{ Locked = @() } }
            $stillTemp = @($undone.Locked | ForEach-Object { $_.OriginalName })
            Remove-RenameManifestRows -Plan @($runPlan | Where-Object { $stillTemp -notcontains $_.NewName }) -ManifestPath $manifestPath
            Write-Host "  The new numbers swap names between these files, so none was renamed. Close the program and run it again." -ForegroundColor Yellow
            Write-Log "Series rename (-Renumber): a file was in use - every file put back under its old name"
            $outcome = [pscustomobject]@{ Renamed = 0; Skipped = $outcome.Skipped; Locked = $stuck }
        } else {
            $second = Invoke-SeriesRenamePlan -Plan $fromTemp
            $outcome = [pscustomobject]@{ Renamed = $second.Renamed; Skipped = $second.Skipped; Locked = @($second.Locked) }
            if ($outcome.Locked.Count) { Remove-RenameManifestRows -Plan $outcome.Locked -ManifestPath $manifestPath }
        }
    } else {
        $outcome = Invoke-SeriesRenamePlan -Plan $runPlan
        if ($outcome.Locked.Count) { Remove-RenameManifestRows -Plan $outcome.Locked -ManifestPath $manifestPath }
    }
    $locked = @($outcome.Locked)
    $given = @($plan | Where-Object { -not $_.Skip -and (Test-Path -LiteralPath $_.NewPath) -and -not (Test-Path -LiteralPath $_.OriginalPath) })
    $episodes = @($given | Where-Object { $_.Kind -eq 'Episode' }).Count
    $extras = @($given | Where-Object { $_.Kind -eq 'Extra' }).Count
    $specials = @($given | Where-Object { $_.Kind -eq 'Special' }).Count
    $specialsText = if ($specials) { ", $specials special(s)" } else { "" }
    Write-Host "Renamed $($outcome.Renamed) file(s) ($episodes episode(s), $extras extra(s)$specialsText)$(if ($outcome.Skipped) { ", skipped $($outcome.Skipped)" })" -ForegroundColor Green
    if ($extras + $specials -gt 0) { Write-Host "  Extras / specials moved to: $extrasDir" -ForegroundColor Gray }
    if ($locked.Count -gt 0) {
        Write-Host "  $($locked.Count) file(s) kept the old name because another program has them open:" -ForegroundColor Yellow
        foreach ($p in $locked) { Write-Host "    $($p.OriginalName)" -ForegroundColor Yellow }
        Write-Host "  Close that program, then run: .\rename-series.ps1 `"$Directory`" -Apply" -ForegroundColor Yellow
    }
    if ($outcome.Renamed -gt 0) { Write-Host "  To undo: & `"$(Join-Path $Directory 'undo-rename.ps1')`"   (add -WhatIf to preview)" -ForegroundColor Gray }
    Write-Log "Series rename: $($outcome.Renamed) renamed, $($outcome.Skipped) skipped, $($locked.Count) in use"

    return [pscustomobject]@{ Renamed = $outcome.Renamed; Skipped = $outcome.Skipped; Declined = $false; ManifestPath = $manifestPath; Plan = $plan; DryRun = $false; Locked = $locked }
}

# ---------------------------------------------------------------------------
# Episode names from TVmaze (https://www.tvmaze.com, free, no key; CC BY-SA)
# ---------------------------------------------------------------------------

# Single seam for every TVmaze call - tests replace this function with a mock.
function Invoke-TvMazeRequest {
    param([string]$Path)
    return Invoke-RestMethod -Uri "https://api.tvmaze.com$Path" -Method Get -TimeoutSec 10
}

function ConvertTo-SeriesTitleKey {
    param([string]$Title)
    $t = ("$Title" -replace '\s*\(\d{4}\)\s*$', '').ToLowerInvariant() -replace '&', ' and '
    return (($t -replace "['\u2019.]", '') -replace '[^\p{L}\p{Nd}]+', ' ' -replace '^the ', '').Trim()
}

# Which series a title means. Only the same title counts, never a near one, and when several
# series share it (five are called "The Office") nothing is guessed: Show is $null and
# Choices holds them. An IMDb id, a TVmaze id or a year in the title settles it.
# Never throws; Message says what happened.
function Find-TvMazeShow {
    param([string]$Title, [string]$ImdbId = "", [int]$ShowId = 0)
    $describe = { param($s) [pscustomobject]@{ Id = [int]$s.id; Text = "$($s.name)$(if ($s.premiered) { " ($("$($s.premiered)".Substring(0, 4)))" })" } }
    $answer = [pscustomobject]@{ Show = $null; Choices = @(); Message = "" }
    try {
        if ($ImdbId -and $ShowId -le 0) {
            try { $answer.Show = & $describe (Invoke-TvMazeRequest "/lookup/shows?imdb=$ImdbId") } catch { }
            if ($answer.Show) { return $answer }
        }
        $year = if ($Title -match '\((\d{4})\)\s*$') { $Matches[1] } else { "" }
        $search = "$Title" -replace '\s*\(\d{4}\)\s*$', ''
        $key = ConvertTo-SeriesTitleKey $Title
        $found = @(foreach ($r in @(Invoke-TvMazeRequest "/search/shows?q=$([System.Uri]::EscapeDataString($search))")) { foreach ($x in $r) { if ($x.show) { $x.show } } })
        $same = @($found | Where-Object { (ConvertTo-SeriesTitleKey $_.name) -eq $key })
        $answer.Choices = @($same | ForEach-Object { & $describe $_ })
        if ($ShowId -gt 0) {
            $answer.Show = @($answer.Choices | Where-Object { $_.Id -eq $ShowId }) | Select-Object -First 1
            if (-not $answer.Show) { $answer.Show = & $describe (Invoke-TvMazeRequest "/shows/$ShowId") }
            return $answer
        }
        if ($year) {
            # A year that fits none of them must not pick another series
            $same = @($same | Where-Object { "$($_.premiered)".StartsWith($year) })
        }
        if ($same.Count -eq 1) { $answer.Show = & $describe $same[0] }
        elseif ($answer.Choices.Count -eq 0) { $answer.Message = "No episode names: TVmaze has no series called '$search'." }
        else { $answer.Message = "No episode names yet: which '$search' is it?" }
    } catch {
        $answer.Message = "No episode names: TVmaze could not be asked ($($_.Exception.Message))."
    }
    return $answer
}

# One season: Names (episode number -> name, ready for a file name), Count (its episodes) and
# SlotSec (the usual length of the broadcast slot, 0 = not known). Throws when TVmaze fails.
function Get-TvMazeSeason {
    param([int]$ShowId, [int]$Season)
    $names = @{}
    $numbers = @{}
    $slots = @()
    $wanted = if ($Season -gt 0) { $Season } else { 1 }
    foreach ($page in @(Invoke-TvMazeRequest "/shows/$ShowId/episodes")) {
        foreach ($e in $page) {
            if ([int]$e.season -ne $wanted -or -not $e.number) { continue }
            $numbers[[int]$e.number] = $true
            if ([int]$e.runtime -gt 0) { $slots += [double]$e.runtime * 60 }
            # "Episode 5" says nothing the number does not
            if ("$($e.name)" -match '^(?i)(?:episode\s*\d+|tba)$') { continue }
            $name = Get-SeriesExtraLabel -Name $e.name -MaxLength 80
            if ($name) { $names[[int]$e.number] = $name }
        }
    }
    $slot = Get-Median -Values $slots
    return [pscustomobject]@{ Names = $names; Count = $numbers.Count; SlotSec = $(if ($slot) { [double]$slot } else { 0 }) }
}

# ---------------------------------------------------------------------------
# TMDb season lookup (optional, fail-soft)
# ---------------------------------------------------------------------------

# Single seam for every TMDb HTTP call - tests replace this function with a mock.
function Invoke-TMDbRequest {
    param([string]$Url)
    return Invoke-RestMethod -Uri $Url -Method Get -TimeoutSec 10
}

function Get-TMDbApiKey {
    if ($script:Config_TmdbApiKey) { return $script:Config_TmdbApiKey }
    if ($env:TMDB_API_KEY) { return $env:TMDB_API_KEY }
    return $null
}

# Non-interactive TV search: exact (case-insensitive) name match wins, otherwise the
# top result. The match is printed so a wrong pick is visible before the rip starts.
function Find-TMDbTvShow {
    param([string]$Title, [string]$ApiKey)
    $url = "https://api.themoviedb.org/3/search/tv?query={0}&api_key={1}" -f [System.Uri]::EscapeDataString($Title), $ApiKey
    $response = Invoke-TMDbRequest -Url $url
    $results = @($response.results)
    if ($results.Count -eq 0 -or $null -eq $results[0]) { return $null }
    $pick = $results | Where-Object { $_.name -and $_.name.Trim() -ieq $Title.Trim() } | Select-Object -First 1
    if (-not $pick) { $pick = $results[0] }
    return [pscustomobject]@{
        Id   = [int]$pick.id
        Name = $pick.name
        Year = if ($pick.first_air_date) { ($pick.first_air_date -split '-')[0] } else { "" }
    }
}

function Get-TMDbSeasonDetails {
    param([int]$TvId, [int]$Season, [string]$ApiKey)
    $url = "https://api.themoviedb.org/3/tv/{0}/season/{1}?api_key={2}" -f $TvId, $Season, $ApiKey
    $response = Invoke-TMDbRequest -Url $url
    $episodes = @(foreach ($e in @($response.episodes)) {
        if ($null -eq $e) { continue }
        [pscustomobject]@{
            Number  = [int]$e.episode_number
            Name    = $e.name
            Runtime = if ($e.runtime) { [int]$e.runtime } else { 0 }
        }
    })
    return [pscustomobject]@{
        TvId         = $TvId
        Season       = $Season
        EpisodeCount = $episodes.Count
        Episodes     = $episodes
        ShowName     = ""
    }
}

# Looks up the season's per-episode runtimes. Every failure (no key, no match, offline,
# bad response) returns $null with a one-line note, and classification falls back to
# the median heuristic - this lookup never stops a rip.
function Get-SeriesTmdbSeason {
    param([string]$Title, [int]$Season, $KnownTvId = $null)

    $apiKey = Get-TMDbApiKey
    if (-not $apiKey) {
        Write-Host "TMDb key not set - episode/extra detection will use title lengths only" -ForegroundColor DarkGray
        return $null
    }
    $tmdbSeasonNumber = if ($Season -gt 0) { $Season } else { 1 }
    try {
        $showName = $Title
        $tvId = $KnownTvId
        if (-not $tvId) {
            $show = Find-TMDbTvShow -Title $Title -ApiKey $apiKey
            if (-not $show) {
                Write-Host "TMDb: no TV match for '$Title' - episode/extra detection will use title lengths only" -ForegroundColor DarkGray
                return $null
            }
            $tvId = $show.Id
            $showName = "$($show.Name)$(if ($show.Year) { " ($($show.Year))" })"
        }
        $details = Get-TMDbSeasonDetails -TvId $tvId -Season $tmdbSeasonNumber -ApiKey $apiKey
        if (-not $details -or $details.EpisodeCount -eq 0) {
            Write-Host "TMDb: no episode data for season $tmdbSeasonNumber of $showName - using title lengths only" -ForegroundColor DarkGray
            return $null
        }
        $details.ShowName = $showName
        Write-Host "TMDb: $showName, season $tmdbSeasonNumber - $($details.EpisodeCount) episode(s)" -ForegroundColor Gray
        return $details
    } catch {
        Write-Host "TMDb season lookup failed ($($_.Exception.Message)) - using title lengths only" -ForegroundColor DarkGray
        return $null
    }
}

# ---------------------------------------------------------------------------
# TheDiscDB disc lookup (optional, fail-soft) - https://thediscdb.com
# ---------------------------------------------------------------------------
#
# TheDiscDB maps each MakeMKV title on a known disc to an episode (season/episode) or a
# named extra. It is keyed by a "content hash" of the disc's file sizes, so the disc is
# identified exactly - not by guessing from its name - and no API key is needed.
#
# Content hash (TheDiscDb/web: DiscScanner.cs + HashingExtensions.cs):
#   Blu-ray / UHD: every *.m2ts directly inside BDMV\STREAM
#   DVD:           every file directly inside VIDEO_TS
#   files ordered by name; MD5 over each file's size as a little-endian Int64;
#   uppercase hex with no separators (32 characters).
# Only the directory listing is read - no file contents - so it is quick, but it needs
# the disc in the drive. rip-disc.ps1 therefore computes it BEFORE the rip (the disc is
# ejected after Step 1) and hands the hash to continue-rip.ps1 as -DiscDbHash.

$script:DiscDbEndpoint = 'https://thediscdb.com/graphql'

# Pure hash over a list of sizes, already in TheDiscDB's order. Separate from the disc
# reading so it can be tested against known values.
function Get-DiscDbContentHashFromSizes {
    param([long[]]$Sizes)
    $bytes = New-Object System.Collections.Generic.List[byte]
    foreach ($s in $Sizes) { $bytes.AddRange([BitConverter]::GetBytes([long]$s)) }
    $md5 = [System.Security.Cryptography.MD5]::Create()
    try {
        $digest = $md5.ComputeHash($bytes.ToArray())
    } finally {
        $md5.Dispose()
    }
    return ([BitConverter]::ToString($digest) -replace '-', '')
}

# Reads the disc's file listing and returns @{ Hash; Format; FileCount }, or $null when
# the drive has no BDMV\STREAM or VIDEO_TS (not a video disc, or not readable).
function Get-DiscDbContentHash {
    param([string]$DriveRoot)
    if ([string]::IsNullOrWhiteSpace($DriveRoot)) { return $null }
    $root = $DriveRoot.TrimEnd('\') + '\'

    $files = @()
    $format = $null
    $stream = Join-Path $root 'BDMV\STREAM'
    if (Test-Path -LiteralPath $stream -PathType Container) {
        $files = @(Get-ChildItem -LiteralPath $stream -File -Force -ErrorAction Stop | Where-Object { $_.Extension -eq '.m2ts' })
        $format = 'Blu-ray'
    }
    if ($files.Count -eq 0) {
        # TheDiscDB does not fall back to VIDEO_TS on a disc that has BDMV or AACS.
        if ((Test-Path -LiteralPath (Join-Path $root 'BDMV')) -or (Test-Path -LiteralPath (Join-Path $root 'AACS'))) { return $null }
        $videoTs = Join-Path $root 'VIDEO_TS'
        if (Test-Path -LiteralPath $videoTs -PathType Container) {
            $files = @(Get-ChildItem -LiteralPath $videoTs -File -Force -ErrorAction Stop)
            $format = 'DVD'
        }
    }
    if ($files.Count -eq 0) { return $null }

    # TheDiscDB sorts with .NET's default (culture-aware) string comparer; on-disc names
    # (00001.m2ts, VTS_01_1.VOB) sort the same under any culture, invariant used here.
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($f in $files) { $list.Add($f) }
    $list.Sort([System.Comparison[object]] { param($a, $b) [string]::Compare($a.Name, $b.Name, [System.StringComparison]::InvariantCulture) })

    return [pscustomobject]@{
        Hash      = Get-DiscDbContentHashFromSizes -Sizes @($list | ForEach-Object { [long]$_.Length })
        Format    = $format
        FileCount = $list.Count
    }
}

# Single seam for every TheDiscDB HTTP call - tests replace this function with a mock.
# Short timeout: the lookup happens before the rip starts and must never hold it up.
function Invoke-DiscDbRequest {
    param([string]$Body)
    return Invoke-RestMethod -Uri $script:DiscDbEndpoint -Method Post -ContentType 'application/json' -Body $Body -TimeoutSec 8
}

# "0:21:35" -> 1295. $null for anything unparseable.
function ConvertFrom-DiscDbDuration {
    param([string]$Text)
    if ("$Text" -match '^\s*(?:(\d+):)?(\d{1,2}):(\d{2})\s*$') {
        $h = if ($Matches[1]) { [int]$Matches[1] } else { 0 }
        return ($h * 3600) + ([int]$Matches[2] * 60) + [int]$Matches[3]
    }
    return $null
}

function ConvertTo-DiscDbInt {
    param($Value)
    if ("$Value" -match '^\s*(\d+)\s*$') { return [int]$Matches[1] }
    return $null
}

# Looks the content hash up. Returns the disc record, or $null when TheDiscDB has no
# disc with that hash. Throws on transport errors and GraphQL errors - the caller
# (Get-SeriesDiscDbLookup) turns those into a silent fallback.
function Find-DiscDbDisc {
    param([string]$ContentHash)

    # Filters at every level, so only the one matching disc (with its titles) comes
    # back - about 3 KB instead of every disc of a complete-series box set.
    $query = 'query($hash: String!) { mediaItems(where: { releases: { some: { discs: { some: { contentHash: { eq: $hash } } } } } }) { nodes { title type year releases(where: { discs: { some: { contentHash: { eq: $hash } } } }) { slug title discs(where: { contentHash: { eq: $hash } }) { index name format contentHash titles { index sourceFile duration size itemType season episode item { title type season episode } } } } } } }'
    $body = @{ query = $query; variables = @{ hash = $ContentHash } } | ConvertTo-Json -Depth 5 -Compress
    $response = Invoke-DiscDbRequest -Body $body

    if ($null -eq $response) { throw "empty response" }
    if ($response.errors) { throw "TheDiscDB error: $(@($response.errors)[0].message)" }

    $found = @()
    foreach ($media in @($response.data.mediaItems.nodes)) {
        if ($null -eq $media) { continue }
        foreach ($release in @($media.releases)) {
            if ($null -eq $release) { continue }
            foreach ($disc in @($release.discs)) {
                if ($disc -and "$($disc.contentHash)" -ieq $ContentHash) {
                    $found += [pscustomobject]@{ Media = $media; Release = $release; Disc = $disc }
                }
            }
        }
    }
    if ($found.Count -eq 0) { return $null }

    # The same pressing can sit in several releases (e.g. a season set and a complete
    # set); the title mapping is per disc, so the first is as good as any.
    $pick = $found[0]
    $titles = @(foreach ($t in @($pick.Disc.titles)) {
        if ($null -eq $t) { continue }
        $item = $t.item
        $itemType = if ($item -and $item.type) { "$($item.type)" } elseif ($item -and $t.itemType) { "$($t.itemType)" } else { $null }
        $seasonText = if ($item -and $item.season) { $item.season } else { $t.season }
        $episodeText = if ($item -and $item.episode) { $item.episode } else { $t.episode }
        [pscustomobject]@{
            Index       = [int]$t.index
            SourceFile  = $t.sourceFile
            DurationSec = ConvertFrom-DiscDbDuration $t.duration
            Size        = $t.size
            # $null = TheDiscDB lists the title but has not identified it (play-all,
            # menu loop, warning screen...). Such a title still takes part in lining
            # files up, but never decides what a file is.
            ItemType    = $itemType
            Season      = if ($item) { ConvertTo-DiscDbInt $seasonText } else { $null }
            Episode     = if ($item) { ConvertTo-DiscDbInt $episodeText } else { $null }
            Name        = if ($item) { "$($item.title)" } else { "" }
        }
    })

    $mediaText = "$($pick.Media.title)$(if ($pick.Media.year) { " ($($pick.Media.year))" })"
    $releaseText = if ($pick.Release.title) { " - $($pick.Release.title)" } else { "" }
    $discText = if ($pick.Disc.name) { ", $($pick.Disc.name)" } else { ", disc $($pick.Disc.index)" }
    return [pscustomobject]@{
        ContentHash  = $ContentHash
        MediaTitle   = $pick.Media.title
        MediaType    = $pick.Media.type
        Year         = $pick.Media.year
        ReleaseTitle = $pick.Release.title
        ReleaseSlug  = $pick.Release.slug
        DiscIndex    = [int]$pick.Disc.index
        DiscName     = $pick.Disc.name
        Format       = $pick.Disc.format
        Description  = "$mediaText$releaseText$discText"
        MatchCount   = $found.Count
        Titles       = $titles
    }
}

# Fail-soft wrapper used by both scripts. ALWAYS returns an object:
#   ContentHash - the disc's hash ("" if it could not be read), kept even when the
#                 lookup fails so a continue-rip.ps1 run can try again later
#   Disc        - the Find-DiscDbDisc record, or $null
#   Message     - one line describing the outcome, for the session log
# Pass -ContentHash when it is already known (continue-rip.ps1), otherwise -DriveRoot.
# Nothing here throws; every failure falls back to TMDb / median with one line shown.
function Get-SeriesDiscDbLookup {
    param([string]$DriveRoot = "", [string]$ContentHash = "", [switch]$Disabled, [string]$NoDriveReason = "",
          # No internet (rip-disc.ps1's Test-OnlineOnce): the hash is still read, for the
          # continue-rip.ps1 command, but nothing is asked of TheDiscDB.
          [switch]$Offline)

    $result = [pscustomobject]@{ ContentHash = "$ContentHash".Trim().ToUpper(); Disc = $null; Message = "" }

    if ($Disabled) {
        $result.Message = "TheDiscDB: lookup off (-NoDiscDb) - episode/extra detection uses TMDb / title lengths"
    } else {
        try {
            if (-not $result.ContentHash) {
                if (-not $DriveRoot) {
                    $reason = if ($NoDriveReason) { $NoDriveReason } else { 'no disc hash available' }
                    $result.Message = "TheDiscDB: $reason - using TMDb / title lengths"
                } else {
                    $hashInfo = Get-DiscDbContentHash -DriveRoot $DriveRoot
                    if ($hashInfo) {
                        $result.ContentHash = $hashInfo.Hash
                    } else {
                        $result.Message = "TheDiscDB: no BDMV\STREAM or VIDEO_TS readable on $DriveRoot - using TMDb / title lengths"
                    }
                }
            } elseif ($result.ContentHash -notmatch '^[0-9A-F]{32}$') {
                $result.Message = "TheDiscDB: '$ContentHash' is not a valid disc hash (32 hex characters) - using TMDb / title lengths"
                $result.ContentHash = ""
            }

            if (-not $result.Message -and $Offline) {
                $result.Message = "TheDiscDB: no internet connection - cannot check this disc online; using TMDb / title lengths"
            }
            if (-not $result.Message) {
                $disc = Find-DiscDbDisc -ContentHash $result.ContentHash
                if ($disc) {
                    $identified = @($disc.Titles | Where-Object { $_.ItemType }).Count
                    $result.Disc = $disc
                    $result.Message = "TheDiscDB: matched $($disc.Description) [$($result.ContentHash)] - $identified of $(@($disc.Titles).Count) title(s) identified"
                    Write-Host $result.Message -ForegroundColor Gray
                    return $result
                }
                $result.Message = "TheDiscDB: disc $($result.ContentHash) is not in the database - using TMDb / title lengths"
            }
        } catch {
            $result.Disc = $null
            $result.Message = "TheDiscDB lookup failed ($($_.Exception.Message)) - using TMDb / title lengths"
        }
    }
    Write-Host $result.Message -ForegroundColor DarkGray
    return $result
}

# Lowest episode number TheDiscDB lists on this disc for -Season (any season when
# -Season is 0). Used as the default answer at the Disc 2+ start-episode prompt.
function Get-DiscDbFirstEpisode {
    param([object]$DiscDbDisc, [int]$Season = 0)
    if (-not $DiscDbDisc) { return $null }
    $eps = @($DiscDbDisc.Titles | Where-Object {
        $_.ItemType -eq 'Episode' -and $null -ne $_.Episode -and $_.Episode -ge 1 -and
        ($Season -le 0 -or $null -eq $_.Season -or $_.Season -eq $Season)
    } | ForEach-Object { $_.Episode })
    if ($eps.Count -eq 0) { return $null }
    return [int](($eps | Measure-Object -Minimum).Minimum)
}

# Lines the ripped files up with TheDiscDB's titles and returns
# @{ <file name> = <TheDiscDB title> } for each file that lines up.
#
# TheDiscDB's title index is MakeMKV's own title number, but the numbers in our file
# names (title_t03) can drift from it: MakeMKV's minimum-length setting drops short
# titles (TheDiscDB lists even 9-second clips), Step 2 skips the play-all composite,
# and MakeMKV versions differ. Durations alone are not enough either - episodes on one
# disc are often within a second or two of each other. So this is an order-preserving
# alignment (dynamic programming, like a diff): files and TheDiscDB titles are both in
# MakeMKV order, a file may pair with a title only if their durations agree within
# max(-ToleranceMinSec, -TolerancePct), and the alignment with the most pairs wins;
# ties go to the closest durations, then to the smallest title-number drift.
function Get-DiscDbTitleMatches {
    param(
        [object[]]$Titles,
        [object]$DiscDbDisc,
        [double]$TolerancePct = 0.01,
        [double]$ToleranceMinSec = 5
    )
    $map = @{}
    if (-not $DiscDbDisc -or -not $Titles -or $Titles.Count -eq 0) { return $map }
    $dd = @($DiscDbDisc.Titles | Where-Object { $null -ne $_ } | Sort-Object Index)
    if ($dd.Count -eq 0) { return $map }

    $files = @($Titles)
    $n = $files.Count
    $m = $dd.Count
    $fileIndex = @(for ($i = 0; $i -lt $n; $i++) {
        if ("$($files[$i].Name)" -match '_t(\d+)\.[^.]+$') { [int]$Matches[1] } else { $i }
    })

    $score = New-Object 'double[,]' ($n + 1), ($m + 1)
    $move = New-Object 'int[,]' ($n + 1), ($m + 1)   # 1 = skip file, 2 = skip title, 3 = pair
    for ($i = 1; $i -le $n; $i++) { $move[$i, 0] = 1 }
    for ($j = 1; $j -le $m; $j++) { $move[0, $j] = 2 }

    for ($i = 1; $i -le $n; $i++) {
        $fd = $files[$i - 1].DurationSec
        for ($j = 1; $j -le $m; $j++) {
            $best = $score[($i - 1), $j]; $mv = 1
            if ($score[$i, ($j - 1)] -gt $best) { $best = $score[$i, ($j - 1)]; $mv = 2 }
            $td = $dd[$j - 1].DurationSec
            if ($null -ne $fd -and [double]$fd -gt 0 -and $null -ne $td -and $td -gt 0) {
                $diff = [math]::Abs([double]$fd - [double]$td)
                if ($diff -le [math]::Max($ToleranceMinSec, $td * $TolerancePct)) {
                    $w = 10000 - ($diff * 10) - [math]::Abs($dd[$j - 1].Index - $fileIndex[$i - 1])
                    if ($score[($i - 1), ($j - 1)] + $w -gt $best) { $best = $score[($i - 1), ($j - 1)] + $w; $mv = 3 }
                }
            }
            $score[$i, $j] = $best
            $move[$i, $j] = $mv
        }
    }

    $i = $n; $j = $m
    while ($i -gt 0 -and $j -gt 0) {
        switch ($move[$i, $j]) {
            3 { $map[$files[$i - 1].Name] = $dd[$j - 1]; $i--; $j-- }
            2 { $j-- }
            default { $i-- }
        }
    }
    return $map
}
