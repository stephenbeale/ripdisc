<#
.SYNOPSIS
    Renames series episodes that are ALREADY ripped on disk to <Title>-S##-E##, moving
    extras into the series-level Season 0 folder, with a manifest and undo script for every folder.

.DESCRIPTION
    The retroactive twin of a live `rip-disc.ps1 -Series` rip: same naming, same episode vs
    extra detection (TMDb runtimes, median length, play-all detection), same confirmation
    table, same rename-manifest.csv + undo-rename.ps1 - it simply runs them over folders
    that already exist (SeriesEpisodes.ps1 does the work; this is the driver).

    SAFE BY DEFAULT: without -Apply it only shows the plan for every folder and changes
    nothing (-WhatIf means the same dry run, even alongside -Apply). With -Apply, each
    folder shows its table and asks (Enter accepts, n leaves the folder alone, e edits
    episode/extra); -Yes accepts every table without asking.
    Before any file in a folder moves, rename-manifest.csv (OriginalName, NewName, Kind,
    OriginalPath, NewPath, Timestamp) is written there and undo-rename.ps1 is copied next
    to it, so the original file names are always recoverable. Nothing is ever overwritten,
    and files already named <Title>-S##-E##/-Extra## are left alone.

    Episode numbers continue across the discs of a season (Disc2 starts after Disc1's last
    episode), whether the earlier discs are already renamed or only planned in this run.
    A file whose name already carries its number ("Show S04E21 Title.mp4", "Show S01 Ep02.mp4")
    keeps that number, so a missing episode leaves a gap rather than shifting the rest.

    Not touched: the optical drive (this only reads file names and video durations).
    TheDiscDB needs the disc's hash from the physical disc, so it is not used here;
    classification uses TMDb (if a key is configured) or title lengths.

.PARAMETER Path
    A series folder (<root>\Silicon Valley), one Season folder, or one DiscN folder
    ("Disc 2" and "<Title>-Disc 2" folders are recognised too; season folders may be
    "Season 2", "Series 2", "<Title> S2" or "<Title> S02").
    A series folder holding the video files itself (no Season / Disc folders) is offered as
    a single series: with -Apply it asks before moving the files into "Season 1" (or
    "Season N" with -Season N; -Yes skips the question), then renames them as usual.

.PARAMETER Title
    Series title used in the new names. Default: the series folder's name.

.PARAMETER Season
    Season number when the path has no "Season N" folder (default: S01 fallback).

.PARAMETER StartEpisode
    First episode number for the first folder of each season (default 1). Later discs
    continue automatically.

.PARAMETER MarkSpecial
    File name wildcard(s), matched against the ORIGINAL names, to make specials
    (<Title>-S00-E##, in the series Season 0 folder), whatever their length says.
    Titles 1.6x longer than expected are flagged as possible specials, but only this
    (or the prompt's edit, 2s) makes one.

.PARAMETER MarkExtra
    File name wildcard(s) to make extras, whatever their length says.

.PARAMETER MarkEpisode
    File name wildcard(s) to make episodes, whatever their length says.

.PARAMETER Renumber
    Number every episode again, in disc order, even files already named <Title>-S##-E##
    (with or without a year in the title), ignoring the numbers in their names. For discs
    that repeat each other's numbers (Disc 2 holding E02/E03 while Disc 1 holds E01/E02).
    Files already right show as "unchanged". When new names overlap current ones in a
    folder, files go through temporary names; both steps are in the manifest, so
    undo-rename.ps1 still restores every name. Extras are left alone.

.PARAMETER EpisodeNames
    Also put each episode's own name in its file name (<Title>-S01-E05 - Barbarossa.mp4). The
    names come from TVmaze (free, no key), by season and episode number. Files that already have
    their number get the name added. Check them: some DVD sets use another order.

.PARAMETER TvMazeId
    With -EpisodeNames: which series to use when several share the title. The ids are listed then.

.PARAMETER Apply
    Actually rename. Without it, dry run only.

.PARAMETER PlanJson
    Also write the plan (or, with -Apply, what was done) to this JSON file. Used by RipDiscGui.exe.

.PARAMETER MarksJson
    JSON file of exact original file names and what each one is: {"title_t03.mp4": "Extra"}
    (Episode, Extra or Special). Same as the -Mark parameters without wildcards. Used by RipDiscGui.exe.

.PARAMETER BusyJson
    JSON file with a list of folders that running rips are saving into. They are left out, and so are
    the later discs of the same season, whose numbers depend on them. Used by RipDiscGui.exe.

.PARAMETER Yes
    With -Apply: accept each folder's table without asking.

.PARAMETER NoTmdb
    Do not look up TMDb runtimes (use title lengths only).

.EXAMPLE
    .\rename-series.ps1 "F:\Series\Silicon Valley"                 # preview everything

.EXAMPLE
    .\rename-series.ps1 "F:\Series\Silicon Valley\Season 3" -Apply # rename Season 3, confirming each disc

.EXAMPLE
    .\rename-series.ps1 "F:\Series\The World at War" -EpisodeNames # preview with the episodes' own names

.EXAMPLE
    .\rename-series.ps1 "F:\Series\Silicon Valley\Season 3\Disc2" -StartEpisode 6 -Apply

.EXAMPLE
    .\rename-series.ps1 "F:\Series\Boys from the Black Stuff\Season 1" -MarkSpecial "*Disc 1 - E01*" -Apply
.EXAMPLE
    .\rename-series.ps1 "F:\Series\Fred Dibnah's World of Steam, Steel and Stone (2006)" -Renumber   # preview renumbering every disc
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory, Position = 0)]
    [string]$Path,
    [string]$Title = "",
    [int]$Season = 0,
    [int]$StartEpisode = 0,
    [switch]$Apply,
    [switch]$Yes,
    [switch]$NoTmdb,
    [string[]]$MarkSpecial = @(),
    [string[]]$MarkExtra = @(),
    [string[]]$MarkEpisode = @(),
    [switch]$Renumber,
    [switch]$EpisodeNames,
    [int]$TvMazeId = 0,
    [string]$PlanJson = "",
    [string]$MarksJson = "",
    [string]$BusyJson = ""
)

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    Write-Error "Folder not found: $Path"
    exit 1
}
if ($WhatIfPreference) {
    # -WhatIf is the dry run this script already does without -Apply.
    if ($Apply) { Write-Host "-WhatIf given: dry run only, -Apply ignored." -ForegroundColor Yellow }
    $Apply = $false
}
if ($Yes -and -not $Apply) {
    Write-Host "Note: -Yes only matters with -Apply; this is a dry run." -ForegroundColor DarkGray
}

. (Join-Path $PSScriptRoot "Load-Config.ps1")
. (Join-Path $PSScriptRoot "SeriesEpisodes.ps1")
. (Join-Path $PSScriptRoot "SeriesRetroRename.ps1")

$script:LogFile = Join-Path $env:TEMP ("ripdisc-rename-series-{0}.log" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
function Write-Log {
    param([string]$Message)
    if ($Apply) { Add-Content -LiteralPath $script:LogFile -Value ("{0} {1}" -f (Get-Date -Format 'HH:mm:ss'), $Message) }
}

$markKinds = @{}
foreach ($m in $MarkEpisode) { $markKinds[$m] = 'Episode' }
foreach ($m in $MarkExtra) { $markKinds[$m] = 'Extra' }
foreach ($m in $MarkSpecial) { $markKinds[$m] = 'Special' }
if ($MarksJson) {
    # Exact names: [ ] in a file name must not act as wildcards
    $marks = Get-Content -LiteralPath $MarksJson -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($m in $marks.PSObject.Properties) {
        if ($m.Value -notin @('Episode', 'Extra', 'Special')) { Write-Error "Unknown kind in ${MarksJson}: $($m.Value)"; exit 1 }
        $markKinds[[System.Management.Automation.WildcardPattern]::Escape($m.Name)] = $m.Value
    }
}

$busy = @()
if ($BusyJson) { $busy = @(Get-Content -LiteralPath $BusyJson -Raw -Encoding UTF8 | ConvertFrom-Json | ForEach-Object { $_ }) }

$summary = Invoke-SeriesRetroRename -Root $Path -Title $Title -Season $Season -StartEpisode $StartEpisode `
    -Apply:$Apply -Yes:$Yes -NoTmdb:$NoTmdb -MarkKinds $markKinds -Renumber:$Renumber `
    -EpisodeNames:$EpisodeNames -TvMazeId $TvMazeId -Busy $busy `
    -HandBrakePath $script:Config_HandBrakePath `
    -UndoScriptSource (Join-Path $PSScriptRoot "undo-rename.ps1")
if ($PlanJson) {
    $items = @(foreach ($r in $summary.Results) {
        foreach ($p in $r.Result.Plan) {
            [pscustomobject]@{ Folder = $r.Unit.Directory; OriginalName = $p.OriginalName; NewName = $p.FileName; Kind = $p.Kind
                DurationSec = $p.DurationSec; Note = "$($p.Note)"; Skip = [bool]$p.Skip }
        }
    })
    $report = [pscustomobject]@{ Folders = $summary.Units; Renamed = $summary.Renamed; Skipped = $summary.Skipped
        Failed = @($summary.Results | Where-Object { $_.Result.Failed }).Count; Items = $items; Names = $summary.Names
        LeftOut = @($summary.LeftOut | Where-Object { $_ })
        Locked = @($summary.Locked | Where-Object { $_ }) }
    [System.IO.File]::WriteAllText($PlanJson, (ConvertTo-Json -InputObject $report -Depth 6))
}
if ($Apply -and $summary.Units -gt 0) { Write-Host "Log: $script:LogFile" -ForegroundColor Gray }
