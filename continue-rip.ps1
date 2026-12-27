param(
    [Parameter()]
    [string]$title = "",

    # Which step to resume from. Accepts a number (2, 3, 4) or a name
    # (handbrake, organize, open). Omit it to pick from a menu.
    [Parameter()]
    [Alias("Step", "From")]
    [string]$FromStep = "",

    [Parameter()]
    [switch]$Series,

    [Parameter()]
    [int]$Season = 0,

    [Parameter()]
    [int]$Disc = 1,

    [Parameter()]
    [string]$OutputDrive = "E:",

    [Parameter()]
    [switch]$Extras,

    [Parameter()]
    [switch]$Bluray,

    [Parameter()]
    [switch]$Documentary,

    [Parameter()]
    [switch]$Tutorial,

    [Parameter()]
    [switch]$Fitness,

    [Parameter()]
    [switch]$Music,

    [Parameter()]
    [switch]$Surf,

    # The film itself is split across discs (Dances with Wolves, Gettysburg, 1900): this
    # -Disc N holds Part N of the film, not special features. Named "<Title>-Part N" in the
    # film's folder; Part 2+ also renames Disc 1's "<Title>-Feature" to "<Title>-Part 1" so
    # Jellyfin plays the parts as one film.
    [Parameter()]
    [switch]$FilmPart,

    [Parameter()]
    [int]$StartEpisode = 1,

    # Episode titles for a genre-series disc, in the order the files are processed.
    # Unlike rip-disc.ps1 there is no disc-label fallback here - this script never reads
    # the disc, so an episode is titled only if you name it explicitly.
    [Parameter()]
    [string[]]$EpisodeNames = @(),

    # Accepted for command-line compatibility with rip-disc.ps1 so a failed rip
    # command can be pasted here unchanged. This script never reads the disc,
    # so both values are ignored.
    [Parameter()]
    [string]$Drive = "",

    [Parameter()]
    [int]$DriveIndex = -1,

    # Non-interactive: skip the "press Enter to start" confirmation, and for plain -Series
    # take the suggested start episode (Disc 2+) and accept the rename table as planned.
    # Both automatic choices are written to the log.
    [Parameter()]
    [switch]$Yes,

    # Re-encode MKV files even when a matching MP4 already exists.
    [Parameter()]
    [Alias("ReEncode")]
    [switch]$Force,

    # Skip the completion fanfare ([Console]::Beep melody) played at the end of a run.
    [Parameter()]
    [switch]$NoSound,

    # Accepted for command-line compatibility with rip-disc.ps1 so a failed rip
    # command can be pasted here unchanged. This script never ejects the disc
    # (that only happens during the MakeMKV rip step, which this script skips),
    # so the value is ignored.
    [Parameter()]
    [switch]$NoEject,

    # TheDiscDB content hash of the disc, as read by rip-disc.ps1 before the rip (it is in
    # the printed retry command and the session log). This script never reads the disc,
    # so without it the TheDiscDB lookup is skipped and naming uses TMDb / title lengths.
    [Parameter()]
    [string]$DiscDbHash = "",

    # Skip the TheDiscDB lookup even when -DiscDbHash is given.
    [Parameter()]
    [switch]$NoDiscDb,

    # Year in the movie / genre-film folder name ("Slow Dance (2014)"), as printed in
    # rip-disc.ps1's retry command. Without it an existing "<title>" or "<title> (YYYY)"
    # folder is used when there is exactly one.
    [Parameter()]
    [ValidatePattern('^(\d{4})?$')]
    [string]$Year = "",

    # Folder for a genre with no switch of its own (<drive>\<Genre>\<Title>), as printed
    # in rip-disc.ps1's retry command after -Genre / a -Basketball style switch.
    [Parameter()]
    [string]$Genre = "",

    [Parameter()]
    [switch]$Help
)

# ========== LOAD CONFIG ==========
. (Join-Path $PSScriptRoot "Load-Config.ps1")
# Plain -Series episode/extra naming, rename manifest and TMDb season lookup - the same
# file rip-disc.ps1 uses, so a resumed rip names files exactly like the original run.
. (Join-Path $PSScriptRoot "SeriesEpisodes.ps1")
# Rip tickets: finishing here clears the "didn't finish" note rip-disc.ps1 left for this rip
. (Join-Path $PSScriptRoot "RipTickets.ps1")

# Apply config defaults to parameters that weren't explicitly passed
if (-not $PSBoundParameters.ContainsKey('OutputDrive')) { $OutputDrive = $script:Config_DefaultOutputDrive }
# Whether -StartEpisode was given (rip-disc.ps1's retry command always passes it once it
# has been answered there). Decides whether the Disc 2+ prompt below is needed.
$script:StartEpisodeExplicit = $PSBoundParameters.ContainsKey('StartEpisode')

# ========== GENRE SERIES (e.g. multi-disc documentary box sets) ==========
# See rip-disc.ps1 for the full explanation. Mirrored here so continuing a genre
# series rip (e.g. resuming Step 3 after an interrupted encode) organizes files
# the same way the original rip-disc.ps1 run would have.
$script:GenreLabel = if ($Documentary) { "Documentary" } elseif ($Tutorial) { "Tutorial" } elseif ($Fitness) { "Fitness" } elseif ($Music) { "Music" } elseif ($Surf) { "Surf" } elseif ($Genre) { $Genre } else { $null }
$script:GenreFolder = if ($Documentary) { "Documentaries" } elseif ($Tutorial) { "Tutorials" } elseif ($Fitness) { "Fitness" } elseif ($Music) { "Music" } elseif ($Surf) { "Surf" } elseif ($Genre) { $Genre } else { $null }
$script:IsGenreSeries = $Series -and ($null -ne $script:GenreLabel)

# One part of a film or documentary split across discs: -FilmPart, or -Documentary together
# with an EXPLICIT -Disc N (no -Series, no -Extras). The disc's feature is named
# "<Title>-Part N" and stays in the title folder like a Feature file does, rather than being
# treated as a Special Features disc. Without either, -Disc 2+ is special features as before.
$script:FeaturePart = (-not $Series) -and (-not $Extras) -and ([bool]$FilmPart -or ([bool]$Documentary -and $PSBoundParameters.ContainsKey('Disc')))

# ========== STEP DEFINITIONS ==========
$script:AllSteps = @(
    @{ Number = 1; Key = "makemkv";   Name = "MakeMKV rip";        Description = "Rip the disc to MKV files";             Needs = "a disc in the drive"; Resumable = $false }
    @{ Number = 2; Key = "handbrake"; Name = "HandBrake encoding"; Description = "Encode the MKV files to MP4";           Needs = "MKV files in the MakeMKV temp folder"; Resumable = $true }
    @{ Number = 3; Key = "organize";  Name = "Organize files";     Description = "Rename, prefix and move the MP4 files"; Needs = "MP4 files in the output folder"; Resumable = $true }
    @{ Number = 4; Key = "open";      Name = "Open directory";     Description = "Open the finished folder in Explorer";  Needs = "the output folder to exist"; Resumable = $true }
)
$script:CompletedSteps = @()
$script:CurrentStep = $null
$script:LastWorkingDirectory = $null

function Get-Step {
    param([int]$Number)
    return $script:AllSteps | Where-Object { $_.Number -eq $Number }
}

function Get-StepByKey {
    param([string]$Key)
    return $script:AllSteps | Where-Object { $_.Key -eq $Key }
}

# Accepts "2", "handbrake", "encode", etc. Returns the canonical key or $null.
function Resolve-StepKey {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    switch -Regex ($Value.Trim()) {
        '^(1|makemkv|rip|makemkvrip)$'          { return "makemkv" }
        '^(2|handbrake|encode|encoding|hb)$'    { return "handbrake" }
        '^(3|organize|organise|rename|files)$'  { return "organize" }
        '^(4|open|openfolder|folder|explorer)$' { return "open" }
        default                                 { return $null }
    }
}

function Complete-CurrentStep {
    if ($script:CurrentStep) {
        $script:CompletedSteps += $script:CurrentStep
        Write-Host ("`n[DONE] Step {0}/4 - {1}" -f $script:CurrentStep.Number, $script:CurrentStep.Name) -ForegroundColor Green
    }
}

function Get-RemainingSteps {
    $completedNumbers = $script:CompletedSteps | ForEach-Object { $_.Number }
    return $script:AllSteps | Where-Object { $_.Number -notin $completedNumbers }
}

# "[x] 1  [>] 2  [ ] 3  [ ] 4" - completed / current / pending
function Get-StepProgressBar {
    param([int]$CurrentNumber)
    $completedNumbers = @($script:CompletedSteps | ForEach-Object { $_.Number })
    $parts = foreach ($step in $script:AllSteps) {
        if ($step.Number -eq $CurrentNumber) { "[>] $($step.Number)" }
        elseif ($completedNumbers -contains $step.Number) { "[x] $($step.Number)" }
        else { "[ ] $($step.Number)" }
    }
    return ($parts -join "  ")
}

# Printed at the top of every step so it is always obvious what is running.
function Show-StepBanner {
    param([int]$StepNumber)
    $step = Get-Step -Number $StepNumber
    $script:CurrentStep = $step
    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host (" STEP {0} OF 4 - {1}" -f $step.Number, $step.Name.ToUpper()) -ForegroundColor Green
    Write-Host (" {0}" -f $step.Description) -ForegroundColor Gray
    Write-Host "========================================" -ForegroundColor Green
    Write-Host (" Progress: {0}" -f (Get-StepProgressBar -CurrentNumber $StepNumber)) -ForegroundColor DarkGray
    Write-Host ""
}


function Get-TitleSummary {
    $contentType = Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray
    $summary = "$contentType`: $title"
    if ($Series) {
        if ($Season -gt 0) {
            $summary += " - Season $Season, Disc $Disc"
        } else {
            $summary += " - Disc $Disc"
        }
    } elseif ($Extras) {
        $summary += " (Extras)"
    } elseif ($Disc -gt 1) {
        $summary += " (Disc $Disc - Special Features)"
    }
    return $summary
}

function Show-StepsSummary {
    param([switch]$ShowRemaining)

    Write-Host "`n--- STEPS COMPLETED ---" -ForegroundColor Green
    if ($script:CompletedSteps.Count -eq 0) {
        Write-Host "  (none)" -ForegroundColor Gray
    } else {
        foreach ($step in $script:CompletedSteps) {
            Write-Host ("  [x] Step {0}/4  {1,-20}  {2}" -f $step.Number, $step.Name, $step.Description) -ForegroundColor Green
        }
    }

    if ($ShowRemaining) {
        $remaining = Get-RemainingSteps
        if ($remaining.Count -gt 0) {
            Write-Host "`n--- STEPS REMAINING ---" -ForegroundColor Yellow
            foreach ($step in $remaining) {
                Write-Host ("  [ ] Step {0}/4  {1,-20}  {2}" -f $step.Number, $step.Name, $step.Description) -ForegroundColor Yellow
            }
            # Sort-Object with a bare property name silently sorts DESCENDING on PS 5.1
            # when the pipeline objects are [hashtable] (as $script:AllSteps entries
            # are) rather than [PSCustomObject] - it doesn't resolve the "property" via
            # the same adapter that dot-notation member access uses. A script block
            # comparator reads the value directly and sorts correctly either way.
            $resumable = @($remaining | Where-Object { $_.Resumable } | Sort-Object { $_.Number })
            if ($resumable.Count -gt 0) {
                $next = $resumable[0]
                Write-Host ("`n  To pick up from here: .\continue-rip.ps1 -title `"{0}`" -FromStep {1}" -f $title, $next.Number) -ForegroundColor Cyan
            }
        }
    }
}

# Pre-written "tell a friend" email for the end screen. A mailto: link opens a new
# message in the user's default email app with the subject and body filled in; they
# only add the friend's address (and their name after "All the best,").
function Get-ShareEmailUri {
    # -Gmail: a new message on Gmail's website, for people with no email app set up in Windows
    param([switch]$Gmail)
    $subject = "Free DVD/Blu-ray/CD ripping tool for media server that I've been using"
    $body = ("Hey, I've been using a free tool called ripdisc to rip home media content - " +
             "it has made things much less manual and faster. You might like to try it out " +
             "here - (see video tutorial below on how to set it up): " +
             "https://github.com/stephenbeale/ripdisc`r`n`r`nAll the best,`r`n")
    $s = [uri]::EscapeDataString($subject)
    $b = [uri]::EscapeDataString($body)
    if ($Gmail) { return "https://mail.google.com/mail/?view=cm&fs=1&su=$s&body=$b" }
    return "mailto:?subject=$s&body=$b"
}

function Show-CoffeeBadge {
    # End-of-run promo box. Every section has the same shape: a 4-line ASCII icon in a
    # fixed-width left column, up to 4 lines of text on the right, a blank row between sections.
    $vt = [char]0x2551
    $w  = 68                       # inner width; the whole box is 2 + 1 + 68 + 1 = 72 columns
    $iw = 9                        # icon column width (icons are at most 8 wide)
    $tw = $w - 1 - $iw - 2         # text column width (1 left margin, 2 gap)
    $hz = [string]::new([char]0x2550, $w)
    $tl = [char]0x2554
    $tr = [char]0x2557
    $bl = [char]0x255A
    $br = [char]0x255D
    $blank = { Write-Host "  $vt" -NoNewline -ForegroundColor DarkGray; Write-Host (" " * $w) -NoNewline; Write-Host "$vt" -ForegroundColor DarkGray }
    $row = {
        param([string]$Icon, $IconColor, [string]$Text, $TextColor)
        if ($Text.Length -gt $tw) { $Text = $Text.Substring(0, $tw) }
        Write-Host "  $vt " -NoNewline -ForegroundColor DarkGray
        Write-Host $Icon.PadRight($iw + 2) -NoNewline -ForegroundColor $IconColor
        if ($Text) { Write-Host $Text.PadRight($tw) -NoNewline -ForegroundColor $TextColor }
        else       { Write-Host (" " * $tw) -NoNewline }
        Write-Host "$vt" -ForegroundColor DarkGray
    }
    $cup  = @(" ) ) )", "(_____)", "|     |", "'-----'")
    $bldg = @(" .----.", " |[][]|", " |_||_|", "/______\")
    Write-Host ""
    Write-Host "  $tl$hz$tr" -ForegroundColor DarkGray
    & $blank
    # --- coffee (top) ---
    & $row $cup[0] 'DarkYellow' "Enjoying this app?" 'White'
    & $row $cup[1] 'DarkYellow' "Consider buying me a coffee!" 'White'
    & $row $cup[2] 'DarkYellow' ">> https://buymeacoffee.com/stephenbeale" 'Yellow'
    & $row $cup[3] 'DarkYellow' "^^^ click here! ^^^" 'Cyan'
    & $blank
    # --- SiteGround ---
    & $row $bldg[0] 'DarkCyan' "I host all my sites on SiteGround - highly" 'Gray'
    & $row $bldg[1] 'DarkCyan' "recommended if you want to make a site!" 'Gray'
    & $row $bldg[2] 'DarkCyan' ">> https://siteground.com/go/steve (affiliate)" 'Yellow'
    & $row $bldg[3] 'DarkCyan' "Click to check it out and support my projects!" 'Cyan'
    & $blank
    Write-Host "  $vt " -NoNewline -ForegroundColor DarkGray; Write-Host ("More free tools by me - click a link to try one:".PadRight($w - 1)) -NoNewline -ForegroundColor White; Write-Host "$vt" -ForegroundColor DarkGray
    & $blank
    # --- other tools ---
    $icons = @{
        ripdisc   = @("  .---.", " / (o) \", " \     /", "  '---'")
        ripaudio  = @("  .---,", "  |   |", " _|  _|", "(_) (_)")
        Flyweight = @(".-----.", "|o|=|o|", "|o|=|o|", "'-----'")
    }
    foreach ($p in @(
        @("ripaudio", "Rip audio CDs to FLAC or MP3, fully tagged", "https://github.com/stephenbeale/ripaudio"),
        @("Flyweight", "Cut, annotate and export videos,|ideal for YouTube, Shorts, TikTok", "https://github.com/stephenbeale/flyweight")
    )) {
        $ic = $icons[$p[0]]
        & $row $ic[0] 'DarkGreen' $p[0] 'Green'
        # a "|" in the one-liner splits it over two rows; the link then moves down one
        $d = @($p[1] -split '\|')
        $url = ">> " + $p[2]
        & $row $ic[1] 'DarkGreen' $d[0] 'Gray'
        if ($d.Count -gt 1) { & $row $ic[2] 'DarkGreen' $d[1] 'Gray'; & $row $ic[3] 'DarkGreen' $url 'Cyan' }
        else { & $row $ic[2] 'DarkGreen' $url 'Cyan'; & $row $ic[3] 'DarkGreen' "" 'Gray' }
        & $blank
    }
    # --- share with a friend ---
    # The mailto: link is far wider than the box, so it is shown as a short clickable
    # label (OSC 8) where the terminal supports one; elsewhere the repo URL is shown to pass on.
    $mail = @(".------.", "|\    /|", "| '--' |", "'------'")
    & $row $mail[0] 'DarkMagenta' "Know someone with a shelf of DVDs?" 'White'
    $links = @(@(">> Write it in Gmail", (Get-ShareEmailUri -Gmail)), @(">> Write it in my email app", (Get-ShareEmailUri)))
    if ((Format-TerminalLink -Uri $links[0][1] -Text $links[0][0]) -ne $links[0][0]) {
        & $row $mail[1] 'DarkMagenta' "Email them about ripdisc (Ctrl+click, already written):" 'Gray'
        foreach ($i in 0, 1) {
            # Pad on the visible text only: the escape codes take no columns on screen.
            Write-Host "  $vt " -NoNewline -ForegroundColor DarkGray
            Write-Host $mail[$i + 2].PadRight($iw + 2) -NoNewline -ForegroundColor DarkMagenta
            Write-Host (Format-TerminalLink -Uri $links[$i][1] -Text $links[$i][0]) -NoNewline -ForegroundColor Cyan
            Write-Host (" " * ($tw - $links[$i][0].Length)) -NoNewline
            Write-Host "$vt" -ForegroundColor DarkGray
        }
    } else {
        & $row $mail[1] 'DarkMagenta' "Share ripdisc with a friend:" 'Gray'
        & $row $mail[2] 'DarkMagenta' ">> https://github.com/stephenbeale/ripdisc" 'Cyan'
        & $row $mail[3] 'DarkMagenta' "(send them this link - it has a video guide)" 'Gray'
    }
    & $blank
    # --- coffee (bottom, short) ---
    & $row $cup[0] 'DarkYellow' "" 'White'
    & $row $cup[1] 'DarkYellow' "Enjoyed this? A coffee keeps the tools coming!" 'White'
    & $row $cup[2] 'DarkYellow' ">> https://buymeacoffee.com/stephenbeale" 'Yellow'
    & $row $cup[3] 'DarkYellow' "" 'White'
    & $blank
    Write-Host "  $bl$hz$br" -ForegroundColor DarkGray
    Write-Host ""
}

# ========== USAGE / HELP ==========
function Show-Usage {
    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host " continue-rip.ps1 - resume a failed rip" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "`nPicks up an interrupted rip after the disc has already been read." -ForegroundColor White
    Write-Host "Run it with no arguments to be walked through the options." -ForegroundColor White

    Write-Host "`n--- STEPS ---" -ForegroundColor Cyan
    foreach ($step in $script:AllSteps) {
        if ($step.Resumable) {
            Write-Host ("  {0} / {1,-10} {2,-20}  {3}" -f $step.Number, $step.Key, $step.Name, $step.Description) -ForegroundColor White
            Write-Host ("      needs {0}" -f $step.Needs) -ForegroundColor Gray
        } else {
            Write-Host ("  {0} / {1,-10} {2,-20}  {3}" -f $step.Number, $step.Key, $step.Name, $step.Description) -ForegroundColor DarkGray
            Write-Host "      not available here - use rip-disc.ps1 to read a disc" -ForegroundColor DarkGray
        }
    }

    Write-Host "`n--- PARAMETERS ---" -ForegroundColor Cyan
    Write-Host "  -title <name>       Title as used for the original rip" -ForegroundColor White
    Write-Host "  -FromStep <2|3|4>   Step to resume from (number or name)" -ForegroundColor White
    Write-Host "  -OutputDrive <X>    Output drive letter (default $($script:Config_DefaultOutputDrive))" -ForegroundColor White
    Write-Host "  -Disc <n>           Disc number (default 1)" -ForegroundColor White
    Write-Host "  -Extras             Extras / special-features disc" -ForegroundColor White
    Write-Host "  -Series -Season <n> TV series mode" -ForegroundColor White
    Write-Host "  -Bluray             Blu-ray (subtitle handling + Bluray folder)" -ForegroundColor White
    Write-Host "  -Documentary -Tutorial -Fitness -Music -Surf   Genre folders" -ForegroundColor White
    Write-Host "  -Genre <name>       Any other genre folder (<drive>\<name>\<Title>)" -ForegroundColor White
    Write-Host "  -Force              Re-encode files that already have an MP4 (the old one is kept)" -ForegroundColor White
    Write-Host "                      (by default those are skipped)" -ForegroundColor Gray
    Write-Host "  -DiscDbHash <hash>  TheDiscDB disc hash from the original rip (series naming)" -ForegroundColor White
    Write-Host "  -NoDiscDb           Skip the TheDiscDB lookup" -ForegroundColor White
    Write-Host "  -Year <YYYY>        Year in the movie folder name, e.g. `"Slow Dance (2014)`"" -ForegroundColor White
    Write-Host "  -Yes                Do not ask for confirmation before starting; series naming" -ForegroundColor White
    Write-Host "                      takes the suggested start episode and accepts the table" -ForegroundColor Gray
    Write-Host "  -Help               Show this text" -ForegroundColor White
    Write-Host "  -Drive / -DriveIndex   Accepted but ignored (no disc is read)" -ForegroundColor Gray

    Write-Host "`n--- EXAMPLES ---" -ForegroundColor Cyan
    Write-Host "  .\continue-rip.ps1" -ForegroundColor Yellow
    Write-Host "      Interactive - asks for everything it needs" -ForegroundColor Gray
    Write-Host "  .\continue-rip.ps1 -title `"Inception`" -FromStep 2" -ForegroundColor Yellow
    Write-Host "      Encode MKV files that were already ripped" -ForegroundColor Gray
    Write-Host "  .\continue-rip.ps1 -title `"Metal A Headbangers Journey-Disc 2`" -FromStep 3 -Documentary -OutputDrive F" -ForegroundColor Yellow
    Write-Host "      Organize already-encoded MP4 files" -ForegroundColor Gray
    Write-Host "  .\continue-rip.ps1 -title `"Fargo`" -Series -Season 1 -FromStep organize" -ForegroundColor Yellow
    Write-Host "      Series mode, names work as well as numbers" -ForegroundColor Gray
    Write-Host ""
}

if ($Help) {
    Show-Usage
    exit 0
}

# ========== INTERACTIVE PROMPTS ==========
# Only used to fill in what was not supplied on the command line. A fully
# specified command line never prompts.
# Read-Host returns $null when stdin is exhausted (redirected/non-interactive
# input), which would otherwise spin the prompt loops forever.
function Read-Answer {
    param([string]$Prompt)
    $value = Read-Host $Prompt
    if ($null -eq $value) {
        Write-Host "`nNo input available - this script cannot prompt here." -ForegroundColor Red
        Write-Host "Supply the details on the command line instead, e.g." -ForegroundColor Yellow
        Write-Host "  .\continue-rip.ps1 -title `"My Film`" -FromStep 2" -ForegroundColor Yellow
        exit 1
    }
    return $value.Trim()
}

function Read-TitleInteractive {
    Write-Host "`n--- TITLE ---" -ForegroundColor Cyan
    $tempRootPath = $script:Config_TempRoot
    $candidates = @()
    if ($tempRootPath -and (Test-Path $tempRootPath)) {
        $candidates = @(Get-ChildItem -Path $tempRootPath -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -ne "logs" } |
            Sort-Object LastWriteTime -Descending | Select-Object -First 10)
    }
    if ($candidates.Count -gt 0) {
        Write-Host "Titles with files still in $tempRootPath (most recent first):" -ForegroundColor Gray
        for ($i = 0; $i -lt $candidates.Count; $i++) {
            Write-Host ("  [{0}] {1}" -f ($i + 1), $candidates[$i].Name) -ForegroundColor White
        }
        Write-Host "  [0] Type a title myself" -ForegroundColor Gray
    }
    while ($true) {
        $answer = Read-Answer "`nTitle (or a number from the list)"
        if ([string]::IsNullOrWhiteSpace($answer)) { continue }
        if ($candidates.Count -gt 0 -and $answer -match '^\d+$') {
            $index = [int]$answer
            if ($index -ge 1 -and $index -le $candidates.Count) { return $candidates[$index - 1].Name }
            if ($index -eq 0) {
                $typed = Read-Answer "Title"
                if ($typed) { return $typed }
                continue
            }
            Write-Host "There is no [$index] in the list." -ForegroundColor Red
            continue
        }
        return $answer
    }
}

function Read-ContentTypeInteractive {
    $types = @(
        @{ Label = "Movie (DVD)";      Switch = $null },
        @{ Label = "Movie (Blu-ray)";  Switch = "Bluray" },
        @{ Label = "TV Series";        Switch = "Series" },
        @{ Label = "Documentary";      Switch = "Documentary" },
        @{ Label = "Tutorial";         Switch = "Tutorial" },
        @{ Label = "Fitness";          Switch = "Fitness" },
        @{ Label = "Music";            Switch = "Music" },
        @{ Label = "Surf";             Switch = "Surf" }
    )
    Write-Host "`n--- CONTENT TYPE ---" -ForegroundColor Cyan
    Write-Host "This decides which folder the files end up in." -ForegroundColor Gray
    for ($i = 0; $i -lt $types.Count; $i++) {
        Write-Host ("  [{0}] {1}" -f ($i + 1), $types[$i].Label) -ForegroundColor White
    }
    while ($true) {
        $answer = Read-Answer "`nType [1]"
        if ([string]::IsNullOrWhiteSpace($answer)) { $answer = "1" }
        if ($answer -match '^\d+$') {
            $index = [int]$answer
            if ($index -ge 1 -and $index -le $types.Count) { return $types[$index - 1].Switch }
        }
        Write-Host "Please enter a number between 1 and $($types.Count)." -ForegroundColor Red
    }
}

function Read-StepInteractive {
    Write-Host "`n--- WHICH STEP ---" -ForegroundColor Cyan
    Write-Host "Step 1 has already happened (the disc has been read)." -ForegroundColor Gray
    Write-Host ""
    foreach ($step in $script:AllSteps) {
        if ($step.Resumable) {
            Write-Host ("  [{0}] {1,-20} {2}" -f $step.Number, $step.Name, $step.Description) -ForegroundColor White
            Write-Host ("      needs {0}" -f $step.Needs) -ForegroundColor Gray
        } else {
            Write-Host ("  [{0}] {1,-20} {2}" -f $step.Number, $step.Name, $step.Description) -ForegroundColor DarkGray
            Write-Host "      not available here - use rip-disc.ps1 instead" -ForegroundColor DarkGray
        }
    }
    Write-Host "`nEverything from the chosen step onwards will run." -ForegroundColor Gray
    while ($true) {
        $answer = Read-Answer "`nContinue from step [2]"
        if ([string]::IsNullOrWhiteSpace($answer)) { $answer = "2" }
        $key = Resolve-StepKey $answer
        if ($key -eq "makemkv") {
            Write-Host "Step 1 reads the disc - this script cannot do that. Use rip-disc.ps1." -ForegroundColor Red
            continue
        }
        if ($key) { return $key }
        Write-Host "Please enter 2, 3 or 4 (or handbrake / organize / open)." -ForegroundColor Red
    }
}

function Read-YesNo {
    param([string]$Question, [bool]$Default = $false)
    $suffix = if ($Default) { "[Y/n]" } else { "[y/N]" }
    while ($true) {
        $answer = Read-Answer "$Question $suffix"
        if ([string]::IsNullOrWhiteSpace($answer)) { return $Default }
        if ($answer -match '^(y|yes)$') { return $true }
        if ($answer -match '^(n|no)$') { return $false }
        Write-Host "Please answer y or n." -ForegroundColor Red
    }
}

# ========== RESOLVE PARAMETERS ==========
$stepKey = Resolve-StepKey $FromStep

if ($PSBoundParameters.ContainsKey('Drive') -or $PSBoundParameters.ContainsKey('DriveIndex')) {
    Write-Host "`nNote: -Drive/-DriveIndex are ignored here - continue-rip.ps1 never reads the disc." -ForegroundColor DarkGray
}

$needsPrompting = [string]::IsNullOrWhiteSpace($title) -or ($null -eq $stepKey) -or ($stepKey -eq "makemkv")

if ($needsPrompting) {
    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host " CONTINUE RIP - resume an interrupted rip" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "Run with -Help to see all parameters and examples." -ForegroundColor Gray

    if (-not [string]::IsNullOrWhiteSpace($FromStep) -and $null -eq $stepKey) {
        Write-Host "`n'$FromStep' is not a step this script recognises." -ForegroundColor Yellow
    } elseif ($stepKey -eq "makemkv") {
        Write-Host "`nStep 1 (MakeMKV rip) reads the disc - use rip-disc.ps1 for that." -ForegroundColor Yellow
        $stepKey = $null
    }

    if ([string]::IsNullOrWhiteSpace($title)) {
        $title = Read-TitleInteractive
    } else {
        Write-Host "`nTitle: $title" -ForegroundColor White
    }

    # Content type: only ask if no type switch was supplied.
    $anyTypeSwitch = $Series -or $Bluray -or $Documentary -or $Tutorial -or $Fitness -or $Music -or $Surf -or $Genre
    if (-not $anyTypeSwitch) {
        $chosenType = Read-ContentTypeInteractive
        switch ($chosenType) {
            "Bluray"      { $Bluray = $true }
            "Series"      { $Series = $true }
            "Documentary" { $Documentary = $true }
            "Tutorial"    { $Tutorial = $true }
            "Fitness"     { $Fitness = $true }
            "Music"       { $Music = $true }
            "Surf"        { $Surf = $true }
        }
    }

    if ($Series) {
        if (-not $PSBoundParameters.ContainsKey('Season')) {
            $answer = Read-Answer "`nSeason number (Enter for none) [$Season]"
            if ($answer -match '^\d+$') { $Season = [int]$answer }
        }
        if (-not $PSBoundParameters.ContainsKey('Disc')) {
            $answer = Read-Answer "Disc number [$Disc]"
            if ($answer -match '^\d+$') { $Disc = [int]$answer }
        }
    } else {
        if (-not $PSBoundParameters.ContainsKey('Extras') -and -not $Extras) {
            $Extras = Read-YesNo -Question "`nIs this an extras / special-features disc?" -Default $false
        }
        if (-not $Extras -and -not $PSBoundParameters.ContainsKey('Disc')) {
            $answer = Read-Answer "Disc number [$Disc]"
            if ($answer -match '^\d+$') { $Disc = [int]$answer }
        }
    }

    if ($null -eq $stepKey) {
        $stepKey = Read-StepInteractive
    }
}

$FromStep = $stepKey
$startStep = Get-StepByKey -Key $stepKey
$StartFromStepNumber = $startStep.Number

# Mark steps before the starting point as "skipped/assumed complete"
for ($i = 1; $i -lt $StartFromStepNumber; $i++) {
    $script:CompletedSteps += Get-Step -Number $i
}

# ========== CLOSE BUTTON PROTECTION ==========
Add-Type -Name 'ConsoleCloseProtection' -Namespace 'Win32' -MemberDefinition @'
    [DllImport("kernel32.dll")]
    public static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")]
    public static extern IntPtr GetSystemMenu(IntPtr hWnd, bool bRevert);
    [DllImport("user32.dll")]
    public static extern bool EnableMenuItem(IntPtr hMenu, uint uIDEnableItem, uint uEnable);
'@

$script:ConsoleWindow = [Win32.ConsoleCloseProtection]::GetConsoleWindow()
$script:ConsoleSystemMenu = [Win32.ConsoleCloseProtection]::GetSystemMenu($script:ConsoleWindow, $false)

function Disable-ConsoleClose {
    [Win32.ConsoleCloseProtection]::EnableMenuItem($script:ConsoleSystemMenu, 0xF060, 0x00000001) | Out-Null
}

function Enable-ConsoleClose {
    [Win32.ConsoleCloseProtection]::EnableMenuItem($script:ConsoleSystemMenu, 0xF060, 0x00000000) | Out-Null
}

# ========== HELPER FUNCTIONS ==========
# Builds the final episode filename. Must stay byte-identical in behaviour to the copy in
# rip-disc.ps1, or resuming a rip would name episodes differently from the original run.
# Jellyfin's documented pattern is "Series - S01E04 - Episode Name"; with no name the
# existing "<title>-E04.ext" shape is kept unchanged.
function Get-EpisodeFileName {
    param(
        [string]$Title,
        [string]$EpisodeTag,
        [string]$EpisodeName,
        [string]$Extension
    )

    if ($EpisodeName) {
        # Strip characters Windows will not accept in a filename.
        $safeName = ($EpisodeName -replace '[\\/:*?"<>|]', '').Trim()
        if ($safeName) { return "$Title - $EpisodeTag - $safeName$Extension" }
    }
    return "$Title-$EpisodeTag$Extension"
}

function Get-UniqueFilePath {
    param([string]$DestDir, [string]$FileName)
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $extension = [System.IO.Path]::GetExtension($FileName)
    $targetPath = Join-Path $DestDir $FileName

    if (!(Test-Path -LiteralPath $targetPath)) {
        return $targetPath
    }

    $counter = 1
    do {
        $newName = "$baseName-$counter$extension"
        $targetPath = Join-Path $DestDir $newName
        $counter++
    } while (Test-Path -LiteralPath $targetPath)

    return $targetPath
}

function Get-SafeTitle {
    # Filesystem-illegal characters in the title (e.g. a "/" in "05/06 Highlight Reel")
    # get interpreted by Windows as a path separator wherever $title is used to build a
    # path or filename - silently splitting one intended folder into two nested ones, or
    # breaking log-file creation outright ("Could not find a part of the path").
    #
    # Windows also silently drops trailing dots and trailing spaces from the final
    # component of a path when the directory/file actually gets created (e.g. "W." by
    # Oliver Stone would be created on disk as "W", not "W."). Without TrimEnd here, a
    # sanitized title would keep the dot while the real directory on disk doesn't - later
    # exact-path comparisons (e.g. the Step 3 working-directory guard) then see a
    # mismatch and fail a run that actually succeeded. TrimEnd handles any run of
    # trailing dots/spaces in either order; the IsNullOrWhiteSpace fallback guards the
    # theoretical case of a title that is nothing but illegal characters/dots/spaces
    # once sanitized.
    #
    # Callers should build paths/filenames from this; $title itself is left untouched
    # for display text (console output, log message content, window title) so the user
    # always sees their real title, not the sanitized one.
    #
    # Illegal characters (and [ ], which PowerShell -Path reads as wildcards) are REMOVED,
    # not turned into "_": each run becomes a space, then spaces are collapsed. So
    # "Strike Force: The Story" -> "Strike Force The Story" and "AC/DC" -> "AC DC".
    # Folders made by the old "_" rule are still found (Resolve-LegacySafeTitle).
    param([string]$Title)

    $safe = (($Title -replace '[\\/:*?"<>|\[\]]+', ' ') -replace '\s{2,}', ' ').Trim().TrimEnd(' ', '.')
    if ([string]::IsNullOrWhiteSpace($safe)) {
        $safe = $Title -replace '[\\/:*?"<>|]', '_'
    }
    return $safe
}

function Get-NormalizedDriveLetter {
    # Normalizes a -Drive/-OutputDrive value to exactly one trailing colon. A bare
    # "-match ':$'" only recognizes an already-correct "F:" and otherwise appends a
    # colon unconditionally - "F:\", "F::" or a stray trailing space (e.g. pasted from
    # elsewhere) would produce a malformed "F:\:" / "F:::" instead of being cleaned up.
    # Trim whitespace/backslash, strip any existing trailing colon(s), then append
    # exactly one.
    param([string]$DriveValue)

    return ($DriveValue.Trim().TrimEnd('\')).TrimEnd(':') + ':'
}

function Test-DriveReady {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return @{ Ready = $false; Drive = "Unknown"; Message = "Cannot check drive readiness: output path is empty" }
    }

    $driveLetter = [System.IO.Path]::GetPathRoot($Path)
    if (-not $driveLetter) {
        return @{ Ready = $false; Drive = "Unknown"; Message = "Could not determine drive letter from path: $Path" }
    }

    $driveDisplay = $driveLetter.TrimEnd('\')

    try {
        $drive = Get-PSDrive -Name $driveDisplay.TrimEnd(':') -ErrorAction Stop
        if ($drive) {
            if (Test-Path $driveLetter -ErrorAction SilentlyContinue) {
                return @{ Ready = $true; Drive = $driveDisplay; Message = "Drive is ready" }
            } else {
                return @{ Ready = $false; Drive = $driveDisplay; Message = "Destination drive $driveDisplay is not ready - please ensure the drive is connected and mounted" }
            }
        }
    } catch {
        return @{ Ready = $false; Drive = $driveDisplay; Message = "Destination drive $driveDisplay is not ready - please ensure the drive is connected and mounted" }
    }

    return @{ Ready = $false; Drive = $driveDisplay; Message = "Destination drive $driveDisplay is not ready - please ensure the drive is connected and mounted" }
}

function Write-Log {
    param([string]$Message)
    if ($script:LogFile) {
        $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        $entry = "[$timestamp] $Message"
        Add-Content -Path $script:LogFile -Value $entry
    }
}

# Wraps text in an OSC 8 terminal hyperlink when the host understands one. Windows
# Terminal and the VS Code terminal both do; the legacy conhost window renders the
# escape sequence as visible garbage instead, so this is opt-in rather than assumed.
# Kept identical to the copy in rip-disc.ps1.
function Format-TerminalLink {
    param([string]$Uri, [string]$Text)

    # $script:InWindowsTerminal: see Test-WindowsTerminal in Load-Config.ps1
    $supportsLinks = $env:WT_SESSION -or $script:InWindowsTerminal -or $env:TERM_PROGRAM -eq 'vscode'
    if (-not $supportsLinks) { return $Text }

    # PS 5.1 has no "`e" escape, so build ESC by code point.
    $esc = [char]27
    return "$esc]8;;$Uri$esc\$Text$esc]8;;$esc\"
}

# Closing reminder of where this session's log ended up. The literal path is always
# printed so it can be copied or pasted regardless of terminal; the clickable link is
# an extra on hosts that support it. Kept identical to the copy in rip-disc.ps1.
function Show-LogFileReminder {
    if (-not $script:LogFile) { return }

    $logPath = $script:LogFile
    Write-Host "`n--- SESSION LOG ---" -ForegroundColor Cyan

    if (Test-Path $logPath) {
        Write-Host "  $(Format-TerminalLink -Uri ([uri]$logPath).AbsoluteUri -Text $logPath)" -ForegroundColor White
        $folder = Split-Path $logPath -Parent
        Write-Host "  Folder: $(Format-TerminalLink -Uri ([uri]$folder).AbsoluteUri -Text $folder)" -ForegroundColor Gray
        Write-Host "  Open it with: notepad `"$logPath`"" -ForegroundColor DarkGray
    } else {
        # The path is chosen up front, before anything is written to it. Pointing at a
        # file that was never created is worse than saying plainly that none exists.
        Write-Host "  No log file was written this session (expected at $logPath)" -ForegroundColor DarkYellow
    }
}

# ========== CONFIGURATION ==========
$tempRoot = $script:Config_TempRoot

# Filesystem-illegal characters in the title (e.g. a "/" in "05/06 Highlight Reel") get
# interpreted by Windows as a path separator wherever $title is used to build a path or
# filename - silently splitting one intended folder into two nested ones, or breaking
# log-file creation outright ("Could not find a part of the path"). See Get-SafeTitle for
# the full rationale (including the trailing-dot/space case, e.g. "W." by Oliver Stone).
# $safeTitle is what every path/filename built below uses instead; $title itself is left
# untouched for display text (console output, log message content, window title) so the
# user always sees their real title, not the sanitized one.
$safeTitle = Get-SafeTitle $title
# A run started before titles dropped ':' etc. used the old "_" name: keep it.
$legacyParents = @("Series", $script:GenreFolder, (Get-MovieParentFolder -Documentary:$Documentary -Tutorial:$Tutorial -Fitness:$Fitness `
    -Music:$Music -Surf:$Surf -Genre $Genre -Bluray:$Bluray)) | Where-Object { $_ } | ForEach-Object { Join-Path (Get-NormalizedDriveLetter $OutputDrive) $_ }
$safeTitle = Resolve-LegacySafeTitle -Title $title -SafeTitle $safeTitle -ParentDirs (@($legacyParents) + @($script:Config_TempRoot))

# Movie / genre-film folder: -Year, else the one existing "<title>" / "<title> (YYYY)"
# folder, else the plain title. Never asks - rip-disc.ps1 settled the name.
$script:MediaFolderName = $safeTitle
if (-not $Series) {
    if ($Year) {
        $script:MediaFolderName = Get-MediaFolderName -SafeTitle $safeTitle -Year $Year
    } else {
        $movieParentDir = Join-Path (Get-NormalizedDriveLetter $OutputDrive) (Get-MovieParentFolder -Documentary:$Documentary `
            -Tutorial:$Tutorial -Fitness:$Fitness -Music:$Music -Surf:$Surf -Genre $Genre -Bluray:$Bluray)
        $existingFolder = Find-ExistingMediaFolder -ParentDir $movieParentDir -SafeTitle $safeTitle
        if ($existingFolder) { $script:MediaFolderName = $existingFolder }
    }
}

# MakeMKV temp directory - use subdirectory for multi-disc and extras rips
if ($Extras) {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Extras"
} elseif ($Series -and $Season -gt 0) {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Season$Season\Disc$Disc"
} else {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Disc$Disc"
}

# Normalize output drive letter
$outputDriveLetter = Get-NormalizedDriveLetter $OutputDrive

# Build final output directory path
if ($script:IsGenreSeries) {
    $genreSeriesBaseDir = "$outputDriveLetter\$($script:GenreFolder)\$safeTitle"
    if ($Season -gt 0) {
        $seasonTag = "S{0:D2}" -f $Season
        $seasonFolder = "Season $Season"
        $genreSeriesSeasonDir = Join-Path $genreSeriesBaseDir $seasonFolder
    } else {
        $seasonTag = $null
        $genreSeriesSeasonDir = $genreSeriesBaseDir
    }
    $finalOutputDir = Join-Path $genreSeriesSeasonDir "Disc$Disc"
} elseif ($Documentary) {
    $finalOutputDir = "$outputDriveLetter\Documentaries\$($script:MediaFolderName)"
} elseif ($Tutorial) {
    $finalOutputDir = "$outputDriveLetter\Tutorials\$($script:MediaFolderName)"
} elseif ($Fitness) {
    $finalOutputDir = "$outputDriveLetter\Fitness\$($script:MediaFolderName)"
} elseif ($Music) {
    $finalOutputDir = "$outputDriveLetter\Music\$($script:MediaFolderName)"
} elseif ($Surf) {
    $finalOutputDir = "$outputDriveLetter\Surf\$($script:MediaFolderName)"
} elseif ($Genre) {
    $finalOutputDir = "$outputDriveLetter\$Genre\$($script:MediaFolderName)"
} elseif ($Series) {
    $seriesBaseDir = "$outputDriveLetter\Series\$safeTitle"
    if ($Season -gt 0) {
        $seasonTag = "S{0:D2}" -f $Season
        $seasonFolder = "Season $Season"
        $seriesSeasonDir = Join-Path $seriesBaseDir $seasonFolder
    } else {
        $seasonTag = $null
        $seriesSeasonDir = $seriesBaseDir
    }
    # Use per-disc subdirectory to isolate concurrent disc rips (prevents rename conflicts)
    $finalOutputDir = Join-Path $seriesSeasonDir "Disc$Disc"
} elseif ($Bluray) {
    $finalOutputDir = "$outputDriveLetter\Bluray\$($script:MediaFolderName)"
} else {
    $finalOutputDir = "$outputDriveLetter\DVDs\$($script:MediaFolderName)"
}

# Extras: encode directly into extras subdirectory of the title folder
if ($Extras -and -not $Series) {
    $finalOutputDir = Join-Path $finalOutputDir $script:ExtrasFolderName
}

# Fail fast if the path didn't come out usable. A malformed or empty -OutputDrive can
# make one of the Join-Path calls above emit a non-terminating error and silently
# leave $finalOutputDir null/empty (e.g. a provider-qualified-looking path such as
# "F::\..." makes Join-Path fail with "Cannot find a provider with the name 'F'" and
# return nothing, while the script carries on regardless). Left unchecked, every
# downstream Test-Path/Join-Path call on it throws a raw parameter-binding exception
# instead of a clear message, and the script still offers to continue. Catch it here,
# at construction time, instead of at each call site.
if ([string]::IsNullOrWhiteSpace($finalOutputDir) -or $finalOutputDir -notmatch '^[A-Za-z]:\\') {
    Write-Host "`nERROR: Could not build a valid output path from -OutputDrive '$OutputDrive'." -ForegroundColor Red
    Write-Host "  Resolved to: '$finalOutputDir'" -ForegroundColor Red
    Write-Host "  Expected something like 'E:\...' - check the -OutputDrive value." -ForegroundColor Yellow
    exit 1
}

# Fail fast if the destination drive itself isn't there. HandBrake encodes straight to
# this drive, so continuing here just means finding out the hard way, part-way through
# (or at the very end of) an encode that can run for many minutes.
$outputDriveCheck = Test-DriveReady -Path $finalOutputDir
if (-not $outputDriveCheck.Ready) {
    Write-Host "`nERROR: $($outputDriveCheck.Message)" -ForegroundColor Red
    exit 1
}

$handbrakePath = $script:Config_HandBrakePath

# ========== LOGGING SETUP ==========
$logDir = Join-Path $tempRoot "logs"
if (!(Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$logTimestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$logDiscLabel = if ($Extras) { "extras" } else { "disc${Disc}" }
$script:LogFile = Join-Path $logDir "${safeTitle}_${logDiscLabel}_continue_${logTimestamp}.log"

Write-Log "========== CONTINUE SESSION STARTED =========="
Write-Log "Title: $title"
Write-Log "Continue from: Step $StartFromStepNumber ($FromStep)"
Write-Log "Type: $(Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray)"
Write-Log "Disc: $Disc$(if ($Extras) { ' (Extras)' } elseif ($Disc -gt 1 -and -not $Series) { ' (Special Features)' })"
if ($Series -and $Season -gt 0) {
    Write-Log "Season: $Season"
}
Write-Log "Output Drive: $outputDriveLetter"
Write-Log "MakeMKV Output: $makemkvOutputDir"
Write-Log "Final Output: $finalOutputDir"
Write-Log "Log file: $($script:LogFile)"

function Stop-WithError {
    param([string]$Step, [string]$Message)

    $host.UI.RawUI.WindowTitle = "$($host.UI.RawUI.WindowTitle) - ERROR"

    Write-Log "========== ERROR =========="
    Write-Log "Failed at: $Step"
    Write-Log "Message: $Message"
    if ($script:CompletedSteps.Count -gt 0) {
        Write-Log "Completed steps: $(($script:CompletedSteps | ForEach-Object { "Step $($_.Number): $($_.Name)" }) -join ', ')"
    }
    $remaining = Get-RemainingSteps
    if ($remaining.Count -gt 0) {
        Write-Log "Remaining steps: $(($remaining | ForEach-Object { "Step $($_.Number): $($_.Name)" }) -join ', ')"
    }

    Write-Host "`n========================================" -ForegroundColor Red
    Write-Host "FAILED!" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "`nProcessing: $(Get-TitleSummary)" -ForegroundColor White
    Write-Host "`nError at: $Step" -ForegroundColor Red
    Write-Host "Message: $Message" -ForegroundColor Red

    Show-StepsSummary -ShowRemaining

    $directoryToOpen = $null
    if ($script:LastWorkingDirectory -and (Test-Path $script:LastWorkingDirectory)) {
        $directoryToOpen = $script:LastWorkingDirectory
    } elseif (Test-Path $makemkvOutputDir) {
        $directoryToOpen = $makemkvOutputDir
    } elseif (Test-Path $finalOutputDir) {
        $directoryToOpen = $finalOutputDir
    }

    if ($directoryToOpen) {
        Write-Host "`n--- OPENING DIRECTORY ---" -ForegroundColor Cyan
        Write-Host "Opening: $directoryToOpen" -ForegroundColor Yellow
        # Quote the path: Start-Process joins -ArgumentList on spaces, so an unquoted
        # title containing spaces is split into separate explorer.exe arguments.
        Start-Process explorer.exe -ArgumentList "`"$($directoryToOpen.TrimEnd('\'))`""
    }

    # Show recovery script path if it exists (encoding failed mid-way)
    if ($recoveryScriptPath -and (Test-Path $recoveryScriptPath)) {
        Write-Host "`n--- RECOVERY SCRIPT ---" -ForegroundColor Cyan
        Write-Host "Recovery script: $recoveryScriptPath" -ForegroundColor Yellow
        Write-Host "Run this to encode remaining files: .\$(Split-Path $recoveryScriptPath -Leaf)" -ForegroundColor White
        Write-Log "Recovery script available: $recoveryScriptPath"
    }

    Write-Host "========================================`n" -ForegroundColor Red
    # The log matters most when something has failed, so show it last rather than
    # above the error banner where it scrolls away.
    Show-LogFileReminder
    Enable-ConsoleClose
    exit 1
}

$contentType = Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray
# Re-evaluate: the interactive prompts above can set -Documentary/-Series after the early definition.
$script:FeaturePart = (-not $Series) -and (-not $Extras) -and ([bool]$FilmPart -or ([bool]$Documentary -and $PSBoundParameters.ContainsKey('Disc')))
$isMainFeatureDisc = (-not $Series) -and (($Disc -eq 1) -or $script:FeaturePart) -and (-not $Extras)
# Naming of the main file: "<Title>-Feature[-BluRay]" normally, "<Title>-Part N" for one part of a film split across discs.
# Same rules as rip-disc.ps1: $featurePattern is THIS run's name only (DVD and Blu-ray versions can
# share a genre folder); $featureExcludePattern keeps every existing main file out of the largest-file
# pick and out of extras.
if ($script:FeaturePart) {
    $featurePattern = Get-FeatureNamePattern -Part $Disc
    $featureSuffix = Get-FeatureSuffix -Part $Disc
} else {
    $featurePattern = Get-FeatureNamePattern -Bluray:$Bluray
    $featureSuffix = Get-FeatureSuffix -Bluray:$Bluray
}
$featureExcludePattern = Get-FeatureExcludePattern
# Plex style names the main file after the folder: fill that name into the patterns
$featurePattern = Resolve-FeaturePattern -Pattern $featurePattern -FolderName (Split-Path -Leaf $finalOutputDir)
$featureExcludePattern = Resolve-FeaturePattern -Pattern $featureExcludePattern -FolderName (Split-Path -Leaf $finalOutputDir)
$script:ForeignFeature = $false
$script:FeatureIsOurs = $false
$extrasDir = Join-Path $finalOutputDir $script:ExtrasFolderName

# ========== WINDOW TITLE ==========
if ($Series) {
    $windowTitle = "$title"
    if ($Season -gt 0) { $windowTitle += " S$Season" }
    $windowTitle += " Disc $Disc"
} else {
    $windowTitle = "$title"
    if ($Extras -or $Disc -gt 1) { $windowTitle += "-extras" }
}
$windowTitle += " - CONTINUE"
$host.UI.RawUI.WindowTitle = $windowTitle

# ========== VALIDATION ==========
# Prints the exact command that reproduces this run, so it can be re-used or tweaked.
function Get-EquivalentCommand {
    $parts = @(".\continue-rip.ps1", "-title `"$title`"", "-FromStep $StartFromStepNumber")
    if ($Series)      { $parts += "-Series" }
    if ($Season -gt 0){ $parts += "-Season $Season" }
    if ($Disc -ne 1)  { $parts += "-Disc $Disc" }
    if ($Extras)      { $parts += "-Extras" }
    if ($Bluray)      { $parts += "-Bluray" }
    if ($Documentary) { $parts += "-Documentary" }
    if ($Tutorial)    { $parts += "-Tutorial" }
    if ($Fitness)     { $parts += "-Fitness" }
    if ($Music)       { $parts += "-Music" }
    if ($Surf)        { $parts += "-Surf" }
    if ($Genre)       { $parts += "-Genre `"$Genre`"" }
    if ($Force)       { $parts += "-Force" }
    if ($StartEpisode -ne 1 -or $script:StartEpisodeExplicit) { $parts += "-StartEpisode $StartEpisode" }
    if ($NoDiscDb)    { $parts += "-NoDiscDb" } elseif ($DiscDbHash) { $parts += "-DiscDbHash $DiscDbHash" }
    if ($Year -and -not $Series) { $parts += "-Year $Year" }
    $parts += "-OutputDrive $($outputDriveLetter.TrimEnd(':'))"
    return ($parts -join " ")
}

# Explain what was expected and, where possible, which step the files on disk
# actually match. Returns $false so the caller can offer another step.
function Write-PrerequisiteFailure {
    param([int]$StepNumber, [string]$Message, [string[]]$Hints = @())
    $step = Get-Step -Number $StepNumber
    Write-Host "`n========================================" -ForegroundColor Red
    Write-Host " CANNOT START AT STEP $StepNumber - $($step.Name)" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
    Write-Host " $Message" -ForegroundColor Red
    Write-Host " This step needs $($step.Needs)." -ForegroundColor Yellow
    foreach ($hint in $Hints) {
        Write-Host " $hint" -ForegroundColor Cyan
    }
    Write-Host "========================================" -ForegroundColor Red
    return $false
}

# Every step, what it does, what it needs, and which one is currently selected.
function Show-StepOptions {
    param([int]$SelectedNumber)
    Write-Host "`n--- STEPS AVAILABLE ---" -ForegroundColor Cyan
    foreach ($step in $script:AllSteps) {
        $marker = if ($step.Number -eq $SelectedNumber) { "-->" } else { "   " }
        if (-not $step.Resumable) {
            Write-Host ("{0} [{1}] {2,-20} {3}" -f $marker, $step.Number, $step.Name, $step.Description) -ForegroundColor DarkGray
            Write-Host "        not available here - use rip-disc.ps1 to read a disc" -ForegroundColor DarkGray
            continue
        }
        if ($step.Number -eq $SelectedNumber) {
            Write-Host ("{0} [{1}] {2,-20} {3}" -f $marker, $step.Number, $step.Name, $step.Description) -ForegroundColor Yellow
            Write-Host ("        STARTS HERE - needs {0}" -f $step.Needs) -ForegroundColor Yellow
        } elseif ($step.Number -lt $SelectedNumber) {
            Write-Host ("{0} [{1}] {2,-20} {3}" -f $marker, $step.Number, $step.Name, $step.Description) -ForegroundColor DarkGray
            Write-Host "        SKIPPED - assumed already done" -ForegroundColor DarkGray
        } else {
            Write-Host ("{0} [{1}] {2,-20} {3}" -f $marker, $step.Number, $step.Name, $step.Description) -ForegroundColor White
            Write-Host "        runs after the step above" -ForegroundColor Gray
        }
    }
}

# Checks the starting step can actually run. Returns $true/$false.
function Test-StepPrerequisites {
    param([int]$StepNumber)

    if ($StepNumber -eq 2) {
        # Need MKV files in makemkvOutputDir
        $hints = @()
        # $finalOutputDir is validated non-empty and well-formed at construction time
        # (see the check right after it's built), but Test-Path/Join-Path throw a raw
        # parameter-binding exception on $null/empty rather than a clear message, so
        # guard here too as a second line of defense.
        if ((-not [string]::IsNullOrWhiteSpace($finalOutputDir)) -and (Test-Path $finalOutputDir) -and @(Get-ChildItem -Path $finalOutputDir -Filter "*.mp4" -ErrorAction SilentlyContinue).Count -gt 0) {
            $hints += "There ARE encoded MP4 files in $finalOutputDir - did you mean step 3 (organize)?"
        }
        if (!(Test-Path $makemkvOutputDir)) {
            return (Write-PrerequisiteFailure -StepNumber $StepNumber -Message "The MakeMKV folder does not exist: $makemkvOutputDir" -Hints $hints)
        }
        $mkvFiles = Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue
        if ($null -eq $mkvFiles -or $mkvFiles.Count -eq 0) {
            return (Write-PrerequisiteFailure -StepNumber $StepNumber -Message "No MKV files in: $makemkvOutputDir" -Hints $hints)
        }
        Write-Host "OK - found $($mkvFiles.Count) MKV file(s):" -ForegroundColor Green
        foreach ($mkv in $mkvFiles) {
            Write-Host "  - $($mkv.Name) ($([math]::Round($mkv.Length/1GB, 2)) GB)" -ForegroundColor Gray
        }
        # Say up front which files will be encoded and which are already done.
        $alreadyEncoded = @($mkvFiles | Where-Object { (-not [string]::IsNullOrWhiteSpace($finalOutputDir)) -and (Get-FinishedEncode -Mkv $_ -Dir $finalOutputDir) })
        if ($alreadyEncoded.Count -gt 0) {
            if ($Force) {
                Write-Host "`n-Force given: all $($mkvFiles.Count) file(s) will be encoded, including" -ForegroundColor Yellow
                Write-Host "$($alreadyEncoded.Count) that already have a finished MP4 (kept; the new one gets its own name):" -ForegroundColor Yellow
            } else {
                Write-Host "`n$($alreadyEncoded.Count) of these already have a finished MP4 and will be SKIPPED" -ForegroundColor Yellow
                Write-Host "(run with -Force to re-encode them anyway):" -ForegroundColor Yellow
            }
            foreach ($done in $alreadyEncoded) {
                Write-Host "  - $((Get-FinishedEncode -Mkv $done -Dir $finalOutputDir).Name)" -ForegroundColor Yellow
            }
            $toEncodeCount = if ($Force) { $mkvFiles.Count } else { $mkvFiles.Count - $alreadyEncoded.Count }
            Write-Host "Files to encode this run: $toEncodeCount" -ForegroundColor Green
        }
        return $true
    }

    if ($StepNumber -eq 3) {
        # Need MP4 files in finalOutputDir
        $hints = @()
        if ((Test-Path $makemkvOutputDir) -and @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue).Count -gt 0) {
            $hints += "There ARE un-encoded MKV files in $makemkvOutputDir - did you mean step 2 (handbrake)?"
        }
        if (!(Test-Path $finalOutputDir)) {
            return (Write-PrerequisiteFailure -StepNumber $StepNumber -Message "The output folder does not exist: $finalOutputDir" -Hints $hints)
        }
        $mp4Files = Get-ChildItem -Path $finalOutputDir -Filter "*.mp4" -ErrorAction SilentlyContinue
        if ($null -eq $mp4Files -or $mp4Files.Count -eq 0) {
            return (Write-PrerequisiteFailure -StepNumber $StepNumber -Message "No MP4 files in: $finalOutputDir" -Hints $hints)
        }
        Write-Host "OK - found $($mp4Files.Count) MP4 file(s) to organize:" -ForegroundColor Green
        foreach ($mp4 in $mp4Files) {
            Write-Host "  - $($mp4.Name) ($([math]::Round($mp4.Length/1GB, 2)) GB)" -ForegroundColor Gray
        }
        return $true
    }

    if ($StepNumber -eq 4) {
        # Just need finalOutputDir to exist
        if (!(Test-Path $finalOutputDir)) {
            return (Write-PrerequisiteFailure -StepNumber $StepNumber -Message "The output folder does not exist: $finalOutputDir")
        }
        Write-Host "OK - output folder exists: $finalOutputDir" -ForegroundColor Green
        return $true
    }

    return $false
}

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host " CONTINUE RIP" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host (" Title         : {0}" -f $title) -ForegroundColor White
if ($safeTitle -ne $title) {
    Write-Host (" Folder/file name will be sanitized to: `"{0}`"" -f $safeTitle) -ForegroundColor Yellow
}
Write-Host (" Type          : {0}" -f $contentType) -ForegroundColor White
if ($Series) {
    if ($Season -gt 0) {
        Write-Host (" Season        : {0} ({1})" -f $Season, $seasonTag) -ForegroundColor White
    }
    Write-Host (" Disc          : {0}" -f $Disc) -ForegroundColor White
} else {
    Write-Host (" Disc          : {0}{1}" -f $Disc, $(if ($Extras) { ' (Extras)' } elseif ($Disc -gt 1) { ' (Special Features)' } else { '' })) -ForegroundColor White
}
Write-Host (" Source folder : {0}" -f $makemkvOutputDir) -ForegroundColor White
Write-Host (" Output folder : {0}" -f $finalOutputDir) -ForegroundColor White
Write-Host (" Log file      : {0}" -f $script:LogFile) -ForegroundColor White

# Show the full list of steps, check the chosen one can actually run, and let the
# step be changed at the prompt rather than re-running the whole command.
while ($true) {
    $startStep = Get-StepByKey -Key $FromStep
    $StartFromStepNumber = $startStep.Number

    # Steps before the starting point count as "skipped/assumed complete"
    $script:CompletedSteps = @()
    for ($i = 1; $i -lt $StartFromStepNumber; $i++) {
        $script:CompletedSteps += Get-Step -Number $i
    }

    Show-StepOptions -SelectedNumber $StartFromStepNumber

    Write-Host "`n--- CHECKING PREREQUISITES ---" -ForegroundColor Cyan
    $ready = Test-StepPrerequisites -StepNumber $StartFromStepNumber

    if ($ready) {
        Write-Host "`nCommand for this run:" -ForegroundColor DarkGray
        Write-Host "  $(Get-EquivalentCommand)" -ForegroundColor DarkGray
    }

    if ($Yes) {
        if (-not $ready) { exit 1 }
        Write-Host "`nStarting (-Yes was given)..." -ForegroundColor Green
        break
    }

    # Read-Answer exits rather than starting an encode on an unanswered prompt.
    if ($ready) {
        $answer = Read-Answer "`nPress Enter to start at step $StartFromStepNumber, type another step number (2/3/4), or Ctrl+C to abort"
        if ([string]::IsNullOrWhiteSpace($answer)) { break }
    } else {
        $answer = Read-Answer "`nType another step number (2/3/4) to try a different step, or Ctrl+C to abort"
        if ([string]::IsNullOrWhiteSpace($answer)) {
            Write-Host "Step $StartFromStepNumber cannot run here - choose another step, or press Ctrl+C to abort." -ForegroundColor Red
            continue
        }
    }

    $newKey = Resolve-StepKey $answer
    if ($newKey -eq "makemkv") {
        Write-Host "Step 1 reads the disc - use rip-disc.ps1 for that." -ForegroundColor Red
        continue
    }
    if (-not $newKey) {
        Write-Host "Please enter 2, 3 or 4 (or handbrake / organize / open)." -ForegroundColor Red
        continue
    }
    if ($newKey -eq $FromStep) {
        if ($ready) { break }
        continue
    }
    $FromStep = $newKey
    Write-Log "Starting step changed at the prompt to: $FromStep"
}

# ========== NEVER ORGANIZE A FILM INTO ANOTHER FILM'S FOLDER ==========
# Same rule as rip-disc.ps1's pre-rip check, by this run's own main-file name (so a DVD
# "-Feature" never blocks adding the "-Feature-BluRay" version, or Part 1 blocks Part 2).
# Before Step 3 has run, a main file already there is another film's. From Step 3 it may
# be this disc's own, renamed by an interrupted Step 3, so ask (no answer = stop).
if ($isMainFeatureDisc -and $StartFromStepNumber -le 3) {
    $clashFile = Get-ExistingFeatureFile -FolderPath $finalOutputDir -Pattern $featurePattern
    if ($clashFile) {
        Write-Host "`n$finalOutputDir already holds $clashFile." -ForegroundColor Yellow
        if ($StartFromStepNumber -eq 3) {
            $answer = Read-Host "Is that THIS disc's film, renamed by an earlier, interrupted Step 3? [y/N]"
            $script:FeatureIsOurs = "$answer".Trim() -match '^(y|yes)$'
        }
        if (-not $script:FeatureIsOurs) {
            Write-Host "ERROR: not putting this disc into another film's folder - nothing was changed." -ForegroundColor Red
            Write-Host "  Run again with -Year <year> so it gets its own `"Title (Year)`" folder, or use a different -title." -ForegroundColor Yellow
            if ($StartFromStepNumber -eq 3) {
                Write-Host "  This disc's encoded files are already in that folder, unsorted - move them to the new folder first." -ForegroundColor Yellow
            }
            Write-Log "Stopped: $finalOutputDir already holds $clashFile (another film)"
            Enable-ConsoleClose
            exit 1
        }
        Write-Log "Existing $clashFile confirmed as this disc's own (interrupted Step 3)"
    }
}

# Files this run made (names in the output folder) - all Step 3 may rename or move
$script:OwnRipFiles = @()

# ========== SERIES EPISODE NUMBERING (plain -Series only) ==========
# Same rule as rip-disc.ps1: asked up front (before any encode), only for Disc 2+ and
# only when -StartEpisode was not given. Skipped entirely when the run starts at step 4.
$script:TmdbSeason = $null
$script:DiscDbLookup = $null
if ($Series -and -not $script:IsGenreSeries -and $StartFromStepNumber -le 3) {
    # This script never reads the disc, so TheDiscDB needs the hash rip-disc.ps1 captured.
    $script:DiscDbLookup = Get-SeriesDiscDbLookup -ContentHash $DiscDbHash -Disabled:$NoDiscDb `
        -NoDriveReason "no -DiscDbHash given (continue-rip.ps1 never reads the disc; copy it from the rip's log or retry command)"
    $script:TmdbSeason = Get-SeriesTmdbSeason -Title $title -Season $Season
    if (Test-ShouldPromptStartEpisode -Series:$Series -GenreSeries:$script:IsGenreSeries -Extras:$Extras -Disc $Disc -StartEpisodeExplicit:$script:StartEpisodeExplicit) {
        $suggestedStart = Get-SuggestedStartEpisode -SeasonDir $seriesSeasonDir -Disc $Disc
        $suggestedFrom = "next after the episodes on earlier discs"
        $discDbStart = Get-DiscDbFirstEpisode -DiscDbDisc $script:DiscDbLookup.Disc -Season $Season
        if ($discDbStart) {
            $suggestedStart = $discDbStart
            $suggestedFrom = "TheDiscDB's first episode for this disc"
        }
        if ($Yes) {
            # -Yes: never stop to ask - take the suggested default and say so.
            $auto = Get-AutoStartEpisode -Suggested $suggestedStart -Fallback $StartEpisode -SuggestedFrom $suggestedFrom
            $StartEpisode = $auto.Episode
            Write-Host "`nDisc $Disc starting episode: E$("{0:D2}" -f $StartEpisode) - $($auto.Reason)" -ForegroundColor $(if ($auto.IsGuess) { 'Yellow' } else { 'Gray' })
            Write-Log "Start episode chosen automatically: E$("{0:D2}" -f $StartEpisode) - $($auto.Reason)"
        } else {
            Write-Host "`nDisc $Disc of a series - which episode number does this disc start at?" -ForegroundColor Cyan
            if ($discDbStart) {
                Write-Host "  TheDiscDB lists this disc's first episode as E$("{0:D2}" -f $discDbStart) - press Enter to start there." -ForegroundColor Gray
            } elseif ($suggestedStart) {
                Write-Host "  Earlier discs already hold episodes up to E$("{0:D2}" -f ($suggestedStart - 1)) - press Enter to start at E$("{0:D2}" -f $suggestedStart)." -ForegroundColor Gray
            } else {
                Write-Host "  No numbered episodes found on earlier discs in $seriesSeasonDir - type the number." -ForegroundColor Gray
            }
            $StartEpisode = Read-StartEpisode -Disc $Disc -Suggested $suggestedStart
        }
        $script:StartEpisodeExplicit = $true
    }
    Write-Log "Start episode: $StartEpisode$(if ($script:StartEpisodeExplicit) { ' (explicit/prompted)' } else { ' (default)' })"
    if ($script:TmdbSeason) {
        Write-Log "TMDb season: $($script:TmdbSeason.ShowName) S$($script:TmdbSeason.Season) - $($script:TmdbSeason.EpisodeCount) episode(s)"
    } else {
        Write-Log "TMDb season: unavailable - extras detection uses the median title length"
    }
    Write-Log $script:DiscDbLookup.Message
}
Disable-ConsoleClose

# ========== STEP 2: ENCODE WITH HANDBRAKE ==========
if ($StartFromStepNumber -le 2) {
    Show-StepBanner -StepNumber 2
    $script:LastWorkingDirectory = $finalOutputDir
    Write-Log "STEP 2/4: Starting HandBrake encoding..."

    # Check if destination drive is ready
    Write-Host "Checking destination drive..." -ForegroundColor Yellow
    $driveCheck = Test-DriveReady -Path $finalOutputDir
    if (-not $driveCheck.Ready) {
        Stop-WithError -Step "STEP 2/4: HandBrake encoding" -Message $driveCheck.Message
    }
    Write-Host "Destination drive $($driveCheck.Drive) is ready" -ForegroundColor Green

    Write-Host "Creating directory: $finalOutputDir" -ForegroundColor Yellow
    if (!(Test-Path $finalOutputDir)) {
        try {
            New-Item -ItemType Directory -Path $finalOutputDir -ErrorAction Stop | Out-Null
            Write-Host "Directory created successfully" -ForegroundColor Green
        } catch {
            Stop-WithError -Step "STEP 2/4: HandBrake encoding" -Message "Cannot create output directory: $finalOutputDir - $($_.Exception.Message)"
        }
    } else {
        Write-Host "Directory already exists" -ForegroundColor Yellow
    }

    $mkvFiles = Get-ChildItem -LiteralPath $makemkvOutputDir -Filter "*.mkv"
    $sourceMkvPaths = @($mkvFiles | ForEach-Object { $_.FullName })   # all that Step 2 may delete afterwards

    # ========== BLU-RAY MODE GUARD ==========
    # A single title cannot be bigger than the disc it came from, and DVD-9 (dual
    # layer) tops out at ~8.5 GB. Any MKV above that is therefore proof of a Blu-ray
    # source, regardless of what was passed on the command line.
    #
    # Without -Bluray the DVD subtitle branch runs (--all-subtitles
    # --subtitle-burned=none), and Blu-ray PGS tracks get burned into the picture
    # anyway despite that flag - see PR #67. Burned-in subtitles cannot be removed
    # afterwards, so this check runs before any encoding starts.
    #
    # Checked per-file rather than on the total: MakeMKV often emits the same feature
    # as more than one title, so a DVD's files can legitimately sum past 8.5 GB.
    if (-not $Bluray) {
        $dvd9CapacityBytes = 8.5GB
        $oversizedMkvs = @($mkvFiles | Where-Object { $_.Length -gt $dvd9CapacityBytes } | Sort-Object Length -Descending)

        if ($oversizedMkvs.Count -gt 0) {
            $biggestMkv = $oversizedMkvs[0]
            $biggestGB = [math]::Round($biggestMkv.Length / 1GB, 2)

            Write-Host "`n========================================" -ForegroundColor Yellow
            Write-Host "BLU-RAY DETECTED, BUT -Bluray WAS NOT PASSED" -ForegroundColor Yellow
            Write-Host "========================================" -ForegroundColor Yellow
            Write-Host "Largest MKV: $($biggestMkv.Name) ($biggestGB GB)" -ForegroundColor White
            Write-Host "A DVD cannot hold a single title that large (DVD-9 limit is 8.5 GB)." -ForegroundColor White
            Write-Host "`nIn DVD mode HandBrake burns the PGS subtitle tracks into the picture." -ForegroundColor Red
            Write-Host "That cannot be undone once encoding has finished." -ForegroundColor Red
            Write-Log "Blu-ray guard: $($biggestMkv.Name) is $biggestGB GB (over 8.5 GB) but -Bluray was not passed"

            if ($Yes) {
                # Non-interactive: take the corrective, non-destructive option.
                $Bluray = $true
                Write-Host "`n-Yes given - enabling Blu-ray subtitle handling automatically." -ForegroundColor Green
                Write-Log "Blu-ray guard: -Yes given, -Bluray enabled automatically"
            } else {
                Write-Host "`n  [Enter] Switch to Blu-ray subtitle handling (recommended)" -ForegroundColor Green
                Write-Host "  [d]     Continue in DVD mode anyway - subtitles will be burned in" -ForegroundColor Gray
                Write-Host "  [a]     Abort and leave the MKV files alone" -ForegroundColor Gray
                $blurayChoice = (Read-Answer "`nChoice").ToLowerInvariant()

                if ($blurayChoice -eq 'a') {
                    Write-Host "`nAborted before encoding. The MKV files are untouched at:" -ForegroundColor Yellow
                    Write-Host "  $makemkvOutputDir" -ForegroundColor White
                    Write-Host "`nRe-run with -Bluray when you are ready:" -ForegroundColor Yellow
                    Write-Host "  .\continue-rip.ps1 -title `"$title`" -FromStep 2 -Bluray" -ForegroundColor Cyan
                    Write-Log "Blu-ray guard: aborted before encoding - MKVs left at $makemkvOutputDir"
                    exit 1
                } elseif ($blurayChoice -eq 'd') {
                    Write-Host "`nContinuing in DVD mode - subtitles will be burned in." -ForegroundColor Yellow
                    Write-Log "Blu-ray guard: continuing in DVD mode despite Blu-ray-sized titles"
                } else {
                    $Bluray = $true
                    Write-Host "`nBlu-ray subtitle handling enabled for the rest of this run." -ForegroundColor Green
                    Write-Log "Blu-ray guard: -Bluray enabled automatically for the remainder of this run"
                    # $finalOutputDir was resolved before this step, so it is deliberately
                    # not re-routed here - it already exists and may already hold MP4s.
                    Write-Host "Output directory is unchanged: $finalOutputDir" -ForegroundColor Gray
                    Write-Log "Blu-ray guard: output directory left as $finalOutputDir"
                }
            }
        }
    }

    # Series mode: detect and skip composite mega-file (all episodes in one)
    if ($Series -and $mkvFiles.Count -ge 3) {
        $sortedBySize = $mkvFiles | Sort-Object Length -Descending
        $largest = $sortedBySize[0]
        $others = $sortedBySize | Select-Object -Skip 1
        $sumOfOthers = ($others | Measure-Object -Property Length -Sum).Sum
        # Composite is all episodes concatenated, so its size should be close to the sum of episode files (within 70-130%)
        if ($largest.Length -ge ($sumOfOthers * 0.7) -and $largest.Length -le ($sumOfOthers * 1.3)) {
            Write-Host "`nComposite file detected (skipping encode): $($largest.Name) ($([math]::Round($largest.Length/1GB, 2)) GB)" -ForegroundColor Yellow
            Write-Log "Skipping composite file: $($largest.Name) ($([math]::Round($largest.Length/1GB, 2)) GB)"
            $mkvFiles = $mkvFiles | Where-Object { $_.FullName -ne $largest.FullName }
            Write-Host "Encoding $($mkvFiles.Count) episode file(s)" -ForegroundColor Green
        }
    }

    # ========== SKIP ALREADY-ENCODED FILES ==========
    # Resuming usually means encoding stopped part way through, so files that
    # already have a finished MP4 are left alone. -Force re-encodes everything.
    $filesToEncode = @($mkvFiles)
    $encodeTargets = @{}   # MKV path -> its MP4 (finished earlier, or to be made now)
    if ($Force) {
        Write-Host "`n-Force given - re-encoding every file. Any MP4 already here is kept; the new one gets its own name." -ForegroundColor Yellow
        Write-Log "-Force given - re-encoding all $($filesToEncode.Count) file(s)"
    } else {
        foreach ($mkv in $mkvFiles) {
            $finished = Get-FinishedEncode -Mkv $mkv -Dir $finalOutputDir
            if ($finished) { $encodeTargets[$mkv.FullName] = $finished.FullName }
        }
        if ($encodeTargets.Count -gt 0) {
            $filesToEncode = @($mkvFiles | Where-Object { -not $encodeTargets.ContainsKey($_.FullName) })
            Write-Host "`nSkipping $($encodeTargets.Count) file(s) that already have a finished MP4:" -ForegroundColor Yellow
            foreach ($done in @($mkvFiles | Where-Object { $encodeTargets.ContainsKey($_.FullName) })) {
                $existingMp4 = Get-Item -LiteralPath $encodeTargets[$done.FullName]
                Write-Host ("  - {0} ({1} GB)" -f $existingMp4.Name, [math]::Round($existingMp4.Length/1GB, 2)) -ForegroundColor Gray
                Write-Log "Skipping (already encoded): $($done.Name) -> $($existingMp4.Name) ($([math]::Round($existingMp4.Length/1GB, 2)) GB)"
            }
        }
    }
    # HandBrake's -o silently overwrites, so never hand it a name that is taken (by another
    # rip's file, or by a half-finished encode)
    foreach ($mkv in $filesToEncode) {
        $target = Get-UniqueFilePath -DestDir $finalOutputDir -FileName ($mkv.BaseName + ".mp4")
        while ($encodeTargets.Values -contains $target) {
            $target = Get-UniqueFilePath -DestDir $finalOutputDir -FileName ([System.IO.Path]::GetFileNameWithoutExtension($target) + "-1.mp4")
        }
        if ((Split-Path $target -Leaf) -ne ($mkv.BaseName + ".mp4")) {
            Write-Host "$($mkv.BaseName).mp4 in the output folder is unfinished or not from this rip - keeping it and encoding to $(Split-Path $target -Leaf)" -ForegroundColor Yellow
            Write-Log "Output name taken, not overwriting: $($mkv.BaseName).mp4 -> $(Split-Path $target -Leaf)"
        }
        $encodeTargets[$mkv.FullName] = $target
    }

    if ($filesToEncode.Count -eq 0) {
        Write-Host "`nNothing to encode - every MKV already has a finished MP4." -ForegroundColor Green
        Write-Log "STEP 2/4: Nothing to encode - all files already have an MP4"
    } else {
        Write-Host "`n$($filesToEncode.Count) file(s) to encode" -ForegroundColor Green
    }

    # ========== GENERATE RECOVERY SCRIPT ==========
    $recoveryScriptPath = $null
    if ($filesToEncode.Count -gt 0) {
        $safeTitle = Get-SafeTitle $title
        $dateStamp = Get-Date -Format "yyyy-MM-dd"
        $recoveryScriptPath = Join-Path $tempRoot "recovery_${safeTitle}_${dateStamp}.ps1"
        $recoveryLines = @(
            "# HandBrake recovery script for: $title"
            "# Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
            "# Run this script to encode any remaining MKV files that were not successfully encoded."
            "# Already-encoded files (existing .mp4) will be skipped automatically."
            ""
            "`$handbrakePath = `"$handbrakePath`""
            "`$finalOutputDir = `"$finalOutputDir`""
            ""
            "if (!(Test-Path `$finalOutputDir)) { New-Item -ItemType Directory -Path `$finalOutputDir -Force | Out-Null }"
            ""
        )
        foreach ($mkv in $filesToEncode) {
            $inputFile = $mkv.FullName
            $outputFile = $encodeTargets[$mkv.FullName]
            $recoveryLines += "# --- $($mkv.Name) ($([math]::Round($mkv.Length/1GB, 2)) GB) ---"
            $recoveryLines += "if (!(Test-Path -LiteralPath `"$outputFile`")) {"
            $recoveryLines += "    Write-Host `"Encoding: $($mkv.Name)`" -ForegroundColor Cyan"
            if ($Bluray) {
                # Blu-ray: scan for forced/foreign-language subs only, burn them in
                $recoveryLines += "    & `$handbrakePath -i `"$inputFile`" -o `"$outputFile`" --preset `"Fast 1080p30`" --all-audio --subtitle scan --subtitle-burned --verbose=1"
            } else {
                $recoveryLines += "    & `$handbrakePath -i `"$inputFile`" -o `"$outputFile`" --preset `"Fast 1080p30`" --all-audio --all-subtitles --subtitle-burned=none --verbose=1"
            }
            $recoveryLines += "} else {"
            $recoveryLines += "    Write-Host `"Skipping (already encoded): $($mkv.Name)`" -ForegroundColor Gray"
            $recoveryLines += "}"
            $recoveryLines += ""
        }
        $recoveryLines += "Write-Host `"`nRecovery encoding complete.`" -ForegroundColor Green"
        $recoveryLines | Set-Content -Path $recoveryScriptPath -Encoding UTF8
        Write-Host "Recovery script: $recoveryScriptPath" -ForegroundColor Yellow
        Write-Log "Recovery script created: $recoveryScriptPath"
    }

    $fileCount = 0
    foreach ($mkv in $filesToEncode) {
        $fileCount++
        $inputFile = $mkv.FullName
        $outputFile = $encodeTargets[$mkv.FullName]

        Write-Host "`n--- Encoding file $fileCount of $($filesToEncode.Count) ---" -ForegroundColor Cyan
        Write-Host "Input:  $($mkv.Name)" -ForegroundColor White
        Write-Host "Output: $(Split-Path $outputFile -Leaf)" -ForegroundColor White
        Write-Host "Size:   $([math]::Round($mkv.Length/1GB, 2)) GB" -ForegroundColor White
        Write-Log "Encoding file $fileCount of $($filesToEncode.Count): $($mkv.Name) ($([math]::Round($mkv.Length/1GB, 2)) GB)"

        Write-Host "`nExecuting HandBrake..." -ForegroundColor Yellow

        # Blu-ray: scan for forced/foreign-language subs and burn them in (e.g. alien dialogue in English films)
        #          Skip all other PGS subtitle tracks (image-based, get burned in despite --subtitle-burned=none)
        # DVD: include all subtitles as separate tracks (VOB subs work fine in MP4)
        if ($Bluray) {
            $handbrakeArgs = @(
                "-i", $inputFile,
                "-o", $outputFile,
                "--preset", "Fast 1080p30",
                "--all-audio",
                "--subtitle", "scan",
                "--subtitle-burned",
                "--verbose=1"
            )
        } else {
            $handbrakeArgs = @(
                "-i", $inputFile,
                "-o", $outputFile,
                "--preset", "Fast 1080p30",
                "--all-audio",
                "--all-subtitles",
                "--subtitle-burned=none",
                "--verbose=1"
            )
        }
        & $handbrakePath @handbrakeArgs
        $handbrakeExitCode = $LASTEXITCODE

        if ($handbrakeExitCode -ne 0) {
            Stop-WithError -Step "STEP 2/4: HandBrake encoding" -Message "HandBrake exited with code $handbrakeExitCode while encoding $($mkv.Name)"
        }

        if (Test-Path -LiteralPath $outputFile) {
            $encodedSize = (Get-Item -LiteralPath $outputFile).Length
            Write-Host "`nEncoding complete: $($mkv.Name)" -ForegroundColor Green
            Write-Host "Output size: $([math]::Round($encodedSize/1GB, 2)) GB" -ForegroundColor White
            Write-Log "Encoded: $($mkv.Name) -> $(Split-Path $outputFile -Leaf) ($([math]::Round($encodedSize/1GB, 2)) GB)"
        } else {
            Stop-WithError -Step "STEP 2/4: HandBrake encoding" -Message "Output file not created for $($mkv.Name)"
        }
    }
    Complete-CurrentStep
    Write-Log "STEP 2/4: HandBrake encoding complete - $fileCount file(s) encoded"

    # Delete recovery script after successful encoding (none is written when
    # there was nothing to encode)
    if ($recoveryScriptPath -and (Test-Path $recoveryScriptPath)) {
        Remove-Item $recoveryScriptPath -Force
        Write-Host "Recovery script deleted (encoding successful)" -ForegroundColor Gray
        Write-Log "Recovery script deleted: $recoveryScriptPath"
    }

    # Wait for file handles
    Write-Host "`nWaiting for file handles to be released..." -ForegroundColor Yellow
    Start-Sleep -Seconds 3
    Write-Host "File handle wait complete" -ForegroundColor Green

    # Delete MakeMKV temp directory after successful encode
    Write-Host "`nChecking for successful encodes..." -ForegroundColor Yellow
    # Only this run's own encodes count: a film already in the folder must not vouch for them
    $encodedFiles = @($encodeTargets.Values | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-Item -LiteralPath $_ } | Where-Object { $_.Length -gt 0 })
    $script:OwnRipFiles = @($encodedFiles | ForEach-Object { $_.Name })
    $script:EncodedFilesTooSmall = $false
    if ($encodedFiles.Count -gt 0 -and $encodedFiles.Count -eq $encodeTargets.Count) {
        $largestEncoded = $encodedFiles | Sort-Object Length -Descending | Select-Object -First 1
        $largestSizeMB = [math]::Round($largestEncoded.Length / 1MB, 2)
        $minSizeMB = 10

        if ($largestSizeMB -lt $minSizeMB) {
            $script:EncodedFilesTooSmall = $true
            Write-Host "WARNING: Largest encoded file is only $largestSizeMB MB (threshold: $minSizeMB MB)" -ForegroundColor Red
            Write-Host "Encoded files may be corrupt - keeping MakeMKV source files for safety" -ForegroundColor Red
            Write-Host "Source MKV directory preserved: $makemkvOutputDir" -ForegroundColor Yellow
            Write-Log "WARNING: Largest encoded file ($($largestEncoded.Name)) is only $largestSizeMB MB - below $minSizeMB MB safety threshold"
            Write-Log "Keeping MakeMKV source directory: $makemkvOutputDir"
            Start-Process explorer.exe -ArgumentList "shell:RecycleBinFolder"
            Write-Host "Opened Recycle Bin for review" -ForegroundColor Yellow
        } else {
            Write-Host "Found $($encodedFiles.Count) encoded file(s) (largest: $largestSizeMB MB)" -ForegroundColor Green
            # Blu-ray film: MP4 cannot hold the disc's picture subtitles (PGS), so copy the feature's
            # English and forced tracks into .sup files beside it before its MKV is deleted
            if ($Bluray -and $isMainFeatureDisc) {
                $featureMkv = $sourceMkvPaths | Where-Object { Test-Path -LiteralPath $_ } | Sort-Object { (Get-Item -LiteralPath $_).Length } -Descending | Select-Object -First 1
                if ($featureMkv -and $encodeTargets.ContainsKey($featureMkv)) {
                    Write-Host "Saving the film's subtitle tracks from the disc..." -ForegroundColor Yellow
                    try {
                        $savedSubs = @(Save-BluraySubtitles -MkvPath $featureMkv -VideoPath $encodeTargets[$featureMkv])
                    } catch {
                        $savedSubs = @()
                        Write-Log "WARNING: could not save subtitle tracks: $_"
                    }
                    if ($savedSubs.Count -gt 0) {
                        $script:OwnRipFiles += $savedSubs
                        Write-Host "Saved $($savedSubs.Count) subtitle track(s): $($savedSubs -join ', ')" -ForegroundColor Green
                        Write-Log "Saved subtitle tracks from $(Split-Path $featureMkv -Leaf): $($savedSubs -join ', ')"
                    } elseif (-not (Get-Command ffmpeg -ErrorAction SilentlyContinue)) {
                        Write-Host "Subtitle tracks not saved: ffmpeg is not installed (choco install ffmpeg)" -ForegroundColor Gray
                        Write-Log "Subtitle tracks not saved: ffmpeg not found"
                    } else {
                        Write-Host "No subtitle tracks to save" -ForegroundColor Gray
                        Write-Log "No subtitle tracks saved (none found, or ffmpeg failed)"
                    }
                }
            }
            Write-Host "Removing $($sourceMkvPaths.Count) encoded MKV file(s): $makemkvOutputDir" -ForegroundColor Yellow
            if (Remove-EncodedMkvs -Paths $sourceMkvPaths -Dir $makemkvOutputDir) {
                Write-Host "Temporary files removed successfully" -ForegroundColor Green
                Write-Log "Temporary MKV directory removed: $makemkvOutputDir"
            } else {
                Write-Host "Folder kept, it holds other files: $makemkvOutputDir" -ForegroundColor Yellow
                Write-Log "Encoded MKVs removed; folder kept (holds other files): $makemkvOutputDir"
            }

            # Clean up empty parent directories left behind (stop at temp root)
            $parentDir = Split-Path $makemkvOutputDir -Parent
            while ($parentDir -and $parentDir -ne $tempRoot -and (Test-Path $parentDir)) {
                $remaining = Get-ChildItem -Path $parentDir -Force -ErrorAction SilentlyContinue
                if ($remaining.Count -eq 0) {
                    Remove-Item -Path $parentDir -Force
                    Write-Host "Removed empty directory: $parentDir" -ForegroundColor Yellow
                    Write-Log "Removed empty parent directory: $parentDir"
                    $parentDir = Split-Path $parentDir -Parent
                } else {
                    break
                }
            }
        }
    } else {
        Write-Host "WARNING: Not every title has an encoded file. Keeping MakeMKV directory." -ForegroundColor Red
        Write-Log "WARNING: Only $($encodedFiles.Count) of $($encodeTargets.Count) encoded files found - keeping MakeMKV directory"
    }
}

# ========== STEP 3: RENAME AND ORGANIZE ==========
if ($StartFromStepNumber -le 3) {
    Show-StepBanner -StepNumber 3
    $script:LastWorkingDirectory = $finalOutputDir
    Write-Log "STEP 3/4: Organizing files..."

    # Everything below renames/moves files in the CURRENT directory. If this cd
    # silently fails, that current directory is wherever the script was launched
    # from - which is how a run once renamed the files in the repo it was run
    # from. Fail loudly instead, and confirm we actually landed in the target.
    try {
        Set-Location -LiteralPath $finalOutputDir -ErrorAction Stop
    } catch {
        Stop-WithError -Step "STEP 3/4: Organize files" -Message "Cannot change directory to $finalOutputDir - $($_.Exception.Message)"
    }
    $currentPath = (Get-Location).Path.TrimEnd('\')
    if ($currentPath -ne $finalOutputDir.TrimEnd('\')) {
        Stop-WithError -Step "STEP 3/4: Organize files" -Message "Refusing to organize: expected to be in $finalOutputDir but the working directory is $currentPath"
    }

    Write-Host "Current directory: $finalOutputDir" -ForegroundColor Yellow

    if ($StartFromStepNumber -eq 3) { $script:OwnRipFiles = @(Get-RawRipFileNames -Dir $finalOutputDir) }
    $otherFiles = @(Get-ChildItem -File | Where-Object { $script:OwnRipFiles -notcontains $_.Name })
    if ($otherFiles.Count -gt 0) {
        Write-Host "Leaving $($otherFiles.Count) file(s) that are not from this rip as they are:" -ForegroundColor Gray
        $otherFiles | ForEach-Object { Write-Host "  - $($_.Name)" -ForegroundColor Gray }
    }

    if ($script:IsGenreSeries) {
        # ========== GENRE SERIES MODE: multi-disc box set (e.g. documentary series) ==========
        # Every MKV on the disc is a distinct episode of equal standing - there is no
        # Feature/extras split. Episodes are numbered sequentially and moved up out of
        # the per-disc subdirectory into the shared title (or Season) folder. See
        # rip-disc.ps1 for the full explanation - this mirrors it for resumed rips.
        Write-Host "`nNumbering $($script:GenreLabel.ToLower()) series episodes..." -ForegroundColor Yellow
        $seasonTag = if ($Season -gt 0) { "S{0:D2}" -f $Season } else { "" }

        $genreSeriesTargetDir = Split-Path $finalOutputDir -Parent

        if ($PSBoundParameters.ContainsKey('StartEpisode')) {
            $nextEpisode = $StartEpisode
            Write-Host "Starting at episode $nextEpisode (explicit -StartEpisode)" -ForegroundColor Gray
            Write-Log "Genre series: starting at episode $nextEpisode (explicit -StartEpisode)"
        } else {
            # Episode names put " - " around the tag ("Title - E04 - Name.mp4"), so the
            # unseasoned pattern has to accept a dash OR a space before the E and a space,
            # a dot or end-of-name after the digits - anchoring on "-E##." would silently
            # miss every named episode and restart numbering at 1.
            $episodeNumberPattern = if ($seasonTag) { "$seasonTag`E(\d+)" } else { "(?:^|[-\s])E(\d+)(?=\s|\.|$)" }
            $existingEpisodeNumbers = @()
            if (Test-Path $genreSeriesTargetDir) {
                $existingEpisodeNumbers = Get-ChildItem -Path $genreSeriesTargetDir -File -Filter "*.mp4" |
                    Where-Object { $_.Name -match $episodeNumberPattern } |
                    ForEach-Object { [int]$Matches[1] }
            }
            # Measure-Object -Maximum returns a Double in Windows PowerShell 5.1 even for int
            # input - cast back to int, or the "D2" format specifier below throws at runtime.
            $nextEpisode = if ($existingEpisodeNumbers) { [int](($existingEpisodeNumbers | Measure-Object -Maximum).Maximum) + 1 } else { 1 }
            Write-Host "Starting at episode $nextEpisode (detected from existing files in $genreSeriesTargetDir)" -ForegroundColor Gray
            Write-Log "Genre series: starting at episode $nextEpisode (auto-detected from $genreSeriesTargetDir)"
        }
        $firstEpisodeThisDisc = $nextEpisode

        $episodeFiles = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Extension -match '\.(mp4|mkv)$' } | Sort-Object Name

        if (!(Test-Path $genreSeriesTargetDir)) {
            New-Item -ItemType Directory -Path $genreSeriesTargetDir -Force | Out-Null
        }

        if ($EpisodeNames -and $EpisodeNames.Count -gt 0 -and $EpisodeNames.Count -lt $episodeFiles.Count) {
            Write-Host "  $($EpisodeNames.Count) name(s) supplied for $($episodeFiles.Count) episode(s) - the rest are numbered only." -ForegroundColor DarkYellow
            Write-Log "Genre series: $($EpisodeNames.Count) episode name(s) for $($episodeFiles.Count) file(s)"
        }

        $episodeNameIndex = 0
        foreach ($file in $episodeFiles) {
            $episodeTag = if ($seasonTag) { "$seasonTag`E{0:D2}" -f $nextEpisode } else { "E{0:D2}" -f $nextEpisode }
            $thisEpisodeName = if ($episodeNameIndex -lt $EpisodeNames.Count) { "$($EpisodeNames[$episodeNameIndex])".Trim() } else { "" }
            $episodeNameIndex++
            $candidateName = Get-EpisodeFileName -Title $title -EpisodeTag $episodeTag -EpisodeName $thisEpisodeName -Extension $file.Extension
            $uniquePath = Get-UniqueFilePath -DestDir $genreSeriesTargetDir -FileName $candidateName
            $finalName = [System.IO.Path]::GetFileName($uniquePath)
            Write-Host "  $($file.Name) -> $finalName" -ForegroundColor Gray

            $maxRetries = 10
            $retryDelay = 5
            for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                try {
                    Move-Item -LiteralPath $file.FullName -Destination $uniquePath -ErrorAction Stop
                    break
                } catch [System.IO.IOException] {
                    if ($attempt -eq $maxRetries) {
                        Write-Host "  FAILED to move $($file.Name) after $maxRetries attempts: $_" -ForegroundColor Red
                        Write-Log "ERROR: Failed to move $($file.Name) after $maxRetries attempts: $_"
                        throw
                    }
                    Write-Host "  File locked: $($file.Name) - retrying in ${retryDelay}s (attempt $attempt/$maxRetries)..." -ForegroundColor Yellow
                    Start-Sleep -Seconds $retryDelay
                }
            }
            $nextEpisode++
        }
        Write-Host "Numbered episodes $firstEpisodeThisDisc-$($nextEpisode - 1), moved to $genreSeriesTargetDir" -ForegroundColor Green
        Write-Log "Numbered $($episodeFiles.Count) episode(s) ($firstEpisodeThisDisc-$($nextEpisode - 1)), moved to $genreSeriesTargetDir"

        # Clean up the now-empty per-disc subdirectory. cd to the parent first - Remove-Item
        # on the working directory itself fails with "in use" (same fix as PR #53).
        Set-Location -LiteralPath $genreSeriesTargetDir
        $remainingInDiscDir = Get-ChildItem -Path $finalOutputDir -Force -ErrorAction SilentlyContinue
        if (-not $remainingInDiscDir) {
            Remove-Item -Path $finalOutputDir -Force
            Write-Host "Removed empty disc directory: $finalOutputDir" -ForegroundColor Yellow
            Write-Log "Removed empty disc directory: $finalOutputDir"
        } else {
            Write-Host "WARNING: Disc directory not empty after move, leaving in place: $finalOutputDir" -ForegroundColor Red
            Write-Log "WARNING: Disc directory not empty after episode move: $finalOutputDir"
        }
        $finalOutputDir = $genreSeriesTargetDir
        $script:LastWorkingDirectory = $finalOutputDir
    } elseif ($Series) {
        # ========== SERIES MODE: Rename to <Title>-S##-E## (extras <Series>\Season 0\<Title>-S##-D#-Extra##) ==========
        # Identical to rip-disc.ps1 - see the comment there. Files stay in Disc$Disc.
        # Read the title-folder name back from disk rather than trusting $safeTitle as text.
        # $seriesBaseDir (set above where $finalOutputDir was built) IS that folder. Matches
        # the pattern Movie mode already uses below ((Get-Item $finalOutputDir).Name) and
        # closes the whole bug class - not just the specific trailing-dot/space case
        # Get-SafeTitle now handles - since any other Windows path normalization $safeTitle
        # doesn't happen to replicate would otherwise silently desync the name from the
        # real on-disk name the same way "W." by Oliver Stone did.
        $dirName = (Get-Item $seriesBaseDir).Name
        Write-Host "`nNaming series episodes..." -ForegroundColor Yellow
        $null = Invoke-SeriesEpisodeRename -Directory $finalOutputDir -Title $dirName -Season $Season `
            -StartEpisode $StartEpisode -TmdbSeason $script:TmdbSeason -AllExtras:$Extras `
            -DiscDbDisc $(if ($script:DiscDbLookup) { $script:DiscDbLookup.Disc } else { $null }) `
            -OnlyFiles $script:OwnRipFiles -UndoScriptSource (Join-Path $PSScriptRoot 'undo-rename.ps1') -HandBrakePath $handbrakePath -AutoAccept:$Yes

        # Keep files in disc subdirectory (Jellyfin scans recursively)
        Write-Host "Episodes kept in disc directory: $finalOutputDir" -ForegroundColor Green
        Write-Log "Episodes kept in disc directory: $finalOutputDir"
    } else {
        # ========== MOVIE MODE ==========
        if ($isMainFeatureDisc) {
            Write-Host "`nPrefixing files with directory name..." -ForegroundColor Yellow
            $dirName = (Get-Item $finalOutputDir).Name
            $filesToPrefix = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Name -notlike ($dirName + "-*") }
            if ($filesToPrefix) {
                Write-Host "Files to prefix: $($filesToPrefix.Count)" -ForegroundColor White
                $filesToPrefix | ForEach-Object { Write-Host "  - $($_.Name)" -ForegroundColor Gray }
                $filesToPrefix | ForEach-Object {
                    $file = $_
                    if ($file.Name -like ($dirName + "_*")) {
                        $newName = $dirName + "-" + $file.Name.Substring($dirName.Length + 1)
                    } else {
                        $newName = $dirName + "-" + $file.Name
                    }
                    $newName = Split-Path (Get-UniqueFilePath -DestDir $finalOutputDir -FileName $newName) -Leaf
                    $maxRetries = 10
                    $retryDelay = 5
                    for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                        try {
                            Rename-Item -LiteralPath $file.FullName -NewName $newName -ErrorAction Stop
                            $script:OwnRipFiles += $newName
                            break
                        } catch [System.IO.IOException] {
                            if ($attempt -eq $maxRetries) {
                                Write-Host "  FAILED to rename $($file.Name) after $maxRetries attempts: $_" -ForegroundColor Red
                                Write-Log "ERROR: Failed to rename $($file.Name) after $maxRetries attempts: $_"
                                throw
                            }
                            Write-Host "  File locked: $($file.Name) - retrying in ${retryDelay}s (attempt $attempt/$maxRetries)..." -ForegroundColor Yellow
                            Start-Sleep -Seconds $retryDelay
                        }
                    }
                }
                Write-Host "Prefixing complete" -ForegroundColor Green
                Write-Log "Prefixed $($filesToPrefix.Count) file(s) with directory name"
            } else {
                Write-Host "No files need prefixing" -ForegroundColor Gray
            }
        } elseif ($Extras) {
            # Extras disc: prefix with title only (no "-extras" or "-Special Features" in name)
            Write-Host "`nPrefixing extras files with title..." -ForegroundColor Yellow
            # Read the title-folder name back from disk (the extras folder's own parent,
            # since $finalOutputDir here IS "<title>\extras") rather than trusting $safeTitle
            # as text - same self-correcting pattern as the Movie-mode branches above/below.
            $dirName = (Get-Item $finalOutputDir).Parent.Name
            $filesToPrefix = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Name -notlike ("$dirName-*") }
            if ($filesToPrefix) {
                Write-Host "Files to prefix: $($filesToPrefix.Count)" -ForegroundColor White
                $filesToPrefix | ForEach-Object {
                    $file = $_
                    if ($file.Name -like ("$dirName" + "_*")) {
                        $newName = "$dirName-" + $file.Name.Substring($dirName.Length + 1)
                    } else {
                        $newName = "$dirName-" + $file.Name
                    }
                    Write-Host "  - $($file.Name) -> $newName" -ForegroundColor Gray
                    $newName = Split-Path (Get-UniqueFilePath -DestDir $finalOutputDir -FileName $newName) -Leaf
                    $maxRetries = 10
                    $retryDelay = 5
                    for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                        try {
                            Rename-Item -LiteralPath $file.FullName -NewName $newName -ErrorAction Stop
                            $script:OwnRipFiles += $newName
                            break
                        } catch [System.IO.IOException] {
                            if ($attempt -eq $maxRetries) {
                                Write-Host "  FAILED to rename $($file.Name) after $maxRetries attempts: $_" -ForegroundColor Red
                                Write-Log "ERROR: Failed to rename $($file.Name) after $maxRetries attempts: $_"
                                throw
                            }
                            Write-Host "  File locked: $($file.Name) - retrying in ${retryDelay}s (attempt $attempt/$maxRetries)..." -ForegroundColor Yellow
                            Start-Sleep -Seconds $retryDelay
                        }
                    }
                }
                Write-Host "Extras prefixing complete" -ForegroundColor Green
                Write-Log "Prefixed $($filesToPrefix.Count) extras file(s) with title"
            } else {
                Write-Host "No files need prefixing" -ForegroundColor Gray
            }
        } else {
            # Disc 2+: prefix with "MovieName-Special Features-originalfilename"
            Write-Host "`nPrefixing special features files..." -ForegroundColor Yellow
            $dirName = (Get-Item $finalOutputDir).Name
            $filesToPrefix = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Name -notlike ($dirName + "-*") }
            if ($filesToPrefix) {
                Write-Host "Files to prefix: $($filesToPrefix.Count)" -ForegroundColor White
                $filesToPrefix | ForEach-Object {
                    $file = $_
                    if ($file.Name -like ($dirName + "_*")) {
                        $newName = $dirName + "-Special Features-" + $file.Name.Substring($dirName.Length + 1)
                    } else {
                        $newName = $dirName + "-Special Features-" + $file.Name
                    }
                    Write-Host "  - $($file.Name) -> $newName" -ForegroundColor Gray
                    $newName = Split-Path (Get-UniqueFilePath -DestDir $finalOutputDir -FileName $newName) -Leaf
                    $maxRetries = 10
                    $retryDelay = 5
                    for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                        try {
                            Rename-Item -LiteralPath $file.FullName -NewName $newName -ErrorAction Stop
                            $script:OwnRipFiles += $newName
                            break
                        } catch [System.IO.IOException] {
                            if ($attempt -eq $maxRetries) {
                                Write-Host "  FAILED to rename $($file.Name) after $maxRetries attempts: $_" -ForegroundColor Red
                                Write-Log "ERROR: Failed to rename $($file.Name) after $maxRetries attempts: $_"
                                throw
                            }
                            Write-Host "  File locked: $($file.Name) - retrying in ${retryDelay}s (attempt $attempt/$maxRetries)..." -ForegroundColor Yellow
                            Start-Sleep -Seconds $retryDelay
                        }
                    }
                }
                Write-Host "Special features prefixing complete" -ForegroundColor Green
                Write-Log "Prefixed $($filesToPrefix.Count) special features file(s)"
            } else {
                Write-Host "No files need prefixing" -ForegroundColor Gray
            }
        }

        # Movie disc 1 only: add 'Feature' suffix to largest file
        if ($isMainFeatureDisc) {
            Write-Host "`nChecking for Feature file..." -ForegroundColor Yellow
            $featureExists = Get-ChildItem -File | Where-Object { $_.Name -match $featurePattern -and $_.Extension -match '^\.(mp4|mkv|m4v|avi|mov|wmv)$' }
            if (!$featureExists) {
                $largestFile = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Name -notmatch $featureExcludePattern } | Sort-Object Length -Descending | Select-Object -First 1
                if ($largestFile) {
                    Write-Host "Largest file: $($largestFile.Name) ($([math]::Round($largestFile.Length/1GB, 2)) GB)" -ForegroundColor White
                    # -Bluray rips get "-Feature-BluRay" so Jellyfin can tell the Blu-ray version
                    $newName = $largestFile.Directory.Name + $featureSuffix + $largestFile.Extension
                    Write-Host "Renaming to: $newName" -ForegroundColor Yellow
                    $maxRetries = 10
                    $retryDelay = 5
                    for ($attempt = 1; $attempt -le $maxRetries; $attempt++) {
                        try {
                            Rename-Item -LiteralPath $largestFile.FullName -NewName $newName -ErrorAction Stop
                            break
                        } catch [System.IO.IOException] {
                            if ($attempt -eq $maxRetries) {
                                Write-Host "  FAILED to rename $($largestFile.Name) after $maxRetries attempts: $_" -ForegroundColor Red
                                Write-Log "ERROR: Failed to rename $($largestFile.Name) after $maxRetries attempts: $_"
                                throw
                            }
                            Write-Host "  File locked: $($largestFile.Name) - retrying in ${retryDelay}s (attempt $attempt/$maxRetries)..." -ForegroundColor Yellow
                            Start-Sleep -Seconds $retryDelay
                        }
                    }
                    Write-Host "Feature file renamed successfully" -ForegroundColor Green
                    $script:OwnRipFiles += $newName
                    $renamedSubs = @(Rename-SubtitleSidecars -Dir $largestFile.DirectoryName -OldBaseName $largestFile.BaseName -NewBaseName ([System.IO.Path]::GetFileNameWithoutExtension($newName)) -OnlyFiles $script:OwnRipFiles)
                    if ($renamedSubs.Count -gt 0) {
                        $script:OwnRipFiles += $renamedSubs
                        Write-Log "Subtitle files renamed to follow the film: $($renamedSubs -join ', ')"
                    }
                    Write-Log "Feature file: $($largestFile.Name) -> $newName ($([math]::Round($largestFile.Length/1GB, 2)) GB)"
                }
            } elseif ($script:FeatureIsOurs) {
                Write-Host "Feature file already exists: $($featureExists.Name)" -ForegroundColor Gray
            } else {
                # Not there at the pre-check, so another run put it here meanwhile: never sweep
                # this disc's files into extras beside another film's Feature
                $script:ForeignFeature = $true
                Write-Host "WARNING: $($featureExists.Name) was already in this folder - this disc's files are left unsorted here for you to check" -ForegroundColor Red
                Write-Log "WARNING: existing feature $($featureExists.Name) found; new files not renamed or moved to extras"
            }
            # Part 2+ of a film split across discs: Disc 1's "-Feature" becomes "-Part 1" so
            # Jellyfin stacks the parts into one film
            if ($script:FeaturePart -and $Disc -ge 2 -and -not $script:ForeignFeature) {
                try {
                    $partOneRename = Rename-FeatureToPartOne -FolderPath $finalOutputDir -Bluray:$Bluray
                    if ($partOneRename) {
                        Write-Host "Disc 1's file renamed so Jellyfin plays the parts as one film: $partOneRename" -ForegroundColor Green
                        Write-Log "Part 1 rename: $partOneRename"
                    }
                } catch {
                    Write-Host "WARNING: could not rename Disc 1's Feature file to -Part 1: $_ - rename it by hand" -ForegroundColor Yellow
                    Write-Log "WARNING: Part 1 rename failed: $_"
                }
            }
        } else {
            Write-Host "`nSkipping Feature rename (Special Features disc)" -ForegroundColor Gray
        }

        # Handle extras folder
        if ($script:ForeignFeature) {
            Write-Host "`nSkipping the move to extras (see WARNING above)" -ForegroundColor Yellow
        } elseif ($isMainFeatureDisc) {
            Write-Host "`nChecking for non-feature videos..." -ForegroundColor Yellow
            $nonFeatureVideos = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Extension -match '\.(mp4|avi|mkv|mov|wmv)$' -and ($script:Config_LibraryStyle -eq 'plex' -or $_.Name -notlike "*Feature*") -and $_.Name -notmatch $featureExcludePattern }
            if ($nonFeatureVideos) {
                Write-Host "Non-feature videos found: $($nonFeatureVideos.Count)" -ForegroundColor White
                $nonFeatureVideos | ForEach-Object { Write-Host "  - $($_.Name)" -ForegroundColor Gray }

                if (!(Test-Path -LiteralPath $extrasDir)) {
                    Write-Host "Creating extras directory ($script:ExtrasFolderName)..." -ForegroundColor Yellow
                    New-Item -ItemType Directory -Path $extrasDir -Force | Out-Null
                    Write-Host "Extras directory created" -ForegroundColor Green
                } else {
                    Write-Host "Extras directory already exists" -ForegroundColor Gray
                }

                Write-Host "Moving files to extras..." -ForegroundColor Yellow
                # Numbered names ("Film-Extra01.mp4") instead of MakeMKV's "title_t01", in disc order
                $filmName = Split-Path (Split-Path $extrasDir -Parent) -Leaf
                foreach ($video in @($nonFeatureVideos | Sort-Object Name)) {
                    $newName = Get-NextExtraFileName -ExtrasDir $extrasDir -FilmName $filmName -Extension $video.Extension
                    $uniquePath = Join-Path $extrasDir $newName
                    Write-Host "  - $($video.Name) -> $script:ExtrasFolderName\$newName" -ForegroundColor Gray
                    Write-Log "Extra: $($video.Name) -> $script:ExtrasFolderName\$newName"
                    Move-Item -LiteralPath $video.FullName -Destination $uniquePath -ErrorAction Stop
                }
                Write-Host "Files moved to extras" -ForegroundColor Green
                Write-Log "Moved $($nonFeatureVideos.Count) non-feature file(s) to extras"
            } else {
                Write-Host "No non-feature videos found" -ForegroundColor Gray
            }
        } elseif ($Extras) {
            # Extras disc: files already encoded directly into extras directory — no move needed
            Write-Host "`nExtras files already in: $finalOutputDir" -ForegroundColor Green
            Write-Log "Extras files encoded directly to extras directory — no move needed"
            $filmName = Split-Path (Split-Path $finalOutputDir -Parent) -Leaf
            foreach ($video in @(Get-ChildItem -LiteralPath $finalOutputDir -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Extension -match '\.(mp4|avi|mkv|mov|wmv)$' -and $_.Name -notmatch '-Extra\d+\.[^.]+$' } | Sort-Object Name)) {
                $newName = Get-NextExtraFileName -ExtrasDir $finalOutputDir -FilmName $filmName -Extension $video.Extension
                Rename-Item -LiteralPath $video.FullName -NewName $newName -ErrorAction Stop
                $script:OwnRipFiles += $newName
                Write-Host "  - $($video.Name) -> $newName" -ForegroundColor Gray
                Write-Log "Extra: $($video.Name) -> $newName"
            }
        } else {
            Write-Host "`nMoving special features to extras folder..." -ForegroundColor Yellow

            if (!(Test-Path $extrasDir)) {
                Write-Host "Creating extras directory..." -ForegroundColor Yellow
                New-Item -ItemType Directory -Path $extrasDir | Out-Null
                Write-Host "Extras directory created" -ForegroundColor Green
            } else {
                Write-Host "Extras directory already exists" -ForegroundColor Gray
            }

            $videoFiles = Get-ChildItem -File | Where-Object { $script:OwnRipFiles -contains $_.Name -and $_.Extension -match '\.(mp4|avi|mkv|mov|wmv)$' -and $_.Name -notmatch $featureExcludePattern }
            if ($videoFiles) {
                Write-Host "Videos to move: $($videoFiles.Count)" -ForegroundColor White
                # Numbered names ("Film-Extra01.mp4") instead of MakeMKV's "title_t01", in disc order
                $filmName = Split-Path (Split-Path $extrasDir -Parent) -Leaf
                foreach ($video in @($videoFiles | Sort-Object Name)) {
                    $newName = Get-NextExtraFileName -ExtrasDir $extrasDir -FilmName $filmName -Extension $video.Extension
                    $uniquePath = Join-Path $extrasDir $newName
                    Write-Host "  - $($video.Name) -> $script:ExtrasFolderName\$newName" -ForegroundColor Gray
                    Write-Log "Extra: $($video.Name) -> $script:ExtrasFolderName\$newName"
                    Move-Item -LiteralPath $video.FullName -Destination $uniquePath -ErrorAction Stop
                }
                Write-Host "Files moved to extras" -ForegroundColor Green
                Write-Log "Moved $($videoFiles.Count) special features file(s) to extras"
            } else {
                Write-Host "No video files to move" -ForegroundColor Gray
            }
        }
    }
    Complete-CurrentStep
    Write-Log "STEP 3/4: File organization complete"
}

# ========== STEP 4: OPEN DIRECTORY ==========
if ($StartFromStepNumber -le 4) {
    Show-StepBanner -StepNumber 4
    Write-Log "STEP 4/4: Opening directory..."
    Write-Host "Opening: $finalOutputDir" -ForegroundColor Yellow
    start $finalOutputDir
    Complete-CurrentStep
}

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "COMPLETE!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan

Write-Host "`nProcessed: $(Get-TitleSummary)" -ForegroundColor White
Write-Host "Final location: $finalOutputDir" -ForegroundColor White
if ($Bluray -and $isMainFeatureDisc -and -not $script:ForeignFeature) {
    $savedSubNames = @(Get-ChildItem -LiteralPath $finalOutputDir -File -Filter '*.sup' -ErrorAction SilentlyContinue | Where-Object { $script:OwnRipFiles -contains $_.Name } | ForEach-Object { $_.Name })
    Write-Host "`n--- SUBTITLES ---" -ForegroundColor Cyan
    foreach ($line in (Get-SubtitleHelpLines -Title $title -ImdbId $script:PickedImdbId -Saved $savedSubNames)) {
        Write-Host $line -ForegroundColor $(if ($line -match '^\S') { 'White' } else { 'Gray' })
    }
    Write-Log "Subtitles saved: $(if ($savedSubNames) { $savedSubNames -join ', ' } else { 'none' })"
}

Show-StepsSummary

Write-Host "`n--- FILE SUMMARY ---" -ForegroundColor Cyan
if ($script:EncodedFilesTooSmall) {
    Write-Host "  No large video files found" -ForegroundColor Red
    Write-Host "  Source MKV files preserved at: $makemkvOutputDir" -ForegroundColor Yellow
    Write-Host "  Log file: $($script:LogFile)" -ForegroundColor White
} else {
    $finalFiles = Get-ChildItem -Path $finalOutputDir -File -Recurse
    $totalSize = [math]::Round(($finalFiles | Measure-Object -Property Length -Sum).Sum/1GB, 2)
    Write-Host "  Total files: $($finalFiles.Count)" -ForegroundColor White
    Write-Host "  Total size: $totalSize GB" -ForegroundColor White
    Write-Host "  Log file: $($script:LogFile)" -ForegroundColor White
}
Write-Host "========================================" -ForegroundColor Cyan
Show-CoffeeBadge

Write-Log "========== CONTINUE SESSION COMPLETE =========="
Remove-RipTicketsFor -FinalDir $finalOutputDir
Get-RipTickets | Where-Object { [int]$_.ProcessId -eq $PID } | ForEach-Object { Remove-RipTicket $_.Path }
Write-Log "Final location: $finalOutputDir"
if (-not $script:EncodedFilesTooSmall) {
    Write-Log "Total files: $($finalFiles.Count)"
    Write-Log "Total size: $totalSize GB"
    foreach ($f in $finalFiles) {
        Write-Log "  $($f.Name) ($([math]::Round($f.Length/1GB, 2)) GB)"
    }
}

# Play triumphant fanfare to signal completion (skipped with -NoSound)
if (-not $NoSound) {
    try {
        [Console]::Beep(523, 150)  # C5
        [Console]::Beep(659, 150)  # E5
        [Console]::Beep(784, 150)  # G5
        [Console]::Beep(1047, 300) # C6 (held)
        Start-Sleep -Milliseconds 100
        [Console]::Beep(784, 150)  # G5
        [Console]::Beep(1047, 450) # C6 (triumphant hold)
    } catch { }
}

Enable-ConsoleClose
$host.UI.RawUI.WindowTitle = "$windowTitle - DONE"

# Last thing on screen, after every other Write-Log has flushed, so the path is still
# visible once the rip summary has scrolled by.
Show-LogFileReminder
