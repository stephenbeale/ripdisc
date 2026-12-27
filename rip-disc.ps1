param(
    [Parameter()]
    [string]$title = "",

    [Parameter()]
    [switch]$Series,

    [Parameter()]
    [int]$Season = 0,

    [Parameter()]
    [int]$Disc = 1,

    [Parameter()]
    [string]$Drive = "D:",

    [Parameter()]
    [int]$DriveIndex = -1,

    [Parameter()]
    [string]$OutputDrive = "E:",

    [Parameter()]
    [switch]$Extras,

    [Parameter()]
    [switch]$Queue,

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

    # Episode titles for a genre-series disc, in the order MakeMKV emits the files.
    # Always wins over the disc-label auto-detection below. Supply one name per episode
    # on the disc; any episodes beyond the supplied names fall back to plain numbering.
    [Parameter()]
    [string[]]$EpisodeNames = @(),

    # Skip the completion fanfare ([Console]::Beep melody) played at the end of a run.
    [Parameter()]
    [switch]$NoSound,

    # Skip ejecting the disc after the MakeMKV rip completes.
    [Parameter()]
    [switch]$NoEject,

    # Skip the TheDiscDB (thediscdb.com) lookup that, for plain -Series rips, maps the
    # disc's titles to episodes and named extras before falling back to TMDb runtimes
    # and the median-length heuristic.
    [Parameter()]
    [switch]$NoDiscDb,

    # Prints a clickable eBay UK sold-listings search URL for the ripped title at the
    # end of the FILE SUMMARY - not run automatically, since it's a convenience for
    # deciding what a physical disc might be worth, not part of the rip itself.
    [Parameter()]
    [switch]$CheckEbayPrice,

    # Release year for the movie / genre-film folder name: "Slow Dance (2014)". Given
    # here it is always used; otherwise the folder-naming style from setup.ps1 decides
    # (and may ask). Series folders never get a year.
    [Parameter()]
    [ValidatePattern('^(\d{4})?$')]
    [string]$Year = "",

    # Folder for a genre with no switch of its own: -Genre Basketball rips into
    # <drive>\Basketball\<Title>, like -Surf does for Surf. An unknown switch such as
    # -Basketball is offered as this (see Resolve-CustomGenreArg in Load-Config.ps1).
    [Parameter()]
    [string]$Genre = "",

    # Audio CD: skip ripdisc's questions and hand a free audio CD drive straight to
    # rip-audio.ps1 (the sibling ripaudio checkout), like [R] at the music library offer.
    # -Drive picks the drive; -OutputDrive is passed on. Without -OutputDrive, ripaudio
    # asks / uses its own default.
    [Parameter()]
    [switch]$RipAudio,

    # Whatever the parameters above did not take. A lone -Word is offered as a new
    # -Genre folder; anything else stops the script with an error.
    [Parameter(ValueFromRemainingArguments = $true)]
    [object[]]$UnknownArgs = @()
)

# ========== LOAD CONFIG ==========
. (Join-Path $PSScriptRoot "Load-Config.ps1")
# Plain -Series episode/extra naming, rename manifest and TMDb season lookup - shared
# with continue-rip.ps1 so a resumed rip names files exactly like the original run.
. (Join-Path $PSScriptRoot "SeriesEpisodes.ps1")
. (Join-Path $PSScriptRoot "RipStats.ps1")
# "Your rip of X didn't finish - continue now?" (shared with continue-rip.ps1)
. (Join-Path $PSScriptRoot "RipTickets.ps1")
$makemkvconPath = $script:Config_MakeMkvPath

# Load System.Web for URL encoding (used to build the -CheckEbayPrice search URL)
Add-Type -AssemblyName System.Web

# Apply config defaults to parameters that weren't explicitly passed
# Captured before the defaulting below overwrites it - Stop-WithError uses this later to
# decide whether -OutputDrive belongs in a suggested continue-rip.ps1 retry command. It
# has to be captured here: $PSBoundParameters is per-function, so Stop-WithError (defined
# further down as its own function) cannot see the top-level script's copy directly.
$script:OutputDriveExplicit = $PSBoundParameters.ContainsKey('OutputDrive')
# Same reason: the whole set, for restarting this script on another drive ("[D] Use a
# different drive" - see Get-RelaunchParams).
$script:LaunchParams = @{} + $PSBoundParameters
# Same reason: whether -StartEpisode was given (or answered at the Disc 2+ prompt below)
# decides both whether to prompt and whether the continue-rip.ps1 retry command carries it.
$script:StartEpisodeExplicit = $PSBoundParameters.ContainsKey('StartEpisode')

# ========== UNFINISHED RIPS ==========
# A rip ticket left by a run that never finished (Ctrl+C, window closed, crash, error):
# offer to continue it before asking anything else. Files only - no drive is touched, so
# this works with every drive empty. Skipped when input is redirected (scripted runs and
# tests), with RIPDISC_SKIP_RESUME_CHECK=1, and inside a resume started from here.
if (-not $env:RIPDISC_SKIP_RESUME_CHECK -and -not $global:RipDiscResumeRunning -and -not [Console]::IsInputRedirected) {
    $unfinished = Invoke-UnfinishedRipCheck -ScriptRoot $PSScriptRoot
    if ($unfinished) {
        Write-Host "`nContinuing: $(Split-Path $unfinished.Script -Leaf) $(($unfinished.Params.Keys | Sort-Object | ForEach-Object { "-$_" }) -join ' ')" -ForegroundColor Cyan
        $global:RipDiscResumeRunning = $true
        try { $unfinishedParams = $unfinished.Params; & $unfinished.Script @unfinishedParams }
        finally { Remove-Variable -Name RipDiscResumeRunning -Scope Global -ErrorAction SilentlyContinue }
        exit $LASTEXITCODE
    }
}

# `-Series 4`: the 4 lands in -title. Ask before the drive prompts (see Load-Config.ps1).
if ($Series -and "$title".Trim() -match '^\d{1,2}$') {
    $numericTitle = Resolve-NumericSeriesTitle -Title $title -Series -Season $Season
    if ($numericTitle.Aborted) { Write-Host "Aborted." -ForegroundColor Yellow; exit 0 }
    $title = $numericTitle.Title
    $Season = $numericTitle.Season
    if ($title -eq '') { [void]$script:LaunchParams.Remove('title') }
    if ($Season -gt 0) { $script:LaunchParams['Season'] = $Season }
}
if (-not $PSBoundParameters.ContainsKey('Drive')) { $Drive = $script:Config_DefaultInputDrive }

# ========== ANYTHING TO RIP? ==========
# Before any question: stop at once when no drive holds a disc, or every disc is already
# being ripped (see Get-FreeDiscSummary in Load-Config.ps1). Windows only; no disc is read.
# RIPDISC_SKIP_DISC_CHECK=1 turns it off for tests that run this script on a real PC.
while ($env:RIPDISC_SKIP_DISC_CHECK -ne '1') {
    $nothingMsg = Get-NothingToRipMessage -Summary (Get-FreeDiscSummary)
    if (-not $nothingMsg) { break }
    Write-Host "`n$nothingMsg" -ForegroundColor Yellow
    Write-Host "  [R] Retry (put a disc in first)" -ForegroundColor White
    Write-Host "  [A] or Enter: stop" -ForegroundColor Gray
    if ("$(Read-Host 'Choice')".Trim().ToUpper() -ne 'R') { exit 1 }
}

# No -OutputDrive: ask, with the config default on Enter, rather than silently using it.
# The answer counts as explicit from here on (continue-rip / ripaudio commands, [D] restart).
if (-not $PSBoundParameters.ContainsKey('OutputDrive') -and -not $RipAudio) {
    $OutputDrive = Read-OutputDrive -Default $script:Config_DefaultOutputDrive -Drives (Get-OutputDriveChoices)
    $script:OutputDriveExplicit = $true
    $script:LaunchParams['OutputDrive'] = $OutputDrive

    # Second step: which library on that drive (Documentaries, Music, Series ...), unless a
    # type switch (-Series, -Documentary, -Genre, -Basketball ...) already said. Enter keeps
    # the standard DVDs / Bluray folder. The list is setup.ps1's libraryFolders, else the
    # drive's own folders. The answer becomes the matching switch, so the continue-rip
    # command and the [D] restart carry it.
    if (-not ($Series -or $Documentary -or $Tutorial -or $Fitness -or $Music -or $Surf -or $Genre -or $UnknownArgs.Count -gt 0)) {
        $library = Read-LibraryChoice -Drive ("$OutputDrive".TrimEnd('\').TrimEnd(':').ToUpper() + ':') -Configured $script:Config_LibraryFolders
        if ($null -eq $library) { Write-Host "Aborted." -ForegroundColor Yellow; exit 0 }
        switch ($library.Kind) {
            'series' { $Series = $true; $script:LaunchParams['Series'] = $true }
            'switch' { Set-Variable -Name $library.Value -Value ([switch]$true); $script:LaunchParams[$library.Value] = $true }
            'genre'  { $Genre = $library.Value; $script:LaunchParams['Genre'] = $Genre }
        }
        if ($library.Folder) { Write-Host "Library: $($library.Folder)" -ForegroundColor Green }
        # A music library usually means an audio CD - offered ripaudio before MakeMKV runs
        # (see MUSIC LIBRARY OFFER below; the helper functions are defined further down).
        $script:MusicLibraryChosen = Test-MusicLibraryFolder -Folder $library.Folder
    }
}

# ========== NEW GENRE FOLDER (-Basketball) ==========
if ($UnknownArgs.Count -gt 0) {
    $genreArg = Resolve-CustomGenreArg -Arguments $UnknownArgs -OutputDrive ("$OutputDrive".TrimEnd('\').TrimEnd(':').ToUpper() + ':') `
        -KnownParams @($MyInvocation.MyCommand.Parameters.Keys)
    if ($genreArg.Error -eq 'Aborted.') { Write-Host "Aborted." -ForegroundColor Yellow; exit 0 }
    if ($genreArg.Error) { Write-Host "ERROR: $($genreArg.Error)" -ForegroundColor Red; exit 1 }
    $Genre = $genreArg.Genre
    [void]$script:LaunchParams.Remove('UnknownArgs')
    if ($Genre) { $script:LaunchParams['Genre'] = $Genre }
}
if ($Genre) {
    if (-not (Test-GenreFolderName $Genre)) {
        Write-Host "ERROR: -Genre '$Genre' is not a usable folder name." -ForegroundColor Red
        exit 1
    }
    if ($Documentary -or $Tutorial -or $Fitness -or $Music -or $Surf) {
        Write-Host "ERROR: -Genre $Genre cannot be combined with -Documentary, -Tutorial, -Fitness, -Music or -Surf." -ForegroundColor Red
        exit 1
    }
}

# ========== GENRE SERIES (e.g. multi-disc documentary box sets) ==========
# -Series combined with a genre flag (-Documentary etc.) means a multi-part,
# multi-disc title that still belongs under the genre folder rather than
# Series\ - e.g. a 5-disc, 7-episode documentary boxset. This reuses the
# existing per-disc isolation and composite-file detection that -Series
# already has (see $makemkvOutputDir and the Step 2 composite check below),
# it only changes where files land and how they're named in Step 3.
# Plain -Series (fiction TV, no genre flag) is completely unaffected.
$script:GenreLabel = if ($Documentary) { "Documentary" } elseif ($Tutorial) { "Tutorial" } elseif ($Fitness) { "Fitness" } elseif ($Music) { "Music" } elseif ($Surf) { "Surf" } elseif ($Genre) { $Genre } else { $null }
$script:GenreFolder = if ($Documentary) { "Documentaries" } elseif ($Tutorial) { "Tutorials" } elseif ($Fitness) { "Fitness" } elseif ($Music) { "Music" } elseif ($Surf) { "Surf" } elseif ($Genre) { $Genre } else { $null }
$script:IsGenreSeries = $Series -and ($null -ne $script:GenreLabel)

# One part of a film or documentary split across discs: -FilmPart, or -Documentary together
# with an EXPLICIT -Disc N (no -Series, no -Extras). The disc's feature is named
# "<Title>-Part N" and stays in the title folder like a Feature file does, rather than being
# treated as a Special Features disc. Without either, -Disc 2+ is special features as before.
$script:FeaturePart = (-not $Series) -and (-not $Extras) -and ([bool]$FilmPart -or ([bool]$Documentary -and $PSBoundParameters.ContainsKey('Disc')))

# ========== STEP TRACKING ==========
# Define the 4 processing steps
$script:AllSteps = @(
    @{ Number = 1; Name = "MakeMKV rip"; Description = "Rip disc to MKV files" }
    @{ Number = 2; Name = "HandBrake encoding"; Description = "Encode MKV to MP4" }
    @{ Number = 3; Name = "Organize files"; Description = "Rename and move files" }
    @{ Number = 4; Name = "Open directory"; Description = "Open output folder" }
)
$script:CompletedSteps = @()
$script:CurrentStep = $null
$script:LastWorkingDirectory = $null

function Set-CurrentStep {
    param([int]$StepNumber)
    $script:CurrentStep = $script:AllSteps | Where-Object { $_.Number -eq $StepNumber }
    if ($script:RipTicketPath) { Update-RipTicket -Path $script:RipTicketPath -Step $StepNumber -StepName $script:CurrentStep.Name }
}

function Complete-CurrentStep {
    if ($script:CurrentStep) {
        $script:CompletedSteps += $script:CurrentStep
    }
}

function Get-RemainingSteps {
    $completedNumbers = $script:CompletedSteps | ForEach-Object { $_.Number }
    return $script:AllSteps | Where-Object { $_.Number -notin $completedNumbers }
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
    } elseif ($script:FeaturePart) {
        $summary += " (Part $Disc)"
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
            Write-Host "  [X] Step $($step.Number)/4: $($step.Name)" -ForegroundColor Green
        }
    }

    if ($ShowRemaining) {
        $remaining = Get-RemainingSteps
        if ($remaining.Count -gt 0) {
            Write-Host "`n--- STEPS REMAINING ---" -ForegroundColor Yellow
            foreach ($step in $remaining) {
                Write-Host "  [ ] Step $($step.Number)/4: $($step.Name) - $($step.Description)" -ForegroundColor Yellow
            }
        }
    }
}

# Builds an eBay UK sold-listings search URL for the ripped title, so a -CheckEbayPrice
# rip can print a link the user clicks to see what copies of the physical disc have
# actually sold for. Buy It Now only, "Very Good" condition or better (LH_ItemCondition=4),
# UK sellers/location only (LH_PrefLoc=1), sold listings only (LH_Sold=1) - matches the
# exact filter combination used for the same feature in the ripaudio project.
function Get-EbaySoldListingsUrl {
    param([string]$Title, [switch]$Bluray, [switch]$Series, [int]$Season = 0)
    $formatWord = if ($Bluray) { "Blu-ray" } else { "DVD" }
    $query = "$Title $formatWord"
    if ($Series -and $Season -gt 0) { $query += " Season $Season" }
    $encodedQuery = [System.Web.HttpUtility]::UrlEncode($query)
    return "https://www.ebay.co.uk/sch/i.html?_nkw=$encodedQuery&_sacat=0&_from=R40&LH_BIN=1&LH_ItemCondition=4&LH_PrefLoc=1&rt=nc&LH_Sold=1"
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

# ========== CLOSE BUTTON PROTECTION ==========
# Disable the console window close button (X) to prevent accidental closure during rip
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
    # SC_CLOSE = 0xF060, MF_BYCOMMAND = 0x0, MF_GRAYED = 0x1
    [Win32.ConsoleCloseProtection]::EnableMenuItem($script:ConsoleSystemMenu, 0xF060, 0x00000001) | Out-Null
}

function Enable-ConsoleClose {
    # SC_CLOSE = 0xF060, MF_BYCOMMAND = 0x0, MF_ENABLED = 0x0
    [Win32.ConsoleCloseProtection]::EnableMenuItem($script:ConsoleSystemMenu, 0xF060, 0x00000000) | Out-Null
}

# ========== HELPER FUNCTIONS ==========
function Write-Timestamp {
    param([string]$Label)
    $ts = Get-Date -Format "dd/MM/yyyy HH:mm:ss"
    Write-Host "[$ts] $Label" -ForegroundColor DarkGray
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
    # mismatch and fail a rip that actually succeeded. TrimEnd handles any run of
    # trailing dots/spaces in either order; the IsNullOrWhiteSpace fallback guards the
    # theoretical case of a title that is nothing but illegal characters/dots/spaces
    # once sanitized.
    #
    # Callers should build paths/filenames from this; $title itself is left untouched
    # for display text (console output, log message content, window title, TMDb
    # lookups) so the user always sees their real title, not the sanitized one.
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

    # Extract the drive letter from the path (e.g., "E:" from "E:\DVDs\Movie")
    $driveLetter = [System.IO.Path]::GetPathRoot($Path)
    if (-not $driveLetter) {
        return @{ Ready = $false; Drive = "Unknown"; Message = "Could not determine drive letter from path: $Path" }
    }

    # Normalize drive letter (remove trailing backslash for display)
    $driveDisplay = $driveLetter.TrimEnd('\')

    # Check if the drive exists and is ready
    try {
        $drive = Get-PSDrive -Name $driveDisplay.TrimEnd(':') -ErrorAction Stop
        if ($drive) {
            # Additional check: try to access the drive root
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
# an extra on hosts that support it.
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

# ========== DISC DISCOVERY FUNCTIONS ==========
# Turns one line of `makemkvcon -r --progress=-same` output into a status update for the
# discovery scan, or $null for lines that carry nothing worth showing.
#   PRGT/PRGC:code,id,"name"  -> overall task / current operation ("Opening DVD disc")
#   PRGV:current,total,max    -> progress values (max is usually 65536)
#   MSG:code,flags,n,"text"   -> messages; "Title #N was added" counts titles found
function ConvertFrom-MakeMkvInfoLine {
    param([string]$Line)
    $l = "$Line".Trim()
    if ($l -match '^PRG[TC]:\d+,\d+,"(.*)"') { return [pscustomobject]@{ Kind = 'Operation'; Text = $Matches[1] } }
    if ($l -match '^PRGV:(\d+),(\d+),(\d+)') {
        $max = [double]$Matches[3]
        if ($max -le 0) { return $null }
        return [pscustomobject]@{ Kind = 'Progress'; Percent = [int][math]::Min(100, [math]::Floor(100 * [double]$Matches[2] / $max)) }
    }
    if ($l -match '^MSG:\d+,\d+,\d+,"(.*?)"') {
        $text = $Matches[1]
        if ($text -match '(?i)^Title #\S+ was added') { return [pscustomobject]@{ Kind = 'TitleAdded'; Text = $text } }
        return [pscustomobject]@{ Kind = 'Message'; Text = $text }
    }
    return $null
}

# Runs `makemkvcon -r info <disc>` with a live status line (elapsed time, current MakeMKV
# operation, titles found so far) instead of a silent `&` call, so a slow DVD scan does not
# look like a crash. A hard cap stops a hung drive from blocking forever. Returns the output
# lines and exit code, or $null on timeout/failure to start.
function Invoke-MakeMkvInfoWithStatus {
    param([string]$DiscSource, [int]$TimeoutSec = 600)

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo.FileName = $makemkvconPath
    $proc.StartInfo.Arguments = "-r --progress=-same info $DiscSource"
    $proc.StartInfo.UseShellExecute = $false
    $proc.StartInfo.RedirectStandardOutput = $true
    $proc.StartInfo.RedirectStandardError = $false
    $proc.StartInfo.CreateNoWindow = $true
    try { $proc.Start() | Out-Null } catch {
        Write-Host "WARNING: could not start MakeMKV: $($_.Exception.Message)" -ForegroundColor Yellow
        return $null
    }

    $lines = New-Object System.Collections.Generic.List[string]
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $operation = "Starting MakeMKV"
    $percent = -1
    $titlesFound = 0
    $lastHeartbeat = 0
    $activity = "Scanning disc with MakeMKV ($DiscSource)"
    $readTask = $proc.StandardOutput.ReadLineAsync()
    $timedOut = $false

    while ($true) {
        if ($readTask.Wait(500)) {
            $line = $readTask.Result
            if ($null -eq $line) { break }   # EOF: MakeMKV has finished writing
            $lines.Add($line)
            $info = ConvertFrom-MakeMkvInfoLine -Line $line
            if ($info) {
                switch ($info.Kind) {
                    'Operation' {
                        if ($info.Text -and $info.Text -ne $operation) {
                            $operation = $info.Text
                            Write-Host ("  [{0}] {1}" -f (Format-ScanElapsed $sw.Elapsed), $operation) -ForegroundColor DarkGray
                        }
                    }
                    'Progress'   { $percent = $info.Percent }
                    'TitleAdded' { $titlesFound++ }
                }
            }
            $readTask = $proc.StandardOutput.ReadLineAsync()
        }

        $elapsed = $sw.Elapsed
        $status = "$operation | elapsed $(Format-ScanElapsed $elapsed)" + $(if ($titlesFound -gt 0) { " | $titlesFound title(s) found" } else { "" })
        if ($percent -ge 0) {
            Write-Progress -Activity $activity -Status "$status | $percent%" -PercentComplete $percent
        } else {
            Write-Progress -Activity $activity -Status $status
        }
        # A plain line every 30 s too: Write-Progress is invisible in some hosts/transcripts
        if ([int]($elapsed.TotalSeconds / 30) -gt $lastHeartbeat) {
            $lastHeartbeat = [int]($elapsed.TotalSeconds / 30)
            Write-Host "  ...still scanning ($(Format-ScanElapsed $elapsed) so far, $titlesFound title(s) found, now: $operation)" -ForegroundColor DarkGray
        }

        if ($elapsed.TotalSeconds -ge $TimeoutSec) { $timedOut = $true; break }
    }

    Write-Progress -Activity $activity -Completed
    if ($timedOut) {
        try { $proc.Kill() } catch {}
        Write-Host "WARNING: MakeMKV disc scan gave up after $(Format-ScanElapsed $sw.Elapsed) - carrying on with the disc label only." -ForegroundColor Yellow
        return $null
    }
    $null = $proc.WaitForExit(10000)
    Write-Host "  Scan finished in $(Format-ScanElapsed $sw.Elapsed) ($titlesFound title(s) found)" -ForegroundColor DarkGray
    return [pscustomobject]@{ Lines = $lines.ToArray(); ExitCode = $(if ($proc.HasExited) { $proc.ExitCode } else { 0 }) }
}

# ---- Title lengths straight from the disc's own index files (no MakeMKV, well under 1 s) ----
function Read-BigEndianUInt {
    param([byte[]]$Bytes, [int]$Offset, [int]$Size)
    [uint64]$v = 0
    for ($k = 0; $k -lt $Size; $k++) { $v = ($v -shl 8) -bor $Bytes[$Offset + $k] }
    return $v
}

# DVD: each VIDEO_TS\VTS_nn_0.IFO lists program chains (PGCs); the ones flagged as a title's
# entry PGC (category bit 31) are what MakeMKV shows as titles. Playback time is BCD hh:mm:ss
# at PGC offset 4. Returns seconds per title; a bad or obfuscated IFO is skipped, never thrown.
# -Detailed returns objects { Seconds; Source } instead, Source naming where the title
# lives on the disc ("VTS_01 title 1"), for the existing-folder comparison table.
function Get-DvdTitleDurations {
    param([string]$VideoTsDir, [switch]$Detailed)
    $out = New-Object System.Collections.Generic.List[object]
    $bcd = { param($b) (($b -shr 4) * 10) + ($b -band 0x0F) }
    foreach ($ifo in @(Get-ChildItem -LiteralPath $VideoTsDir -Filter 'VTS_*_0.IFO' -ErrorAction SilentlyContinue)) {
        try {
            $b = [IO.File]::ReadAllBytes($ifo.FullName)
            if ($b.Length -lt 0x100 -or [Text.Encoding]::ASCII.GetString($b, 0, 12) -ne 'DVDVIDEO-VTS') { continue }
            $pgci = [int](Read-BigEndianUInt $b 0xCC 4) * 2048
            if ($pgci -le 0 -or $pgci + 8 -gt $b.Length) { continue }
            $count = [int](Read-BigEndianUInt $b $pgci 2)
            for ($i = 0; $i -lt $count; $i++) {
                $e = $pgci + 8 + 8 * $i
                if ($e + 8 -gt $b.Length) { break }
                if (($b[$e] -band 0x80) -eq 0) { continue }   # not a title's entry PGC
                $pgc = $pgci + [int](Read-BigEndianUInt $b ($e + 4) 4)
                if ($pgc + 8 -gt $b.Length) { continue }
                $sec = (& $bcd $b[$pgc + 4]) * 3600 + (& $bcd $b[$pgc + 5]) * 60 + (& $bcd $b[$pgc + 6])
                if ($sec -gt 0) { $out.Add([pscustomobject]@{ Seconds = $sec; Source = "$($ifo.Name.Substring(0, 6)) title $($b[$e] -band 0x7F)" }) }
            }
        } catch { continue }
    }
    if ($Detailed) { return ,$out.ToArray() }
    return ,[int[]]@($out | ForEach-Object { $_.Seconds })
}

# Blu-ray: each BDMV\PLAYLIST\*.mpls is a title; its length is the sum of its play items'
# OUT_time - IN_time (45 kHz ticks). Returns seconds per playlist; bad files are skipped.
function Get-BlurayPlaylistDurations {
    param([string]$PlaylistDir, [switch]$Detailed)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($f in @(Get-ChildItem -LiteralPath $PlaylistDir -Filter '*.mpls' -ErrorAction SilentlyContinue)) {
        try {
            $b = [IO.File]::ReadAllBytes($f.FullName)
            if ($b.Length -lt 20 -or [Text.Encoding]::ASCII.GetString($b, 0, 4) -ne 'MPLS') { continue }
            $pl = [int](Read-BigEndianUInt $b 8 4)
            if ($pl + 10 -gt $b.Length) { continue }
            $items = [int](Read-BigEndianUInt $b ($pl + 6) 2)
            $p = $pl + 10
            [double]$ticks = 0
            for ($i = 0; $i -lt $items; $i++) {
                if ($p + 22 -gt $b.Length) { break }
                $len = [int](Read-BigEndianUInt $b $p 2)
                $in = [double](Read-BigEndianUInt $b ($p + 14) 4)
                $outT = [double](Read-BigEndianUInt $b ($p + 18) 4)
                if ($outT -gt $in) { $ticks += ($outT - $in) }
                $p += 2 + $len
            }
            $sec = [int][math]::Round($ticks / 45000)
            if ($sec -gt 0) { $out.Add([pscustomobject]@{ Seconds = $sec; Source = "playlist $($f.Name)" }) }
        } catch { continue }
    }
    if ($Detailed) { return ,$out.ToArray() }
    return ,[int[]]@($out | ForEach-Object { $_.Seconds })
}

# Title lengths (seconds) for the disc in a drive, from whichever structure it has. @() when
# unknown (no letter, unreadable, data disc).
function Get-DiscTitleDurations {
    param([string]$DriveRoot, [switch]$Detailed)
    if (-not $DriveRoot) { return @() }
    try {
        $bdmv = Join-Path $DriveRoot 'BDMV\PLAYLIST'
        if (Test-Path -LiteralPath $bdmv -ErrorAction Stop) { return (Get-BlurayPlaylistDurations -PlaylistDir $bdmv -Detailed:$Detailed) }
        $vts = Join-Path $DriveRoot 'VIDEO_TS'
        if (Test-Path -LiteralPath $vts -ErrorAction Stop) { return (Get-DvdTitleDurations -VideoTsDir $vts -Detailed:$Detailed) }
    } catch {}
    return @()
}

# "h:mm:ss" / "mm:ss" (MakeMKV TINFO:n,9) to seconds; 0 when unparseable.
function ConvertTo-DurationSeconds {
    param([string]$Text)
    $parts = @("$Text".Trim() -split ':')
    if ($parts.Count -lt 2 -or ($parts | Where-Object { $_ -notmatch '^\d+$' })) { return 0 }
    $s = 0
    foreach ($p in $parts) { $s = $s * 60 + [int]$p }
    return $s
}

# Does a disc's title list look like TV episodes? Yes when at least 3 DIFFERENT lengths of
# 15-70 min sit within 15% of each other (identical lengths are counted once: copy-protected
# DVDs pad themselves with dozens of fake copies of one title), and any title longer than
# 75 min is just a play-all of them (70-130% of their sum, the same test SeriesEpisodes uses).
# A film with a few 20-minute featurettes fails on the second rule: its feature is not a sum.
# Only a hint - the caller asks the user, never switches Series mode on by itself.
function Get-SeriesLikelihood {
    param([int[]]$DurationsSec = @())
    $result = [pscustomobject]@{ LooksLikeSeries = $false; EpisodeCount = 0; TypicalMinutes = 0; Reason = '' }
    $distinct = @($DurationsSec | Where-Object { $_ -ge 120 } | Sort-Object -Unique)
    $mid = @($distinct | Where-Object { $_ -ge 15 * 60 -and $_ -le 70 * 60 })
    if ($mid.Count -lt 3) { $result.Reason = "only $($mid.Count) title(s) of episode length"; return $result }

    $best = @()
    foreach ($anchor in $mid) {
        $group = @($mid | Where-Object { $_ -ge $anchor -and $_ -le $anchor * 1.15 })
        if ($group.Count -gt $best.Count) { $best = $group }
    }
    if ($best.Count -lt 3) { $result.Reason = "no 3 episode-length titles of a similar length"; return $result }

    $sum = ($best | Measure-Object -Sum).Sum
    $longOnes = @($distinct | Where-Object { $_ -gt 75 * 60 })
    foreach ($l in $longOnes) {
        if ($l -lt 0.7 * $sum -or $l -gt 1.3 * $sum) {
            $result.Reason = "a $([int]($l / 60))-min title that is not a play-all of the others (a film's main feature?)"
            return $result
        }
    }
    $sorted = @($best | Sort-Object)
    $result.LooksLikeSeries = $true
    $result.EpisodeCount = $best.Count
    $result.TypicalMinutes = [int][math]::Round($sorted[[int][math]::Floor($sorted.Count / 2)] / 60)
    $result.Reason = "$($best.Count) titles of about $($result.TypicalMinutes) min"
    return $result
}

# "No folder 'Erin Brokovich', but 'Erin Brockovich' exists - use it?" Returns the chosen
# folder name, or $null to keep the title as typed (Enter = use the first one shown).
function Read-NearMissFolderChoice {
    param([string]$Title, [string]$ParentDir, [string[]]$Folders, [scriptblock]$ReadInput = { param($p) Read-Host $p })
    Write-Host "`nThere is no folder `"$Title`" in $ParentDir, but one is spelled almost the same:" -ForegroundColor Yellow
    for ($i = 0; $i -lt $Folders.Count; $i++) { Write-Host "  [$($i + 1)] $($Folders[$i])" -ForegroundColor White }
    Write-Host "  Using it also uses its spelling for the file names (so it matches what you already have)." -ForegroundColor Gray
    Write-Host "  [N] No - it's a different title; make a new folder `"$Title`"" -ForegroundColor Gray
    while ($true) {
        $prompt = if ($Folders.Count -eq 1) { "Use `"$($Folders[0])`"? [Y]es / [N]o (Enter = Yes)" } else { "Folder (1-$($Folders.Count), Enter = 1) or N" }
        $answer = & $ReadInput $prompt
        if ($null -eq $answer) { return $null }   # end of input: keep the title as typed
        $a = "$answer".Trim().ToUpper()
        if ($a -eq '' -or $a -eq 'Y') { return $Folders[0] }
        if ($a -eq 'N') { return $null }
        if ($a -match '^\d+$' -and [int]$a -ge 1 -and [int]$a -le $Folders.Count) { return $Folders[[int]$a - 1] }
        Write-Host "Please answer Y, N$(if ($Folders.Count -gt 1) { ' or a number' })." -ForegroundColor Yellow
    }
}

# ---- Existing-folder check: does the target folder already hold this disc's titles? ----
# Video files in a title folder and its subfolders one level down (extras\ etc.), with
# length and size. -GetSeconds is injectable for tests; the default reads the length from
# Windows' property system (Get-VideoDurationSeconds, SeriesEpisodes.ps1).
function Get-FolderVideoFiles {
    param([string]$Folder, [scriptblock]$GetSeconds = { param($p) Get-VideoDurationSeconds -Path $p }, [int]$Max = 60)
    if (-not $Folder -or -not (Test-Path -LiteralPath $Folder -PathType Container)) { return @() }
    $exts = @('.mp4', '.mkv', '.m4v', '.avi', '.ts', '.m2ts')
    $root = (Get-Item -LiteralPath $Folder).FullName.TrimEnd('\')
    $files = @(Get-ChildItem -LiteralPath $Folder -File -Recurse -Depth 1 -ErrorAction SilentlyContinue |
        Where-Object { $exts -contains $_.Extension.ToLowerInvariant() -and -not $_.Name.StartsWith('._') } |
        Sort-Object @{ Expression = { $_.FullName.Split('\').Count } }, FullName | Select-Object -First $Max)
    return @($files | ForEach-Object {
        $secs = $null
        try { $secs = & $GetSeconds $_.FullName } catch {}
        [pscustomobject]@{ RelPath = $_.FullName.Substring($root.Length + 1); FullPath = $_.FullName; Seconds = $secs; Bytes = $_.Length }
    })
}

# Matches the disc's titles against existing files. Identical disc lengths collapse into
# one row with a Count (copy-protected DVDs repeat one title dozens of times). A file
# counts as the same title when its length is within max(3 s, 1%) - an encode keeps the
# title's running time. Each file matches at most one row, closest first. -DiscTitles takes
# { Seconds; Source } objects (Get-DiscTitleDurations -Detailed); -DiscSeconds bare lengths.
function Compare-DiscToFolder {
    param([int[]]$DiscSeconds = @(), [object[]]$DiscTitles = @(), [object[]]$Files = @(), [int]$MinSeconds = 120)
    $titles = if (@($DiscTitles).Count -gt 0) { @($DiscTitles) } else { @($DiscSeconds | ForEach-Object { [pscustomobject]@{ Seconds = [int]$_; Source = '' } }) }
    $groups = @($titles | Where-Object { $_.Seconds -ge $MinSeconds } | Group-Object Seconds | ForEach-Object {
        [pscustomobject]@{ Seconds = [int]$_.Name; Count = $_.Count; Source = "$($_.Group[0].Source)" } } | Sort-Object Seconds -Descending)
    $used = @{}
    $rows = foreach ($g in $groups) {
        $tol = [math]::Max(3, $g.Seconds * 0.01)
        $best = $null; $bestDiff = [double]::MaxValue
        foreach ($f in $Files) {
            if ($used.ContainsKey($f.FullPath) -or -not $f.Seconds) { continue }
            $diff = [math]::Abs([double]$f.Seconds - $g.Seconds)
            if ($diff -le $tol -and $diff -lt $bestDiff) { $best = $f; $bestDiff = $diff }
        }
        if ($best) { $used[$best.FullPath] = $true }
        [pscustomobject]@{ Seconds = $g.Seconds; Count = $g.Count; Source = $g.Source; Match = $best
                           DiffSeconds = $(if ($best) { [int]$bestDiff } else { $null }) }
    }
    return [pscustomobject]@{
        Rows      = @($rows)
        Unmatched = @($Files | Where-Object { -not $used.ContainsKey($_.FullPath) })
        Matched   = @($rows | Where-Object { $_.Match }).Count
    }
}

function Format-FileSize {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    return "{0:N0} MB" -f ($Bytes / 1MB)
}

# How close a match is, in words: "exact length" / "1 s apart" / "4 s apart".
function Format-MatchCloseness {
    param($DiffSeconds)
    if ($null -eq $DiffSeconds) { return "" }
    if ($DiffSeconds -eq 0) { return "exact length" }
    return "$DiffSeconds s apart"
}

# Prints the comparison two lines per disc title, in different colours:
#   #1  DISC   VTS_01 title 1                            2:05:55
#       DRIVE  Erin Brockovich-Feature.mp4               2:05:55   1.35 GB   ALREADY HAVE? exact length
# A title with no file of its length gets "DRIVE  -  ...  NEW - not on the drive". Then the
# folder's files that match nothing on this disc, and a one-line summary.
function Show-DiscFolderComparison {
    param([object]$Comparison, [string]$Folder, [switch]$NoDiscLengths)
    Write-Host "`n========================================" -ForegroundColor Yellow
    Write-Host "THIS TITLE'S FOLDER ALREADY EXISTS" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "Folder: $Folder" -ForegroundColor White
    $nameW = 44
    $line = { param($tag, $name, $len, $size) "{0,-4}{1,-7}{2,-$nameW} {3,8} {4,10}" -f $tag, $name[0], (Get-ShortText $name[1] $nameW), $len, $size }
    if ($NoDiscLengths) {
        Write-Host "(This disc's title lengths could not be read, so there is no comparison - files only.)" -ForegroundColor Gray
    } else {
        Write-Host ""
        $n = 0
        foreach ($r in $Comparison.Rows) {
            $n++
            $src = if ($r.Source) { $r.Source } else { "title $n" }
            if ($r.Count -gt 1) { $src += " (x$($r.Count), same length)" }
            Write-Host ("  " + (& $line "#$n" @('DISC', $src) (Format-SeriesDuration $r.Seconds) '')) -ForegroundColor Cyan
            if ($r.Match) {
                Write-Host ("  " + (& $line '' @('DRIVE', $r.Match.RelPath) (Format-SeriesDuration $r.Match.Seconds) (Format-FileSize $r.Match.Bytes))) -ForegroundColor Magenta -NoNewline
                Write-Host "   ALREADY HAVE? " -ForegroundColor Yellow -NoNewline
                Write-Host (Format-MatchCloseness $r.DiffSeconds) -ForegroundColor DarkYellow
            } else {
                Write-Host ("  " + (& $line '' @('DRIVE', '-') '' '')) -ForegroundColor DarkGray -NoNewline
                Write-Host "   NEW - not on the drive" -ForegroundColor Green
            }
        }
    }
    $others = @($Comparison.Unmatched)
    if ($others.Count -gt 0) {
        Write-Host "`n  $(if ($NoDiscLengths) { 'Files in the folder:' } else { 'On the drive but not on this disc:' })" -ForegroundColor Gray
        foreach ($f in $others) {
            Write-Host ("  " + (& $line '' @('DRIVE', $f.RelPath) (Format-SeriesDuration $f.Seconds) (Format-FileSize $f.Bytes))) -ForegroundColor Gray
        }
    }
    if (-not $NoDiscLengths) {
        $newCount = @($Comparison.Rows | Where-Object { -not $_.Match }).Count
        $total = @($Comparison.Rows).Count
        $color = if ($newCount -eq 0) { 'Yellow' } else { 'Green' }
        Write-Host "`n  $($Comparison.Matched) of $total title(s) on this disc match a file you already have (same length); $newCount new." -ForegroundColor $color
        if ($newCount -eq 0 -and $total -gt 0) { Write-Host "  Nothing new on this disc - [A] aborts without ripping." -ForegroundColor Yellow }
    }
}
# What to do about an existing folder. Returns 'continue', 'abort', or an edition label
# (string) for a different version of the film. O opens the suspected duplicates (or the
# folder, when there are many) so they can be checked, then asks again.
function Read-ExistingFolderChoice {
    param([object]$Comparison, [string]$Folder,
        [scriptblock]$ReadInput = { param($p) Read-Host $p },
        # Opens File Explorer, not the media player: a folder as itself, a file with
        # explorer /select so it is highlighted in its folder
        [scriptblock]$OpenPath = { param($p)
            if (Test-Path -LiteralPath $p -PathType Container) { Start-Process explorer.exe -ArgumentList "`"$p`"" }
            else { Start-Process explorer.exe -ArgumentList "/select,`"$p`"" } })
    while ($true) {
        Write-Host ""
        Write-Host "  [Enter] Continue as planned (nothing is overwritten; a same-name file gets -1 added)" -ForegroundColor White
        Write-Host "  [O]     Show the suspected duplicates in File Explorer" -ForegroundColor White
        Write-Host "  [E]     This is a different version/edition - rip it under its own name" -ForegroundColor White
        Write-Host "  [A]     Abort (nothing ripped)" -ForegroundColor Gray
        $answer = & $ReadInput "Choice"
        if ($null -eq $answer) { return 'abort' }   # end of input never silently rips
        switch ("$answer".Trim().ToUpper()) {
            '' { return 'continue' }
            'A' { return 'abort' }
            'O' {
                $toOpen = @($Comparison.Rows | Where-Object { $_.Match } | ForEach-Object { $_.Match.FullPath })
                if ($toOpen.Count -eq 0) { $toOpen = @($Comparison.Unmatched | ForEach-Object { $_.FullPath }) }
                if ($toOpen.Count -eq 0) {
                    Write-Host "Opening $Folder in File Explorer" -ForegroundColor Gray
                    & $OpenPath $Folder
                } else {
                    # One Explorer window per folder (the film's folder, extras\), with its
                    # first suspected duplicate highlighted
                    foreach ($grp in @($toOpen | Group-Object { Split-Path -Parent $_ })) {
                        $others = $grp.Count - 1
                        Write-Host "Showing $($grp.Group[0]) in File Explorer$(if ($others -gt 0) { " (+$others more in that folder)" })" -ForegroundColor Gray
                        & $OpenPath $grp.Group[0]
                    }
                }
            }
            'E' {
                $label = "$(& $ReadInput "Edition name, e.g. Blu-ray, Director's Cut, Special Edition (blank to go back)")".Trim()
                if ($label) { return $label }
            }
            default { Write-Host "Please answer Enter, O, E or A." -ForegroundColor Yellow }
        }
    }
}

function Format-ScanElapsed {
    param([TimeSpan]$Span)
    return ("{0}:{1:00}" -f [int][math]::Floor($Span.TotalMinutes), $Span.Seconds)
}

function Get-DiscInfo {
    param([string]$DiscSource)

    try {
        $scan = Invoke-MakeMkvInfoWithStatus -DiscSource $DiscSource
        if (-not $scan) { return $null }
        if ($scan.ExitCode -ne 0) {
            Write-Host "WARNING: MakeMKV info query failed (exit code $($scan.ExitCode))" -ForegroundColor Yellow
            return $null
        }
        $output = $scan.Lines

        $discType = $null
        $discName = $null
        $volumeLabel = $null
        $titles = @()

        foreach ($line in $output) {
            # Skip ErrorRecord objects from stderr, only process string output
            if ($line -is [System.Management.Automation.ErrorRecord]) { continue }
            # Trim whitespace and \r to handle Windows line endings
            $lineStr = "$line".Trim()
            # CINFO:1 = disc type
            if ($lineStr -match '^CINFO:1,\d+,"(.+)"') {
                $discType = $Matches[1]
            }
            # CINFO:2 = disc name (best title source)
            elseif ($lineStr -match '^CINFO:2,\d+,"(.+)"') {
                $discName = $Matches[1]
            }
            # CINFO:32 = volume label (fallback)
            elseif ($lineStr -match '^CINFO:32,\d+,"(.+)"') {
                $volumeLabel = $Matches[1]
            }
            # TINFO:n,9 = duration per title
            elseif ($lineStr -match '^TINFO:(\d+),9,\d+,"(.+)"') {
                $titleIdx = [int]$Matches[1]
                while ($titles.Count -le $titleIdx) { $titles += @(@{ Duration = ""; Chapters = 0; Size = 0 }) }
                $titles[$titleIdx].Duration = $Matches[2]
            }
            # TINFO:n,8 = chapter count per title
            elseif ($lineStr -match '^TINFO:(\d+),8,\d+,"(\d+)"') {
                $titleIdx = [int]$Matches[1]
                while ($titles.Count -le $titleIdx) { $titles += @(@{ Duration = ""; Chapters = 0; Size = 0 }) }
                $titles[$titleIdx].Chapters = [int]$Matches[2]
            }
            # TINFO:n,11 = size in bytes per title
            elseif ($lineStr -match '^TINFO:(\d+),11,\d+,"(\d+)"') {
                $titleIdx = [int]$Matches[1]
                while ($titles.Count -le $titleIdx) { $titles += @(@{ Duration = ""; Chapters = 0; Size = 0 }) }
                $titles[$titleIdx].Size = [long]$Matches[2]
            }
        }

        # Use disc name if available, fall back to volume label
        if (-not $discName) { $discName = $volumeLabel }

        if (-not $discName -and -not $discType) {
            Write-Host "WARNING: Could not parse disc info from MakeMKV output" -ForegroundColor Yellow
            return $null
        }

        return @{
            DiscType = $discType
            DiscName = $discName
            VolumeLabel = $volumeLabel
            Titles = $titles
        }
    } catch {
        Write-Host "WARNING: Disc info query failed: $($_.Exception.Message)" -ForegroundColor Yellow
        return $null
    }
}

function Clean-DiscName {
    param([string]$RawName)

    $cleaned = $RawName

    # Extract season hint before cleaning
    $seasonHint = 0
    if ($cleaned -match '(?i)S(\d{1,2})(?:E\d|D\d|\b)') {
        $seasonHint = [int]$Matches[1]
    } elseif ($cleaned -match '(?i)Season[\s._]?(\d{1,2})') {
        $seasonHint = [int]$Matches[1]
    }

    # Extract disc hint before cleaning
    $discHint = 0
    if ($cleaned -match '(?i)D(\d{1,2})(?:\b|_)') {
        $discHint = [int]$Matches[1]
    } elseif ($cleaned -match '(?i)Disc[\s._]?(\d{1,2})') {
        $discHint = [int]$Matches[1]
    }

    # Strip known suffixes
    $cleaned = $cleaned -replace '(?i)_D\d+', ''
    $cleaned = $cleaned -replace '(?i)_WS$', ''
    $cleaned = $cleaned -replace '(?i)_FS$', ''
    $cleaned = $cleaned -replace '(?i)_SE$', ''
    $cleaned = $cleaned -replace '(?i)_CE$', ''
    $cleaned = $cleaned -replace '(?i)_DISC\d+', ''
    $cleaned = $cleaned -replace '(?i)S\d{1,2}D\d{1,2}', ''
    $cleaned = $cleaned -replace '(?i)Season[\s._]?\d+', ''
    $cleaned = $cleaned -replace '(?i)Disc[\s._]?\d+', ''

    # Replace underscores with spaces
    $cleaned = $cleaned -replace '_', ' '

    # Drop characters a folder name cannot hold, e.g. the brackets in <HISTORY_OF_DAVID_COPPERFIELD>
    $cleaned = $cleaned -replace '[<>:"/\\|?*]', ' '

    # Collapse multiple spaces and trim
    $cleaned = ($cleaned -replace '\s+', ' ').Trim()

    # Mastering codes: picture format / TV standard / region, e.g. MICHAEL_COLLINS_B_16X9LB_PAL_1.
    # Everything from the first such code (after the title's first word) is dropped, plus a
    # lone letter or number just before it ("B" = a version/side code) when at least two
    # title words are left - so "PLAN_B_PAL" keeps "Plan B" and "OCEANS_11_PAL" keeps 11.
    $formatCode = '^(?i)(PAL|NTSC|SECAM|(16X9|4X3|169|43)(LB|WS|FS|ANA)?|LB|ANA|ANAMORPHIC|WIDESCREEN|FULLSCREEN|R[0-8]|REGION[0-8]?|DVD[59]?|DL)$'
    $words = @($cleaned -split ' ' | Where-Object { $_ })
    $cut = -1
    for ($i = 1; $i -lt $words.Count; $i++) { if ($words[$i] -match $formatCode) { $cut = $i; break } }
    if ($cut -gt 0) {
        $words = @($words[0..($cut - 1)])
        while ($words.Count -gt 2 -and $words[-1] -match '^([A-Za-z]|\d{1,2})$') { $words = @($words[0..($words.Count - 2)]) }
        $cleaned = $words -join ' '
    }

    # Title case
    $cleaned = (Get-Culture).TextInfo.ToTitleCase($cleaned.ToLower())

    return @{
        CleanedTitle = $cleaned
        SeasonHint = $seasonHint
        DiscHint = $discHint
    }
}

# Given the parsed MakeMKV drive list, resolves the SINGLE entry that matches both the
# disc:N index AND the target drive letter. Index alone is not guaranteed unique: a drive that
# reconnects mid-session can appear in MakeMKV's own list twice under the same index - once
# keyed by drive letter, once by raw device path (e.g. \Device\CdRom3) - seen live on a flaky
# USB DVD drive. Matching on index alone can then silently return more than one object, and
# PowerShell string interpolation joins every property from all of them with a space (e.g. a
# drive name doubled up in the "Using disc:N (...)" confirmation line).
function Select-MatchedDrive {
    param(
        [array]$DrvLines,
        [int]$MatchedIndex,
        [string]$DriveLetter
    )
    $matched = $DrvLines | Where-Object { $_.Index -eq $MatchedIndex -and $_.Letter -eq $DriveLetter } | Select-Object -First 1
    if (-not $matched) {
        # Shouldn't normally happen ($MatchedIndex is expected to have come from a Letter match
        # in the caller), but fall back to the first same-index entry rather than return nothing.
        $matched = $DrvLines | Where-Object { $_.Index -eq $MatchedIndex } | Select-Object -First 1
    }
    return $matched
}

# Polls a started Process until it exits or the timeout elapses, killing it on timeout. A plain
# `&` invocation (or a bare Start()) has no timeout mechanism of its own; this is what stops an
# external process - MakeMKV's own drive probe, specifically - from hanging the whole script
# indefinitely when a physical drive is malfunctioning. Returns $true if the process exited on
# its own within the timeout, $false if it had to be killed.
function Wait-ProcessWithTimeout {
    param(
        [System.Diagnostics.Process]$Process,
        [double]$TimeoutSec,
        # Optional: called with the whole seconds waited so far, once per second (a countdown)
        [scriptblock]$OnTick = $null
    )
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $lastTick = 0
    while (-not $Process.HasExited -and $sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        Start-Sleep -Milliseconds 250
        $secs = [int][math]::Floor($sw.Elapsed.TotalSeconds)
        if ($OnTick -and $secs -gt $lastTick) { $lastTick = $secs; & $OnTick $secs }
    }
    if (-not $Process.HasExited) {
        try { $Process.Kill() } catch {}
        return $false
    }
    return $true
}

# ---- MakeMKV drive-list cache (%TEMP%\makemkv-drive-cache.txt, 5-minute TTL) ----
# The file is shared by every checkout and run on this machine. On 2026-11-22 a test run
# against a fake makemkvcon cached its fake drive list ("Z: FAKE DRIVE"), and the user's
# real run a minute later failed "Drive D: not found". So: only output from a real
# makemkvcon(64).exe is cached, and the first line records which makemkvcon wrote it - a
# cache from any other path (or an old one without the line) is ignored.
function Get-DriveCacheHeader {
    param([string]$MakeMkvPath)
    return "# makemkvcon: $MakeMkvPath"
}

function Test-CacheableMakeMkvPath {
    param([string]$MakeMkvPath)
    if (-not $MakeMkvPath) { return $false }
    return ((Split-Path $MakeMkvPath -Leaf) -match '^(?i)makemkvcon(64)?\.exe$')
}

# The cached drive-list lines, or $null when there is no usable cache (missing, older than
# the TTL, or written by a different makemkvcon). -Now is a seam for tests.
function Read-DriveCache {
    param([string]$CacheFile, [string]$MakeMkvPath, [double]$TtlMinutes = 5, [datetime]$Now = (Get-Date))
    if (-not (Test-Path -LiteralPath $CacheFile)) { return $null }
    if (($Now - (Get-Item -LiteralPath $CacheFile).LastWriteTime).TotalMinutes -ge $TtlMinutes) { return $null }
    $lines = @(Get-Content -LiteralPath $CacheFile)
    if ($lines.Count -lt 2 -or $lines[0] -ne (Get-DriveCacheHeader $MakeMkvPath)) { return $null }
    return ,@($lines[1..($lines.Count - 1)])
}

# Writes the cache, but only for a real makemkvcon and a clean enumeration (no MSG:2003 read
# errors - a drive that errors may be missing or wrong in the DRV: list). Returns why not, or "".
function Write-DriveCache {
    param([string]$CacheFile, [string]$MakeMkvPath, [object[]]$Lines)
    if (-not (Test-CacheableMakeMkvPath $MakeMkvPath)) { return "not a real makemkvcon ($MakeMkvPath)" }
    if (@($Lines | Where-Object { "$_".Trim() -match '^MSG:2003' }).Count -gt 0) { return "read errors" }
    @(Get-DriveCacheHeader $MakeMkvPath) + @($Lines) | Set-Content -LiteralPath $CacheFile -Force
    return ""
}

# MakeMKV's own signature for the drive vanishing mid-rip (USB cable knocked out, hub reset,
# disc ejected): Windows reports STATUS_DEVICE_NOT_CONNECTED, or "device which does not
# exist". Shared by Step 1's pause-and-retry loop and its final error analysis.
function Test-MakeMkvDriveDisconnected {
    param([string]$OutputText)
    return ($OutputText -match "STATUS_DEVICE_NOT_CONNECTED" -or $OutputText -match "device (which )?does not exist")
}

# Finds MakeMKV's disc:N index for a drive letter in `makemkvcon -r info disc:9999` output.
# Needed again after a drive is unplugged and reconnected mid-rip, because Windows/MakeMKV can
# re-enumerate it under a different index (and the 5-minute drive cache is stale by then).
# Returns -1 when the letter is not listed. Empty slots (flag 256+) are skipped, like the
# startup lookup does.
function Get-MakeMkvDriveIndexFromOutput {
    param(
        [string[]]$Lines,
        [string]$DriveLetter
    )
    foreach ($line in $Lines) {
        if ("$line".Trim() -match '^DRV:(\d+),(\d+),\d+,\d+,"[^"]*","[^"]*","([^"]*)"') {
            if ([int]$Matches[2] -lt 256 -and $Matches[3] -eq $DriveLetter) {
                return [int]$Matches[1]
            }
        }
    }
    return -1
}

# Re-queries MakeMKV's drive list (bounded by Wait-ProcessWithTimeout, same as the startup
# lookup) and returns the drive letter's current disc:N index, or -1 if the query hung,
# failed, or the drive is not listed.
function Find-MakeMkvDriveIndex {
    param(
        [string]$MakeMkvPath,
        [string]$DriveLetter,
        [double]$TimeoutSec = 60
    )
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo.FileName = $MakeMkvPath
    $p.StartInfo.Arguments = "-r info disc:9999"
    $p.StartInfo.UseShellExecute = $false
    $p.StartInfo.RedirectStandardOutput = $true
    $p.StartInfo.RedirectStandardError = $false
    $p.StartInfo.CreateNoWindow = $true
    try { $p.Start() | Out-Null } catch { return -1 }
    if (-not (Wait-ProcessWithTimeout -Process $p -TimeoutSec $TimeoutSec)) { return -1 }
    $lines = @($p.StandardOutput.ReadToEnd() -split "`r?`n")
    return Get-MakeMkvDriveIndexFromOutput -Lines $lines -DriveLetter $DriveLetter
}

# Gets the user's attention when the drive drops out mid-rip: three beeps plus a Windows
# tray notification, since a rip is usually left running unattended. Best effort - every part
# is wrapped so a missing console/notification area never turns a recoverable pause into a
# crash. Returns the tray icon (or $null) so the caller can dispose it once answered; disposing
# straight away would take the notification down with it.
function Send-DriveDisconnectAlert {
    param([string]$Title, [string]$Message)
    for ($i = 0; $i -lt 3; $i++) {
        try { [console]::Beep(880, 300) } catch {}
    }
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $icon = New-Object System.Windows.Forms.NotifyIcon
        $icon.Icon = [System.Drawing.SystemIcons]::Warning
        $icon.Visible = $true
        $icon.ShowBalloonTip(30000, $Title, $Message, [System.Windows.Forms.ToolTipIcon]::Warning)
        return $icon
    } catch {
        return $null
    }
}

# Pauses Step 1 after the drive disconnected mid-rip until the user has fixed it. Returns
# $true to retry the rip, $false to abort (which falls through to the normal failure report).
# When the drive letter is known, "R" is only accepted once Windows sees a readable disc in it
# again - retrying while it is still unplugged would just fail the same way. End of input
# (closed stdin) counts as abort, matching rename-series' confirmation prompt.
function Wait-DriveReconnect {
    param(
        [string]$DriveLetter,
        [bool]$CheckDriveLetter = $true,
        [scriptblock]$IsMediaReady = { param($Root) try { (New-Object System.IO.DriveInfo $Root).IsReady } catch { $false } }
    )
    $root = ($DriveLetter.TrimEnd('\').TrimEnd(':')) + ":\"
    while ($true) {
        $answer = Read-Host "[R] Retry once the drive is reconnected and the disc is seated / [A] Abort"
        if ($null -eq $answer) { return $false }
        switch ($answer.Trim().ToUpperInvariant()) {
            'R' {
                if (-not $CheckDriveLetter -or (& $IsMediaReady $root)) { return $true }
                Write-Host "Drive $DriveLetter still has no readable disc - reconnect it, reseat the disc, wait for Windows to pick it up, then press R again." -ForegroundColor Yellow
            }
            'A' { return $false }
            default { Write-Host "Please enter R or A." -ForegroundColor Yellow }
        }
    }
}

# Windows-side fallback for the disc's volume label. MakeMKV's DRV: line leaves the disc
# name empty for some drives (reproducibly so on the USB DVD units here), but Windows still
# reports the label fine. Returns "" when the drive has no letter (i.e. under -DriveIndex),
# no media, or the query fails - callers treat "" as "no name available".
function Get-DiscVolumeLabel {
    param([string]$DriveLetter)

    if (-not $DriveLetter) { return "" }
    $letter = $DriveLetter.TrimEnd(':', '\')
    if ($letter.Length -ne 1) { return "" }

    try {
        # Get-OpticalDriveMedia (Load-Config.ps1) is a bounded Win32_LogicalDisk call. The old
        # Win32_CDROMDrive query asked every drive's hardware: a half-disconnected drive hung
        # it for minutes, and a drive MakeMKV is ripping slows it to 13-25 s (2026-11-29).
        $vol = Get-OpticalDriveMedia |
            Where-Object { $_.Drive -eq "${letter}:" } |
            Select-Object -First 1
        if ($vol -and $vol.MediaLoaded -and $vol.VolumeName) { return $vol.VolumeName }
    } catch {
        # Non-fatal: episode naming is a convenience, never a reason to fail a rip.
        Write-Log "Volume label lookup failed for ${letter}: $($_.Exception.Message)"
    }
    return ""
}

# Is there a readable disc in the drive? 2026-11-27: D: was empty, MakeMKV still listed the
# drive (it lists drives, not discs), its scan found 0 titles, and auto-discovery went on to
# offer title searches. Waits up to -WaitSec for a disc that is still spinning up, then:
#   'ok'         - a disc Windows can read (any type)
#   'empty'      - Windows says no media is loaded
#   'unreadable' - media loaded (or unknown) but Windows cannot read it (damaged disc?)
# -GetDiscType, -GetMediaLoaded ($true / $false / $null = unknown) and -Sleep are test seams.
function Get-DriveDiscState {
    param(
        [string]$DriveLetter,
        [int]$WaitSec = 15,
        [scriptblock]$GetDiscType = { param($l) Get-DiscTypeLabel -DriveLetter $l },
        [scriptblock]$GetMediaLoaded = { param($l) Test-DriveMediaLoaded -DriveLetter $l },
        [scriptblock]$Sleep = { Start-Sleep -Seconds 1 },
        [scriptblock]$OnWait = { param($l, $s) Write-Host "Waiting up to $s s for $l to read the disc..." -ForegroundColor Gray }
    )
    if ("$(& $GetDiscType $DriveLetter)") { return 'ok' }
    # Clearly empty: no point waiting
    $media = & $GetMediaLoaded $DriveLetter
    if ($media -eq $false) { return 'empty' }
    & $OnWait $DriveLetter $WaitSec
    for ($i = 0; $i -lt $WaitSec; $i++) {
        & $Sleep
        if ("$(& $GetDiscType $DriveLetter)") { return 'ok' }
    }
    $media = & $GetMediaLoaded $DriveLetter
    if ($media -eq $false) { return 'empty' }
    return 'unreadable'
}

# Windows' own "is a disc in the drive" flag: $true / $false, or $null when it cannot be read.
function Test-DriveMediaLoaded {
    param([string]$DriveLetter)
    $letter = "$DriveLetter".TrimEnd(':', '\')
    if ($letter.Length -ne 1) { return $null }
    try {
        $d = Get-OpticalDriveMedia | Where-Object { $_.Drive -eq "${letter}:" } | Select-Object -First 1
        if ($d) { return [bool]$d.MediaLoaded }
    } catch {
        Write-Log "MediaLoaded lookup failed for ${letter}: $($_.Exception.Message)"
    }
    return $null
}

# Determines what kind of disc is in a drive - Audio CD, Blu-ray, DVD-Video, or a data
# disc (CD-ROM/DVD-ROM/BD-ROM, sized by capacity as a rough hint) - independent of
# MakeMKV, so it can be shown for every drive in the listing below, not just the one
# about to be ripped. Best-effort only, like Get-DiscVolumeLabel above: never throws,
# and a failure/no-media case just returns "" so callers show nothing rather than guess.
# True when a -title run should ask "Rip in Blu-ray mode?": a title was given (so discovery,
# which switches Blu-ray on by itself, did not run), -Bluray was not passed, the drive letter
# can be trusted, and the disc has a BDMV folder. -DiscType is a scriptblock so the disc is
# only looked at when the cheap checks pass.
function Test-ShouldAskBluray {
    param([switch]$TitleGiven, [switch]$Bluray, [switch]$LetterTrusted, [scriptblock]$DiscType)
    if (-not $TitleGiven -or $Bluray -or -not $LetterTrusted -or -not $DiscType) { return $false }
    return ("$(& $DiscType)" -eq 'Blu-ray')
}
function Get-DiscTypeLabel {
    param([string]$DriveLetter)

    if (-not $DriveLetter) { return "" }
    $letter = $DriveLetter.TrimEnd(':', '\')
    if ($letter.Length -ne 1) { return "" }

    # Audio CD has no real filesystem - Windows always reports the generic literal
    # volume label "Audio CD" for one, which Get-DiscVolumeLabel above already surfaces
    # via its own bounded WMI query, so this reuses that instead of repeating it.
    $volName = Get-DiscVolumeLabel -DriveLetter $letter
    if ($volName -eq 'Audio CD') { return "Audio CD" }

    $root = "${letter}:\"
    try {
        if (-not (Test-Path $root -ErrorAction Stop)) { return "" }
    } catch {
        return ""
    }
    if (Test-Path (Join-Path $root "BDMV") -ErrorAction SilentlyContinue) { return "Blu-ray" }
    if (Test-Path (Join-Path $root "VIDEO_TS") -ErrorAction SilentlyContinue) { return "DVD-Video" }

    # Readable filesystem, no video-disc folder structure - a data disc. Capacity is a
    # rough hint at the physical format (CD/DVD/BD-sized), not a guarantee - a
    # near-empty or multi-session disc can mislead this, so it's labelled accordingly
    # rather than stated as fact.
    try {
        $driveInfo = [System.IO.DriveInfo]::new($root)
        if ($driveInfo.IsReady) {
            $sizeGB = $driveInfo.TotalSize / 1GB
            if ($sizeGB -lt 1) { return "Data disc (CD-ROM-sized)" }
            elseif ($sizeGB -lt 10) { return "Data disc (DVD-ROM-sized)" }
            else { return "Data disc (BD-ROM-sized)" }
        }
    } catch { }
    return "Data disc"
}

# Works out the episode title for each file on a genre-series disc.
# Precedence: explicit -EpisodeNames, then the cleaned disc label (only when the disc
# yielded exactly one episode - one label cannot name several files), then nothing.
# Returns an array the same length as $FileCount; "" means "number this one only".
function Resolve-EpisodeNames {
    param(
        [int]$FileCount,
        [string[]]$Supplied = @(),
        [string]$DiscLabel = ""
    )

    # Every return uses the unary comma. Without it PowerShell unrolls a one-element
    # array into a bare string on return, and the caller's [0] would then index the
    # string and hand back its first character as the episode name.
    $names = @(for ($i = 0; $i -lt $FileCount; $i++) { "" })
    if ($FileCount -le 0) { return ,$names }

    if ($Supplied -and $Supplied.Count -gt 0) {
        for ($i = 0; $i -lt $FileCount -and $i -lt $Supplied.Count; $i++) {
            $names[$i] = "$($Supplied[$i])".Trim()
        }
        return ,$names
    }

    if ($FileCount -eq 1 -and $DiscLabel) {
        # Reuse Clean-DiscName so labels normalise the same way everywhere:
        # underscores to spaces, whitespace collapsed, title case.
        $cleaned = (Clean-DiscName -RawName $DiscLabel).CleanedTitle
        # Generic labels are worse than no name at all.
        if ($cleaned -and $cleaned -notmatch '(?i)^(dvd.?video|disc|blank|untitled)$') {
            $names[0] = $cleaned
        }
    }
    return ,$names
}

# Builds the final episode filename. Jellyfin's documented pattern is
# "Series - S01E04 - Episode Name", so the separator is " - " when a name is present.
# With no name the existing "<title>-E04.ext" shape is kept unchanged.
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

# ========== TITLE SUGGESTIONS ==========
# Without -title, the title is inferred from the disc: TheDiscDB (exact match on the
# disc's content hash, no key needed), the disc label MakeMKV/Windows report, a TMDb
# search (needs the TMDb key) and IMDb's suggestion feed (no key; gives IMDb ids and
# years). Candidates are merged into one numbered menu. With -title,
# the disc label is only compared against it as a sanity check - no prompt, no network.

# Comparison key for two titles: case, punctuation, "&" vs "and" and a leading "The"
# are ignored, so "SLOW_DANCE", "Slow Dance" and "The Slow Dance" all compare equal.
function ConvertTo-TitleKey {
    param([string]$Title)
    $k = "$Title".ToLowerInvariant() -replace '&', ' and '
    $k = ($k -replace '[^\p{L}\p{Nd}]+', ' ').Trim()
    $k = $k -replace '^the\s+', ''
    return ($k -replace '\s+', '')
}

# True for labels that say nothing about the content (authoring defaults, bare numbers).
function Test-GenericDiscLabel {
    param([string]$Label)
    $k = ConvertTo-TitleKey $Label
    return (-not $k) -or ($k -match '^(dvd(video)?|disc\d*|blank|bdrom|bluray|bdmv|videots|logicalvolumeid|volume\d*|newvolume|untitled|cdrom|audiocd|\d+)$')
}

# The command that rips this disc with ripaudio instead, for an audio CD put in by
# mistake. Uses the sibling ripaudio checkout when there is one (repos side by side),
# otherwise just the script name. -OutputDrive only when the user gave one, like the
# continue-rip command.
function Get-RipAudioCommand {
    param([string]$DriveLetter, [string]$OutputDrive = "", [string]$RipAudioDir = "")
    $cmdArgs = "-Drive $($DriveLetter.TrimEnd(':', '\').ToUpper())"
    if ($OutputDrive) { $cmdArgs += " -OutputDrive $($OutputDrive.TrimEnd(':', '\').ToUpper())" }
    if ($RipAudioDir) { return "cd `"$RipAudioDir`"; .\rip-audio.ps1 $cmdArgs" }
    return ".\rip-audio.ps1 $cmdArgs"
}

# The other drives (from the MakeMKV drive listing) that hold a disc and are not busy,
# with the same disc type tag the listing shows - offered as "[D] Use a different drive"
# when the chosen drive turns out to hold the wrong disc. -GetDiscType is a seam for tests.
function Get-OtherDiscDrives {
    param([object[]]$DrvLines = @(), [string]$CurrentLetter = "", [scriptblock]$GetDiscType = { param($l) Get-DiscTypeLabel -DriveLetter $l })
    $current = "$CurrentLetter".TrimEnd(':', '\').ToUpper()
    return @(foreach ($d in @($DrvLines)) {
        if (-not $d -or -not $d.Letter -or $d.Busy) { continue }
        $letter = "$($d.Letter)".TrimEnd(':', '\').ToUpper()
        if ($letter -eq $current) { continue }
        $type = & $GetDiscType "${letter}:"
        if (-not $type) { continue }
        [pscustomobject]@{ Letter = "${letter}:"; DiscName = "$($d.DiscName)"; DiscType = $type }
    })
}

# Optical drives as Windows sees them, shaped like the MakeMKV drive listing's rows
# (Letter, DiscName, Busy) so Get-OtherDiscDrives works on either. Used before MakeMKV is
# asked anything. Get-OpticalDriveMedia (Load-Config.ps1) stays fast while another drive is
# being ripped (Win32_CDROMDrive timed out then, so this returned nothing and a DVD in G:
# went unseen, 2026-11-29). -Devices is a seam for tests.
function Get-WindowsOpticalDrives {
    param([object[]]$Devices = $null)
    try {
        if ($null -eq $Devices) { $Devices = @(Get-OpticalDriveMedia) }
    } catch {
        return @()
    }
    $rows = @(foreach ($d in @($Devices)) {
        if (-not $d -or "$($d.Drive)" -notmatch '^[A-Za-z]:$') { continue }
        $name = if ($d.MediaLoaded -and $d.VolumeName) { "$($d.VolumeName)" } else { "" }
        [pscustomobject]@{ Letter = "$($d.Drive)".ToUpper(); Name = "$($d.Name)"; DiscName = $name; Busy = $false }
    })
    return @($rows | Sort-Object Letter)
}

# Drive letters claimed by a rip-audio.ps1 window (ripaudio 2026-11-27): it writes
# %LOCALAPPDATA%\RipTools\drive-claims\<letter>.claim the moment it picks a drive, long
# before cyanrip starts, and removes it when it ends. A claim counts only while its owner
# process is alive with the same start time (a reused process id is not the owner).
# -Dir and -GetStamp are seams for tests.
function Get-RipDriveClaimLetters {
    param(
        [string]$Dir = (Join-Path $env:LOCALAPPDATA 'RipTools\drive-claims'),
        [scriptblock]$GetStamp = { param($id) try { (Get-Process -Id $id -ErrorAction Stop).StartTime.ToString('o') } catch { $null } }
    )
    if (-not (Test-Path -LiteralPath $Dir)) { return @() }
    $letters = @(foreach ($f in @(Get-ChildItem -LiteralPath $Dir -Filter '*.claim' -File -ErrorAction SilentlyContinue)) {
        $c = @{}
        foreach ($line in @(Get-Content -LiteralPath $f.FullName -ErrorAction SilentlyContinue)) {
            if ($line -match '^(\w+)=(.*)$') { $c[$Matches[1]] = $Matches[2] }
        }
        $ownerId = 0
        if (-not [int]::TryParse("$($c.Pid)", [ref]$ownerId)) { continue }
        $stamp = & $GetStamp $ownerId
        if ($stamp -and $stamp -eq $c.ProcessStart -and $f.BaseName -match '^[A-Za-z]$') { "$($f.BaseName.ToUpper()):" }
    })
    return @($letters | Sort-Object -Unique)
}

# Drive letters a running cyanrip (ripaudio) is ripping from, from each cyanrip command
# line's "-d X:" (case-sensitive: "-D" is cyanrip's output folder). Seen live 2026-11-22:
# the music offer picked D: while ripaudio was ripping D:, and ripaudio then stopped with
# "D: is busy" although G: held a free audio CD. -CommandLines is a seam for tests.
function Get-CyanripBusyDrives {
    param([string[]]$CommandLines = $null)
    if ($null -eq $CommandLines) {
        try {
            $CommandLines = @(Get-CimInstance Win32_Process -Filter "Name = 'cyanrip.exe'" -ErrorAction Stop -OperationTimeoutSec 5 | ForEach-Object { "$($_.CommandLine)" })
        } catch {
            return @()
        }
    }
    $letters = @(foreach ($c in $CommandLines) {
        if ("$c" -cmatch '(?:^|\s)-d\s+"?([A-Za-z]):?') { "$($Matches[1].ToUpper()):" }
    })
    return @($letters | Sort-Object -Unique)
}

# Describes running makemkvcon processes: Active = the process that started it (the rip
# script's PowerShell) is still alive, so it is a rip in progress, not a Ctrl+C leftover.
# What = "saving disc:1 to C:\Video\X\Disc1" from its command line. -Processes / -AliveIds
# are seams for tests (objects with ProcessId, ParentProcessId, CommandLine).
function Get-MakeMkvProcessInfo {
    param([int[]]$Ids, [object[]]$Processes = $null, [int[]]$AliveIds = $null)
    if ($null -eq $Processes) {
        $Processes = @(foreach ($id in $Ids) {
            try { Get-CimInstance Win32_Process -Filter "ProcessId = $id" -OperationTimeoutSec 5 -ErrorAction Stop } catch { }
        })
    }
    if ($null -eq $AliveIds) { $AliveIds = @(Get-Process -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) }
    return @(foreach ($p in $Processes) {
        if (-not $p) { continue }
        $cmd = "$($p.CommandLine)"
        $what = if ($cmd -match '\smkv\s+(disc:\d+)\s+\S+\s+"?([^"]+?)"?(\s+--|\s*$)') { "saving $($Matches[1]) to $($Matches[2])" }
            elseif ($cmd -match '\sinfo\s+(disc:\d+)') { "reading $($Matches[1])" }
            elseif ($cmd) { $cmd } else { "makemkvcon" }
        [pscustomobject]@{ Id = [int]$p.ProcessId; Active = ($AliveIds -contains [int]$p.ParentProcessId); What = $what }
    })
}

# Running MakeMKV rips ("mkv disc:N all <dir>"), as Index + OutDir. A Ctrl+C leftover still
# holds its drive, so it counts too. -CommandLines is a seam for tests.
function Get-MakeMkvRips {
    param([string[]]$CommandLines = $null)
    if ($null -eq $CommandLines) {
        try {
            $CommandLines = @(Get-CimInstance Win32_Process -Filter "Name like 'makemkvcon%'" -ErrorAction Stop -OperationTimeoutSec 5 | ForEach-Object { "$($_.CommandLine)" })
        } catch {
            return @()
        }
    }
    return @(foreach ($c in $CommandLines) {
        if ("$c" -match '\smkv\s+disc:(\d+)\s+\S+\s+"?([^"]+?)"?(\s+--|\s*$)') {
            [pscustomobject]@{ Index = [int]$Matches[1]; OutDir = $Matches[2].TrimEnd('\') }
        }
    })
}

# Which drive letter each running MakeMKV rip is reading. MakeMKV's own drive query waits
# behind a running rip and timed out (2026-11-26: King George ripping D:, Meek's Cutoff in
# F:, and the run without -Drive asked MakeMKV about D: and died after 20 s). So no MakeMKV
# here: first the rip's own log ("Drive: D:" in the log whose MakeMKV command names that
# disc:N and folder - runs started with -DriveIndex log "Drive Index:" instead, so are never
# trusted), else the one drive whose volume label matches the rip's title folder.
# Returns rows of Index + Letter ("" when unknown). -LogFiles is a seam for tests.
function Get-MakeMkvBusyDrives {
    param([object[]]$Rips = @(), [string]$LogDir = "", [object[]]$WinDrives = @(), [object[]]$LogFiles = $null)
    if ($null -eq $LogFiles) {
        $LogFiles = @(if ($LogDir -and (Test-Path -LiteralPath $LogDir)) {
            Get-ChildItem -LiteralPath $LogDir -Filter '*.log' -File -ErrorAction SilentlyContinue |
                Where-Object { $_.LastWriteTime -gt (Get-Date).AddDays(-3) } | Sort-Object LastWriteTime -Descending
        })
    }
    $norm = { param($s) ("$s" -replace '[^A-Za-z0-9]', '').ToLower() }
    return @(foreach ($r in @($Rips)) {
        if (-not $r) { continue }
        $letter = ""
        $needle = "disc:$($r.Index) all `"$($r.OutDir)`""
        foreach ($f in @($LogFiles)) {
            $path = if ($f -is [string]) { $f } else { $f.FullName }
            if (-not (Select-String -LiteralPath $path -SimpleMatch -Pattern $needle -List -ErrorAction SilentlyContinue)) { continue }
            $hit = Select-String -LiteralPath $path -Pattern '\] Drive: ([A-Za-z]):?\s*$' -List -ErrorAction SilentlyContinue
            if ($hit) { $letter = "$($hit.Matches[0].Groups[1].Value.ToUpper()):" }
            break
        }
        if (-not $letter) {
            # Title folder: the folder above DiscN (and above SeasonN for a series)
            $leaf = Split-Path $r.OutDir -Leaf
            $folder = $r.OutDir
            if ($leaf -match '^(?i)disc\s*\d+$') { $folder = Split-Path $folder -Parent }
            if ((Split-Path $folder -Leaf) -match '^(?i)season\s*\d+$') { $folder = Split-Path $folder -Parent }
            $want = & $norm (Split-Path $folder -Leaf)
            $byLabel = @(@($WinDrives) | Where-Object { $_ -and $_.DiscName -and $want -and (& $norm $_.DiscName) -eq $want })
            if ($byLabel.Count -eq 1) { $letter = "$($byLabel[0].Letter)".ToUpper() }
        }
        [pscustomobject]@{ Index = [int]$r.Index; Letter = $letter }
    })
}

# Optical drives from Windows with Busy set, without asking MakeMKV or reading a disc:
# drives a running MakeMKV rip reads (its log / volume label, Get-MakeMkvBusyDrives) and
# drives ripaudio has (cyanrip, rip-audio claims). Shared by the music library offer
# during a rip and -RipAudio.
function Get-MusicDriveState {
    param([string]$LogDir)
    $drives = @(Get-WindowsOpticalDrives)
    $rips = @(Get-MakeMkvRips)
    $mkvBusy = @(Get-MakeMkvBusyDrives -Rips $rips -LogDir $LogDir -WinDrives $drives |
        Where-Object { $_.Letter } | ForEach-Object { $_.Letter } | Sort-Object -Unique)
    $audioBusy = @(@(Get-CyanripBusyDrives) + @(Get-RipDriveClaimLetters) | Sort-Object -Unique)
    foreach ($w in $drives) { if (($mkvBusy + $audioBusy) -contains $w.Letter) { $w.Busy = $true } }
    return [pscustomobject]@{ Drives = $drives; RipCount = $rips.Count; MkvBusy = $mkvBusy; AudioBusy = $audioBusy }
}

# -RipAudio: which drive to hand to rip-audio.ps1. -Drive given: that drive, unless it is
# busy (Letter "" and a Message saying so). Otherwise Select-MusicOfferDrive's pick (a free
# audio CD drive first). -WinDrives have Busy already set (Get-MusicDriveState).
function Resolve-RipAudioDrive {
    param([object[]]$WinDrives = @(), [string]$DriveLetter, [switch]$DriveGiven)
    $target = "$DriveLetter".TrimEnd(':', '\').ToUpper() + ':'
    if ($DriveGiven) {
        $row = @($WinDrives | Where-Object { $_ -and $_.Letter -eq $target }) | Select-Object -First 1
        if ($row -and $row.Busy) { return [pscustomobject]@{ Letter = ""; Message = "$target is already being ripped - pick another drive or wait." } }
        return [pscustomobject]@{ Letter = $target; Message = "" }
    }
    $pick = Select-MusicOfferDrive -WinDrives $WinDrives -DefaultLetter $target
    if (-not $pick.Letter) { return [pscustomobject]@{ Letter = ""; Message = "Every drive is busy - wait for those rips to finish." } }
    $note = if ($pick.FreeAudio.Count -gt 1) { "Audio CDs in: $($pick.FreeAudio -join ', ') - run it again for the others afterwards" } else { "" }
    return [pscustomobject]@{ Letter = $pick.Letter; Message = $note }
}

# Which drive the music-library offer hands to ripaudio while another MakeMKV rip runs.
# -WinDrives are Get-WindowsOpticalDrives rows with Busy already set. A free drive whose
# Windows label is "Audio CD" wins (the default drive first); MakeMKV can never be ripping
# an audio CD, so that holds even when a rip's drive could not be told. Else the default
# drive if free, else the first free drive (ripaudio then says what is in it). Letter is ""
# when every drive is busy - never offer a busy drive.
function Select-MusicOfferDrive {
    param([object[]]$WinDrives = @(), [string]$DefaultLetter)
    $all = @($WinDrives | Where-Object { $_ })
    $free = @($all | Where-Object { -not $_.Busy })
    $freeAudio = @($free | Where-Object { $_.DiscName -eq 'Audio CD' } | ForEach-Object { $_.Letter })
    $letter = if ($freeAudio -contains $DefaultLetter) { $DefaultLetter }
        elseif ($freeAudio.Count -gt 0) { $freeAudio[0] }
        elseif ($all.Count -eq 0) { $DefaultLetter }   # Windows could not be asked: as before
        elseif (@($free | Where-Object { $_.Letter -eq $DefaultLetter }).Count -gt 0) { $DefaultLetter }
        elseif ($free.Count -gt 0) { $free[0].Letter }
        else { "" }
    return [pscustomobject]@{ Letter = $letter; IsAudio = ($freeAudio -contains $letter); FreeAudio = $freeAudio }
}

# MakeMKV numbers the connected drives disc:0..N-1. When every drive but one is being ripped
# and each rip's index is known, the free drive's index is the one number left - no MakeMKV
# query needed (it would wait behind the running rips). Returns -1 when that cannot be told
# for certain. The answer is never a busy index.
function Get-FreeDriveIndex {
    param([int[]]$BusyIndices = @(), [int]$DriveCount = 0)
    $busy = @($BusyIndices | Sort-Object -Unique)
    if ($DriveCount -lt 1 -or $busy.Count -ne ($DriveCount - 1)) { return -1 }
    if (@($busy | Where-Object { $_ -lt 0 -or $_ -ge $DriveCount }).Count -gt 0) { return -1 }
    foreach ($i in 0..($DriveCount - 1)) { if ($busy -notcontains $i) { return $i } }
    return -1
}

# Splits text into pieces no longer than -Width, breaking at a space when there is one in
# the second half of the piece (so URLs and paths without spaces are cut hard).
function Split-TableText {
    param([string]$Text, [int]$Width)
    $Text = "$Text"
    if ($Width -lt 1 -or $Text.Length -le $Width) { return ,@($Text) }
    $pieces = [System.Collections.Generic.List[string]]::new()
    while ($Text.Length -gt $Width) {
        $cut = $Text.LastIndexOf(' ', $Width)
        if ($cut -lt [int]($Width / 2)) { $cut = $Width }
        $pieces.Add($Text.Substring(0, $cut).TrimEnd())
        $Text = $Text.Substring($cut).TrimStart()
    }
    if ($Text) { $pieces.Add($Text) }
    return ,@($pieces)
}

# Lays out a two-column summary table (label | value) under a heading, in plain ASCII so
# it shows the same in Windows PowerShell 5.1 and any terminal. -Rows are objects with
# Label, Value and an optional Color; a long value wraps onto extra lines in its column.
# Returns line objects (Kind = border / heading / row, Text, Label, Value, Color); the
# Write-InfoTable below prints them. -MaxWidth is the whole table's width limit.
function Format-InfoTable {
    param([string]$Heading, [object[]]$Rows = @(), [int]$MaxWidth = 100)
    $Rows = @($Rows | Where-Object { $_ -and "$($_.Value)" -ne '' })
    $labelWidth = [math]::Max(1, (@($Rows | ForEach-Object { "$($_.Label)".Length }) + 0 | Measure-Object -Maximum).Maximum)
    $headingNeeds = "$Heading".Length - $labelWidth - 3
    $longest = (@($Rows | ForEach-Object { "$($_.Value)".Length }) + @($headingNeeds) | Measure-Object -Maximum).Maximum
    # "| " + label + " | " + value + " |" = label + value + 7
    $valueWidth = [math]::Max(20, [math]::Min([int]$longest, $MaxWidth - $labelWidth - 7))
    $inner = $labelWidth + $valueWidth + 3
    $lines = [System.Collections.Generic.List[object]]::new()
    $line = { param($kind, $text, $label = '', $value = '', $color = 'White')
        $lines.Add([pscustomobject]@{ Kind = $kind; Text = $text; Label = $label; Value = $value; Color = $color }) }
    $top = '+' + ('-' * ($inner + 2)) + '+'
    $mid = '+' + ('-' * ($labelWidth + 2)) + '+' + ('-' * ($valueWidth + 2)) + '+'
    & $line 'border' $top
    foreach ($h in (Split-TableText -Text $Heading -Width $inner)) {
        & $line 'heading' ('| ' + $h.PadRight($inner) + ' |') '' $h
    }
    & $line 'border' $mid
    foreach ($r in $Rows) {
        $color = if ($r.Color) { "$($r.Color)" } else { 'White' }
        $first = $true
        foreach ($piece in (Split-TableText -Text "$($r.Value)" -Width $valueWidth)) {
            $label = if ($first) { "$($r.Label)" } else { '' }
            & $line 'row' ('| ' + $label.PadRight($labelWidth) + ' | ' + $piece.PadRight($valueWidth) + ' |') $label.PadRight($labelWidth) $piece.PadRight($valueWidth) $color
            $first = $false
        }
    }
    & $line 'border' $mid
    return $lines.ToArray()
}

# Prints Format-InfoTable's lines: borders in cyan, labels gray, values in each row's color.
# The table is limited to the console width (100 when it cannot be read).
function Write-InfoTable {
    param([string]$Heading, [object[]]$Rows = @())
    $consoleWidth = 100
    try { $w = $Host.UI.RawUI.WindowSize.Width; if ($w -gt 40) { $consoleWidth = $w - 1 } } catch { }
    foreach ($l in (Format-InfoTable -Heading $Heading -Rows $Rows -MaxWidth ([math]::Min($consoleWidth, 120)))) {
        if ($l.Kind -eq 'border') { Write-Host $l.Text -ForegroundColor Cyan }
        elseif ($l.Kind -eq 'heading') {
            Write-Host '| ' -ForegroundColor Cyan -NoNewline
            Write-Host $l.Text.Substring(2, $l.Text.Length - 4) -ForegroundColor White -NoNewline
            Write-Host ' |' -ForegroundColor Cyan
        } else {
            Write-Host '| ' -ForegroundColor Cyan -NoNewline
            Write-Host $l.Label -ForegroundColor Gray -NoNewline
            Write-Host ' | ' -ForegroundColor Cyan -NoNewline
            Write-Host $l.Value -ForegroundColor $l.Color -NoNewline
            Write-Host ' |' -ForegroundColor Cyan
        }
    }
}

# Decides, from Windows' disc types alone (no MakeMKV), whether to go straight to the audio
# CD hand-off. Returns the drive letter to hand over, or "" to carry on to MakeMKV:
# - -Drive given: only when that drive holds an audio CD.
# - no -Drive: only when no drive holds a DVD/Blu-ray (otherwise the auto drive pick after
#   the MakeMKV lookup takes the video disc). The default drive first, else the first
#   drive holding an audio CD - skipping drives already being ripped (-BusyLetters),
#   unless every audio CD drive is busy (then the default/first, so the guard says so).
# -DiscTypes maps "D:" -> Get-DiscTypeLabel's answer.
function Get-AudioCdShortcutDrive {
    param([string]$TargetLetter, [switch]$DriveGiven, [hashtable]$DiscTypes = @{}, [string[]]$BusyLetters = @())
    $target = "$TargetLetter".TrimEnd(':', '\').ToUpper() + ':'
    if ($DriveGiven) {
        if ("$($DiscTypes[$target])" -eq 'Audio CD') { return $target }
        return ""
    }
    $letters = @($DiscTypes.Keys | Sort-Object)
    foreach ($l in $letters) { if ("$($DiscTypes[$l])" -in @('DVD-Video', 'Blu-ray')) { return "" } }
    $audio = @(@($target) + $letters | Where-Object { "$($DiscTypes[$_])" -eq 'Audio CD' } | Select-Object -Unique)
    $free = @($audio | Where-Object { $BusyLetters -notcontains $_ })
    if ($free.Count -gt 0) { return "$($free[0])" }
    if ($audio.Count -gt 0) { return "$($audio[0])" }
    return ""
}

# A one-key choice that picks -Default after -Seconds, with a countdown on the prompt line;
# a listed key answers at once, Enter takes the default. With console input redirected
# (tests, piped input) it falls back to Read-Host, where an empty answer or end of input is
# the default. Same as ripaudio's Read-ChoiceWithTimeout.
function Read-ChoiceWithTimeout {
    param([string]$Prompt, [string[]]$Keys, [string]$Default, [int]$Seconds = 10)
    $keyAvailable = $null
    try { $keyAvailable = [Console]::KeyAvailable } catch [System.InvalidOperationException] { }
    if ($null -eq $keyAvailable) {
        $answer = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($answer)) { return $Default }
        return "$answer".Trim().ToUpper()
    }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt $Seconds) {
        $remaining = [math]::Ceiling($Seconds - $sw.Elapsed.TotalSeconds)
        Write-Host ("`r{0} - {1} in {2,2}s: " -f $Prompt, $Default, $remaining) -NoNewline -ForegroundColor White
        if ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true)
            if ($key.Key -eq [ConsoleKey]::Enter) { Write-Host ""; return $Default }
            $ch = "$($key.KeyChar)".ToUpper()
            if ($Keys -contains $ch) {
                Write-Host $ch
                # A letter answers at once, but people often type "R" then Enter (as at a
                # Read-Host prompt). Swallow an Enter that follows within 1.5 s, or it is
                # left in the buffer and answers the NEXT question: ripaudio's "Album name
                # (required)" got an empty answer and stopped (2026-12-06).
                $after = [System.Diagnostics.Stopwatch]::StartNew()
                while ($after.Elapsed.TotalMilliseconds -lt 1500) {
                    if ([Console]::KeyAvailable) {
                        if ([Console]::ReadKey($true).Key -eq [ConsoleKey]::Enter) { break }
                    } else { Start-Sleep -Milliseconds 50 }
                }
                return $ch
            }
        }
        Start-Sleep -Milliseconds 200
    }
    Write-Host ""
    Write-Host "No answer in ${Seconds}s - $Default" -ForegroundColor DarkGray
    Write-Log "No answer to '$Prompt' in ${Seconds}s - took $Default"
    return $Default
}

# The music library offer's question. With a drive to hand over ([R] shown): R on Enter
# or after 10 s, C carries on with ripdisc (a music DVD / Blu-ray). Without one: Enter
# carries on. Returns 'R' or 'C'.
function Read-MusicOfferChoice {
    param([bool]$CanRip, [int]$Seconds = 10)
    if (-not $CanRip) {
        Write-Host "  Enter: carry on with ripdisc (a music DVD / Blu-ray)" -ForegroundColor Gray
        [void](Read-Host 'Choice')
        return 'C'
    }
    Write-Host "  [C] Carry on with ripdisc (a music DVD / Blu-ray)" -ForegroundColor Gray
    $c = Read-ChoiceWithTimeout -Prompt 'Choice (R/c)' -Keys @('R', 'C') -Default 'R' -Seconds $Seconds
    if ($c -eq 'C') { return 'C' }
    return 'R'
}

# Runs rip-audio.ps1 from the sibling ripaudio checkout on one drive and exits with its code.
function Start-RipAudioAndExit {
    param([string]$DriveLetter, [string]$RipAudioDir)
    $audioArgs = @{ Drive = $DriveLetter.TrimEnd(':', '\') }
    if ($script:OutputDriveExplicit) { $audioArgs.OutputDrive = "$OutputDrive".TrimEnd(':', '\') }
    Set-Location -LiteralPath $RipAudioDir
    & (Join-Path $RipAudioDir 'rip-audio.ps1') @audioArgs
    exit $LASTEXITCODE
}

# The sibling ripaudio checkout (repos side by side), or "" when there is none.
function Get-RipAudioDir {
    $dir = Join-Path (Split-Path $PSScriptRoot -Parent) 'ripaudio'
    if (Test-Path -LiteralPath (Join-Path $dir 'rip-audio.ps1')) { return $dir }
    return ""
}

# MakeMKV rips video discs only: says so for an audio CD, prints the ripaudio command and
# offers [R] rip it with rip-audio.ps1 now / [D] rip another drive's video disc instead.
# Always exits the script. $DrvLines may be MakeMKV's drive listing or Windows' own
# (Get-WindowsOpticalDrives); -GetDiscType lets the caller reuse disc types it already has.
function Invoke-AudioCdGuard {
    param(
        [string]$DriveLetter,
        [object[]]$DrvLines = @(),
        [scriptblock]$GetDiscType = { param($l) Get-DiscTypeLabel -DriveLetter $l }
    )
    $ripAudioDir = Get-RipAudioDir
    Write-Host "`n$DriveLetter holds an audio CD - ripdisc rips DVDs and Blu-rays (MakeMKV), not music CDs." -ForegroundColor Yellow
    Write-Host "Rip it with ripaudio instead:" -ForegroundColor Yellow
    Write-Host "  $(Get-RipAudioCommand -DriveLetter $DriveLetter -OutputDrive $(if ($script:OutputDriveExplicit) { $OutputDrive } else { '' }) -RipAudioDir $ripAudioDir)" -ForegroundColor Cyan
    $others = @(if ($DrvLines) { Get-OtherDiscDrives -DrvLines $DrvLines -CurrentLetter $DriveLetter -GetDiscType $GetDiscType })
    $otherAudio = @($others | Where-Object { $_.DiscType -eq 'Audio CD' })
    if ($otherAudio.Count -gt 0) {
        Write-Host "  (also an audio CD in $(($otherAudio | ForEach-Object { $_.Letter }) -join ', ') - run ripaudio again for it afterwards)" -ForegroundColor DarkGray
    }
    # Video discs in other drives (the audio CD's own drive and other audio CDs left out)
    $videoDrives = @($others | Where-Object { $_.DiscType -in @('DVD-Video', 'Blu-ray') })
    if ($ripAudioDir -or $videoDrives.Count -gt 0) {
        Write-Host ""
        if ($ripAudioDir) { Write-Host "  [R] Rip this CD with rip-audio.ps1 now" -ForegroundColor White }
        foreach ($v in $videoDrives) {
            Write-Host "  [D] Rip $($v.Letter)$(if ($v.DiscName) { " [$($v.DiscName)]" }) ($($v.DiscType)) instead" -ForegroundColor White
            break
        }
        if ($videoDrives.Count -gt 1) { Write-Host "      (D lists all $($videoDrives.Count) drives with a video disc)" -ForegroundColor DarkGray }
        Write-Host "  [A] or Enter: stop" -ForegroundColor Gray
        $guardChoice = "$(Read-Host 'Choice')".Trim().ToUpper()
        if ($guardChoice -eq 'R' -and $ripAudioDir) { Start-RipAudioAndExit -DriveLetter $DriveLetter -RipAudioDir $ripAudioDir }
        if ($guardChoice -eq 'D' -and $videoDrives.Count -gt 0) {
            $newDrive = if ($videoDrives.Count -eq 1) { $videoDrives[0].Letter } else { Read-OtherDrive -Drives $videoDrives }
            if ($newDrive) {
                Write-Host "`nRestarting on $newDrive..." -ForegroundColor Cyan
                $relaunch = Get-RelaunchParams -BoundParams $script:LaunchParams -DriveLetter $newDrive
                & $PSCommandPath @relaunch
                exit $LASTEXITCODE
            }
        }
    }
    exit 1
}

# Without -Drive, the configured default drive may hold the wrong disc (an audio CD left
# in D: while the DVD sits in G:, 2026-10-29) or be missing from MakeMKV's list. Decides
# what to do from the drive listing: Action 'keep' (the default holds a DVD/Blu-ray, or no
# other free drive does), 'switch' (exactly one other free drive has a video disc - Drives[0])
# or 'ask' (several do). -GetDiscType is a seam for tests.
function Select-AutoVideoDrive {
    param([object[]]$DrvLines = @(), [string]$CurrentLetter = "", [scriptblock]$GetDiscType = { param($l) Get-DiscTypeLabel -DriveLetter $l })
    $videoTypes = @('DVD-Video', 'Blu-ray')
    $current = "$CurrentLetter".TrimEnd(':', '\').ToUpper()
    # Never query a drive mid-rip: a busy default counts as "no video disc to start"
    $currentBusy = [bool](@($DrvLines) | Where-Object { $_ -and $_.Busy -and "$($_.Letter)".TrimEnd(':', '\').ToUpper() -eq $current })
    $currentType = if ($currentBusy) { "" } else { & $GetDiscType "${current}:" }
    $result = [pscustomobject]@{ Action = 'keep'; Drives = @(); CurrentType = "$currentType"; CurrentBusy = $currentBusy }
    if ($videoTypes -contains $currentType) { return $result }
    $video = @(Get-OtherDiscDrives -DrvLines $DrvLines -CurrentLetter $CurrentLetter -GetDiscType $GetDiscType |
        Where-Object { $videoTypes -contains $_.DiscType })
    $result.Drives = $video
    if ($video.Count -eq 1) { $result.Action = 'switch' }
    elseif ($video.Count -gt 1) { $result.Action = 'ask' }
    return $result
}

# Optical drives Windows has seen before but cannot see now (unplugged, or dropped off a
# flaky USB hub), by name. Empty when none, or when PnP cannot be queried.
# Two drives of one model share a name, so a missing one beside a connected twin reads
# "HL-DT-ST DVDRAM GP75N (another one)". -Devices is a seam for tests.
function Get-DisconnectedOpticalDrives {
    param([object[]]$Devices = $null)
    try {
        if ($null -eq $Devices) { $Devices = @(Get-PnpDevice -Class CDROM -ErrorAction Stop) }
        $nameOf = { param($d) "$($d.FriendlyName)".Replace(' USB Device', '').Trim() }
        $present = @($Devices | Where-Object { $_.Present } | ForEach-Object { & $nameOf $_ })
        return @($Devices | Where-Object { -not $_.Present } | ForEach-Object {
            $n = & $nameOf $_
            if ($present -contains $n) { "$n (another one)" } else { $n }
        } | Sort-Object -Unique)
    } catch {
        return @()
    }
}

# Asks which of the other drives to use. Returns its letter ("G:"), or $null for
# Enter / end of input (go back).
function Read-OtherDrive {
    param([object[]]$Drives = @(), [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $Drives = @($Drives | Where-Object { $_ })
    if ($Drives.Count -eq 0) { return $null }
    Write-Host "`nOther drives with a disc:" -ForegroundColor Cyan
    for ($i = 0; $i -lt $Drives.Count; $i++) {
        $d = $Drives[$i]
        $name = if ($d.DiscName) { " [$($d.DiscName)]" } else { "" }
        Write-Host "  [$($i + 1)] $($d.Letter)$name ($($d.DiscType))" -ForegroundColor White
    }
    while ($true) {
        $answer = & $ReadInput "Drive (1-$($Drives.Count), Enter to go back)"
        if ($null -eq $answer -or "$answer".Trim() -eq '') { return $null }
        $answer = "$answer".Trim()
        if ($answer -match '^\d+$' -and [int]$answer -ge 1 -and [int]$answer -le $Drives.Count) { return $Drives[[int]$answer - 1].Letter }
        $byLetter = @($Drives | Where-Object { $_.Letter.TrimEnd(':') -ieq $answer.TrimEnd(':') })
        if ($byLetter.Count -eq 1) { return $byLetter[0].Letter }
        Write-Host "Invalid choice." -ForegroundColor Red
    }
}

# This run's parameters re-pointed at another drive, for restarting rip-disc.ps1 there:
# -DriveIndex is dropped (it named the old drive), -Drive set; everything else kept.
function Get-RelaunchParams {
    param([hashtable]$BoundParams, [string]$DriveLetter)
    $params = @{}
    foreach ($k in $BoundParams.Keys) { if ($k -notin @('Drive', 'DriveIndex')) { $params[$k] = $BoundParams[$k] } }
    $params['Drive'] = "$DriveLetter".TrimEnd('\')
    return $params
}

# [E] Edit at "Ready to rip": asks for each field in turn (Enter keeps it) and returns the
# restart parameters, or $null when nothing changed. A restart with the new values (rather
# than patching variables here) re-runs the folder-clash and existing-folder checks that
# already ran for the old values. -Current: Title, Year, Disc, Extras, Season, Series,
# OutputDrive, Drive. -ReadInput is a seam for tests.
function Read-ReadyToRipEdit {
    param([hashtable]$Current, [hashtable]$BoundParams, [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $new = @{} + $Current
    Write-Host "`nEdit - press Enter to keep each value." -ForegroundColor Cyan

    $a = & $ReadInput "Title [$($Current.Title)]"
    if ("$a".Trim()) { $new.Title = "$a".Trim() }

    if (-not $Current.Series) {
        $shownYear = if ($Current.Year) { $Current.Year } else { 'none' }
        while ($true) {
            $a = "$(& $ReadInput "Year [$shownYear] (YYYY, or - for none)")".Trim()
            if (-not $a) { break }
            if ($a -eq '-') { $new.Year = ""; break }
            if ($a -match '^(18|19|20)\d{2}$') { $new.Year = $a; break }
            Write-Host "  Type a 4-digit year, - for none, or Enter to keep." -ForegroundColor Yellow
        }
    }

    if ($Current.Series) {
        $a = "$(& $ReadInput "Season [$($Current.Season)]")".Trim()
        if ($a -match '^\d{1,2}$') { $new.Season = [int]$a }
    }
    $a = "$(& $ReadInput "Disc number [$($Current.Disc)]")".Trim()
    if ($a -match '^\d{1,2}$' -and [int]$a -ge 1) { $new.Disc = [int]$a }
    if (-not $Current.Series) {
        $ex = if ($Current.Extras) { 'Y' } else { 'N' }
        $a = "$(& $ReadInput "Extras only - straight into the extras folder? (y/n) [$ex]")".Trim()
        if ($a -match '^[Yy]') { $new.Extras = $true } elseif ($a -match '^[Nn]') { $new.Extras = $false }
    }

    $a = "$(& $ReadInput "Output drive [$($Current.OutputDrive)]")".Trim()
    if ($a -match '^[A-Za-z]:?$') { $new.OutputDrive = $a.Substring(0, 1).ToUpper() + ':' }
    $a = "$(& $ReadInput "Disc drive [$($Current.Drive)]")".Trim()
    if ($a -match '^[A-Za-z]:?$') { $new.Drive = $a.Substring(0, 1).ToUpper() + ':' }

    $changed = @(foreach ($k in 'Title', 'Year', 'Season', 'Disc', 'Extras', 'OutputDrive', 'Drive') { if ("$($new[$k])" -ne "$($Current[$k])") { $k } })
    if ($changed.Count -eq 0) { return $null }

    $params = @{}
    foreach ($k in $BoundParams.Keys) { if ($k -notin @('title', 'Year', 'Disc', 'Extras', 'Season', 'OutputDrive', 'Drive', 'DriveIndex')) { $params[$k] = $BoundParams[$k] } }
    $params['title'] = $new.Title
    if ($new.Year) { $params['Year'] = $new.Year }
    $params['Disc'] = $new.Disc
    if ($new.Extras) { $params['Extras'] = $true }
    if ($new.Series) { $params['Series'] = $true; if ($new.Season -gt 0) { $params['Season'] = $new.Season } }
    $params['OutputDrive'] = $new.OutputDrive
    $params['Drive'] = $new.Drive
    return $params
}

# One suggestion. Kind is the source's own label ("Short", "TV mini-series"...) for
# display; MediaType ('movie' / 'tv' / $null) is what drives Series mode.
function New-TitleCandidate {
    param([string]$Title, [string]$Year = "", [string]$MediaType = $null, [string]$Kind = "", [string]$Description = "",
          $TmdbId = $null, [string]$ImdbId = $null, [int]$Season = 0, [string]$Source)
    return [pscustomobject]@{
        Title = $Title; Year = $Year; MediaType = $(if ($MediaType) { $MediaType } else { $null }); Kind = $Kind
        Description = $Description; TmdbId = $TmdbId; ImdbId = $(if ($ImdbId) { $ImdbId } else { $null }); Season = $Season; Source = $Source
    }
}

# First sentence-ish of a longer text, cut at a word boundary.
function Get-ShortText {
    param([string]$Text, [int]$Max = 90)
    $t = ("$Text" -replace '\s+', ' ').Trim()
    if ($t.Length -le $Max) { return $t }
    $cut = $t.Substring(0, $Max)
    $space = $cut.LastIndexOf(' ')
    if ($space -gt $Max / 2) { $cut = $cut.Substring(0, $space) }
    return $cut.TrimEnd(',', ';', ':', '.', ' ') + '...'
}

# Where to check a suggestion: its IMDb page, else its TMDb page, else an IMDb title
# search for the name (disc label / typed rows) so there is always somewhere to look.
function Get-TitleCandidateUrl {
    param([object]$Candidate)
    if ($Candidate.ImdbId) { return "https://www.imdb.com/title/$($Candidate.ImdbId)/" }
    if ($Candidate.TmdbId) {
        $kind = if ($Candidate.MediaType -eq 'tv') { 'tv' } else { 'movie' }
        return "https://www.themoviedb.org/$kind/$($Candidate.TmdbId)"
    }
    return "https://www.imdb.com/find/?q=$([System.Uri]::EscapeDataString("$($Candidate.Title)"))&s=tt"
}

# Non-interactive TMDb multi search (movies and TV only). Returns up to -Max candidates,
# or an empty array when the key is unset or the request fails - never throws. Search
# results carry no IMDb id, so each candidate costs one external_ids call to get it;
# a failed call just leaves that candidate without one.
function Get-TMDbTitleCandidates {
    param([string]$SearchTitle, [int]$Max = 5)

    $apiKey = Get-TMDbApiKey
    if (-not $apiKey) {
        Write-Host "TMDb API key not set - no TMDb suggestions (run setup.ps1 or set TMDB_API_KEY)" -ForegroundColor Yellow
        return @()
    }
    try {
        $encodedTitle = [System.Uri]::EscapeDataString($SearchTitle)
        Write-Host "Searching TMDb for: $SearchTitle" -ForegroundColor Yellow
        $response = Invoke-TMDbRequest -Url "https://api.themoviedb.org/3/search/multi?query=$encodedTitle&api_key=$apiKey"
        $results = @(@($response.results) | Where-Object { $_ -and ($_.media_type -eq 'movie' -or $_.media_type -eq 'tv') } | Select-Object -First $Max)
    } catch {
        Write-Host "WARNING: TMDb search failed: $($_.Exception.Message)" -ForegroundColor Yellow
        return @()
    }
    return @(foreach ($r in $results) {
        $isMovie = $r.media_type -eq 'movie'
        $date = if ($isMovie) { "$($r.release_date)" } else { "$($r.first_air_date)" }
        $imdbId = $null
        try {
            $ext = Invoke-TMDbRequest -Url "https://api.themoviedb.org/3/$($r.media_type)/$($r.id)/external_ids?api_key=$apiKey"
            if ("$($ext.imdb_id)" -match '^tt\d+$') { $imdbId = "$($ext.imdb_id)" }
        } catch { }
        New-TitleCandidate -Title $(if ($isMovie) { $r.title } else { $r.name }) -Year ($date -split '-')[0] `
            -MediaType $r.media_type -Kind $(if ($isMovie) { 'Movie' } else { 'TV' }) -Description (Get-ShortText $r.overview) `
            -TmdbId $r.id -ImdbId $imdbId -Source 'TMDb'
    })
}

# Single seam for IMDb suggestion calls - tests replace this function with a mock.
function Invoke-ImdbSuggestRequest {
    param([string]$Url)
    return Invoke-RestMethod -Uri $Url -Method Get -TimeoutSec 8
}

# IMDb's search-box suggestion feed (v2.sg.media-imdb.com): no key, gives IMDb id, year,
# kind and the top-billed cast. It is UNOFFICIAL and undocumented, so it may change or
# vanish - everything here is fail-soft and an empty array just means one source fewer.
# It returns only ~8 hits ranked by popularity, so an obscure title can be missing until
# the search adds a year ("slow dance 2014") - hence [R] in the pick list. Music videos,
# games, podcasts and single episodes are dropped; shorts and videos stay (surf / skate
# films are often listed as those).
function Get-ImdbTitleCandidates {
    param([string]$SearchTitle, [int]$Max = 6, [switch]$NoRetry)
    $q = ("$SearchTitle".ToLowerInvariant() -replace '\s+', ' ').Trim()
    if (-not $q) { return @() }
    $first = if ($q[0] -match '[a-z0-9]') { $q[0] } else { 'x' }
    try {
        Write-Host "Searching IMDb for: $SearchTitle" -ForegroundColor Yellow
        $response = Invoke-ImdbSuggestRequest -Url "https://v2.sg.media-imdb.com/suggestion/$first/$([System.Uri]::EscapeDataString($q)).json"
    } catch {
        Write-Host "WARNING: IMDb search failed: $($_.Exception.Message)" -ForegroundColor Yellow
        return @()
    }
    # Nothing found: a label with leftover codes or extra words ("Michael Collins B 16X9lb
    # Pal 1") matches no title. Try once more with the leading words, up to the first lone
    # letter or word with a digit in it (else all but the last word), at least two words.
    # Shown as suggestions only, so the user still decides.
    $words = @($q -split ' ')
    if (-not $NoRetry -and @(@($response.d) | Where-Object { $_ }).Count -eq 0 -and $words.Count -ge 3) {
        $keep = $words.Count - 1
        for ($i = 2; $i -lt $words.Count; $i++) { if ($words[$i] -match '^[a-z]$|\d') { $keep = $i; break } }
        $shorter = ($words[0..($keep - 1)]) -join ' '
        Write-Host "  No IMDb match - trying: $shorter" -ForegroundColor DarkGray
        return @(Get-ImdbTitleCandidates -SearchTitle $shorter -Max $Max -NoRetry)
    }
    $kinds = @{ movie = 'Movie'; short = 'Short'; tvSeries = 'TV series'; tvMiniSeries = 'TV mini-series'; tvMovie = 'TV movie'
                tvSpecial = 'TV special'; tvShort = 'TV short'; video = 'Direct-to-video' }
    return @(@($response.d) | Where-Object {
            $_ -and "$($_.id)" -match '^tt\d+$' -and $_.l -and
            "$($_.qid)" -notmatch '^(musicVideo|videoGame|podcastSeries|podcastEpisode|tvEpisode)$'
        } | Select-Object -First $Max | ForEach-Object {
            $qid = "$($_.qid)"
            New-TitleCandidate -Title "$($_.l)" -Year $(if ($_.y) { "$($_.y)" } else { "" }) `
                -MediaType $(if ($qid -match '^tv(Series|MiniSeries)$') { 'tv' } else { 'movie' }) `
                -Kind $(if ($kinds.ContainsKey($qid)) { $kinds[$qid] } elseif ($_.q) { "$($_.q)" } else { '' }) `
                -Description $(if ($_.s) { "with $(Get-ShortText $_.s 70)" } else { "" }) -ImdbId "$($_.id)" -Source 'IMDb'
        })
}

# Merges the sources into one ordered, de-duplicated list: TheDiscDB first (it
# identifies this exact pressing), then the cleaned disc label, then TMDb, then IMDb.
# Entries with the same title key (and no conflicting year or IMDb id) collapse into
# one, keeping the first position and borrowing year / type / description / ids from
# the later source, e.g. "30 Rock (2006) [TV] tt0496424 - TheDiscDB + TMDb + IMDb".
# The bare disc label never absorbs a search hit: a shared name is not the same work
# (label "Slow Dance" on a surf film vs IMDb's 2005 TV series "Slow Dance"), and adopting
# a [TV] hit would switch Series mode on. Only TheDiscDB, an exact disc match, absorbs it.
function Get-DiscTitleCandidates {
    param([string]$DiscLabel = "", [object]$DiscDbDisc = $null, [object[]]$TmdbCandidates = @(), [object[]]$ImdbCandidates = @())

    $incoming = New-Object System.Collections.Generic.List[object]
    if ($DiscDbDisc -and $DiscDbDisc.MediaTitle) {
        $seasons = @($DiscDbDisc.Titles | Where-Object { $_.ItemType -eq 'Episode' -and $_.Season } | ForEach-Object { $_.Season } | Select-Object -Unique)
        $isTv = "$($DiscDbDisc.MediaType)" -match '(?i)series|tv|show'
        $incoming.Add((New-TitleCandidate -Title "$($DiscDbDisc.MediaTitle)" -Year "$($DiscDbDisc.Year)" `
            -MediaType $(if ($isTv) { 'tv' } else { 'movie' }) -Kind $(if ($isTv) { 'TV' } else { 'Movie' }) `
            -Description $(if ($DiscDbDisc.Description) { "this exact disc: $($DiscDbDisc.Description)" } else { "" }) `
            -Season $(if ($seasons.Count -eq 1) { [int]$seasons[0] } else { 0 }) -Source 'TheDiscDB'))
    }
    if ($DiscLabel -and -not (Test-GenericDiscLabel $DiscLabel)) {
        $incoming.Add((New-TitleCandidate -Title (Clean-DiscName -RawName $DiscLabel).CleanedTitle -Description "as printed on the disc" -Source 'disc label'))
    }
    foreach ($t in @($TmdbCandidates) + @($ImdbCandidates)) { if ($t -and $t.Title) { $incoming.Add($t) } }

    $merged = New-Object System.Collections.Generic.List[object]
    foreach ($c in $incoming) {
        $key = ConvertTo-TitleKey $c.Title
        if (-not $key) { continue }
        $same = $null
        foreach ($m in $merged) {
            if ((ConvertTo-TitleKey $m.Title) -ne $key) { continue }
            if ($m.Source -eq 'disc label') { continue }
            if ($m.Year -and $c.Year -and $m.Year -ne $c.Year) { continue }
            if ($m.ImdbId -and $c.ImdbId -and $m.ImdbId -ne $c.ImdbId) { continue }
            $same = $m; break
        }
        if ($same) {
            if ($same.Source -notmatch [regex]::Escape($c.Source)) { $same.Source = "$($same.Source) + $($c.Source)" }
            foreach ($f in 'Year', 'MediaType', 'Kind', 'TmdbId', 'ImdbId') {
                if (-not $same.$f -and $c.$f) { $same.$f = $c.$f }
            }
            # TheDiscDB's "this exact disc" line beats a search hit's; a cast list beats nothing
            if (-not $same.Description -and $c.Description) { $same.Description = $c.Description }
        } else {
            $merged.Add((New-TitleCandidate -Title $c.Title -Year "$($c.Year)" -MediaType $c.MediaType -Kind "$($c.Kind)" `
                -Description "$($c.Description)" -TmdbId $c.TmdbId -ImdbId $c.ImdbId -Season ([int]$c.Season) -Source $c.Source))
        }
    }

    # Prefer "Title (Year)" over the bare label: when a search found a FEATURE FILM with the
    # same name and a year, that row goes above the label (so Enter picks "The Dirty Dozen
    # (1967)", not year-less "The Dirty Dozen"). Only feature films are promoted - a same-name
    # TV series, short or video stays below the label, so Enter never switches Series mode on
    # by name alone (label "Slow Dance" vs IMDb's 2005 TV series "Slow Dance").
    $labelIdx = -1
    for ($i = 0; $i -lt $merged.Count; $i++) { if ($merged[$i].Source -eq 'disc label') { $labelIdx = $i; break } }
    if ($labelIdx -ge 0) {
        $labelKey = ConvertTo-TitleKey $merged[$labelIdx].Title
        for ($j = $labelIdx + 1; $j -lt $merged.Count; $j++) {
            $h = $merged[$j]
            # Spelling-tolerant: the label can be misspelled on the disc itself
            # ("Erin Brokovich" vs IMDb's "Erin Brockovich"), and the hit has it right
            if ($h.Year -and $h.MediaType -eq 'movie' -and (-not $h.Kind -or $h.Kind -eq 'Movie') -and
                ((ConvertTo-TitleKey $h.Title) -eq $labelKey -or (Test-NearMissTitle $h.Title $merged[$labelIdx].Title))) {
                $merged.RemoveAt($j)
                $merged.Insert($labelIdx, $h)
                break
            }
        }
    }
    return $merged.ToArray()
}

# One menu line, e.g. "Scarface (1983)", "Slow Dance (2014) [Short]", "Slow Dance - disc label"
# or "Heat (1995) - exact disc match". The IMDb id and which search found a row are left
# out - the link on the line below already shows them. Only rows that are not search hits
# say where they came from, since that is what tells the user how far to trust them.
# -WithIds adds the ids back (for the session log).
function Format-TitleCandidate {
    param([object]$Candidate, [switch]$WithIds)
    $year = if ($Candidate.Year) { " ($($Candidate.Year))" } else { "" }
    $kindText = if ($Candidate.Kind) { $Candidate.Kind } else { switch ($Candidate.MediaType) { 'tv' { 'TV' } 'movie' { 'Movie' } default { '' } } }
    # A feature film is the expected case, so [Movie] is noise; only the exceptions
    # ([Short], [Video], [TV series]...) are worth flagging.
    $kind = if ($kindText -and $kindText -ne 'Movie') { " [$kindText]" } else { "" }
    $origin = if ("$($Candidate.Source)" -match 'TheDiscDB') { " - exact disc match" }
              elseif ("$($Candidate.Source)" -eq 'disc label') { " - disc label" }
              elseif ("$($Candidate.Source)" -eq 'typed') { " - typed" }
              else { "" }
    $ids = ""
    if ($WithIds) {
        $idList = @($(if ($Candidate.ImdbId) { "IMDb $($Candidate.ImdbId)" }), $(if ($Candidate.TmdbId) { "TMDb $($Candidate.TmdbId)" })) | Where-Object { $_ }
        $ids = " [$(@(@($idList) + "via $($Candidate.Source)") -join ', ')]"
    }
    return "$($Candidate.Title)$year$kind$origin$ids"
}

# The numbered rows of a pick list: the title line, then a dim line with the short
# description and a link to check it.
function Show-TitleCandidates {
    param([object[]]$Candidates)
    for ($i = 0; $i -lt $Candidates.Count; $i++) {
        $c = $Candidates[$i]
        Write-Host "  [$($i + 1)] $(Format-TitleCandidate $c)" -ForegroundColor White
        $detail = @($c.Description, (Get-TitleCandidateUrl $c)) | Where-Object { $_ }
        Write-Host "      $($detail -join ' | ')" -ForegroundColor DarkGray
    }
}

# Numbered pick list. Each row has a second line with a short description and a link to
# check it. Enter takes [1]; R searches again (when -Search is given - e.g. adding a year
# finds titles IMDb's short list left out); M types a title; A (or end of input) aborts.
# Any other text of 3+ characters is searched for straight away (as the title when offline).
# -Search takes the search text and returns a fresh candidate list.
# Returns the chosen candidate, a Source='typed' candidate, or $null to abort.
function Read-TitleChoice {
    param([object[]]$Candidates = @(), [scriptblock]$ReadInput = { param($p) Read-Host $p }, [scriptblock]$Search = $null,
          # Other drives with a disc (Get-OtherDiscDrives). When given, [D] picks one and
          # the result is a Source='switch-drive' object carrying its letter in SwitchDrive.
          [object[]]$OtherDrives = @())

    $Candidates = @($Candidates | Where-Object { $_ })
    $show = $true
    while ($true) {
        if ($show) {
            if ($Candidates.Count -eq 0) {
                Write-Host "No title suggestions for this disc." -ForegroundColor Yellow
            } else {
                Write-Host "`nSuggested titles:" -ForegroundColor Cyan
                Show-TitleCandidates $Candidates
            }
            if ($Search) { Write-Host "  [R] Search again (e.g. add the year, or a word like `"surf`")" -ForegroundColor Gray }
            if ($OtherDrives.Count -gt 0) {
                $driveHint = if ($OtherDrives.Count -eq 1) { " ($($OtherDrives[0].Letter)$(if ($OtherDrives[0].DiscName) { " $($OtherDrives[0].DiscName)" }))" } else { "" }
                Write-Host "  [D] Use a different drive$driveHint" -ForegroundColor Gray
            }
            Write-Host "  [M] Type a different title" -ForegroundColor Gray
            Write-Host "  [A] Abort" -ForegroundColor Gray
            $show = $false
        }

        if ($Candidates.Count -eq 0 -and -not $Search -and $OtherDrives.Count -eq 0) {
            $answer = 'M'
        } else {
            $prompt = if ($Candidates.Count -gt 0) { "Pick a title (Enter = 1$(if ($Search) { ', or type words to search' }))" } else { "$(if ($Search) { 'R, ' })$(if ($OtherDrives.Count -gt 0) { 'D, ' })M or A" }
            $answer = & $ReadInput $prompt
            if ($null -eq $answer) { return $null }
            $answer = "$answer".Trim()
            if ($answer -eq '' -and $Candidates.Count -gt 0) { return $Candidates[0] }
            if ($answer -match '^\d+$' -and [int]$answer -ge 1 -and [int]$answer -le $Candidates.Count) { return $Candidates[[int]$answer - 1] }
        }
        switch ($answer.ToUpper()) {
            'M' {
                $text = & $ReadInput "Enter title (blank to abort)"
                if ([string]::IsNullOrWhiteSpace($text)) { return $null }
                return (New-TitleCandidate -Title "$text".Trim() -Source 'typed')
            }
            'R' {
                if (-not $Search) { Write-Host "Invalid choice." -ForegroundColor Red; continue }
                $text = & $ReadInput "Search for (blank to go back)"
                if ($null -eq $text) { return $null }
                if (-not [string]::IsNullOrWhiteSpace($text)) { $Candidates = @(& $Search "$text".Trim() | Where-Object { $_ }) }
                $show = $true
            }
            'D' {
                if ($OtherDrives.Count -eq 0) { Write-Host "Invalid choice." -ForegroundColor Red; continue }
                $letter = Read-OtherDrive -Drives $OtherDrives -ReadInput $ReadInput
                if ($letter) { return [pscustomobject]@{ Source = 'switch-drive'; SwitchDrive = $letter; Title = "" } }
                $show = $true
            }
            'A' { return $null }
            default {
                # Typed words ("the detectives 1993") are a search, not an invalid choice.
                # Offline (no -Search) they are taken as the title, like [M].
                if ($answer -notmatch '^\d+$' -and $answer.Length -ge 3) {
                    if ($Search) {
                        $Candidates = @(& $Search $answer | Where-Object { $_ })
                        $show = $true
                        continue
                    }
                    return (New-TitleCandidate -Title $answer -Source 'typed')
                }
                $choices = if ($Candidates.Count -gt 0) { "1-$($Candidates.Count), " } else { "" }
                Write-Host "Invalid choice. Enter $choices$(if ($Search) { 'R, ' })$(if ($OtherDrives.Count -gt 0) { 'D, ' })M or A." -ForegroundColor Red
            }
        }
    }
}

# Online lookups (TheDiscDB / TMDb / IMDb) need the internet. Checked once per run; when
# it is down, says so once and the lookups are skipped instead of each timing out.
function Test-OnlineOnce {
    if ($null -eq $script:IsOnline) {
        $script:IsOnline = [bool](Test-InternetConnection)
        if (-not $script:IsOnline) {
            Write-Host "No internet connection - cannot check the title online. Carrying on without online lookups." -ForegroundColor Yellow
        }
    }
    return $script:IsOnline
}

# Year search for Read-FolderYear (TMDb + IMDb), or $null when offline so the prompt
# only takes a typed year or Enter.
function Get-YearLookup {
    if (-not (Test-OnlineOnce)) { return $null }
    # Results are cached per search text: auto-discovery seeds the cache with the search it
    # already showed, so the year prompt right after it does not run (and print) the same
    # IMDb/TMDb search a second time. [R] with new text still searches.
    if (-not $script:YearLookupCache) { $script:YearLookupCache = @{} }
    return {
        param($q)
        $key = "$q".Trim().ToLowerInvariant()
        if ($script:YearLookupCache.ContainsKey($key)) { return $script:YearLookupCache[$key] }
        $r = @(Get-DiscTitleCandidates -TmdbCandidates @(Get-TMDbTitleCandidates -SearchTitle $q) -ImdbCandidates @(Get-ImdbTitleCandidates -SearchTitle $q))
        $script:YearLookupCache[$key] = $r
        return $r
    }
}

# The year for a "Title (Year)" folder when nothing has supplied one yet. Lists the search
# hits that have a year; a row number takes that row's year, a typed 4-digit year is used
# as-is, R searches again. Enter / S / end of input mean "no year" - never an abort, the
# rip goes ahead with a plain "Title" folder. Returns the year string, or $null.
#
# Only hits whose title is like $Title are offered (Test-SimilarTitle): a search on an
# edited title such as "Duxford the Second World War Years" returned six unrelated films.
# With -SkipWhenNoSimilar and an online search that found nothing similar, the prompt is
# not shown at all and the folder has no year (-Year still sets one). A new [R] search is
# the user's own wording, so its hits are not filtered.
#
# -OnNeverAsk adds "[N] Never ask again": N runs that scriptblock (rip-disc.ps1 saves
# askFolderYear = false) and returns $null, so this folder has no year either.
function Read-FolderYear {
    param([string]$Title, [object[]]$Candidates = @(), [scriptblock]$ReadInput = { param($p) Read-Host $p }, [scriptblock]$Search = $null,
          [switch]$SkipWhenNoSimilar, [scriptblock]$OnNeverAsk = $null)

    $Candidates = @($Candidates | Where-Object { $_ -and $_.Year -and (Test-SimilarTitle $Title $_.Title) })
    if ($SkipWhenNoSimilar -and $Search -and $Candidates.Count -eq 0) {
        Write-Host "`nNo online title close to `"$Title`" - folder named without a year (add -Year YYYY to set one)." -ForegroundColor Gray
        return $null
    }
    $show = $true
    while ($true) {
        if ($show) {
            Write-Host "`nFolder names include the year (setup.ps1) - which year is `"$Title`"?" -ForegroundColor Cyan
            if ($Candidates.Count -eq 0) {
                Write-Host "  No matches with a year found." -ForegroundColor Yellow
            } else {
                Show-TitleCandidates $Candidates
            }
            Write-Host "  [YYYY] Type the year (e.g. 2014)" -ForegroundColor Gray
            if ($Search) { Write-Host "  [R] Search again (e.g. add a word like `"surf`")" -ForegroundColor Gray }
            Write-Host "  [S] or Enter: no year - folder `"$Title`"" -ForegroundColor Gray
            if ($OnNeverAsk) { Write-Host "  [N] Never ask again - no year unless the title picked from the list has one (setup.ps1 turns it back on)" -ForegroundColor Gray }
            $show = $false
        }
        $answer = & $ReadInput "Row, year, or Enter for no year"
        if ($null -eq $answer) { return $null }
        $answer = "$answer".Trim()
        if ($answer -eq '' -or $answer -ieq 'S') { return $null }
        if ($answer -ieq 'N' -and $OnNeverAsk) { & $OnNeverAsk; return $null }
        if ($answer -match '^(18|19|20)\d{2}$') { return $answer }
        if ($answer -match '^\d+$' -and [int]$answer -ge 1 -and [int]$answer -le $Candidates.Count) { return "$($Candidates[[int]$answer - 1].Year)" }
        if ($answer -ieq 'R' -and $Search) {
            $text = & $ReadInput "Search for (blank to go back)"
            if ($null -eq $text) { return $null }
            if (-not [string]::IsNullOrWhiteSpace($text)) { $Candidates = @(& $Search "$text".Trim() | Where-Object { $_ -and $_.Year }) }
            $show = $true
            continue
        }
        $rows = if ($Candidates.Count -gt 0) { "1-$($Candidates.Count), " } else { "" }
        Write-Host "Invalid choice. Enter $rows a year like 2014,$(if ($Search) { ' R,' })$(if ($OnNeverAsk) { ' N,' }) or S." -ForegroundColor Red
    }
}

# With an explicit -title: does the disc label agree? $null when the label is missing or
# generic (nothing to compare). Containment counts as agreement, so a label with season /
# disc tokens ("SILICON VALLEY S1 D2") still matches "Silicon Valley".
function Get-DiscLabelTitleCheck {
    param([string]$Title, [string]$DiscLabel)
    if (-not $DiscLabel -or (Test-GenericDiscLabel $DiscLabel)) { return $null }
    $clean = (Clean-DiscName -RawName $DiscLabel).CleanedTitle
    $tk = ConvertTo-TitleKey $Title
    $lk = ConvertTo-TitleKey $DiscLabel
    $agrees = $tk -and $lk -and ($tk -eq $lk -or ($tk.Length -ge 4 -and $lk.Contains($tk)) -or ($lk.Length -ge 4 -and $tk.Contains($lk)))
    return [pscustomobject]@{ Agrees = [bool]$agrees; Label = $clean }
}

# ========== DRIVE CONFIRMATION ==========
# Show which drive will be used and confirm before proceeding
$driveLetter = Get-NormalizedDriveLetter $Drive
$driveDescription = if ($DriveIndex -ge 0) {
    $hint = if ($script:Config_DriveLabels.ContainsKey("$DriveIndex")) { $script:Config_DriveLabels["$DriveIndex"] } else { "unknown drive" }
    "Drive Index $DriveIndex ($hint)"
} else {
    "Drive $driveLetter"
}

# ========== -RipAudio: STRAIGHT TO RIP-AUDIO.PS1 ==========
# The same hand-off as [R] at the music library offer, without the questions. The drive is
# picked like that offer (a free audio CD drive first, never one being ripped); no MakeMKV
# query and no disc read. Always exits.
if ($RipAudio) {
    if ($DriveIndex -ge 0) { Write-Host "ERROR: -RipAudio takes -Drive, not -DriveIndex." -ForegroundColor Red; exit 1 }
    $ripAudioDir = Get-RipAudioDir
    if (-not $ripAudioDir) {
        Write-Host "ERROR: -RipAudio needs the ripaudio checkout beside this one ($(Join-Path (Split-Path $PSScriptRoot -Parent) 'ripaudio'))." -ForegroundColor Red
        exit 1
    }
    $raState = Get-MusicDriveState -LogDir (Join-Path $script:Config_TempRoot 'logs')
    $raPick = Resolve-RipAudioDrive -WinDrives $raState.Drives -DriveLetter $driveLetter -DriveGiven:$PSBoundParameters.ContainsKey('Drive')
    if (-not $raPick.Letter) { Write-Host $raPick.Message -ForegroundColor Yellow; exit 1 }
    if ($raPick.Message) { Write-Host $raPick.Message -ForegroundColor DarkGray }
    Write-Host "Handing $($raPick.Letter) to rip-audio.ps1..." -ForegroundColor Cyan
    Start-RipAudioAndExit -DriveLetter $raPick.Letter -RipAudioDir $ripAudioDir
}

# ========== AUTO-DISCOVERY ==========
# Build disc source string for MakeMKV
# Use disc:N format which lets MakeMKV find drives by its own enumeration index.
# WMI Win32_CDROMDrive enumeration order does NOT match MakeMKV's disc:N order,
# so we always query MakeMKV directly via `info disc:9999` to get the correct index.
# The target drive is woken (USB optical drives go dormant and MakeMKV stalls waiting for
# spin-up) only AFTER the checks below have shown it is free - never up front. Seen live
# 2026-11-25: the default D: was being ripped by ripaudio, and touching it first was wrong.
$cyBusy = @()

# MakeMKV's name for the drive we are ripping from (e.g. "DVD+R-DL HL-DT-ST DVDRAM GP75N 1.02 K0GPAID0457").
# Used in Step 1 to tell our drive's read errors apart from errors MakeMKV reports for OTHER drives
# while it enumerates them at startup. Empty when -DriveIndex is used (we never see the drive list).
$script:TargetDriveName = ""

# ========== AUDIO CD CHECK BEFORE MAKEMKV ==========
# Windows can tell an audio CD from a DVD/Blu-ray in well under a second; MakeMKV's drive
# query cannot - it tries to read every drive as a video disc, and on audio CDs it retries
# "ILLEGAL MODE FOR THIS TRACK" reads. With two cold USB drives both holding audio CDs that
# went past the 60 s timeout (2026-11-22), so the run died with a timeout before the audio
# CD guard further down was ever reached. Check first and hand over to ripaudio straight
# away. Skipped while another MakeMKV is running (never probe drives mid-rip) - the normal
# path below, with its own guard, still covers that case.
$preMkvRunning = @(Get-Process -Name "makemkvcon64", "makemkvcon" -ErrorAction SilentlyContinue).Count -gt 0
# Music library picked while another rip runs: still offer ripaudio, without a MakeMKV query
# (2026-11-24: Music picked during a DVD rip went straight to a MakeMKV lookup that waited
# behind that rip and timed out). The drive offered must not be the one being ripped
# (2026-12-05: Death Rides a Horse ripping D:, audio CD in G:, and [R] handed D: to
# ripaudio). Which drive each rip uses comes from its log / the volume label
# (Get-MakeMkvBusyDrives), cyanrip and ripaudio claims as in the normal path; the disc
# labels come from Windows' bounded per-drive query, the same one the next-free-drive
# check below uses. No disc is read.
if ($DriveIndex -lt 0 -and $preMkvRunning -and $script:MusicLibraryChosen) {
    $ripAudioDir = Get-RipAudioDir
    if ($ripAudioDir) {
        $musicState = Get-MusicDriveState -LogDir (Join-Path $script:Config_TempRoot 'logs')
        $musicDrives = $musicState.Drives
        $musicMkvBusy = $musicState.MkvBusy
        $musicAudioBusy = $musicState.AudioBusy
        $pick = Select-MusicOfferDrive -WinDrives $musicDrives -DefaultLetter $driveLetter
        Write-Host "`nThat is a music library. Ripping a music CD? ripaudio does those (ripdisc only rips DVDs / Blu-rays)." -ForegroundColor Cyan
        foreach ($l in @($musicMkvBusy | Sort-Object -Unique)) {
            $label = @($musicDrives | Where-Object { $_.Letter -eq $l -and $_.DiscName } | ForEach-Object { " [$($_.DiscName)]" }) -join ''
            Write-Host "  $l$label is being ripped by MakeMKV." -ForegroundColor DarkGray
        }
        foreach ($l in @($musicAudioBusy | Where-Object { $musicMkvBusy -notcontains $_ })) {
            Write-Host "  $l is already being ripped by ripaudio." -ForegroundColor DarkGray
        }
        if ($musicState.RipCount -gt $musicMkvBusy.Count) {
            Write-Host "  (Another MakeMKV rip is running on a drive that could not be told; an audio CD drive is never that one.)" -ForegroundColor DarkGray
        }
        if ($pick.FreeAudio.Count -gt 1) {
            Write-Host "  Audio CDs in: $($pick.FreeAudio -join ', ') - run ripaudio again for the others afterwards" -ForegroundColor DarkGray
        }
        if (-not $pick.Letter) {
            Write-Host "  Every drive is busy - wait for those rips to finish." -ForegroundColor Yellow
        } else {
            $what = if ($pick.IsAudio) { "the audio CD in $($pick.Letter)" } else { "a CD in $($pick.Letter)" }
            Write-Host "  [R] Rip $what with rip-audio.ps1 now  (Enter, or automatically after 10s)" -ForegroundColor White
        }
        if ((Read-MusicOfferChoice -CanRip ([bool]$pick.Letter)) -eq 'R') { Start-RipAudioAndExit -DriveLetter $pick.Letter -RipAudioDir $ripAudioDir }
    }
}
if ($DriveIndex -lt 0 -and -not $preMkvRunning) {
    $winDrives = @(Get-WindowsOpticalDrives)
    # Drives ripaudio (cyanrip) is ripping right now: marked busy, so the offers below pick
    # a free drive and never list a busy one as "rip this instead"
    # Also drives a rip-audio.ps1 window has just picked but not yet started cyanrip on
    # (prompts, lookup, countdown): ripaudio claims them the moment they are picked.
    $cyBusy = @(@(Get-CyanripBusyDrives) + @(Get-RipDriveClaimLetters) | Sort-Object -Unique)
    foreach ($w in $winDrives) { if ($cyBusy -contains $w.Letter) { $w.Busy = $true } }
    # A drive ripaudio is busy with is not touched at all: cyanrip only rips audio CDs, so
    # that is its type. Probing it (volume label, root folder) could disturb the live rip.
    $winTypes = @{}
    foreach ($w in $winDrives) {
        $winTypes[$w.Letter] = if ($w.Busy) { 'Audio CD' } else { Get-DiscTypeLabel -DriveLetter $w.Letter }
    }

    # ========== MUSIC LIBRARY OFFER ==========
    # A library named like "Music" was picked: most likely an audio CD, so offer ripaudio
    # first: [R] on Enter or after 10 s; [C] carries on with ripdisc (a concert DVD / Blu-ray).
    if ($script:MusicLibraryChosen) {
        $ripAudioDir = Get-RipAudioDir
        if ($ripAudioDir) {
            $audioDrives = @($winDrives | Where-Object { $winTypes[$_.Letter] -eq 'Audio CD' })
            $freeAudio = @($audioDrives | Where-Object { -not $_.Busy })
            # The default drive if it is free, else the first free audio CD drive, else (all
            # busy, or no audio CD seen) the default drive - ripaudio then says what is wrong
            $offerLetter = if (@($freeAudio | Where-Object { $_.Letter -eq $driveLetter }).Count -gt 0) { $driveLetter }
                elseif ($freeAudio.Count -gt 0) { $freeAudio[0].Letter } else { $driveLetter }
            $offerWhat = if ($winTypes[$offerLetter] -eq 'Audio CD') { "the audio CD in $offerLetter" } else { "a CD in $offerLetter" }
            Write-Host "`nThat is a music library. Ripping a music CD? ripaudio does those (ripdisc only rips DVDs / Blu-rays)." -ForegroundColor Cyan
            foreach ($b in @($audioDrives | Where-Object { $_.Busy })) {
                Write-Host "  $($b.Letter) is already being ripped by ripaudio." -ForegroundColor DarkGray
            }
            if ($freeAudio.Count -gt 1) {
                Write-Host "  Audio CDs in: $(($freeAudio | ForEach-Object { $_.Letter }) -join ', ') - run ripaudio again for the others afterwards" -ForegroundColor DarkGray
            }
            if ($audioDrives.Count -gt 0 -and $freeAudio.Count -eq 0) {
                Write-Host "  Every audio CD drive is busy - wait for those rips to finish." -ForegroundColor Yellow
            } else {
                Write-Host "  [R] Rip $offerWhat with rip-audio.ps1 now  (Enter, or automatically after 10s)" -ForegroundColor White
            }
            $canRip = -not ($audioDrives.Count -gt 0 -and $freeAudio.Count -eq 0)
            if ((Read-MusicOfferChoice -CanRip $canRip) -eq 'R') { Start-RipAudioAndExit -DriveLetter $offerLetter -RipAudioDir $ripAudioDir }
        }
    }

    $audioLetter = Get-AudioCdShortcutDrive -TargetLetter $driveLetter -DriveGiven:$PSBoundParameters.ContainsKey('Drive') `
        -DiscTypes $winTypes -BusyLetters $cyBusy
    if ($audioLetter) {
        if ($audioLetter -ne $driveLetter) {
            $why = if ($cyBusy -contains $driveLetter) { "is already being ripped by ripaudio" } else { "has no disc to rip" }
            Write-Host "$driveLetter $why, and no drive holds a DVD or Blu-ray - using $audioLetter." -ForegroundColor Yellow
        }
        Invoke-AudioCdGuard -DriveLetter $audioLetter -DrvLines $winDrives -GetDiscType { param($l) $winTypes[$l] }
    }
}

# ========== ANOTHER MAKEMKV RIP RUNNING: USE THE NEXT FREE DRIVE ==========
# MakeMKV's drive query waits behind a running rip (2026-11-26: it timed out asking about
# D:, the drive being ripped, while the new disc sat in F:). Work out from Windows and the
# running rip's log which drive is busy, move on to the free drive with a DVD / Blu-ray,
# and take its disc:N without asking MakeMKV when that is certain.
$script:FreeDriveIndex = -1
$mkvWinDrives = @()
if ($DriveIndex -lt 0 -and $preMkvRunning) {
    $mkvRips = @(Get-MakeMkvRips)
    if ($mkvRips.Count -gt 0) {
        $mkvWinDrives = @(Get-WindowsOpticalDrives)
        $mkvBusy = @(Get-MakeMkvBusyDrives -Rips $mkvRips -LogDir (Join-Path $script:Config_TempRoot 'logs') -WinDrives $mkvWinDrives)
        $mkvBusyLetters = @($mkvBusy | Where-Object { $_.Letter } | ForEach-Object { $_.Letter })
        foreach ($w in $mkvWinDrives) { if ($mkvBusyLetters -contains $w.Letter) { $w.Busy = $true } }
        if ($mkvBusyLetters -contains $driveLetter) {
            if ($PSBoundParameters.ContainsKey('Drive')) {
                Write-Host "`n$driveLetter is already being ripped by another MakeMKV run - wait for it to finish, or pick another drive with -Drive." -ForegroundColor Red
                exit 1
            }
            $auto = Select-AutoVideoDrive -DrvLines $mkvWinDrives -CurrentLetter $driveLetter
            $nextLetter = $null
            if ($auto.Action -eq 'switch') {
                $v = $auto.Drives[0]
                Write-Host "$driveLetter is busy with another rip - using $($v.Letter)$(if ($v.DiscName) { " [$($v.DiscName)]" }), the next drive with a $($v.DiscType) (pass -Drive to choose)." -ForegroundColor Cyan
                $nextLetter = $v.Letter
            } elseif ($auto.Action -eq 'ask') {
                Write-Host "$driveLetter is busy with another rip, and $($auto.Drives.Count) other drives have a DVD or Blu-ray." -ForegroundColor Cyan
                $nextLetter = Read-OtherDrive -Drives $auto.Drives
            }
            if (-not $nextLetter) {
                Write-Host "`n$driveLetter is busy with another rip, and no other drive holds a DVD or Blu-ray to start." -ForegroundColor Yellow
                $missing = @(Get-DisconnectedOpticalDrives)
                if ($missing.Count -gt 0) {
                    Write-Host "Not connected (Windows knows these drives but cannot see them now): $($missing -join ', ')" -ForegroundColor Yellow
                }
                Write-Host "Put the disc in a free drive and run this again." -ForegroundColor Yellow
                exit 1
            }
            $driveLetter = Get-NormalizedDriveLetter $nextLetter
            $driveDescription = "Drive $driveLetter"
        }
        # Every running rip's drive known, and this the only free drive: its index is certain
        $freeDrives = @($mkvWinDrives | Where-Object { -not $_.Busy })
        if ($mkvBusyLetters.Count -eq $mkvRips.Count -and $freeDrives.Count -eq 1 -and $freeDrives[0].Letter -eq $driveLetter) {
            $script:FreeDriveIndex = Get-FreeDriveIndex -BusyIndices @($mkvRips | ForEach-Object { $_.Index }) -DriveCount $mkvWinDrives.Count
        }
    }
}

# Now wake the target drive for MakeMKV - only when it is known to be free: not being ripped
# by ripaudio, and no other MakeMKV running (its disc:N is unknown until the lookup, so no
# drive is touched mid-rip). -DriveIndex runs never get here with a real letter.
if ($DriveIndex -lt 0 -and -not $preMkvRunning -and $cyBusy -notcontains $driveLetter) {
    $null = Test-Path "${driveLetter}\" -ErrorAction SilentlyContinue
}

if ($DriveIndex -ge 0) {
    $discSource = "disc:$DriveIndex"
} elseif ($script:FreeDriveIndex -ge 0) {
    # Worked out above without MakeMKV (it would wait behind the running rip)
    $discSource = "disc:$($script:FreeDriveIndex)"
    $drvLines = @($mkvWinDrives)
    $freeDrv = @($mkvWinDrives | Where-Object { $_.Letter -eq $driveLetter }) | Select-Object -First 1
    $script:TargetDiscLabel = if ($freeDrv) { $freeDrv.DiscName } else { "" }
    foreach ($d in $mkvWinDrives) {
        $tag = if ($d.Busy) { " (busy - another rip)" } elseif ($d.Letter -eq $driveLetter) { " <--" } else { "" }
        Write-Host "  $($d.Letter) - $($d.Name)$(if ($d.DiscName) { " [$($d.DiscName)]" })$tag" -ForegroundColor $(if ($d.Busy) { 'DarkYellow' } else { 'Gray' })
    }
    Write-Host "Using $discSource for $driveLetter (the only free drive; MakeMKV not asked while the other rip runs)" -ForegroundColor Green
} else {
    # Find which disc:N indices are already in use by running makemkvcon processes
    $busyIndices = @()
    $mkvProcs = Get-Process -Name "makemkvcon64","makemkvcon" -ErrorAction SilentlyContinue
    foreach ($proc in $mkvProcs) {
        try {
            $cmdLine = (Get-CimInstance Win32_Process -Filter "ProcessId = $($proc.Id)" -ErrorAction SilentlyContinue).CommandLine
            if ($cmdLine -match 'disc:(\d+)') {
                $busyIndices += [int]$Matches[1]
            }
        } catch {}
    }

    # Check for cached drive mapping (5-minute TTL) to avoid slow re-queries
    $drvCacheFile = Join-Path $env:TEMP "makemkv-drive-cache.txt"
    $drvCacheTTL = 5  # minutes
    $drvOutput = Read-DriveCache -CacheFile $drvCacheFile -MakeMkvPath $makemkvconPath -TtlMinutes $drvCacheTTL
    if ($drvOutput) { Write-Host "Looking up drive $driveLetter (cached)..." -ForegroundColor Gray }
    if (-not $drvOutput) {
        # 20s per attempt, with a live countdown, then [R]etry. A cold USB drive can take
        # ~30-35s to answer on its own (seen live), but the drive keeps spinning up while we
        # wait, so a retry after 20s is usually quick - better than sitting through a fixed
        # 60s (user request 2026-11-22). Up to 3 attempts.
        # While another rip runs, MakeMKV answers slowly (it waits behind that rip): allow 60s
        $drvQueryTimeoutSec = if ($preMkvRunning) { 60 } else { 20 }
        $drvQueryMaxAttempts = 3
        $drvQueryExitedInTime = $false
        for ($drvAttempt = 1; $drvAttempt -le $drvQueryMaxAttempts; $drvAttempt++) {
            Write-Host "Looking up drive $driveLetter in MakeMKV..." -ForegroundColor Gray
            # Run this as a real Process with a hard timeout, not a plain `&` call - `&` has no
            # timeout mechanism at all, and MakeMKV's own drive probe can hang indefinitely when a
            # physical drive is malfunctioning (seen live: a USB DVD drive that had started
            # dropping connection made this exact query hang for 5+ minutes with nothing to show
            # for it). Only stdout is redirected, matching the main rip step further down -
            # MakeMKV's error lines land on stdout, not stderr.
            $drvProc = New-Object System.Diagnostics.Process
            $drvProc.StartInfo.FileName = $makemkvconPath
            $drvProc.StartInfo.Arguments = "-r info disc:9999"
            $drvProc.StartInfo.UseShellExecute = $false
            $drvProc.StartInfo.RedirectStandardOutput = $true
            $drvProc.StartInfo.RedirectStandardError = $false
            $drvProc.StartInfo.CreateNoWindow = $true
            $drvProc.Start() | Out-Null

            # Countdown on one line (only once it is clearly not instant)
            $drvTick = { param($s) if ($s -ge 3) { Write-Host -NoNewline "`r  waiting for the drive... ${s}s / ${drvQueryTimeoutSec}s " -ForegroundColor DarkGray } }
            $drvQueryExitedInTime = Wait-ProcessWithTimeout -Process $drvProc -TimeoutSec $drvQueryTimeoutSec -OnTick $drvTick
            Write-Host -NoNewline "`r$(' ' * 50)`r"
            if ($drvQueryExitedInTime) { break }

            # Leftover makemkvcon from a Ctrl+C'd run? Then a retry cannot help - say so below.
            $otherMkvProcs = @(Get-Process -Name "makemkvcon", "makemkvcon64" -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne $drvProc.Id })
            if ($drvAttempt -ge $drvQueryMaxAttempts -or $otherMkvProcs.Count -gt 0) { break }
            Write-Host "No answer from MakeMKV after ${drvQueryTimeoutSec}s - the drive may still be spinning up." -ForegroundColor Yellow
            $drvRetry = "$(Read-Host '[R] Retry (usually quick once the drive is awake) / Enter = R / [A] Abort')".Trim().ToUpper()
            if ($drvRetry -eq 'A') { break }
        }

        if (-not $drvQueryExitedInTime) {
            # No $script:LogFile exists yet at this point - LOGGING SETUP runs later, once a
            # drive has actually been identified - so there is nothing to write this to. Make
            # the console output carry the same information a log entry would instead.
            Write-Host "`n========================================" -ForegroundColor Red
            $drvTries = [math]::Min($drvAttempt, $drvQueryMaxAttempts)
            Write-Host "MakeMKV drive query timed out ($drvTries attempt$(if ($drvTries -ne 1) { 's' }) of ${drvQueryTimeoutSec}s)" -ForegroundColor Red
            Write-Host "========================================" -ForegroundColor Red
            Write-Host "No session log exists yet for this run - logging only starts once a drive is" -ForegroundColor Gray
            Write-Host "identified, and this failed before that point." -ForegroundColor Gray

            # A previous run that was Ctrl+C'd can leave its own makemkvcon64.exe still running
            # and holding the drive exclusively - PowerShell's Ctrl+C does not kill a script's
            # child processes for you. That looks identical to a hung/disconnected drive from
            # here, so surface it explicitly rather than just guessing "malfunctioning".
            # ($otherMkvProcs was gathered in the retry loop above.)
            if ($otherMkvProcs.Count -gt 0) {
                # A running rip (its PowerShell still alive) is NOT a leftover - never tell the
                # user to kill it (2026-11-24: this advice pointed at a live Michael Collins rip).
                $mkvInfo = @(Get-MakeMkvProcessInfo -Ids @($otherMkvProcs | ForEach-Object { $_.Id }))
                $active = @($mkvInfo | Where-Object { $_.Active })
                $orphans = @($mkvInfo | Where-Object { -not $_.Active })
                if ($active.Count -gt 0) {
                    Write-Host "`nLikely cause: another rip is running right now - MakeMKV answers one job at a time:" -ForegroundColor Yellow
                    foreach ($a in $active) { Write-Host "  PID $($a.Id): $($a.What)" -ForegroundColor White }
                    Write-Host "That is not a leftover - do NOT close it. Run this again when it finishes," -ForegroundColor Yellow
                    Write-Host "or pass -Drive and -DriveIndex <N> to skip this lookup." -ForegroundColor Yellow
                }
                if ($orphans.Count -gt 0) {
                    $pidList = ($orphans | ForEach-Object { $_.Id }) -join ", "
                    Write-Host "`nLeftover MakeMKV process(es) whose script has ended (PID $pidList) - probably a rip" -ForegroundColor Yellow
                    Write-Host "stopped with Ctrl+C, still holding the drive. Close just those with:" -ForegroundColor Yellow
                    Write-Host "  Stop-Process -Id $pidList -Force" -ForegroundColor White
                }
            } else {
                Write-Host "`nNo other MakeMKV process is currently running, so this isn't a leftover process" -ForegroundColor Gray
                Write-Host "holding the drive. Other likely causes:" -ForegroundColor Gray
                Write-Host "  - The drive is just slow to spin up from idle - simply retrying often works" -ForegroundColor Gray
                Write-Host "  - The drive/cable/hub genuinely disconnected - check the physical connection" -ForegroundColor Gray
            }

            Write-Host "`n--- RETRY OPTIONS ---" -ForegroundColor Cyan
            Write-Host "  1. Re-run the exact same command - a slow-spin-up drive often succeeds on retry" -ForegroundColor White
            Write-Host "  2. If you already know the MakeMKV drive index, skip this lookup entirely:" -ForegroundColor White
            Write-Host "       -DriveIndex <N>   (e.g. -DriveIndex 0 or -DriveIndex 1)" -ForegroundColor Gray
            Write-Host "  3. If this keeps happening on the same drive, check Task Manager for a" -ForegroundColor White
            Write-Host "     leftover makemkvcon64.exe process even after this script exits" -ForegroundColor Gray
            exit 1
        }

        # Safe to read now without blocking: the process has already exited, so its stdout
        # pipe is closed and ReadToEnd() returns immediately with whatever it wrote.
        $drvOutput = @($drvProc.StandardOutput.ReadToEnd() -split "`r?`n")
        if ($drvProc.ExitCode -ne 0) {
            Write-Host "ERROR: MakeMKV drive query failed (exit code $($drvProc.ExitCode))" -ForegroundColor Red
            exit 1
        }
        # Cache the output for subsequent runs - only a clean enumeration from a real
        # makemkvcon (see Write-DriveCache).
        $drvNoCache = Write-DriveCache -CacheFile $drvCacheFile -MakeMkvPath $makemkvconPath -Lines $drvOutput
        if ($drvNoCache -eq 'read errors') {
            Write-Host "Not caching drive list — a drive reported read errors during enumeration; will re-query next run." -ForegroundColor DarkYellow
        }
    }

    $matchedIndex = -1
    $drvLines = @()
    foreach ($line in $drvOutput) {
        $trimmed = "$line".Trim()
        if ($trimmed -match '^DRV:(\d+),(\d+),\d+,\d+,"([^"]*)","([^"]*)","([^"]*)"') {
            $drvIdx = [int]$Matches[1]
            $drvFlag = [int]$Matches[2]
            $drvName = $Matches[3]
            $drvDiscName = $Matches[4]
            $drvLetter = $Matches[5]
            if ($drvFlag -lt 256) {
                $isBusy = $busyIndices -contains $drvIdx
                $displayDiscName = $drvDiscName
                # For OUR target drive specifically, prefer a live Windows volume-label query
                # over the enumerated MakeMKV name. $drvOutput can be up to 5 minutes stale
                # (the cache above), so after a disc swap within that window this would
                # otherwise keep showing the PREVIOUS disc's name/label — both here in the
                # listing and later, via $script:TargetDiscLabel, in genre-series episode
                # naming. One extra per-drive-letter WMI query is cheap; re-enumerating every
                # drive on every run (what the cache exists to avoid) is not.
                # (No $DriveIndex check needed - this whole branch only runs when $DriveIndex
                # is unset; see the enclosing if/else above.)
                if ($drvLetter -eq $driveLetter) {
                    $liveDiscName = Get-DiscVolumeLabel -DriveLetter $drvLetter
                    if ($liveDiscName) { $displayDiscName = $liveDiscName }
                }
                $drvLines += [PSCustomObject]@{ Index = $drvIdx; Name = $drvName; DiscName = $displayDiscName; Letter = $drvLetter; Busy = $isBusy }
                if ($drvLetter -eq $driveLetter) {
                    $matchedIndex = $drvIdx
                }
            }
        }
    }

    # List all detected drives
    if ($drvLines.Count -gt 0) {
        Write-Host "MakeMKV drives:" -ForegroundColor Gray
        foreach ($d in $drvLines) {
            # Index alone isn't guaranteed unique: a drive that reconnects mid-session (seen
            # live, on a flaky USB DVD drive) can show up under two DRV: lines with the SAME
            # index - one keyed by drive letter, one by raw device path (e.g. \Device\CdRom3).
            # Require the letter match too, or every same-index entry gets tagged "<--".
            $marker = if ($d.Index -eq $matchedIndex -and $d.Letter -eq $driveLetter) { " <--" } else { "" }
            $busyTag = if ($d.Busy) { " (busy)" } else { "" }
            $discLabel = if ($d.DiscName) { " [$($d.DiscName)]" } else { "" }
            # Shown for every drive, not just the one about to be ripped - a quick visual
            # check to catch e.g. an audio CD sitting in the drive by mistake before a rip
            # even starts, not just after MakeMKV fails on it. Skipped for a busy drive -
            # never query one mid-rip.
            $discTypeTag = ""
            if (-not $d.Busy) {
                $discType = Get-DiscTypeLabel -DriveLetter $d.Letter
                if ($discType) { $discTypeTag = " ($discType)" }
            }
            $color = if ($d.Busy) { "DarkYellow" } else { "Gray" }
            Write-Host "  disc:$($d.Index) = $($d.Letter) - $($d.Name)$discLabel$discTypeTag$busyTag$marker" -ForegroundColor $color
        }
    }

    # ========== NO -Drive: USE THE DRIVE THAT HOLDS THE DVD / BLU-RAY ==========
    # The configured default is only a guess. When it holds no video disc (an audio CD, no
    # disc, or it is not in MakeMKV's list at all), take the one other free drive that does,
    # or ask when several do. An explicit -Drive / -DriveIndex is never second-guessed.
    if (-not $PSBoundParameters.ContainsKey('Drive')) {
        $autoDrive = Select-AutoVideoDrive -DrvLines $drvLines -CurrentLetter $driveLetter
        $pickedLetter = $null
        if ($autoDrive.Action -eq 'switch') {
            $v = $autoDrive.Drives[0]
            $why = if ($autoDrive.CurrentBusy) { " is busy with another rip" } elseif ($autoDrive.CurrentType) { " ($($autoDrive.CurrentType)) has no DVD or Blu-ray" } else { " has no DVD or Blu-ray" }
            Write-Host "$driveLetter$why - using $($v.Letter)$(if ($v.DiscName) { " [$($v.DiscName)]" }), the only drive with a $($v.DiscType) (pass -Drive to choose)." -ForegroundColor Cyan
            $pickedLetter = $v.Letter
        } elseif ($autoDrive.Action -eq 'ask') {
            Write-Host "$driveLetter$(if ($autoDrive.CurrentBusy) { ' is busy with another rip' } else { ' has no DVD or Blu-ray' }), but $($autoDrive.Drives.Count) other drives have one." -ForegroundColor Cyan
            $pickedLetter = Read-OtherDrive -Drives $autoDrive.Drives
        }
        if ($pickedLetter) {
            $driveLetter = Get-NormalizedDriveLetter $pickedLetter
            $driveDescription = "Drive $driveLetter"
            $hit = @($drvLines | Where-Object { $_.Letter -eq $driveLetter }) | Select-Object -First 1
            $matchedIndex = if ($hit) { $hit.Index } else { -1 }
        } elseif (-not ($autoDrive.CurrentType -in @('DVD-Video', 'Blu-ray'))) {
            # Nothing better here: say so when a known drive has dropped off (flaky USB hub)
            $missing = @(Get-DisconnectedOpticalDrives)
            if ($missing.Count -gt 0) {
                Write-Host "Not connected (Windows knows these drives but cannot see them now): $($missing -join ', ')" -ForegroundColor Yellow
                Write-Host "  If the disc you want is in one of them, check its USB cable or hub, then run this again." -ForegroundColor Yellow
            }
        }
    }

    if ($matchedIndex -ge 0) {
        $discSource = "disc:$matchedIndex"
        # See Select-MatchedDrive: without matching on Letter too, $matchedDrv.Name below could
        # silently become a 2-element array when there's an index collision - PowerShell string
        # interpolation then joins both values with a space, e.g. "Drive Name Drive Name" in the
        # confirmation line, and the same corruption reaches $script:TargetDriveName /
        # $script:TargetDiscLabel.
        $matchedDrv = Select-MatchedDrive -DrvLines $drvLines -MatchedIndex $matchedIndex -DriveLetter $driveLetter
        # Remember MakeMKV's name for this drive so Step 1 can ignore read errors from other drives
        $script:TargetDriveName = $matchedDrv.Name
        # Remember the disc's volume label too - genre-series mode uses it to name episodes.
        # MakeMKV leaves DiscName empty for some drives (seen on USB opticals), so this may
        # be blank; Get-DiscVolumeLabel falls back to Windows for the same drive letter.
        $script:TargetDiscLabel = $matchedDrv.DiscName
        Write-Host "Using disc:$matchedIndex ($($matchedDrv.Name))" -ForegroundColor Green
    } else {
        # Clear stale cache on failure
        if (Test-Path $drvCacheFile) { Remove-Item $drvCacheFile -Force }
        Write-Host "ERROR: Drive $driveLetter not found in MakeMKV drive list." -ForegroundColor Red
        if ($drvLines.Count -gt 0) {
            Write-Host "Available MakeMKV drives:" -ForegroundColor Yellow
            foreach ($d in $drvLines) {
                Write-Host "  disc:$($d.Index) = $($d.Letter) - $($d.Name)" -ForegroundColor Gray
            }
        } else {
            Write-Host "No optical drives detected by MakeMKV." -ForegroundColor Yellow
        }
        exit 1
    }
}

# ========== AUDIO CD GUARD ==========
# MakeMKV rips video discs only. An audio CD used to get as far as Step 1 (SCSI "ILLEGAL
# MODE FOR THIS TRACK", caught there too) - and without -title it was even offered film
# titles for the label "Audio CD". Stop here instead and hand over to ripaudio. Same
# -DriveIndex caveat as the Step 1 check: the letter is only trusted when no index was
# used, or -Drive was given.
if (($DriveIndex -lt 0 -or $PSBoundParameters.ContainsKey('Drive')) -and (Get-DiscTypeLabel -DriveLetter $driveLetter) -eq 'Audio CD') {
    Invoke-AudioCdGuard -DriveLetter $driveLetter -DrvLines $drvLines
}

# ========== NO DISC GUARD ==========
# MakeMKV lists drives whether or not a disc is in them, so an empty drive used to get as far
# as auto-discovery (0 titles found) and then offer title searches (2026-11-27, D: empty).
# Stop here instead. Same -DriveIndex caveat as the audio CD guard.
if ($DriveIndex -lt 0 -or $PSBoundParameters.ContainsKey('Drive')) {
    while ($true) {
        $discState = Get-DriveDiscState -DriveLetter $driveLetter
        if ($discState -eq 'ok') { break }
        if ($discState -eq 'empty') {
            Write-Host "`nNo disc in $driveLetter - nothing to rip." -ForegroundColor Yellow
            Write-Log "No disc in $driveLetter - stopped before discovery"
            Write-Host "  [R] Retry (put a disc in first)" -ForegroundColor White
        } else {
            Write-Host "`nWindows cannot read the disc in $driveLetter (dirty or damaged, or still loading)." -ForegroundColor Yellow
            Write-Log "Disc in $driveLetter not readable by Windows"
            Write-Host "  [R] Retry" -ForegroundColor White
            Write-Host "  [C] Carry on anyway (let MakeMKV try)" -ForegroundColor White
        }
        Write-Host "  [A] or Enter: stop" -ForegroundColor Gray
        $noDiscChoice = "$(Read-Host 'Choice')".Trim().ToUpper()
        if ($noDiscChoice -eq 'R') { continue }
        if ($noDiscChoice -eq 'C' -and $discState -eq 'unreadable') {
            Write-Log "User chose to carry on with an unreadable disc in $driveLetter"
            break
        }
        exit 1
    }
}

# ========== BLU-RAY CHECK WITH -title ==========
# Auto-discovery switches Blu-ray mode on by itself (it reads the disc type). With -title it
# never ran, so a Blu-ray ripped without -Bluray was only caught after the rip by the
# 8.5 GB size guard - which misses a Blu-ray whose titles are all smaller (TV episodes,
# short films), and those would be encoded in DVD mode with PGS subtitles burned in. Ask
# up front instead (Enter = Yes). Same -DriveIndex caveat as the audio CD guard.
if (Test-ShouldAskBluray -TitleGiven:($title -ne "") -Bluray:$Bluray `
        -LetterTrusted:($DriveIndex -lt 0 -or $PSBoundParameters.ContainsKey('Drive')) `
        -DiscType { Get-DiscTypeLabel -DriveLetter $driveLetter }) {
    Write-Host "`n$driveLetter holds a Blu-ray (BDMV folder found), but -Bluray was not passed." -ForegroundColor Yellow
    Write-Host "In DVD mode HandBrake burns the Blu-ray's PGS subtitles into the picture." -ForegroundColor Gray
    $bdAnswer = Read-Host "Rip in Blu-ray mode? [Y]es / [N]o (Enter = Yes)"
    if ($null -eq $bdAnswer -or "$bdAnswer".Trim() -eq '' -or "$bdAnswer".Trim().ToUpper() -eq 'Y') {
        $Bluray = $true
        Write-Host "Blu-ray mode enabled" -ForegroundColor Green
        $script:BlurayPromptNote = "Blu-ray disc detected with -title; user chose Blu-ray mode"
    } else {
        Write-Host "Continuing in DVD mode" -ForegroundColor Yellow
        $script:BlurayPromptNote = "Blu-ray disc detected with -title; user chose DVD mode"
    }
}

# Set by auto-discovery (TheDiscDB) or by plain -Series naming further down
$script:DiscDbLookup = $null
$titleWasGiven = $title -ne ""
$script:DiscLabelNote = $null
$script:PickedTitleNote = $null
$script:PickedImdbId = $null
$script:SeriesHintNote = $null
if ($title -eq "") {
    # No title provided - run full discovery
    $discoverySource = $discSource
    if ($DriveIndex -ge 0) {
        $driveHint = "drive index $DriveIndex ($discoverySource)"
    } elseif ($Drive) {
        $driveHint = "$driveLetter ($discoverySource)"
    } else {
        $driveHint = "first available drive ($discoverySource)"
    }

    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host "AUTO-DISCOVERY MODE" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    # FAST PATH: discovery only needs the disc's label and type, and Windows can give both
    # in well under a second (volume label + VIDEO_TS/BDMV folder check). MakeMKV's full
    # `info` scan reads every title on the disc - minutes on some DVDs - for nothing else
    # used here (MakeMKV re-reads the disc in Step 1 anyway). Only fall back to the scan when
    # the letter cannot be trusted (-DriveIndex without -Drive) or Windows gives no label/type.
    $discInfo = $null
    $letterTrusted = ($DriveIndex -lt 0 -or $PSBoundParameters.ContainsKey('Drive'))
    if ($letterTrusted) {
        $fastType = Get-DiscTypeLabel -DriveLetter $driveLetter
        # Live Windows label first: the MakeMKV drive list may come from the 5-minute cache,
        # so its label could belong to a disc that has since been swapped out.
        $fastLabel = Get-DiscVolumeLabel -DriveLetter $driveLetter
        if (-not $fastLabel) { $fastLabel = $script:TargetDiscLabel }
        if ($fastLabel -and $fastType -in @('DVD-Video', 'Blu-ray')) {
            $discInfo = @{ DiscType = $fastType; DiscName = $fastLabel; VolumeLabel = $fastLabel; Titles = @(); Fast = $true }
        }
    }

    if ($discInfo) {
        Write-Host "No -title provided. Read the disc label from $driveHint (no full MakeMKV scan needed)" -ForegroundColor Yellow
    } else {
        Write-Host "No -title provided. Scanning $driveHint..." -ForegroundColor Yellow
        Write-Host "(MakeMKV reads every title on the disc - this can take a few minutes; progress is shown below)" -ForegroundColor Gray
        $discInfo = Get-DiscInfo -DiscSource $discoverySource
    }

    $cleanResult = $null
    $rawLabel = $script:TargetDiscLabel
    if ($discInfo) {
        $script:DiscType = $discInfo.DiscType
        Write-Host "`nDisc Type: $($discInfo.DiscType)" -ForegroundColor White
        Write-Host "Disc Name: $($discInfo.DiscName)" -ForegroundColor White
        if ($discInfo.VolumeLabel -and $discInfo.VolumeLabel -ne $discInfo.DiscName) {
            Write-Host "Volume Label: $($discInfo.VolumeLabel)" -ForegroundColor Gray
        }
        if (-not $discInfo.Fast) { Write-Host "Titles on disc: $($discInfo.Titles.Count)" -ForegroundColor White }
        if ($discInfo.DiscName) { $rawLabel = $discInfo.DiscName }

        # Auto-detect Blu-ray from disc type
        if ($discInfo.DiscType -match '(?i)blu-?ray') {
            $Bluray = $true
            Write-Host "Blu-ray detected - enabling Blu-ray mode" -ForegroundColor Green
        }
    } else {
        Write-Host "Disc info not available from MakeMKV." -ForegroundColor Yellow
    }

    # Season/disc hints come from the label even when it is too generic to search on
    if ($rawLabel) {
        $cleanResult = Clean-DiscName -RawName $rawLabel
        Write-Host "`nCleaned label: $($cleanResult.CleanedTitle)" -ForegroundColor White
        if ($cleanResult.SeasonHint -gt 0) {
            Write-Host "Season hint: $($cleanResult.SeasonHint)" -ForegroundColor White
        }
        if ($cleanResult.DiscHint -gt 0) {
            Write-Host "Disc hint: $($cleanResult.DiscHint)" -ForegroundColor White
        }
    }

    # TheDiscDB identifies the exact pressing from its file sizes. The result is kept in
    # $script:DiscDbLookup so plain -Series naming below reuses it instead of asking twice.
    # Same -DriveIndex caveat as there: only trust the letter when -Drive was given.
    $discDbDriveRoot = if ($DriveIndex -ge 0 -and -not $PSBoundParameters.ContainsKey('Drive')) { "" } else { "$driveLetter\" }
    $online = Test-OnlineOnce
    $script:DiscDbLookup = Get-SeriesDiscDbLookup -DriveRoot $discDbDriveRoot -Disabled:$NoDiscDb -Offline:(-not $online) `
        -NoDriveReason "-DriveIndex used without -Drive, so the disc's drive letter is unknown (add -Drive X: to enable)"
    $discDbDisc = $script:DiscDbLookup.Disc

    # TMDb / IMDb: search on the label, or on TheDiscDB's title when the label is generic
    $searchTitle = if ($rawLabel -and -not (Test-GenericDiscLabel $rawLabel)) { $cleanResult.CleanedTitle } elseif ($discDbDisc) { $discDbDisc.MediaTitle } else { "" }
    $tmdbCandidates = if ($searchTitle -and $online) { Get-TMDbTitleCandidates -SearchTitle $searchTitle } else { @() }
    $imdbCandidates = if ($searchTitle -and $online) { Get-ImdbTitleCandidates -SearchTitle $searchTitle } else { @() }
    if (-not $searchTitle -and $online) { Write-Host "Disc label too generic for a TMDb search" -ForegroundColor Yellow }

    $candidates = Get-DiscTitleCandidates -DiscLabel $rawLabel -DiscDbDisc $discDbDisc -TmdbCandidates $tmdbCandidates -ImdbCandidates $imdbCandidates
    # Seed the year prompt's cache with this search, so picking the year-less label does not
    # repeat it (2026-10-31: "Erin Brokovich" was searched and listed twice)
    if ($searchTitle -and $online) {
        if (-not $script:YearLookupCache) { $script:YearLookupCache = @{} }
        $script:YearLookupCache["$searchTitle".Trim().ToLowerInvariant()] = @(Get-DiscTitleCandidates -TmdbCandidates $tmdbCandidates -ImdbCandidates $imdbCandidates)
    }

    # Series hint from title lengths: many similar episode-length titles. The fast path read
    # no MakeMKV titles, so read the lengths from the disc's IFO/MPLS files instead.
    $titleSecs = if ($discInfo -and -not $discInfo.Fast -and $discInfo.Titles.Count -gt 0) {
        @($discInfo.Titles | ForEach-Object { ConvertTo-DurationSeconds $_.Duration })
    } elseif ($letterTrusted) { @(Get-DiscTitleDurations -DriveRoot "$driveLetter\") } else { @() }
    $seriesHint = Get-SeriesLikelihood -DurationsSec $titleSecs
    $script:SeriesHintNote = $null
    if (@($titleSecs).Count -gt 0) {
        $realTitles = @($titleSecs | Where-Object { $_ -ge 120 }).Count
        Write-Host "Titles longer than 2 min: $realTitles" -ForegroundColor White
    }
    if ($seriesHint.LooksLikeSeries -and -not $Series) {
        Write-Host "This disc looks like a TV series: $($seriesHint.Reason)" -ForegroundColor Green
        $script:SeriesHintNote = "Series hint from title lengths: $($seriesHint.Reason)"
        # TV rows go first (an exact TheDiscDB match keeps the top spot)
        $top = @($candidates | Select-Object -First 1 | Where-Object { "$($_.Source)" -match 'TheDiscDB' })
        $rest = @($candidates | Where-Object { $top -notcontains $_ })
        $candidates = @($top) + @($rest | Where-Object { $_.MediaType -eq 'tv' }) + @($rest | Where-Object { $_.MediaType -ne 'tv' })
    }
    # [R] in the pick list re-runs the online searches with the user's own text (adding
    # the year often finds what IMDb's short popularity-ranked list left out). Offline: no [R].
    $searchAgain = if ($online) {
        { param($q) Get-DiscTitleCandidates -DiscLabel $rawLabel -DiscDbDisc $discDbDisc `
            -TmdbCandidates @(Get-TMDbTitleCandidates -SearchTitle $q) -ImdbCandidates @(Get-ImdbTitleCandidates -SearchTitle $q) }
    } else { $null }
    $otherDrives = if ($drvLines) { Get-OtherDiscDrives -DrvLines $drvLines -CurrentLetter $driveLetter } else { @() }
    $picked = Read-TitleChoice -Candidates $candidates -Search $searchAgain -OtherDrives $otherDrives
    if ($picked -and $picked.Source -eq 'switch-drive') {
        Write-Host "`nRestarting on $($picked.SwitchDrive)..." -ForegroundColor Cyan
        $relaunch = Get-RelaunchParams -BoundParams $script:LaunchParams -DriveLetter $picked.SwitchDrive
        & $PSCommandPath @relaunch
        exit $LASTEXITCODE
    }
    if (-not $picked) {
        Write-Host "Aborted." -ForegroundColor Yellow
        exit 0
    }
    $title = $picked.Title
    # The log file is not open yet - written out with the session header
    $script:PickedTitleNote = "Title picked from disc: $(Format-TitleCandidate $picked -WithIds)"
    $script:PickedImdbId = $picked.ImdbId
    # Later TMDb season lookups reuse the id instead of searching again
    $tmdbResult = if ($picked.TmdbId) { @{ Title = $picked.Title; Year = $picked.Year; MediaType = $picked.MediaType; Id = $picked.TmdbId } } else { $null }
    if ($picked.MediaType -eq 'tv' -and -not $Series) {
        $Series = $true
        Write-Host "TV series detected - enabling Series mode" -ForegroundColor Green
    } elseif ($seriesHint.LooksLikeSeries -and -not $Series -and -not $script:IsGenreSeries) {
        # Picked a film (or the bare label) but the titles say episodes: ask, never assume
        Write-Host "`nThe disc has $($seriesHint.Reason) - that looks like TV episodes." -ForegroundColor Yellow
        $ans = "$(Read-Host 'Rip as a TV series (episode naming S##-E##)? [Y]es / [N]o (Enter = Yes)')".Trim().ToUpper()
        if ($ans -eq '' -or $ans -eq 'Y') {
            $Series = $true
            Write-Host "Series mode enabled" -ForegroundColor Green
        }
    }

    # Apply season/disc hints if not already set by user (TheDiscDB's season wins over the label's)
    if ($picked.Season -gt 0 -and $Season -eq 0) {
        $Season = $picked.Season
    } elseif ($cleanResult -and $cleanResult.SeasonHint -gt 0 -and $Season -eq 0) {
        $Season = $cleanResult.SeasonHint
    }
    if ($cleanResult -and $cleanResult.DiscHint -gt 0 -and $Disc -eq 1) {
        $Disc = $cleanResult.DiscHint
    }

    # Show discovered metadata summary
    # Empty values are left out by Write-InfoTable
    Write-Host ""
    Write-InfoTable -Heading "Discovered Metadata" -Rows @(
        [pscustomobject]@{ Label = 'Title'; Value = $title }
        [pscustomobject]@{ Label = 'Year'; Value = "$($picked.Year)" }
        [pscustomobject]@{ Label = 'IMDb'; Value = $(if ($picked.ImdbId) { "$($picked.ImdbId)" }) }
        [pscustomobject]@{ Label = 'Link'; Value = $(if ($picked.ImdbId) { "https://www.imdb.com/title/$($picked.ImdbId)/" }) }
        [pscustomobject]@{ Label = 'About'; Value = "$($picked.Description)" }
        [pscustomobject]@{ Label = 'Format'; Value = $(if ($Bluray) { 'Blu-ray' } else { 'DVD' }) }
        [pscustomobject]@{ Label = 'Type'; Value = (Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray) }
        [pscustomobject]@{ Label = 'Season'; Value = $(if ($Series -and $Season -gt 0) { "$Season" }) }
        [pscustomobject]@{ Label = 'Disc'; Value = $(if ($Series) { "$Disc" }) }
    )

    # Prompt for confirmation
    $discoveryChoice = $null
    while ($null -eq $discoveryChoice) {
        $input = Read-Host "[Y] Accept (Enter) / [E] Edit title / [A] Abort"
        switch ("$input".Trim().ToUpper()) {
            { $_ -in @('', 'Y') } { $discoveryChoice = 'Y' }
            'E' {
                $newTitle = Read-Host "Enter title"
                if ($newTitle -ne "") {
                    $title = $newTitle
                }
                # Allow toggling Series mode. Enter keeps what it is now (2026-11-29: a pick
                # shown as "TV Series" was switched OFF by Enter at the old "(y/N)" prompt).
                $seriesPrompt = if ($Series) { "Is this a TV series? (Y/n)" } else { "Is this a TV series? (y/N)" }
                $seriesInput = "$(Read-Host $seriesPrompt)".Trim()
                if ($seriesInput -match '^(?i)y') { $Series = $true }
                elseif ($seriesInput -match '^(?i)n') { $Series = $false }
                if ($Series) {
                    $seasonDefault = if ($Season -gt 0) { " (Enter = $Season)" } else { " (0 for none)" }
                    $seasonInput = "$(Read-Host "Season number$seasonDefault")".Trim()
                    if ($seasonInput -match '^\d+$') { $Season = [int]$seasonInput }
                }
                # Disc number: 2026-11-29 Disc 2 of a series could not be set here, only by
                # aborting and passing -Disc 2.
                $discInput = "$(Read-Host "Disc number (Enter = $Disc)")".Trim()
                if ($discInput -match '^\d+$' -and [int]$discInput -ge 1) { $Disc = [int]$discInput }
                $discoveryChoice = 'Y'
            }
            'A' {
                Write-Host "Aborted." -ForegroundColor Yellow
                exit 0
            }
            default { Write-Host "Invalid choice. Press Enter (or Y), E, or A." -ForegroundColor Red }
        }
    }

    # Final fallback: manual input if still no title
    if ($title -eq "") {
        $title = Read-Host "Enter title manually"
        if ($title -eq "") {
            Write-Host "ERROR: No title provided. Cannot continue." -ForegroundColor Red
            exit 1
        }
    }
}
# When -title is provided, skip disc query entirely (too slow for just Blu-ray detection).
# User should pass -Bluray manually when ripping Blu-ray discs with -title.
# The disc label is already known from the drive listing, so checking it costs nothing.
if ($titleWasGiven) {
    $labelCheck = Get-DiscLabelTitleCheck -Title $title -DiscLabel $script:TargetDiscLabel
    if ($labelCheck -and $labelCheck.Agrees) {
        Write-Host "Disc label `"$($labelCheck.Label)`" matches the title" -ForegroundColor Gray
    } elseif ($labelCheck) {
        Write-Host "NOTE: the disc label reads `"$($labelCheck.Label)`" - check -title `"$title`" is right for this disc" -ForegroundColor Yellow
        # The log file is not open yet - written out next to the TheDiscDB line
        $script:DiscLabelNote = "Disc label `"$($labelCheck.Label)`" differs from -title `"$title`""
    }
}

# ========== TITLE VALIDATION ==========
# Warn if title appears to contain metadata that should be separate parameters
$titleWarnings = @()
if ($Series) {
    if ($title -match '(?i)\bseries\s*\d') {
        $titleWarnings += "Contains 'Series N' - use -Season parameter instead"
    }
    if ($title -match '(?i)\bseason\s*\d') {
        $titleWarnings += "Contains 'Season N' - use -Season parameter instead"
    }
    if ($title -match '(?i)\bdisc\s*\d') {
        $titleWarnings += "Contains 'Disc N' - use -Disc parameter instead"
    }
    if ($title -match '(?i)\bS\d{1,2}E\d') {
        $titleWarnings += "Contains episode code (e.g. S01E01) - use -Series -Season instead"
    }
}
if ($titleWarnings.Count -gt 0) {
    Write-Host "`n========================================" -ForegroundColor Red
    Write-Host "WARNING: Title may contain misplaced metadata" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "Title: `"$title`"" -ForegroundColor Yellow
    foreach ($w in $titleWarnings) {
        Write-Host "  ! $w" -ForegroundColor Yellow
    }
    Write-Host "`nExpected usage:" -ForegroundColor Cyan
    Write-Host "  .\rip-disc.ps1 -title `"Fargo`" -Series -Season 1 -Disc 2" -ForegroundColor White
    Write-Host ""
    $continueChoice = Read-Host "Continue with this title? (y/N)"
    if ($continueChoice -ne 'y' -and $continueChoice -ne 'Y') {
        Write-Host "Aborted. Please re-run with correct parameters." -ForegroundColor Yellow
        exit 0
    }
}

# Computed here (before the confirmation prompt, not after it) so the user can see and
# abort on a bad sanitization before anything is created on disk - filesystem-illegal
# characters and Windows' silent trailing-dot/space stripping (see Get-SafeTitle) both
# mean the folder/filenames actually written can differ from $title.
$safeTitle = Get-SafeTitle $title
# A title already ripped under the old "_" rule ("Strike Force_ The Story") keeps that
# folder, so Disc 2 / extras land beside Disc 1 instead of in a new "Strike Force The Story".
$legacyParents = @("Series", $script:GenreFolder, (Get-MovieParentFolder -Documentary:$Documentary -Tutorial:$Tutorial -Fitness:$Fitness `
    -Music:$Music -Surf:$Surf -Genre $Genre -Bluray:$Bluray)) | Where-Object { $_ } | ForEach-Object { Join-Path (Get-NormalizedDriveLetter $OutputDrive) $_ }
$safeTitle = Resolve-LegacySafeTitle -Title $title -SafeTitle $safeTitle -ParentDirs (@($legacyParents) + @($script:Config_TempRoot))

# ========== MOVIE FOLDER NAME (movies and genre films; series folders unchanged) ==========
# "Slow Dance" or "Slow Dance (2014)". Precedence: -Year; else an existing folder for this
# title (so Disc 2 / extras land beside Disc 1); else, with the 'title-year' style from
# setup.ps1, the year of the title picked in auto-discovery, or a lookup prompt.
$script:MediaFolderName = $safeTitle
$script:FolderYear = ""
if (-not $Series) {
    $movieParentDir = Join-Path (Get-NormalizedDriveLetter $OutputDrive) (Get-MovieParentFolder -Documentary:$Documentary `
        -Tutorial:$Tutorial -Fitness:$Fitness -Music:$Music -Surf:$Surf -Genre $Genre -Bluray:$Bluray)
    $existingFolder = Find-ExistingMediaFolder -ParentDir $movieParentDir -SafeTitle $safeTitle
    # The discovery pick's year only counts if the title was not edited afterwards
    $pickYear = if ($picked -and $picked.Year -and $picked.Title -eq $title) { "$($picked.Year)" } else { "" }
    # A picked year whose "Title (Year)" folder already exists beats a same-name folder
    # that may be a different film (Scarface 1932 vs Scarface)
    if (-not $Year -and $pickYear -and (Test-Path -LiteralPath (Join-Path $movieParentDir (Get-MediaFolderName -SafeTitle $safeTitle -Year $pickYear)) -PathType Container)) {
        $existingFolder = Get-MediaFolderName -SafeTitle $safeTitle -Year $pickYear
    }
    # No exact folder, but one spelled almost the same (a typo'd disc label or -title):
    # offer it, so the film's existing folder - and the duplicate check below - is not
    # silently bypassed by a new misspelled folder. Yes also takes that folder's spelling.
    if (-not $existingFolder -and -not (Test-Path -LiteralPath (Join-Path $movieParentDir $safeTitle) -PathType Container)) {
        $nearFolders = @(Find-NearMissMediaFolders -ParentDir $movieParentDir -SafeTitle $safeTitle)
        if ($nearFolders.Count -gt 0) {
            $nearPick = Read-NearMissFolderChoice -Title $title -ParentDir $movieParentDir -Folders $nearFolders
            if ($nearPick) {
                $title = $nearPick -replace ' \(\d{4}\)$', ''
                $safeTitle = Get-SafeTitle $title
                $existingFolder = $nearPick
                $script:NearMissFolderNote = "Title spelling taken from existing folder: $nearPick"
            }
        }
    }
    if ($Year) {
        $script:FolderYear = $Year
        $script:MediaFolderName = Get-MediaFolderName -SafeTitle $safeTitle -Year $Year
    } elseif ($existingFolder) {
        $script:MediaFolderName = $existingFolder
        if ($existingFolder -match ' \((\d{4})\)$') { $script:FolderYear = $Matches[1] }
        if ($existingFolder -ne $safeTitle) { Write-Host "Using the existing folder `"$existingFolder`"" -ForegroundColor Gray }
    } elseif ($script:Config_MovieFolderNaming -eq 'title-year') {
        if ($pickYear) {
            $script:FolderYear = $pickYear
        } elseif (Get-TitleYear $safeTitle) {
            # The title already says which year ("Musica Surfica (2008)") - no need to ask
            $script:FolderYear = Get-TitleYear $safeTitle
        } elseif (-not $script:Config_AskFolderYear) {
            Write-Host "No year for `"$title`" - the year prompt is off (setup.ps1 step 7 turns it back on; -Year YYYY sets one)." -ForegroundColor Gray
        } else {
            $yearLookup = Get-YearLookup
            $neverAsk = {
                $script:Config_AskFolderYear = $false
                if (Save-ConfigSetting -Name 'askFolderYear' -Value $false) {
                    Write-Host "OK - the year prompt is off for good. Run setup.ps1 (step 7) to turn it back on." -ForegroundColor Green
                }
            }
            $chosenYear = Read-FolderYear -Title $title -Candidates @(if ($yearLookup) { & $yearLookup $title }) -Search $yearLookup -SkipWhenNoSimilar -OnNeverAsk $neverAsk
            if ($chosenYear) { $script:FolderYear = $chosenYear }
        }
        $script:MediaFolderName = Get-MediaFolderName -SafeTitle $safeTitle -Year $script:FolderYear
    }

    # ========== EXISTING FOLDER: SUSPECTED DUPLICATES ==========
    # Re-ripping a film you have (for its extras, or a better copy) used to give no warning:
    # -Extras re-ripped every title, the film included, and Disc 1 silently moved to a
    # "Title (Year)" folder. Show a table of the disc's titles against the folder's files
    # (same length = probably the same title) before anything is ripped, and let the user
    # open the suspected duplicates, rip a different edition under its own name, or stop.
    # This disc's title lengths ({ Seconds; Source }), read once for the two checks below.
    # The drive letter is only trusted when -Drive was given or no -DriveIndex was used.
    $discSecs = $null
    $readDiscSecs = {
        $secs = @()
        if ($DriveIndex -lt 0 -or ($script:LaunchParams -and $script:LaunchParams.ContainsKey('Drive'))) { $secs = @(Get-DiscTitleDurations -DriveRoot "$driveLetter\" -Detailed) }
        if ($secs.Count -eq 0 -and $discInfo -and -not $discInfo.Fast) {
            $i = 0; $secs = @($discInfo.Titles | ForEach-Object { $i++; [pscustomobject]@{ Seconds = (ConvertTo-DurationSeconds $_.Duration); Source = "MakeMKV title $i" } })
        }
        , $secs
    }

    # ========== FILM SPLIT ACROSS DISCS? ==========
    # Disc 2 of Dances with Wolves / Gettysburg / 1900 is the rest of the film, not special
    # features; ripped as special features it went into a separate folder (1900, 2026-12-12).
    # A Disc 2+ holding a film-length title asks; -FilmPart skips the question.
    if ($Disc -ge 2 -and -not $Series -and -not $Extras -and -not $script:FeaturePart) {
        $discSecs = & $readDiscSecs
        $longest = [int](@($discSecs | ForEach-Object { $_.Seconds }) + 0 | Measure-Object -Maximum).Maximum
        if (Test-ShouldAskFilmPart -Disc $Disc -LongestSeconds $longest) {
            $partChoice = Read-FilmPartChoice -Disc $Disc -LongestSeconds $longest -Title $script:MediaFolderName
            if ($partChoice -eq 'abort') {
                Write-Host "Aborted - nothing was ripped." -ForegroundColor Yellow
                exit 0
            } elseif ($partChoice -eq 'part') {
                $FilmPart = [switch]$true
                $script:FeaturePart = $true
                $script:LaunchParams['FilmPart'] = $true
                Write-Host "Ripping Disc $Disc as Part $Disc of the film" -ForegroundColor Green
            }
        }
    }

    if (-not $script:IsGenreSeries) {
        $existingDir = Join-Path $movieParentDir $script:MediaFolderName
        $existingFiles = @(Get-FolderVideoFiles -Folder $existingDir)
        if ($existingFiles.Count -gt 0) {
            if ($null -eq $discSecs) { $discSecs = & $readDiscSecs }
            $comparison = Compare-DiscToFolder -DiscTitles $discSecs -Files $existingFiles
        }
        if ($existingFiles.Count -gt 0 -and $script:FeaturePart -and $comparison.Matched -eq 0) {
            # Part N goes beside Part 1 / the Feature on purpose: nothing on this disc is
            # already there, so there is nothing to ask
            Write-Host "`n$existingDir exists - Part $Disc goes beside the earlier part(s); none of this disc's titles is there yet." -ForegroundColor Gray
            $script:ExistingFolderNote = "Existing folder $existingDir`: film part $Disc, no disc title matched existing files"
        } elseif ($existingFiles.Count -gt 0) {
            Show-DiscFolderComparison -Comparison $comparison -Folder $existingDir -NoDiscLengths:($discSecs.Count -eq 0)
            $folderChoice = Read-ExistingFolderChoice -Comparison $comparison -Folder $existingDir
            $script:ExistingFolderNote = "Existing folder $existingDir`: $($comparison.Matched) of $(@($comparison.Rows).Count) disc title(s) matched existing files by length; choice: $folderChoice"
            if ($folderChoice -eq 'abort') {
                Write-Host "Aborted - nothing was ripped." -ForegroundColor Yellow
                exit 0
            } elseif ($folderChoice -ne 'continue') {
                $title = "$title - $folderChoice"
                $safeTitle = Get-SafeTitle $title
                $script:MediaFolderName = Get-MediaFolderName -SafeTitle $safeTitle -Year $script:FolderYear
                Write-Host "Ripping as `"$title`" into $movieParentDir\$($script:MediaFolderName)" -ForegroundColor Green
            }
        }
    }

    # ========== NEVER RIP A FILM INTO ANOTHER FILM'S FOLDER ==========
    # A main-feature disc (Disc 1 / a documentary part) must not land in a folder that
    # already has its Feature (or this Part): checked now, before anything is ripped.
    # Falls back to "Title (Year)" (picked year, else asked), and stops if that clashes too.
    if (-not $Extras -and (($Disc -eq 1) -or $script:FeaturePart)) {
        $clashPattern = Get-FeatureNamePattern -Bluray:$Bluray -Part $(if ($script:FeaturePart) { $Disc } else { 0 })
        $clashFile = Get-ExistingFeatureFile -FolderPath (Join-Path $movieParentDir $script:MediaFolderName) -Pattern $clashPattern
        if ($clashFile) {
            Write-Host "`n$movieParentDir\$($script:MediaFolderName) already holds $clashFile - this disc will NOT be put there." -ForegroundColor Yellow
            $altYear = if ($Year) { "" } elseif ($pickYear -and $script:MediaFolderName -ne (Get-MediaFolderName -SafeTitle $safeTitle -Year $pickYear)) { $pickYear } else { "" }
            if (-not $altYear -and -not $Year) {
                $yearLookup = Get-YearLookup
                $altYear = Read-FolderYear -Title $title -Candidates @(if ($yearLookup) { & $yearLookup $title }) -Search $yearLookup
            }
            $altName = if ($altYear) { Get-MediaFolderName -SafeTitle $safeTitle -Year $altYear } else { "" }
            if (-not $altName -or $altName -eq $script:MediaFolderName -or
                (Get-ExistingFeatureFile -FolderPath (Join-Path $movieParentDir $altName) -Pattern $clashPattern)) {
                Write-Host "ERROR: no free folder for `"$title`" - nothing was ripped and nothing was changed." -ForegroundColor Red
                Write-Host "  Run again with -Year <year> or a different -title." -ForegroundColor Yellow
                exit 1
            }
            $script:FolderYear = $altYear
            $script:MediaFolderName = $altName
            Write-Host "Using `"$altName`" instead" -ForegroundColor Green
        }
    }
}

# ========== SERIES EPISODE NUMBERING (plain -Series only) ==========
# Asked here, before the rip, not at the end - so nobody has to come back to a prompt
# after a long rip, and so a failed run's continue-rip.ps1 command already carries the
# answer. Disc 1, or an explicit -StartEpisode, never prompts. The TMDb season lookup
# (optional, fail-soft) is done now too; Step 3 uses its per-episode runtimes to tell
# episodes from extras.
$script:TmdbSeason = $null
# TheDiscDB lookup result (see Get-SeriesDiscDbLookup). Done here because the content
# hash is read from the disc's file listing, and the disc is ejected after Step 1.
# Auto-discovery may already have done it (initialised above the discovery block).
if ($Series -and -not $script:IsGenreSeries) {
    # -DriveIndex picks the drive by MakeMKV's own numbering, so $driveLetter is only the
    # configured default and may be a different drive - hashing that would look up the
    # wrong disc. Only trust the letter when -Drive was given or no index was used.
    $discDbDriveRoot = if ($DriveIndex -ge 0 -and -not $PSBoundParameters.ContainsKey('Drive')) { "" } else { "$driveLetter\" }
    if (-not $script:DiscDbLookup) {
        $script:DiscDbLookup = Get-SeriesDiscDbLookup -DriveRoot $discDbDriveRoot -Disabled:$NoDiscDb -Offline:(-not (Test-OnlineOnce)) `
            -NoDriveReason "-DriveIndex used without -Drive, so the disc's drive letter is unknown (add -Drive X: to enable)"
    }

    $knownTvId = if ($tmdbResult -and $tmdbResult.MediaType -eq 'tv' -and $tmdbResult.Id) { $tmdbResult.Id } else { $null }
    $script:TmdbSeason = Get-SeriesTmdbSeason -Title $title -Season $Season -KnownTvId $knownTvId

    if (Test-ShouldPromptStartEpisode -Series:$Series -GenreSeries:$script:IsGenreSeries -Extras:$Extras -Disc $Disc -StartEpisodeExplicit:$script:StartEpisodeExplicit) {
        $previewBaseDir = "$(Get-NormalizedDriveLetter $OutputDrive)\Series\$safeTitle"
        $previewSeasonDir = if ($Season -gt 0) { Join-Path $previewBaseDir "Season $Season" } else { $previewBaseDir }
        $suggestedStart = Get-SuggestedStartEpisode -SeasonDir $previewSeasonDir -Disc $Disc
        $discDbStart = Get-DiscDbFirstEpisode -DiscDbDisc $script:DiscDbLookup.Disc -Season $Season
        Write-Host "`nDisc $Disc of a series - which episode number does this disc start at?" -ForegroundColor Cyan
        if ($discDbStart) {
            # TheDiscDB knows exactly which episodes this disc holds - better than
            # inferring from earlier discs' files. Only used for titles it can't match.
            Write-Host "  TheDiscDB lists this disc's first episode as E$("{0:D2}" -f $discDbStart) - press Enter to start there." -ForegroundColor Gray
            $suggestedStart = $discDbStart
        } elseif ($suggestedStart) {
            Write-Host "  Earlier discs already hold episodes up to E$("{0:D2}" -f ($suggestedStart - 1)) - press Enter to start at E$("{0:D2}" -f $suggestedStart)." -ForegroundColor Gray
        } else {
            # Earlier discs that exist but are not numbered yet: still ripping / encoding in
            # the staging folder, or ripped without a season (<Series>\Disc1)
            $stagingBase = Join-Path $script:Config_TempRoot $safeTitle
            $earlier = @(Get-EarlierSeriesDiscFolders -Disc $Disc -Roots @(
                $previewSeasonDir, $previewBaseDir, $stagingBase,
                $(if ($Season -gt 0) { Join-Path $stagingBase "Season$Season" })))
            if ($earlier.Count -gt 0) {
                Write-Host "  Earlier disc(s) found but not numbered yet (still ripping or encoding?):" -ForegroundColor Gray
                foreach ($e in $earlier) { Write-Host "    Disc $($e.Disc): $($e.Path)" -ForegroundColor DarkGray }
                # No default: guessing "one episode per disc" gave Fred Dibnah (two per disc)
                # E02 / E03 / E04 twice each, 2026-11-29
                Write-Host "  Type the number: 1 + the episodes on Discs 1-$($Disc - 1) (a disc can hold several)." -ForegroundColor Gray
                Write-Host "  Checked again when this disc is renamed: if earlier discs by then reach that number, it moves on after them." -ForegroundColor DarkGray
            } else {
                Write-Host "  No earlier discs found in $previewSeasonDir - type the number." -ForegroundColor Gray
            }
        }
        $StartEpisode = Read-StartEpisode -Disc $Disc -Suggested $suggestedStart
        $script:StartEpisodeExplicit = $true
    }
}

# Full destination, category folder included (F:\Surf\..., F:\DVDs\...), built the same
# way as $finalOutputDir further down so what is shown is where the files go.
$previewDrive = Get-NormalizedDriveLetter $OutputDrive
$previewSeason = if ($Season -gt 0) { "\Season $Season" } else { "" }
$outputFolderPreview = if ($script:IsGenreSeries) { "$previewDrive\$($script:GenreFolder)\$safeTitle$previewSeason" }
    elseif ($Series) { "$previewDrive\Series\$safeTitle$previewSeason\Disc$Disc" }
    else { Join-Path $movieParentDir $script:MediaFolderName }
if ($Extras -and -not $Series) { $outputFolderPreview = Join-Path $outputFolderPreview $script:ExtrasFolderName }
$discTypeLabel = if ($Extras) { "Extras" } elseif ($script:FeaturePart) { "Part $Disc of the film" } elseif ($Disc -eq 1) { "Main Feature" } else { "Special Features" }
$discPart = "$discTypeLabel$(if (-not $Extras) { " (Disc $Disc)" })"
$seasonTagPreview = if ($Season -gt 0) { "S{0:D2}" -f $Season } else { "" }
$readyType = if ($script:IsGenreSeries) {
        if ($Season -gt 0) { "$($script:GenreLabel) Series - Season $Season ($seasonTagPreview), Disc $Disc" } else { "$($script:GenreLabel) Series - Disc $Disc" }
    } elseif ($script:GenreLabel) { "$($script:GenreLabel) - $discPart" }
    elseif ($Series) {
        if ($Season -gt 0) { "TV Series - Season $Season ($seasonTagPreview), Disc $Disc" } else { "TV Series - Disc $Disc (no season folder)" }
    } elseif ($Bluray) { "Blu-ray - $discPart" }
    else { "Movie - $discPart" }
$readyEpisodes = if ($Series -and -not $script:IsGenreSeries) {
    "from E$("{0:D2}" -f $StartEpisode) as $(Get-SeriesEpisodeFileName -Title $safeTitle -Season $Season -Episode $StartEpisode -Extension '.mp4')"
} else { "" }
Write-Host ""
Write-InfoTable -Heading "Ready to rip: $title" -Rows @(
    [pscustomobject]@{ Label = 'Sanitized name'; Value = $(if ($safeTitle -ne $title) { $safeTitle }); Color = 'Yellow' }
    [pscustomobject]@{ Label = 'Output folder'; Value = $outputFolderPreview }
    [pscustomobject]@{ Label = 'Type'; Value = $readyType }
    [pscustomobject]@{ Label = 'Episodes'; Value = $readyEpisodes }
    [pscustomobject]@{ Label = 'Disc format'; Value = "$($script:DiscType)"; Color = 'Yellow' }
    [pscustomobject]@{ Label = 'Using'; Value = $driveDescription; Color = 'Yellow' }
    [pscustomobject]@{ Label = 'Output drive'; Value = "$OutputDrive"; Color = 'Yellow' }
)
$host.UI.RawUI.WindowTitle = "rip-disc - INPUT"
while ($true) {
    $response = "$(Read-Host 'Enter = start, [E] Edit, [A] Abort')".Trim().ToUpper()
    if ($response -eq 'A') { Write-Host "Aborted - nothing was ripped." -ForegroundColor Yellow; exit 0 }
    if ($response -ne 'E') { break }
    $editCurrent = @{
        Title = $title; Year = "$($script:FolderYear)"; Disc = $Disc; Extras = [bool]$Extras; Season = $Season; Series = [bool]$Series
        OutputDrive = ("$OutputDrive".TrimEnd('\').TrimEnd(':').ToUpper() + ':'); Drive = ("$driveLetter".TrimEnd('\').TrimEnd(':').ToUpper() + ':')
    }
    $relaunch = Read-ReadyToRipEdit -Current $editCurrent -BoundParams $script:LaunchParams
    if (-not $relaunch) { Write-Host "Nothing changed." -ForegroundColor Gray; continue }
    Write-Host "`nRestarting with the new details (the folder checks run again)..." -ForegroundColor Cyan
    & $PSCommandPath @relaunch
    exit $LASTEXITCODE
}
Write-Timestamp "Rip started"

# Disable close button to prevent accidental window closure during rip
Disable-ConsoleClose

# ========== SET WINDOW TITLE ==========
# Set PowerShell window title to help identify concurrent rips
# Title comes FIRST so it's visible in narrow terminal tabs
if ($Series) {
    $windowTitle = "$title"
    if ($Season -gt 0) { $windowTitle += " S$Season" }
    $windowTitle += " Disc $Disc"
} else {
    $windowTitle = "$title"
    if ($Extras -or ($Disc -gt 1 -and -not $script:FeaturePart)) { $windowTitle += "-extras" }
}
$host.UI.RawUI.WindowTitle = $windowTitle

# ========== CONFIGURATION ==========
$tempRoot = $script:Config_TempRoot

# $safeTitle was already computed above, before the confirmation prompt, so the user
# gets to see and abort on a bad sanitization before anything is written to disk. Every
# path/filename built below uses it instead of $title; $title itself is left untouched
# for display text (console output, log message content, window title, TMDb lookups) so
# the user always sees their real title, not the sanitized one.

# MakeMKV temp directory - use subdirectory for multi-disc and extras rips
if ($Extras) {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Extras"
} elseif ($Series -and $Season -gt 0) {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Season$Season\Disc$Disc"
} else {
    $makemkvOutputDir = "$tempRoot\$safeTitle\Disc$Disc"
}

# Normalize output drive letter (add colon if missing)
$outputDriveLetter = Get-NormalizedDriveLetter $OutputDrive

# Genre types: organize into named folders (Documentaries, Tutorials, Fitness, Music)
# Genre Series: same named folder as the genre, but with per-disc isolation like Series
#               (multi-disc box sets, e.g. a documentary series spread across several discs)
# Series: organize into Season subfolders (only if Season explicitly specified)
# Movies: organize into title folder with optional extras
if ($script:IsGenreSeries) {
    $genreSeriesBaseDir = "$outputDriveLetter\$($script:GenreFolder)\$safeTitle"
    if ($Season -gt 0) {
        # Season explicitly specified - use Season subfolder
        $seasonTag = "S{0:D2}" -f $Season
        $seasonFolder = "Season $Season"
        $genreSeriesSeasonDir = Join-Path $genreSeriesBaseDir $seasonFolder
    } else {
        # No season - most documentary box sets aren't organized into seasons
        $seasonTag = $null
        $genreSeriesSeasonDir = $genreSeriesBaseDir
    }
    # Per-disc subdirectory isolates this disc's encode from other discs (same reason
    # -Series uses one). Step 3 moves the numbered episodes up and removes it afterwards.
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
        # Season explicitly specified - use Season subfolder
        $seasonTag = "S{0:D2}" -f $Season
        $seasonFolder = "Season $Season"
        $seriesSeasonDir = Join-Path $seriesBaseDir $seasonFolder
    } else {
        # No season specified - output directly to series folder, no season tag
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
# instead of a clear message. Catch it here, at construction time, instead of at each
# call site - and before spending 20+ minutes on a MakeMKV rip for nothing.
if ([string]::IsNullOrWhiteSpace($finalOutputDir) -or $finalOutputDir -notmatch '^[A-Za-z]:\\') {
    Write-Host "`nERROR: Could not build a valid output path from -OutputDrive '$OutputDrive'." -ForegroundColor Red
    Write-Host "  Resolved to: '$finalOutputDir'" -ForegroundColor Red
    Write-Host "  Expected something like 'E:\...' - check the -OutputDrive value." -ForegroundColor Yellow
    exit 1
}

# Files this run made (names in the output folder) - all Step 3 may rename or move
$script:OwnRipFiles = @()

# Fail fast if the destination drive itself isn't there. HandBrake encodes straight to
# this drive, so continuing here just means finding out the hard way, part-way through
# (or at the very end of) an encode that can run for many minutes - after also having
# spent time ripping the disc in Step 1.
#
# Skipped under -Queue: queue mode only rips to the local MakeMKV temp folder and
# writes an encoding job for later (see "QUEUE MODE" below) - it never touches
# $finalOutputDir in this invocation, so the destination drive is allowed to still be
# disconnected now and plugged in before -processQueue runs.
if (-not $Queue) {
    $outputDriveCheck = Test-DriveReady -Path $finalOutputDir
    if (-not $outputDriveCheck.Ready) {
        Write-Host "`nERROR: $($outputDriveCheck.Message)" -ForegroundColor Red
        exit 1
    }
}

$handbrakePath = $script:Config_HandBrakePath

# ========== LOGGING SETUP ==========
$logDir = Join-Path $script:Config_TempRoot "logs"
if (!(Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$logTimestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$logDiscLabel = if ($Extras) { "extras" } else { "disc${Disc}" }
$script:LogFile = Join-Path $logDir "${safeTitle}_${logDiscLabel}_${logTimestamp}.log"

Write-Log "========== RIP SESSION STARTED =========="
Write-Log "Title: $title"
Write-Log "Type: $(Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray)"
Write-Log "Disc: $Disc$(if ($Extras) { ' (Extras)' } elseif ($script:FeaturePart) { " (Part $Disc)" } elseif ($Disc -gt 1 -and -not $Series) { ' (Special Features)' })"
if ($Series -and $Season -gt 0) {
    Write-Log "Season: $Season"
}
if ($DriveIndex -ge 0) {
    Write-Log "Drive Index: $DriveIndex"
} else {
    Write-Log "Drive: $driveLetter"
}
if ($Series -and -not $script:IsGenreSeries) {
    Write-Log "Start episode: $StartEpisode$(if ($script:StartEpisodeExplicit) { ' (explicit/prompted)' } else { ' (default)' })"
    if ($script:TmdbSeason) {
        Write-Log "TMDb season: $($script:TmdbSeason.ShowName) S$($script:TmdbSeason.Season) - $($script:TmdbSeason.EpisodeCount) episode(s)"
    } else {
        Write-Log "TMDb season: unavailable - extras detection uses the median title length"
    }
    if ($script:DiscDbLookup) { Write-Log $script:DiscDbLookup.Message }
}
if ($script:DiscLabelNote) { Write-Log $script:DiscLabelNote }
if ($script:PickedTitleNote) { Write-Log $script:PickedTitleNote }
if ($script:SeriesHintNote) { Write-Log $script:SeriesHintNote }
if ($script:BlurayPromptNote) { Write-Log $script:BlurayPromptNote }
if ($script:ExistingFolderNote) { Write-Log $script:ExistingFolderNote }
if ($script:NearMissFolderNote) { Write-Log $script:NearMissFolderNote }
Write-Log "Output Drive: $outputDriveLetter"
Write-Log "MakeMKV Output: $makemkvOutputDir"
Write-Log "Final Output: $finalOutputDir"
if ($script:FolderYear) { Write-Log "Folder year: $($script:FolderYear)" }
Write-Log "Log file: $($script:LogFile)"

# Rough finish time from past completed rips of the same type (RipStats.ps1). Read-only
# and best-effort: a missing log folder or unreadable log just means no estimate.
try {
    $ripEstimate = Get-RipTimeEstimate -LogDir $logDir -Type (Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray)
    if ($ripEstimate) {
        $estimateLine = Format-RipTimeEstimate $ripEstimate
        Write-Log $estimateLine
        Write-Host $estimateLine -ForegroundColor Gray
    }
} catch {
    Write-Log "Estimated finish: unavailable ($($_.Exception.Message))"
}

# Builds the continue-rip.ps1 command line that would resume a failed run from its
# first incomplete step, reusing this run's own inputs, so it can be printed on
# failure for the user to copy and paste. Returns $null when there is nothing to
# resume: continue-rip.ps1 picks up AFTER the MakeMKV rip, so if Step 1 itself never
# finished there are no ripped MKV files for it to work with.
function Get-ContinueRipCommand {
    param(
        [string]$Title,
        [int[]]$RemainingStepNumbers,
        [switch]$Series,
        [int]$Season,
        [int]$Disc,
        # $null/empty means "use continue-rip.ps1's own default" - omitted from the
        # command entirely rather than printed as an explicit value.
        [string]$OutputDrive,
        [switch]$Extras,
        [switch]$Bluray,
        [switch]$Documentary,
        [switch]$Tutorial,
        [switch]$Fitness,
        [switch]$Music,
        [switch]$Surf,
        [string]$Genre = "",
        [int]$StartEpisode,
        [string[]]$EpisodeNames,
        [switch]$NoSound,
        # Set when -StartEpisode was given or answered at the Disc 2+ prompt. Forces
        # -StartEpisode into the command even when it is 1, so continue-rip.ps1 does
        # not ask the same question again.
        [switch]$StartEpisodeExplicit,
        # TheDiscDB content hash read from the disc before the rip. continue-rip.ps1 never
        # reads the disc, so this is how it gets to repeat the lookup at Step 3.
        [string]$DiscDbHash = "",
        [switch]$NoDiscDb,
        # Year in a movie / genre-film folder name ("Slow Dance (2014)"), so
        # continue-rip.ps1 rebuilds the same folder path.
        [string]$Year = "",
        # The disc is Part N of a film split across discs (-FilmPart, or answered [P])
        [switch]$FilmPart,
        # Return the parameters as a hashtable to splat (rip tickets) instead of the
        # copy-paste command text. Same parameters either way.
        [switch]$AsParams
    )

    # Step 1 (MakeMKV rip) has no continue-rip.ps1 equivalent - only 2/3/4 can be resumed.
    $stepToFromStep = @{ 2 = "handbrake"; 3 = "organize"; 4 = "open" }
    $firstRemaining = @($RemainingStepNumbers | Sort-Object)[0]
    if (-not $firstRemaining -or -not $stepToFromStep.ContainsKey($firstRemaining)) {
        return $null
    }

    # Escape embedded double quotes so a title/name containing one still round-trips
    # through copy-paste as a single argument.
    $quote = { param($s) '"' + ("$s" -replace '"', '`"') + '"' }

    $parts = New-Object System.Collections.Generic.List[string]
    $splat = @{}
    $parts.Add("-title $(& $quote $Title)"); $splat.title = $Title
    $parts.Add("-FromStep $($stepToFromStep[$firstRemaining])"); $splat.FromStep = $stepToFromStep[$firstRemaining]
    if ($Series) { $parts.Add("-Series"); $splat.Series = $true }
    if ($Season -gt 0) { $parts.Add("-Season $Season"); $splat.Season = $Season }
    if ($Disc -ne 1 -or $script:FeaturePart) { $parts.Add("-Disc $Disc"); $splat.Disc = $Disc }
    if ($OutputDrive) { $parts.Add("-OutputDrive $OutputDrive"); $splat.OutputDrive = $OutputDrive }
    if ($Extras) { $parts.Add("-Extras"); $splat.Extras = $true }
    if ($FilmPart) { $parts.Add("-FilmPart"); $splat.FilmPart = $true }
    if ($Bluray) { $parts.Add("-Bluray"); $splat.Bluray = $true }
    if ($Documentary) { $parts.Add("-Documentary"); $splat.Documentary = $true }
    if ($Tutorial) { $parts.Add("-Tutorial"); $splat.Tutorial = $true }
    if ($Fitness) { $parts.Add("-Fitness"); $splat.Fitness = $true }
    if ($Music) { $parts.Add("-Music"); $splat.Music = $true }
    if ($Surf) { $parts.Add("-Surf"); $splat.Surf = $true }
    if ($Genre) { $parts.Add("-Genre $(& $quote $Genre)"); $splat.Genre = $Genre }
    if ($StartEpisode -ne 1 -or $StartEpisodeExplicit) { $parts.Add("-StartEpisode $StartEpisode"); $splat.StartEpisode = $StartEpisode }
    if ($EpisodeNames -and $EpisodeNames.Count -gt 0) {
        $quotedNames = $EpisodeNames | ForEach-Object { & $quote $_ }
        $parts.Add("-EpisodeNames $($quotedNames -join ', ')"); $splat.EpisodeNames = @($EpisodeNames)
    }
    if ($NoSound) { $parts.Add("-NoSound"); $splat.NoSound = $true }
    if ($Year -and -not $Series) { $parts.Add("-Year $Year"); $splat.Year = $Year }
    if ($NoDiscDb) {
        $parts.Add("-NoDiscDb"); $splat.NoDiscDb = $true
    } elseif ($Series -and $DiscDbHash) {
        $parts.Add("-DiscDbHash $DiscDbHash"); $splat.DiscDbHash = $DiscDbHash
    }

    if ($AsParams) { return $splat }
    return ".\continue-rip.ps1 " + ($parts -join " ")
}

# Hides the MakeMKV rip bar (Write-Progress -Id 1) if it is showing. Called before every
# Write-Host in the rip loop: in Windows PowerShell 5.1 under Windows Terminal, a line
# written while the bar is drawn scrolls a copy of the bar into the scrollback, where it
# stays as dead text (seen 2026-10-29: "Total 21% | Elapsed 6m 18s" left on screen during
# the Jean de Florette retry). The next progress update draws the bar again.
function Hide-RipProgressBar {
    if ($script:RipBarShown) {
        Write-Progress -Id 1 -Activity "MakeMKV" -Completed
        $script:RipBarShown = $false
    }
}

# Stall watch for the MakeMKV loop. MakeMKV can go completely quiet: a USB drive that stops
# answering holds up its own rip, and also every other rip still starting, because MakeMKV
# checks all drives first (2026-12-21: Winstanley's Blu-ray drive G: stopped answering and
# Oedipus Rex in D: waited behind it, both silent for hours, until the drives were replugged).
# Progress lines can keep coming while it is stuck, so only bytes written or a moved percentage
# count as activity. Returns 'ok', 'stalled' (the moment to warn) or 'warned' (still stalled).
function Get-RipStallState {
    param([datetime]$LastActivity, [datetime]$Now, [int]$StallSeconds, [bool]$Warned)
    if (($Now - $LastActivity).TotalSeconds -lt $StallSeconds) { return 'ok' }
    if ($Warned) { return 'warned' }
    return 'stalled'
}

# What to tell the user when MakeMKV has done nothing for a while.
function Get-RipStallMessage {
    param([bool]$RipStarted, [string]$Drive, [int]$Minutes)
    $lines = @("MakeMKV has done nothing for $Minutes minutes: nothing written, no progress.")
    if ($RipStarted) {
        $lines += "The drive $Drive has probably stopped answering."
    } else {
        $lines += "It has not started copying yet. MakeMKV checks every drive first, so a drive that has"
        $lines += "stopped answering holds it up - this one ($Drive) or another one, even one ripping elsewhere."
    }
    $lines += "Unplug the drive's USB lead and plug it back in; the rip carries on if the drive comes back."
    $lines += "Press S to stop this rip."
    return $lines
}

# Bytes of MKV written so far in the rip folder (0 when there are none).
function Get-RipFolderBytes {
    param([string]$Folder)
    $sum = (Get-ChildItem -LiteralPath $Folder -Filter '*.mkv' -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
    if ($sum) { return [long]$sum }
    return [long]0
}

# Parses makemkvcon's --progress=-same output line
#   "Current progress - 42%  , Total progress - 17% "
# into its two percentages, or $null for any other line.
function ConvertFrom-MakeMkvProgressLine {
    param([string]$Line)
    if ($Line -match 'Current progress\s*-\s*(\d+)%\s*,\s*Total progress\s*-\s*(\d+)%') {
        return [pscustomobject]@{ Current = [int]$Matches[1]; Total = [int]$Matches[2] }
    }
    return $null
}

# Short human-readable duration, no seconds: "<1m", "12m", "1h 05m"
function Format-RipDuration {
    param([TimeSpan]$Span)
    if ($Span.TotalHours -ge 1) { return ("{0}h {1:00}m" -f [int][math]::Floor($Span.TotalHours), $Span.Minutes) }
    if ($Span.TotalMinutes -ge 1) { return ("{0}m" -f [int][math]::Floor($Span.TotalMinutes)) }
    return '<1m'
}

# Linear ETA from elapsed time and overall percent. $null until there's enough to go on.
function Get-RipEta {
    param([TimeSpan]$Elapsed, [int]$TotalPercent)
    if ($TotalPercent -lt 1 -or $TotalPercent -ge 100) { return $null }
    return [TimeSpan]::FromSeconds($Elapsed.TotalSeconds * (100 - $TotalPercent) / $TotalPercent)
}

# Time left plus the finish time on a 24-hour local clock, no seconds:
# "~35m | will finish at about 14:32", "~1h 05m | will finish at about 01:10".
# A finish on a later day says so: "~40m | will finish at about 00:15 tomorrow".
function Format-RipEtaText {
    param([TimeSpan]$Remaining, [datetime]$Now = (Get-Date))
    $finish = $Now + $Remaining
    $clock = $finish.ToString('HH:mm')
    $days = ($finish.Date - $Now.Date).Days
    if ($days -eq 1) { $clock += ' tomorrow' } elseif ($days -gt 1) { $clock += " in $days days" }
    $mins = [int][math]::Ceiling($Remaining.TotalMinutes)
    $left = if ($Remaining.TotalMinutes -lt 1) { '<1m' } elseif ($mins -ge 60) { "{0}h {1:00}m" -f [int][math]::Floor($mins / 60), ($mins % 60) } else { "${mins}m" }
    $approx = if ($left -eq '<1m') { '' } else { '~' }
    return "$approx$left | will finish at about $clock"
}

function Stop-WithError {
    param([string]$Step, [string]$Message)

    $host.UI.RawUI.WindowTitle = "$($host.UI.RawUI.WindowTitle) - ERROR"

    # Log the error
    Write-Log "========== ERROR =========="
    Write-Log "Failed at: $Step"
    Write-Log "Message: $Message"
    if ($script:CompletedSteps.Count -gt 0) {
        Write-Log "Completed steps: $(($script:CompletedSteps | ForEach-Object { "Step $($_.Number): $($_.Name)" }) -join ', ')"
    } else {
        Write-Log "Completed steps: (none)"
    }
    $remaining = Get-RemainingSteps
    if ($remaining.Count -gt 0) {
        Write-Log "Remaining steps: $(($remaining | ForEach-Object { "Step $($_.Number): $($_.Name)" }) -join ', ')"
    }
    Write-Log "Log file: $($script:LogFile)"

    Write-Host "`n========================================" -ForegroundColor Red
    Write-Host "FAILED!" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red

    # Always show what was being processed
    Write-Host "`nProcessing: $(Get-TitleSummary)" -ForegroundColor White

    Write-Host "`nError at: $Step" -ForegroundColor Red
    Write-Host "Message: $Message" -ForegroundColor Red

    # Show completed and remaining steps
    Show-StepsSummary -ShowRemaining

    # Determine which directory to open (where leftover files might be)
    $directoryToOpen = $null
    if ($script:LastWorkingDirectory -and (Test-Path $script:LastWorkingDirectory)) {
        $directoryToOpen = $script:LastWorkingDirectory
    } elseif (Test-Path $makemkvOutputDir) {
        $directoryToOpen = $makemkvOutputDir
    } elseif (Test-Path $finalOutputDir) {
        $directoryToOpen = $finalOutputDir
    }

    # Show manual steps the user needs to handle
    Write-Host "`n--- MANUAL STEPS NEEDED ---" -ForegroundColor Cyan
    $remaining = Get-RemainingSteps
    foreach ($step in $remaining) {
        switch ($step.Number) {
            1 { Write-Host "  - Re-run MakeMKV to rip the disc" -ForegroundColor Yellow }
            2 {
                Write-Host "  - Encode MKV files with HandBrake" -ForegroundColor Yellow
                if (Test-Path $makemkvOutputDir) {
                    Write-Host "    MKV files location: $makemkvOutputDir" -ForegroundColor Gray
                }
            }
            3 {
                Write-Host "  - Rename files to proper format" -ForegroundColor Yellow
                if ($Series) {
                    Write-Host "    Format: $title-originalname.mp4" -ForegroundColor Gray
                } else {
                    if ($isMainFeatureDisc) {
                        Write-Host "    Format: $title$featureSuffix.mp4 (largest file)" -ForegroundColor Gray
                        Write-Host "    Move extras to: $extrasDir" -ForegroundColor Gray
                    } else {
                        Write-Host "    Format: $title-Special Features-originalname.mp4" -ForegroundColor Gray
                        Write-Host "    Move all files to: $extrasDir" -ForegroundColor Gray
                    }
                }
            }
            4 { Write-Host "  - Open output directory to verify files" -ForegroundColor Yellow }
        }
    }

    # Offer a ready-to-paste continue-rip.ps1 command when the MakeMKV rip itself
    # already completed - it's usually faster than the manual steps just listed.
    $stepCompleted1 = [bool]($script:CompletedSteps | Where-Object { $_.Number -eq 1 })
    if ($stepCompleted1) {
        $continueCommand = Get-ContinueRipCommand -Title $title `
            -RemainingStepNumbers @($remaining | ForEach-Object { $_.Number }) `
            -Series:$Series -Season $Season -Disc $Disc `
            -OutputDrive $(if ($script:OutputDriveExplicit) { $outputDriveLetter } else { $null }) `
            -Extras:$Extras -Bluray:$Bluray -Documentary:$Documentary -Tutorial:$Tutorial `
            -Fitness:$Fitness -Music:$Music -Surf:$Surf -Genre $Genre -StartEpisode $StartEpisode `
            -EpisodeNames $EpisodeNames -NoSound:$NoSound -StartEpisodeExplicit:$script:StartEpisodeExplicit `
            -DiscDbHash $(if ($script:DiscDbLookup) { $script:DiscDbLookup.ContentHash } else { "" }) -NoDiscDb:$NoDiscDb `
            -Year $script:FolderYear -FilmPart:$FilmPart
        if ($continueCommand) {
            Write-Host "`n--- RETRY WITH continue-rip.ps1 ---" -ForegroundColor Cyan
            Write-Host "The MakeMKV rip already completed - resume from here instead of re-ripping the disc:" -ForegroundColor Gray
            Write-Host "  $continueCommand" -ForegroundColor White
            Write-Log "Suggested retry command: $continueCommand"
        }
    }

    # Open the relevant directory so user can see leftover files
    if ($directoryToOpen) {
        Write-Host "`n--- OPENING DIRECTORY ---" -ForegroundColor Cyan
        Write-Host "Opening: $directoryToOpen" -ForegroundColor Yellow
        Write-Host "(This is where leftover/partial files may be located)" -ForegroundColor Gray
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

    Write-Host "`n========================================" -ForegroundColor Red
    Write-Host "Please complete the remaining steps manually" -ForegroundColor Red
    Write-Host "========================================`n" -ForegroundColor Red
    # The log matters most when something has failed, so show it last rather than
    # above the error banner where it scrolls away.
    Show-LogFileReminder
    Enable-ConsoleClose
    exit 1
}

$contentType = Get-ContentTypeLabel -IsGenreSeries:$script:IsGenreSeries -GenreLabel $script:GenreLabel -Series:$Series -Bluray:$Bluray
# Genre types (Documentary/Tutorial/Fitness/Music/Surf) are treated like movies for file organization (Feature file, extras subfolder)
# unless combined with -Series (genre series / box sets), which are organized like Series: every file is an episode, none is "the Feature"
$isMainFeatureDisc = (-not $Series) -and (($Disc -eq 1) -or $script:FeaturePart) -and (-not $Extras)
$script:ForeignFeature = $false
# Naming of the main file: "<Title>-Feature[-BluRay]" normally, "<Title>-Part N" for one part of a film split across discs.
# $featurePattern is THIS run's name only, so a DVD "-Feature" and a Blu-ray "-Feature-BluRay"
# can share a (genre) folder as two versions. $featureExcludePattern keeps every existing main
# file - earlier parts, either version's Feature - from being picked as this disc's largest
# file or swept into extras.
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
$extrasDir = Join-Path $finalOutputDir $script:ExtrasFolderName

# For disc 2+, ensure parent dir and extras folder exist upfront (disc 1 may still be running)
if (-not $isMainFeatureDisc -and -not $Series) {
    # Check if destination drive is ready before attempting to create directories
    $driveCheck = Test-DriveReady -Path $finalOutputDir
    if (-not $driveCheck.Ready) {
        Write-Host "`nERROR: $($driveCheck.Message)" -ForegroundColor Red
        exit 1
    }
    try {
        if (!(Test-Path $finalOutputDir)) {
            New-Item -ItemType Directory -Path $finalOutputDir -Force -ErrorAction Stop | Out-Null
        }
        if (!(Test-Path $extrasDir)) {
            New-Item -ItemType Directory -Path $extrasDir -Force -ErrorAction Stop | Out-Null
        }
    } catch {
        Write-Host "`nERROR: Cannot create output directory - $($_.Exception.Message)" -ForegroundColor Red
        exit 1
    }
}

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "DVD/Blu-ray Ripping & Encoding Script" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Title: $title" -ForegroundColor White
Write-Host "Type: $contentType" -ForegroundColor White
if ($DriveIndex -ge 0) {
    $driveHint = if ($script:Config_DriveLabels.ContainsKey("$DriveIndex")) { $script:Config_DriveLabels["$DriveIndex"] } else { "unknown" }
    Write-Host "Drive Index: $DriveIndex ($driveHint)" -ForegroundColor White
} else {
    Write-Host "Drive: $driveLetter" -ForegroundColor White
}
Write-Host "Output Drive: $outputDriveLetter" -ForegroundColor White
if ($Series) {
    if ($Season -gt 0) {
        Write-Host "Season: $Season ($seasonTag)" -ForegroundColor White
    } else {
        Write-Host "Season: (none - no season folder)" -ForegroundColor White
    }
    Write-Host "Disc: $Disc" -ForegroundColor White
} else {
    Write-Host "Disc: $Disc$(if ($Extras) { ' (Extras)' } elseif ($script:FeaturePart) { " (Part $Disc)" } elseif ($Disc -gt 1) { ' (Special Features)' })"-ForegroundColor White
}
Write-Host "MakeMKV Output: $makemkvOutputDir" -ForegroundColor White
Write-Host "Final Output: $finalOutputDir" -ForegroundColor White
Write-Host "Log file: $($script:LogFile)" -ForegroundColor White
Write-Host "========================================`n" -ForegroundColor Cyan

# ========== RIP TICKET ==========
# Lets the next run offer to continue this one if it never finishes (see RipTickets.ps1).
# RipParams rips the disc again (an interrupted Step 1); ContinueParams resumes Step 2+.
$ticketRipParams = @{} + $script:LaunchParams
foreach ($k in @('UnknownArgs', 'DriveIndex')) { [void]$ticketRipParams.Remove($k) }
$ticketRipParams['title'] = $title
$ticketRipParams['Drive'] = $driveLetter
$ticketRipParams['OutputDrive'] = $outputDriveLetter
if ($Series) { $ticketRipParams['Series'] = $true }
if ($Season -gt 0) { $ticketRipParams['Season'] = $Season }
if ($Disc -ne 1) { $ticketRipParams['Disc'] = $Disc }
if ($script:FolderYear) { $ticketRipParams['Year'] = "$($script:FolderYear)" }
if ($Genre) { $ticketRipParams['Genre'] = $Genre }
if ($FilmPart) { $ticketRipParams['FilmPart'] = $true }
$ticketContinueParams = Get-ContinueRipCommand -AsParams -Title $title -RemainingStepNumbers @(2, 3, 4) `
    -Series:$Series -Season $Season -Disc $Disc -OutputDrive $outputDriveLetter `
    -Extras:$Extras -Bluray:$Bluray -Documentary:$Documentary -Tutorial:$Tutorial `
    -Fitness:$Fitness -Music:$Music -Surf:$Surf -Genre $Genre -StartEpisode $StartEpisode `
    -EpisodeNames $EpisodeNames -NoSound:$NoSound -StartEpisodeExplicit:$script:StartEpisodeExplicit `
    -DiscDbHash $(if ($script:DiscDbLookup) { $script:DiscDbLookup.ContentHash } else { "" }) -NoDiscDb:$NoDiscDb `
    -Year $script:FolderYear -FilmPart:$FilmPart
[void]$ticketContinueParams.Remove('FromStep')
$script:RipTicketPath = New-RipTicket -Summary (Get-TitleSummary) -Title $title -MakeMkvDir $makemkvOutputDir `
    -FinalDir $finalOutputDir -LogFile $script:LogFile -RipParams $ticketRipParams -ContinueParams $ticketContinueParams

# ========== STEP 1: RIP WITH MAKEMKV ==========
Set-CurrentStep -StepNumber 1
$script:LastWorkingDirectory = $makemkvOutputDir
Write-Log "STEP 1/4: Starting MakeMKV rip..."
Write-Timestamp "Step 1/4: MakeMKV rip"
Write-Host "[STEP 1/4] Starting MakeMKV rip..." -ForegroundColor Green

# Wake up dormant USB drives by accessing the drive letter (triggers spin-up)
Write-Host "Waking drive $driveLetter..." -ForegroundColor Gray
$null = Test-Path "${driveLetter}\" -ErrorAction SilentlyContinue
Write-Log "Drive wake-up: $driveLetter"

# $discSource was already set in the auto-discovery section above
if ($DriveIndex -ge 0) {
    Write-Host "Using drive index: $DriveIndex" -ForegroundColor Green
} else {
    Write-Host "Using drive: $driveLetter" -ForegroundColor Green
}

$skipMakeMkvRip = $false
Write-Host "Creating directory: $makemkvOutputDir" -ForegroundColor Yellow
if (Test-Path $makemkvOutputDir) {
    $existingFiles = Get-ChildItem -Path $makemkvOutputDir -File -ErrorAction SilentlyContinue
    if ($existingFiles -and $existingFiles.Count -gt 0) {
        Write-Host "`nWARNING: Directory already exists with $($existingFiles.Count) file(s):" -ForegroundColor Yellow
        Write-Host "  $makemkvOutputDir" -ForegroundColor White
        foreach ($ef in $existingFiles) {
            Write-Host "  - $($ef.Name) ($([math]::Round($ef.Length/1GB, 2)) GB)" -ForegroundColor Gray
        }

        # Find the next available suffix
        $suffix = 1
        while (Test-Path "${makemkvOutputDir}-${suffix}") { $suffix++ }
        $suffixedDir = "${makemkvOutputDir}-${suffix}"

        Write-Host "`nChoose an option:" -ForegroundColor Cyan
        Write-Host "  [1] Delete existing files and reuse directory" -ForegroundColor Yellow
        Write-Host "  [2] Use suffixed directory: $suffixedDir" -ForegroundColor Yellow
        Write-Host "  [3] Continue with existing files (skip MakeMKV rip)" -ForegroundColor Yellow

        $choice = $null
        while ($choice -ne '1' -and $choice -ne '2' -and $choice -ne '3') {
            $choice = Read-Host "Enter 1, 2, or 3"
            if ($choice -ne '1' -and $choice -ne '2' -and $choice -ne '3') {
                Write-Host "Invalid choice. Please enter 1, 2, or 3." -ForegroundColor Red
            }
        }

        if ($choice -eq '1') {
            Write-Host "Deleting existing files..." -ForegroundColor Yellow
            $existingFiles | Remove-Item -Force
            Write-Host "Deleted $($existingFiles.Count) existing file(s)" -ForegroundColor Green
            Write-Log "User chose to delete $($existingFiles.Count) existing file(s) in $makemkvOutputDir"
        } elseif ($choice -eq '2') {
            $makemkvOutputDir = $suffixedDir
            New-Item -ItemType Directory -Path $makemkvOutputDir -Force | Out-Null
            Write-Host "Using suffixed directory: $makemkvOutputDir" -ForegroundColor Green
            Write-Log "User chose suffixed directory: $makemkvOutputDir"
        } else {
            $skipMakeMkvRip = $true
            Write-Host "Continuing with existing files — skipping MakeMKV rip" -ForegroundColor Green
            Write-Log "User chose to continue with $($existingFiles.Count) existing file(s) in $makemkvOutputDir"
        }
    } else {
        Write-Host "Directory exists (empty)" -ForegroundColor Gray
    }
} else {
    New-Item -ItemType Directory -Path $makemkvOutputDir | Out-Null
    Write-Host "Directory created successfully" -ForegroundColor Green
}

if ($skipMakeMkvRip) {
    # User chose to continue with existing files — skip the MakeMKV rip (the disc is still ejected below)
    Write-Timestamp "Step 1/4: Skipped (using existing files)"
    Write-Host "`n[STEP 1/4] Skipped MakeMKV rip — using existing files" -ForegroundColor Cyan
    $rippedFiles = Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue
    if ($null -eq $rippedFiles -or $rippedFiles.Count -eq 0) {
        Write-Host "`nERROR: No MKV files found in $makemkvOutputDir" -ForegroundColor Red
        Stop-WithError -Step "STEP 1/4: MakeMKV rip" -Message "No MKV files found in existing directory"
    }
    Write-Host "Found $($rippedFiles.Count) existing MKV file(s):" -ForegroundColor Green
    foreach ($file in $rippedFiles) {
        Write-Host "  - $($file.Name) ($([math]::Round($file.Length/1GB, 2)) GB)" -ForegroundColor Gray
    }
    Write-Log "STEP 1/4: Skipped MakeMKV rip - using $($rippedFiles.Count) existing file(s) in $makemkvOutputDir"
    Complete-CurrentStep
} else {

# Pause-and-retry: if the drive disconnects mid-rip (a knocked USB cable, a hub reset), alert
# the user and wait for them to reconnect it instead of failing the whole run. MakeMKV cannot
# resume a rip, so each retry re-rips the whole disc after removing the dropped attempt's
# files. Only a disconnect is retried; any other failure goes straight to the analysis below.
# The loop body is left unindented, like this else-block's.
$ripAttempt = 0
$maxRipAttempts = 3
while ($true) {
$ripAttempt++
$mkvFilesBeforeAttempt = @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })

Write-Host "`nExecuting MakeMKV command..." -ForegroundColor Yellow
Write-Host "Command: makemkvcon mkv $discSource all `"$makemkvOutputDir`" --minlength=120 --progress=-same" -ForegroundColor Gray
Write-Log "MakeMKV command: makemkvcon mkv $discSource all `"$makemkvOutputDir`" --minlength=120 --progress=-same"

# Stream MakeMKV output to console and capture for error analysis
# Monitors for stuck retry loops (repeated errors at the same offset) and kills the process
# if it detects MakeMKV is stuck. Titles already saved to disk are preserved.
# Stderr is not redirected — it flows to console natively. Error lines come on stdout.
$script:lastPrintedLine = $null
$stuckOffsetCount = 0
$stuckOffset = ""
$stuckThreshold = 5  # kill after this many consecutive errors at the same offset
$wasKilledForStuck = $false
# MakeMKV enumerates EVERY optical drive when it starts, so read errors from other drives arrive
# before our rip begins. Those must not trip the stuck-sector watchdog — only count offset errors
# once the rip is genuinely under way, and only when the error names the drive we are ripping.
$ripStarted = $false
# Safety net for the pre-rip phase: a disc that can never be authenticated would otherwise loop
# forever at enumeration, so kill after this many consecutive error lines with no rip in sight.
$preRipErrorCount = 0
$preRipErrorThreshold = 50
$preRipErrorDrive = ""
$wasKilledForAuth = $false
# Stall watch (Get-RipStallState): RIPDISC_STALL_SECONDS is for tests
$stallSeconds = 300
if ("$env:RIPDISC_STALL_SECONDS" -match '^\d+$' -and [int]$env:RIPDISC_STALL_SECONDS -gt 0) { $stallSeconds = [int]$env:RIPDISC_STALL_SECONDS }
$wasKilledForStall = $false
$stallWarned = $false
$stallIcon = $null
$lastActivity = Get-Date
$lastFolderBytes = Get-RipFolderBytes -Folder $makemkvOutputDir
$stallDrive = if ($DriveIndex -ge 0 -and -not ($script:LaunchParams -and $script:LaunchParams.ContainsKey('Drive'))) { $discSource } else { $driveLetter }
# --progress=-same makes MakeMKV report progress on stdout. Those lines drive a Write-Progress bar
# plus a console milestone every 10% instead of being printed raw (they arrive many times a second).
$progressStartTime = $null
$lastProgressKey = ""
$lastMilestone = 0
$ripEtaText = "calculating..."
$mkvOperation = ""
$mkvAction = ""
$script:RipBarShown = $false

$proc = New-Object System.Diagnostics.Process
$proc.StartInfo.FileName = $makemkvconPath
$proc.StartInfo.Arguments = "mkv $discSource all `"$makemkvOutputDir`" --minlength=120 --progress=-same"
$proc.StartInfo.UseShellExecute = $false
$proc.StartInfo.RedirectStandardOutput = $true
$proc.StartInfo.RedirectStandardError = $false
$proc.StartInfo.CreateNoWindow = $false
$proc.Start() | Out-Null

$makemkvFullOutput = New-Object System.Collections.ArrayList

# Read stdout line by line, checking for stuck retry loops. Read without blocking, so the stall
# watch still runs when MakeMKV prints nothing at all.
$readTask = $proc.StandardOutput.ReadLineAsync()
while ($true) {
    if (-not $readTask.Wait(2000)) {
        $bytes = Get-RipFolderBytes -Folder $makemkvOutputDir
        if ($bytes -ne $lastFolderBytes) { $lastFolderBytes = $bytes; $lastActivity = Get-Date }
        $stallState = Get-RipStallState -LastActivity $lastActivity -Now (Get-Date) -StallSeconds $stallSeconds -Warned $stallWarned
        if ($stallState -eq 'ok' -and $stallWarned) {
            $stallWarned = $false
            if ($stallIcon) { try { $stallIcon.Dispose() } catch {}; $stallIcon = $null }
            $host.UI.RawUI.WindowTitle = $windowTitle
            Hide-RipProgressBar
            Write-Host "`nMakeMKV is working again." -ForegroundColor Green
            Write-Log "MakeMKV working again after a stall"
        } elseif ($stallState -eq 'stalled') {
            $stallWarned = $true
            $stallMinutes = [int][math]::Round($stallSeconds / 60)
            Hide-RipProgressBar
            Write-Host ""
            foreach ($stallLine in (Get-RipStallMessage -RipStarted $ripStarted -Drive $stallDrive -Minutes $stallMinutes)) {
                Hide-RipProgressBar
                Write-Host $stallLine -ForegroundColor Yellow
            }
            Write-Log "MakeMKV stalled - nothing written and no progress for $stallMinutes min (rip started: $ripStarted)"
            $host.UI.RawUI.WindowTitle = "$windowTitle - STALLED"
            $stallIcon = Send-DriveDisconnectAlert -Title "rip-disc: MakeMKV stalled" -Message "$(Get-TitleSummary) - nothing for $stallMinutes minutes. Check the drives, or press S in the rip window to stop."
        }
        if ($stallWarned) {
            $stopKey = $false
            try { while ([Console]::KeyAvailable) { if ([Console]::ReadKey($true).Key -eq 'S') { $stopKey = $true } } } catch {}
            if ($stopKey) {
                $wasKilledForStall = $true
                Hide-RipProgressBar
                Write-Host "Stopping MakeMKV..." -ForegroundColor Yellow
                Write-Log "User stopped MakeMKV after a stall"
                try { $proc.Kill() } catch {}
                break
            }
        }
        continue
    }
    $line = $readTask.Result
    if ($null -eq $line) { break }
    $readTask = $proc.StandardOutput.ReadLineAsync()
    [void]$makemkvFullOutput.Add($line)
    # A line that is not a repeated progress figure is activity
    $stallProgress = ConvertFrom-MakeMkvProgressLine -Line $line
    if (-not $stallProgress -or "$($stallProgress.Current)/$($stallProgress.Total)" -ne $lastProgressKey) {
        if ($line -notmatch "at offset '\d+'") { $lastActivity = Get-Date }
    }

    # Detect the point where MakeMKV stops enumerating drives and starts the actual rip
    # (Not "Current progress/operation": with --progress=-same those also appear while MakeMKV is
    # still opening/scanning the disc, which would disable the pre-rip auth escape hatch.)
    if (-not $ripStarted -and $line -match "Saving \d+ titles|Title #") {
        $ripStarted = $true
    }

    # Progress/status lines are neutral to the watchdog: they keep arriving while MakeMKV is stuck
    # retrying a bad sector, so letting them reset the stuck counter would stop it ever firing.
    if ($line -match '^Current (operation|action):\s*(.+)$') {
        $statusText = $Matches[2].Trim()
        if ($Matches[1] -eq 'operation') {
            if ($statusText -ne $mkvOperation) {
                # New phase (e.g. disc scan -> saving titles): MakeMKV restarts Total progress at 0,
                # so restart the elapsed/ETA clock and milestones with it.
                $mkvOperation = $statusText
                $mkvAction = ""
                $progressStartTime = $null
                $lastProgressKey = ""
                $lastMilestone = 0
                $ripEtaText = "calculating..."
                Hide-RipProgressBar
                Write-Host "  $line" -ForegroundColor Cyan
            }
        } elseif ($statusText -ne $mkvAction) {
            $mkvAction = $statusText
            Hide-RipProgressBar
            Write-Host "  $line" -ForegroundColor DarkCyan
        }
        continue
    }
    $mkvProgress = ConvertFrom-MakeMkvProgressLine -Line $line
    if ($mkvProgress) {
        if (-not $progressStartTime) { $progressStartTime = Get-Date }
        $progressKey = "$($mkvProgress.Current)/$($mkvProgress.Total)"
        if ($progressKey -ne $lastProgressKey) {
            $lastProgressKey = $progressKey
            $elapsed = (Get-Date) - $progressStartTime
            # Time left and finish time are worked out once per 10% block, not on every
            # progress line, so they hold still in between.
            $milestone = [int]([math]::Floor($mkvProgress.Total / 10) * 10)
            $newBlock = $milestone -gt $lastMilestone -and $milestone -lt 100
            if ($newBlock) {
                $eta = Get-RipEta -Elapsed $elapsed -TotalPercent $mkvProgress.Total
                if ($eta) { $ripEtaText = Format-RipEtaText -Remaining $eta }
            }
            $activity = if ($mkvOperation) { "MakeMKV - $mkvOperation" } else { "MakeMKV" }
            Write-Progress -Id 1 -Activity $activity `
                -Status "Total $($mkvProgress.Total)% | Elapsed $(Format-RipDuration $elapsed) | Left $ripEtaText" `
                -PercentComplete ([math]::Min(100, $mkvProgress.Total)) `
                -CurrentOperation "Current title $($mkvProgress.Current)%$(if ($mkvAction) { " - $mkvAction" })"
            $script:RipBarShown = $true
            if ($newBlock) {
                $lastMilestone = $milestone
                $milestoneText = "MakeMKV $milestone% complete - elapsed $(Format-RipDuration $elapsed), left $ripEtaText"
                Hide-RipProgressBar
                Write-Host "  [$(Get-Date -Format 'HH:mm:ss')] $milestoneText" -ForegroundColor Green
                Write-Log $milestoneText
                if ($script:RipTicketPath) { Update-RipTicket -Path $script:RipTicketPath -Detail "MakeMKV $milestone%" }
            }
        }
        continue
    }

    # Detect repeated errors at same offset (stuck retry loop)
    if ($line -match "at offset '(\d+)'") {
        $currentOffset = $Matches[1]
        # The error names the drive it came from:
        #   "... occurred while reading '<drive name>' at offset '<n>'"
        # MakeMKV scans all drives at startup, so this can be a drive we are not ripping from.
        $errorDrive = ""
        if ($line -match "occurred while reading '([^']+)' at offset '\d+'") {
            $errorDrive = $Matches[1]
        }
        # Ours unless we know our drive's name AND the error clearly names a different one.
        # With -DriveIndex we never see the drive list, so fall back to counting every error.
        $isOurDrive = ($script:TargetDriveName -eq "") -or ($errorDrive -eq "") -or ($errorDrive -eq $script:TargetDriveName)

        if ($ripStarted -and $isOurDrive) {
            if ($currentOffset -eq $stuckOffset) {
                $stuckOffsetCount++
            } else {
                $stuckOffset = $currentOffset
                $stuckOffsetCount = 1
            }
            if ($stuckOffsetCount -ge $stuckThreshold) {
                $wasKilledForStuck = $true
                Hide-RipProgressBar
                Write-Host "`nWARNING: MakeMKV stuck retrying the same bad sector ($stuckOffsetCount attempts at offset $stuckOffset)" -ForegroundColor Yellow
                Write-Host "Killing MakeMKV to salvage titles already saved to disk..." -ForegroundColor Yellow
                try { $proc.Kill() } catch {}
                break
            }
        } elseif (-not $ripStarted) {
            # Still enumerating drives — never a stuck sector, but do not let it spin forever
            $preRipErrorCount++
            if ($errorDrive -ne "") { $preRipErrorDrive = $errorDrive }
            if ($preRipErrorCount -ge $preRipErrorThreshold) {
                $wasKilledForAuth = $true
                $preRipDriveLabel = if ($preRipErrorDrive -ne "") { " on '$preRipErrorDrive'" } else { "" }
                Hide-RipProgressBar
                Write-Host "`nERROR: MakeMKV never got past reading the disc$preRipDriveLabel ($preRipErrorCount consecutive read errors before the rip started)" -ForegroundColor Red
                Write-Host "Killing MakeMKV — the drive could not authenticate or read the disc." -ForegroundColor Red
                Write-Log "MakeMKV killed before rip started - $preRipErrorCount consecutive read errors$preRipDriveLabel"
                try { $proc.Kill() } catch {}
                break
            }
        }
    } else {
        # Reset counters when we see a non-error line (progress is being made)
        $stuckOffsetCount = 0
        $stuckOffset = ""
        $preRipErrorCount = 0
    }

    if ($line -ne $script:lastPrintedLine) {
        Hide-RipProgressBar
        Write-Host $line
        $script:lastPrintedLine = $line
    }
}

try { $proc.WaitForExit() } catch {}
if ($stallIcon) { try { $stallIcon.Dispose() } catch {}; $stallIcon = $null }
if ($stallWarned) { $host.UI.RawUI.WindowTitle = $windowTitle }
Write-Progress -Id 1 -Activity "MakeMKV" -Completed
$script:RipBarShown = $false
if ($progressStartTime) {
    $mkvDuration = Format-RipDuration ((Get-Date) - $progressStartTime)
    Write-Host "MakeMKV finished after $mkvDuration" -ForegroundColor Gray
    Write-Log "MakeMKV rip phase took $mkvDuration"
}

# A killed process reports an unhelpful exit code, so judge it by what actually landed on disk.
# A stuck-sector kill counts as success ONLY when titles were salvaged; a kill that produced
# nothing must stay non-zero so the error analysis below runs instead of reporting a bogus success.
$salvagedFiles = @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue)
if ($wasKilledForStuck -and $salvagedFiles.Count -gt 0) {
    $makemkvExitCode = 0
} elseif ($wasKilledForStuck -or $wasKilledForAuth -or $wasKilledForStall) {
    $makemkvExitCode = 1
} else {
    $makemkvExitCode = $proc.ExitCode
}

$makemkvOutputText = $makemkvFullOutput -join "`n"

if ($wasKilledForStall -or -not (Test-MakeMkvDriveDisconnected -OutputText $makemkvOutputText)) { break }
Write-Log "MakeMKV attempt $ripAttempt/$maxRipAttempts - drive disconnected mid-rip"
if ($ripAttempt -ge $maxRipAttempts) {
    Write-Host "`nThe drive disconnected again - giving up after $maxRipAttempts attempts." -ForegroundColor Red
    break
}

# The title being written when the drive dropped is truncated, and the retry re-rips every
# title anyway, so clear out everything this attempt produced.
$droppedFiles = @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue | Where-Object { $mkvFilesBeforeAttempt -notcontains $_.Name })
foreach ($f in $droppedFiles) {
    try {
        Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop
        Write-Log "Removed $($f.Name) from the disconnected attempt"
    } catch {
        Write-Host "WARNING: could not remove $($f.Name) - $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

$disconnectDrive = if ($DriveIndex -ge 0) { $discSource } else { $driveLetter }
Write-Host "`n========================================" -ForegroundColor Yellow
Write-Host "PAUSED - DRIVE DISCONNECTED ($disconnectDrive)" -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Yellow
Write-Host "The drive dropped out partway through the rip (attempt $ripAttempt of $maxRipAttempts)." -ForegroundColor White
Write-Host "Check its USB/power cable and that the disc is still seated. The rip will start again" -ForegroundColor White
Write-Host "from the beginning of the disc once you choose Retry." -ForegroundColor White
$host.UI.RawUI.WindowTitle = "$windowTitle - DRIVE DISCONNECTED"
$alertIcon = Send-DriveDisconnectAlert -Title "rip-disc: drive disconnected" -Message "$(Get-TitleSummary) - reconnect $disconnectDrive and return to the rip window to retry."

$retryRip = $false
while ($true) {
    if (-not (Wait-DriveReconnect -DriveLetter $driveLetter -CheckDriveLetter ($DriveIndex -lt 0))) { break }
    if ($DriveIndex -ge 0) { $retryRip = $true; break }
    # MakeMKV can renumber a replugged drive, so look its index up again (never from the cache).
    $drvCacheFile = Join-Path $env:TEMP "makemkv-drive-cache.txt"
    if (Test-Path $drvCacheFile) { Remove-Item $drvCacheFile -Force -ErrorAction SilentlyContinue }
    Write-Host "Looking up drive $driveLetter in MakeMKV again..." -ForegroundColor Gray
    $newIndex = Find-MakeMkvDriveIndex -MakeMkvPath $makemkvconPath -DriveLetter $driveLetter
    if ($newIndex -ge 0) {
        if ("disc:$newIndex" -ne $discSource) {
            Write-Host "Drive $driveLetter is now disc:$newIndex (was $discSource)" -ForegroundColor Yellow
            Write-Log "Drive $driveLetter re-enumerated as disc:$newIndex (was $discSource)"
        }
        $discSource = "disc:$newIndex"
        $retryRip = $true
        break
    }
    Write-Host "MakeMKV cannot see drive $driveLetter yet - give it a few seconds, then press R again." -ForegroundColor Yellow
}
if ($alertIcon) { try { $alertIcon.Dispose() } catch {} }
$host.UI.RawUI.WindowTitle = $windowTitle
if (-not $retryRip) {
    Write-Log "User aborted after drive disconnect"
    break
}
Write-Log "Retrying MakeMKV rip (attempt $($ripAttempt + 1)/$maxRipAttempts) after drive reconnect"
}

# Check if MakeMKV succeeded - provide specific error messages for common issues
if ($makemkvExitCode -ne 0) {
    # Analyze output to determine the specific error
    $errorMessage = "MakeMKV exited with code $makemkvExitCode"

    # Check for the drive disconnecting (or the disc being ejected) mid-rip first - it has its
    # own unmistakable Windows error text and, unlike the checks below, means the disc WAS read
    # fine; something interrupted writing partway through, so "drive/disc not found" would be
    # actively misleading here.
    if ($wasKilledForStall) {
        $errorMessage = "MakeMKV stopped responding (nothing written for $([int][math]::Round($stallSeconds / 60)) minutes) and was stopped. A USB drive had probably stopped answering - this one or another, since MakeMKV checks every drive. Replug the drives, then run again"
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    }
    elseif (Test-MakeMkvDriveDisconnected -OutputText $makemkvOutputText) {
        $errorMessage = "The drive disconnected (or the disc was ejected) partway through the rip - check the drive's USB/power connection and that the disc is still seated, then try again"
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    }
    # Check for CSS authentication failure first — it can occur without "Failed to open disc"
    elseif ($makemkvOutputText -match "SCRAMBLED SECTOR WITHOUT AUTHENTICATION") {
        # CSS authentication failure. MakeMKV often reports only the SCSI errors and never prints
        # "Failed to open disc", so this must be checked before that branch or it never fires.
        $cssDrive = ""
        if ($makemkvOutputText -match "occurred while reading '([^']+)' at offset '\d+'") {
            $cssDrive = $Matches[1]
        }
        $cssDriveLabel = if ($cssDrive -ne "") { " Drive reporting the error: $cssDrive." } else { "" }
        $errorMessage = "Disc copy protection (CSS) - the drive could not authenticate the disc.$cssDriveLabel"
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
        Write-Host "NOTE: MakeMKV reads ALL optical drives at startup, so this may be a DIFFERENT drive from the one being ripped." -ForegroundColor Yellow
        Write-Host "Remove discs from any other optical drives and try again." -ForegroundColor Yellow
    }
    # Check for "Failed to open disc" — could be drive not found OR unreadable disc
    # If MakeMKV output mentions disc structure (IFO/BUP/VOB/VTS), the drive was found
    # but the disc itself is corrupt or unreadable
    elseif ($makemkvOutputText -match "Failed to open disc") {
        # Was previously "SCRAMBLED SECTOR WITHOUT AUTHENTICATION|ILLEGAL MODE FOR THIS
        # TRACK|Scsi error" - bare "Scsi error" is not CSS-specific at all, it's the prefix
        # MakeMKV puts on essentially every SCSI-level read failure (dirty disc, damaged
        # media, wrong disc type, drive firmware quirk, genuine protection, anything), so
        # this branch was firing - and confidently telling the user it's a CSS licence-key
        # problem - for almost any hardware-level failure. Live incident: a Blu-ray drive
        # reported "Scsi error - ILLEGAL REQUEST:ILLEGAL MODE FOR THIS TRACK" and got told
        # "Disc copy protection (CSS)" - CSS is a DVD-only scheme and doesn't even apply to
        # Blu-ray (which uses AACS/BD+), so the diagnosis couldn't have been right regardless
        # of the real cause. "SCRAMBLED SECTOR WITHOUT AUTHENTICATION" is the one signature
        # that's genuinely CSS-specific (same text the standalone branch above already keys
        # on). "ILLEGAL MODE FOR THIS TRACK" is a generic SCSI ILLEGAL REQUEST that can mean
        # copy protection (CSS on DVD, AACS/BD+ on Blu-ray) OR a dirty/damaged disc OR an
        # incompatible disc/drive combination - named honestly as "could mean any of these"
        # instead of asserted as CSS. Bare "Scsi error" is no longer matched here at all.
        if ($makemkvOutputText -match "SCRAMBLED SECTOR WITHOUT AUTHENTICATION") {
            $errorMessage = "Disc copy protection (CSS) prevented reading - the drive was found but MakeMKV could not authenticate the disc. Try reinserting the disc or check that MakeMKV has a valid licence key"
            Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
        } elseif ($makemkvOutputText -match "ILLEGAL MODE FOR THIS TRACK") {
            # This exact SCSI error is also what happens when a DVD-formatted read command
            # hits a disc that isn't DVD/BD structured at all - most commonly a plain audio
            # CD (CDDA) put in for ripping with this script by mistake instead of ripaudio's
            # rip-audio.ps1. Confirmed live: a "Batman Forever" attempt that hit this error
            # turned out to be the soundtrack CD, not the movie DVD. Reuses the same
            # Get-DiscTypeLabel helper the drive listing above uses, so there is only one
            # place that knows how to tell an audio CD apart from a video disc.
            # Only attempted when a real drive letter is known: in -DriveIndex mode,
            # $driveLetter is just $Drive's unrelated default ("D:" unless overridden) and
            # may not be the physical drive MakeMKV actually read from, so the check would
            # be unreliable there.
            $looksLikeAudioCd = ($DriveIndex -lt 0) -and ((Get-DiscTypeLabel -DriveLetter $driveLetter) -eq 'Audio CD')
            if ($looksLikeAudioCd) {
                $errorMessage = "This looks like an audio CD, not a DVD/Blu-ray - MakeMKV rips video discs, not music CDs. If this is a music CD, use the ripaudio project's rip-audio.ps1 instead (e.g. .\rip-audio.ps1 -Drive $driveLetter)."
            } else {
                $errorMessage = "The drive rejected a read command for this disc (SCSI: ILLEGAL MODE FOR THIS TRACK) - the drive was found but could not read the disc. This can mean copy protection (CSS on DVD, AACS/BD+ on Blu-ray), a dirty or damaged disc, or an incompatible disc/drive combination - not necessarily CSS specifically. Try cleaning the disc, trying a different drive, or checking that MakeMKV has a valid licence key."
            }
            Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
        } elseif ($makemkvOutputText -match "IFO|BUP|VOB|VTS") {
            $errorMessage = "Disc is corrupt or unreadable - MakeMKV found the drive but could not read the disc structure"
            Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
        } else {
            if ($DriveIndex -ge 0) {
                $errorMessage = "Drive not found: Drive index $DriveIndex does not exist or is not accessible"
            } else {
                $errorMessage = "Drive not found: $driveLetter - verify the drive letter is correct"
            }
            Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
        }
    }
    # Check for drive not found / doesn't exist (other patterns)
    elseif ($makemkvOutputText -match "no disc" -or
            $makemkvOutputText -match "can't find" -or
            $makemkvOutputText -match "invalid drive") {
        if ($DriveIndex -ge 0) {
            $errorMessage = "Drive not found: Drive index $DriveIndex does not exist or is not accessible"
        } else {
            $errorMessage = "Drive not found: $driveLetter - verify the drive letter is correct"
        }
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    }
    # Check for empty drive / no disc inserted
    elseif ($makemkvOutputText -match "no media" -or
            $makemkvOutputText -match "medium not present" -or
            $makemkvOutputText -match "drive is empty" -or
            $makemkvOutputText -match "no disc in drive" -or
            $makemkvOutputText -match "insert a disc") {
        if ($DriveIndex -ge 0) {
            $driveHintMsg = if ($script:Config_DriveLabels.ContainsKey("$DriveIndex")) { $script:Config_DriveLabels["$DriveIndex"] } else { "drive index $DriveIndex" }
            $errorMessage = "Drive is empty ($driveHintMsg) - please insert a disc"
        } else {
            $errorMessage = "Drive $driveLetter is empty - please insert a disc"
        }
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    }
    # Check for disc not readable / can't detect disc
    elseif ($makemkvOutputText -match "can't access" -or
            $makemkvOutputText -match "read error" -or
            $makemkvOutputText -match "cannot read" -or
            $makemkvOutputText -match "failed to read") {
        $errorMessage = "Disc is corrupt or unreadable - the disc may be damaged"
        Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    }

    Stop-WithError -Step "STEP 1/4: MakeMKV rip" -Message $errorMessage
}

$rippedFiles = Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue
if ($null -eq $rippedFiles -or $rippedFiles.Count -eq 0) {
    # MakeMKV succeeded but no files created - likely no valid titles found
    $errorMessage = "No MKV files were created"

    # Check output for clues about why no files were created.
    # Device-disconnect is checked first and specifically excludes the generic "no valid title"
    # match below: MakeMKV always prints a "X titles saved, Y failed" summary at the end of a
    # rip, so "0 titles saved" appears whenever EVERY title fails to save for ANY reason - a
    # disconnected drive, a full disk, permissions, anything - not just "no disc was found".
    # Matching that bare "0 titles" substring (as this used to) misreported a drive that
    # disconnected mid-save - which MakeMKV had already read 21 titles from moments earlier -
    # as if no disc were present at all.
    if (Test-MakeMkvDriveDisconnected -OutputText $makemkvOutputText) {
        $errorMessage = "The drive disconnected (or the disc was ejected) while MakeMKV was saving titles - the disc itself was read fine, but nothing could be written. Check the drive's USB/power connection and try again."
    } elseif ($makemkvOutputText -match "no valid title" -or $makemkvOutputText -match "no titles found") {
        $errorMessage = "No disc detected in drive - MakeMKV could not find any valid titles"
    } elseif ($makemkvOutputText -match "copy protection" -or $makemkvOutputText -match "protected") {
        $errorMessage = "Disc may be copy-protected or encrypted - MakeMKV could not extract titles"
    } else {
        $errorMessage = "No MKV files were created - check if disc is readable and contains valid content"
    }

    Write-Host "`nERROR: $errorMessage" -ForegroundColor Red
    Stop-WithError -Step "STEP 1/4: MakeMKV rip" -Message $errorMessage
}

Write-Timestamp "Step 1/4: MakeMKV rip finished"
if ($wasKilledForStuck) {
    Write-Host "`nMakeMKV rip partially complete (killed due to stuck read error)" -ForegroundColor Yellow
    Write-Host "Files salvaged: $($rippedFiles.Count)" -ForegroundColor White
    Write-Log "MakeMKV killed after $stuckThreshold consecutive read errors at offset $stuckOffset - $($rippedFiles.Count) file(s) salvaged"
} else {
    Write-Host "`nMakeMKV rip complete!" -ForegroundColor Green
    Write-Host "Files ripped: $($rippedFiles.Count)" -ForegroundColor White
}
Write-Log "STEP 1/4: MakeMKV rip complete - $($rippedFiles.Count) file(s)"
foreach ($file in $rippedFiles) {
    Write-Host "  - $($file.Name) ($([math]::Round($file.Length/1GB, 2)) GB)" -ForegroundColor Gray
    Write-Log "  Ripped: $($file.Name) ($([math]::Round($file.Length/1GB, 2)) GB)"
}

# Some titles saved, some not (see Get-MakeMkvSaveSummary in Load-Config.ps1): stop and ask
# instead of encoding a short set as if it were the whole disc.
$newMkvNames = @($rippedFiles | Where-Object { $mkvFilesBeforeAttempt -notcontains $_.Name } | Sort-Object LastWriteTime | ForEach-Object { $_.Name })
$saveSummary = Get-MakeMkvSaveSummary -OutputText $makemkvOutputText -Killed:$wasKilledForStuck -FileNames $newMkvNames
$script:PartialRipWarning = Get-PartialRipWarning $saveSummary
if ($saveSummary) { Write-Log "MakeMKV summary: $($saveSummary.Saved) title(s) saved, $($saveSummary.Failed) failed" }
if ($script:PartialRipWarning) {
    Write-Log "WARNING: $($script:PartialRipWarning)"
    # A failed title can leave a part-written MKV; set it aside so it is never encoded.
    foreach ($failedName in $saveSummary.FailedFiles) {
        $failedPath = Join-Path $makemkvOutputDir $failedName
        if (Test-Path -LiteralPath $failedPath) {
            # -Force: an older .failed leftover from an earlier attempt is worthless
            Move-Item -LiteralPath $failedPath -Destination "$failedPath.failed" -Force
            Write-Log "Part-written file set aside: $failedName -> $failedName.failed"
        }
    }
    $rippedFiles = @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue)
    if ($rippedFiles.Count -eq 0) {
        Stop-WithError -Step "STEP 1/4: MakeMKV rip" -Message "$($script:PartialRipWarning). Nothing usable left to encode."
    }
    if (-not $NoSound) { try { [Console]::Beep(440, 300); [Console]::Beep(330, 500) } catch { } }
    $host.UI.RawUI.WindowTitle = "$windowTitle - INPUT"
    $partialChoice = Read-PartialRipChoice -Summary $saveSummary -Series:$Series
    $host.UI.RawUI.WindowTitle = $windowTitle
    Write-Log "Partial save: user chose to $partialChoice"
    if ($partialChoice -eq 'stop') {
        Write-Host "`nSaved MKVs kept in: $makemkvOutputDir" -ForegroundColor Yellow
        Stop-WithError -Step "STEP 1/4: MakeMKV rip" -Message "$($script:PartialRipWarning). Stopped before encoding; clean the disc (or use another drive) and rip again."
    }
}
Complete-CurrentStep

} # end of MakeMKV rip block

# Eject disc - also when Step 1 was skipped ([3] Continue with existing files): the disc
# is still in the drive and the rip no longer needs it. Skipped then if the drive is empty.
#
# This used to be Start-Job + Wait-Job -Timeout 15, which measured the wrong thing.
# Start-Job spawns a child powershell.exe, and when this script's own concurrent
# HandBrake encodes have the CPU pinned at 100% that spawn alone takes 18-33s
# (measured). The 15s timeout therefore expired during process startup, before the
# eject could ever be reported back - so the script announced "eject timed out,
# please eject manually" while the disc was already sitting in an open tray.
#
# Two changes fix that:
#   1. The eject is issued in-process as a direct device IOCTL. No child process,
#      no Explorer involvement, and it only touches the target drive - the old
#      Shell.Application path made the shell re-enumerate every optical drive,
#      which stalls when sibling drives are mid-rip in a concurrent session.
#   2. Success is confirmed by watching the drive go not-ready, rather than by
#      trusting a call to return within a deadline. DriveInfo.IsReady costs
#      single-digit milliseconds even under full load, so polling is cheap and,
#      unlike a wall-clock timeout, it reports what actually happened.
$skipEjectEmpty = $false
if ($skipMakeMkvRip -and -not $NoEject) {
    try { $skipEjectEmpty = -not (New-Object System.IO.DriveInfo (($driveLetter.TrimEnd('\').TrimEnd(':')) + ":")).IsReady } catch { $skipEjectEmpty = $true }
}
if ($NoEject) {
    Write-Host "`nSkipping disc eject (-NoEject)" -ForegroundColor Gray
    Write-Log "Disc eject skipped (-NoEject)"
} elseif ($skipEjectEmpty) {
    Write-Log "Disc eject skipped (Step 1 skipped and no disc in $driveLetter)"
} else {

Write-Timestamp "Ejecting disc"
Write-Host "`nEjecting disc from drive $driveLetter..." -ForegroundColor Yellow

function Test-OpticalMediaPresent {
    param([string]$Root)
    try { return (New-Object System.IO.DriveInfo $Root).IsReady } catch { return $false }
}

function Invoke-OpticalEject {
    param([string]$Root)

    if (-not ('RipDiscEject' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

public static class RipDiscEject {
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateFileW(string name, uint access, uint share,
        IntPtr security, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeviceIoControl(IntPtr handle, uint code,
        IntPtr inBuffer, uint inSize, IntPtr outBuffer, uint outSize,
        out uint returned, IntPtr overlapped);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);

    private const uint GENERIC_READ = 0x80000000;
    private const uint FILE_SHARE_READ_WRITE = 0x00000003;
    private const uint OPEN_EXISTING = 3;
    private const uint IOCTL_STORAGE_EJECT_MEDIA = 0x002D4808;

    public static bool Eject(string driveRoot, out int error) {
        error = 0;
        string path = @"\\.\" + driveRoot.TrimEnd('\\').TrimEnd(':') + ":";
        IntPtr handle = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ_WRITE,
            IntPtr.Zero, OPEN_EXISTING, 0, IntPtr.Zero);
        if (handle == new IntPtr(-1)) {
            error = Marshal.GetLastWin32Error();
            return false;
        }
        try {
            uint returned;
            bool ok = DeviceIoControl(handle, IOCTL_STORAGE_EJECT_MEDIA,
                IntPtr.Zero, 0, IntPtr.Zero, 0, out returned, IntPtr.Zero);
            if (!ok) { error = Marshal.GetLastWin32Error(); }
            return ok;
        } finally {
            CloseHandle(handle);
        }
    }
}
'@
    }

    $ejectError = 0
    $ok = [RipDiscEject]::Eject($Root, [ref]$ejectError)
    return @{ Ok = $ok; Error = $ejectError }
}

$ejectRoot = ($driveLetter.TrimEnd('\').TrimEnd(':')) + ":"
$ejectSuccess = $false

for ($ejectAttempt = 1; $ejectAttempt -le 2 -and -not $ejectSuccess; $ejectAttempt++) {
    if ($ejectAttempt -eq 2) {
        Write-Host "Retrying eject (attempt 2)..." -ForegroundColor Yellow
        Write-Log "Retrying disc eject for drive $driveLetter (attempt 2)"
        Start-Sleep -Seconds 2
    }

    $ejectResult = Invoke-OpticalEject -Root $ejectRoot
    if (-not $ejectResult.Ok) {
        Write-Log "Eject request for drive $driveLetter failed on attempt $ejectAttempt (win32 error $($ejectResult.Error))"
    }

    # Wait for the tray to actually open. Trays typically respond in well under a
    # second; 20s is a generous ceiling that costs nothing when the eject worked.
    for ($ejectWaited = 0; $ejectWaited -lt 20; $ejectWaited++) {
        if (-not (Test-OpticalMediaPresent $ejectRoot)) { $ejectSuccess = $true; break }
        Start-Sleep -Seconds 1
    }
}

if ($ejectSuccess) {
    Write-Host "Disc ejected successfully" -ForegroundColor Green
    Write-Log "Disc ejected from drive $driveLetter"
} else {
    Write-Host "Could not eject disc after 2 attempts - please eject manually" -ForegroundColor Yellow
    Write-Log "WARNING: Disc still present in drive $driveLetter after 2 eject attempts"
    # Show Windows dialog box so user is notified even when not watching the terminal
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show(
        "Could not eject the disc for '$title' on drive $driveLetter.`n`nPlease eject it manually.",
        "RipDisc - Eject Failed",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}

} # end of -NoEject guard


# ========== BLU-RAY MODE GUARD ==========
# A single title cannot be bigger than the disc it came from, and DVD-9 (dual
# layer) tops out at ~8.5 GB. Any MKV above that is therefore proof of a Blu-ray
# source, regardless of what was passed on the command line.
#
# This matters because without -Bluray the DVD subtitle branch runs
# (--all-subtitles --subtitle-burned=none), and Blu-ray PGS tracks get burned
# into the picture anyway despite that flag - see PR #67. Burned-in subtitles
# cannot be removed afterwards, and the source MKVs are deleted as soon as Step 2
# finishes, so this is the last point where the mistake is still cheap to fix.
#
# Checked per-file rather than on the total: MakeMKV often emits the same feature
# as more than one title, so a DVD's files can legitimately sum past 8.5 GB.
# Sits before the queue block so a queued job carries the corrected flag too.
if (-not $Bluray) {
    $dvd9CapacityBytes = 8.5GB
    $rippedMkvs = @(Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv" -ErrorAction SilentlyContinue)
    $oversizedMkvs = @($rippedMkvs | Where-Object { $_.Length -gt $dvd9CapacityBytes } | Sort-Object Length -Descending)

    if ($oversizedMkvs.Count -gt 0) {
        $biggestMkv = $oversizedMkvs[0]
        $biggestGB = [math]::Round($biggestMkv.Length / 1GB, 2)

        Write-Host "`n========================================" -ForegroundColor Yellow
        Write-Host "BLU-RAY DETECTED, BUT -Bluray WAS NOT PASSED" -ForegroundColor Yellow
        Write-Host "========================================" -ForegroundColor Yellow
        Write-Host "Largest ripped title: $($biggestMkv.Name) ($biggestGB GB)" -ForegroundColor White
        Write-Host "A DVD cannot hold a single title that large (DVD-9 limit is 8.5 GB)." -ForegroundColor White
        Write-Host "`nIn DVD mode HandBrake burns the PGS subtitle tracks into the picture." -ForegroundColor Red
        Write-Host "That cannot be undone once encoding has finished." -ForegroundColor Red
        Write-Log "Blu-ray guard: $($biggestMkv.Name) is $biggestGB GB (over 8.5 GB) but -Bluray was not passed"

        Write-Host "`n  [Enter] Switch to Blu-ray subtitle handling (recommended)" -ForegroundColor Green
        Write-Host "  [d]     Continue in DVD mode anyway - subtitles will be burned in" -ForegroundColor Gray
        Write-Host "  [a]     Abort and keep the ripped MKV files" -ForegroundColor Gray
        $blurayChoice = Read-Host "`nChoice"
        if ($null -ne $blurayChoice) { $blurayChoice = $blurayChoice.Trim().ToLowerInvariant() }

        if ($blurayChoice -eq 'a') {
            Write-Host "`nAborted before encoding. The ripped MKV files are kept at:" -ForegroundColor Yellow
            Write-Host "  $makemkvOutputDir" -ForegroundColor White
            Write-Host "`nResume without re-ripping the disc:" -ForegroundColor Yellow
            Write-Host "  .\continue-rip.ps1 -title `"$title`" -FromStep 2 -Bluray" -ForegroundColor Cyan
            Write-Log "Blu-ray guard: aborted before encoding - MKVs kept at $makemkvOutputDir"
            $host.UI.RawUI.WindowTitle = "$windowTitle - ABORTED"
            exit 1
        } elseif ($blurayChoice -eq 'd') {
            Write-Host "`nContinuing in DVD mode - subtitles will be burned in." -ForegroundColor Yellow
            Write-Log "Blu-ray guard: continuing in DVD mode despite Blu-ray-sized titles"
        } else {
            # Default (including an unanswered prompt) is the corrective, non-destructive choice.
            $Bluray = $true
            Write-Host "`nBlu-ray subtitle handling enabled for the rest of this run." -ForegroundColor Green
            Write-Log "Blu-ray guard: -Bluray enabled automatically for the remainder of this run"
            # $finalOutputDir was resolved before Step 1, so it is deliberately not re-routed
            # here - the folder already exists and may already hold encoded files.
            Write-Host "Output directory is unchanged: $finalOutputDir" -ForegroundColor Gray
            Write-Log "Blu-ray guard: output directory left as $finalOutputDir (resolved before the rip)"
        }
    }
}


# ========== QUEUE MODE: ADD TO QUEUE AND EXIT ==========
if ($Queue) {
    Write-Log "QUEUE MODE: Writing encoding job to queue file..."
    Write-Host "`n[QUEUE MODE] Adding encoding job to queue..." -ForegroundColor Green

    $queueFilePath = Join-Path $tempRoot "handbrake-queue.json"
    $lockFilePath = "$queueFilePath.lock"

    $entry = @{
        Title = $title
        Series = [bool]$Series
        Season = $Season
        Disc = $Disc
        Bluray = [bool]$Bluray
        OutputDrive = $OutputDrive
        QueuedAt = (Get-Date -Format "o")
    }

    # Read existing queue with file locking
    $retryCount = 0
    $maxRetries = 10
    $lockAcquired = $false

    while (-not $lockAcquired -and $retryCount -lt $maxRetries) {
        try {
            $lockStream = [System.IO.File]::Open($lockFilePath, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            $lockAcquired = $true
        } catch {
            $retryCount++
            Start-Sleep -Milliseconds 500
        }
    }

    if (-not $lockAcquired) {
        Write-Host "WARNING: Could not acquire lock file - writing without lock" -ForegroundColor Red
    }

    try {
        if (Test-Path $queueFilePath) {
            $queue = Get-Content $queueFilePath -Raw | ConvertFrom-Json
            if ($queue -isnot [System.Array]) { $queue = @($queue) }
        } else {
            $queue = @()
        }

        $queue += $entry
        $queue | ConvertTo-Json -Depth 10 | Set-Content $queueFilePath -Encoding UTF8
    } finally {
        if ($lockStream) { $lockStream.Close() }
        Remove-Item $lockFilePath -Force -ErrorAction SilentlyContinue
    }

    $mkvCount = (Get-ChildItem -Path $makemkvOutputDir -Filter "*.mkv").Count

    Write-Timestamp "Job queued"
    Write-Host "`n========================================" -ForegroundColor Cyan
    Write-Host "QUEUED!" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host "`nTitle: $title" -ForegroundColor White
    Write-Host "MKV files: $mkvCount" -ForegroundColor White
    Write-Host "Queue file: $queueFilePath" -ForegroundColor White
    Write-Host "Total jobs in queue: $($queue.Count)" -ForegroundColor White
    Write-Host "`nRun 'RipDisc -processQueue' to encode all queued jobs sequentially" -ForegroundColor Yellow
    Write-Host "========================================" -ForegroundColor Cyan
    Show-CoffeeBadge

    Write-Log "QUEUE MODE: Job added to queue ($($queue.Count) total jobs)"
    Remove-RipTicket $script:RipTicketPath
    Write-Log "Queue file: $queueFilePath"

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
    $host.UI.RawUI.WindowTitle = "$windowTitle - QUEUED"
    exit 0
}


# ========== STEP 2: ENCODE WITH HANDBRAKE ==========
Set-CurrentStep -StepNumber 2
$script:LastWorkingDirectory = $finalOutputDir
Write-Log "STEP 2/4: Starting HandBrake encoding..."
Write-Timestamp "Step 2/4: HandBrake encoding"
Write-Host "`n[STEP 2/4] Starting HandBrake encoding..." -ForegroundColor Green

# Check if destination drive is ready before attempting to create directories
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

# ========== GENERATE RECOVERY SCRIPT ==========
# Create a recovery .ps1 with HandBrakeCLI commands for each MKV file.
# If encoding fails, the user can run this script to resume encoding manually.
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
# HandBrake's -o silently overwrites, so each output name is chosen once, here, never
# reusing a file already in the output folder (gets "-1", "-2" ... instead). The recovery
# script and the encode loop below both use these paths.
$encodeTargets = @{}
foreach ($mkv in $mkvFiles) {
    $target = Get-UniqueFilePath -DestDir $finalOutputDir -FileName ($mkv.BaseName + ".mp4")
    while ($encodeTargets.Values -contains $target) {
        $target = Get-UniqueFilePath -DestDir $finalOutputDir -FileName ([System.IO.Path]::GetFileNameWithoutExtension($target) + "-1.mp4")
    }
    if ((Split-Path $target -Leaf) -ne ($mkv.BaseName + ".mp4")) {
        Write-Host "$($mkv.BaseName).mp4 already exists in the output folder - encoding to $(Split-Path $target -Leaf) instead" -ForegroundColor Yellow
        Write-Log "Output name taken, not overwriting: $($mkv.BaseName).mp4 -> $(Split-Path $target -Leaf)"
    }
    $encodeTargets[$mkv.FullName] = $target
}
foreach ($mkv in $mkvFiles) {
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

$fileCount = 0
foreach ($mkv in $mkvFiles) {
    $fileCount++
    $inputFile = $mkv.FullName
    $outputFile = $encodeTargets[$mkv.FullName]

    Write-Timestamp "Encoding file $fileCount of $($mkvFiles.Count)"
    Write-Host "`n--- Encoding file $fileCount of $($mkvFiles.Count) ---" -ForegroundColor Cyan
    Write-Host "Input:  $($mkv.Name)" -ForegroundColor White
    Write-Host "Output: $(Split-Path $outputFile -Leaf)" -ForegroundColor White
    Write-Host "Size:   $([math]::Round($mkv.Length/1GB, 2)) GB" -ForegroundColor White
    Write-Log "Encoding file $fileCount of $($mkvFiles.Count): $($mkv.Name) ($([math]::Round($mkv.Length/1GB, 2)) GB)"
    if ($script:RipTicketPath) { Update-RipTicket -Path $script:RipTicketPath -Detail "encoding file $fileCount of $($mkvFiles.Count)" -PartialFile $outputFile }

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
        Write-Timestamp "Encoding complete: $($mkv.Name)"
        Write-Host "`nEncoding complete: $($mkv.Name)" -ForegroundColor Green
        if ($script:RipTicketPath) { Update-RipTicket -Path $script:RipTicketPath -PartialFile '' }
        Write-Host "Output size: $([math]::Round($encodedSize/1GB, 2)) GB" -ForegroundColor White
        Write-Log "Encoded: $($mkv.Name) -> $(Split-Path $outputFile -Leaf) ($([math]::Round($encodedSize/1GB, 2)) GB)"
    } else {
        Stop-WithError -Step "STEP 2/4: HandBrake encoding" -Message "Output file not created for $($mkv.Name)"
    }
}
Complete-CurrentStep
Write-Log "STEP 2/4: HandBrake encoding complete - $fileCount file(s) encoded"

# Delete recovery script after successful encoding
if (Test-Path $recoveryScriptPath) {
    Remove-Item $recoveryScriptPath -Force
    Write-Host "Recovery script deleted (encoding successful)" -ForegroundColor Gray
    Write-Log "Recovery script deleted: $recoveryScriptPath"
}

# Wait for HandBrake to fully release file handles before proceeding
Write-Host "`nWaiting for file handles to be released..." -ForegroundColor Yellow
Start-Sleep -Seconds 3
Write-Host "File handle wait complete" -ForegroundColor Green

# Delete MakeMKV temporary directory after successful encode
Write-Host "`nChecking for successful encodes..." -ForegroundColor Yellow
# Only this run's own encodes count: a film already in the folder must not vouch for them
$encodedFiles = @($encodeTargets.Values | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { Get-Item -LiteralPath $_ } | Where-Object { $_.Length -gt 0 })
$script:OwnRipFiles = @($encodedFiles | ForEach-Object { $_.Name })
$script:EncodedFilesTooSmall = $false
if ($encodedFiles.Count -gt 0 -and $encodedFiles.Count -eq $encodeTargets.Count) {
    # Safety check: verify largest encoded file is at least 100MB
    # If all files are suspiciously small, encoding likely failed silently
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
        # Open Recycle Bin so user can review
        Start-Process explorer.exe -ArgumentList "shell:RecycleBinFolder"
        Write-Host "Opened Recycle Bin for review" -ForegroundColor Yellow
        Write-Log "Opened Recycle Bin for user review"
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

# ========== STEP 3: RENAME AND ORGANIZE ==========
Set-CurrentStep -StepNumber 3
$script:LastWorkingDirectory = $finalOutputDir
Write-Log "STEP 3/4: Organizing files..."
Write-Timestamp "Step 3/4: Organising files"
Write-Host "`n[STEP 3/4] Organizing files..." -ForegroundColor Green

# Everything below renames, moves and deletes files in the CURRENT directory. If
# this cd silently fails, that current directory is wherever the script was
# launched from - which is how a run once renamed every file in the repo folder
# it was started from, using an empty prefix. Fail loudly, and confirm we really
# landed in the target before touching anything.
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

$otherFiles = @(Get-ChildItem -File | Where-Object { $script:OwnRipFiles -notcontains $_.Name })
if ($otherFiles.Count -gt 0) {
    Write-Host "Leaving $($otherFiles.Count) file(s) that are not from this rip as they are:" -ForegroundColor Gray
    $otherFiles | ForEach-Object { Write-Host "  - $($_.Name)" -ForegroundColor Gray }
}

if ($script:IsGenreSeries) {
    # ========== GENRE SERIES MODE: multi-disc box set (e.g. documentary series) ==========
    # Every MKV on the disc is a distinct episode of equal standing - there is no
    # Feature/extras split. Episodes are numbered sequentially and moved up out of
    # the per-disc subdirectory into the shared title (or Season) folder, so the
    # final layout is flat and Jellyfin-friendly rather than nested per disc.
    Write-Host "`nNumbering $($script:GenreLabel.ToLower()) series episodes..." -ForegroundColor Yellow
    $seasonTag = if ($Season -gt 0) { "S{0:D2}" -f $Season } else { "" }

    # $finalOutputDir is this disc's Disc$Disc subfolder; the target is its parent
    # (the title or Season folder shared by every disc in the box set).
    $genreSeriesTargetDir = Split-Path $finalOutputDir -Parent

    # Starting episode number: an explicit -StartEpisode always wins. Otherwise, scan the
    # shared target folder for the highest existing episode number and continue after it -
    # this is what lets a box set be ripped one disc per session without the user having
    # to remember or compute where numbering left off.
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

    # Episode titles: -EpisodeNames wins; otherwise fall back to the disc's own volume
    # label, which on a box set like this is the individual film's name. MakeMKV may not
    # report a label (and never does under -DriveIndex, where the drive list is skipped),
    # so ask Windows as well before giving up and numbering the file only.
    $discLabelForNames = $script:TargetDiscLabel
    if (-not $discLabelForNames -and $DriveIndex -lt 0) {
        $discLabelForNames = Get-DiscVolumeLabel -DriveLetter $driveLetter
    }
    # @() belt-and-braces: Resolve-EpisodeNames already returns an array, but a bare
    # string here would make the [index] lookup below return single characters.
    $resolvedEpisodeNames = @(Resolve-EpisodeNames -FileCount $episodeFiles.Count -Supplied $EpisodeNames -DiscLabel $discLabelForNames)
    if ($episodeFiles.Count -gt 1 -and -not ($EpisodeNames -and $EpisodeNames.Count -gt 0)) {
        Write-Host "  $($episodeFiles.Count) episodes on this disc - the disc label can only name one, so these are numbered only. Pass -EpisodeNames to title them." -ForegroundColor DarkYellow
        Write-Log "Genre series: $($episodeFiles.Count) episode files, no -EpisodeNames supplied - numbering without titles"
    }

    if (!(Test-Path $genreSeriesTargetDir)) {
        New-Item -ItemType Directory -Path $genreSeriesTargetDir -Force | Out-Null
    }

    $episodeNameIndex = 0
    foreach ($file in $episodeFiles) {
        $episodeTag = if ($seasonTag) { "$seasonTag`E{0:D2}" -f $nextEpisode } else { "E{0:D2}" -f $nextEpisode }
        $thisEpisodeName = $resolvedEpisodeNames[$episodeNameIndex]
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
    # Episodes stay in this disc's Disc$Disc folder - the folder already says which disc
    # they came from, so the name carries no disc number (extras go to <Series>\Season 0). Episodes vs extras, the
    # confirmation prompt, rename-manifest.csv and undo-rename.ps1 all live in
    # SeriesEpisodes.ps1 (shared with continue-rip.ps1).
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
        -OnlyFiles $script:OwnRipFiles -UndoScriptSource (Join-Path $PSScriptRoot 'undo-rename.ps1') -HandBrakePath $handbrakePath

    # Keep files in disc subdirectory (Jellyfin scans recursively)
    Write-Host "Episodes kept in disc directory: $finalOutputDir" -ForegroundColor Green
    Write-Log "Episodes kept in disc directory: $finalOutputDir"
} else {
    # ========== MOVIE MODE: Original behavior ==========
    # prefix files with parent dir name (only if not already prefixed)
    # For disc 2+, add "Special Features-" after the movie name prefix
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
                    # Replace underscore with hyphen (e.g. Southpaw_t01.mp4 -> Southpaw-t01.mp4)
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
        } else {
            # rip-disc never resumes, so a Feature here was not made by this run: it is another
            # film's (the pre-rip folder check should have prevented this). Leave this disc's
            # files where they are rather than sweeping the new film into extras.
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

    # Handle extras folder based on disc type
    if ($script:ForeignFeature) {
        Write-Host "`nSkipping the move to extras (see WARNING above)" -ForegroundColor Yellow
    } elseif ($isMainFeatureDisc) {
        # Disc 1: move non-feature videos to extras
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
        # Disc 2+: move videos to extras folder (exclude Feature file from disc 1)
        Write-Host "`nMoving special features to extras folder..." -ForegroundColor Yellow

        if (!(Test-Path $extrasDir)) {
            Write-Host "Creating extras directory..." -ForegroundColor Yellow
            New-Item -ItemType Directory -Path $extrasDir | Out-Null
            Write-Host "Extras directory created" -ForegroundColor Green
        } else {
            Write-Host "Extras directory already exists" -ForegroundColor Gray
        }

        # Exclude Feature file (may have been created by disc 1)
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

# ========== STEP 4: OPEN DIRECTORY ==========
Set-CurrentStep -StepNumber 4
Write-Log "STEP 4/4: Opening directory..."
Write-Timestamp "Step 4/4: Opening directory"
Write-Host "`n[STEP 4/4] Opening film directory..." -ForegroundColor Green
Write-Host "Opening: $finalOutputDir" -ForegroundColor Yellow
start $finalOutputDir
Complete-CurrentStep

Write-Host "`n========================================" -ForegroundColor Cyan
Write-Timestamp "Complete"
Write-Host "COMPLETE!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan

# Always show title being processed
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
if ($script:PartialRipWarning) {
    Write-Host "INCOMPLETE DISC: $($script:PartialRipWarning) - rip it again for the rest." -ForegroundColor Red
}

# Show summary of completed steps
Show-StepsSummary

# File summary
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
if ($CheckEbayPrice) {
    $ebayUrl = Get-EbaySoldListingsUrl -Title $title -Bluray:$Bluray -Series:$Series -Season $Season
    Write-Host "  eBay sold prices (UK, BIN, Very Good+): $ebayUrl" -ForegroundColor White
    Write-Log "eBay sold-listings URL: $ebayUrl"
}
Write-Host "========================================" -ForegroundColor Cyan
Show-CoffeeBadge

Write-Log "========== RIP SESSION COMPLETE =========="
Remove-RipTicket $script:RipTicketPath
Write-Log "Final location: $finalOutputDir"
if ($script:EncodedFilesTooSmall) {
    Write-Log "WARNING: Encoded files were too small - source MKV files preserved"
    Write-Log "Source MKV directory: $makemkvOutputDir"
} else {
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
