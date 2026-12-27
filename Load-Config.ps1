<#
.SYNOPSIS
    Loads RipDisc configuration from ripdisc-config.json.
    Falls back to auto-detection if config is missing or incomplete.
    Called by rip-disc.ps1 and continue-rip.ps1 via dot-sourcing.

.DESCRIPTION
    Sets the following script-scope variables:
      $script:Config_MakeMkvPath     - Full path to makemkvcon64.exe (or makemkvcon.exe)
      $script:Config_HandBrakePath   - Full path to HandBrakeCLI.exe
      $script:Config_TempRoot        - Root temp directory (default C:\Video)
      $script:Config_DefaultInputDrive  - Default disc drive letter (default D:)
      $script:Config_DefaultOutputDrive - Default output drive letter (default E:)
      $script:Config_DriveLabels     - Hashtable of drive index -> label
      $script:Config_TmdbApiKey      - TMDb API key (may be empty)
      $script:Config_MovieFolderNaming - 'title' or 'title-year' (movie / genre-film folders)
      $script:Config_LibraryStyle    - 'jellyfin' (Title-Feature.mp4, extras\) or 'plex' (Title.mp4, Other\)
      $script:ExtrasFolderName       - 'extras' or 'Other', from the library style
      $script:Config_AskFolderYear   - $false when the user chose "never ask" at the year prompt
      $script:Config_LibraryFolders  - Media server library folder names on the output drive (may be empty)
#>

$configFilePath = Join-Path $PSScriptRoot "ripdisc-config.json"

# ========== LOAD JSON CONFIG ==========
$cfg = $null
if (Test-Path $configFilePath) {
    try {
        $cfg = Get-Content $configFilePath -Raw | ConvertFrom-Json
    } catch {
        Write-Host "WARNING: Could not parse ripdisc-config.json - using defaults" -ForegroundColor Yellow
    }
}

# ========== AUTO-DETECT HELPER ==========
function Find-ToolPath {
    param(
        [string]$ExeName,
        [string[]]$SearchPaths,
        [string]$RegistryKey
    )

    # Check PATH first
    $inPath = Get-Command $ExeName -ErrorAction SilentlyContinue
    if ($inPath) { return $inPath.Source }

    # Check registry
    if ($RegistryKey) {
        foreach ($root in @("HKLM:\SOFTWARE", "HKLM:\SOFTWARE\WOW6432Node", "HKCU:\SOFTWARE")) {
            $fullKey = Join-Path $root $RegistryKey
            $reg = Get-ItemProperty -Path $fullKey -ErrorAction SilentlyContinue
            if ($reg -and $reg.InstallLocation) {
                $candidate = Join-Path $reg.InstallLocation $ExeName
                if (Test-Path $candidate) { return $candidate }
            }
        }
    }

    # Check common paths
    foreach ($p in $SearchPaths) {
        if (Test-Path $p) { return $p }
    }

    return $null
}

# ========== RESOLVE MAKEMKV ==========
$script:Config_MakeMkvPath = $null
if ($cfg -and $cfg.makemkvPath -and (Test-Path $cfg.makemkvPath)) {
    $script:Config_MakeMkvPath = $cfg.makemkvPath
} else {
    $script:Config_MakeMkvPath = Find-ToolPath -ExeName "makemkvcon64.exe" -SearchPaths @(
        "C:\Program Files (x86)\MakeMKV\makemkvcon64.exe",
        "C:\Program Files\MakeMKV\makemkvcon64.exe"
    ) -RegistryKey "MakeMKV"

    if (-not $script:Config_MakeMkvPath) {
        $script:Config_MakeMkvPath = Find-ToolPath -ExeName "makemkvcon.exe" -SearchPaths @(
            "C:\Program Files (x86)\MakeMKV\makemkvcon.exe",
            "C:\Program Files\MakeMKV\makemkvcon.exe"
        ) -RegistryKey "MakeMKV"
    }
}

# ========== RESOLVE HANDBRAKE ==========
$script:Config_HandBrakePath = $null
if ($cfg -and $cfg.handbrakePath -and (Test-Path $cfg.handbrakePath)) {
    $script:Config_HandBrakePath = $cfg.handbrakePath
} else {
    $script:Config_HandBrakePath = Find-ToolPath -ExeName "HandBrakeCLI.exe" -SearchPaths @(
        "C:\ProgramData\chocolatey\bin\HandBrakeCLI.exe",
        "C:\Program Files\HandBrake\HandBrakeCLI.exe",
        "C:\Program Files (x86)\HandBrake\HandBrakeCLI.exe"
    ) -RegistryKey "HandBrake"
}

# ========== RESOLVE OTHER CONFIG ==========
$script:Config_TempRoot = if ($cfg -and $cfg.tempRoot) { $cfg.tempRoot } else { "C:\Video" }
$script:Config_DefaultInputDrive = if ($cfg -and $cfg.defaultInputDrive) { $cfg.defaultInputDrive } else { "D:" }
$script:Config_DefaultOutputDrive = if ($cfg -and $cfg.defaultOutputDrive) { $cfg.defaultOutputDrive } else { "E:" }

# Drive labels
$script:Config_DriveLabels = @{}
if ($cfg -and $cfg.driveLabels) {
    $cfg.driveLabels.PSObject.Properties | ForEach-Object {
        $script:Config_DriveLabels[$_.Name] = $_.Value
    }
}
if ($script:Config_DriveLabels.Count -eq 0) {
    $script:Config_DriveLabels["0"] = "Internal drive"
    $script:Config_DriveLabels["1"] = "External drive"
}

# TMDb API key (config file takes precedence over env var)
$script:Config_TmdbApiKey = ""
if ($cfg -and $cfg.tmdbApiKey) {
    $script:Config_TmdbApiKey = $cfg.tmdbApiKey
} elseif ($env:TMDB_API_KEY) {
    $script:Config_TmdbApiKey = $env:TMDB_API_KEY
}

# Movie / genre-film folder naming (setup.ps1 step 7): 'title' = "Slow Dance",
# 'title-year' = "Slow Dance (2014)". Series folders are never changed.
$script:Config_MovieFolderNaming = if ($cfg -and "$($cfg.movieFolderNaming)" -in @('title', 'title-year')) { "$($cfg.movieFolderNaming)" } else { 'title' }

# With 'title-year': ask for the year when nothing found one (default), or never ask -
# [N] at the year prompt saves askFolderYear = false; setup.ps1 step 7 turns it back on.
# Years found without asking (the title picked from the list, an existing folder) still count.
$script:Config_AskFolderYear = -not ($cfg -and $cfg.PSObject.Properties['askFolderYear'] -and $cfg.askFolderYear -eq $false)

# Library style (setup.ps1 step 7) - how a film's files are named for the media server:
#   jellyfin (default, the original naming): "Film (1970)-Feature.mp4", extras in "extras\",
#             Blu-ray "-Feature-BluRay", parts "-Part 1"
#   plex:     "Film (1970).mp4", extras in "Other\" (Jellyfin reads Other too),
#             Blu-ray "Film (1970) - BluRay.mp4", parts "Film (1970) - pt1.mp4"
# Plex does not know an "extras" folder or a "-Feature" suffix. Series naming is the same in both.
$script:Config_LibraryStyle = if ($cfg -and "$($cfg.libraryStyle)" -in @('jellyfin', 'plex')) { "$($cfg.libraryStyle)".ToLower() } else { 'jellyfin' }
$script:ExtrasFolderName = if ($script:Config_LibraryStyle -eq 'plex') { 'Other' } else { 'extras' }

# Saves one setting into ripdisc-config.json, keeping every other key. Creates the file if
# it is missing. Returns $true when written; a failure is reported, never fatal.
function Save-ConfigSetting {
    param([string]$Name, $Value, [string]$Path = (Join-Path $PSScriptRoot "ripdisc-config.json"))
    try {
        $obj = if (Test-Path -LiteralPath $Path) { Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json } else { $null }
        if (-not $obj) { $obj = [pscustomobject]@{} }
        $obj | Add-Member -NotePropertyName $Name -NotePropertyValue $Value -Force
        $obj | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $Path -Encoding UTF8
        return $true
    } catch {
        Write-Host "WARNING: could not save $Name to $Path - $($_.Exception.Message)" -ForegroundColor Yellow
        return $false
    }
}

# Media server library folders on the output drive (setup.ps1 step 5), e.g. DVDs,
# Documentaries, Music. Empty = not set up: the rip-time library prompt scans the drive.
$script:Config_LibraryFolders = @(if ($cfg -and $cfg.libraryFolders) { @($cfg.libraryFolders) | ForEach-Object { "$_".Trim() } | Where-Object { $_ } })

# ========== FOLDER NAMING HELPERS (shared by rip-disc.ps1 and continue-rip.ps1) ==========
# Folder under the output drive that holds a movie / genre film.
function Get-MovieParentFolder {
    param([switch]$Documentary, [switch]$Tutorial, [switch]$Fitness, [switch]$Music, [switch]$Surf, [string]$Genre = "", [switch]$Bluray)
    if ($Documentary) { return 'Documentaries' }
    if ($Tutorial) { return 'Tutorials' }
    if ($Fitness) { return 'Fitness' }
    if ($Music) { return 'Music' }
    if ($Surf) { return 'Surf' }
    if ($Genre) { return $Genre }
    if ($Bluray) { return 'Bluray' }
    return 'DVDs'
}

# "Documentary", "Surf Series", "Basketball", "TV Series", "Blu-ray" or "Movie" - the one
# content-type label for console, log and summary lines. $GenreLabel is $script:GenreLabel
# (a built-in genre or the -Genre folder name).
function Get-ContentTypeLabel {
    param([switch]$IsGenreSeries, [string]$GenreLabel = "", [switch]$Series, [switch]$Bluray)
    if ($IsGenreSeries) { return "$GenreLabel Series" }
    if ($GenreLabel) { return $GenreLabel }
    if ($Series) { return 'TV Series' }
    if ($Bluray) { return 'Blu-ray' }
    return 'Movie'
}

# A -Genre folder name must be one plain folder: no path separators, wildcards or other
# characters Windows rejects, and not "." / "..".
function Test-GenreFolderName {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name) -or $Name.Trim() -in @('.', '..')) { return $false }
    if ($Name.IndexOfAny([System.IO.Path]::GetInvalidFileNameChars()) -ge 0) { return $false }
    return $Name -notmatch '[\[\]*?]'
}

# Is the internet reachable? Probes HTTPS on the lookup hosts with a short timeout, so an
# offline machine costs ~3 s once instead of a timeout per lookup. Tests replace this.
function Test-InternetConnection {
    param([string[]]$Hosts = @('thediscdb.com', 'v2.sg.media-imdb.com'), [int]$TimeoutMs = 3000)
    try {
        if (-not [System.Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()) { return $false }
    } catch { }
    foreach ($h in $Hosts) {
        $client = New-Object System.Net.Sockets.TcpClient
        try {
            if ($client.ConnectAsync($h, 443).Wait($TimeoutMs) -and $client.Connected) { return $true }
        } catch {
        } finally {
            $client.Close()
        }
    }
    return $false
}

# Drives a rip can be written to (local and removable disks with a letter), for the
# output-drive prompt. Each: Letter ("F:"), Label, FreeGB. Tests pass their own list.
function Get-OutputDriveChoices {
    try {
        return @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType = 2 OR DriveType = 3' -ErrorAction Stop |
            Sort-Object DeviceID | ForEach-Object {
                [pscustomobject]@{ Letter = "$($_.DeviceID)"; Label = "$($_.VolumeName)"; FreeGB = [math]::Round(([double]$_.FreeSpace) / 1GB, 0) }
            })
    } catch {
        return @()
    }
}

# Asks which drive the rip goes to when -OutputDrive was not given. Enter (or end of
# input) takes $Default, the config's defaultOutputDrive. Returns e.g. "F:".
function Read-OutputDrive {
    param([string]$Default, [object[]]$Drives = @(), [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $Default = "$Default".TrimEnd('\')
    if ($Default -notmatch ':$') { $Default = "${Default}:" }
    $Default = $Default.ToUpper()
    Write-Host "`nNo -OutputDrive given - where should the rip go?" -ForegroundColor Cyan
    foreach ($d in $Drives) {
        $mark = if ($d.Letter -ieq $Default) { "  (default)" } else { "" }
        Write-Host ("  {0} {1,-20} {2,6} GB free{3}" -f $d.Letter, $(if ($d.Label) { $d.Label } else { '(no label)' }), $d.FreeGB, $mark) -ForegroundColor White
    }
    while ($true) {
        $answer = & $ReadInput "Output drive letter (Enter = $($Default.TrimEnd(':')))"
        if ($null -eq $answer -or "$answer".Trim() -eq '') { return $Default }
        $letter = "$answer".Trim().TrimEnd('\').TrimEnd(':').ToUpper()
        if ($letter -match '^[A-Z]$') {
            $letter = "${letter}:"
            if ($Drives.Count -eq 0 -or @($Drives | Where-Object { $_.Letter -ieq $letter }).Count -gt 0) { return $letter }
        }
        Write-Host "Not an output drive: '$answer'. Type a letter from the list, or Enter for $Default." -ForegroundColor Red
    }
}

# ========== PARTIAL MAKEMKV SAVE (some titles failed) ==========
# 2026-12-01, Extras Series 2 Disc 1: read errors on the disc, MakeMKV saved 3 of the 6
# episodes and the run carried on as if all was well - encoded E01-E03 (the third was really
# episode 4) and said nothing. Only "no files at all" stopped a rip. MakeMKV's own summary
# ("Copy complete. 3 titles saved, 3 failed.") and "Failed to save title N to file X" lines
# say exactly what was lost; these read them.
# Returns $null when nothing can be said, else Saved, Failed, FailedFiles (file names from the
# "Failed to save title" lines, may be fewer than Failed) and CutShort.
# -Killed: the stuck-sector watchdog ended MakeMKV, so there is no summary line. The total then
# comes from "Saving N titles", and the newest file (-FileNames, oldest first) is the one that
# was being written: reported as CutShort, but still counted and kept, as it may be watchable.
function Get-MakeMkvSaveSummary {
    param([string]$OutputText, [switch]$Killed, [string[]]$FileNames = @())
    if ($Killed) {
        $names = @($FileNames | Where-Object { $_ })
        $planned = [regex]::Matches("$OutputText", 'Saving (\d+) titles?')
        $missing = if ($planned.Count -gt 0) { [math]::Max(0, [int]$planned[$planned.Count - 1].Groups[1].Value - $names.Count) } else { 0 }
        $cutShort = if ($names.Count -gt 0) { $names[-1] } else { '' }
        return [pscustomobject]@{ Saved = $names.Count; Failed = $missing; FailedFiles = @(); CutShort = $cutShort }
    }
    $m = [regex]::Matches("$OutputText", '(\d+)\s+titles?\s+saved,\s*(\d+)\s+failed')
    if ($m.Count -eq 0) { return $null }
    $last = $m[$m.Count - 1]
    $files = @([regex]::Matches("$OutputText", 'Failed to save title \d+ to file (.+?)\s*$', 'Multiline') |
        ForEach-Object { Split-Path ($_.Groups[1].Value.Trim().Trim('"')) -Leaf } | Select-Object -Unique)
    return [pscustomobject]@{ Saved = [int]$last.Groups[1].Value; Failed = [int]$last.Groups[2].Value; FailedFiles = $files; CutShort = '' }
}

# One line saying what is missing; '' when the whole disc was saved.
function Get-PartialRipWarning {
    param([object]$Summary)
    if (-not $Summary -or ($Summary.Failed -le 0 -and -not $Summary.CutShort)) { return '' }
    $text = if ($Summary.Failed -gt 0) { "MakeMKV saved only $($Summary.Saved) of $($Summary.Saved + $Summary.Failed) titles" } else { "MakeMKV was stopped at a bad sector" }
    if ($Summary.FailedFiles.Count -gt 0) { $text += " - not saved: $($Summary.FailedFiles -join ', ')" }
    if ($Summary.CutShort) { $text += " - $($Summary.CutShort) is probably cut short" }
    return $text
}

# Asked when MakeMKV saved some titles but not all. Returns 'carry' or 'stop'.
# End of input carries on (scripted runs keep working; the warning is still logged).
function Read-PartialRipChoice {
    param([object]$Summary, [switch]$Series, [scriptblock]$ReadInput = { param($p) Read-Host $p })
    Write-Host ""
    Write-Host "WARNING: $(Get-PartialRipWarning $Summary)" -ForegroundColor Red
    Write-Host "  Usually read errors on the disc." -ForegroundColor Yellow
    if ($Series -and $Summary.Failed -gt 0) { Write-Host "  Episode numbers after a missing title will be wrong if you carry on." -ForegroundColor Yellow }
    Write-Host "  Cleaning the disc, or trying another drive, often gets the missing titles." -ForegroundColor Gray
    Write-Host "  [C] Carry on with the $($Summary.Saved) saved title(s)" -ForegroundColor White
    Write-Host "  [S] Stop here - the saved MKVs are kept; clean the disc and rip again" -ForegroundColor White
    while ($true) {
        $answer = & $ReadInput "Choice"
        if ($null -eq $answer) { return 'carry' }
        switch ("$answer".Trim().ToUpper()) {
            'C' { return 'carry' }
            'S' { return 'stop' }
            default { Write-Host "Type C or S." -ForegroundColor Red }
        }
    }
}

# ========== NUMBER AS A SERIES TITLE (-Series 4) ==========
# -Series is a switch, so `rip-disc.ps1 -Series 4` hands the 4 to -title: the rip went to
# F:\Series\4 as 4-S01-E01 and no title was looked up. A title that is only a number
# (1-2 digits) with -Series is asked about before anything else runs. A real numeric
# title (the show "24") is kept with [T].
# Returns @{ Title; Season; Aborted }. Enter / end of input takes the first option.
function Resolve-NumericSeriesTitle {
    param(
        [string]$Title,
        [switch]$Series,
        [int]$Season = 0,
        [scriptblock]$ReadInput = { param($p) Read-Host $p }
    )
    $result = @{ Title = $Title; Season = $Season; Aborted = $false }
    if (-not $Series -or "$Title".Trim() -notmatch '^\d{1,2}$') { return $result }
    $number = [int]"$Title".Trim()

    Write-Host ""
    Write-Host "The title is `"$($Title.Trim())`" - -Series takes no number, so it became the title." -ForegroundColor Yellow
    if ($Season -gt 0 -or $number -eq 0) {
        Write-Host "  [F] Find the title from the disc (Enter)" -ForegroundColor White
        $useKey = 'F'
    } else {
        Write-Host "  [S] Season $number, find the title from the disc (Enter)" -ForegroundColor White
        $useKey = 'S'
    }
    Write-Host "  [T] Keep `"$($Title.Trim())`" as the title" -ForegroundColor White
    Write-Host "  [A] Abort" -ForegroundColor White
    while ($true) {
        $answer = & $ReadInput "Choice"
        $key = if ($null -eq $answer) { '' } else { "$answer".Trim().ToUpper() }
        if ($key -eq '' -or $key -eq $useKey) {
            $result.Title = ''
            if ($useKey -eq 'S') { $result.Season = $number }
            return $result
        }
        if ($key -eq 'T') { return $result }
        if ($key -eq 'A') { $result.Aborted = $true; return $result }
        Write-Host "Type $useKey, T or A." -ForegroundColor Red
    }
}

# ========== MEDIA SERVER LIBRARIES (setup.ps1 step 5, and the rip-time library prompt) ==========
# Top-level folders of the output drive that a media server (Jellyfin/Plex) uses as
# libraries: F:\DVDs, F:\Documentaries, F:\Music ... Saved by setup.ps1 as libraryFolders
# (folder names, not paths, so they follow whichever output drive is picked).

# Test-LikelyLibraryFolder / Get-DriveLibraryCandidates live in MediaLibraries.ps1 (shared with setup.ps1)
. (Join-Path $PSScriptRoot 'MediaLibraries.ps1')

# What picking library folder $Name means for the rip: the built-in genre switch for
# Documentaries/Tutorials/Fitness/Music/Surf, Series for the TV series folder, the standard
# movie folder (DVDs or Bluray, by disc type) for DVDs/Bluray, else a -Genre folder.
# Returns @{ Kind = 'movie' | 'series' | 'switch' | 'genre'; Value = switch name | folder }.
function ConvertTo-LibraryChoice {
    param([string]$Name)
    switch -Regex ($Name) {
        '^(?i)(dvds|bluray)$'      { return @{ Kind = 'movie';  Value = '' } }
        '^(?i)series$'             { return @{ Kind = 'series'; Value = 'Series' } }
        '^(?i)documentaries$'      { return @{ Kind = 'switch'; Value = 'Documentary' } }
        '^(?i)tutorials$'          { return @{ Kind = 'switch'; Value = 'Tutorial' } }
        '^(?i)fitness$'            { return @{ Kind = 'switch'; Value = 'Fitness' } }
        '^(?i)music$'              { return @{ Kind = 'switch'; Value = 'Music' } }
        '^(?i)surf$'               { return @{ Kind = 'switch'; Value = 'Surf' } }
    }
    return @{ Kind = 'genre'; Value = $Name }
}

# True when a library folder looks like a music library ("Music", "Music Videos", "Live
# music" ...), so rip-disc.ps1 offers ripaudio first when one is picked.
function Test-MusicLibraryFolder {
    param([string]$Folder)
    if (-not $Folder) { return $false }
    return ((Split-Path "$Folder".TrimEnd('\') -Leaf) -match '(?i)music')
}

# Asks which library the rip goes into, after the output-drive prompt. Row 1 is always
# the standard movie folder (DVDs / Bluray by disc type) and Enter takes it, so the old
# behaviour is one keypress away. $Configured = libraryFolders from setup.ps1; when empty
# the drive's folders are scanned and the likely libraries listed (marked *), with the
# others behind [O]. [N] types a new folder. Returns a ConvertTo-LibraryChoice result
# plus Folder (the folder name), or $null on [A]bort.
function Read-LibraryChoice {
    param([string]$Drive, [string[]]$Configured = @(), [object[]]$Candidates = $null,
          [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $Drive = "$Drive".TrimEnd('\')
    $fromConfig = @($Configured | Where-Object { $_ }).Count -gt 0
    if ($fromConfig) {
        $all = @($Configured | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Name = "$_"; Likely = $true } })
    } else {
        if ($null -eq $Candidates) { $Candidates = @(Get-DriveLibraryCandidates -Drive $Drive) }
        $all = @($Candidates)
    }
    # DVDs / Bluray are row 1 already
    $all = @($all | Where-Object { $_.Name -notmatch '^(?i)(dvds|bluray)$' })
    $showAll = -not $fromConfig -and @($all | Where-Object { $_.Likely }).Count -eq 0
    $show = $true
    while ($true) {
        $rows = @(if ($showAll -or $fromConfig) { $all } else { $all | Where-Object { $_.Likely } })
        $hidden = $all.Count - $rows.Count
        if ($show) {
            Write-Host "`nWhich library on ${Drive}?" -ForegroundColor Cyan
            Write-Host "  [1] Movies - $Drive\DVDs or $Drive\Bluray, by disc type  (default)" -ForegroundColor White
            for ($i = 0; $i -lt $rows.Count; $i++) {
                $kind = ConvertTo-LibraryChoice $rows[$i].Name
                $note = if ($kind.Kind -eq 'series') { "  (TV series - S##-E## episode naming)" } elseif (-not $fromConfig -and -not $rows[$i].Likely) { "  (no video found)" } else { "" }
                Write-Host ("  [{0}] {1}\{2}{3}" -f ($i + 2), $Drive, $rows[$i].Name, $note) -ForegroundColor White
            }
            if ($hidden -gt 0) { Write-Host "  [O] Other folders on $Drive ($hidden more)" -ForegroundColor Gray }
            Write-Host "  [N] New folder" -ForegroundColor Gray
            Write-Host "  [A] Abort" -ForegroundColor Gray
            if (-not $fromConfig) { Write-Host "  (setup.ps1 can save your library folders so this list is always the same)" -ForegroundColor DarkGray }
            $show = $false
        }
        $answer = & $ReadInput "Library (Enter = 1)"
        if ($null -eq $answer -or "$answer".Trim() -eq '' -or "$answer".Trim() -eq '1') { return @{ Kind = 'movie'; Value = ''; Folder = '' } }
        $answer = "$answer".Trim()
        if ($answer -match '^\d+$' -and [int]$answer -ge 2 -and [int]$answer -le $rows.Count + 1) {
            $name = $rows[[int]$answer - 2].Name
            $c = ConvertTo-LibraryChoice $name
            $c.Folder = $name
            return $c
        }
        $key = $answer.ToUpper()
        if ($key -eq 'O' -and $hidden -gt 0) { $showAll = $true; $show = $true; continue }
        if ($key -eq 'A') { return $null }
        if ($key -eq 'N') {
            $text = & $ReadInput "New folder name under $Drive\ (blank to go back)"
            if ($null -eq $text) { return @{ Kind = 'movie'; Value = ''; Folder = '' } }
            $text = "$text".Trim()
            if (-not $text) { $show = $true; continue }
            if (Test-GenreFolderName $text) { $c = ConvertTo-LibraryChoice $text; $c.Folder = $text; return $c }
            Write-Host "Not a usable folder name: '$text'" -ForegroundColor Red
            continue
        }
        Write-Host "Invalid choice. Enter 1-$($rows.Count + 1)$(if ($hidden -gt 0) { ', O' }), N or A." -ForegroundColor Red
    }
}

# Spelling- and word-tolerant "is this search hit the same title?" for the year prompt:
# the same title (Test-NearMissTitle), one title's words all inside the other's
# ("Scarface" / "Scarface: The World Is Yours"), or most words shared. Real case
# 2026-11-01: "Duxford the Second World War Years" got "Gundu" and "Apocalypse: The
# Second World War" as year choices - none of them that film.
function Test-SimilarTitle {
    param([string]$A, [string]$B)
    if (Test-NearMissTitle $A $B) { return $true }
    $stop = @('the', 'a', 'an', 'of', 'and', 'in', 'on', 'at', 'to', 'for', 'with')
    $wa = @((("$A".ToLowerInvariant() -replace '&', ' and ') -replace '[^\p{L}\p{Nd}]+', ' ').Split(' ') | Where-Object { $_ -and $_ -notin $stop } | Select-Object -Unique)
    $wb = @((("$B".ToLowerInvariant() -replace '&', ' and ') -replace '[^\p{L}\p{Nd}]+', ' ').Split(' ') | Where-Object { $_ -and $_ -notin $stop } | Select-Object -Unique)
    if ($wa.Count -eq 0 -or $wb.Count -eq 0) { return $false }
    # The shared words must come in the same order in both titles. Real case 2026-11-01:
    # "The Story of Concorde" got "Concorde: The Untold Story" (2023) - same two words,
    # different title.
    $inA = @($wa | Where-Object { $_ -in $wb })
    $inB = @($wb | Where-Object { $_ -in $wa })
    if (($inA -join ' ') -ne ($inB -join ' ')) { return $false }
    $common = $inA.Count
    if ($common -eq [math]::Min($wa.Count, $wb.Count)) { return $true }
    $union = $wa.Count + $wb.Count - $common
    return ($common / $union) -ge 0.6
}

# Arguments the parameter list did not take ($UnknownArgs). A single bare switch such as
# -Basketball is offered as a new genre folder (<drive>\Basketball\<Title>); the user
# confirms, or says no and the rip goes to the standard folder. Returns
# @{ Genre = "Basketball" | ""; Error = "" | message }. $KnownParams lists the real
# parameter names, so a near-miss typo (-Documentry) is pointed out before asking.
function Resolve-CustomGenreArg {
    param([object[]]$Arguments = @(), [string]$OutputDrive, [string[]]$KnownParams = @(),
          [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $result = @{ Genre = ""; Error = "" }
    $Arguments = @($Arguments | Where-Object { $null -ne $_ -and "$_" -ne '' })
    if ($Arguments.Count -eq 0) { return $result }
    $switches = @($Arguments | Where-Object { "$_" -match '^-[A-Za-z][A-Za-z0-9]*:?$' })
    if ($switches.Count -ne 1 -or $Arguments.Count -ne 1) {
        $result.Error = "Unknown argument(s): $($Arguments -join ' '). Only one new folder switch (e.g. -Basketball) can be given, with no value after it."
        return $result
    }
    $name = "$($switches[0])".TrimStart('-').TrimEnd(':')
    $near = @($KnownParams | Where-Object { $_ -and (Get-EditDistance $_.ToLower() $name.ToLower()) -le 2 })
    if ($near.Count -gt 0) {
        Write-Host "`n-$name is not a rip-disc.ps1 option - did you mean -$($near[0])?" -ForegroundColor Yellow
    }
    $drive = "$OutputDrive".TrimEnd('\')
    Write-Host "`n-$name is not a built-in type. Treat it as a new folder?" -ForegroundColor Cyan
    Write-Host "  [Y] Yes - rip into $drive\$name\<Title>" -ForegroundColor White
    Write-Host "  [N] No  - rip into the standard folder ($drive\DVDs or $drive\Bluray)" -ForegroundColor White
    Write-Host "  [A] Abort" -ForegroundColor White
    while ($true) {
        $answer = & $ReadInput "Use $drive\${name}? (Y/N/A, Enter = Y)"
        if ($null -eq $answer) { return $result }
        switch ("$answer".Trim().ToUpper()) {
            { $_ -in @('Y', '') } { $result.Genre = $name; return $result }
            'N' { return $result }
            'A' { $result.Error = "Aborted."; return $result }
            default { Write-Host "Enter Y, N or A." -ForegroundColor Red }
        }
    }
}

# Levenshtein distance, for spotting a mistyped switch name.
function Get-EditDistance {
    param([string]$A, [string]$B)
    $prev = 0..$B.Length
    for ($i = 1; $i -le $A.Length; $i++) {
        $cur = @($i) + @(0) * $B.Length
        for ($j = 1; $j -le $B.Length; $j++) {
            $cost = if ($A[$i - 1] -eq $B[$j - 1]) { 0 } else { 1 }
            $cur[$j] = [math]::Min([math]::Min($prev[$j] + 1, $cur[$j - 1] + 1), $prev[$j - 1] + $cost)
        }
        $prev = $cur
    }
    return $prev[$B.Length]
}

# "Slow Dance" + "2014" -> "Slow Dance (2014)". No valid 4-digit year, no change.
# A title that already ends in a year ("Musica Surfica (2008)", as a pick-list title can)
# has that year replaced rather than doubled ("Musica Surfica (2008) (2008)", 2026-10-29).
# Parentheses are not PowerShell wildcard characters, so -Path / -like keep working.
function Get-MediaFolderName {
    param([string]$SafeTitle, [string]$Year = "")
    if ("$Year" -match '^\d{4}$') {
        # The year already inside the title ("Michael Collins (1996)-extras", 2026-11-24):
        # keep the title as typed rather than add a second "(1996)" at the end
        if ($SafeTitle -notmatch ' \(\d{4}\)$' -and $SafeTitle -match "\($Year\)") { return $SafeTitle }
        return "$($SafeTitle -replace ' \(\d{4}\)$', '') ($Year)"
    }
    return $SafeTitle
}

# The year a title already carries ("Musica Surfica (2008)" -> "2008"), anywhere in the
# title ("Michael Collins (1996)-extras" -> "1996"), else "".
function Get-TitleYear {
    param([string]$Title)
    if ($Title -match '\(((?:18|19|20)\d{2})\)') { return $Matches[1] }
    return ""
}

# The one existing folder for this title under $ParentDir, plain or with a year, so a
# Disc 2 / extras / continue-rip run lands in the folder the first run made. $null when
# there is none, or more than one (e.g. two films of the same name) - the caller decides.
# Spelling-tolerant title comparison: lower case, punctuation/spaces and a leading "the"
# ignored, then up to 2 letters different for titles of 8+ letters, 1 for 5-7, none for
# shorter ones (short titles are too easy to confuse: "Heat" / "Head"). Real case
# 2026-10-31: the Erin Brockovich DVD's label is spelled "Erin Brokovich".
function ConvertTo-LooseTitleKey {
    param([string]$Title)
    $k = "$Title".ToLowerInvariant() -replace '&', ' and '
    $k = ($k -replace '[^\p{L}\p{Nd}]+', ' ').Trim() -replace '^the\s+', ''
    return ($k -replace '\s+', '')
}

function Test-NearMissTitle {
    param([string]$A, [string]$B)
    $ka = ConvertTo-LooseTitleKey $A; $kb = ConvertTo-LooseTitleKey $B
    if (-not $ka -or -not $kb) { return $false }
    if ($ka -eq $kb) { return $true }
    # Different numbers = different titles: sequels, parts, issues ("Rocky 2" / "Rocky 3",
    # "Die Hard 2" / "Die Hard 4.0", "Issue 14" / "Issue 17"). Checked on all 1181 F: folders.
    if ((([regex]::Matches($ka, '\d+') | ForEach-Object { $_.Value }) -join ',') -ne
        (([regex]::Matches($kb, '\d+') | ForEach-Object { $_.Value }) -join ',')) { return $false }
    # One title plus extra words is a different title ("Dumb and Dumber" / "...To")
    if ($ka.StartsWith($kb) -or $kb.StartsWith($ka)) { return $false }
    $shorter = [math]::Min($ka.Length, $kb.Length)
    # 2 letters only for long titles: "Pale Rider" / "Whale Rider" are 2 apart at 9 letters
    $allowed = if ($shorter -ge 12) { 2 } elseif ($shorter -ge 5) { 1 } else { 0 }
    if ($allowed -eq 0 -or [math]::Abs($ka.Length - $kb.Length) -gt $allowed) { return $false }
    return ((Get-EditDistance -A $ka -B $kb) -le $allowed)
}

# Folders in $ParentDir spelled almost like $SafeTitle (Test-NearMissTitle on the name
# without its " (YYYY)"), excluding exact matches - Find-ExistingMediaFolder handles those.
# Lets a typo'd disc label or -title still land in the folder that already holds the film.
function Find-NearMissMediaFolders {
    param([string]$ParentDir, [string]$SafeTitle)
    if (-not $ParentDir -or -not (Test-Path -LiteralPath $ParentDir -PathType Container)) { return @() }
    $exact = '^' + [regex]::Escape($SafeTitle) + '( \(\d{4}\))?$'
    return @(Get-ChildItem -LiteralPath $ParentDir -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notmatch $exact -and (Test-NearMissTitle ($_.Name -replace ' \(\d{4}\)$', '') $SafeTitle) } |
        ForEach-Object { $_.Name })
}

function Find-ExistingMediaFolder {
    param([string]$ParentDir, [string]$SafeTitle)
    if (-not $ParentDir -or -not (Test-Path -LiteralPath $ParentDir -PathType Container)) { return $null }
    $pattern = '^' + [regex]::Escape($SafeTitle) + '( \(\d{4}\))?$'
    $hits = @(Get-ChildItem -LiteralPath $ParentDir -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $pattern })
    if ($hits.Count -eq 1) { return $hits[0].Name }
    return $null
}

# The folder name the old Get-SafeTitle rule gave $Title (illegal characters -> "_",
# brackets kept): "Strike Force: The Story" -> "Strike Force_ The Story".
function Get-LegacySafeTitle {
    param([string]$Title)
    return ($Title -replace '[\\/:*?"<>|]', '_').TrimEnd(' ', '.')
}

# $SafeTitle, or the old-rule name when a folder by that name (or "<name> (YYYY)") exists
# in one of $ParentDirs and none by the new name does - so titles ripped before the rule
# changed keep their folder (Disc 2 / extras / continue-rip land beside Disc 1).
function Resolve-LegacySafeTitle {
    param([string]$Title, [string]$SafeTitle, [string[]]$ParentDirs = @())
    $old = Get-LegacySafeTitle $Title
    if (-not $old -or $old -eq $SafeTitle) { return $SafeTitle }
    $dirs = @($ParentDirs | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Container) })
    foreach ($d in $dirs) { if (Find-ExistingMediaFolder -ParentDir $d -SafeTitle $SafeTitle) { return $SafeTitle } }
    foreach ($d in $dirs) {
        if (Find-ExistingMediaFolder -ParentDir $d -SafeTitle $old) {
            Write-Host "Using the existing folder name `"$old`" (named before titles dropped ':' etc.)" -ForegroundColor Gray
            return $old
        }
    }
    return $SafeTitle
}

# The name THIS run gives its main file, as a regex: "-Part N" for a documentary part,
# "-Feature-BluRay" for -Bluray, else "-Feature". Version-specific on purpose: a genre
# folder can hold the DVD "-Feature" and the Blu-ray "-Feature-BluRay" side by side
# (Jellyfin shows them as two versions), so one must not count as the other's clash.
#
# Plex style names the main file after its folder ("Film (1970).mp4"), so its patterns hold
# the placeholder {FOLDER}; Get-ExistingFeatureFile and Resolve-FeaturePattern fill it in.
function Get-FeatureNamePattern {
    param([switch]$Bluray, [int]$Part = 0, [string]$Style = $script:Config_LibraryStyle)
    if ($Style -eq 'plex') {
        if ($Part -gt 0) { return "^{FOLDER} - pt$Part\.[^.]+$" }
        if ($Bluray) { return '^{FOLDER} - BluRay\.[^.]+$' }
        return '^{FOLDER}\.[^.]+$'
    }
    if ($Part -gt 0) { return "-Part $Part\.[^.]+$" }
    if ($Bluray) { return '-Feature-BluRay\.[^.]+$' }
    return '-Feature\.[^.]+$'
}

# Any version's main file ("-Feature" or "-Feature-BluRay"). Step 3 never picks one of
# these as this disc's largest file and never moves one into extras.
$script:AnyFeaturePattern = '-Feature(-BluRay)?\.[^.]+$'

# What Step 3 adds to the folder name for this run's main file: "-Feature", "-Feature-BluRay",
# "-Part 2" (jellyfin) or "", " - BluRay", " - pt2" (plex).
function Get-FeatureSuffix {
    param([switch]$Bluray, [int]$Part = 0, [string]$Style = $script:Config_LibraryStyle)
    if ($Style -eq 'plex') {
        if ($Part -gt 0) { return " - pt$Part" }
        if ($Bluray) { return ' - BluRay' }
        return ''
    }
    if ($Part -gt 0) { return "-Part $Part" }
    if ($Bluray) { return '-Feature-BluRay' }
    return '-Feature'
}

# Every main file a folder can hold (either version, any part): never picked as this disc's
# largest file and never moved into the extras folder.
function Get-FeatureExcludePattern {
    param([string]$Style = $script:Config_LibraryStyle)
    if ($Style -eq 'plex') { return '^{FOLDER}( - BluRay| - pt\d+)?\.[^.]+$' }
    return '-Part \d+\.[^.]+$|' + $script:AnyFeaturePattern
}

# Fills a pattern's {FOLDER} placeholder (plex style) with the folder's name, as a literal.
function Resolve-FeaturePattern {
    param([string]$Pattern, [string]$FolderName)
    return $Pattern.Replace('{FOLDER}', [regex]::Escape("$FolderName"))
}

# The main-feature file already in $FolderPath (e.g. "Scarface-Feature.mp4"), or $null.
# A Disc 1 rip must never be put in a folder that already holds a film: Step 3 would see
# "Feature already exists" and sweep the new film into extras (Scarface 1932 into the
# 1983 film's folder, 2026-10-28). $Pattern is from Get-FeatureNamePattern.
function Get-ExistingFeatureFile {
    param([string]$FolderPath, [Parameter(Mandatory)][string]$Pattern)
    if (-not $FolderPath -or -not (Test-Path -LiteralPath $FolderPath -PathType Container)) { return $null }
    $Pattern = $Pattern.Replace('{FOLDER}', [regex]::Escape((Split-Path -Leaf $FolderPath)))
    $hit = Get-ChildItem -LiteralPath $FolderPath -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match $Pattern -and $_.Extension -match '^\.(mp4|mkv|m4v|avi|mov|wmv)$' } |
        Select-Object -First 1
    if ($hit) { return $hit.Name }
    return $null
}

# A film split across discs (Dances with Wolves, Gettysburg, 1900): Disc 2+ holds the rest of
# the film, not special features. Asked about a Disc 2+ movie only when it holds a title at
# least this long - special-features discs rarely do.
$script:FilmPartMinSeconds = 45 * 60

# Whether to ask "is this disc Part N of the film?": a plain movie / genre film Disc 2+, not
# -Extras, not -Series, not already a part (-FilmPart, or -Documentary -Disc N), with a title
# of at least $script:FilmPartMinSeconds on it.
function Test-ShouldAskFilmPart {
    param([int]$Disc, [switch]$Series, [switch]$Extras, [switch]$FeaturePart, [int]$LongestSeconds = 0)
    if ($Disc -lt 2 -or $Series -or $Extras -or $FeaturePart) { return $false }
    return $LongestSeconds -ge $script:FilmPartMinSeconds
}

# Asks whether a Disc 2+ with a film-length title is Part N of the film or a special-features
# disc. Returns 'part', 'extras' or 'abort'. End of input aborts (never silently rips).
function Read-FilmPartChoice {
    param([int]$Disc, [int]$LongestSeconds, [string]$Title = "",
        [scriptblock]$ReadInput = { param($p) Read-Host $p })
    $ts = [TimeSpan]::FromSeconds($LongestSeconds)
    $len = "{0}:{1:00}:{2:00}" -f [int][math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds
    $name = if ($Title) { $Title } else { "<Title>" }
    Write-Host "`nDisc $Disc holds a $len title - as long as a film. Is it Part $Disc of the film itself?" -ForegroundColor Cyan
    Write-Host "  (Long films such as Dances with Wolves or Gettysburg are split across two discs.)" -ForegroundColor Gray
    while ($true) {
        if ($script:Config_LibraryStyle -eq 'plex') {
            Write-Host "  [P]     Yes - Part $Disc of the film: saved as `"$name - pt$Disc`" beside Disc 1, and Disc 1's" -ForegroundColor White
            Write-Host "          film file becomes `"$name - pt1`" so Plex/Jellyfin play the parts as one film" -ForegroundColor White
        } else {
            Write-Host "  [P]     Yes - Part $Disc of the film: saved as `"$name-Part $Disc`" beside Disc 1, and Disc 1's" -ForegroundColor White
            Write-Host "          `"-Feature`" file becomes `"-Part 1`" so Jellyfin plays the parts as one film" -ForegroundColor White
        }
        Write-Host "  [Enter] No - a special-features disc (extras)" -ForegroundColor White
        Write-Host "  [A]     Abort (nothing ripped)" -ForegroundColor Gray
        $answer = & $ReadInput "Choice"
        if ($null -eq $answer) { return 'abort' }
        switch ("$answer".Trim().ToUpper()) {
            '' { return 'extras' }
            'P' { return 'part' }
            'A' { return 'abort' }
            default { Write-Host "Please answer P, Enter or A." -ForegroundColor Yellow }
        }
    }
}

# Part 2+ of a film split across discs: Disc 1 was ripped as "<Name>-Feature.mp4" (or
# "-Feature-BluRay" for -Bluray), which Jellyfin would show as a separate film from
# "<Name>-Part 2.mp4". Renames it to "<Name>-Part 1.<ext>" so Jellyfin stacks the parts into
# one film. Does nothing when a Part 1 already exists or there is no Feature. Returns
# "old -> new" when it renamed, else $null. Rename errors are thrown to the caller.
function Rename-FeatureToPartOne {
    param([string]$FolderPath, [switch]$Bluray, [string]$Style = $script:Config_LibraryStyle)
    if (-not $FolderPath -or -not (Test-Path -LiteralPath $FolderPath -PathType Container)) { return $null }
    if (Get-ExistingFeatureFile -FolderPath $FolderPath -Pattern (Get-FeatureNamePattern -Part 1 -Style $Style)) { return $null }
    $feature = Get-ExistingFeatureFile -FolderPath $FolderPath -Pattern (Get-FeatureNamePattern -Bluray:$Bluray -Style $Style)
    if (-not $feature) { return $null }
    # plex: "Film (1970).mp4" or "Film (1970) - BluRay.mp4" -> "Film (1970) - pt1.mp4"
    $newName = if ($Style -eq 'plex') { (Split-Path -Leaf $FolderPath) + ' - pt1' + [System.IO.Path]::GetExtension($feature) }
               else { $feature -replace '-Feature(-BluRay)?(\.[^.]+)$', '-Part 1$2' }
    if ($newName -eq $feature -or (Test-Path -LiteralPath (Join-Path $FolderPath $newName))) { return $null }
    Rename-Item -LiteralPath (Join-Path $FolderPath $feature) -NewName $newName -ErrorAction Stop
    return "$feature -> $newName"
}

# ========== NEVER TOUCH FILES THIS RIP DID NOT MAKE ==========
# The output folder may already hold someone's library (films, artwork, .nfo, subtitles).
# Step 3 only renames and moves names in $script:OwnRipFiles, nothing in the output folder is
# deleted, and only MKVs that were encoded are removed from the temp folder.

# True when an MP4 was finished: HandBrake writes the "moov" index last, so a half-written
# file has none and cannot be played. Reads only the top-level box headers.
function Test-Mp4Complete {
    param([Parameter(Mandatory)][string]$Path)
    $stream = $null
    try {
        $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
        $header = New-Object byte[] 16
        $pos = [long]0
        while ($pos + 8 -le $stream.Length) {
            $stream.Position = $pos
            $read = $stream.Read($header, 0, 16)
            if ($read -lt 8) { return $false }
            $size = ([long]$header[0] * 16777216) + ([long]$header[1] * 65536) + ([long]$header[2] * 256) + [long]$header[3]
            $type = [System.Text.Encoding]::ASCII.GetString($header, 4, 4)
            if ($size -eq 1) {
                if ($read -lt 16) { return $false }
                $size = [long]0
                for ($i = 8; $i -lt 16; $i++) { $size = $size * 256 + $header[$i] }
            } elseif ($size -eq 0) {
                $size = $stream.Length - $pos
            }
            if ($size -lt 8 -or $pos + $size -gt $stream.Length) { return $false }
            if ($type -eq 'moov') { return $true }
            $pos += $size
        }
        return $false
    } catch {
        return $false
    } finally {
        if ($stream) { $stream.Dispose() }
    }
}

# The finished encode of $Mkv already in $Dir (FileInfo), or $null. The same name is not
# enough: every disc has a title_t00, and an interrupted encode leaves half a file. It must
# be complete and no older than the MKV. "-1", "-2" are the names rip-disc.ps1 uses when the
# plain one was taken.
function Get-FinishedEncode {
    param([Parameter(Mandatory)][System.IO.FileInfo]$Mkv, [Parameter(Mandatory)][string]$Dir)
    if (-not (Test-Path -LiteralPath $Dir -PathType Container)) { return $null }
    $pattern = '^' + [regex]::Escape($Mkv.BaseName) + '(-\d+)?\.mp4$'
    return Get-ChildItem -LiteralPath $Dir -File |
        Where-Object { $_.Name -match $pattern -and $_.LastWriteTimeUtc -ge $Mkv.LastWriteTimeUtc -and (Test-Mp4Complete $_.FullName) } |
        Sort-Object LastWriteTimeUtc -Descending | Select-Object -First 1
}

# Names in $Dir that still carry MakeMKV's title number (title_t00.mp4, Southpaw-t01.mp4,
# Cream-title_t02-1.mp4): what an interrupted rip leaves behind, less any half-written MP4. Used only when resuming at
# Step 3, where the MKVs are gone and the name is all there is to go on.
function Get-RawRipFileNames {
    param([string]$Dir)
    if (-not $Dir -or -not (Test-Path -LiteralPath $Dir -PathType Container)) { return @() }
    return @(Get-ChildItem -LiteralPath $Dir -File |
        Where-Object { $_.Name -match '(^|[_-])t\d{2,}(-\d+)?\.(mp4|avi|mkv|mov|wmv)$' -and ($_.Extension -ne '.mp4' -or (Test-Mp4Complete $_.FullName)) } | ForEach-Object { $_.Name })
}

# Removes the MKVs that were encoded, then $Dir if that leaves it empty. Never recursive.
# Returns $true when the folder itself was removed.
function Remove-EncodedMkvs {
    param([string[]]$Paths, [Parameter(Mandatory)][string]$Dir)
    foreach ($p in $Paths) { Remove-Item -LiteralPath $p -Force -ErrorAction Stop }
    if (@(Get-ChildItem -LiteralPath $Dir -Force -ErrorAction Stop).Count -gt 0) { return $false }
    Remove-Item -LiteralPath $Dir -Force -ErrorAction Stop
    return $true
}

# True when this window is Windows Terminal. WT_SESSION is only set for shells Terminal starts
# itself; a window opened another way (a double-clicked script, Start-Process) is still shown
# in Terminal when that is the default, without the variable. Its console window is then
# owned by Terminal's main window, which is what this looks for.
function Test-WindowsTerminal {
    if ($env:WT_SESSION) { return $true }
    try {
        if (-not ('RipDisc.TerminalWindow' -as [type])) {
            Add-Type -Namespace RipDisc -Name TerminalWindow -ErrorAction Stop -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern System.IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern System.IntPtr GetAncestor(System.IntPtr hwnd, uint flags);
[DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(System.IntPtr hwnd, System.Text.StringBuilder name, int max);
'@
        }
        $owner = [RipDisc.TerminalWindow]::GetAncestor([RipDisc.TerminalWindow]::GetConsoleWindow(), 3)   # GA_ROOTOWNER
        $name = New-Object System.Text.StringBuilder 256
        [void][RipDisc.TerminalWindow]::GetClassName($owner, $name, 256)
        return $name.ToString() -eq 'CASCADIA_HOSTING_WINDOW_CLASS'
    } catch {
        return $false
    }
}
$script:InWindowsTerminal = Test-WindowsTerminal

# ========== FIRST-RUN CHECK ==========
if (-not (Test-Path $configFilePath)) {
    Write-Host "" -ForegroundColor Yellow
    Write-Host "  No ripdisc-config.json found. Run setup.ps1 for guided setup," -ForegroundColor Yellow
    Write-Host "  or RipDisc will auto-detect tool paths." -ForegroundColor Yellow
    Write-Host "" -ForegroundColor Yellow
}

# ========== OPTICAL DRIVES FROM WINDOWS (fast, safe mid-rip) ==========
# Optical drives and whether each holds a disc, shaped like Win32_CDROMDrive rows (Drive,
# MediaLoaded, VolumeName) so callers and test seams need not change. Win32_CDROMDrive
# itself asks every drive's hardware and waits behind a drive MakeMKV is ripping:
# 2026-11-29, with D: mid-rip it took 13-25 s, so every 5 s bounded call timed out and the
# run said "no other drive holds a DVD or Blu-ray" with a DVD sitting in G:. Win32_LogicalDisk
# (DriveType 5 = optical) answered in ~0.3 s then - but not always: 2026-12-01, with MakeMKV
# retrying unreadable sectors on D:, Win32_LogicalDisk timed out (5 s, "A general error
# occurred") three times running and the run again said "no other drive holds a DVD or
# Blu-ray" with Extras Disc 2 in G:. Any query covering every drive waits behind the one
# being read. So each optical drive is asked on its own, all at once, with a time limit:
# G: answered in 0.15 s while D: was stuck. A drive that does not answer in time is being
# read, so it counts as holding a disc (MediaLoaded = $true, no name, Unanswered = $true).
# The letters come from DriveInfo.GetDrives(), which never touches a disc (~0.1 s).
# Throws when the drives cannot be listed at all; callers catch. -Roots / -Probe are seams.
function Get-OpticalDriveMedia {
    param([int]$TimeoutSec = 4, [string[]]$Roots = $null, [scriptblock]$Probe = $null)
    if ($null -eq $Roots) {
        $Roots = @([System.IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'CDRom' } | ForEach-Object { $_.Name })
    }
    $Roots = @($Roots | Where-Object { $_ })
    if ($Roots.Count -eq 0) { return @() }
    if ($null -eq $Probe) {
        if (-not ('RipDiscDriveProbe' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Threading.Tasks;
public static class RipDiscDriveProbe {
    // "1|label" = disc, "0|" = no disc, "?|" = did not answer within timeoutMs
    public static string[] Probe(string[] roots, int timeoutMs) {
        var tasks = new Task<string>[roots.Length];
        for (int i = 0; i < roots.Length; i++) {
            string root = roots[i];
            tasks[i] = Task.Run(() => {
                var d = new DriveInfo(root);
                if (!d.IsReady) return "0|";
                string label = "";
                try { label = d.VolumeLabel; } catch { }
                return "1|" + label;
            });
        }
        try { Task.WaitAll(tasks, timeoutMs); } catch { }
        var result = new string[roots.Length];
        for (int i = 0; i < roots.Length; i++) {
            result[i] = tasks[i].Status == TaskStatus.RanToCompletion ? tasks[i].Result : "?|";
        }
        return result;
    }
}
'@
        }
        $Probe = { param($r, $ms) [RipDiscDriveProbe]::Probe([string[]]$r, $ms) }
    }
    $answers = @(& $Probe $Roots ($TimeoutSec * 1000))
    return @(for ($i = 0; $i -lt $Roots.Count; $i++) {
        $a = "$($answers[$i])"
        $state = if ($a.Length -gt 0) { $a.Substring(0, 1) } else { '?' }
        [pscustomobject]@{
            Drive       = "$($Roots[$i])".TrimEnd('\').ToUpper()
            MediaLoaded = ($state -ne '0')
            VolumeName  = $(if ($a.Length -gt 2) { $a.Substring(2) } else { "" })
            Unanswered  = ($state -eq '?')
        }
    })
}

# ========== ANYTHING TO RIP? (before the first question) ==========
# 2026-11-27: two runs asked for the output drive and library, then stopped: once D: was
# empty, once D: was busy with another rip and no other drive held a disc. This answers
# "is there a disc in a drive that is not already being ripped?" from Windows alone, in
# well under a second, before anything is asked. It counts, it never reads a disc:
#   Loaded = drives Windows says hold a disc
#   Busy   = rips running: makemkvcon "mkv" processes (their drive letter is not known here,
#            only how many) plus drives cyanrip is ripping or a rip-audio.ps1 window claimed
#   Free   = Loaded - Busy (never below 0)
# Known = $false when Windows could not be asked; callers then carry on as before.
# -Drives (objects with Drive, MediaLoaded), -MkvRipCount, -AudioBusyLetters are test seams.
function Get-FreeDiscSummary {
    param(
        [object[]]$Drives = $null,
        [object]$MkvRipCount = $null,
        [string[]]$AudioBusyLetters = $null,
        [string]$ClaimDir = (Join-Path $env:LOCALAPPDATA 'RipTools\drive-claims')
    )
    $result = [pscustomobject]@{ Known = $false; Loaded = 0; Busy = 0; Free = 0; LoadedLetters = @() }
    if ($null -eq $Drives) {
        try { $Drives = @(Get-OpticalDriveMedia) } catch { return $result }
    }
    $Drives = @($Drives | Where-Object { $_ -and "$($_.Drive)" -match '^[A-Za-z]:$' })
    if ($Drives.Count -eq 0) { return $result }
    $loaded = @($Drives | Where-Object { $_.MediaLoaded } | ForEach-Object { "$($_.Drive)".ToUpper() } | Sort-Object -Unique)

    if ($null -eq $MkvRipCount) {
        $MkvRipCount = 0
        try {
            $MkvRipCount = @(Get-CimInstance Win32_Process -Filter "Name = 'makemkvcon64.exe' OR Name = 'makemkvcon.exe'" -ErrorAction Stop -OperationTimeoutSec 5 |
                Where-Object { "$($_.CommandLine)" -match '\smkv\s' }).Count
        } catch { }
    }
    if ($null -eq $AudioBusyLetters) {
        $AudioBusyLetters = @()
        try {
            foreach ($p in @(Get-CimInstance Win32_Process -Filter "Name = 'cyanrip.exe'" -ErrorAction Stop -OperationTimeoutSec 5)) {
                if ("$($p.CommandLine)" -cmatch '(?:^|\s)-d\s+"?([A-Za-z]):?') { $AudioBusyLetters += "$($Matches[1].ToUpper()):" }
            }
        } catch { }
        # Claims whose owner process is still alive (rip-audio.ps1 claims a drive when picked)
        if (Test-Path -LiteralPath $ClaimDir) {
            foreach ($f in @(Get-ChildItem -LiteralPath $ClaimDir -Filter '*.claim' -File -ErrorAction SilentlyContinue)) {
                $ownerLine = @(Get-Content -LiteralPath $f.FullName -ErrorAction SilentlyContinue) | Where-Object { $_ -match '^Pid=(\d+)$' } | Select-Object -First 1
                if ($ownerLine -and $ownerLine -match '^Pid=(\d+)$' -and (Get-Process -Id ([int]$Matches[1]) -ErrorAction SilentlyContinue) -and $f.BaseName -match '^[A-Za-z]$') {
                    $AudioBusyLetters += "$($f.BaseName.ToUpper()):"
                }
            }
        }
    }
    # Only audio rips on drives that hold a disc count (a stale letter must not hide a free disc)
    $audioBusy = @($AudioBusyLetters | ForEach-Object { "$_".ToUpper() } | Sort-Object -Unique | Where-Object { $loaded -contains $_ })

    $result.Known = $true
    $result.Loaded = $loaded.Count
    $result.LoadedLetters = $loaded
    $result.Busy = [int]$MkvRipCount + $audioBusy.Count
    $result.Free = [Math]::Max(0, $result.Loaded - $result.Busy)
    return $result
}

# Message for Get-FreeDiscSummary when nothing can be ripped, or "" when something can
# (or Windows could not be asked).
function Get-NothingToRipMessage {
    param($Summary)
    if (-not $Summary -or -not $Summary.Known -or $Summary.Free -gt 0) { return "" }
    if ($Summary.Loaded -eq 0) { return "No disc in any drive - nothing to rip." }
    $n = $Summary.Busy
    return "Every disc in a drive ($($Summary.LoadedLetters -join ', ')) is already being ripped ($n rip$(if ($n -ne 1) { 's' }) running) - nothing new to rip."
}

# ========== VALIDATION ==========
if (-not $script:Config_MakeMkvPath) {
    Write-Host "`nERROR: MakeMKV (makemkvcon64.exe) not found." -ForegroundColor Red
    Write-Host "  Install MakeMKV: https://www.makemkv.com/download/" -ForegroundColor Yellow
    Write-Host "  Or run: .\setup.ps1" -ForegroundColor Yellow
    Write-Host "  Or set path in ripdisc-config.json" -ForegroundColor Yellow
    exit 1
}

if (-not $script:Config_HandBrakePath) {
    Write-Host "`nERROR: HandBrakeCLI not found." -ForegroundColor Red
    Write-Host "  Install HandBrakeCLI: https://handbrake.fr/downloads2.php" -ForegroundColor Yellow
    Write-Host "  Or run: .\setup.ps1" -ForegroundColor Yellow
    Write-Host "  Or set path in ripdisc-config.json" -ForegroundColor Yellow
    exit 1
}

# ========== EXTRAS NAMES AND BLU-RAY SUBTITLES ==========

# Next free extras name in $ExtrasDir: "<Film>-Extra01.mp4", "<Film>-Extra02.mp4"...
# Numbering carries on after the highest "<Film>-Extra##" already there (any extension), so
# a Disc 2 never reuses Disc 1's numbers and nothing is ever overwritten.
function Get-NextExtraFileName {
    param([Parameter(Mandatory)][string]$ExtrasDir, [Parameter(Mandatory)][string]$FilmName,
          [Parameter(Mandatory)][string]$Extension, [string[]]$AlsoTaken = @())
    $pattern = '^' + [regex]::Escape($FilmName) + '-Extra(\d+)(?:\.|$)'
    $existing = @()
    if (Test-Path -LiteralPath $ExtrasDir) {
        $existing = @(Get-ChildItem -LiteralPath $ExtrasDir -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    }
    $highest = 0
    foreach ($name in @($existing) + @($AlsoTaken)) {
        $m = [regex]::Match([string]$name, $pattern, 'IgnoreCase')
        if ($m.Success -and [int]$m.Groups[1].Value -gt $highest) { $highest = [int]$m.Groups[1].Value }
    }
    $n = $highest + 1
    while ($true) {
        $name = '{0}-Extra{1:D2}{2}' -f $FilmName, $n, $Extension
        if (-not (Test-Path -LiteralPath (Join-Path $ExtrasDir $name)) -and $AlsoTaken -notcontains $name) { return $name }
        $n++
    }
}

# Subtitle tracks of a Blu-ray feature worth keeping beside the MP4. MP4 cannot hold Blu-ray
# picture subtitles (PGS), so without this they are lost when the MKV is deleted. Keeps
# English and untagged tracks, and every forced track; with no English at all, keeps them all.
# $Streams: objects with Index, Codec, Language, Forced (from Get-MkvSubtitleStreams).
function Select-SubtitleStreamsToKeep {
    param([object[]]$Streams)
    $pgs = @($Streams | Where-Object { $_ -and $_.Codec -eq 'hdmv_pgs_subtitle' })
    if ($pgs.Count -eq 0) { return @() }
    $english = @($pgs | Where-Object { $_.Forced -or (-not $_.Language) -or $_.Language -in @('eng', 'en', 'und') })
    if (@($english | Where-Object { $_.Language -in @('eng', 'en') }).Count -eq 0) { return $pgs }
    return $english
}

# Jellyfin-style sidecar names for kept tracks: "<video base>.eng.sup", "<video base>.eng.forced.sup";
# a second track with the same language and flag gets ".2", ".3"... Names in $Taken are avoided.
function Get-SubtitleSidecarNames {
    param([Parameter(Mandatory)][string]$VideoBaseName, [object[]]$Streams, [string[]]$Taken = @())
    $used = New-Object System.Collections.Generic.HashSet[string] ([StringComparer]::OrdinalIgnoreCase)
    foreach ($t in $Taken) { [void]$used.Add($t) }
    $result = @()
    foreach ($s in $Streams) {
        $lang = if ($s.Language) { $s.Language.ToLowerInvariant() } else { 'und' }
        $stem = "$VideoBaseName.$lang" + $(if ($s.Forced) { '.forced' } else { '' })
        $name = "$stem.sup"
        $k = 2
        while ($used.Contains($name)) { $name = "$stem.$k.sup"; $k++ }
        [void]$used.Add($name)
        $result += [pscustomobject]@{ Index = $s.Index; Name = $name; Language = $lang; Forced = [bool]$s.Forced }
    }
    return $result
}

# Subtitle streams in a video file, read with ffprobe (no drive access, the file only).
function Get-MkvSubtitleStreams {
    param([Parameter(Mandatory)][string]$FfprobePath, [Parameter(Mandatory)][string]$Path)
    try {
        $json = & $FfprobePath -v error -select_streams s -show_entries 'stream=index,codec_name:stream_tags=language:stream_disposition=forced' -of json -- $Path 2>$null
        if ($LASTEXITCODE -ne 0 -or -not $json) { return @() }
        $data = ($json -join "`n") | ConvertFrom-Json
    } catch {
        return @()   # ffprobe missing or unreadable output: no tracks, the rip carries on
    }
    return @($data.streams | ForEach-Object {
        [pscustomobject]@{
            Index = [int]$_.index; Codec = [string]$_.codec_name
            Language = $(if ($_.tags -and $_.tags.language) { [string]$_.tags.language } else { '' })
            Forced = [bool]($_.disposition -and $_.disposition.forced -eq 1)
        }
    })
}

# Copies the feature's kept subtitle tracks out of the MKV into .sup files beside the MP4,
# in one pass, never overwriting (ffmpeg -n). Returns the names written (only files that
# exist and are not empty), or an empty list when ffmpeg/ffprobe are missing or it fails.
function Save-BluraySubtitles {
    param([Parameter(Mandatory)][string]$MkvPath, [Parameter(Mandatory)][string]$VideoPath,
          [string]$FfmpegPath, [string]$FfprobePath)
    if (-not $FfmpegPath) { $FfmpegPath = (Get-Command ffmpeg -ErrorAction SilentlyContinue).Source }
    if (-not $FfprobePath) { $FfprobePath = (Get-Command ffprobe -ErrorAction SilentlyContinue).Source }
    if (-not $FfmpegPath -or -not $FfprobePath) { return @() }
    $keep = Select-SubtitleStreamsToKeep -Streams (Get-MkvSubtitleStreams -FfprobePath $FfprobePath -Path $MkvPath)
    if (@($keep).Count -eq 0) { return @() }
    $dir = [System.IO.Path]::GetDirectoryName($VideoPath)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($VideoPath)
    $taken = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    $plan = Get-SubtitleSidecarNames -VideoBaseName $base -Streams $keep -Taken $taken
    $ffArgs = @('-v', 'error', '-n', '-i', $MkvPath)
    foreach ($p in $plan) { $ffArgs += @('-map', "0:$($p.Index)", '-c', 'copy', (Join-Path $dir $p.Name)) }
    & $FfmpegPath @ffArgs 2>&1 | Out-Null
    return @($plan | Where-Object {
        $f = Join-Path $dir $_.Name
        (Test-Path -LiteralPath $f) -and (Get-Item -LiteralPath $f).Length -gt 0
    } | ForEach-Object { $_.Name })
}

# Renames a video's subtitle sidecars ("<old base>.eng.sup") to follow the video's new name.
# Only names in $OnlyFiles are touched; a target that already exists is left alone.
# Returns the new names.
function Rename-SubtitleSidecars {
    param([Parameter(Mandatory)][string]$Dir, [Parameter(Mandatory)][string]$OldBaseName,
          [Parameter(Mandatory)][string]$NewBaseName, [string[]]$OnlyFiles = @())
    $renamed = @()
    $prefix = "$OldBaseName."
    foreach ($f in @(Get-ChildItem -LiteralPath $Dir -File -Filter '*.sup' -ErrorAction SilentlyContinue)) {
        if (-not $f.Name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
        if ($OnlyFiles -notcontains $f.Name) { continue }
        $newName = $NewBaseName + $f.Name.Substring($OldBaseName.Length)
        if (Test-Path -LiteralPath (Join-Path $Dir $newName)) { continue }
        Rename-Item -LiteralPath $f.FullName -NewName $newName -ErrorAction Stop
        $renamed += $newName
    }
    return $renamed
}

# End-screen lines on where to get subtitles for a Blu-ray film: what was saved from the disc,
# then other places to look. OpenSubtitles links go straight to the film when its IMDb id is
# known ("tt0405159"), otherwise to a title search.
function Get-SubtitleHelpLines {
    param([string]$Title, [string]$ImdbId, [string[]]$Saved = @())
    $lines = @()
    if (@($Saved).Count -gt 0) {
        $lines += "Saved from the disc (Jellyfin shows them as subtitle choices):"
        $lines += @($Saved | ForEach-Object { "  $_" })
    } else {
        $lines += "No subtitle tracks were saved from the disc (MP4 cannot hold Blu-ray subtitles)."
    }
    $lines += "Other ways to get subtitles:"
    $lines += "  1. Jellyfin: open the film > ... > Edit subtitles > Search (needs the free Open Subtitles plugin)"
    $digits = if ($ImdbId -match '^tt(\d+)$') { $Matches[1] } else { $null }
    $url = if ($digits) { "https://www.opensubtitles.org/en/search/sublanguageid-eng/imdbid-$digits" }
           else { "https://www.opensubtitles.org/en/search2/sublanguageid-eng/moviename-$([uri]::EscapeDataString($Title))" }
    $lines += "  2. OpenSubtitles: $url"
    $lines += "  3. Subtitle Edit (free) turns a .sup into a text .srt, for players that cannot show picture subtitles"
    return $lines
}
