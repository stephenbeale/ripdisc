# RipDisc

<img src="assets/logo.svg" alt="RipDisc logo" width="128">

PowerShell and C# tools for automated DVD and Blu-ray disc ripping using MakeMKV and HandBrake.

[![Buy Me a Coffee](https://img.shields.io/badge/Buy%20Me%20a%20Coffee-support%20RipDisc-FFDD00?logo=buymeacoffee&logoColor=black)](https://buymeacoffee.com/stephenbeale)

## Get started

You need a Windows 10 or 11 PC with a DVD or Blu-ray drive, and about 10 GB free for a DVD (50 GB for a Blu-ray).

1. **Download RipDisc.** Open the [releases page](https://github.com/stephenbeale/ripdisc/releases), get `RipDiscGui.exe` from the newest version at the top, and double-click it. There is nothing to install. If Windows says "Windows protected your PC", click **More info**, then **Run anyway** (the app is not code-signed yet).
2. **Get the two free programs it uses.** RipDisc shows a box with a button for each, and ticks them off as they are found:
   - **MakeMKV** reads the disc. Install it, then open it once.
   - **HandBrakeCLI** makes the MP4. Press **Install**.
3. **Put a disc in and press Start rip.** The title fills in from the disc. Check it, and pick the drive to save to.

When it is done, the app offers to open the film. The folders and names suit Jellyfin or Plex, whichever you pick.

![The RipDisc Windows app](assets/app.png)

**Something not working?**

| What you see | What to do |
|---|---|
| The box still asks for HandBrakeCLI | Press **Download page**, unzip the *command line* version, and put `HandBrakeCLI.exe` in the same folder as `RipDiscGui.exe` |
| The box still asks for a program you have | Press **I have them already...** and choose where it is |
| A Blu-ray will not rip | Open MakeMKV once by itself. It may ask to start its trial, or for a newer version or key |
| "The drive disconnected" | The drive dropped off USB. Try another cable or port, plugged straight into the PC, then press **Start rip** again. The disc starts from the beginning |
| The drive says "busy" | Another rip is using it. Wait for it, or pick another drive |

Prefer to type commands, or want every feature? See [the PowerShell scripts](#powershell-scripts).

## Video walkthrough

Watch how to use RipDisc:

[![How to use RipDisc - video walkthrough](https://img.youtube.com/vi/n2yGnC5RDSg/hqdefault.jpg)](https://www.youtube.com/watch?v=n2yGnC5RDSg)

▶️ [Watch on YouTube](https://www.youtube.com/watch?v=n2yGnC5RDSg)

## Overview

This repository contains two implementations of the same disc ripping workflow:

1. **PowerShell Script** (`rip-disc.ps1`) - Original implementation
2. **C# Console Application** (`RipDisc/`) - Modern cross-language port
3. **Windows app** (`RipDiscGui.exe`, in `RipDisc/`) - a window over the C# version: tabs, title lookup, a preview of the file names, progress. **Beta**, and the easiest to start with (see [Get started](#get-started))

The PowerShell version is the primary implementation and has the most features. The C# version covers core ripping functionality but is behind on some newer features (see [Feature Parity](#feature-parity) below).

> **Beta:** the Windows app `RipDiscGui.exe` has completed real DVD and Blu-ray rips, but it is new and has fewer features than the PowerShell scripts (no genre folders or resume). It has a dark mode (**Dark** at the top), three quality choices with their usual file sizes, and boxes that close to one line. Its **Music tab** rips audio CDs, and audiobooks or courses on several CDs, with ripaudio's scripts, which are inside the app; Install buttons there fetch cyanrip and FLAC when they are missing. After a disc of extras it offers to name those, and after a TV disc the episodes, with their own names from [TVmaze](https://www.tvmaze.com) (free, no key; data licensed CC BY-SA). In PowerShell: `.\rename-series.ps1 "F:\Series\The World at War" -EpisodeNames`.

## Features

- **Auto-discovery of disc metadata**: title suggestions from TheDiscDB, the disc label, TMDb and IMDb, with years and IMDb ids, plus format and series detection
- **Automated ripping and encoding** using MakeMKV and HandBrake
- **4-step processing workflow** with progress tracking
- **Movie, TV Series, and genre-based support** (Documentary, Tutorial, Fitness, Music, Surf) with different organization strategies
- **Episode naming** for series (`Title-S02-E01.mp4`), with extras told apart from episodes (TheDiscDB disc mapping, then TMDb runtimes, then title length), a confirm/edit step, a rename manifest and a one-command undo
- **Composite mega-file detection** skips all-in-one files during series encoding
- **Multi-disc support** with concurrent ripping capability
- **HandBrake queue mode** for sequential encoding after concurrent rips
- **Blu-ray subtitle handling** (scans for forced/foreign-language subs only, burns them in)
- **Real-time MakeMKV progress** streamed to console during rip
- **Feature file identification** (automatically identifies main feature)
- **Extras folder management** for special features
- **Resume failed rips** from any step with `continue-rip.ps1`
- **HandBrake recovery scripts** generated automatically before encoding
- **Corrupt file detection guidance** — diagnose and recover from interrupted rips
- **Comprehensive error handling** with recovery guidance
- **Session logging** for debugging and recovery, with the log path shown as a clickable link at the end of every run
- **Drive readiness checks** before operations
- **Interactive prompts** for confirmation and conflict resolution
- **Window title management** for tracking concurrent operations
- **Console close button protection** prevents accidental window closure
- **Automatic disc ejection** after successful rip, optional via `-NoEject`
- **Completion fanfare** ([Console]::Beep melody), optional via `-NoSound`
- **eBay sold-price check** — prints a clickable eBay UK sold-listings search URL for the ripped title, optional via `-CheckEbayPrice`
- **Disc type shown per drive** in the drive listing (Audio CD, Blu-ray, DVD-Video, or a size-based guess for a data disc) — a quick check to catch the wrong disc before a rip even starts
- **Insert-to-start** — leave `watch-drives.ps1` running and a rip window opens by itself when a DVD or Blu-ray goes in (see [watch-drives.ps1](#watch-drivesps1-start-a-rip-when-a-disc-is-inserted))

## Auto-Discovery

When `-title` is omitted, the PowerShell script automatically discovers disc metadata:

1. **Reads disc info** via MakeMKV's info mode (disc name, type, title count)
2. **Cleans the disc name** (strips suffixes like `_D1`, `_WS`, replaces underscores, title-cases)
3. **Looks the disc up** in up to four places:
   - **TheDiscDB**: an exact match on this pressing, from the disc's file sizes. No key needed. Mostly Blu-ray coverage. Skip it with `-NoDiscDb`.
   - **The disc label**, cleaned.
   - **TMDb**, searched on the label. Needs a key. Each hit's IMDb id is fetched too.
   - **IMDb's search suggestions**. No key needed. Gives IMDb ids and years. This is an unofficial endpoint, so it may stop working; a failure only removes it from the list.
4. **Shows one numbered list** of suggestions. Each row has the title, the year and, unless it is a normal film, the kind (`[Short]`, `[Video]`, `[TV mini-series]`...). Rows that are not search hits say so (`- disc label`, `- exact disc match`). A second line gives a short description (the plot from TMDb, the cast from IMDb) and a link to check it. Rows with no id link to an IMDb title search. The same title found in several places shows once:
   ```
   [2] Slow Dance (2014) [Short] tt3453042 - IMDb
       with Belinda Rodrigues, Darius G Rodrigues | https://www.imdb.com/title/tt3453042/
   ```
   Enter takes `[1]`, a number picks that row, `R` searches again with your own text, `M` lets you type a title, `A` aborts. IMDb's list is short and ranked by popularity, so a less-known film can be missing until you add the year or a word: `R`, then `slow dance 2014`.
5. **Auto-populates** `-title`, `-Bluray`, `-Series`, `-Season`, and `-Disc` from the pick. Picking a `[TV]` row turns on `-Series`; TheDiscDB's season wins over the label's.
6. **Prompts for confirmation** — accept, edit, or abort

The plain disc label is never merged with a search hit of the same name. A label `Slow Dance` on a surf film is not IMDb's 2005 TV series *Slow Dance*. The label stays its own row with no year, and each search hit gets its own row.

If the drive holds an **audio CD**, ripdisc stops before any of this. It prints the ripaudio command, and offers to start `rip-audio.ps1` or to rip a video disc from another drive instead. With other discs in the drives, the pick list also has `[D] Use a different drive`, which restarts `rip-disc.ps1` on that drive with the same options.

If `-title` is provided, discovery is skipped. The disc label from the drive listing is still compared with the title at no cost. If they differ, a `NOTE: the disc label reads "..."` line is shown and logged. Nothing is prompted.

### What Gets Auto-Detected

| Parameter | Auto-detected? | Source |
|-----------|---------------|--------|
| `-title` | Yes | Pick list: TheDiscDB, cleaned disc name, TMDb, IMDb; or typed |
| `-Bluray` | Yes | MakeMKV disc type (`Blu-ray disc`) |
| `-Series` | Yes | Picking a `[TV]` row (TheDiscDB, TMDb or IMDb) |
| `-Season` | Partial | TheDiscDB episode season, else regex from disc name (e.g. `S01`, `Season 1`) |
| `-Disc` | Partial | Regex from disc name (e.g. `D2`, `Disc 2`) |
| Genre flags | No | Always manual (`-Documentary`, `-Music`, etc.) |
| `-Extras` | No | Always manual |
| `-StartEpisode` | No | Always manual |

### TMDb API Key Setup

To enable TMDb searching, either:
- Run `setup.ps1` and enter your key when prompted (saved to `ripdisc-config.json`)
- Or set the `TMDB_API_KEY` environment variable:

```powershell
[Environment]::SetEnvironmentVariable("TMDB_API_KEY", "your_api_key_here", "User")
```

Get a free API key at [themoviedb.org/settings/api](https://www.themoviedb.org/settings/api).

Without a TMDb key, the script still works: TheDiscDB, the disc label and IMDb still give suggestions, and you can always type a title.

## PowerShell scripts

Prefer to watch? See the [video walkthrough](https://www.youtube.com/watch?v=n2yGnC5RDSg).

1. **Download.** Click the green **Code** button at the top of this page, then **Download ZIP**. Right-click the ZIP, choose **Extract All**, and pick a folder such as `C:\RipDisc`.
2. **Double-click `Start.bat`.** It finds or helps you install MakeMKV and HandBrakeCLI, and asks for your drives. You only do this once. Pressing Enter takes the suggested answer.
3. **Rip a disc.** Open the folder, right-click an empty space, choose **Open in Terminal**, and type:

```powershell
.\rip-disc.ps1
```

It suggests titles for the disc in the drive and asks before it starts. To give the title yourself:

```powershell
.\rip-disc.ps1 -title "The Matrix"
```

### Already familiar with PowerShell?

Run `.\setup.ps1` directly instead of the bat file. Or skip setup entirely — the scripts auto-detect tool locations and fall back to sensible defaults.

### Troubleshooting: "... is not digitally signed. You cannot run this script ..."

Files downloaded from GitHub as a ZIP get tagged by Windows as "from the internet," and PowerShell refuses to run them like that under the common `RemoteSigned` policy. `Start.bat` and `setup.ps1` both clear this automatically, so following the steps above you shouldn't see it — but if you skipped setup entirely and ran `.\rip-disc.ps1` straight away, fix it once with:

```powershell
Get-ChildItem -Recurse -Include *.ps1,*.psm1 | Unblock-File
```

Or, to run a single command without unblocking anything:

```powershell
powershell -ExecutionPolicy Bypass -File .\rip-disc.ps1 -title "The Matrix"
```

### C# Version

```bash
cd RipDisc\RipDisc.Cli\bin\Release\net8.0-windows
.\RipDisc.exe -title "The Matrix"
```

## Requirements

- **Windows 10/11**
- **[MakeMKV](https://www.makemkv.com/download/)** — reads DVD and Blu-ray discs (setup will help you install it)
- **[HandBrakeCLI](https://handbrake.fr/downloads2.php)** — encodes video files (setup will help you install it)
- **PowerShell 5.1+** (included with Windows 10/11)
- **.NET 8.0+** (only needed for the C# version)

## Configuration

All paths and defaults are stored in `ripdisc-config.json` (created by `setup.ps1`). You can also create it manually from the sample:

```powershell
Copy-Item ripdisc-config.sample.json ripdisc-config.json
```

If no config file exists, the scripts auto-detect tool locations by searching the PATH, Windows registry, and common install directories.

### Media server libraries

`setup.ps1` (step 5) lists the folders on the output drive and ticks the ones that look like media server (Jellyfin/Plex) libraries: they hold video files, loose or in title folders, or have a library-like name (DVDs, Documentaries, Series, Music ...). Press Enter to accept, or type the numbers you want. The names are saved as `libraryFolders`.

When `rip-disc.ps1` is run without `-OutputDrive`, it asks for the drive and then for the library:

```
Which library on F:?
  [1] Movies - F:\DVDs or F:\Bluray, by disc type  (default)
  [2] F:\Basketball
  [3] F:\Documentaries
  [4] F:\Series  (TV series - S##-E## episode naming)
  [N] New folder
  [A] Abort
```

Enter keeps the standard movie folder. Documentaries, Tutorials, Fitness, Music and Surf act like the matching switch (`-Documentary` etc.). Series turns on `-Series`. Any other folder is used like `-Genre <folder>`. The prompt is skipped when a type switch was given. Without `libraryFolders` it scans the drive on every run: the folders that look like libraries are listed, and `[O]` shows the rest.

### Movie folder naming

`setup.ps1` (step 7) asks how movie and genre-film folders are named. The choice is saved as `movieFolderNaming` in `ripdisc-config.json`:

| Choice | `movieFolderNaming` | Folder |
|--------|---------------------|--------|
| 1. Title (default) | `title` | `E:\Surf\Slow Dance\` |
| 2. Title (Year) | `title-year` | `E:\Surf\Slow Dance (2014)\` (helps Jellyfin/Plex match films) |

The same step asks which media server the library is for, saved as `libraryStyle`. It changes only how a film's own files are named; series naming is the same in both:

| Choice | `libraryStyle` | Film | Blu-ray version | Film on two discs | Extras folder |
|---|---|---|---|---|---|
| 1. Jellyfin (default) | `jellyfin` | `Film (1970)-Feature.mp4` | `Film (1970)-Feature-BluRay.mp4` | `-Part 1`, `-Part 2` | `extras\` |
| 2. Plex | `plex` | `Film (1970).mp4` | `Film (1970) - BluRay.mp4` | ` - pt1`, ` - pt2` | `Other\` |

Plex does not recognise an `extras` folder or a `-Feature` suffix; Jellyfin also reads `Other\`, so the Plex style works in both. Files already ripped are not renamed when the style changes.

The year is decided in this order:
1. `-Year 2014` on the command line is always used, even with style 1.
2. An existing `Slow Dance` or `Slow Dance (2014)` folder is reused when there is exactly one. A Disc 2 or extras run therefore lands beside Disc 1.
3. With style 2: the year of the title you picked during auto-discovery. Otherwise a prompt lists TMDb/IMDb matches with years, descriptions and links. Pick a row, type a year, `R` to search again, or press Enter for no year. Only matches whose title is like yours are listed; when none are, the prompt is skipped and the folder has no year (a search for "Duxford the Second World War Years" used to offer six unrelated war films). The shared words must come in the same order, so "The Story of Concorde" does not match "Concorde: The Untold Story". `N` turns the prompt off for good (`askFolderYear: false`; `setup.ps1` step 7 turns it back on). Years found without asking are still used.

File names follow the folder (`Slow Dance (2014)-title_t00.mp4`). Series folders never get a year. The retry command for a failed run carries `-Year`, so `continue-rip.ps1` rebuilds the same path.

## Usage

Both versions use the same command-line parameters:

```
-title <string>         (Optional) Title of the movie or series (auto-discovered if omitted)
-series                 Flag for TV series
-season <int>           Season number (default: 0)
-disc <int>             Disc number (default: 1)
-drive <string>         Drive letter (default: D:)
-driveIndex <int>       Drive index for MakeMKV (default: -1)
-outputDrive <string>   Output drive letter. If omitted you are asked, with the config's
                        defaultOutputDrive (E: unless changed) on Enter
-extras                 Flag for extras-only disc
-queue                  Queue encoding instead of running immediately
-bluray                 Blu-ray mode (outputs to Bluray folder, forced subtitle scan)
-documentary            Documentary mode (outputs to Documentaries folder); with an explicit -disc N,
                        names the main file <Title>-Part N in the title folder
-filmPart               The film itself is split across discs (Dances with Wolves, Gettysburg):
                        this -disc N is Part N of the film, named <Title>-Part N beside Disc 1;
                        Part 2+ renames Disc 1's <Title>-Feature to <Title>-Part 1. Without it,
                        a Disc 2+ holding a title of 45 min or more asks [P] Part / Enter extras
-tutorial               Tutorial mode (outputs to Tutorials folder)
-fitness                Fitness mode (outputs to Fitness folder)
-music                  Music mode (outputs to Music folder)
-surf                   Surf mode (outputs to Surf folder)
-genre <string>         Any other genre folder: -genre Basketball outputs to Basketball\<Title>.
                        An unknown switch such as -Basketball asks whether to use it as
                        this; answering N rips into the standard DVDs/Bluray folder
-ripAudio               Audio CD: skip every question and hand a free audio CD drive straight
                        to rip-audio.ps1 (the ripaudio checkout beside this one), as [R] at
                        the music library offer does. -drive picks the drive; -outputDrive is
                        passed on (PowerShell version only)
-year <YYYY>            Year in the movie / genre-film folder name: "Slow Dance (2014)"
                        (see Movie folder naming; series folders are unchanged)
-startEpisode <int>     Starting episode number for series (default: 1). For plain -series
                        Disc 2+, you are asked at the start of the run if this is omitted
-noSound                Skip the completion fanfare (Console.Beep melody)
-noDiscDb               Skip the TheDiscDB lookup for plain -series episode/extra naming
-noEject                Skip ejecting the disc after the MakeMKV rip (rip-disc.ps1 only —
                        continue-rip.ps1 accepts it for command-line compatibility but
                        ignores it, since it never runs the rip/eject step)
-checkEbayPrice         Print a clickable eBay UK sold-listings search URL for the title in
                        the FILE SUMMARY (Buy It Now, Very Good+ condition, UK only, sold
                        listings) — a convenience for checking what the physical disc might
                        be worth, not part of the rip itself
```

### Multi-disc documentary (`-documentary -disc N`, no `-series`)

For a documentary that is one long piece spread over several discs, pass `-documentary` with an
explicit `-disc N`. Each disc's main (largest) file is named `<Title>-Part N` and stays in the title
folder (`Documentaries\<Title>\`), not in a `DiscN` folder or `extras`; any other titles on the disc go
to `extras`. `-disc` is the part number, so rip them in any order.

```powershell
.\rip-disc.ps1 -title "Metal A Headbangers Journey" -documentary -disc 1   # Metal A Headbangers Journey-Part 1.mp4
.\rip-disc.ps1 -title "Metal A Headbangers Journey" -documentary -disc 2   # Metal A Headbangers Journey-Part 2.mp4
```

Without an explicit `-disc`, `-documentary` is unchanged (`<Title>-Feature`). `-documentary -series` and
`-extras` are also unchanged. Keep `-title` identical on every disc. The C# `RipDisc.exe` has no
`-documentary` support yet, so this is PowerShell only.

### Film split across discs (`-disc 2 -filmPart`)

Some long films come on two discs, with the film itself running on into Disc 2 (Dances with Wolves,
Gettysburg, 1900). Rip Disc 1 as usual, then Disc 2 as a part:

```powershell
.\rip-disc.ps1 -title "Gettysburg" -disc 1               # Gettysburg-Feature.mp4
.\rip-disc.ps1 -title "Gettysburg" -disc 2 -filmPart     # Gettysburg-Part 2.mp4, and Disc 1's file becomes Gettysburg-Part 1.mp4
```

Both parts stay in the film's folder, so Jellyfin shows one film and plays Part 2 after Part 1.
Disc 1's `-Feature` is renamed to `-Part 1` at the end of Disc 2's rip (an existing `-Part 1` is
never overwritten). Without `-filmPart`, a Disc 2 or later that holds a title of 45 minutes or
more asks first:

```
Disc 2 holds a 2:27:28 title - as long as a film. Is it Part 2 of the film itself?
  [P]     Yes - Part 2 of the film ...
  [Enter] No - a special-features disc (extras)
  [A]     Abort (nothing ripped)
```

Enter keeps the old behaviour (special features). Ripping Disc 1 with `-disc 1 -filmPart` names it
`-Part 1` straight away. The C# `RipDisc.exe` has no `-filmPart`.

### Documentary / genre series (multi-disc box sets)

Combine `-series` with a genre flag (`-documentary`, `-tutorial`, `-fitness`, `-music`, `-surf`) for a
multi-disc box set that still belongs under the genre folder rather than `Series\` - for example, a
7-episode documentary spread across 5 discs, where every disc reports the same or a near-identical
disc label so there's no way to tell discs apart automatically. You supply `-disc N` yourself each
time (the same as any other multi-disc rip); the script numbers episodes sequentially and moves them
into a single flat folder, no matter how many episodes end up on each individual disc.

Episode numbering carries across sessions automatically: `-startEpisode` is optional. If you omit it,
the script scans the destination folder for the highest existing `-E##` (or `S##E##`) file and
continues from there - rip disc 1 today, disc 4 next week, and the numbering picks up correctly
without you having to remember or compute where it left off. Pass `-startEpisode` explicitly only if
you need to override that (e.g. re-ripping a disc out of order).

```powershell
# Disc 1 of a 5-disc documentary box set - lands as episodes 1-2
.\rip-disc.ps1 -title "Martin Scorsese Presents the Blues" -documentary -series -disc 1

# Disc 2, ripped in a later session - continues automatically at episode 3
.\rip-disc.ps1 -title "Martin Scorsese Presents the Blues" -documentary -series -disc 2
```

Keep `-title` **identical for every disc in the set**. Continuation works by scanning the
shared destination folder for the highest existing episode number, so a title that varies
per disc sends each one to its own folder and numbering restarts at 1 every time.

#### Episode names

Episodes are titled automatically from the disc's own volume label, normalised to title
case with underscores replaced by spaces - so a disc labelled `WARMING_BY_THE_DEVILS_FIRE`
produces:

```
Martin Scorsese Presents the Blues - S01E04 - Warming By The Devils Fire.mp4
```

This only applies when a disc holds exactly one episode; one label cannot name several
files. Use `-episodeNames` to set them explicitly - it always overrides the disc label, and
is the only option when a disc yields multiple episodes:

```powershell
# Two episodes on one disc, named explicitly
.\rip-disc.ps1 -title "The Blues" -documentary -series -disc 3 `
    -episodeNames "The Road to Memphis", "Warming by the Devil's Fire"
```

Names are matched to files in the order MakeMKV emits them. Any episode without a name
falls back to plain `<title>-E##.mp4` numbering, as does a disc whose label is missing or
generic (`DVD_VIDEO`, `UNTITLED`, and similar).

Two cases where no label is available, so `-episodeNames` is required:

- **`-driveIndex` was used** - the MakeMKV drive list is skipped entirely on that path, and
  with no drive letter there is nothing to ask Windows about either.
- **`continue-rip.ps1`** - it resumes after the disc is done and never reads it.

MakeMKV also leaves the label blank for some drives (reproducibly so on USB DVD units); the
script falls back to querying Windows for the same drive letter before giving up.

### Examples

**Rip a disc with auto-discovery (no title needed):**
```powershell
.\rip-disc.ps1
```

**Rip a movie:**
```powershell
.\rip-disc.ps1 -title "The Matrix"
```

**Rip special features (disc 2):**
```powershell
.\rip-disc.ps1 -title "The Matrix" -disc 2
```

**Rip an audio CD with ripaudio (no questions):**
```powershell
.\rip-disc.ps1 -RipAudio -OutputDrive F
# same as: cd ..\ripaudio; .\rip-audio.ps1 -Drive D -OutputDrive F
# without -Drive, a free drive holding an audio CD is picked (never one being ripped)
```

**Rip a TV series:**
```powershell
.\rip-disc.ps1 -title "Breaking Bad" -series -season 1 -disc 1
```

**Rip a TV series disc 2 (continuing episode numbers):**
```powershell
.\rip-disc.ps1 -title "Breaking Bad" -series -season 1 -disc 2 -startEpisode 5
# or leave -startEpisode off: you're asked before the rip starts, with the next number
# after Disc1's episodes pre-filled (press Enter to accept)
```

### TV series episode naming (`-series`)

At the end of a plain `-series` rip (Step 3), the files in the disc's `DiscN` folder are renamed:

| Before | After |
|--------|-------|
| `title_t00.mp4` | `Silicon Valley-S02-E01.mp4` |
| `title_t01.mkv` | `Silicon Valley-S02-E02.mkv` (extension is never changed) |
| `title_t02.mp4` (a 5-minute featurette) | `..\..\Season 0\Silicon Valley-S02-D1-Extra01.mp4` |

- **No disc number in episode names** - episodes stay in `Season N\DiscN\`, which already says which disc they came from.
- **Extras go in `<Series>\Season 0\`** - one folder at series level, alongside the `Season N` folders,
  shared by every disc of every season. Jellyfin did not pick up the earlier `DiscN\extras\` layout and
  reads a series-level `Season 0` folder as Season 00 (so the name was changed from `Season 0` on 2026-10-06). Because the folder is shared and extras are
  numbered per disc, an extra's name carries its season and disc (`-S02-D1-Extra01`), so two discs'
  `Extra01` never collide. The folder is only created when there are extras. Extras a pre-2026-10-05 run
  left in `DiscN\extras\`, or in `<Series>\Specials\` (the earlier name of `Season 0`, 2026-10-05 runs), still keep their numbers and can still be undone. Existing `Specials` folders are not moved automatically; rename them to `Season 0` by hand if you want them in one place.
- **No `-season`** - the tag falls back to `S01` (`Fargo-S01-E01.mp4`); the folder layout is unchanged (no Season folder).
- **Numbering** starts at `-startEpisode` (default 1) and runs in MakeMKV title order. It does not
  continue across discs on its own: for Disc 2+ without `-startEpisode` you are asked for the starting
  number before the rip begins, with the next number after the earlier discs' episodes pre-filled.
  Disc 1, or an explicit `-startEpisode`, never prompts. A failed run's suggested `continue-rip.ps1`
  command carries the answer, so a resumed rip doesn't ask again.
- **TheDiscDB first** - before the rip, while the disc is still in the drive, the script reads the
  disc's file listing and computes its [TheDiscDB](https://thediscdb.com) content hash (the same
  size-based MD5 TheDiscDB uses: `BDMV\STREAM\*.m2ts` on Blu-ray, `VIDEO_TS\*` on DVD - no file
  contents are read). If TheDiscDB knows the disc, its title-by-title mapping decides which file is
  which episode (published episode numbers, e.g. `E08` on a Disc 2) and which are extras, and the
  confirmation table shows `TheDiscDB` in its Source column. Files are lined up with TheDiscDB's
  titles by duration *in MakeMKV order*, so a different MakeMKV minimum-length setting (which shifts
  the `_tNN` numbers) or the skipped play-all title doesn't throw it off. No API key is needed.
  Extras TheDiscDB names keep that name after the number:
  `30 Rock-S01-D2-Extra01-The C Word Deleted Scene.mp4`.
  No match, offline, or any error: one line is shown and logged, and naming falls back to TMDb and
  the median heuristic below - the lookup never stops a rip (8-second timeout). Turn it off with
  `-noDiscDb`. With `-driveIndex` but no `-drive`, the drive letter isn't known, so it is skipped.
- **Extras vs episodes** - extras get `Extra##` names and no episode number. With a TMDb key, the
  season's published per-episode runtimes are used: each title is compared with the runtime of the
  episode it would become (within 15% or 3 minutes). A title under 60% of that runtime is an extra;
  anything else that doesn't match is kept as an episode but flagged. Without TMDb (no key, no match,
  offline) titles under 60% of the median title length are extras. A "play all" title (about the sum
  of the others) is always an extra. You're warned if numbering would run past the season's last
  episode on TMDb.
- **Confirm before renaming** - the planned names are shown with actual and expected durations
  and where each decision came from (`TheDiscDB`, `TMDb`, `Length`, or `You` after an edit).
  Enter accepts, `n` leaves every file as it is, `e` lets you switch rows between episode and extra.
- **Manifest and undo** - `rename-manifest.csv` (`OriginalName,NewName,Kind,OriginalPath,NewPath,Timestamp`)
  is written in the Disc folder *before* anything is renamed, and `undo-rename.ps1` is copied next to it.
  `NewName` is the path relative to the Disc folder (`..\..\Season 0\<name>` for extras), so undo moves this
  disc's extras back and removes `Season 0` only if that empties it (other discs' extras stay). Renames
  never overwrite an existing file. To undo:

```powershell
& "E:\Series\Silicon Valley\Season 2\Disc1\undo-rename.ps1" -WhatIf   # preview
& "E:\Series\Silicon Valley\Season 2\Disc1\undo-rename.ps1"           # rename back
# or, from the repo:  .\undo-rename.ps1 -ManifestPath "<Disc folder>\rename-manifest.csv"
```

Undo skips (with a warning) files that are missing or whose original name is already taken, and refuses
any manifest row that points anywhere other than the Disc folder, the series-level `Season 0` folder, or
(older manifests) the Disc folder's `extras` subfolder.

- **Non-interactive** - `continue-rip.ps1 -Yes` never stops at the series prompts: on Disc 2+ it takes the
  suggested start episode (TheDiscDB's first episode, else the next after earlier discs, else
  `-startEpisode`/1, flagged as a guess), and it shows the confirmation table and accepts it as planned.
  Both automatic choices are written to the log. `rip-disc.ps1` has no equivalent non-interactive flag.
- **Known limitation: `-queue` / C# `-processQueue`** - a queued rip is encoded by the C# queue
  processor, which leaves the files in `Season N\DiscN` with `Title-title_t00.mp4` names. Run
  `rename-series.ps1` on the folder afterwards, or process the queue in the Windows app, which offers to
  name the episodes when it has finished.

Genre series (`-series` with `-documentary` etc.) keeps its own naming, described below.

**Rip a documentary:**
```powershell
.\rip-disc.ps1 -title "Planet Earth" -documentary
```

**Rip a music disc:**
```powershell
.\rip-disc.ps1 -title "Metallica Live" -music
```

**Rip a Blu-ray:**
```powershell
.\rip-disc.ps1 -title "Inception" -bluray
```

**Queue mode for concurrent rips:**
```powershell
.\rip-disc.ps1 -title "The Matrix" -queue                        # Terminal 1
.\rip-disc.ps1 -title "The Matrix" -disc 2 -queue -driveIndex 1  # Terminal 2
RipDisc -processQueue                                             # After all rips
```

**Use specific drive index:**
```powershell
.\rip-disc.ps1 -title "The Matrix" -driveIndex 1 -outputDrive F:
```

**Rip quietly overnight, leave the disc in the drive:**
```powershell
.\rip-disc.ps1 -title "The Matrix" -noSound -noEject
```

**Check what the physical disc might be worth after ripping:**
```powershell
.\rip-disc.ps1 -title "Inception" -bluray -checkEbayPrice
# FILE SUMMARY includes a clickable eBay UK sold-listings search URL
# (Buy It Now, Very Good+ condition, sold listings only)
```

## Directory Structure

### Movies

```
E:\DVDs\MovieName\
├── MovieName-Feature.mp4
└── extras\
    ├── MovieName-Extra01.mp4
    └── MovieName-Extra02.mp4
```

Extras are numbered in disc order. A Disc 2 or an `-Extras` disc carries on after the numbers already in `extras\`, so nothing is ever overwritten. Rename them to what they are (`Deleted Scenes.mp4`) whenever you like: Jellyfin shows the file name.

**Blu-ray subtitles.** An MP4 cannot hold a Blu-ray's picture subtitles, so HandBrake keeps only the forced ones (burned in). Before the MKVs are deleted, the film's English and forced subtitle tracks are copied out with `ffmpeg` into files beside it, named so Jellyfin offers them as subtitle choices:

```
E:\Bluray\MovieName (2004)\
├── MovieName (2004)-Feature-BluRay.mp4
├── MovieName (2004)-Feature-BluRay.eng.sup
└── MovieName (2004)-Feature-BluRay.eng.forced.sup
```

With no English track, every track is kept. Without `ffmpeg` (`choco install ffmpeg`) nothing is saved. The end screen lists what was saved and other places to get subtitles: Jellyfin's subtitle search (Open Subtitles plugin), an OpenSubtitles link for the film, and Subtitle Edit to turn a `.sup` into a text `.srt`.

With `movieFolderNaming: title-year` (or `-Year`) the folder and file names carry the year: `E:\DVDs\MovieName (1999)\MovieName (1999)-Feature.mp4`.

### TV Series (with season)

```
E:\Series\SeriesName\
├── Season 0\
│   └── SeriesName-S02-D1-Extra01-Making Of.mp4
└── Season 2\
    ├── Disc1\
    │   ├── SeriesName-S02-E01.mp4
    │   ├── SeriesName-S02-E02.mp4
    │   ├── rename-manifest.csv
    │   └── undo-rename.ps1
    └── Disc2\
        ├── SeriesName-S02-E03.mp4
        └── ...
```

### TV Series (no season)

```
E:\Series\SeriesName\
└── Disc1\
    ├── SeriesName-S01-E01.mp4
    ├── SeriesName-S01-E02.mp4
    └── ...
```

### Documentaries

```
E:\Documentaries\DocName\
├── DocName-Feature.mp4
└── extras\
    └── DocName-bonus.mp4
```

### Documentary / genre series (multi-disc box set, `-documentary -series`)

```
E:\Documentaries\Martin Scorsese Presents the Blues\
├── Martin Scorsese Presents the Blues-E01.mp4    (Disc 1)
├── Martin Scorsese Presents the Blues-E02.mp4    (Disc 1)
├── Martin Scorsese Presents the Blues-E03.mp4    (Disc 2)
├── Martin Scorsese Presents the Blues-E04.mp4    (Disc 3)
└── ...
```

No per-disc subfolders survive - each disc's episodes are numbered and moved into the shared title
folder, and the empty per-disc folder is removed. This is the same layout `-tutorial -series`,
`-fitness -series`, `-music -series` and `-surf -series` produce, just rooted at their own genre
folder (`Tutorials\`, `Fitness\`, `Music\`, `Surf\`). Add `-season N` if the box set genuinely has
seasons, and files use `SeriesName-S01E01.mp4` instead.

### Tutorials

```
E:\Tutorials\TutorialName\
├── TutorialName-Feature.mp4
└── extras\
    └── TutorialName-bonus.mp4
```

### Fitness

```
E:\Fitness\WorkoutName\
├── WorkoutName-Feature.mp4
└── extras\
    └── WorkoutName-bonus.mp4
```

### Music

```
E:\Music\ArtistName\
├── ArtistName-Feature.mp4
└── extras\
    └── ArtistName-behind-the-scenes.mp4
```

### Surf

```
E:\Surf\SurfTitle\
├── SurfTitle-Feature.mp4
└── extras\
    └── SurfTitle-bonus.mp4
```

### Any other genre (`-Genre`, or an unknown switch)

`.\rip-disc.ps1 -Drive D -OutputDrive F -Basketball` asks whether `-Basketball` should be a
new folder. Y (or Enter) gives the same layout as Surf, under `F:\Basketball\`; N uses the
standard `DVDs` (or `Bluray`) folder. A near-miss of a real option (`-Documentry`) is
pointed out before the question. `-Genre Basketball` skips the question.

```
F:\Basketball\Larry Bird A Basketball Legend├── Larry Bird A Basketball Legend-Feature.mp4
└── extras```

### Blu-ray

```
F:\Bluray\MovieName\
├── MovieName-Feature-BluRay.mp4
└── extras\
    ├── MovieName-t01.mp4
    └── MovieName-t02.mp4
```

With `-Bluray`, the main feature is named `<Title>-Feature-BluRay.<ext>` so Jellyfin can tell a Blu-ray rip from a DVD of the same film.

## Processing Steps

Both versions execute the same 4-step workflow:

1. **MakeMKV Rip** - Extract disc to MKV files
2. **HandBrake Encoding** - Encode MKV to MP4 with optimized settings
3. **Organize Files** - Rename, prefix, and organize into proper structure
4. **Open Directory** - Open output folder for verification

Each step is tracked, and the system shows completion status and provides recovery guidance if errors occur.

## Concurrent Ripping

Both versions support ripping multiple discs simultaneously:

- Each disc uses an isolated temporary directory (`C:\Video\{title}\Disc1\`, `C:\Video\{title}\Disc2\`, etc.) — even single-disc rips use `Disc1\` so that a concurrent extras rip on Disc 2 won't collide with identically-named MakeMKV output files
- Window titles show which disc is being processed
- Status suffixes indicate state: `-INPUT`, `-ERROR`, `-DONE`
- For movies, disc 2+ shows `-extras` in the window title

## Logging

Session logs are saved to `C:\Video\logs\{title}_disc{disc}_{timestamp}.log`

Logs include:
- All processing steps
- File operations
- Error messages
- Recovery information
- An estimated finish time near the top (`Estimated finish: ~19:02 (median of 55 past Movie rips: 51 min, most take 37-79 min)`), from the past finished rips of the same type. It is left out when there are fewer than 3 of them.

## Error Handling

Before anything else runs, both scripts validate the output path and check the destination drive is actually connected (via `Test-DriveReady`) — a missing or disconnected `-OutputDrive` stops the script immediately with a clear message, rather than failing later mid-encode or offering to continue with a broken path.

If an error occurs:
- Window title shows `-ERROR` suffix
- Completed steps are displayed in green
- Remaining steps are listed with manual instructions
- **If the MakeMKV rip itself already completed**, a ready-to-paste `continue-rip.ps1` command is printed under `--- RETRY WITH continue-rip.ps1 ---`, built from this run's own inputs (title, series/season/disc, genre flags, `-StartEpisode`, `-EpisodeNames`, `-NoSound`, and for series the TheDiscDB disc hash as `-DiscDbHash` or `-NoDiscDb`) with `-FromStep` set to whichever step failed (`handbrake`, `organize`, or `open`) — copy it as-is to resume without re-ripping the disc
  - Not shown when Step 1 (the rip) itself failed — `continue-rip.ps1` has no ripped MKV files to resume from in that case, so re-running `rip-disc.ps1` is the only option
- Relevant directory is opened for inspection
- Log file location is provided

**Drive lookup (`rip-disc.ps1` only):** before ripping starts, the script queries MakeMKV directly (`Looking up drive X in MakeMKV...`) to map your drive letter to its internal index. This query is bounded by a 60-second timeout — a malfunctioning or slow-to-spin-up drive can legitimately take 30+ seconds here, so this isn't necessarily a hang. If it does time out, the error explains why no log file exists yet at this point, checks for and reports any leftover `makemkvcon`/`makemkvcon64` process from a previous Ctrl+C'd run (which can hold the drive exclusively), and lists concrete retry options, including `-DriveIndex` to skip the lookup entirely.

**Disc type shown in the drive listing:** every non-busy drive in the `MakeMKV drives:` listing shows what's actually in it — `Audio CD`, `Blu-ray`, `DVD-Video`, or a size-based guess for a plain data disc (`Data disc (CD-ROM-sized)` etc.) — worked out independently of MakeMKV (volume label, `BDMV`/`VIDEO_TS` folder presence, disc capacity). This is a quick visual check to catch the wrong disc in the drive (e.g. a music CD instead of the movie DVD) before a rip even starts, not just after MakeMKV fails on it — if `rip-disc.ps1` does fail with a SCSI `ILLEGAL MODE FOR THIS TRACK` error and the disc turns out to be an audio CD, the error message says so directly and points at `ripaudio`'s `rip-audio.ps1` instead.

**Failure classification:** a MakeMKV run that reads the disc successfully but then fails to save any titles (e.g. the drive disconnects mid-rip) is reported as a drive disconnect, not as "no disc detected" — the two are distinguished by the specific Windows error text rather than a generic "0 titles" match, so a real hardware disconnect isn't confused with an empty/unreadable drive.

**Pause on drive disconnect:** if the drive drops out mid-rip (a knocked USB cable, a hub reset), `rip-disc.ps1` no longer fails straight away. It beeps, shows a Windows notification, marks the window title `DRIVE DISCONNECTED`, deletes the MKV files from that attempt and asks `[R] Retry / [A] Abort`. R is only accepted once Windows sees a readable disc in the drive again, and MakeMKV's drive index is then looked up afresh (a replugged USB drive can come back as a different `disc:N`). MakeMKV cannot resume, so a retry re-rips the whole disc. Up to 3 attempts; A, end of input or a third disconnect falls through to the normal failure report. Only a disconnect is retried - CSS, unreadable-disc and other failures stop as before.

## Feature Parity

The PowerShell scripts are the primary implementation. The C# version covers core functionality but is missing some newer features:

| Feature | PowerShell | C# |
|---------|:---:|:---:|
| Auto-discovery (disc metadata + TMDb) | Yes | No |
| Core rip/encode/organize workflow | Yes | Yes |
| Movie mode (Feature file + extras) | Yes | Yes |
| Multi-disc concurrent ripping | Yes | Yes |
| `-Bluray` output dir + forced subtitle scan | Yes | No |
| `-Queue` / `-ProcessQueue` | Yes | Yes |
| Window title management | Yes | Yes |
| Session logging | Yes | Yes |
| `-Documentary` flag | Yes | No |
| `-Documentary -Disc N` part naming (`<Title>-Part N`) | Yes | No |
| `-FilmPart` (film split across discs, `<Title>-Part N`) | Yes | No |
| `-Tutorial` / `-Fitness` / `-Music` / `-Surf` flags | Yes | No |
| Genre series (`-Documentary`/etc. combined with `-Series`) | Yes | No |
| `-Extras` flag (direct output to extras dir) | Yes | No |
| `-StartEpisode` parameter | Yes | No |
| Episode naming (`S02-E01`), extras detection, rename manifest + undo | Yes | Windows app (runs `rename-series.ps1`); not `RipDisc.exe` |
| TheDiscDB disc lookup for series naming (`-NoDiscDb`) | Yes | No |
| Composite mega-file detection | Yes | No |
| Disc 1 temp dir isolation (`Disc1/`) | Yes | No |
| Series per-disc encoding isolation | Yes | Yes |
| Empty parent directory cleanup | Yes | No |
| Eject retry with timeout popup | Yes | No |
| Completion fanfare | Yes | No |
| `-NoSound` / `-NoEject` flags | Yes | No |
| Suggested `continue-rip.ps1` retry command on failure | Yes | No |
| Live disc-label lookup for the target drive (avoids stale cached name) | Yes | No |
| Bounded drive-query timeout (60s) with leftover-process diagnostics | Yes | No |
| MakeMKV rip process hang safety net (kills a stuck/unresponsive process rather than blocking forever) | Yes (stuck-sector detection) | Yes (flat 4h timeout) |
| `-CheckEbayPrice` (eBay UK sold-listings search URL in the FILE SUMMARY) | Yes (`rip-disc.ps1` only) | No |
| Disc type shown per-drive in the drive listing (Audio CD/Blu-ray/DVD-Video/data disc) | Yes (`rip-disc.ps1` only) | No |
| Device-disconnect vs. no-disc error classification | Yes | Yes |
| Pause and retry (up to 3 attempts) when the drive disconnects mid-rip | Yes (`rip-disc.ps1` only) | No |
| `continue-rip.ps1` resume script | Yes | N/A |
| HandBrake recovery scripts | Yes | No |

## Choosing Between Versions

### Use PowerShell Version If:
- You rip TV series (Jellyfin naming, composite detection, `-StartEpisode`)
- You rip documentaries, tutorials, fitness, music, or surf videos
- You want the latest features
- You want to easily modify the script

### Use C# Version If:
- You only rip movies
- You want a standalone executable
- You prefer statically-typed languages

## Building the C# Version

See [RipDisc/README.md](RipDisc/README.md) for detailed build instructions.

Quick build:
```bash
cd RipDisc
.\build.bat
```

Create self-contained executables (`RipDisc.exe` and the Windows app `RipDiscGui.exe`, no .NET install needed) in `RipDisc\publish\`. The Windows app is in beta:
```bash
cd RipDisc
.\publish.bat
```

## Recovering from Failures

When a rip fails, the error output tells you exactly which step failed and what to do next. There are two recovery tools available depending on the situation.

### "Your rip didn't finish - continue now?"

If a rip never finished (Ctrl+C, the window was closed, the PC restarted, or it stopped with an error), the next `.\rip-disc.ps1` says so before asking anything else, with or without a disc in the drive:

```
Your rip of "TV Series: The Detectives - Season 2, Disc 1" didn't finish
  stopped at Step 2/4 (HandBrake encoding, encoding file 3 of 6), last seen today 19:31
  C3_t02.mp4 was half-encoded - [C] deletes it and encodes it again.
  [C] Continue now (Enter)   [D] Discard (files are left alone)   [S] Skip for now
```

[C] runs `continue-rip.ps1` from the right step with that rip's own settings. If it stopped while MakeMKV was still ripping, [C] rips the disc again (put it back in first). Each running rip keeps a small note in `%LOCALAPPDATA%\RipTools\rip-tickets`; a finished run deletes it, and rips still running in another window are never offered. Set `RIPDISC_SKIP_RESUME_CHECK=1` to turn the check off.

### Recovery Scripts (generated automatically)

Every time `rip-disc.ps1` starts encoding, it generates a recovery script at `C:\Video\recovery_{title}_{date}.ps1`. This script contains the exact HandBrake commands needed to encode any remaining MKV files.

**When to use:** HandBrake crashed, was interrupted, or the system lost power during encoding (Step 2). The MKV source files are intact and just need to be re-encoded.

```powershell
# Run the recovery script shown in the error output
cd C:\Video
& '.\recovery_The Matrix_2026-03-29.ps1'
```

The recovery script skips any files that already have a matching `.mp4` in the output directory, so it only encodes what's missing.

**Important:** The recovery script is deleted automatically after a successful encode. If the script doesn't exist, use `continue-rip.ps1` instead (see below).

### continue-rip.ps1 (resume from any step)

Use `continue-rip.ps1` to resume from any step after the initial MakeMKV rip. If `rip-disc.ps1`
fails after the rip completes, it now prints the exact command to run — see
[Error Handling](#error-handling) — so you usually won't need to build one of these by hand:

```powershell
# Continue from HandBrake encoding (step 2)
.\continue-rip.ps1 -title "The Matrix" -FromStep handbrake

# Continue from file organization (step 3)
.\continue-rip.ps1 -title "The Matrix" -FromStep organize

# Continue from open directory (step 4)
.\continue-rip.ps1 -title "The Matrix" -FromStep open
```

#### FromStep Options

| Value | Step | Prerequisites |
|-------|------|---------------|
| `handbrake` | 2 | MKV files in `C:\Video\{title}\Disc{N}\` |
| `organize` | 3 | MP4 files in output directory |
| `open` | 4 | Output directory exists |

**`-Yes`** (`continue-rip.ps1` only) skips confirmation prompts for a plain `-Series` resume: the
Disc 2+ starting-episode prompt and the pre-rename confirmation table are both answered
automatically (suggested start episode, plan accepted as shown — see
[TV series episode naming](#tv-series-episode-naming--series) above for exactly what each one
defaults to). Both automatic choices are written to the log. `rip-disc.ps1` has no equivalent flag.

All other parameters work the same as `rip-disc.ps1`:

```powershell
# Resume a TV series rip
.\continue-rip.ps1 -title "Breaking Bad" -Series -Season 1 -FromStep organize

# ...with the TheDiscDB hash from the original rip's retry command or log, so episodes
# and extras are still named from TheDiscDB (this script never reads the disc itself)
.\continue-rip.ps1 -title "30 Rock" -Series -Season 1 -Disc 2 -FromStep organize -DiscDbHash 16E974A41F04B04E0FC0F7B27EA29758

# Resume a Blu-ray rip
.\continue-rip.ps1 -title "Inception" -Bluray -FromStep handbrake

# Resume disc 2 special features
.\continue-rip.ps1 -title "The Dark Knight" -Disc 2 -FromStep handbrake
```

### Handling Partial or Corrupt Files

`continue-rip.ps1` skips an MKV only when its MP4 is finished (a half-written MP4 has no index and cannot be played) and newer than the MKV. Otherwise it encodes again under a free name such as `title_t00-1.mp4`, so nothing needs deleting first. The old file stays where it was, for you to check and delete. `-Force` re-encodes everything the same way.

Recovery scripts only check whether the `.mp4` exists, so delete a half-written one before running them.

### Your Existing Files Are Never Touched

A rip only renames, moves or deletes files it made itself:

- Films, artwork, `.nfo` files and subtitles already in the output folder keep their names and places.
- Encodes never overwrite: a name that is taken gets a number: `-1`, `-2` and so on (from `-2` in the Windows app and `RipDisc.exe`).
- Only the MKVs that were encoded are removed from the temp folder, and only when every one of them has an encode. The folder goes only if that leaves it empty.
- The one exception is yours to choose: deleting an earlier rip's files from the temp folder. The Windows app and `RipDisc.exe` keep them unless you pick Delete and then confirm it.

### When Recovery Won't Work (Corrupt MKV)

If the disc was **ejected or removed during the MakeMKV rip** (Step 1), the MKV file may be corrupt even if it appears to be a normal size. Symptoms:

- HandBrake reports: `scan: unrecognized file type` and `found 0 valid title(s)`
- ffprobe reports: `Invalid data found when processing input`

**To check whether your MKV is usable:**

```powershell
# Check the file exists and has a reasonable size (feature film = 4-8 GB typically)
Get-ChildItem 'C:\Video\{title}\Disc1\*.mkv'

# Verify the file is valid (requires ffprobe — included with ffmpeg)
ffprobe 'C:\Video\{title}\Disc1\A1_t00.mkv'
```

If ffprobe shows stream info (duration, codec, resolution), the file is fine — run the recovery script or `continue-rip.ps1`. If ffprobe reports `Invalid data found`, the MKV is corrupt and **you must re-rip from disc**:

```powershell
# Clean up the corrupt files
Remove-Item 'C:\Video\{title}' -Recurse -Force
Remove-Item 'C:\Video\recovery_{title}_*.ps1' -Force

# Re-insert the disc and rip again
.\rip-disc.ps1
```

## Additional Tools

- **rename-series.ps1** - Renames series that are ALREADY ripped on disk; dry run by default, `-Apply` to rename. Full usage in [rename-series.ps1](#rename-seriesps1-rename-series-already-ripped-on-disk) below.
- **continue-rip.ps1** - Resume failed rips from a specific step
- **undo-rename.ps1** - Reverses a plain `-Series` rename using the Disc folder's `rename-manifest.csv` (see [TV series episode naming](#tv-series-episode-naming--series) above). A copy is placed in every Disc folder automatically; the repo-root copy takes an explicit `-ManifestPath`
- **SeriesRetroRename.ps1** - Folder discovery and numbering across discs for `rename-series.ps1`, dot-sourced, not run directly
- **SeriesEpisodes.ps1** - Shared plain `-Series` naming logic (episode/extras classification, TheDiscDB lookup, manifest writing), dot-sourced by both `rip-disc.ps1` and `continue-rip.ps1` rather than duplicated — not run directly
- **watch-drives.ps1** - Opens `rip-disc.ps1` in a new window when a DVD or Blu-ray is inserted. Full usage in [watch-drives.ps1](#watch-drivesps1-start-a-rip-when-a-disc-is-inserted) below.
- **rip-stats.ps1** - How long rips take. Reads every finished session in the ripdisc logs (and ripaudio's `C:\Music\logs`, plus each album's own cyanrip log) and prints the median, average, typical range and phase times per type, then every unusually slow rip (above Q3 + 1.5 x IQR for its type) with the reasons the logs give: waiting at a prompt, many titles, a big or damaged disc, slow reads (with the drive model), other rips running at once, earlier failed attempts. Read-only. `-JsonPath <file>` also writes the data for charts; `-MusicLogDir ""` skips audio.
- **RipStats.ps1** - The log parsing behind `rip-stats.ps1` and the start-of-rip "Estimated finish" line, dot-sourced, not run directly

### watch-drives.ps1 (start a rip when a disc is inserted)

Leave it running in its own window. When a DVD or Blu-ray goes into an optical drive, it opens a new
console running `rip-disc.ps1 -Drive X:`. The rip itself is unchanged: `rip-disc.ps1` still asks its
usual questions (title, start episode, rename plan) in that new window.

```powershell
.\watch-drives.ps1                                               # every optical drive
.\watch-drives.ps1 -Drive D:                                     # only D:
.\watch-drives.ps1 -RipArguments "-OutputDrive F: -NoSound"      # extra arguments for every rip
.\watch-drives.ps1 -WhatIf                                       # say what would start, open nothing
```

- **How it knows** - Windows announces every newly mounted volume (`Win32_VolumeChangeEvent`); the
  script listens for that. Nothing is polled, no admin rights are needed, and MakeMKV is never run by
  the watcher, so it cannot disturb a rip already running on another drive.
- **What starts a rip** - only a disc with a `BDMV` (Blu-ray) or `VIDEO_TS` (DVD) folder. Audio CDs
  (use ripaudio's `rip-audio.ps1`), data discs and unreadable discs are skipped with a line saying why.
- **One rip per drive** - a disc inserted while `rip-disc.ps1` is still running for that drive is not
  started. Once the rip has finished, the next disc starts a new window even if the old one is still open.
- **Disc already in the drive** - listed when the watcher starts, but not ripped. Eject and re-insert it.
- **One watcher** - a second `watch-drives.ps1` refuses to start.
- **Stop** - Ctrl+C. Rip windows already open carry on.
- **Not tested with a real disc yet (2026-10-11)** - the decisions and the new-window command are covered
  by `tests\Test-DriveWatcher.ps1`, and the listener starts cleanly, but no disc has been inserted with
  it running. Whether Windows raises the event for an audio CD is also unconfirmed.

### rename-series.ps1 (rename series already ripped on disk)

The retroactive twin of the `-Series` rip naming. Point it at a series folder, a Season folder or a single
Disc folder. It uses the same names, episode/extra detection and series-level `Season 0` folder as a live rip.
TheDiscDB is not used (it needs the physical disc's hash); TMDb runtimes (or, without a key, title lengths)
decide episode vs extra.

```powershell
.\rename-series.ps1 "F:\Series\Silicon Valley"            # dry run (default): prints each folder's plan, changes nothing
.\rename-series.ps1 "F:\Series\Silicon Valley" -WhatIf    # also a dry run, always
.\rename-series.ps1 "F:\Series\Silicon Valley" -Apply     # asks per folder before renaming
.\rename-series.ps1 "F:\Series\Silicon Valley" -Apply -Yes   # accepts every folder's plan without asking
```

- **`-StartEpisode N`** - episode number for the first folder of each season. An explicit value always wins,
  even over the start suggested from earlier discs. Without it, numbering continues across discs.
- **`-MarkSpecial` / `-MarkExtra` / `-MarkEpisode`** - force matching files (wildcards on the ORIGINAL file
  names) to a kind. Specials become `<Title>-S00-E##` in `Season 0`; extras become
  `<Title>-S##-Extra##` (or `-D#-Extra##`) in `Season 0`; episodes stay `S##-E##`.
- **Prompt edit codes** - at a folder's confirmation prompt, Enter accepts, `n` declines (so does end-of-input),
  `e` edits. In the edit, type the row number (the # column) followed by a letter for what the file is:
  `e` = episode, `s` = special, `x` = extra. For example `19s` makes row 19 a special, `19x` an extra and
  `19e` an episode; separate several with spaces or commas (`19s 20x`). A row number with no letter switches
  an episode to an extra, and an extra or special back to an episode. Enter on its own changes nothing. The
  prompt prints these examples using the row numbers of the table on screen.
- **Flagged, not converted** - a title at least 1.6x the expected length is flagged "a special?" but stays an
  episode, because double episodes look the same by length. Its Note spells out
  what to type (`[e]dit, then type 19s` for row 19); use that or `-MarkSpecial` to move it.
- **`Season 0` folder** - extras and specials of all seasons go to one `<Series>\Season 0\` folder, which
  Jellyfin reads as Season 00. It is never itself treated as a season to rename.
- **Layouts understood** - `Series N`, `Season N`, `<Title>-Series N`, `Disc N` (with a space), `<Show>-Disc N`
  folders beside a Season folder (they join that season), and several discs in one folder told apart by
  `Disc N` in the file names. Files sort numerically (`(2)` before `(10)`).
- **Manifest and undo** - every folder gets `rename-manifest.csv` + `undo-rename.ps1` BEFORE anything moves;
  nothing is overwritten. Running a folder's `undo-rename.ps1` reverses it, and when every row was undone the
  manifest is retired as `rename-manifest.undone-<stamp>[-n].csv`, so the next apply starts a fresh manifest
  instead of replaying old rows. Undo still accepts manifests recorded with `Specials\` or `DiscN\extras\` paths.

**Example: Boys From the Black Stuff (2026-10-06).** Disc 1 sat in `Season 1` with the 1980 Play for Today
"The Black Stuff" (1:42:26) and a 4:27 extra; Discs 2 and 3 were in `Boys from the Black Stuff-Disc 2` and
`-Disc 3`. Episode 3 had never been ripped, so Disc 3 starts at E04.

```powershell
$s = "F:\Series\Boys From the Black Stuff"
# Disc 1: the long title is a special (S00-E01); the 4:27 title is detected as an extra
.\rename-series.ps1 "$s\Season 1" -MarkSpecial "*Disc 1 - E01*" -Apply
.\rename-series.ps1 "$s\Boys from the Black Stuff-Disc 2" -StartEpisode 1 -Apply   # S01-E01, E02
.\rename-series.ps1 "$s\Boys from the Black Stuff-Disc 3" -StartEpisode 4 -Apply   # S01-E04, E05
# Always run each without -Apply first to check the plan. Re-rip E03 later with -StartEpisode 3.
```

Result: `Season 0\Boys From the Black Stuff-S00-E01.mp4` and `...-S01-Extra01.mp4`; episodes renamed in their
folders (moving them into `Season 1` is a separate manual step). See `Get-Help .\rename-series.ps1 -Full`.

## Project Structure

```
ripdisc/
├── Start.bat              # Double-click to get started (launches setup)
├── setup.ps1              # First-run setup (detects/installs tools, creates config)
├── Load-Config.ps1        # Shared config loader (dot-sourced by scripts)
├── ripdisc-config.sample.json  # Sample configuration file
├── rip-disc.ps1           # PowerShell implementation
├── continue-rip.ps1       # Resume failed rips from a specific step
├── SeriesEpisodes.ps1     # Shared -Series naming logic (dot-sourced, not run directly)
├── rename-series.ps1      # Retroactive series rename of already-ripped folders (dry run by default)
├── SeriesRetroRename.ps1  # Folder discovery/orchestration for rename-series.ps1 (dot-sourced)
├── undo-rename.ps1        # Reverses a -Series rename from a rename-manifest.csv
├── watch-drives.ps1       # Opens rip-disc.ps1 in a new window when a disc is inserted
├── CHANGELOG.md           # Release history
├── Roadmap.md             # Open feature requests and backlog
├── CLAUDE.md              # Development notes
├── README.md              # This file
└── RipDisc/               # C# implementation
    ├── README.md          # C# specific documentation
    ├── RipDisc.sln        # Solution (Core, Cli, Tests)
    ├── build.bat          # Build script
    ├── publish.bat        # Publish script
    ├── RipDisc.Core/      # Pipeline, config, queue - no console code (IRipUI seam)
    ├── RipDisc.Cli/       # Console app, builds RipDisc.exe
    └── RipDisc.Tests/     # xUnit tests (dotnet test RipDisc.sln)
```

## Contributing

New features are added to the PowerShell scripts first. The C# version should be updated to match when possible.

## Support

RipDisc is free and open source. If it has saved you hours of ripping and renaming, a coffee helps keep it going, and is much appreciated but never expected.

<a href="https://buymeacoffee.com/stephenbeale"><img src="https://img.buymeacoffee.com/button-api/?text=Buy%20me%20a%20coffee&emoji=&slug=stephenbeale&button_colour=FFDD00&font_colour=000000&font_family=Cookie&outline_colour=000000&coffee_colour=ffffff" alt="Buy me a coffee" height="48"></a>

## License

This project is provided as-is for personal use.

## Notes

- This tool is designed for backing up legally owned physical media
- Ensure you have the legal right to rip any disc you process
- MakeMKV and HandBrake must be properly licensed/installed
