# Changelog

All notable changes to this project will be documented in this file.

Format based on [Keep a Changelog](https://keepachangelog.com/).

## Unreleased - Windows App: Audiobooks and Courses, Look Up for CDs, Names for Extras

### Added
- A tab's name ends with its disc drive, "The World at War S2 D1 (D:)", also for music CDs. A running or finished rip keeps the letter it started with, and a tab that is not in front keeps its name.
- "Add (1973) to the folder's name" tick box under the title, like the one for the IMDb id. It shows when there is a year, is on to begin with, and is remembered. With it off, a folder already there for that title and year is still used, and one of another year never is.
- When a disc comes out, the tab says so in large letters until another goes in. If it did not come out it says that instead; it used to report success without looking.
- "Name the episodes..." button on the box shown when a series disc has finished.
- Music tab, "What is on it: Audiobook or course": a set of CDs is kept like a TV series, `Audiobooks\Author\Title\Disc 2\Title - Disc 2 - 01 - Track.mp3`. The tab says which discs are there, picks the first one missing, and after each disc says "Put in disc 3 of 8, then press Rip CD". MP3 unless you choose another format.
- Music tab, "Look up...": search by title and artist at MusicBrainz and Apple, and at Open Library for audiobooks. With both boxes empty, or with "From the CD", the disc itself is looked up at MusicBrainz, which also says which disc of a set it is. No key or account. The CD of a drive that is ripping is never read.
- Music tab, "Folder...": save music, or audiobooks, in any folder. Each is remembered.
- After an extras disc (Season 0) the app offers to name the extras. It used to offer nothing, because no episode list has them. Click a file to play it, type what it is (or leave it empty), and it becomes `Show (2003)-S02-D3-Extra01-Bloopers.mp4`, with an undo script. "Rename episodes..." does the same for a Season 0 folder picked by hand.

### Fixed
- Picking a series by mistake and then the film left "TV series" ticked.
- Naming episodes when one file is open in another program: it stopped there and left the files after it unnamed. The others are renamed now, that file keeps its old name and its number is kept for it, and you are told which one it is. The app also says which program has it open, has "Try again", and offers the rest again once it is closed. Also in the scripts.
- The window offering episode names opened behind the main window after a rip, so it looked as if nothing was offered. It now stays in front, beside the form. A disc whose earlier disc is still being ripped is offered when that one is finished, as its numbers follow on.
- Bonus discs: short clips were named as episodes because a disc was only measured against itself. The season's earlier discs, or its programme length at TVmaze, are used now, and an episode-length title past the end of the season becomes a special. Also in `rename-series.ps1`.
- Two episodes and a short clip: the first episode was taken for a "play all".
- A tab's name no longer changes when a disc goes in, while typing, or while another tab is in front: only a look-up or starting a rip names it.
- The second disc of a music set (disc number 2) was reported as done although nothing was ripped: disc 1's files in the shared folder made ripaudio stop, and the tab did not notice. It is now ripped beside disc 1, and a CD that is not ripped is never shown as finished.
- A disc that was only partly ripped is carried on with, instead of refused.

### Changed
- Tabs are only as wide as their names need, and keep that width while the percentage changes. When they do not all fit, the longest names are shortened first.
- Look up: each match says whether it is a film or a TV series, and who is in it, on a second line. The year is searched for as well when it is known, as IMDb sends only its 8 best known matches ("Life" did not find the film from 1999). When other titles may share the name, none is picked for you.
- Closing a tab: the buttons are at the left, under the question, and the box follows dark mode.
- The poster has a border, sits half-way up its box and a little further from the edge.
- The Music tab's boxes (Music CD, Save to, Reading) close to one line that says what is in them, like the other tabs' boxes, and stay that way.
- A new rip in a Music tab starts with an empty screen, as in the other tabs. Earlier rips are under Logs.
- Music: a disc number saves the disc in its own folder (`Album\Disc 2`), like audiobooks, instead of mixing all discs in one folder as `2.01`, `2.02`.
- Music tab: "Default" beside the format makes it, with its bitrate, the one new tabs start with. Music and audiobooks each have their own.
- "DVD / Blu-ray | Music CD" at the top of every tab's options switches the tab between the two; what was typed is kept for switching back. While the tab rips, it opens a new tab. Until now a Music tab needed a right-click on a tab.
- Music CDs: a drive that is stuck no longer holds the rip up. It says so every 2 minutes, gives up after 8 (was 40) or when two tracks in a row hang or the disc is taken out, says what to try, and leaves no empty files that block the next try. Damaged tracks get `_DATA_ERROR` in their name on short CDs and audiobooks too (ripaudio #201).
- Switching between DVD and Music CD, and between tabs, no longer freezes the window for up to a second.
- Music tab: tracks get their names even when MusicBrainz is too busy to answer as the rip starts.
- Music tab: fills in the album, artist and disc number from the CD, without "(Disc 2)" or "(Remastered)" at the end. What you type is never replaced.
- Eject button beside the disc drive, for DVDs and music CDs. A drive that is ripping, in any tab or window, stays shut.
- Music tab: before ripping, it says what is on the CD: how many tracks, how long, which album and disc it is, and the names of its first and last track.
- "Safe to close": the buttons are in the order Yes, No, Show log.

## Unreleased - Windows App: When a Rip Ends

### Added
- A box says how the last rip went: the number of files this rip made, their size and the time it took, titles that could not be saved, or why it failed. It has "Open folder" and "Show log", and stays until the next rip or "Hide". Music CDs and queue runs get it too. The "Open the finished files now?" question shows the same figures.
- The taskbar button shows the progress of all running rips together, and turns red when one fails while you are in another program, until you come back to RipDisc.

### Changed
- One place for logs: "Logs" at the top of the window. The "Open logs" button beneath Start rip is gone ("Show in folder" in the Logs window opens the folder).

## Unreleased - Windows App: Temporary Folder, Stall Warning, Repeated Titles

### Added
- "Temporary files" under Save to: the folder the disc's large MKV files go in until they are encoded, per tab, with "Make default". Logs and the encode queue stay in the config's `tempRoot`. A folder shared with the finished files is refused.
- The app warns when MakeMKV gets nowhere for 5 minutes (no bytes saved, no change in its percentages): a sound, STALLED on the tab and above the log, and what to try. It says when MakeMKV works again. It also warns once when nothing has been saved after 15 minutes though MakeMKV is still reading. A real rip sat silent for 94 minutes. The app does not stop the rip by itself.
- Titles a disc lists twice are encoded once, and a series' "play all" title is not encoded when its episodes are there. The video data is compared, not only the sizes; the log names each title left out.
- Titles a disc lists twice, and a series' "play all" title, are not copied from the disc either, when that saves time and no other MakeMKV rip is running. MakeMKV can copy everything or one title per run, so the app goes by the lengths MakeMKV prints first; only when they show enough repeats does it get the full list (exact sizes, lengths, tracks) and copy the needed titles one by one. An ordinary disc is copied as before, with no extra scan. The log names each title not copied.
- After "Rename episodes..." the app asks "Open the renamed files now?", as it does after a rip. With "Open the finished files without asking" ticked the folder simply opens.
- Help (top right, or F1): a list of what the app can do, with a search box that forgives typing slips. Click one to open it, or to be shown where it is. It never starts or stops a rip by itself.

### Changed
- "Show tool output" is now "Show all details".
- "Rename episodes..." also works in a tab that is ripping.
- A season can be renamed while one of its discs is ripping. That disc is left out, and so are the later discs of the season, whose episode numbers depend on it; the window says which. Before, the whole season was refused.
- Help brings the setting it points to into the middle of the panel; it used to stop at the bottom edge, half hidden above Start rip. Its hint now sits at the setting and moves with it when you scroll.

## Unreleased - Episodes' Own Names

### Added
- TV episodes can get their own names: `The World at War-S01-E05 - Barbarossa.mp4`. The names come from TVmaze, free and with no key. In the Windows app, "Add the episodes' own names" in the rename window (on by default, remembered); in PowerShell, `rename-series.ps1 -EpisodeNames`. Episodes that already have their number get the name added. When several series share a title the user is asked which one it is; nothing is guessed. Extras and specials are not named.

## Unreleased - Windows App: Music CDs Built In

### Added
- The Music tab works without downloading ripaudio: its scripts are carried in the app (your own copy is used when it is there and new enough). Until they are found, a box with Install buttons fetches the two programs a CD needs, cyanrip and FLAC, with Windows' own installer.

### Fixed
- The Music tab said ripaudio was missing or too old with every released ripaudio, because the no-questions mode it needs was never in one.

## Unreleased - Windows App: Scrolling and Extra Tabs

### Fixed
- The mouse wheel scrolls the form and no longer changes the drop-down or number box that happens to be under the mouse.
- Clicking the shortcut several times while the app is still opening no longer opens a tab for every click.

## Unreleased - Windows App: Dark Mode

### Added
- "Dark" at the top of the window switches the app to dark colours, and "Light" switches back. It works at once in every tab and open window, also while a rip runs, and is remembered. Windows' own message boxes stay light.
- The quality choices say how much bigger the files get beside Standard: about 70% on High, 2 to 3 times the size on Highest (measured on samples of two DVDs; it depends on the disc).

### Fixed
- The boxes on the left keep their width when they are opened and closed. They used to grow when the scroll bar went away.
- Start rip opens the closed box that needs something: "Disc" when no drive is picked or it is busy or not connected, "Title" for the title, year, season or disc, and "Save to" when the drive for the files is missing. A missing drive for the files is now said before the rip starts.

## Unreleased - Windows App: Boxes That Open and Close

### Added
- "Disc", "Title" and "Save to" each have an arrow: click the heading to close the box, or open it again. The arrow is in a circle, points down when open and left when closed, and says "Collapse" or "Expand" when the mouse is over the heading. A closed box says what is in it, such as "Elements (F:), High, Jellyfin". The app remembers which are closed. Useful in a short window, where the end of "Save to" was out of sight.

### Fixed
- After a rip the form keeps that rip's title, season, disc and drive. It used to jump to a guess at the next disc at once. The next season and disc are guessed when a disc goes in, a tab is opened, or you change the title or drive.

## 2026-12-20 - End Screen: Email Link Missing in Some Windows Terminal Windows

### Fixed
- The end screen said "the email is pre-written" but showed only the GitHub link when the script ran in a window it opened itself. Windows Terminal does not set `WT_SESSION` there, so the scripts took it for an old console. New `Test-WindowsTerminal` in Load-Config.ps1 also checks which window owns the console, so the email link (and the clickable log path) now appear. In a console with no link support the box no longer mentions an email.
- Ctrl+click on the email link opened an empty browser window on a PC with no email app set up. There are now two links: "Write it in Gmail" and "Write it in my email app".

## 2026-12-21 - Library Style: Jellyfin or Plex Naming

### Added
- New setting `libraryStyle` (`jellyfin`, the default and the original naming, or `plex`), asked in `setup.ps1` step 7. Plex style names the film after its folder (`Film (1970).mp4`), a Blu-ray version `Film (1970) - BluRay.mp4`, a film on two discs ` - pt1` / ` - pt2`, and puts extras in `Other\` (Plex does not recognise `extras\` or `-Feature`; Jellyfin reads `Other\` too). Series naming is unchanged. Setup warns when Plex is picked without `Title (Year)` folders.
- `rip-disc.ps1` and `continue-rip.ps1` (Step 3, the folder clash check, `-Extras`, Part 2's rename of Disc 1) use the style through new Load-Config.ps1 helpers `Get-FeatureSuffix`, `Get-FeatureExcludePattern`, `Resolve-FeaturePattern`; `Get-FeatureNamePattern` and `Rename-FeatureToPartOne` take the style.

### Fixed
- A special-features disc (Disc 3) in a folder holding a film's `-Part 1` / `-Part 2` files moved those parts into extras: Disc 2+ now keeps every main file, parts included, where it is.
- An `.nfo` or artwork file named after the film no longer counts as the film itself in Step 3, which left the new rip unsorted.

**Testing status:** new tests/Test-LibraryStyle.ps1 35/35 (Windows PowerShell and pwsh); Test-MovieFolderNaming 179/179, Test-DocumentaryPartNaming 44/44, Test-FilmPart 31/31 after updating them for the new helpers. Full suite: see the PR. **Not run on a real disc in either style.** Files already ripped are not renamed.

## 2026-12-21 - Numbered Extras, Blu-ray Subtitles Kept

### Changed
- Extras get numbered names in disc order (`Million Dollar Baby (2004)-Extra01.mp4`) instead of MakeMKV's (`Million Dollar Baby (2004)-title_t01.mp4`), in rip-disc.ps1 and continue-rip.ps1, for Disc 1 extras, Disc 2+ and `-Extras` discs. Numbering carries on after the extras already in the folder (`Get-NextExtraFileName`); nothing is overwritten.

### Added
- Blu-ray films keep their subtitles. MP4 cannot hold Blu-ray picture subtitles (PGS), so they were lost with the MKVs. Before the MKVs are deleted, `ffmpeg` copies the feature's English and forced tracks (all tracks when there is no English) into `<film>.eng.sup` / `<film>.eng.forced.sup` beside it, in one pass, never overwriting (`Save-BluraySubtitles`); they are renamed with the film (`-Feature-BluRay.eng.sup`). Without ffmpeg nothing is saved and the rip carries on.
- A SUBTITLES section on the end screen of a Blu-ray film: what was saved, Jellyfin's subtitle search (Open Subtitles plugin), an OpenSubtitles link straight to the film by its IMDb id (or a title search), and Subtitle Edit for turning a .sup into a text .srt.

## 2026-12-21 - Warn When MakeMKV Stalls

### Added
- `rip-disc.ps1` warns when MakeMKV has done nothing for 5 minutes (no bytes written and no change in its percentage; repeated progress lines and read errors do not count). It beeps, shows a tray notification, puts STALLED in the window title and says what to do: replug the drive's USB lead (the rip carries on if the drive comes back) or press S to stop. Before copying starts it explains that MakeMKV checks every drive first, so a drive that stopped answering in another rip can hold this one up. When the data moves again it says "MakeMKV is working again". S stops the rip with an error saying a drive probably stopped answering.
- MakeMKV's output is now read without blocking (`ReadLineAsync` plus a 2-second wait), so the watch runs even when MakeMKV prints nothing. Before, the script sat waiting for the next line for ever.
- New helpers `Get-RipStallState`, `Get-RipStallMessage`, `Get-RipFolderBytes`; `RIPDISC_STALL_SECONDS` changes the 5 minutes (for tests).

Trigger: 2026-12-21, Winstanley's Blu-ray drive G: stopped answering at about 18:00 and Oedipus Rex in D: waited behind it; both windows sat silent for over three hours until the drives were replugged.

**Testing status:** new tests/Test-RipStallWatch.ps1 16/16 in Windows PowerShell and pwsh, including the non-blocking read against a child process that goes quiet. Test-MakeMkvProgress 33/33 in both (its loop locator updated). Full suite: 33 files pass; Test-OutputDriveAndGenre not run (real rips in progress). **Not seen on a real stalled drive.**

## 2026-12-27 - Windows App 1.1.0-beta.3: Choice of Quality

### Added
- "Quality" under "Save to": Standard (HandBrake's Fast 1080p30, as before), High (HQ 1080p30 Surround) or Highest (Super HQ 1080p30 Surround). High and Highest keep more detail and surround sound, which Standard turns into stereo, but take longer and make bigger files. "Make default" keeps a pick for new tabs; a queued rip keeps its own. The scripts still use Fast 1080p30.

## 2026-12-27 - Windows App 1.1.0-beta.3: Logs Window, Shorter Close-Tab Question

### Added
- "Logs", beside About: the 200 newest rips (films, series and music CDs) with when they started and whether they finished, failed or stopped part-way, and the log of the one you pick. It is a window of its own, with a box to find a title; click a heading to sort by date, title or result.

### Changed
- Closing a tab with nothing running says "Safe to close" and asks Yes or No (No is the default, for a click by mistake). "Show log" and where the log is are still there, in the small print.

## 2026-12-27 - Windows App 1.1.0-beta.3: The Folder Is Named as Entered

### Added
- The year now counts for a TV series too: "The World at War (1973)". It used to be left out without saying so.
- A title picked with its IMDb id gets a tick box, "Add [imdbid-tt0071075] to the folder's name" ({imdb-...} for Plex). The id used to disappear. It goes in the folder's name, not in a series' file names.
- When the title is in the library already under another name, Start rip asks: rename that folder, keep using it, or make a second one. "Where the files go" says so beforehand.

## 2026-12-27 - Windows App 1.1.0-beta.3: Rename Window Out of the Way, Progress Starts at 0

### Changed
- "Name the episodes?" is a window of its own: the tabs stay usable, so the next disc can start. It first reads the files' lengths and only then opens, without taking the keyboard. Nothing opens when there is nothing to rename.

### Fixed
- A rip no longer shows 100% at the start: that was MakeMKV's scan of the disc, now shown as "Reading the disc...".

## 2026-12-27 - Windows App 1.1.0-beta.3: Poster Beside "Where the Files Go"

### Added
- A small poster at the right of "Where the files go" when the lookup has one for the title, so a wrong film or a remake is easy to spot. The name, the kind and any year must match; otherwise there is no picture. It is not saved with the files.

## 2026-12-27 - Windows App 1.1.0-beta.3: Start Button Shows Overall Progress

### Added
- While a rip runs, the Start rip button fills up and says how far the whole job is, "Ripping - 22% overall". Ripping and encoding share it by how long each usually takes, from your past logs. The tab's percentage is the overall one too; the bar above the log is still for the current step.

## 2026-12-27 - Windows App 1.1.0-beta.3: Offers to Look Up the Name

### Added
- Start rip offers to look up a name that has not been checked: "Look it up", "Use this name" or Cancel. It does not ask when the name was picked from a list or already used in the tab, when you typed a year, or when an earlier disc of it is there. A film without a year still goes straight to the lookup when the year question is on.

## 2026-12-27 - Windows App 1.1.0-beta.3: Season Is a Counter

### Changed
- Season is an up/down counter like Disc, not a drop-down. Below 1 are "0 extras" (Season 0 folder) and "None" (no season folder).

## 2026-12-27 - Windows App 1.1.0-beta.3: Season and Disc on Each Tab

### Changed
- A tab shows the season and disc as well as the name, "The World at War S2 D1", like the window title. A long name is shortened before its season and disc. Tabs are a little wider.
- When a rip is done, its tab keeps that disc's name until you change the form or start the next one.

## 2026-12-27 - Windows App 1.1.0-beta.3: Names for Drives

### Added
- "Name this drive" beside each drive list gives a drive your own name. It shows first in every list and message, "Films disk (F:)", and stays with the drive when its letter changes.
- Drives without a name of yours show what they are: "Blu-ray drive (G:)", "DVD drive (D:)", or a disk's label, "Elements (F:)".

## 2026-12-27 - Windows App 1.1.0-beta.2: Guesses the Next Disc of a Series

### Added
- For a TV series you already have some of, the app sets the season and disc that probably come next, says what it based that on, and offers the other likely answer as a link. It looks at finished discs, discs being ripped and the queue. Two discs of a first season, or as many as the season before, lead to disc 1 of the next season. Numbers on the disc's label, or set by you, are kept.

## 2026-12-27 - Easier Set Up

### Added
- The Windows app's first-run box is two numbered steps. HandBrakeCLI has an Install button (Windows' own winget), and each program is ticked off by itself once it is found.
- `HandBrakeCLI.exe` is also found when it is in the same folder as the app, or was installed with winget.

### Changed
- The README starts with a three-step guide for the Windows app and a short "Something not working?" table. The steps for the PowerShell scripts are shorter and have their own section.

## 2026-12-27 - Windows App: Log Keeps Up, Clearer Close Question

### Changed
- Closing a tab asks more clearly: it says your files are not affected and shows where the log is, with a "Show log" button.

### Fixed
- The Activity log stays on the newest line. Only scrolling up yourself (wheel, scroll bar or keys) pauses it; a pointer resting on the log no longer can. Scrolling back to the end, or "Jump to latest", starts it again.
- While you read or select text further up, new lines no longer move it.

## 2026-12-27 - Windows App: Rip Several Discs of a Series at Once

### Fixed
- A second tab refused another disc or season of a series with "Two rips of one title would share its folders". Only the very same disc (title, season and disc number) is refused now, and the message says to check the disc number. A film's Disc 2 can run beside Disc 1 too.
- Each disc of a series gets its own temporary folder (`C:\Video\Title\Season1\Disc1`), as `rip-disc.ps1` does. Disc 1 of every season used to share `C:\Video\Title`.

## 2026-12-27 - Windows App: Clear Choices for Files Already There

### Changed
- When a film's folder already holds a video, the app and `RipDisc.exe` ask where the new rip goes: beside it (showing the exact name, such as `Film-Feature-2.mp4`), in a separate folder (`Film-2`), or cancel. It was a Yes / No question.
- A series disc whose folder already holds episodes now asks too, before the rip: save it as the next free disc number, or keep both in the folder.
- Files from an earlier rip in the temporary folder are kept unless you say otherwise: a new folder is the first choice, and deleting asks a second time. Delete used to be selected already.
- A name that is taken gets `-2`, not `-1`. The scripts still use `-1`.
- If a disc turns out to be a Blu-ray and its folder there already holds the film, the same question is asked before encoding.

## 2026-12-27 - Windows App: Drive No Longer Stuck on "Busy" After a Cancel

### Fixed
- After a rip ended or was cancelled, its own tab could go on saying the drive was "busy - another rip is using it". This happened when a disc went in or out of any drive during the rip. The tab now reads the drives again when its rip ends, and "Start rip" looks again before it refuses a drive.

## 2026-12-27 - Windows App: Picking a Suggestion Fills the Boxes

### Changed
- Picking a title in "Suggested" fills the name and year at once, with no need to press "Use". "Use" is still there for the match that is already selected when a search ends, or to put a title back after editing it.
- Picking a film after a TV series unticks "TV series" when the earlier pick had ticked it.

## 2026-12-27 - Windows App: Make Default for Jellyfin or Plex Names

### Added
- "Make default" beside "File names for", as the output drive has. "Save as defaults" includes the file naming too.

### Changed
- Picking Jellyfin or Plex now applies to that tab only. It used to change the default at once.
- A queued rip keeps the naming picked for it, whichever tab processes the queue.

### Fixed
- The naming could be changed during a rip, which could mix the two styles in one folder. It is now locked while a rip runs.

## 2026-12-27 - Windows App: Tidier "Where the files go"

### Changed
- The panel shows the folder, whether it is new, and one line each for the film and the extras (or the episodes). The tree drawing and the notes beside it are gone. The temporary folder is in the tooltip.

## 2026-12-27 - Windows App: Save to a Folder

### Added
- "Folder..." beside the output drive saves rips into any folder, for example `F:\Films`. The title's own folder is made straight inside it, with no `DVDs`, `Bluray` or `Series` folder between. "Make default" and the encode queue keep the folder. `RipDisc.exe -outputDrive "F:\Films"` works too; the PowerShell scripts still take a drive letter only.

## 2026-12-27 - Windows App: Suggestions Follow the Disc

### Fixed
- "Suggested" could still list titles for the disc before: after picking or editing a title, a new disc changed nothing, and ejecting did not clear the list. The list now always belongs to the disc in the drive.
- A title picked with "Use" or "Look up..." is replaced when another disc goes in. A title typed by hand is still kept.
- Reading the drives again with the same disc in no longer resets the season and disc number or searches again.

## 2026-12-27 - Windows App: Shorter Title Suggestions

### Changed
- "Suggested" lists the cleaned disc title first, then the best match as `Title (Year)`, `Title [tt0000000]` and both, then the other IMDb matches as `Title (Year) [tt0000000]`. Actors and type tags are gone, in the "Look up..." window too. A match is only selected for you when it is a film of the same name; otherwise the cleaned title is.
- "Suggested" is above the name and year boxes. "Use" fills those boxes, and they can still be edited.

## 2026-12-26 - Windows App: Names the Episodes of a Series

### Added
- When a series disc is done, the Windows app shows what each file would be called (`Title-S01-E01.mp4`; extras and specials go to `Season 0`) and renames them when you agree. The first episode number can be changed, and files can be marked Episode, Extra or Special; the list updates each time. "Name the episodes when done" turns the offer off.
- "Rename ripped episodes..." does the same for a series, season or disc folder ripped before.
- The app runs the real `rename-series.ps1`, which is packed inside the exe, so the names, `rename-manifest.csv` and `undo-rename.ps1` are the same as from the scripts.
- `rename-series.ps1 -PlanJson <file>` writes the plan as JSON; `-MarksJson <file>` takes exact file names to mark.

### Changed
- Series ripped by the C# app or `RipDisc.exe` go into a folder per disc (`Season 1\Disc1`), as `rip-disc.ps1` does. That keeps discs ripped side by side apart and lets episode numbers carry on from the disc before. A disc whose names were kept does not count towards the next disc: change the first episode number then.

## 2026-12-26 - Windows App: Asks to Open the Finished Files

### Changed
- When a rip or the encode queue finishes, the Windows app asks "Open the finished files now?" (Yes / No). Before, it opened the folder without asking unless a box was unticked. Tick "Open the finished files without asking" to have them open straight away. The question is on for everyone after this update: the old setting is not read.

## 2026-12-26 - Windows App 1.1.0-beta.1: One App, New Look, Licence Keys

### Added
- New look: the form on the left; where the files go, the progress and the log on the right; a dark tab bar with Settings and About. The app now scales properly on displays set above 100%.
- The log is easier to read: a time on each line, steps as headings, errors in red. What MakeMKV and HandBrake print is hidden until "Show tool output" is ticked (errors in it always show). Scrolling back up is not interrupted by new lines. "Copy" copies all of it.
- Settings: where MakeMKV, HandBrakeCLI and ffmpeg are, and the temporary folder. When a tool is missing the app says which, with buttons to its download page.
- A downloaded app with no `ripdisc-config.json` beside it keeps its settings in `%LOCALAPPDATA%\RipTools`.
- Licence keys, checked offline (`LicenceKey`, `LicenceStore`), entered in About. Nothing is locked: every feature works without one. `RipDisc.LicenceTool` makes the keys.
- Music tabs (rip a CD with ripaudio inside the app), a finish time for the whole rip, one window however often the app is started, and suggested titles for the disc. These were only in a local build before.

### Changed
- The two separate lines of app work are one app now: tabs, busy drives, title lookup, saved defaults, output preview and Jellyfin/Plex naming (#240, #242, #244, #246, #247, #250) with the Blu-ray subtitle, never-touch-files and label fixes (#237, #241, #252).
- "Make default" beside the output drive saves with the app's other defaults, no longer in `ripdisc-config.json`.

### Fixed
- A Blu-ray that was not ticked, but spotted by its size, was saved under `DVDs`; it now goes to `Bluray`.
- After an encode that failed on subtitles, the retry now says `--subtitle none` rather than leaving it to the preset.

**Testing status:** build 0 warnings, C# tests 252/252. An earlier build completed two real rips side by side on 2026-12-22 (a Blu-ray and a DVD). **This build has not ripped a real disc.** Its windows were checked by drawing them off-screen.

## 2026-12-21 - RipDiscGui: Library Style (Jellyfin or Plex)

### Added
- A "Library:" choice in the app: Jellyfin (`Film (1970)-Feature.mp4`, `extras\`, the original naming) or Plex (`Film (1970).mp4`, Blu-ray `Film (1970) - BluRay.mp4`, extras in `Other\`). It is saved as `libraryStyle` in ripdisc-config.json, keeping every other key, so `rip-disc.ps1` uses the same choice (PR #249). The "Saved as:" preview follows it. New `LibraryNaming` in RipDisc.Core; `RipPaths.ExtrasFolderName`.

### Fixed
- A Blu-ray rip into a folder that already held the DVD's main file (or the other way round) was treated as "Feature already exists": the new film was not named and went into extras. Only this rip's own version now counts, and an existing main file is never prefixed, picked as the largest file or moved. In Plex style the prefix step would also have renamed `Film (1999).mp4`.

**Testing status:** C# tests 194/194 (13 new: Plex and Jellyfin full runs incl. Blu-ray beside DVD, main-file matching, saving the style). Window drawn with Plex chosen. **Not run on a real disc;** saving into a real ripdisc-config.json not tried from the window (the test writes a temp copy).

## 2026-12-21 - Windows App: Title and Year Lookup

### Added
- RipDiscGui.exe has a Year box and a "Look up..." button: it searches IMDb (the same keyless feed as `rip-disc.ps1`) and lists titles with year, kind and cast. A film of the same name is picked for you; otherwise you pick, search again, or type the title and year. Picking a TV series ticks "TV series".
- With `movieFolderNaming: "title-year"` in the config, Start rip opens the lookup when a film has no year. An empty year is allowed. Not asked when the title already holds a year, when Disc 2+ finds Disc 1's folder, or when `askFolderYear` is false.
- A "Saved as:" preview under the options shows the folder and file names the rip will make (film, extras, Disc 2, series, the temp folder), as a tree, and whether the folder is new or already there. It updates as you type (new `OutputPreview`). MakeMKV's own title names are only known after ripping, so `title_t01` stands in for them.
- Defaults: "Save as defaults" stores the disc drive, output drive and queue choice for new tabs. Starting a rip to a drive that is not the default offers to make it so, once per drive. Kept in `ripdiscgui-settings.json`; `rip-disc.ps1` and `ripdisc-config.json` are unaffected.
- Films with a year go to `DVDs\Title (Year)`, and the encode queue carries the year.
- Disc labels have no apostrophes, and IMDb does not match "New Years Eve" to "New Year's Eve" (2011), so the search is repeated with one put in when no film of the same name is found.

### Fixed
- Blu-rays had every subtitle burned into the picture in the app and `RipDisc.exe`, even with the Blu-ray box ticked: MP4 cannot hold Blu-ray subtitles, so HandBrake burns them in despite `--subtitle-burned=none`. They now use `rip-disc.ps1`'s setting (`--subtitle scan --subtitle-burned`: only a short foreign-dialogue track is burned in). The Blu-ray box is set from the disc, and a title too big for a DVD switches Blu-ray mode on. Films already encoded need ripping again.
- MakeMKV rips started by the app or `RipDisc.exe` (`mkv dev:D: ...`) were not seen as busy by other app windows, which then read the disc and offered the drive. If Windows cannot list the commands in time and a MakeMKV is running, no drive is read.
- A drive Windows cannot see says "(not connected)" instead of "(default, not found)", the disc drive list moves to a connected drive, and Start rip says to check the leads instead of starting a rip that fails.
- A tab frees its disc drive once the disc is ripped and ejected, so another tab can rip from it while the first still encodes. It used to hold the drive until the encode ended. The title stays reserved until then.
- A tab in the background keeps its percentage in its title.

### Changed
- Closing a tab always asks first, also when nothing is running. Closing the window asks when it holds more than one tab.
- The disc drive list no longer sits on a busy drive: it moves to the next free one, preferring a drive holding a DVD or Blu-ray (new `FreeDrive`). It stays put when every drive is busy, and in a tab that is ripping.
- App and `RipDisc.exe`: with no year given, a film goes into the one existing `Title` or `Title (Year)` folder if there is one, as in `rip-disc.ps1`.

### Not included
- TheDiscDB and TMDb suggestions, near-miss folder names and the duplicate check are still PowerShell only.

**Testing status:** build 0 warnings; C# tests 181/181 (39 new). The lookup was run against IMDb in the real window (New Years Eve gave "New Year's Eve" 2011, Little Big Man gave 1970), and a new window showed D: and G: busy during two real app rips. The close, defaults and background-tab changes were checked in the real window. Moving to the next free drive is unit-tested only (both real drives were busy). **No rip has been started with a year yet.**

## 2026-12-21 - Windows App: Slow Drives No Longer Stuck

### Fixed
- A disc that took more than 3 seconds to answer (still spinning up) left its drive as "(busy, not answering)" until a disc was inserted or ejected. It now shows "(still reading the disc...)", and the disc name, type and title fill in when the drive answers. The drive is not read a second time. A typed title is still never replaced.

**Testing status:** build 0 warnings; C# tests 142/142. Checked in the real window with a simulated slow answer. **Not seen with a real slow disc.**

## 2026-12-21 - Windows App: Open the Folder When Finished

### Added
- RipDiscGui.exe has an "Open the folder when finished" tick box, on by default. Off: when a rip succeeds, a "finished" dialog names the folder and asks "Open the folder now?". The box can be changed while a rip runs (it is read at the end) and is remembered between runs in `%LOCALAPPDATA%\RipTools\ripdiscgui-settings.json` (new `AppSettings`; `ripdisc-config.json` is not touched).
- Process queue opens (or asks about) all its folders once, at the end, instead of one after each job. "Queue the encode" rips have no finished files yet, so they neither open nor ask.

### Changed
- In the app, a cancelled rip no longer opens the leftovers folder; the log names it. A failed rip opens it only when the box is on. `RipDisc.exe` still opens the folder as before.

### Fixed
- The folder path is now quoted for Explorer (a comma in a title could open the wrong folder), and the app's log says so if Explorer cannot be started; the error used to be swallowed.

**Testing status:** build 0 warnings; C# tests 142/142 (6 new). The box and the dialog were checked in the real window with a made-up finish. **Not seen at the end of a real rip; Explorer opening from the app was not run.**

## 2026-12-20 - Windows App: Tabs, One Rip per Tab

### Added
- RipDiscGui.exe holds any number of rips in one window, one per tab. New tab: the "+" tab or Ctrl+T. Close a tab: its cross, a middle click, right-click > Close tab, or Ctrl+W (a running rip asks first, then stops cleanly). Ctrl+Tab moves between tabs. Each tab has its own title, drives, log and progress bar; the tab shows the title, the progress while it runs, and a tick, cross or square when it ends. A question from a tab in the background brings that tab to the front.
- Tabs never clash (new `RunClaims` in RipDisc.Core): a drive another tab is ripping shows as busy, and Start rip refuses a drive or title another tab is using (two rips of one title would share its folders). Only one tab at a time can process the encode queue. Closing the window with rips running asks once, stops them all and closes when they have.
- A typed title with characters a folder name cannot hold is no longer refused: the app offers a cleaned one ("AC/DC: Live" becomes "AC DC Live"; new `FolderName`).

### Fixed
- The app filled the title "<History Of David Copperfield>" from the disc label `<HISTORY_OF_DAVID_COPPERFIELD>`; `DiscLabel.Clean` now drops characters a folder name cannot hold (the PowerShell twin is #241).

## 2026-12-20 - Windows App: MakeMKV-Busy Drives, Season Drop-Down

### Added
- RipDiscGui.exe finds drives a MakeMKV rip is using (`BusyDrives.MakeMkvRips`, `MakeMkvRipDrive`, `MakeMkvBusyDrives`, ports of the PowerShell `Get-MakeMkvRips` / `Get-MakeMkvBusyDrives`): the running `makemkvcon ... mkv disc:N all "folder"` command line is matched to the newest log (last 3 days) holding that command, and the log's `Drive: X:` line names the drive. Busy drives show "(busy - another rip is using it)" and are never read. If a rip's drive cannot be told (`Drive Index:` logs, no log), the other drives are not read either and show "(not read - a MakeMKV rip is running, drive not known)". Start rip checks busy drives again before starting (refuses a busy drive; asks Yes/No, default No, when a rip's drive is unknown). No volume-label fallback (unlike the PowerShell version), so no drive is touched.
- Season is a drop-down: default 1, "0 (extras/specials)" writes to the series' `Season 0` folder (Jellyfin specials), "None (no season folder)". `RipOptions.SpecialsSeason` / `HasSeasonFolder`; the queue carries `SpecialsSeason`.

### Not changed
- PowerShell scripts: `rip-disc.ps1 -Series` without `-Season` still means no season folder.

**Testing status:** build 0 warnings; C# tests 121/121 (8 new). Busy-drive detection checked live against real rips (Meru on D: and Million Dollar Baby on G: gave "D:, G:" in 70 ms; Everest on G: gave "G:") without touching a drive. **The app window was not seen showing a busy drive, and the Season drop-down has not been seen on screen.**
## 2026-12-20 - A Rip Never Touches Files It Did Not Make

### Fixed
Windows app and `RipDisc.exe` (C#):
- Every jpg, png, gif and bmp in the output folder was deleted, including a film's Jellyfin artwork. Nothing in the output folder is deleted any more.
- HandBrake could overwrite an existing MP4 of the same name, and the Blu-ray subtitle retry deleted it first. Each encode now claims a free name (`-1`, `-2` ...) that no other rip can be given.
- A movie's Disc 1 deleted its temp folder with everything in it, including Disc 2's MKVs (Disc 2 rips into a subfolder). Only the MKVs that were encoded are removed now, and the folder only if empty.
- Files already in the output folder were renamed, picked as the Feature or moved to `extras`. Step 3 now handles only this run's files.
- A movie whose folder already holds a video asks before ripping (default No), so two films with one title are not mixed up.
- A failed or cancelled encode removes its own half-written file and keeps the MKVs; an empty output file counts as a failure.

`rip-disc.ps1` and `continue-rip.ps1`:
- Step 3 renamed and moved files that were there before the rip (`movie.nfo`, subtitles, other videos). It now handles only this run's files (`$script:OwnRipFiles`), including series naming (`-OnlyFiles`).
- The image clean-up is gone. It spared artwork that was there before the rip, but not artwork Jellyfin saved during it.
- `continue-rip.ps1` took any MP4 of the same name as a finished encode, then deleted the MKVs: a half-written one, or another rip's `title_t00.mp4`. It must now be complete (`Test-Mp4Complete`) and no older than the MKV (`Get-FinishedEncode`).
- `-Force` overwrote the existing MP4; it is now kept and the new encode gets its own name.
- The check that encodes worked before the MKVs are removed counted other films in the folder. It now needs every one of this run's encodes.
- The temp folder is no longer removed recursively (`Remove-EncodedMkvs`).
- `Get-UniqueFilePath` read `[` and `]` as wildcards, so a taken name such as `[REC]-t00.mp4` looked free.
- A name clash while adding the title prefix gets a free name instead of failing after ten tries.

**Testing status:** new tests/Test-NeverTouchExistingFiles.ps1 runs the real Step 2 clean-up and Step 3 of both scripts on folders already in use (45/45; the previous scripts fail it). C# tests 124/124 (11 new). Test-OutputDriveAndGenre not run (real rips in progress). **Not run on a real disc.**
## 2026-12-20 - Disc Labels With Brackets

### Fixed
- A disc labelled `<HISTORY_OF_DAVID_COPPERFIELD>` was offered as the title "<History Of David Copperfield>". `Clean-DiscName` now drops characters a folder name cannot hold (`< > : " / \ | ? *`), giving "History Of David Copperfield".

## 2026-12-20 - Publish the Windows App for Other People

### Changed
- `RipDisc\publish.bat` now publishes the Windows app `RipDiscGui.exe` as well as the console `RipDisc.exe`, both self-contained single files with compression on (no .NET install needed; about 72 MB and 35 MB, from 162 MB and 68 MB uncompressed). Both are copied with `ripdisc-config.sample.json` into `RipDisc\publish\` (git-ignored), ready to attach to a GitHub release. It stops at the first failed step instead of reporting success.
- RipDisc/README.md has a "Publishing for other people" section: what each file is, that MakeMKV and HandBrakeCLI are still needed, and the SmartScreen "More info > Run anyway" step for unsigned files.

### Fixed
- README.md: two more literal carriage returns where `\r` belonged (`.\rip-disc.ps1` and `RipTools\rip-tickets` in the resume section), the same defect #188 fixed elsewhere.

**Testing status:** both publish commands built with 0 warnings and 0 errors in Microsoft's .NET 8 SDK container on Linux (`-p:EnableWindowsTargeting=true` added there only); both outputs are valid x64 Windows executables. **`publish.bat` itself was not run (no Windows here), and neither exe has been started on Windows.** C# tests not run (they target Windows); no C# code changed.

## 2026-12-16 - Windows App: Progress Bar, Larger Log Text

### Added
- RipDiscGui.exe shows a progress bar under the buttons while it rips or encodes: "Ripping the disc (MakeMKV): 17% - about 25m left" (time left from the time so far, after 20 s and 1%), then "Encoding file 2 of 5 (HandBrake): 46% - about 5m left for this file", the bar covering all files. Progress lines no longer fill the log. MakeMKV now runs with `--progress=-same` (as rip-disc.ps1 does). New `RipDisc.Core` `ToolProgress` reads MakeMKV's "Total progress - N%" and HandBrake's "Encoding: task 1 of 1, N % (... ETA 00h05m12s)" lines. RipDisc.exe (console) redraws progress on one line instead of printing every update.

### Changed
- The log in RipDiscGui.exe uses larger text (Consolas 11 instead of 9.5) and wraps long lines instead of running off the right edge; the progress line wraps too.

## 2026-12-16 - Windows App: Music CDs Go to ripaudio

### Fixed
- RipDiscGui.exe treated a music CD like any disc: "From disc" said the label "Audio CD" does not name the title, and Start rip would have sent the CD to MakeMKV, which cannot rip music CDs. The drive list now marks each disc (music CD, DVD, Blu-ray); with a music CD selected, the status bar says so, and From disc or Start rip asks "Start ripaudio for D: now?" and opens `rip-audio.ps1 -Drive D` in its own PowerShell window (`-OutputDrive` only when changed from the config default). Without a ripaudio checkout beside ripdisc it shows the command to paste. MakeMKV is never started for a music CD. Drives another rip is using (a live ripaudio claim, or a running cyanrip's `-d X:`) show as busy and are never read, ripped or offered to ripaudio; new `BusyDrives` (port of Get-RipDriveClaimLetters / Get-CyanripBusyDrives). New `RipDisc.Core` `DiscType` (port of Get-DiscTypeLabel: "Audio CD" label or .cda files, BDMV, VIDEO_TS) and `RipAudioLauncher`. C# tests 113/113 (34 new). Checked on this PC: audio CDs in D: and G: detected in under 0.1 s, ripaudio found; the dialog not yet seen on screen.

## 2026-12-12 - Films Split Across Discs (`-FilmPart`)

### Added
- Trigger: `.ip-disc.ps1 -Title "1900 (1976)" -Disc 2`. Disc 2 holds the second half of the film (2:27:28), but a movie Disc 2 was always a special-features disc. The existing-folder table showed Disc 1's `-Feature` and offered no fitting choice, so `[E]` edition "Disc 2" put the rest of the film in a separate `1900 (1976) - Disc 2` folder. Long films such as Dances with Wolves and Gettysburg have the same layout.
- `-FilmPart` on `rip-disc.ps1` and `continue-rip.ps1`: this `-Disc N` is Part N of the film. Its main file is `<Title>-Part N` in the film's folder (the naming `-Documentary -Disc N` already used), and other titles go to `extras`. On Part 2 or later, Step 3 renames Disc 1's `<Title>-Feature` (`-Feature-BluRay` with `-Bluray`) to `<Title>-Part 1` so Jellyfin stacks the parts into one film (`Rename-FeatureToPartOne`; an existing `-Part 1` is never overwritten; a failed rename is a warning).
- Without `-FilmPart`, a movie Disc 2+ (not `-Extras`, not `-Series`) holding a title of 45 minutes or more asks before the existing-folder check: `[P]` Part N of the film / Enter special features (as before) / `[A]` abort (`Test-ShouldAskFilmPart`, `Read-FilmPartChoice` in Load-Config.ps1). `[P]` is kept through an `[E] Edit` restart and in the continue-rip command. For a part, the existing-folder table is skipped when no disc title matches a file there. "Ready to rip" says "Part N of the film".
- `$script:DocumentaryPart` is now `$script:FeaturePart` (documentary parts or `-FilmPart`).

**Testing status:** new tests/Test-FilmPart.ps1 31/31; Test-DocumentaryPartNaming 44/44 (6 new); Test-MovieFolderNaming 179/179 (4 new: [P] puts Disc 2 beside the Feature, Enter keeps special features). **Not run on a real disc.** The C# RipDisc.exe has no `-FilmPart`.

## 2026-12-06 - Music Library Offer Rips the CD After 10 s

### Changed
- The music library offer ("That is a music library. Ripping a music CD?") now counts down and hands the CD to rip-audio.ps1 after 10 s with no answer; Enter does the same. `[C]` carries on with ripdisc (a music DVD / Blu-ray), which Enter used to do. With every audio CD drive busy there is nothing to hand over: no countdown, Enter carries on as before. New `Read-ChoiceWithTimeout` (same as ripaudio's) and `Read-MusicOfferChoice`. Test-AutoVideoDrive 120/120.

## 2026-12-02 - A Partly Failed Rip Stops and Asks

### Fixed
- When MakeMKV saved some titles but not all (read errors), `rip-disc.ps1` encoded what there was as if it were the whole disc. Extras Series 2 Disc 1 lost 3 of its 6 episodes this way and episode 4 was named E03. Step 1 now reads MakeMKV's "N titles saved, M failed" summary, beeps, names the titles that failed and asks `[C]` carry on or `[S]` stop before encoding. The warning is logged and repeated on the end screen.
- The same prompt appears when the stuck-sector watchdog stops MakeMKV: the missing count comes from "Saving N titles", and the file being written at the time is named as probably cut short (it is kept).
- A part-written MKV for a failed title is renamed to `.mkv.failed`, so it is never encoded.
- Tests: new `tests/Test-PartialMakeMkvSave.ps1`. **Not yet seen on a real damaged disc.**

## 2026-12-01 - "Your Rip Didn't Finish - Continue Now?"; Typed Words Search the Pick List

### Added
- **Unfinished rips are offered on the next run.** `rip-disc.ps1` keeps a rip ticket (`%LOCALAPPDATA%\RipTools
ip-tickets\<id>.json`: title, settings, step, the file being encoded, process id) from Step 1 until the run ends normally. A ticket whose process has gone (Ctrl+C, window closed, crash, error) is an unfinished rip: the next run asks before the output drive prompt, with no drive access, so it works with every drive empty. [C] (Enter) continues it (`continue-rip.ps1 -FromStep handbrake/organize/open` with the rip's own parameters, or `rip-disc.ps1` again if MakeMKV was still ripping), [D] forgets it (no files touched), [S] skips. A half-written MP4 named in the ticket is deleted before encoding resumes, since `continue-rip.ps1` would otherwise take it as already encoded; only a file written after the ticket marked it. Rips running in other windows are never offered (process id + start time). `continue-rip.ps1` deletes the ticket when it finishes. Skipped when input is redirected or with `RIPDISC_SKIP_RESUME_CHECK=1`. New `RipTickets.ps1` (shared); `Get-ContinueRipCommand -AsParams`; tests/Test-RipTickets.ps1 47/47.

### Changed
- At "Pick a title", typed words (3+ characters, e.g. `the detectives 1993`) search straight away instead of "Invalid choice"; offline they are taken as the title. The prompt says "or type words to search". Test-TitleSuggestions 115/115.

## 2026-12-01 - Disc Ejected Even When the Rip Is Skipped

### Fixed
- Picking `[3] Continue with existing files` at the "Directory already exists" prompt skipped the MakeMKV rip and the eject with it, so the disc stayed in the drive. The eject now runs after Step 1 either way (still not with `-NoEject`, and not when the drive is empty). tests/Test-EjectAfterSkip.ps1 6/6.

## 2026-12-01 - `-Series 4` Asks Whether 4 Is the Season

### Fixed
- `rip-disc.ps1 -Series 4` put the 4 in `-title` (`-Series` takes no value), so the rip went to `F:\Series\4` as `4-S01-E01.mp4` and no title was looked up. A one- or two-digit title with `-Series` now asks first, before the drive prompts: `[S] Season 4, find the title from the disc` (Enter) / `[T] Keep "4" as the title` (for shows like *24*) / `[A] Abort`. With `-Season` already given, the first option is `[F] Find the title from the disc`. New `Resolve-NumericSeriesTitle` in Load-Config.ps1; tests/Test-NumericSeriesTitle.ps1 14/14.

## 2026-12-16 - End Screen: Flyweight Wording

### Changed
- The Flyweight line on the end screen now reads "Cut, annotate and export videos, ideal for YouTube, Shorts, TikTok" over two rows (it said "YouTube videos"); its link moves down one row. A "|" in a tool one-liner now splits it over two rows. Every end-screen row is still 72 columns (checked in Windows PowerShell and pwsh).

## 2026-12-16 - End Screen: Share With a Friend

### Added
- The end screen (`Show-CoffeeBadge` in rip-disc.ps1 and continue-rip.ps1) has a "Share ripdisc with a friend" section just before the last coffee box. In Windows Terminal or the VS Code terminal, ">> Email a friend about ripdisc" is a Ctrl+clickable link (OSC 8, via the existing `Format-TerminalLink`) to a `mailto:` that opens a new message in the default email app with the subject "Free DVD/Blu-ray/CD ripping tool for media server that I've been using" and a body pointing at the GitHub page and its video tutorial, ending "All the best,". The link has no recipient: the user adds the friend's address. In a console without hyperlinks (the old conhost window) the repo URL is shown to pass on instead, since the full mailto link is far wider than the box. New `Get-ShareEmailUri` builds the link.
- New `tests/Test-ShareEmailLink.ps1` (26/26 in pwsh 7.4.6 on Linux): the link decodes to the agreed subject and body in both scripts; every end-screen line stays 72 columns with and without hyperlinks; the section sits before the last coffee.

**Testing status:** rendered in pwsh on Linux only. **Not yet seen in Windows Terminal: the Ctrl+click opening the email app is unconfirmed** (Windows Terminal should hand `mailto:` to the default mail app; check once on a real run).

## 2026-12-15 - Simple Windows App (RipDiscGui.exe)

### Added
- New `RipDisc.WinForms` project builds `RipDiscGui.exe`: a window over the same C# pipeline as `RipDisc.exe`. Fields for title, TV series + season, disc number, disc drive and output drive (listed from Windows with disc label / free space), Queue and Blu-ray options; Start rip, Cancel (stops MakeMKV/HandBrake through the pipeline's CancellationToken), Process queue and Open logs; a coloured log of everything the pipeline and the tools print. Pipeline questions open a Yes/No or pick-list dialog; a closed dialog or window is never taken as yes. Closing the window mid-rip asks, then cancels cleanly before closing.
- The title is filled from the disc's volume label (new `DiscLabel` in RipDisc.Core, a port of `Clean-DiscName` in rip-disc.ps1) when the window opens, when another drive is picked and when a disc is inserted or ejected. A typed title is never replaced automatically; the **From disc** button always fills. `S2D3` / `Season 2 Disc 3` labels tick TV series and set season and disc. Generic labels (Audio CD, DVD_VIDEO, BDROM, ...) are ignored. Unlike the PowerShell version, separate `S1` / `D2` tokens are also removed ("SILICON VALLEY S1 D2" -> "Silicon Valley"). Labels are read off the UI thread with a 3 s limit, so a drive busy with another rip shows "(busy, not answering)"; MakeMKV is never asked.
- Same feature set as `RipDisc.exe`: none of the PowerShell-only features (title discovery, series episode naming, music-CD offer, resume).

**Testing status:** builds with 0 warnings; C# tests 79/79 (16 new `DiscLabelTests`). The window was opened and screenshotted on this machine: real disc `DIRE_STRAITS` in D: filled the title "Dire Straits". **No rip started from the app yet; disc insert/eject refresh not seen live.**

## 2026-12-07 - Unblock Downloaded Scripts on First Run

### Fixed
- Reported bug (a YouTube viewer, replying to the project's own video): ripping worked through `setup.ps1` fine, but running `.\rip-disc.ps1` directly later failed with `... is not digitally signed. You cannot run this script on the current system.` A file downloaded from GitHub as a ZIP carries Windows' "Mark of the Web" (`Zone.Identifier`), which every file in the ZIP inherits on extraction, and PowerShell refuses to load a blocked, unsigned script under the common `RemoteSigned` policy. `Start.bat` already ran `setup.ps1` itself under `-ExecutionPolicy Bypass`, which sidesteps the block for that one process, but nothing unblocked the *other* scripts (`rip-disc.ps1`, `continue-rip.ps1`, etc.) before the user tried to run them directly, as step 3 of the README's own Getting Started flow says to do.
- Fix: `Start.bat` now runs `Get-ChildItem -Recurse -Include *.ps1,*.psm1 | Unblock-File` (under `-ExecutionPolicy Bypass`, so it isn't itself blocked by policy) before launching `setup.ps1`, clearing every script in the folder up front. `setup.ps1` does the same for itself (non-fatal `try`/`catch` - e.g. a read-only or network volume without ADS support), covering the README's "Already familiar with PowerShell? Run `.\setup.ps1` directly" shortcut too.
- Not fixed by this (same root cause, no code path to fix it from): the README's "Or skip setup entirely" shortcut, where a user runs `.\rip-disc.ps1` as their very first action with no unblocking having happened at all. New README "Troubleshooting" subsection under Getting Started documents the exact error text (so it's findable by search) and gives the one-line manual fix (`Get-ChildItem -Recurse -Include *.ps1,*.psm1 | Unblock-File`) plus the `-ExecutionPolicy Bypass` one-off alternative.
- New `tests/Test-UnblockOnFirstRun.ps1`: extracts the real `try`/`catch` block from `setup.ps1` via the PowerShell parser and runs it against a throwaway temp directory (never the repo itself) to confirm it doesn't halt the caller even where `Unblock-File` itself isn't supported (confirmed live: it throws "The cmdlet does not support Linux" on this non-Windows test host, and the `try`/`catch` swallows it as designed) and that the `*.ps1`/`*.psm1` glob matches only script files; checks `Start.bat` unblocks before launching `setup.ps1`, not after; checks `README.md` documents both the exact error text and the fallback fix.

**Testing status:** `pwsh` 7.4.6 (Linux). `Parser::ParseFile` - 0 errors on `setup.ps1` (also spot-checked `rip-disc.ps1`, `continue-rip.ps1`, `Load-Config.ps1`, unaffected). New test 13/13. Full suite run before and after (via `git stash`) on this same host: identical 11 pre-existing failures both times, all Windows-only environment gaps (registry drives, `$env:LOCALAPPDATA`, spawning `powershell.exe`) unrelated to this change - nothing newly broken. **Not exercised on real Windows** - `Unblock-File`/`Zone.Identifier` is an NTFS/Windows-only mechanism this sandbox cannot reproduce at all (confirmed: the cmdlet just refuses to run here). The real confirmation is a fresh Windows machine: download the ZIP from GitHub (not `git clone`, which doesn't set the Mark of the Web), extract it, double-click `Start.bat`, then open a **new** plain PowerShell window and run `.\rip-disc.ps1` directly - it should no longer show the "not digitally signed" error.

## 2026-12-06 - -RipAudio: Straight to rip-audio.ps1

### Added
- `rip-disc.ps1 -RipAudio [-OutputDrive F] [-Drive G]` skips the output drive, library and music offer questions and hands an audio CD drive straight to rip-audio.ps1, as `f`, `5`, `r` at those prompts did. Without `-Drive` it picks like the music offer: a free "Audio CD" drive first (the default drive first), never a drive being ripped by MakeMKV or ripaudio; with every drive busy it stops and says so. `-Drive` naming a busy drive is refused. No MakeMKV query and no disc read. `-OutputDrive` is passed on; without it ripaudio decides. The busy-drive lookup is now shared with the music offer (`Get-MusicDriveState`); new `Resolve-RipAudioDrive`. Checked live with ripaudio ripping D: and G:: both busy, nothing handed over, ~3 s. Test-AutoVideoDrive 113/113.

## 2026-12-05 - Series Rename Names Missing Episode Numbers

### Added
- When every file in a disc folder already has its final `S##-E##` name but numbers are missing (E01 deleted by hand, E02-E07 left), the `-Series` rename and `rename-series.ps1` now say `Missing: E01 (the named files run E02-E07)` and point at `rename-series.ps1 -Renumber` instead of just "No files to rename". Nothing is renamed by the hint. A later disc whose earlier discs are not renamed does not count E01-E04 as missing. New `Get-SeriesEpisodeGaps`; Test-SeriesEpisodeRename 188/188.

## 2026-12-05 - Music Library Offer Skips the Drive Being Ripped

### Fixed
- **Music library picked during a DVD rip offered the drive being ripped.** Real run: Death Rides a Horse ripping D:, audio CD in G:. The offer said "drives are not checked here" and [R] handed D: to rip-audio.ps1, which warned that D: held DEATH_RIDES. The offer now marks busy drives without asking MakeMKV: the running rip's drive from its log or volume label (`Get-MakeMkvBusyDrives`), plus cyanrip and rip-audio claims. New `Select-MusicOfferDrive` picks a free "Audio CD" drive first (the default drive first). MakeMKV never rips an audio CD, so this holds even when a rip's drive cannot be told. Otherwise it picks a free drive, never a busy one; with every drive busy there is no [R]. Checked live with the rip running: D: found busy from its log, G: offered, ~1 s. Seen working on a real run. Test-AutoVideoDrive 101/101; full suite 26 files pass in Windows PowerShell (in pwsh the existing Test-SeriesEpisodeRename failure remains).

## 2026-12-05 - Rip ETA: Finish Time on a 24-Hour Clock, Updated Every 10%

### Changed
- While MakeMKV rips, the bar and the 10% milestone lines show the time left and the local finish time on a 24-hour clock, no seconds: `Left ~35m | will finish at about 14:32` (was `ETA 28m 13s`, counting down every second). A finish after midnight reads `will finish at about 00:15 tomorrow`.
- The time left and finish time are worked out once per 10% block (at each milestone line) and stay as they are in between; before the first 10% the bar says `Left calculating...`.
- Elapsed time on the bar and milestone lines, and the "MakeMKV took" duration, drop seconds: `14m`, `1h 05m`, `<1m` (was `14m 05s`). New `Format-RipEtaText`.

## 2026-12-05 - End Screen: Waffley Removed From the Other-Tools List

### Changed
- The "More free tools by me" section of the end-of-run box (`rip-disc.ps1` and `continue-rip.ps1`) no longer lists Waffley. It now shows ripaudio and Flyweight. The box is still 72 columns and every row is the same width in Windows PowerShell 5.1 and pwsh.

## 2026-12-05 - series-cleanup.ps1 Retired

### Removed
- `series-cleanup.ps1`, from the first commit. It only handled disc folders named like `Show-S01 D01` with the season in the folder name, and renamed every mp4 in the season folder to a bare `S01E01.mp4` without asking, a manifest or an undo: on a folder that was already tidy (titled `S01E01 - <title>` files with Jellyfin artwork) it would have dropped the episode titles and left the artwork unmatched. Use `rename-series.ps1` (dry run by default, manifest and `undo-rename.ps1`).
## 2026-12-01 - A Drive Being Read No Longer Hides the Others

### Fixed
- With MakeMKV retrying unreadable sectors on D:, the one Windows query for all optical drives (`Win32_LogicalDisk`) timed out three times running, so a second run said "D: is busy with another rip, and no other drive holds a DVD or Blu-ray" with Extras Disc 2 in G:. `Get-OpticalDriveMedia` now asks each drive on its own, in parallel, with a 4 s limit (G: answered in 0.15 s); a drive that does not answer in time counts as holding a disc. Live: both drives found with their labels, ~0.2 s per call after a one-off ~2.7 s first call. Test-NoDiscGuard 37/37.

## 2026-11-29 - Find a DVD in Another Drive While One Is Ripping

### Fixed
- **A second disc of a series could not be set up properly, and could reuse an episode number.** Real run: Fred Dibnah Disc 1 ripping in D:, Disc 2 (one episode per disc) in G:. (1) `[E] Edit` at "Discovered Metadata" never asked for the disc number. Its "TV series? (y/N)" also turned Series off on Enter, even when the pick was already a TV series. It now asks series (Enter keeps the current answer), season (Enter keeps it) and disc number (Enter keeps it). (2) The Disc 2 start-episode question looked only in the final `Season N` folder, so with Disc 1 still encoding in `C:\Video` it said "type the number" with no hint, and the user typed 1. New `Get-EarlierSeriesDiscFolders` (SeriesEpisodes.ps1) also looks in the series folder and the staging folders. When earlier discs are found but not yet numbered, it lists them and asks for the number with no default. A "one episode per disc" default was tried and dropped: Fred Dibnah has two episodes per disc, and guessing E02 / E03 / E04 for Discs 2-4 gave each of those numbers twice. (3) New `Get-SeriesEarlierDiscMaxEpisode`: at rename time a disc starts after the highest episode on any LOWER-numbered disc of the season. The title matches with or without a trailing " (YYYY)", because Disc 1 was named "Title" and the later discs "Title (2006)". So a wrong start number moves on instead of repeating an earlier disc's numbers. This is printed and logged. Later discs never push an earlier one. A first version reserved every sibling disc's numbers, and rename-series then moved Disc 1's E02 to E06 because Disc 2 held a wrong E02.
- (Fred Dibnah Discs 1-4 were renumbered by hand to E01-E08. TVmaze lists 12 episodes of 30 min, so two more discs are to come.)

### Added
- **`rename-series.ps1 -Renumber`** numbers every episode again, in disc order, including files already named `<Title>[ (YYYY)]-S##-E##`. It ignores the numbers in their names, so it fixes discs that repeat each other's numbers. Each disc starts after the previous disc's planned episodes, never after numbers read from disk. Files already right show as "unchanged" (grey, not in the manifest). When new names overlap current ones in a folder (E02 -> E03 while E03 -> E04), every file goes through a temporary name `<name>.renumber-<stamp>.tmp`. Both steps are manifest rows, so `undo-rename.ps1` walks back through them for any shuffle. Extras are left alone. Tested on a copy of the broken Fred Dibnah layout: apply gives E01-E08, a second run finds all 8 unchanged, and every folder's undo restores the original names. On the real folder (already fixed by hand), the preview shows all 8 unchanged. Test-SeriesRetroRename 166/166 (powershell.exe and pwsh).
- Test-SeriesEpisodeRename 179/179 in Windows PowerShell (new tests: two episodes per disc, title with/without year, a later disc does not count). Test-TheDiscDbLookup's fallback case moved to its own folder, because beside Disc2 (E07-E10) the new rule rightly starts at E11. In pwsh, "overrides from the edit prompt always win" fails, and it fails on the code before this change too. Full suite 26 files pass.
- **A DVD in G: was not seen while D: was ripping.** Real run: Fred Dibnah ripping in D:, a DVD in G: (open in File Explorer), and the run said "D: is busy with another rip, and no other drive holds a DVD or Blu-ray to start." `Win32_CDROMDrive` asks every drive's hardware and waits behind the drive MakeMKV is using. With D: mid-rip it took 13-25 s, so every 5 s call timed out. The drive list came back empty, and the earlier "anything to rip?" check gave up without saying so. New `Get-OpticalDriveMedia` (Load-Config.ps1) lists every optical drive in one `Win32_LogicalDisk` (DriveType 5) call, about 0.3-0.5 s even mid-rip. It returns the same Drive / MediaLoaded / VolumeName fields, and a drive with no disc has no size. `Get-WindowsOpticalDrives`, `Get-DiscVolumeLabel`, `Test-DriveMediaLoaded` and `Get-FreeDiscSummary` now use it. setup.ps1 keeps `Win32_CDROMDrive` (it needs drive model names and never runs mid-rip).
- Checked live with D: ripping, in Windows PowerShell 5.1 and pwsh: both drives listed in under 0.5 s, D: marked busy from the rip log, G: picked as the next drive (DVD-Video), summary Loaded 2 / Busy 1 / Free 1. Test-NoDiscGuard 33/33 (8 new; the last one fails on the old code); full suite 26 files pass.

## 2026-11-27 - Stop When the Drive Is Empty

### Fixed
- **An empty drive went on to title searches.** Real run: no disc in D:, but MakeMKV still listed the drive (it lists drives, not discs), its scan found 0 titles ("Could not parse disc info"), and auto-discovery offered "Search again". A new NO DISC GUARD after the audio CD guard (before discovery, also with `-title`) runs `Get-DriveDiscState`. If Windows reads a disc, it carries on. If Windows says no media is loaded (`Win32_CDROMDrive.MediaLoaded`), it shows "No disc in D: - nothing to rip" with `[R] Retry` / Enter to stop. Otherwise it waits up to 15 s for a disc still spinning up, then shows "Windows cannot read the disc" with `[R] Retry`, `[C] Carry on anyway (let MakeMKV try)` / Enter to stop. Same `-DriveIndex` caveat as the audio CD guard (only when the letter can be trusted).
- **Nothing to rip is now found before the first question.** The same evening a second run asked for the output drive and library, then said "D: is busy with another rip, and no other drive holds a DVD or Blu-ray". A new check runs before the output drive prompt (`Get-FreeDiscSummary` / `Get-NothingToRipMessage` in Load-Config.ps1, Windows only, about 1.5 s, no disc is read). It counts the drives holding a disc, minus the rips running (makemkvcon `mkv` processes, cyanrip drives, live rip-audio.ps1 claims). With nothing free it shows "No disc in any drive - nothing to rip." or "Every disc in a drive (D:) is already being ripped (1 rip running) - nothing new to rip." with `[R] Retry` / Enter to stop. If Windows cannot be asked, the run carries on as before. `RIPDISC_SKIP_DISC_CHECK=1` turns the check off (Test-OutputDriveAndGenre sets it for its real-script runs).
- tests/Test-NoDiscGuard.ps1 25/25 (Windows PowerShell and pwsh); full suite 26 files pass. Checked live: with The Girl With All the Gifts ripping in D: and no other disc, the summary is Loaded 1, Busy 1, Free 0 and gives the "already being ripped" message; the D: disc reads `ok` for the per-drive guard.

## 2026-11-27 - Music Offer Skips Drives a ripaudio Window Has Just Picked

### Fixed
- The music-library offer only treated a drive as busy while cyanrip ran, so it could hand over a drive another rip-audio.ps1 window had just picked (still in its prompts or countdown). New `Get-RipDriveClaimLetters` reads ripaudio's drive claims (`%LOCALAPPDATA%\RipTools\drive-claims\<letter>.claim`, valid while the owner process is alive with the same start time) and the offer treats those drives as busy, like a running rip. Test-AutoVideoDrive 88/88.

## 2026-11-27 - End Screen: Matching Icons, Even Spacing, Coffee at Both Ends

### Changed
- **The end-of-run box (`rip-disc.ps1` and `continue-rip.ps1`) now uses one layout for every section.** Each section has a 4-line ASCII icon in a fixed-width left column, text on the right, the link on its own line behind `>>`, and one blank row between sections. Each tool has its own icon (disc for ripdisc, notes for ripaudio, film strip for Flyweight, speech bubble for Waffley), the same height as the coffee cup and the SiteGround building.
- The coffee ask now appears at the bottom as well as the top (shorter, same cup). Wording, links, the "(affiliate)" disclosure and the tool one-liners are unchanged; colours are unchanged.
- The box is 72 columns wide (was 64) and every row is exactly that width in Windows PowerShell 5.1 and pwsh, including the bottom border. Frame rows are now built by one helper instead of a hand-padded line each.
## 2026-11-26 - End Screen: Clearer "More Free Tools" Links

### Changed
- The "More free tools by me" section of the end-of-rip box (`Show-CoffeeBadge` in `rip-disc.ps1` and `continue-rip.ps1`) was dim grey and easy to miss. Tool names are now bright green, the one-liners light grey, and each link sits on its own line in bright cyan behind a `>>` marker, like the coffee link. Windows Terminal makes the URLs Ctrl+clickable; no escape codes are used, so Windows PowerShell 5.1 and pwsh render the same. Box width unchanged (every line 60 wide).
- Descriptions now say what each tool does for you: ripaudio "Rip audio CDs to FLAC or MP3, fully tagged", Flyweight "Cut, annotate and export YouTube videos", Waffley "Language game: vocab, verbs, typing, speaking" (it is a vocabulary and verb-conjugation game with typing and speech phases, not only colours).
- The coffee box stays first and brightest.

## 2026-11-26 - Summary Tables

### Changed
- "Discovered Metadata" and "Ready to rip" are now two-column ASCII tables (label | value) instead of loose lines (user request). The IMDb link has its own row; empty values are left out; long values wrap within their column; the table fits the console width. Values keep their colors (drive rows and a sanitized name in yellow). New `Split-TableText`, `Format-InfoTable`, `Write-InfoTable` in rip-disc.ps1.
- Tests: new `tests/Test-InfoTable.ps1` 15/15. **Not yet seen on a real rip.**

## 2026-11-26 - Move On to the Next Free Drive While Another Rip Runs

### Fixed
- With a rip running on the default drive (King George on D:, disc:1) and the next disc in F:, a run without `-Drive` asked MakeMKV about D: and timed out after 20 s, because MakeMKV's drive query waits behind a running rip. Earlier second rips only worked because they started within 5 minutes of the first, so they read the cached drive list.
- Now, while another MakeMKV rip runs, the busy drive is found without asking MakeMKV: the running rip's log (`Drive: D:` in the log whose MakeMKV command names that `disc:N` and folder), else the one drive whose volume label matches the rip's title folder. The run moves on to the free drive with a DVD / Blu-ray (asks if several; stops with a clear message if none). `-Drive` naming the busy drive stops at once rather than timing out.
- When every other drive is being ripped and each rip's `disc:N` is known, the free drive's index is the number left over, so MakeMKV is not queried at all. Otherwise the query now waits 60 s (not 20 s) while another rip runs.
- Tests: `Test-AutoVideoDrive.ps1` 84 (22 new). Checked live against the running King George rip: D: busy, F: picked, `disc:0`; the user's real run on F: (Meek's Cutoff) worked.
- Enter now accepts at the "Discovered Metadata" prompt (`[Y] Accept (Enter) / [E] Edit title / [A] Abort`); it used to say "Invalid choice".

## 2026-11-25 - No Leftover Progress Bars During a Rip

### Fixed
- A MakeMKV progress bar line ("Total 21% | Elapsed 6m 18s") stayed on screen as dead text during the 2026-10-29 Jean de Florette retry. `Write-Progress -Completed` already ran after each attempt; the leftover comes from Windows PowerShell 5.1 in Windows Terminal scrolling a copy of the drawn bar into the scrollback when a line is written below it. The rip loop now hides the bar (`Hide-RipProgressBar`) before every console line it writes (operation, action, 10% milestone, MakeMKV output, watchdog warnings); the next progress update draws it again.
- Tests: `Test-MakeMkvProgress.ps1` 23 (7 new; fails on the old code).

## 2026-11-25 - Logo in a Film Strip Frame

### Changed
- The logo's CD (black disc, yellow hub ring and centre hole) now sits in a film strip frame, the same frame as the flyweight project's icon: dark rounded square, white sprocket holes down both sides, yellow (#ffd21f) frame in the middle. `assets/logo.svg`, `logo.png` and `logo.ico` regenerated; README and RipDisc.exe pick it up unchanged.

## 2026-11-25 - Logo

### Added
- Logo: a black CD silhouette with a yellow hub ring and centre hole on a yellow (#FFD400) rounded square. `assets/logo.svg` (source), `assets/logo.png` (512 px, transparent corners) and `assets/logo.ico` (16, 32, 48, 256 px). Shown at the top of the README, and used as RipDisc.exe's icon (`ApplicationIcon` in RipDisc.Cli.csproj).

## 2026-11-25 - No Drive Is Touched Before It Is Known to Be Free

### Fixed
- rip-disc.ps1 woke the default drive (`Test-Path D:\`) first thing, before any check, so with ripaudio ripping D: it touched that busy drive before the music offer moved on to the free G:. The wake now runs after the audio CD / busy checks, and only when the drive is free: not being ripped by ripaudio, and no other MakeMKV running. The disc-type check (volume label, root folders) also skips drives ripaudio is ripping; their type is "Audio CD" without probing. Test-AutoVideoDrive 62 (4 new; the order check fails on the old code).

## 2026-11-24 - [E] Edit at "Ready to rip"; a Year Inside the Title Counts

### Added
- **"Ready to rip" now takes `Enter = start, [E] Edit, [A] Abort`** (was "Press Enter to continue, or Ctrl+C to abort"). Edit asks for each field in turn, with Enter keeping it: title, year (movies; `-` for none), season (series), disc number, extras only (movies), output drive, disc drive. If anything changed, rip-disc.ps1 restarts with those values as parameters (`-title -Year -Disc -Extras -Season -OutputDrive -Drive`, the library switch kept, `-DriveIndex` dropped), so the folder-clash and existing-folder checks run again for the new values. New `Read-ReadyToRipEdit`.

### Fixed
- **A year in the middle of a typed title was not seen**: "Michael Collins (1996)-extras" was asked for its year again and the folder became "Michael Collins (1996)-extras (1996)". `Get-TitleYear` finds `(YYYY)` anywhere (18xx-20xx), and `Get-MediaFolderName` keeps a title that already holds the year as typed.

### Tests
- New tests/Test-ReadyToRipEdit.ps1 12/12; Test-MovieFolderNaming 143/143 (3 new); full suite passes (24 files).

## 2026-11-24 - Disc Label Format Codes, IMDb Retry, Music Library and Timeout Message While Another Rip Runs

### Fixed
- **Disc labels kept mastering codes**, so `MICHAEL_COLLINS_B_16X9LB_PAL_1` was offered as "Michael Collins B 16X9lb Pal 1" and IMDb found nothing. `Clean-DiscName` now drops everything from the first picture-format / TV-standard / region code (`16X9`, `4X3`, `LB`, `WS`, `FS`, `ANA`, `PAL`, `NTSC`, `SECAM`, `R1`-`R8`, `REGION`, `DVD5/9`, `DL`), plus a lone letter or number just before it when two title words remain ("Plan B", "Oceans 11" and a code as the first word are kept).
- **IMDb search with no hits** now retries once with the leading words (up to the first lone letter or word with a digit, else all but the last word). Live: "Michael Collins B 16X9lb Pal 1" -> "michael collins" -> Michael Collins (1996) tt0117039.
- **Picking the Music library while a DVD rip was running went to a MakeMKV drive lookup that timed out** (MakeMKV was busy with the other rip) and never offered ripaudio, because the audio CD pre-check is skipped while MakeMKV runs. The ripaudio offer is now shown in that case too, without probing any drive.
- **The drive-lookup timeout told the user to kill every MakeMKV process**, including a rip in progress (PID 36936, the Michael Collins rip). New `Get-MakeMkvProcessInfo` tells an active rip (its PowerShell still alive) from a leftover: an active one is named ("saving disc:1 to C:\Video\Michael Collins (1996)\Disc1") with "do NOT close it"; `Stop-Process -Id` is offered only for leftovers.

### Tests
- Test-EpisodeNaming 33/33 (8 new), Test-TitleSuggestions 111/111 (5 new), Test-DriveQueryTimeout 40/40 (7 new); full suite passes (23 files).

## 2026-11-22 - Audio CDs Caught Before MakeMKV, Music Library Offers ripaudio, 20 s Drive Lookup with Retry

### Fixed
- Two cold USB drives both holding audio CDs made MakeMKV's `info disc:9999` drive lookup run past its 60 s timeout (it retries "ILLEGAL MODE FOR THIS TRACK" reads on each CD), so the run died before the audio CD guard after the lookup was reached. A new check runs first, from Windows alone (`Get-WindowsOpticalDrives`, `Get-DiscTypeLabel`, `Get-AudioCdShortcutDrive`): with `-Drive`, an audio CD in that drive; without, an audio CD and no DVD / Blu-ray anywhere, goes straight to the ripaudio hand-off. Live on the real drives: 2 s, MakeMKV never started (was a 60 s timeout). Skipped while another MakeMKV is running; the guard after the lookup still covers that.

### Changed
- The audio CD guard is now `Invoke-AudioCdGuard`, shared by both places. It also says when another drive holds an audio CD too, and its `[D]` list offers only DVD / Blu-ray drives (data discs were offered before).
- Startup drive lookup: 20 s per attempt (was 60 s, then exit), with a "waiting for the drive... Ns / 20s" countdown, then `[R] Retry` (Enter) / `[A] Abort`, up to 3 attempts. A cold drive keeps spinning up while we wait, so the retry is usually quick. No retry offer when a leftover makemkvcon is holding the drive. `Wait-ProcessWithTimeout` gained `-OnTick`. The mid-rip re-query after a disconnect keeps its 60 s.

### Added
- Picking a library whose folder name contains "music" (`Test-MusicLibraryFolder`, Load-Config.ps1) offers `[R]` rip the audio CD with rip-audio.ps1 before MakeMKV runs; Enter carries on (a concert DVD / Blu-ray).
- The music-library offer and the audio CD check skip drives ripaudio is already ripping (`Get-CyanripBusyDrives`, from cyanrip's `-d X:` command lines). Found live: with ripaudio ripping D:, the offer still picked D: and ripaudio stopped "D: is busy" although G: held a free audio CD. Now it says "D: is already being ripped by ripaudio" and offers G:; when every audio CD drive is busy it says so and offers no [R].
- MakeMKV drive-list cache (`%TEMP%\makemkv-drive-cache.txt`) is now written only for a real `makemkvcon(64).exe`, and its first line records which makemkvcon wrote it; a cache from another path (or an old one without the line) is ignored (`Read-DriveCache` / `Write-DriveCache`). Found live: a test run against a fake makemkvcon cached "Z: FAKE DRIVE" and the user's next real run failed "Drive D: not found".
- Tests: `Test-AutoVideoDrive.ps1` 48 (27 new), `Test-DriveQueryTimeout.ps1` 33 (17 new).

## 2026-11-01 - Titles Drop ':' Instead of Adding '_'; "[Direct-to-video]"

### Changed
- Folder and file names drop characters Windows cannot use (`\ / : * ? " < > |`) and square brackets instead of turning them into `_`. Each run of them becomes a space and double spaces are collapsed: "Strike Force: The Story of Sukhoi" -> `Strike Force The Story of Sukhoi` (was `Strike Force_ The Story of Sukhoi`), "AC/DC" -> `AC DC`. Round brackets are kept. Same change in `rip-disc.ps1` and `continue-rip.ps1`.
- A title already ripped under the old rule keeps its folder: `Resolve-LegacySafeTitle` (Load-Config.ps1) uses the old `_` name when a folder by it (or `<name> (YYYY)`) exists under Series, the genre folder, the movie folder or the temp root, and none by the new name does. So Disc 2, extras and continue-rip runs land beside Disc 1.
- The pick list shows IMDb's "video" kind as `[Direct-to-video]` (was `[Video]`): IMDb's label for a film released straight to video/DVD rather than in cinemas.
- Tests: `Test-TitleAndDriveSanitization.ps1` 49, `Test-MovieFolderNaming.ps1` 148.

## 2026-11-01 - Year Prompt: Word Order and "Never Ask Again"

### Fixed
- Year prompt: the typed title "The Story of Concorde" got "Concorde: The Untold Story" (2023, a TV mini-series) as a year choice, because both titles share the words "story" and "concorde". `Test-SimilarTitle` now also needs the shared words to come in the same order in both titles. "Scarface" / "Scarface: The World Is Yours" still match.

### Added
- `[N] Never ask again` at the year prompt: saves `askFolderYear: false` in `ripdisc-config.json` (new `Save-ConfigSetting`, keeps every other key) and gives this folder no year. Later rips name folders without a year unless one is found without asking (the title picked from the list, an existing folder, `-Year`). The folder-clash fallback still asks, because it needs a year. `setup.ps1` step 7 asks "Ask for the year when it is not found automatically?" with style 2, keeps the saved choice and can turn it back on.
- Tests: `Test-MovieFolderNaming.ps1` 164 (the Concorde case fails on the old code).

## 2026-11-01 - Rename Manifest: Append to Any Columns, Never Rename Without It

### Fixed
- `rename-series.ps1` / the `-Series` rename on `F:\Series\Silicon Valley\Season 3\Disc1` failed to append to a hand-written `rename-manifest.csv` (extra `IntermediateName`/`Notes` columns: "Cannot append CSV content ... IntermediateName") but renamed the 5 files anyway, so `undo-rename.ps1` had no rows for them, and still printed "Rename manifest: ... (5 row(s))". `Write-RenameManifest` now gives new rows the file's extra columns (empty) and appends; a manifest without `OriginalName`/`NewName` is refused. If the manifest cannot be written, nothing is renamed (result `Failed`, and rename-series.ps1's summary counts the folder as NOT renamed).
- Tests: `Test-SeriesEpisodeRename.ps1` 169 (the new append test fails on the old code with the same error).

## 2026-11-01 - Library Prompt, Library Folders in Setup, Year Prompt Skips Unrelated Matches

### Added
- After the output-drive prompt, `rip-disc.ps1` asks which library on that drive the rip goes into (`Read-LibraryChoice`, Load-Config.ps1). Enter keeps the standard DVDs / Bluray folder. Documentaries / Tutorials / Fitness / Music / Surf set the matching switch, Series sets `-Series`, any other folder becomes `-Genre <folder>`, and `[N]` types a new folder. The choice is carried into the `[D]` restart and the continue-rip command. Not asked when a type switch (-Series, -Documentary, -Genre, -Basketball ...) was given, or when `-OutputDrive` was given.
- `setup.ps1` step 5 (now 7 steps): lists the output drive's folders, ticks the likely libraries, and saves the chosen names as `libraryFolders`. Without it, the rip prompt scans the drive on each run (likely folders first, `[O]` for the rest).
- New `MediaLibraries.ps1` (`Test-LikelyLibraryFolder`, `Get-DriveLibraryCandidates`), shared by Load-Config.ps1 and setup.ps1. A folder is "likely" when it holds video files (loose, or up to two folders down, at most 12 sub-folders checked) or has a library-like name. Checked on the real F: (0.9 s): DVDs, Bluray, Documentaries, Series, Music, Surf, Basketball, TV ... ticked; Payslips, Audiobooks, Exeter Uni Essays, New folder not.
- Tests: new `Test-MediaLibraries.ps1` 37; `Test-MovieFolderNaming.ps1` 140.

### Fixed
- Year prompt: after the title was edited to "Duxford the Second World War Years", it offered six unrelated films ("Gundu", "Apocalypse: The Second World War" ...). It now lists only matches whose title is like the typed one (`Test-SimilarTitle`: a near-miss spelling, all of one title's words in the other, or 60% of words shared), and skips the prompt entirely when none are ("No online title close to ..." - folder without a year; `-Year` still sets one). The folder-clash fallback still asks, since it needs a year. A new `[R]` search is not filtered.
- The `-Basketball` new-folder prompt read "Use F:\? (Y/N/A ...)": `$name?` is a variable name in PowerShell. Now `${name}`.

## 2026-10-31 - rename-series: Offer Season 1 for a Series Folder With Loose Files

### Added
- `rename-series.ps1` on a series folder with no Season / Disc folders but video files directly in it (real case: `C:\Video\Legacy The True Story of the LA Lakers`) no longer stops at "No Season / DiscN folders found". It says the files need a season folder and will be moved into `<Series>\Season 1` as `<Title>-S01-E##` (`-Season N` picks another season). A dry run shows the planned names and moves nothing; `-Apply` asks `Continue as Season 1? [y/N]` (Enter, n or end of input = nothing moved; `-Yes` = yes), moves only the mp4/mkv files (`._` and other files stay), then renames with the usual manifest and undo script.
- Tests: 22 new in `Test-SeriesRetroRename.ps1` (157).

## 2026-10-31 - Existing Folder Table: Two Coloured Lines per Title

### Changed
- The existing-folder comparison now shows each disc title as a pair of lines in different colours: a cyan `DISC` line (number, where the title lives on the disc - `VTS_04 title 1` on a DVD, `playlist 00800.mpls` on a Blu-ray, `MakeMKV title N` from a full scan - and its length), then a magenta `DRIVE` line (the matching file, its length and size) ending in a yellow `ALREADY HAVE? exact length` / `1 s apart`, or a green `NEW - not on the drive`. Files on the drive that match nothing are listed under "On the drive but not on this disc:". When nothing on the disc is new it says so and points at [A]. Shown live with the real Erin Brockovich DVD: 5 pairs, all matched (3 exact, 2 within 1 s).
- `Get-DvdTitleDurations` / `Get-BlurayPlaylistDurations` / `Get-DiscTitleDurations` take `-Detailed` for `{ Seconds; Source }` objects; `Compare-DiscToFolder` takes `-DiscTitles` and records how far apart each match is.

### Added
- Tests: `Test-ExistingFolderCheck.ps1` 41, `Test-DiscoveryScan.ps1` 45.

## 2026-10-31 - Misspelled Disc Labels and Titles Find the Existing Folder

### Fixed
- The Erin Brockovich DVD's label is spelled "Erin Brokovich". The label stayed [1] in the pick list, the year prompt ran the same IMDb search again, and the rip went to a NEW folder `F:\DVDs\Erin Brokovich (2000)` - bypassing `F:\DVDs\Erin Brockovich` and its duplicate check (no table shown). Now:
  - Pick list: a same-name feature film with a year also goes above the label when the names are a letter or two apart, so [1] is "Erin Brockovich (2000)".
  - No exact folder but one spelled almost the same: "There is no folder "Erin Brokovich" ..., but one is spelled almost the same: [1] Erin Brockovich - Use it? (Enter = Yes)". Yes also takes that spelling for the file names; N keeps the typed title. Runs before the duplicate check. Logged.
  - The year prompt reuses the discovery search (cached per search text) instead of searching and listing again.
- Spelling rule (`Test-NearMissTitle`, Load-Config.ps1): case, punctuation, spaces and a leading "the" ignored; then 1 letter for titles of 5-11 letters, 2 for 12+, none under 5; never when the numbers differ (sequels, parts, issues) or one title is the other plus words ("Dumb and Dumber To"). Audited on all 1181 folders on F:: pairs only "Bridge on the River Kwai" / "The Bridge...", "Hitchiker's" / "The Hitchhiker's Guide...", "Ice Age 3 - Dawn..." / "Ice Age 3 Dawn..." (the first draft paired 63, mostly sequels).

### Changed
- Existing-folder check `[O]` now shows the suspected duplicates in File Explorer (one window per folder, the file highlighted) instead of starting them in the media player.
- Output drive prompt shows `(Enter = E)` without the colon.

### Added
- Tests: new `Test-NearMissTitle.ps1` (37); `Test-ExistingFolderCheck.ps1` updated for Explorer (33); `Test-MovieFolderNaming.ps1` loads the new helpers (125).
- Live check 2026-10-31: the comparison table on the real Erin Brockovich DVD showed "5 of 5 title(s) ... already have"; [O] opened the files.

## 2026-10-31 - Existing Folder Check: Suspected Duplicates Before Ripping

### Added
- Before ripping a film (Disc 1, Disc 2+, `-Extras`, genre films; not series) into a title folder that already holds videos, `rip-disc.ps1` shows a table of the disc's titles (lengths from the disc's IFO/MPLS files, or the MakeMKV scan) against the folder's files and its `extras\` (length and size): `ALREADY HAVE?` when a file is within max(3 s, 1%) of a title's length, `new` otherwise, then the folder's files not on this disc, and "N of M titles look like files you already have". Then: Enter = continue as planned, `O` = open the suspected duplicates in the default player (the folder when more than 6), `E` = a different version/edition - rip under `"<title> - <edition>"` (its own folder and file names, e.g. `Erin Brockovich - Blu-ray`), `A` = abort. End of input aborts. Logged in the session log. Trigger: re-ripping Erin Brockovich (already on F: with 4 extras) for its extras would have re-ripped the 2-hour film into `extras\` and added `-1` copies of every extra.
- Runs before the folder-clash guard, so the table is seen before a Disc 1 rip moves to `Title (Year)`.
- Tests: new `Test-ExistingFolderCheck.ps1` (33, incl. the real Erin Brockovich lengths); `Test-MovieFolderNaming.ps1` stubs the check out of its clash-guard tests.

## 2026-10-31 - Ask About Blu-ray Mode When -title Is Given

### Added
- `rip-disc.ps1 -title ...` without `-Bluray` now checks the disc before ripping; when it has a `BDMV` folder it asks "Rip in Blu-ray mode? [Y]es / [N]o (Enter = Yes)" and logs the answer. Before, only the post-rip 8.5 GB size guard caught this, which misses a Blu-ray whose titles are all smaller (TV episodes, short films) - those were encoded in DVD mode with the PGS subtitles burned in. Auto-discovery (no `-title`) still switches Blu-ray on by itself. Skipped with `-DriveIndex` without `-Drive` (letter unknown).
- Tests: `Test-ShouldAskBluray` cases in `Test-DiscoveryScan.ps1` (43 total).

## 2026-10-31 - Fast Auto-Discovery, Scan Progress, "Title (Year)" First, Series Hint From Title Lengths

### Changed
- Auto-discovery (no `-title`) no longer runs MakeMKV's full `info` scan when Windows can give the disc's label and DVD/Blu-ray type (about 1 s instead of minutes; checked live on The Dirty Dozen DVD). The live Windows label is preferred over the MakeMKV drive list, which may be up to 5 minutes old. The full scan still runs with `-DriveIndex` without `-Drive`, or when Windows has no label or type.
- Pick list: when a search finds a feature film with the same name as the disc label and a year, that row goes above the bare label, so Enter picks "The Dirty Dozen (1967)". Same-name TV series, shorts and videos are never moved above the label (Enter must not switch Series mode on by name alone).

### Added
- When the full scan does run it shows a live status: a progress bar with MakeMKV's current operation, elapsed time and titles found, a line per operation change, a "...still scanning" line every 30 s, and a 10-minute limit after which discovery carries on with the label.
- Series hint: title lengths are read straight from `VIDEO_TS\VTS_*_0.IFO` (DVD) or `BDMV\PLAYLIST\*.mpls` (Blu-ray), or from the full scan. At least 3 different lengths of 15-70 min within 15% of each other, with any title over 75 min being a play-all of them (70-130% of their sum), prints "This disc looks like a TV series", moves TV rows to the top of the pick list, and asks "Rip as a TV series?" (Enter = Yes) when a non-TV row is picked. Logged in the session log.
- Tests: new `Test-DiscoveryScan.ps1` (36: robot-line parsing, scan runner against a fake and a hung makemkvcon, IFO/MPLS readers on synthetic files, series rules); `Test-TitleSuggestions.ps1` updated for the new order (106).

### Fixed
- The "Scanning" line showed the disc source twice ("D: (disc:1) (disc:1)").

## 2026-10-29 - Without -Drive, Use the Drive That Holds the DVD; Name Disconnected Drives

### Changed
- `rip-disc.ps1` without `-Drive`: when the configured default drive holds no DVD or Blu-ray (an audio CD, no disc, not in MakeMKV's list) or is busy with another rip, it now uses the one other free drive that does hold one ("D: (Audio CD) has no DVD or Blu-ray - using G: [JEAN_DE_FLORETTE], the only drive with a DVD-Video"), or asks when several do. Before, it always used the default and stopped at the audio-CD prompt. An explicit `-Drive` or `-DriveIndex` is never changed. A busy drive is never queried.

### Added
- When the default drive holds no video disc and nothing better is found, optical drives Windows knows but cannot see now (unplugged, or dropped off a flaky USB hub) are named, e.g. `Not connected ...: HL-DT-ST BD-RE BU40N, HL-DT-ST DVDRAM GP75N (another one)`, with a hint to check the cable or hub. Real case 2026-10-29: two of three drives had dropped off, so no other drive could be offered.
- Tests: new `Test-AutoVideoDrive.ps1` (21).

## 2026-10-29 - Rip Time Stats, Estimated Finish, No Doubled Year, Output Folder in the Summary

### Added
- `rip-stats.ps1`: median / average / typical range and MakeMKV / HandBrake / cyanrip phase times per content type, from every finished session in the ripdisc and ripaudio logs, then each unusually slow rip (above Q3 + 1.5 x IQR for its type) with the reasons the logs give. For albums it also reads cyanrip's own log beside the album (paranoia re-reads and fix-ups, skipped sectors, audio length, drive model). `-JsonPath` writes the data for charts. Read-only.
- `RipStats.ps1`: the shared log parser, dot-sourced by `rip-disc.ps1` and `rip-stats.ps1`.
- `rip-disc.ps1` logs and shows `Estimated finish: ~HH:mm (median of N past <Type> rips ...)` at the start of a rip, from past finished rips of the same type (3 or more needed). Best-effort: any failure only logs "unavailable".
- The "Ready to rip" summary now always shows the full output folder, category included (`Output folder: F:\Surf\Musica Surfica (2008)`), instead of only the folder name when it differed from the title.

### Fixed
- A title that already ends in its year got the year twice: picking "Musica Surfica (2008)" gave the folder `Musica Surfica (2008) (2008)`, and the 2026-10-29 Jean de Florette rip went to `F:\DVDs\Jean de Florette (1986) (1986)`. `Get-MediaFolderName` now replaces a trailing `(YYYY)` instead of adding a second, and with `title-year` naming a title that already carries a year no longer asks which year.
- Tests: new `Test-RipStats.ps1` (29, fixture logs); `Test-MovieFolderNaming.ps1` +6 for the year fix.

## 2026-10-29 - Ask for the Output Drive, Custom Genre Folders, Offline Lookups

### Added
- `rip-disc.ps1` without `-OutputDrive` now asks which drive to use, listing local and removable drives with free space; Enter takes the config's `defaultOutputDrive`. Before, it silently used that default (a Jean de Florette rip went to E: unnoticed). The answer is carried into the continue-rip / ripaudio commands and the `[D]` restart.
- `-Genre <name>` on both scripts: any genre folder (`F:\Basketball\<Title>`), laid out like `-Surf`, also with `-Series`. An unknown switch such as `-Basketball` asks whether to use it as `-Genre Basketball`; N rips into the standard DVDs/Bluray folder, A aborts. A near-miss of a real option (`-Documentry`) is pointed out first. Any other unknown argument stops the script.
- No internet: one quick check (HTTPS to TheDiscDB / IMDb, ~3 s) before the online lookups. Offline, it says "cannot check the title online" once, skips TheDiscDB / TMDb / IMDb (the disc hash is still read), drops `[R] Search again`, and the year prompt only takes a typed year or Enter.

### Fixed
- "Discovered Metadata" said `Type: Movie` for `-Documentary` (and every other genre) runs; it only knew TV Series and Movie. All content-type labels now come from one `Get-ContentTypeLabel`. The output folder was already right.

## 2026-10-29 - Keep Existing Artwork; continue-rip.ps1 Folder Check; DVD and Blu-ray Versions Side by Side

### Fixed
- Step 3 deleted every image in the output folder, so a Disc 2, `-Extras` or `continue-rip.ps1` run into an existing film's folder wiped its Jellyfin artwork (`folder.jpg`, `backdrop.jpg`...). Both scripts now take a snapshot of the images already there (`Get-ImageFileNames`) and only delete images that appeared during the run.
- `continue-rip.ps1` now has the pre-check `rip-disc.ps1` got in #166. When a Disc 1 / documentary-part run would organize into a folder that already holds its main file, it stops before Step 2 with nothing changed (use `-Year`). From Step 3 it asks whether that file is this disc's own, from an interrupted Step 3; Enter or no input stops. Step 3 also has the same guard: it never sweeps into extras beside a Feature it did not confirm.
- Main-file names are version-specific (`Get-FeatureNamePattern`): a DVD run looks for `-Feature`, a `-Bluray` run for `-Feature-BluRay`, a documentary part for `-Part N`. A genre folder can therefore hold the DVD and Blu-ray versions side by side (Jellyfin versions) without either blocking the other. Before, a DVD run into a folder with `-Feature-BluRay` thought its Feature already existed, and the "largest file becomes the Feature" pick could take the other version's file.
- No existing main file (either Feature version, any `-Part N`) is ever picked as this disc's largest file or moved to extras.
- Tests: `Test-MovieFolderNaming.ps1` 119 (Blu-ray / documentary / Step 3 patterns / artwork / continue-rip check, lifted from the real scripts; 15+ fail on the old code). `Test-DocumentaryPartNaming.ps1` updated for the moved exclude line. Full suite 859/859.

## 2026-10-29 - Never Rip a Film Into Another Film's Folder, Never Overwrite an Encode

### Fixed
- A Disc 1 (or documentary part) rip no longer goes into a folder that already holds a `-Feature` (or that `-Part N`). Real case 2026-10-28: Scarface (1932), picked from the list, went into `F:\DVDs\Scarface` (the 1983 film) because an existing same-name folder beat the picked year, and Step 3 then saw "Feature already exists" and moved the new film into `extras`. Now, before anything is ripped, it switches to `Title (Year)` (the picked year, else the year prompt) and stops with nothing ripped if that folder is taken too, or no year is given.
- A picked year's existing `Title (Year)` folder is preferred over a plain same-name folder, so Disc 2 / `-Extras` runs of the 1932 film land beside it.
- HandBrake output names are chosen up front with `Get-UniqueFilePath`: an existing `<name>.mp4` in the output folder gets `-1`, `-2`... instead of being silently overwritten by `-o`. The recovery script uses the same names.
- Step 3 safety net: if a Feature is still found in the folder, the disc's files are left unsorted with a red warning and log line, never swept into `extras`.
- New `Get-ExistingFeatureFile` in `Load-Config.ps1`. `tests/Test-MovieFolderNaming.ps1` now runs the real folder-choice block from `rip-disc.ps1` against temp folders (69 tests; 12 fail on the old code).

### Not changed
- `continue-rip.ps1`: it deliberately treats an existing `<name>.mp4` as already encoded (resume), so its output naming is unchanged.

## 2026-10-28 - Movie Folder Naming: `Title` or `Title (Year)`

### Added
- `setup.ps1` step 6 asks for the movie / genre-film folder style: `Title` (default) or `Title (Year)`. It is saved as `movieFolderNaming` (`title` / `title-year`) in `ripdisc-config.json`; any other value is read as `title`.
- `-Year <YYYY>` on `rip-disc.ps1` and `continue-rip.ps1`. When given, it is always used.
- With `title-year`: the year comes from the auto-discovery pick (if the title was not edited afterwards). Otherwise a prompt lists TMDb/IMDb matches with years, descriptions and links. You can pick a row, type a year, search again or skip; skipping or end of input gives a plain folder and never aborts.
- An existing `<title>` / `<title> (YYYY)` folder is reused when there is exactly one. Disc 2, extras and `continue-rip.ps1` runs therefore land in the folder the first run made. The retry command carries `-Year`.
- Shared helpers in `Load-Config.ps1`: `Get-MovieParentFolder`, `Get-MediaFolderName`, `Find-ExistingMediaFolder`. New `tests/Test-MovieFolderNaming.ps1` (50 tests).

### Not changed
- Series and genre-series folders. An IMDb id in the name (`[imdbid-tt...]`) was left out on purpose: square brackets are PowerShell wildcard characters, and about 20 `-Path` / `-like` uses would need fixing first.

## 2026-10-28 - Title Suggestions From the Disc (TheDiscDB, Disc Label, TMDb, IMDb)

### Added
- Running `rip-disc.ps1` without `-title` now shows one numbered list of suggested titles. The suggestions come from TheDiscDB (exact disc match by content hash, no key), the cleaned disc label, TMDb (with key) and IMDb's search suggestions (no key, unofficial endpoint). Each row shows year, `[Movie]`/`[TV]` and IMDb id when known. The same title from several sources is listed once. The plain disc label never takes on a same-name search hit's year, type or id, and the session log records the pick.
- An audio CD in the chosen drive now stops `rip-disc.ps1` straight after the drive listing. It prints the ripaudio command and offers `[R]` to start `rip-audio.ps1` (when `..\ripaudio` exists) or `[D]` to rip a video disc from another drive. Before, it reached auto-discovery and was offered film titles for the label "Audio CD" (real run, 2026-10-28). "Audio CD" also counts as a generic label now.
- `[D] Use a different drive` in the pick list lists the other non-busy drives that hold a disc, then restarts `rip-disc.ps1` on the chosen one with the same options (`-DriveIndex` dropped). Not available with `-DriveIndex`, where no drive list is built.
- Suggestion lines are just title, year and an unusual kind (`[Short]`, `[Video]`, `[TV series]`...): no `[Movie]`, no IMDb id and no "- IMDb"/"- TMDb" source, since the link line below already shows them. Only `- disc label`, `- exact disc match` (TheDiscDB) and `- typed` are kept. The session log still records the ids.
- Each suggestion has a second line with a short description (TMDb plot, IMDb cast, or "this exact disc" from TheDiscDB) and a link to check it (IMDb page, else TMDb page, else an IMDb title search). The kind is IMDb's own (`Short`, `TV mini-series`, `Video`...), no longer always `Movie`.
- `[R] Search again` in the pick list re-runs TMDb + IMDb with your own text. Found on a real disc: IMDb's popularity-ranked list for "slow dance" left out the 2014 title, and "slow dance 2014" found it.
- With `-title`, the disc label (already read for the drive listing) is compared with the title. A mismatch prints and logs a `NOTE`; there is no prompt and no network call.
- TMDb candidates get IMDb ids via `/{movie|tv}/{id}/external_ids`. The TheDiscDB lookup done during discovery is reused by plain `-Series` naming rather than repeated.
- `tests/Test-TitleSuggestions.ps1` (79 tests, TMDb/IMDb mocked).

### Changed
- `Search-TMDb` (interactive, TMDb only) is replaced by `Get-TMDbTitleCandidates` + `Get-ImdbTitleCandidates` + `Get-DiscTitleCandidates` + `Read-TitleChoice`. Discovery no longer needs MakeMKV's info scan to succeed. If the scan fails, the label from the drive listing and TheDiscDB are still used.

## 2026-10-26 - rip-disc.ps1: Pause and Retry When the Drive Disconnects Mid-Rip

### Added
- Step 1 no longer fails outright when the optical drive disconnects mid-rip (MakeMKV reports `STATUS_DEVICE_NOT_CONNECTED` / "device does not exist"). It beeps, shows a Windows tray notification, sets the window title to `<title> - DRIVE DISCONNECTED`, removes the MKV files that attempt wrote, and asks `[R] Retry / [A] Abort`. R is refused until Windows sees a readable disc in the drive again. In drive-letter mode the MakeMKV `disc:N` index is looked up again with the drive cache cleared, because a replugged USB drive can be renumbered. A retry re-rips the whole disc (MakeMKV cannot resume). Up to 3 attempts; abort, end of input or a third disconnect falls through to the existing failure report. Prompted by a knocked cable ending a Cream documentary rip.
- `tests/Test-DriveDisconnectRetry.ps1` (27 tests): disconnect detection, drive-index lookup from fixture output and a fake `makemkvcon`, and the Retry/Abort prompt.

### Changed
- The two disconnect checks in Step 1's error analysis now share `Test-MakeMkvDriveDisconnected` with the retry loop.

**Not tested with a real drive being unplugged.** The retry loop was run against a fake `makemkvcon` (disconnect then retry with a renumbered drive, abort, three disconnects in a row, `-DriveIndex`). The tray notification and beeps were fired once for real and appeared.

## 2026-10-22 - `-Documentary -Disc N`: Parts Named `<Title>-Part N` in the Title Folder

### Added
- `rip-disc.ps1` / `continue-rip.ps1`: `-Documentary` with an explicitly supplied `-Disc N` (no `-Series`, no `-Extras`) names the disc's largest file `<Title>-Part N` and keeps it in `Documentaries\<Title>\`; other titles go to `extras`. Earlier parts in the folder are never mistaken for the current disc's feature or moved to extras, and a re-run skips an existing Part N. The generated resume command carries `-Disc` even for Part 1.
- `tests/Test-DocumentaryPartNaming.ps1` (30 checks, lifts the real code from both scripts).

### Unchanged
- `-Documentary` without an explicit `-Disc`, `-Documentary -Series`, `-Extras` and all non-documentary rips behave as before. Not implemented in the C# `RipDisc` app. Untested on a real disc.

## 2026-10-21 - rename-series.ps1: `S1` / `S01` Season Folders, Episode Numbers From File Names, `._` Files Ignored

### Added
- Season folders named `<Title> S1`, `<Title> S01` or `S6` are recognised beside `Season N` / `Series N`. Extras from them go to the series-level `Season 0`. Found on `F:\Series\Parks and Recreation`, where `S1`-`S3` and `S6` were skipped and only `Season 4` / `season 5` were processed.
- Episode numbers already in file names (`S04E21`, `S01 Ep02`, `s1.e3`, `S02 Episode 4`, `4x21`) are kept (Source column `Name`). A missing episode now leaves a gap instead of shifting every later number down (Parks S4 has no E20; E21/E22 had become E20/E21). The name's number is ignored and the row flagged when it is for another season, already used, or claimed by two files. Files without a number fill the numbers left free. A named file is never taken for a play-all; one under 60% / over 1.6x the typical length is flagged but keeps its number.

### Fixed
- macOS `._` AppleDouble files (`._Show S04E01.mp4`) are no longer treated as videos. They had been numbered as episodes ahead of the real files.

## 2026-10-11 - watch-drives.ps1: start a rip when a disc is inserted

### Added
- `watch-drives.ps1`: listens for Windows' volume-arrival event (`Win32_VolumeChangeEvent`, no polling, no admin) and opens a new console running `rip-disc.ps1 -Drive X:` when a DVD or Blu-ray is inserted. `rip-disc.ps1` is unchanged and still asks its usual questions in the new window.
- `-Drive` limits it to named drives, `-RipArguments` passes extra arguments to every rip, `-WhatIf` reports without opening anything.
- Audio CDs, data discs and unreadable discs are skipped with a reason. A drive whose rip is still running is not started again. Only one watcher can run at a time.
- `tests/Test-DriveWatcher.ps1` (38 tests).

### Notes
- The new window is started with plain arguments (`-File watch-drives.ps1 -RunRipFor X: -LockPath ...`), never an encoded command. The first draft used `-EncodedCommand`, and AVG's behaviour shield deleted the test file that exercised it and then blocked that file name (`tests\Test-WatchDrives.ps1`) from being created again on this machine.

**Testing status:** 38/38 logic tests pass and the listener starts and registers unelevated. **Not tested with a real disc insertion.**

## 2026-10-10 - Series rename edit prompt: clearer wording

### Changed
- The `[e]dit` option of the series rename confirmation now prints a help block first: type the row number, then a letter (`e` episode, `s` special, `x` extra), with worked examples built from real row numbers (`19s`, `19s 20s`, `19s 20x`, `19x`, `19e`, and a bare `19` to switch episode/extra). Blank input changes nothing. Parsing is unchanged.
- The "a special?" Note hint now names the row: "... - a special? To mark it: [e]dit, then type 19s - check" (was "[e]dit, then Ns - check").
- The "Ignoring '<token>'" message says what is accepted.

## 2026-10-06 (PR #153) - rename-series.ps1: Per-Folder Classification, S00 Specials, `-Disc N` Folders

### Added
- `-MarkSpecial`, `-MarkExtra`, `-MarkEpisode` (wildcards on original names) and the prompt edit codes `2s` / `2x` / `2e`. New Kind `Special`, named `<Title>-S00-E##` in `<Series>\Season 0\`; numbering skips existing S00 files and specials planned by earlier folders in the same run.
- A title at least 1.6x the expected length (TMDb runtime, else the median) is flagged "a special?" but stays an episode, since double episodes look the same by length.
- `-WhatIf` (`SupportsShouldProcess`): always a dry run.
- `<Show>-Disc N` folders are recognised; Disc folders beside exactly one Season folder join that season.
- `undo-rename.ps1` retires a fully undone manifest as `rename-manifest.undone-<stamp>[-n].csv`, so the next apply starts a fresh manifest.

### Changed
- One classification per folder (a Season folder holding files directly is one table even when names carry `Disc N` tokens); only the play-all check still runs per disc. Fixes a lone 4:27 extra becoming an episode.
- Files sort numerically (`(2)` before `(10)`), for live rips as well.
- An explicit `-StartEpisode` wins for the first folder of each season, even over the start suggested from earlier discs.
- EOF at the confirmation prompt now declines (it used to accept).

**Testing status:** 498 tests passed at merge (`Test-SeriesRetroRename` 126+). Run on a real series: F:\Series\Boys From the Black Stuff (Season 0 holds S00-E01 and S01-Extra01; `-Disc 2` S01-E01/E02, `-Disc 3` S01-E04/E05 via `-StartEpisode 4`).

## 2026-10-06 - Extras Folder Renamed `Specials` to `Season 0`

### Changed
- New extras and specials go to `<Series>\Season 0\` instead of `<Series>\Specials\` (user decision, 2026-10-06). Manifest `NewName` is now `..\..\Season 0\<name>` (`..\Season 0\<name>` with no Season or DiscN level). Jellyfin reads `Season 0` as Season 00.
- `undo-rename.ps1` still accepts manifests recorded with `..\Specials\` and legacy `extras\` paths, as well as `Season 0`.
- A re-run reserves extra and special numbers from an existing `Specials` folder and legacy `DiscN\extras\` as well as `Season 0`, so numbers never collide. Existing `Specials` folders are not moved.
- `rename-series.ps1` never treats a `Season 0` folder as a season to rename (it matches the season-folder pattern as season number 0, so it is skipped explicitly).

## 2026-10-05 (continued) - Series Extras Move to `<Series>\Specials\`

### Changed
- Plain `-Series` extras (live rip, `continue-rip.ps1` and `rename-series.ps1`) now go to one `Specials` folder at series level, beside the `Season N` folders, instead of `DiscN\extras\`. Jellyfin ignored the nested `DiscN\extras\` (checked on Silicon Valley S03); a series-level `Specials` folder is read as Season 00.
- Extras are named `<Title>-S##-D#-Extra##[-<TheDiscDB name>]` - the disc part keeps per-disc `Extra##` numbers apart in the shared folder. A Season folder holding files directly (no DiscN) gets no `-D#` part.
- The manifest stays in the Disc folder; an extra's `NewName` is `..\..\Specials\<name>` (`..\Specials\<name>` with no Season or DiscN level), and `NewPath` is the folded full path. Columns unchanged.
- `undo-rename.ps1` accepts exactly those Specials paths plus the old `extras\<name>`, and removes Specials / extras only when emptied (another disc's extras keep Specials in place).
- Already-renamed detection accepts the `-D#-` part; a re-run reserves this disc's numbers from Specials and any numbers in a PR #143-era `DiscN\extras\`.

**Testing status:** full PowerShell suite 411/411 (`Test-SeriesEpisodeRename` 121, `Test-SeriesRetroRename` 46, `Test-TheDiscDbLookup` 79). **Not run against a real rip.** Existing `DiscN\extras\` folders are not migrated.

## 2026-10-05 - Standalone Series Rename Utility (`rename-series.ps1`)

### Added
- `rename-series.ps1` renames series that are already ripped on disk, reusing the live `-Series` rip's logic (`Invoke-SeriesEpisodeRename`): same `<Title>-S##-E##` / `extras\<Title>-S##-Extra##` names, same episode-vs-extra detection (TMDb runtimes / median length / play-all), same confirmation table, `rename-manifest.csv` written before any file moves and `undo-rename.ps1` copied into every folder, never overwrites, already-renamed files left alone.
- Takes a series folder, a Season folder or a single DiscN folder; walks Season then Disc in numeric order and continues episode numbers across discs (from renamed files / manifests on disk, or from the plan itself in a dry run). `-StartEpisode`, `-Title`, `-Season`, `-NoTmdb`, `-Yes`.
- Dry run by default: without `-Apply` it only prints each folder's plan.
- Older rip layouts: season folders named `Series N`, `Season N`, `<anything>-Series N` / ` Series N` / `-Season N` (case-insensitive; title is the parent series folder), `Disc N` folders with a space, and a season folder holding several discs' files with no Disc subfolders - grouped by a `Disc N` token in the file name into one unit per disc (nothing moved), numbering continuing across them, one manifest per folder appended to by each unit so a single undo reverses them all. An existing `extras\` folder is never renamed into or treated as a unit.
- `SeriesRetroRename.ps1` (discovery + orchestration, dot-sourced) and `tests/Test-SeriesRetroRename.ps1` (45 tests, temp folders, injected durations, no drive).

### Changed
- `Invoke-SeriesEpisodeRename` gained `-DryRun` (classify + show the plan, no prompt/manifest/move) and now also returns `Plan` and `DryRun`. Rip behaviour is unchanged.

**Not used:** TheDiscDB (needs the physical disc's hash). **Testing status:** new suite 45/45, existing series/TheDiscDB suites unchanged. **Not run against real media** (only temp-folder fixtures and a temp-folder smoke run of the script).

## 2026-10-04 (continued) - Blu-ray Feature Files Tagged `-BluRay`

### Added
- With `-Bluray`, Step 3 names the main feature `<Title>-Feature-BluRay.<ext>` instead of `<Title>-Feature.<ext>`, so Jellyfin shows which copy is the Blu-ray. Applies to `rip-disc.ps1`, `continue-rip.ps1` and the C# port. DVD rips are unchanged.
- The "feature already exists" check and the disc 2+ "don't move the feature into extras" filter accept both names (`-Feature(-BluRay)?.<ext>`), so re-running Step 3 or ripping a later disc doesn't rename or move a tagged feature.

**Testing status:** 63/63 xUnit tests (new `Bluray_FullRun_TagsFeatureAsBluRay`), all 10 PowerShell test files pass, both scripts parse clean. Not run against a real Blu-ray.

## 2026-10-04 (continued) - C# Port: Core Library Extraction and First Test Project

First step towards a WinForms front end: the C# port is split so a GUI can drive the same pipeline as the console app. PowerShell scripts unchanged.

### Changed
- `RipDisc/` is now a solution (`RipDisc.sln`): `RipDisc.Core` (pipeline, config, queue, error analysis), `RipDisc.Cli` (the console app, still builds `RipDisc.exe`) and `RipDisc.Tests`. `RipDiscApplication` became `RipPipeline` in Core; history is kept through `git mv`
- Core has no console code. All output and every prompt goes through a new `IRipUI` interface (`Write`, `WriteProcessOutput`, `SetStatus`, `Confirm`, `Choose`); `ConsoleRipUI` in the CLI is the console implementation. `Environment.Exit` calls inside the pipeline are gone (results come back as `RipResult.Success` / `Failed` / `Cancelled`)
- Tool paths, the temp root, default drives and drive labels now come from `ripdisc-config.json` (the file the PowerShell scripts already use), found next to the exe or in a parent folder, with the same auto-detection fallbacks as `Load-Config.ps1`. Previously the C# app hard-coded `C:\Program Files (x86)\MakeMKV\makemkvcon64.exe`, `C:\ProgramData\chocolatey\bin\HandBrakeCLI.exe`, `C:\Video` and the drive labels "D: internal" / "G: ASUS external"
- `-drive` / `-outputDrive` default to the config's `defaultInputDrive` / `defaultOutputDrive` (still `D:` / `E:` without a config) and are normalised like `Get-NormalizedDriveLetter` (`F:\` and `F::` become `F:`)
- Prompts: "Press Enter to continue" is now "Start the rip? (Y/n)". Closed or piped-empty input is always "no", at every prompt (same lesson as the 2026-08-11 dry-run incident)
- Ctrl+C: the first press kills the MakeMKV/HandBrake process tree and prints the usual failure summary; a second press exits immediately
- Step 3 no longer changes the process-wide current directory (every operation already used full paths)
- `build.bat` builds the solution; `publish.bat` publishes `RipDisc.Cli`. Executable now under `RipDisc.Cli\bin\...`
- `nuget.config` in `RipDisc/` restores from nuget.org only

### Fixed
- `-processQueue` re-added the job it had just finished: after each job it merged the queue file back in, and the file still held that job, so the next pass found its MKVs already deleted and stopped with "No MKV files found" before encoding the rest. Confirmed by a test that fails with the old merge and passes with the fix

### Added
- `RipDisc.Tests` (xUnit, 62 tests), the repo's first C# tests: MakeMKV error classification (including the device-disconnect vs "0 titles" case from PR #123/#128), drive normalisation, title warnings, path building, config parsing and discovery, the argument parser, console prompts (closed input never consents), queue processing, and end-to-end pipeline runs against fake MakeMKV/HandBrake in a temp folder (movie feature/extras layout, series prefixing, Blu-ray subtitle retry, existing-folder choice, cancellation, output drive not ready, queue mode)
- Smoke-tested the real `RipDisc.exe`: usage on a bad argument, and the start prompt aborting cleanly with stdin closed. **Not run against a disc**

## 2026-10-04 (continued yet again) - MakeMKV Progress Bar, Milestones and ETA

### Added
- MakeMKV now runs with `--progress=-same`, so the long silence after `Saving N titles into directory ...` is replaced by:
  - a PowerShell progress bar (`Write-Progress`) showing total %, current-title %, elapsed time and a linear ETA
  - a timestamped console/log milestone every 10% (`[10:12:44] MakeMKV 30% complete - elapsed 12m 03s, ETA ~28m 10s`)
  - `Current operation:` / `Current action:` lines, printed only when they change
  - a closing `MakeMKV finished after Xm YYs` line
- The bar, ETA and milestones restart when MakeMKV moves to a new operation (disc scan -> saving titles), since MakeMKV restarts its own total at 0
- `tests/Test-MakeMkvProgress.ps1` covers progress-line parsing, duration formatting and ETA maths

### Changed
- Stuck-sector watchdog: progress/status lines are now neutral - they no longer reset the stuck-offset counter (they keep arriving while MakeMKV retries a bad sector, which would otherwise stop the watchdog ever firing), and `Current progress`/`Current operation` no longer mark the rip as started (they also appear while the disc is still being opened, which would disable the pre-rip authentication escape hatch). The rip-started marker is now `Saving N titles` or `Title #`.

**Testing status:** parse-checked; all 9 test files pass. Progress line formats confirmed against the strings in the installed `makemkvcon64.exe` (v1.18.4). Not yet run against a real disc.

## 2026-10-04 (continued again) - Series Extras Subfolder and Non-Interactive Series Naming

### Changed
- Plain `-Series` extras now move into `DiscN\extras\` instead of staying beside the episodes. It uses the same lowercase `extras` folder name movie rips use (`<title>\extras\`), placed inside the folder holding the main content. It is per disc rather than per season because Extra## numbering is per disc (a shared season folder would get two `Extra01`s), concurrent disc rips must not share a folder, and each Disc folder's manifest and undo stay self-contained. The folder is only created when there are extras. TheDiscDB extra names are kept (`extras\<Title>-S##-Extra##-<Name>.ext`)
- `rename-manifest.csv` `NewName` is now the path relative to the Disc folder (`extras\<name>` for extras); `NewPath` is the full path. The columns are unchanged, so older manifests can still be appended to
- `undo-rename.ps1` moves extras back out of `extras\` (Move-Item, never overwriting), removes the `extras` folder if that empties it (kept if it holds anything else), and accepts `extras\` as the only subfolder in `NewName`. Rows pointing elsewhere (`..`, other folders, rooted paths, a path in `OriginalName`) are refused
- Re-running organize reserves the numbers of extras already in `extras\`, so a late file becomes the next `Extra##`

### Added
- `continue-rip.ps1 -Yes` no longer stops at the series prompts. On Disc 2+ it takes the suggested start episode (TheDiscDB's first episode, else the next after earlier discs, else `-StartEpisode`/1, flagged as a guess). It shows the rename table and accepts it as planned. Both choices are logged. `rip-disc.ps1` has no equivalent non-interactive flag, so nothing changed there
- Tests: 21 new in `tests/Test-SeriesEpisodeRename.ps1` (now 109) covering the extras folder, no empty folder, manifest paths, next-disc suggestion, number reservation on re-run, undo round trip and folder clean-up, undo path safety, `-Yes` auto start episode and auto-accept. 6 existing assertions across both series test files updated for the new location

### Known limitation
- The `-Queue` / C# `-processQueue` path still has none of the series naming (no `S##-E##`, extras detection, TheDiscDB, `extras` subfolder, manifest or undo). Porting it is deferred; it is documented in README

## 2026-10-04 (continued) - TheDiscDB Lookup for Series Episode/Extra Mapping

### Added
- Optional [TheDiscDB](https://thediscdb.com) lookup as the first and most authoritative source for plain `-Series` naming. Before the rip, while the disc is still in the drive, `rip-disc.ps1` computes TheDiscDB's content hash from the disc's file listing (MD5 over the sizes of `BDMV\STREAM\*.m2ts` on Blu-ray or `VIDEO_TS\*` on DVD, ordered by name, as little-endian Int64; no file contents read) and queries the public GraphQL API (`https://thediscdb.com/graphql`, no key) for that exact disc
- When the disc is known, Step 3 lines the ripped files up with TheDiscDB's titles by duration in MakeMKV order (an order-preserving alignment, so a different MakeMKV minimum-length setting, the skipped play-all title or near-identical episode lengths don't mis-assign files) and uses the published episode numbers and extras. TheDiscDB episode numbers are reserved so any file it doesn't cover is numbered around them and flagged for checking
- Confirmation table: new Source column (`TheDiscDB`, `TMDb`, `Length`, `You`, `-Extras`); TheDiscDB rows show the episode title in the Note column and TheDiscDB's duration as Expected
- Named extras: extras TheDiscDB identifies keep their published name after the number, made filename-safe and capped at 50 characters: `<Title>-S##-Extra##-<Name>.ext` (e.g. `30 Rock-S01-Extra01-The C Word Deleted Scene.mp4`). Unnamed extras keep `-Extra##`. Already-renamed detection accepts the named form, so re-running organize leaves them alone
- Disc 2+ start-episode prompt defaults to the first episode TheDiscDB lists for the disc when there is a match
- `-NoDiscDb` switch on both scripts. The failure-time `continue-rip.ps1` command carries `-NoDiscDb`, or for series the disc's hash as `-DiscDbHash <hash>` (also written to the session log), since `continue-rip.ps1` never reads the disc. `continue-rip.ps1` accepts both and includes them in its equivalent-command line
- `tests/Test-TheDiscDbLookup.ps1` - 78 tests: content hash (vectors computed independently in Python, Blu-ray and DVD file selection and ordering), mocked lookups (match, no match, GraphQL error, timeout, garbage response, `-NoDiscDb`, malformed hash, no drive), alignment (index drift, near-identical durations, missing durations, nothing matching), classification precedence (prompt edits, `-Extras`, season mismatch, duplicate and taken numbers, unidentified titles), fallback ordering TheDiscDB, then TMDb, then median, extra labels, an end-to-end rename, and the continue-command hand-off

### Fail-soft behaviour
- No match, offline, timeout (8 s), GraphQL error, unreadable disc, `-NoDiscDb`, or `-DriveIndex` without `-Drive` (drive letter unknown, so the wrong disc could be hashed): one line shown and logged, then TMDb runtimes, then the median heuristic, exactly as before. Nothing in the lookup can throw into the rip

## 2026-10-04 - Series Episode Naming, Extras Detection, Rename Manifest and Undo

### Changed
- Plain `-Series` Step 3 (both `rip-disc.ps1` and `continue-rip.ps1`) now renames files to `<Title>-S##-E##.ext` (e.g. `Silicon Valley-S02-E01.mp4`) instead of prefixing the MakeMKV name (`Title-S02-D1-title_t00.mp4`). Files stay in the per-disc `DiscN` folder, so the name carries no disc number. The real extension is kept; the title is the on-disk (sanitised) folder name
- No `-Season`: the season tag falls back to `S01` (folder layout unchanged)
- `-StartEpisode` is now honoured by plain `-Series` (it had been ignored since the March 2026 prefix-only change). Numbering is per disc from `-StartEpisode`, in MakeMKV title order

### Added
- Start-of-run prompt for the starting episode on plain `-Series` Disc 2+ when `-StartEpisode` is omitted, pre-filled from the highest episode on earlier `DiscN` folders (files or manifests). Disc 1 and explicit `-StartEpisode` never prompt. The failure-time `continue-rip.ps1` command now carries `-StartEpisode` whenever it was given or answered (even 1), and `continue-rip.ps1` applies the same prompt rule
- Extras detection: extras are named `<Title>-S##-Extra##.ext` and take no episode number. With a TMDb key, each title is compared with the published runtime of the episode it would become (`/tv/{id}/season/{n}`, within 15% or 3 minutes); under 60% of that runtime is an extra, other mismatches stay episodes but are flagged. Without TMDb data, titles under 60% of the median length are extras. Play-all titles (70-130% of the sum of the others) are always extras. A warning is shown when the disc has more episode-length titles than the season has episodes left. `-Series -Extras` names everything as extras
- TMDb season lookup is optional and fail-soft (no key, no match, offline all fall back to the median heuristic). Auto-discovery's TMDb match id is reused; otherwise a non-interactive `/search/tv` picks an exact-name match or the top result
- Pre-rename confirmation table with actual and expected durations: Enter accepts, `n` leaves files untouched, `e` switches rows between episode and extra
- `rename-manifest.csv` (`OriginalName,NewName,Kind,OriginalPath,NewPath,Timestamp`) written in the Disc folder before any rename; appended on re-runs. Renames never overwrite an existing file, and files already in the final format are left alone with their numbers reserved, so re-running organize after a part-way failure carries on correctly
- `undo-rename.ps1` (repo root, copied next to each manifest): renames everything in a manifest back, newest first, skipping with a warning on missing files or name collisions, with `-WhatIf` support
- `SeriesEpisodes.ps1`: the shared implementation, dot-sourced by both scripts
- `tests/Test-SeriesEpisodeRename.ps1` - 88 tests: name format, start-episode prompt rules and answers, suggestion from earlier discs, continue-command carry-through, classification (median, play-all, TMDb match/short/mismatch/past-season), mocked TMDb lookups, manifest, part-way failure and resume, no-overwrite, confirm/decline/edit, and undo

## 2026-08-31 (continued) - Derive Series/Extras File Prefixes From the Real On-Disk Directory Name

### Fixed
- **Series-mode and Extras-mode file prefixing still built the prefix by interpolating `$safeTitle` as text**, even after the entry above taught `Get-SafeTitle` to trim trailing dots/spaces - so any *other* difference between `$safeTitle` and the real on-disk directory name (not just the specific case that fix covers) would still desync the prefix, the same bug class as "W." by Oliver Stone one level deeper. Movie mode's two prefix branches already avoided this - they read the real name back via `(Get-Item $finalOutputDir).Name` instead of reconstructing it from `$title`/`$safeTitle` (see the 2026-08-24 CLAUDE.md session notes) - Series and Extras just hadn't followed the same pattern.
- Series mode now derives its prefix from `(Get-Item $seriesBaseDir).Name` (the title-level folder `$finalOutputDir`'s Season/Disc subfolders sit under) instead of `"$safeTitle-$seasonTag-$discTag"`. Extras mode now derives it from `(Get-Item $finalOutputDir).Parent.Name` (the extras folder's own parent, since `$finalOutputDir` there already *is* `<title>\extras`) instead of matching/prefixing against `"$safeTitle-*"` directly.
- Verified this doesn't rely on Windows auto-trimming an *intermediate* path segment (a live check found that behaviour is unreliable - trailing-dot/space trimming only applies to a path's final segment during resolution): `Get-SafeTitle` already trims `$safeTitle` before any path is ever built from it, so an untrimmed intermediate segment is never actually constructed in the first place. The fix here is a hardening against other possible mismatches, not a fix for a live intermediate-segment failure.

**Testing status:** `Parser::ParseFile` reports 0 errors on both scripts; UTF-8 BOM confirmed intact. New `tests/Test-PrefixDerivedFromDisk.ps1` (15 tests) - a live filesystem test (not just text/logic) confirming on this actual Windows machine that a directory requested as `"W."` really is created as `"W"` and that `Get-Item`/`.Parent.Name` correctly reads it back, plus a source-inspection regression guard confirming both prefix blocks in both scripts now read from disk rather than interpolating `$safeTitle`. Full suite now 149 tests across 7 files, all passing, no regressions. **Not exercised against a real rip.**

## 2026-08-31 - Trailing-Dot Title Sanitization and Robust Drive-Letter Normalization

### Fixed
- **Trailing dot/space in a title (e.g. "W." by Oliver Stone) broke path-exactness checks.** Windows silently strips a trailing dot or space from the final component of a path when the directory/file is actually created, but `$safeTitle` kept it - so the folder Windows actually created (`W`) didn't match the string the script kept comparing against (`W.`), which could trip later exact-path checks such as the Step 3 working-directory guard (PR #109/#107) on a rip that had actually succeeded. `Get-SafeTitle` now `TrimEnd`s any run of trailing dots/spaces after the existing illegal-character replacement, with an `IsNullOrWhiteSpace` fallback for the theoretical case of a title that's nothing but illegal characters/dots/spaces once sanitized.
- **`-Drive`/`-OutputDrive` colon normalization only recognized an already-correct `"F:"`.** The existing `-match ':$'` check appended a colon unconditionally whenever a value didn't already end in one - so `"F:\"`, `"F::"`, or a value with stray surrounding whitespace produced a malformed drive letter (`"F:\:"`, `"F:::"`) instead of being cleaned up. `Get-NormalizedDriveLetter` now trims whitespace and a trailing backslash, strips any existing trailing colon(s), then appends exactly one.
- Both fixes extracted into shared functions (`Get-SafeTitle`, `Get-NormalizedDriveLetter`) used at every call site in both scripts (previously 4 and 3 duplicated inline sites respectively), so a future fix to either can't silently apply to only some of them.

### Changed
- `rip-disc.ps1`: `$safeTitle` is now computed before the "Ready to rip" confirmation prompt (it was previously computed afterward, in the CONFIGURATION section) and a `Folder/file name will be sanitized to: "..."` line is shown whenever it differs from the raw title, so a bad sanitization can be caught and aborted before anything is written to disk. `continue-rip.ps1` already computed `$safeTitle` ahead of its own confirmation prompt; it gained the same visible notice line.

**Testing status:** `Parser::ParseFile` reports 0 errors on both scripts; UTF-8 BOM confirmed intact on raw bytes. New `tests/Test-TitleAndDriveSanitization.ps1` (39 tests) exercises both real function bodies (lifted via the AST, same pattern as the rest of `tests/`) against illegal-character replacement, the trailing-dot/space case, degenerate all-illegal-character input, and drive-letter normalization edge cases (bare letter, trailing backslash, doubled colon, whitespace, case). Full suite now 134 tests across 6 files, all passing, no regressions. **Not exercised against a real rip or a real disc titled "W."** - the fix is verified at the function-logic level only.

## 2026-08-31 - Fix Renaming for Titles Ending in a Period (e.g. "W.")

### Fixed
- Reported bug: ripping "W." (Oliver Stone's 2008 film) caused a renaming issue affecting many files in the output directory.
- Root cause: `$safeTitle` (`rip-disc.ps1`, `continue-rip.ps1`) sanitized filesystem-illegal characters (`\/:*?"<>|`) but never stripped a trailing `.` or space. Windows silently drops a trailing period/space from the last component of a path when the directory/file is actually created (`New-Item`, `.NET`'s `Directory.CreateDirectory`, etc. all normalize this away) - so `-title "W."` produces a folder literally named `W` on disk, while every script variable built from `$safeTitle` still holds `"W."` with the dot.
- That mismatch only bites the code paths that compare/build filenames from the literal `$safeTitle` string instead of reading the real on-disk name back with `Get-Item` - notably the Extras-disc prefixing block and the Series-mode prefix in both scripts. There, the existing underscore-to-hyphen double-prefix guard (added in PR #70/#71) stopped matching (`"W._*"` never matches an on-disk file named `W_t00.mp4`), so every file fell through to the un-guarded branch and got double-prefixed (e.g. `W.-W_t00.mp4`) - the exact bug class PR #70/#71 was written to prevent, reintroduced by the extra dot. Same root cause as PR #131's slash-in-title fix, for a different character.
- Fix: `$safeTitle` now also `.TrimEnd('.', ' ')`s the sanitized title, in all four occurrences (`rip-disc.ps1:1151`, `:2204`; `continue-rip.ps1:639`, `:1166`).
- New `tests/Test-TitleSanitization.ps1` - extracts the real `$safeTitle` expression from both scripts (asserts all four occurrences stay identical) and evaluates it against sample titles, including `"W."`, `"W.."`, a trailing space, and the existing slash/colon/asterisk cases from PR #131.

> **Superseded by PR #138 (same day).** The inline `.TrimEnd('.', ' ')` described above now lives inside the shared `Get-SafeTitle` function, and `tests/Test-TitleSanitization.ps1` **no longer exists** - it scraped the `$safeTitle = ...` expression text and evaluated it with `Invoke-Expression`, which cannot work once the logic is a function call. Its cases (including `"W."`, `"W.."` and the trailing-space and PR #131 cases) are all covered by `tests/Test-TitleAndDriveSanitization.ps1`, which AST-extracts the real function body instead. The fix itself is unchanged in behaviour - only where it lives. This entry is kept as-is because it is accurate history of what shipped at the time.

**Testing status:** `pwsh` (PowerShell 7.4.6) installed into this session specifically to verify this fix - the first time this repo's tests have actually been executed rather than just parse-checked from a non-Windows environment. `Parser::ParseFile` reports 0 errors on both scripts; UTF-8 BOM confirmed intact. Full `tests/` suite run: 90/90 passing across all 6 files (27 + 11 + 25 + 16 + 11, plus `Test-DriveQueryTimeout.ps1`'s `Select-MatchedDrive` cases), including the new `Test-TitleSanitization.ps1` (11/11). `Test-DriveQueryTimeout.ps1`'s `Wait-ProcessWithTimeout` cases fail in this Linux sandbox because they spawn `powershell.exe` (Windows-only) - confirmed this failure is pre-existing on `main`, unrelated to this change. One bug caught by this run before it shipped: the test's own `$distinct = $allExprs | Select-Object -Unique` collapsed to a bare string (not a 1-element array) since only one unique value ever comes back, so `$distinct[0]` was indexing into the string's *characters* instead of the array - fixed with `@(...)`. Not exercised against a real Windows rip - the fix is reasoned from documented Windows path-normalization behavior (trailing dots/spaces are dropped from path components by the Win32 file APIs unless the `\\?\` prefix is used), and Linux's filesystem does not reproduce that quirk, so an actual "W." disc rip on Windows is still the real-world confirmation this needs.

## 2026-08-29 (continued again) - Show Disc Type in the Drive Listing

### Added
- **Every non-busy drive in `rip-disc.ps1`'s `MakeMKV drives:` listing now shows what's actually in it** - `Audio CD`, `Blu-ray`, `DVD-Video`, or a capacity-based guess for a plain data disc (`Data disc (CD-ROM-sized)` etc.) - determined independently of MakeMKV. Direct follow-up to the SCSI-misdiagnosis fix above: that fix explains a *failure* honestly after the fact, this shows the disc type *before* a rip starts, so a wrong disc (the exact "audio CD instead of the movie DVD" mix-up from the Batman Forever incident) is visible at a glance rather than only discovered after MakeMKV fails on it.
- New `Get-DiscTypeLabel` helper: Audio CD via the generic literal volume label Windows always reports for CDDA (reuses `Get-DiscVolumeLabel`'s existing bounded WMI query rather than repeating it); Blu-ray via a `BDMV` folder at the disc root; DVD-Video via a `VIDEO_TS` folder; otherwise a data disc, with a rough CD/DVD/BD-ROM size guess from `[System.IO.DriveInfo].TotalSize` - explicitly labelled as a guess, not a guarantee, since a near-empty or multi-session disc can mislead a capacity-only heuristic.
- Skipped for busy drives (never query one mid-rip, consistent with existing drive-listing behaviour elsewhere in the same loop).
- The `ILLEGAL MODE FOR THIS TRACK` message added in the fix above now reuses this same helper instead of its own inline `Get-Volume` check, so there's one shared place that knows how to tell an audio CD apart from a video disc.
- README.md: new Features bullet, a new paragraph under "Error Handling", and a Feature Parity table row (PowerShell only, not ported to C#).

**Testing status:** `Parser::ParseFile` reports 0 errors; UTF-8 BOM confirmed intact on raw bytes; added lines confirmed ASCII-only. Not exercised against real drives with a mix of disc types in them - the BDMV/VIDEO_TS folder checks and the capacity-based data-disc guess have not been verified against actual Blu-ray, DVD-Video, or data discs, only reasoned about from known disc-format conventions.

## 2026-08-29 (continued) - Stop Misdiagnosing Every SCSI Read Failure as CSS

### Fixed
- Live incident: ripping "Batman Forever" off a Blu-ray drive failed at Step 1 with `Scsi error - ILLEGAL REQUEST:ILLEGAL MODE FOR THIS TRACK`, and the script reported `Disc copy protection (CSS) prevented reading ... check that MakeMKV has a valid licence key`. That diagnosis can't have been right regardless of the real cause - CSS is a DVD-only encryption scheme and doesn't apply to Blu-ray at all (which uses AACS/BD+ instead).
- Root cause: the `Failed to open disc` branch's CSS check matched `"SCRAMBLED SECTOR WITHOUT AUTHENTICATION|ILLEGAL MODE FOR THIS TRACK|Scsi error"`. Bare `Scsi error` is not CSS-specific - it's the prefix MakeMKV puts on essentially every SCSI-level read failure (dirty disc, damaged media, wrong disc type, drive firmware quirk, or genuine protection), so this branch fired - and confidently told the user it was a CSS licence-key problem - for almost any hardware-level failure that reached "Failed to open disc".
- Fix: `Scsi error` removed from the match entirely. `SCRAMBLED SECTOR WITHOUT AUTHENTICATION` remains the one signature treated as genuinely CSS-specific (same text the separate standalone CSS branch above it already keys on). `ILLEGAL MODE FOR THIS TRACK` gets its own branch now, worded honestly as "can mean copy protection (CSS on DVD, AACS/BD+ on Blu-ray), a dirty or damaged disc, or an incompatible disc/drive combination" instead of asserted as CSS specifically.
- Scoped to `rip-disc.ps1` only - `continue-rip.ps1` never calls MakeMKV or reads a disc, so it never had this code path; the C# implementation's equivalent error analysis has no matching CSS/ILLEGAL-MODE branch at all, so there's nothing to port there either.

**Testing status:** `Parser::ParseFile` reports 0 errors; UTF-8 BOM confirmed intact on raw bytes; added lines confirmed ASCII-only. Not re-tested against the actual Batman Forever disc or any other real failure - the fix changes only the diagnostic message shown, not any control flow, so it will first prove itself wording-wise on the next real occurrence of either signature.

## 2026-08-29 - eBay Sold-Price Check

### Added
- New `-CheckEbayPrice` switch on `rip-disc.ps1` - prints a clickable eBay UK sold-listings search URL for the ripped title in the FILE SUMMARY, so you can check what the physical disc might be worth. Direct user request, ported straight over from the same feature added to the sibling `ripaudio` project earlier the same day.
- New `Get-EbaySoldListingsUrl` helper builds `https://www.ebay.co.uk/sch/i.html` with `_nkw=<title> <DVD|Blu-ray>[ Season N]` (URL-encoded via `[System.Web.HttpUtility]::UrlEncode`, newly loaded for this), `_sacat=0`, `_from=R40`, `LH_BIN=1` (Buy It Now only), `LH_ItemCondition=4` (Very Good or better), `LH_PrefLoc=1` (UK only), `rt=nc`, `LH_Sold=1` (sold listings only) - the same filter combination as `ripaudio`'s version. The format word (`DVD` vs `Blu-ray`) follows `-Bluray`; `-Series -Season N` appends `Season N` to the query.
- Off by default - a convenience for deciding what to do with a physical disc after ripping it, not part of the rip pipeline itself. Only wired into `rip-disc.ps1`'s main completion path, not the `-Queue` "job queued" summary (nothing has been ripped yet at that point) and not `continue-rip.ps1` (not carried over in this pass).
- README.md: new Features bullet, `-checkEbayPrice` usage-block entry and example, and a Feature Parity table row (PowerShell only - not ported to C#).

**Testing status:** `Parser::ParseFile` reports 0 errors; UTF-8 BOM confirmed intact by inspecting raw file bytes; all added lines confirmed ASCII-only. The URL-construction logic was verified standalone against three cases (a Blu-ray movie, a series with a season number, a plain DVD movie), producing correctly `+`-encoded query strings matching the `ripaudio` version's format. **Not exercised through an actual `rip-disc.ps1` run** - nobody has seen the FILE SUMMARY line render or opened the resulting URL in a browser to confirm eBay honours all four filters.

## 2026-08-26 (yet again, once more) - Sanitize Title Before Building Any Path

### Fixed
- Live incident: `rip-disc.ps1 -title "The Arena Hawaii 05/06 Highlight Reel - ASL" -Documentary` failed continuously with `Add-Content : Could not find a part of the path 'C:\Video\logs\The Arena Hawaii 05\06 Highlight Reel - ASL_disc1_...log'`. Root cause: `$title` was used raw everywhere a path or filename got built, and Windows treats `/` exactly like `\` — a `/` inside the title silently turned one intended folder into two nested ones (`...\The Arena Hawaii 05\06 Highlight Reel - ASL\`), and broke `Write-Log`'s `Add-Content` outright since only the outer directory had been created.
- Not fatal to the rip itself — MakeMKV and HandBrake both completed regardless, and `New-Item -ItemType Directory` creates the full nested path automatically — but the final output landed in the wrong nested location, file-prefixing in Step 3 would have used only the innermost folder name as the prefix (silently dropping everything before the `/`), and no session log was written for the run at all.
- A `$safeTitle` sanitizer (`-replace '[\\/:*?"<>|]', '_'`) already existed in both scripts, but only for the recovery-script filename — defined far too late to help `$finalOutputDir`, `$makemkvOutputDir`, or the log file path, all of which are built earlier. Moved the sanitization to the top of the `CONFIGURATION` section in both scripts, immediately after `$title` is finalized, and switched every path/filename-building use of `$title` to `$safeTitle`: `$makemkvOutputDir` (all 3 branches), every `$finalOutputDir` branch (genre, genre-series, series, Blu-ray, DVD), `$script:LogFile`, the series-mode `$prefix`, and the extras-mode prefix-matching block. Display-only uses of `$title` (console output, log message text, window title, TMDb lookups) are deliberately untouched, so the user still sees their real title everywhere it's shown, not the sanitized form.
- Movie-mode's main-feature-disc prefixing needed no change — it already reads the prefix back from the real directory (`(Get-Item $finalOutputDir).Name`) rather than reconstructing it from `$title`, so it self-corrects now that `$finalOutputDir` itself is built from `$safeTitle`.

**Testing status:** `Parser::ParseFile` reports 0 errors on both scripts; UTF-8 BOM confirmed intact by inspecting raw file bytes. Full existing test suite re-run: 95/95 passing, no regressions. Not yet re-exercised against a real disc with a slash-containing title — the live incident's rip was left running rather than interrupted, so this fix will first prove itself on the next affected title.

## 2026-08-26 (continued yet again) - Widen the File-Lock Retry Window on Rename/Move

### Fixed
- Live incident: `rip-disc.ps1`'s Step 3 organize failed on "Coast Video Magazine No. 2" — 3 of 4 encoded files renamed fine, but the 4th (`D3_t03.mp4`, the most recently written) stayed locked through the full retry window and the step aborted with `The process cannot access the file because it is being used by another process.` MakeMKV and HandBrake had both already completed successfully; nothing was lost, the file just never got renamed.
- Root cause: the existing safety margin (a 3s post-encode pause, then 5 rename attempts 3s apart) totals 15s, which wasn't enough here — the pattern (only the last-written file affected) points at something like Windows Defender's real-time scan grabbing the file the moment HandBrake releases it, which can hold it well past 15s under load.
- Widened `$maxRetries`/`$retryDelay` from `5`/`3` to `10`/`5` (50s worst case instead of 15s) at all 12 call sites across both scripts — 6 rename/move sites each in `rip-disc.ps1` and `continue-rip.ps1`, all copy-pasted from the same original pattern (PR #24) and updated uniformly rather than special-casing the one that failed tonight.
- Not a structural fix — the 12-way duplication itself is untouched (extracting a shared retry helper would be a larger, separate change); this is a targeted widening of the existing pattern.

**Testing status:** `Parser::ParseFile` reports 0 errors on both scripts; UTF-8 BOM confirmed intact (verified by inspecting raw file bytes, not just re-decoding — an early draft of this fix accidentally wrote a second BOM into both files by decoding without stripping the first one, caught before commit). Full existing test suite re-run: 95/95 passing across all 5 files, no regressions. Not yet re-exercised against a real disc under AV load — the underlying trigger (Defender scanning a freshly-closed large file) can't be reliably reproduced on demand.

## 2026-08-26 (continued again) - Test Coverage and C# Port for the Drive-Query Hang Fixes

### Added
- `tests/Test-DriveQueryTimeout.ps1` — 16 tests covering the two genuinely pure/reusable pieces of the drive-query hang fixes below, extracted into named functions specifically so they could be tested (they were previously inline in the main script body):
  - `Select-MatchedDrive` (new function) — the duplicate-drive-index selection logic from the earlier fix, tested against a fixture reproducing the exact live scenario (two `DRV:` entries sharing the same index, one by drive letter, one by raw device path)
  - `Wait-ProcessWithTimeout` (new function) — the process-timeout-and-kill mechanic, tested against real short-lived child processes (a fast-exiting one, and one simulating a hang via `Start-Sleep`) rather than mocked, since it's inherently a real-process integration point
  - `rip-disc.ps1`'s inline drive-matching and timeout-polling code now calls these two functions instead of duplicating the logic inline - a behaviour-preserving refactor, verified by re-running the full existing 79-test suite (all still passing) before and after
- Ported the equivalent of the "misleading no-disc-detected message" fix (see the 2026-08-26 entry below, PR #123) to the C# implementation (`RipDisc/RipDisc/RipDiscApplication.cs`) - the exact same `.Contains("0 titles")` overmatch bug existed there too, in `AnalyzeMakeMKVNoFilesError`. Added the same higher-priority device-disconnect check (`STATUS_DEVICE_NOT_CONNECTED` / "does not exist") ahead of the narrowed "no valid title" check, in both `AnalyzeMakeMKVError` and `AnalyzeMakeMKVNoFilesError`
- Added a 4-hour safety-net timeout to the C# implementation's MakeMKV rip call, via a new optional `timeoutSeconds`/`timeoutStepLabel` parameter pair on `ExecuteProcess` (defaults to unbounded - the two HandBrake call sites are unaffected). This is *not* a literal port of the PowerShell drive-query timeout: the C# app has no equivalent short drive-enumeration call to begin with (it goes straight to `dev:{driveLetter}` or `disc:{DriveIndex}`, unlike the PowerShell version's `-r info disc:9999` step), so there was nothing to attach a short timeout to. Instead this guards the one call site that actually shares the underlying risk - a hung/disconnected drive during the real rip - with a timeout generous enough to never interrupt a legitimate rip
- README Feature Parity table updated to reflect both ports accurately, including a new row distinguishing the two different hang-protection *mechanisms* (PowerShell's existing stuck-sector pattern detection vs. C#'s new flat safety-net timeout) rather than claiming a false 1:1 match

## 2026-08-26 (continued) - Drive-Query Hang: Root Cause, Timeout, and Diagnostics

### Fixed
- `Get-DiscVolumeLabel`'s `Get-CimInstance Win32_CDROMDrive` call in `rip-disc.ps1` could hang for minutes (found live: a USB DVD drive that had started disconnecting mid-rip made WMI's drive enumeration stall) even when the run targeted a completely different, healthy drive - this call enumerates every CD-ROM drive on the system, not just the target one. Added `-OperationTimeoutSec 5`, bounding it to a few seconds; the existing `catch` already treats a failed lookup as non-fatal (episode-naming convenience only), so a timeout now degrades gracefully instead of hanging the whole script
- The "MakeMKV drives:" listing and the "Using disc:N (...)" confirmation could show a drive's name doubled up (e.g. "GP75N ... GP75N ...") and mark two different listed drives with `<--` at once. Root cause: a drive that reconnects mid-session can appear in MakeMKV's own drive list twice under the same `disc:N` index - once keyed by drive letter, once by raw device path (e.g. `\Device\CdRom3`) - so matching by index alone silently produced a 2-element array, and PowerShell's string interpolation joined both `.Name` values with a space. Both the confirmation-line lookup and the `<--` marker now also require the drive letter to match, not just the index
- The real cause of the live hang the two fixes above were chasing: `& $makemkvconPath -r info disc:9999 2>&1` had no timeout mechanism at all. MakeMKV's own drive-enumeration query can hang indefinitely when a physical drive is malfunctioning (confirmed live: 5+ minutes and counting on a USB DVD drive that had started dropping connection) - this happens *before* either of the fixes above ever run, so neither could help. Replaced the bare `&` call with a real `System.Diagnostics.Process`, polled with a hard timeout; on timeout the process is killed and a clear error is shown instead of hanging forever. Verified both the timeout-and-kill path and the normal-output path against synthetic child processes before shipping
  - Follow-up, same day: the initial 30s timeout was too short - live evidence showed a legitimate (not stuck) query on a USB drive spinning up from idle taking ~30-35s to succeed on its own, so a 30s cutoff was killing queries that would otherwise have worked. Raised to 60s
  - The timeout error message was also too thin (no log file exists yet at this point in the script - logging only starts once a drive is identified - and no retry guidance was given). It now explicitly says why there's no log for this failure, checks for and reports any *other* `makemkvcon`/`makemkvcon64` process still running (a Ctrl+C'd earlier rip does not kill its own MakeMKV child process, which can then hold the drive exclusively and cause this exact symptom on the next attempt), and lists concrete retry options (`Stop-Process` the leftover, just retry, or use `-DriveIndex` to skip the lookup entirely)

**Testing status:** a subsequent rip attempt against the same drive completed successfully after the 60s/diagnostics change (#126) shipped - the hang did not recur. That is one successful run after several same-session fix iterations on live, flaky hardware; treat as encouraging, not as confirmation the hang is fully resolved. See `CLAUDE.md` session notes for the full incident chain and what still needs follow-up.

## 2026-08-26

### Added
- On failure, `rip-disc.ps1` now prints a ready-to-paste `continue-rip.ps1` command under `--- RETRY WITH continue-rip.ps1 ---`, reformatted from this run's own inputs
  - New `Get-ContinueRipCommand` function maps the earliest incomplete step to `continue-rip.ps1`'s `-FromStep` (`handbrake`/`organize`/`open`) and carries over `-title`, `-Series`/`-Season`/`-Disc`, genre flags, `-StartEpisode`, `-EpisodeNames`, `-NoSound`, and (only when explicitly passed) `-OutputDrive`; values matching `continue-rip.ps1`'s own defaults are omitted to keep the command short
  - Returns `$null`, and prints nothing, when Step 1 (the MakeMKV rip) itself never completed — `continue-rip.ps1` resumes AFTER that step, so there is nothing for it to work with
  - Titles/episode names containing a literal double quote are escaped (`` ` " ``) so the printed command still parses as a single argument when pasted back into PowerShell

### Fixed
- Genre-series episode naming (and the "MakeMKV drives:" listing) could use a stale disc label after swapping discs in the same drive within the drive-lookup cache's 5-minute TTL — the cached MakeMKV `DRV:` line, not the disc actually in the drive, was shown and used to name episodes
  - The target drive's entry now prefers a live, per-drive-letter Windows volume-label query (`Get-DiscVolumeLabel`, already used elsewhere as a fallback) over the cached MakeMKV name, so a disc swap is reflected immediately without re-enumerating every drive
  - Scoped to the one matched drive only, so the existing cache (and the slow full `disc:9999` re-query it exists to avoid) is untouched for every other drive
  - Only applies when `-DriveIndex` is not used — that path has no drive letter to query and already had no label available (documented pre-existing limitation)

### Changed
- Dropped a redundant `-and $DriveIndex -lt 0` condition from the disc-label live-query guard added above — the surrounding branch only ever runs when `$DriveIndex` is unset, so the check was always true and added nothing (cosmetic follow-up, same run's PR review)

### Added
- `tests/Test-ContinueRipCommand.ps1` — 11 tests for `Get-ContinueRipCommand`, promoting the ad hoc verification from the retry-suggestion work above into a committed, re-runnable suite (AST-extracted from `rip-disc.ps1`, same technique as the other `tests/*.ps1` files). Covers step-to-`-FromStep` mapping, the step-1-unresolved `$null` case, default-value omission, non-default value carry-through and ordering, and quote escaping in `-title`/`-EpisodeNames`

## 2026-08-25

### Added
- `-NoSound` parameter in `rip-disc.ps1` and `continue-rip.ps1` — skips the completion fanfare (`[Console]::Beep` melody) played at the end of a run (both the normal completion path and, in `rip-disc.ps1`, the `-Queue` completion path)
- `-NoEject` parameter in `rip-disc.ps1` — skips ejecting the disc after the MakeMKV rip completes, leaving it in the drive
  - `continue-rip.ps1` also accepts `-NoEject` for command-line compatibility (so a failed `rip-disc.ps1` command can be pasted there unchanged), but ignores it — it resumes after the rip step and never ejects, the same treatment already given to `-Drive`/`-DriveIndex`

**Testing status:** Parse-checked only (`[System.Management.Automation.Language.Parser]::ParseFile` reports 0 errors on both scripts) and the UTF-8 BOM was verified intact after editing. Not runtime-tested against a real disc.

## 2026-08-24

### Added
- Closing session-log reminder in `rip-disc.ps1` and `continue-rip.ps1` — both scripts now end with a `--- SESSION LOG ---` section pointing at the log they just wrote
  - Two new functions per script, `Format-TerminalLink` and `Show-LogFileReminder`, called as the last output on the success path and from `Stop-WithError` on the failure path
  - The literal path is always printed so it can be copied or pasted regardless of terminal; the containing folder and a `notepad "<path>"` hint are printed alongside it
  - `Format-TerminalLink` wraps the path in an OSC 8 hyperlink so it is clickable, but only when the host is known to support one (`$env:WT_SESSION` for Windows Terminal, `$env:TERM_PROGRAM -eq 'vscode'`). Detection is opt-in rather than assumed because legacy conhost renders the escape sequence as visible garbage; unrecognised hosts get plain text
  - ESC is built as `[char]27` — PS 5.1 has no `` "`e" `` escape
  - The log path is chosen up front, before anything is written to it, so when the file does not exist the reminder says so plainly rather than pointing at a missing file
  - Both functions are duplicated verbatim across the two scripts, matching the existing pattern in this repo
- `tests/Test-LogFileReminder.ps1` — 16 tests covering terminal capability detection, `file://` URI construction (including percent-encoded spaces), and the reminder's output
  - Extracts the real function bodies from both scripts via the PowerShell AST parser, so it exercises shipped code rather than a copy, and asserts the two scripts' copies stay identical
- Documentary / genre series mode in `rip-disc.ps1` and `continue-rip.ps1` — for multi-disc box sets that belong in a genre folder rather than `Series\`
  - Combine `-Series` with any genre flag (`-Documentary`, `-Tutorial`, `-Fitness`, `-Music`, `-Surf`) to activate it; plain `-Series` and plain genre flags are unaffected
  - Reuses `-Series`' existing per-disc isolation and composite mega-file detection rather than adding a parallel system
  - Every MKV on the disc is treated as an episode of equal standing (no Feature/extras split) and renamed `<title>-E##.mp4` (or `<title>-S##E##.mp4` with `-Season`)
  - Episodes are moved out of the per-disc `Disc$Disc` subfolder into a single shared title folder, and the emptied `Disc$Disc` folder is removed — unlike plain `-Series` mode, which leaves episodes nested in `Disc$Disc` permanently
  - Episode numbering carries across sessions automatically: `-StartEpisode` is now optional and, when omitted, is auto-detected from the highest existing episode file already in the destination folder
  - `-StartEpisode` still works as an explicit override
- Episode names for genre series, so a box set lands as `<title> - S01E04 - <Episode Name>.mp4` (Jellyfin's documented pattern) rather than bare numbering
  - Titles are taken from the disc's own volume label, normalised through the existing `Clean-DiscName` (underscores to spaces, whitespace collapsed, title case) — `WARMING_BY_THE_DEVILS_FIRE` becomes `Warming By The Devils Fire`
  - Only applied when a disc holds exactly one episode; one label cannot name several files. Generic labels (`DVD_VIDEO`, `UNTITLED`, and similar) are rejected
  - New `-EpisodeNames` parameter in both scripts always overrides the label, and is the only option for a disc yielding multiple episodes. Episodes with no name keep the existing `<title>-E##.ext` shape
  - `Get-DiscVolumeLabel` falls back to Windows for the drive letter when MakeMKV reports no label (reproducible on the USB DVD units here). No label is available under `-DriveIndex` (the drive list is skipped) or in `continue-rip.ps1` (it never reads the disc), so `-EpisodeNames` is required there
- `tests/Test-EpisodeNaming.ps1` — the first committed, re-runnable test suite in this repo (25 tests). It lifts the real function bodies and the real regex out of both scripts with the PowerShell AST parser, so the tests cannot drift from the shipped code without failing, and asserts the shared logic is identical across `rip-disc.ps1` and `continue-rip.ps1`

### Fixed
- `(... | Measure-Object -Maximum).Maximum` returns a `Double` in Windows PowerShell 5.1 even for all-integer input, which throws `FormatException` against the `"D2"` format specifier used to build episode numbers — caught by the new logic unit tests before it could hit a real rip; fixed with an explicit `[int]` cast in both scripts
- `Resolve-EpisodeNames` returned a one-element array for a single-episode disc, which PowerShell unrolls to a bare string on return — the caller's `[0]` then indexed the *string* and yielded its first character as the episode name, misnaming every single-episode disc. Fixed with the unary comma (`return ,$names`) and `@()` at the call site
- The episode-detection regex `-E(\d+)\.` required a dot immediately after the digits, so named episodes (`Title - E04 - Name.mp4`) never matched and cross-session numbering silently restarted at 1, overwriting earlier discs. Widened to `(?:^|[-\s])E(\d+)(?=\s|\.|$)` in both scripts

### Changed
- The mid-run `Log file:` line in `Stop-WithError` moved from above the error banner to after it, in both scripts — on a failure the log is what the user needs, and printing it first meant it scrolled away behind the recovery guidance
- README "Session logging" feature bullet extended to mention the clickable log path shown at the end of every run

## 2026-08-24 (continued) - Null output path and wrong resume-step hint

### Fixed
- `$finalOutputDir` could end up `$null`/empty in both `rip-disc.ps1` and `continue-rip.ps1`, producing raw `Test-Path`/`Join-Path` parameter-binding exceptions and a blank `Output folder :` line instead of a clear error
  - A malformed or empty `-OutputDrive` can make one of the `Join-Path` calls that build `$finalOutputDir` emit a *non-terminating* error and return nothing while the script continues regardless — e.g. a provider-qualified-looking path such as `F::\...` fails with `Cannot find a provider with the name 'F'` rather than throwing
  - Fixed with a construction-time validation immediately after `$finalOutputDir` is built in both scripts: it must match `^[A-Za-z]:\\`, or the script stops immediately with a clear message showing what it resolved to
  - Defensive `-not [string]::IsNullOrWhiteSpace(...)` guards also added at the two original crash sites in `continue-rip.ps1` (the prerequisite check and the already-encoded lookup) as a second line of defense
- Both scripts now fail fast when the destination drive itself is missing, instead of running the prerequisite checks (and, previously, starting an encode) against an unusable path
  - Reuses the existing `Test-DriveReady` helper, called right after `$finalOutputDir` is validated — before `rip-disc.ps1` even starts ripping the disc in Step 1
  - `Test-DriveReady` itself now gives a clear "output path is empty" message when handed a null/empty path, instead of the misleading `Could not determine drive letter from path:` with nothing after the colon
- `continue-rip.ps1`'s "To pick up from here" resume hint suggested `-FromStep 4` after a **Step 2** failure, which would have skipped the encode and organize steps entirely
  - Root cause: `Sort-Object Number` silently sorts **descending** on Windows PowerShell 5.1 when the pipeline objects are `[hashtable]` (as `$script:AllSteps` entries are) rather than `[PSCustomObject]` — the bare property-name binder doesn't resolve through the same adapter that dot-notation member access uses, so it fell back to a different (and here, reversed) ordering
  - Fixed by sorting on a script block (`Sort-Object { $_.Number }`) instead, which reads the value directly and sorts correctly regardless of object type
  - `rip-disc.ps1` does not have this defect — it has no resume-hint feature to begin with (`-FromStep` only exists in `continue-rip.ps1`)

### Added
- `tests/Test-ContinuePathAndResume.ps1` — 27 tests covering both fixes above: the `$finalOutputDir` validation condition (extracted from the real source text) against the exact failure shapes seen in this incident plus several adjacent malformed-path cases, `Test-DriveReady`'s new empty-input handling in both scripts, and the resume-hint regression (asserted against the real `Show-StepsSummary`/`Get-RemainingSteps`/`Get-Step` function bodies)

## 2026-08-17

### Added
- Blu-ray mode guard in `rip-disc.ps1` and `continue-rip.ps1` — catches a missing `-Bluray` flag before encoding starts
  - Ripping a Blu-ray without `-Bluray` takes the DVD subtitle branch (`--all-subtitles --subtitle-burned=none`), and Blu-ray PGS tracks get burned into the picture anyway despite that flag (the reason the `-Bluray` branch exists — see #67)
  - Burned-in subtitles cannot be removed afterwards, and `rip-disc.ps1` deletes the source MKVs as soon as Step 2 finishes, so the mistake was unrecoverable without re-ripping the disc
  - Detection: any single ripped MKV larger than 8.5 GB. A title cannot be bigger than the disc it came from, and DVD-9 tops out at 8.5 GB, so anything above that is proof of a Blu-ray source
  - Deliberately checks each file rather than their total — MakeMKV often emits the same feature as more than one title, so a DVD's files can legitimately sum well past 8.5 GB (a 3×4 GB DVD rip must not trigger this)
  - Costs nothing: the files are already on disk and their sizes are already read for the existing log lines
  - On a hit, offers: enable Blu-ray subtitle handling (default), continue in DVD mode anyway, or abort. Abort leaves the MKVs in place and prints the `continue-rip.ps1 -FromStep 2 -Bluray` command to resume without re-ripping
  - The default — including an unanswered or piped-EOF prompt — is the corrective, non-destructive option, so it cannot repeat the pattern where a blank line was read as consent to start a destructive encode
  - In `rip-disc.ps1` the check sits before the queue block, so a queued job carries the corrected flag through to encoding
  - `continue-rip.ps1` honours `-Yes` by enabling Blu-ray handling automatically rather than prompting
  - Output directory routing is deliberately left alone: `$finalOutputDir` is resolved before the rip and the folder already exists, so only subtitle handling changes. This is logged and shown

### Fixed
- Open-directory step no longer fails on titles containing spaces, in both `rip-disc.ps1` and `continue-rip.ps1`
  - Both scripts called `Start-Process explorer.exe -ArgumentList $directoryToOpen` with the path unquoted
  - `Start-Process` joins `-ArgumentList` on spaces without quoting the elements, so `C:\Video\Who Framed Roger Rabbit\Disc1` reached explorer.exe as three separate arguments and only the first token was treated as a path
  - Titles with spaces are the norm here, so this fired on most rips — impact was limited to the final "open the folder" convenience step, not the rip itself
  - The path is now wrapped in embedded quotes, with `TrimEnd('\')` so a trailing backslash cannot escape the closing quote
  - Same defect class as the ripaudio fix of the same date, where it was more severe: there it broke the automatic handoff to `search-metadata.ps1`

## 2026-08-11

### Fixed
- `continue-rip.ps1` Step 3 no longer renames files in the wrong directory when the output folder cannot be entered (#107)
  - Step 3 ran a bare, unchecked `cd $finalOutputDir`, and the entire organize block renames and moves files relative to the *current* directory
  - If that `cd` failed, the script carried on and renamed whatever happened to be in the directory it was launched from — this actually hit the repo working directory
  - Now `Set-Location -LiteralPath $finalOutputDir -ErrorAction Stop` inside a try/catch, plus a post-check comparing `(Get-Location).Path` against the target before any renaming takes place
- `rip-disc.ps1` Step 3 gets the same working-directory guard as `continue-rip.ps1` above (#109)
  - Same bare, unchecked `cd $finalOutputDir` and the same class of bug: the organize block renames, moves and deletes files relative to the *current* directory
  - `Set-Location -LiteralPath $finalOutputDir -ErrorAction Stop` inside a try/catch routing to `Stop-WithError`, plus a guard comparing `(Get-Location).Path` against the target before any renaming
  - Preventative — this fix has not fired against a real failure; the actual incident (every file in the repo renamed with a leading `-`) went through `continue-rip.ps1`'s Step 3, fixed in #107 above

### Changed
- `continue-rip.ps1` is now usable without knowing the arguments up front (#107)
  - `title` and `FromStep` are optional; omitting them shows a step menu rather than failing on a mandatory-parameter prompt
  - `-Drive` and `-DriveIndex` are accepted and ignored, so a failed `rip-disc.ps1` command line can be pasted straight into `continue-rip.ps1` without editing
  - Every step is always listed with its prerequisites, and the chosen step can be switched at the prompt
  - Prerequisite checks extracted into `Test-StepPrerequisites`; `Stop-Prerequisite` became `Write-PrerequisiteFailure`, which returns `$false` instead of calling `exit 1`, so a failed check re-offers the step list instead of killing the session
  - `-Yes` still exits 1 on a failed prerequisite, preserving non-interactive behaviour
- `continue-rip.ps1` Step 2 skips MKVs that already have a matching MP4 instead of re-encoding them (#110)
  - Resuming a rip usually means encoding stopped part way through, so redoing finished files wasted hours
  - New `-Force` switch (alias `-ReEncode`) restores the old encode-everything behaviour
  - Each skipped file is printed and logged with the existing MP4's size; skipping assumes those MP4s are complete — it checks existence, not integrity
  - Reports "Nothing to encode" and continues to Step 3 when every MKV already has an MP4
  - Recovery script is now only generated when there is something to encode, built from the filtered list; `$recoveryScriptPath` starts `$null` with its deletion guarded so `Test-Path` is never handed a null path
  - The encode loop and its "file N of M" counters (console and log) are driven from the filtered list
  - The pre-flight prerequisite summary now reports which files will be skipped, or overwritten under `-Force`, and a count of files to encode this run

### Verified
- The 2026-08-10 eject fix (#106) confirmed working in production on its first real rips, under three concurrent sessions
  - Drive G: MakeMKV complete 06:18:54, ejected 06:19:00; drive H: complete 06:24:23, ejected 06:24:29 — 6 seconds each
  - No retry attempts and no timeouts, against 8 failures out of 10 rips under the same concurrency the previous afternoon

## 2026-08-10

### Fixed
- Disc eject no longer falsely reported as timed out while the disc is sitting in an open tray (#106)
  - The eject ran via `Start-Job` + `Wait-Job -Timeout 15`, which measured PowerShell child-process startup, not the eject
  - Under the CPU saturation this script creates itself (12 concurrent `HandBrakeCLI` encodes pinning the CPU at 100%), a `Start-Job` with a trivial `{ 1 }` body was measured at 18.0s, 25.7s and 33.2s — every one of them over the 15s deadline before the eject could report back
  - Explains why the failure rate climbed through the day and hit all drives equally: 2026-06 logs show zero eject timeouts, and on 2026-08-10 every rip up to 15:14 succeeded while 8 of the 10 after it failed, as concurrent encodes accumulated
  - The eject is now issued in-process as a direct `IOCTL_STORAGE_EJECT_MEDIA` device call — no child process, and it touches only the target drive, unlike the old `Shell.Application` verb which made Explorer re-enumerate every optical drive and could stall on a sibling drive mid-rip in a concurrent session
  - Success is confirmed by polling `System.IO.DriveInfo.IsReady` until the drive goes not-ready, rather than by trusting a call to return inside a deadline — it now reports what actually happened rather than how long a process took to spawn
  - Measured on drive H: at 100% CPU load: IOCTL 1309ms, eject confirmed after 267ms with zero poll iterations
  - The failure dialog is now reworded, since a genuine failure is no longer a timeout
- Stuck sector detection no longer aborts rips because of read errors from a different drive (#105)
  - `makemkvcon` enumerates every optical drive at startup, so CSS errors from an unrelated drive arrived before the rip began, tripped the watchdog after 5 lines and killed the rip roughly 2 seconds in
  - Offset errors now only count toward the stuck counter once the rip has actually started (`Saving N titles`, `Current progress`, `Current operation`, or `Title #`)
  - Errors are attributed to a drive by parsing `occurred while reading '<drive>' at offset '<n>'` and comparing against the target drive; errors naming another drive are still printed but never counted
  - Added a pre-rip escape hatch: 50 consecutive read errors before the rip starts also kills MakeMKV, so a disc that can never be authenticated cannot hang indefinitely
  - The `-DriveIndex` path has no drive list to compare against, so it still counts every error as before
- Stuck-sector kill no longer masked as success (#105)
  - `$makemkvExitCode = if ($wasKilledForStuck) { 0 }` forced exit code 0, skipping the entire error-analysis block so the user only ever saw the generic "No MKV files were created"
  - The exit code is now judged by what was salvaged: 0 only when a stuck kill left at least one MKV file, otherwise non-zero so error analysis runs
- CSS authentication failure detected without requiring "Failed to open disc" (#105)
  - The CSS branch was nested inside a `Failed to open disc` check, which the real-world failure never printed — only SCSI errors — so it never fired
  - `SCRAMBLED SECTOR WITHOUT AUTHENTICATION` is now matched anywhere in the captured output, names the offending drive when parseable, and notes it may be a different drive from the one being ripped
- Drive list cache no longer stores a failed enumeration (#105)
  - `makemkv-drive-cache.txt` stored raw `info disc:9999` output including `MSG:2003` error lines; a drive that errors may be missing or wrong in the `DRV:` list, and the bad mapping was then reused for the full 5-minute TTL
  - The cache is only written when the enumeration is error-free; otherwise the drive list is re-queried on the next run

### Added
- Target drive name (`$script:TargetDriveName`) recorded from the MakeMKV drive list so read errors can be attributed to a specific drive (#105)

## 2026-03-23

### Fixed
- Drive index mapping: replaced WMI `Win32_CDROMDrive` enumeration with direct MakeMKV `disc:N` iteration (#96)
  - WMI ordering did not match MakeMKV's internal disc index, causing rips from the wrong physical drive
  - Now iterates `disc:0`, `disc:1`, etc. via MakeMKV and matches against the requested drive letter
- Concurrent rip safety: detects running `makemkvcon` processes and skips their active `disc:N` indices (#98)
  - Prevents the drive lookup from interfering with any concurrent rip sessions
- Stuck sector detection: kills MakeMKV when 5 consecutive errors occur at the same byte offset (#99)
  - Prevents indefinite stalls on physically damaged discs
- Stuck sector detection PS 5.1 compatibility: rewrote `Thread`/`ConcurrentQueue` approach to direct `Process` execution (#100)
  - PS 5.1 does not support the threading primitives used in the original implementation
- Busy-drive guard removed: `-not $isBusy` check incorrectly blocked selecting drives that were in use by a previous rip attempt (#101)
  - A drive can be "busy" in the process list while still available for a new rip session
- Exit code crash: replaced cmd.exe wrapper (which returned exit code 2 due to path quoting) with direct `Process` object execution (#101)
  - cmd.exe quoting caused makemkvcon to fail with exit code 2; direct invocation passes arguments correctly

### Added
- Startup drive list: all MakeMKV-detected optical drives are displayed at launch with an arrow on the selected drive (#97)
  - Allows visual confirmation that the correct physical drive is selected before ripping begins

## 2026-03-04

### Fixed
- MakeMKV drive path: replaced broken `dev:\\.\<PNP-DeviceID>` with `disc:N` format using WMI enumeration index (#75)
  - USB drives returned USBSTOR device paths which MakeMKV doesn't understand
  - Now maps drive letter to MakeMKV disc index via `Win32_CDROMDrive` enumeration
  - Added drive wake-up (`Test-Path`) before WMI query and Step 1 to spin up dormant USB drives
  - Error output now lists all available drives when target not found

## 2026-03-01

### Added
- `-Bluray` disc type now routes output to `<OutputDrive>:\Bluray\<title>\` instead of `DVDs\<title>\` (#69)
- Queue entry includes `Bluray` flag for downstream processing (#69)
- MakeMKV rip output now streams to the console in real time (#72)

### Fixed
- File rename no longer double-prefixes when MakeMKV filename already contains the title with underscore separator (#70, #71)
  - `Southpaw_t01.mp4` was becoming `Southpaw-Southpaw_t01.mp4`; now correctly becomes `Southpaw-t01.mp4`
  - Applied to all prefix paths: Disc 1 main feature, Extras disc, and Disc 2+ special features

## 2026-02-23

### Added
- Auto-discovery of disc metadata when `-title` is omitted (#57)
  - Reads disc info via MakeMKV info mode (disc name, type, title count)
  - Cleans disc name (strips suffixes, extracts season/disc hints, title-cases)
  - Searches TMDb API for canonical title and media type
  - Auto-populates `-title`, `-Bluray`, `-Series`, `-Season`, `-Disc`
  - Interactive confirmation prompt (Accept / Edit / Abort)
  - Falls back to manual input if disc name is too generic or TMDb unavailable
- Blu-ray format auto-detection from disc type even when `-title` is provided (#57)
- Disc format shown in "Ready to Rip" confirmation display (#57)

### Added (cont.)
- "Buy me a coffee" link shown after successful completion in both scripts (#60)

### Changed
- `-title` parameter is now optional (was mandatory) — defaults to auto-discovery (#57)
- `$makemkvconPath` moved earlier in script to support discovery functions (#57)
- Skip disc query entirely when `-title` is provided — `makemkvcon info` is too slow (30-60s) for just Blu-ray detection (#64)
- Discovery mode uses `disc:0` (MakeMKV auto-find) via separate `$discoverySource` variable; rip step respects `-Drive` parameter (#60, #65)

### Fixed
- `Get-DiscInfo` regex parsing: removed `$` anchors that fail on Windows `\r` line endings, added `.Trim()`, skip `ErrorRecord` objects from stderr (#60)
- `-Drive` parameter was being ignored — `disc:0` was always used instead of `dev:$driveLetter` (#65)
- `$discType` variable collision with `$script:DiscType` caused "Disc Format: Main Feature" instead of actual disc type — renamed to `$discTypeLabel` (#65)
- Blu-ray PGS subtitles no longer burned in — uses `--subtitle scan --subtitle-burned` to only burn forced/foreign-language subs (#67)

## 2026-02-22

### Added
- `-Music` disc type switch — outputs to `<OutputDrive>:\Music\<title>\` (#45)

### Fixed
- Disc 1 non-feature move to extras now uses `Get-UniqueFilePath` to avoid silent filename collisions during concurrent Disc 1 + Extras rips (#45)
- Series mode: `Remove-Item` on empty Disc subdirectory no longer fails when PowerShell's working directory is inside it (#53)
- Composite mega-file detection now uses sum-based heuristic (70-130% of sum of other files) instead of 2x second-largest, which failed when one episode was much longer than others (#54)

## 2026-02-18

### Added
- `-Tutorial`, `-Fitness`, and `-Surf` disc type switches — output to `E:\Tutorials\`, `E:\Fitness\`, `E:\Surf\` (#40, #44)
- Extras disc: encode directly into `extras\` subdirectory instead of encoding then moving (#43)
- Extras disc: files prefixed with title only, no `-extras` or `-Special Features` in name (#42)
- Empty parent directory cleanup after temp directory removal (#39)

### Fixed
- Series concurrent disc rename conflicts — use per-disc subdirs for encoding isolation (#41)
- Add UTF-8 BOM to scripts for PowerShell 5.1 compatibility — fixes parse errors on nested string expressions

## 2026-02-16

### Added
- `-StartEpisode` parameter for multi-disc season episode numbering offset (#32)
- Jellyfin episode naming format for series (`Title-S01E01.mp4`) (#31)
- Composite mega-file detection — skips all-in-one files during series encoding (#31)
- Disc eject retry — retries once after 2-second delay before giving up (#36)
- Windows dialog popup on eject timeout showing title and drive letter (#37)
- Triumphant completion fanfare in `rip-disc.ps1` for normal and queue modes (#37)
- Completion fanfare in `continue-rip.ps1` for parity (#38)

## 2026-02-09

### Fixed
- Disc 1 temp directory no longer collides with Disc 2+ during concurrent rips (#24)
- File lock retry messages now display correct filename in `ForEach-Object` blocks (#24)

## 2026-02-01

### Added
- `continue-rip.ps1` script for resuming failed rips from any step (#21)
- Blu-ray subtitle fallback — tries with subtitles first, retries without on PGS failure (#23)

### Changed
- Blu-ray mode now attempts subtitles before falling back, instead of skipping entirely (#23)

## 2026-01-29

### Added
- `-Bluray` flag for Blu-ray disc handling with PGS subtitle skip (#18)

## 2026-01-28

### Added
- `-Queue` flag to defer HandBrake encoding to a shared queue file (#17)
- `-ProcessQueue` flag to process all queued encoding jobs sequentially (#17)
- File locking for concurrent queue writes (#17)

## 2026-01-19

### Added
- `-OutputDrive` parameter to make output drive configurable (#6)
- Concurrent disc ripping with isolated temp directories per disc (#7)
- Window title management showing film name and status suffixes (#7)
- Extras disc window title uses lowercase `-extras` format (#8)

## Earlier Changes

### Added
- `-Documentary` flag for documentary output path (`E:\Documentaries\`) (#20)
- `-Extras` switch for extras-only disc ripping (#15)
- Series title validation warnings for misplaced metadata (#14)
- C# console application port (`RipDisc/`) (#14)
- Safety check for suspiciously small encoded files (#12)
- Console close button protection during rip (#11)
- Interactive prompt for existing MakeMKV output files (#10)
- HandBrake recovery script generation before encoding (#27)
- Drive readiness checks before operations (#6)
- Session logging to `C:\Video\logs\` (#9)
- Step tracking with completion summary (#4)
- `-Season` parameter for TV series numbering (#1)
- Automatic disc ejection after rip

### Fixed
- Directory creation failures now fatal instead of silently continuing (#29)
- Disc eject timeout prevents script from hanging (#28)
