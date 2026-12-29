# RipDisc Project

PowerShell scripts for automated DVD and Blu-ray disc ripping using MakeMKV and HandBrake.

## Git Workflow

When the user says **"make a workflow"**, execute the full git lifecycle. The workflow is **not complete until the PR is approved and merged**:

1. **Branch** - Create a feature branch from main (`feature/<issue-number>-<description>` or `feature/<description>`)
2. **Commit** - Stage and commit all relevant changes with a conventional commit message
3. **Push** - Push the branch to origin (`git push -u origin <branch>`)
4. **PR** - Create a pull request via `gh pr create` with summary and test plan
5. **Approve PR** - GitHub blocks self-approval on this repo, so post a sign-off comment instead, then merge via `gh pr merge --squash --delete-branch`
6. **Return to main** - `git checkout main && git pull`

## Session Notes

Older session notes (2026-01-19 to 2026-08-31) are archived verbatim in
[docs/session-history.md](docs/session-history.md). Search there for the history
behind a feature or fix; only the current notes are kept here.

### 2026-12-29 - Notes only; NEXT SESSION items

1. **Bug found, not fixed:** a disc with two episodes and one short extra (44, 44, 5 min) has its first episode taken for a "play all" in `Get-SeriesTitleClassification` (`SeriesEpisodes.ps1`). Fix idea: a play-all must be at least 1.5x any other title.
2. Credit TheDiscDB (Apache 2.0) in the README and the About box for the disc content hash method.
3. Carry forward the 2026-12-28 NEXT SESSION list (below).

### 2026-12-28 - Temporary folder, repeated titles, Help, rename beside a rip (#282-#288 MERGED, main = 5ce8a9e)

**Not in any release** (latest is pre-release `v1.1.0-beta.3`); the same is true of #276-#282.
**#283 (e01cf69):** choice of folder for the temporary MKV files; warning when MakeMKV stalls (5 minutes) or has saved nothing after 15; titles a disc lists twice and a series' "play all" are encoded once; "Show tool output" is now "Show all details".
**#284 (c994f21):** those titles are not copied from the disc either (`DiscTitles.cs`), only when it saves time and no other MakeMKV rip runs. **Confirmed on a real disc** (Chappelle's Show S2 Disc 2, D:): a duplicate (1.06 GB) and the all-in-one (6.21 GB) left out, six titles copied one by one, 19:28-20:42, no errors.
**#285 (7c91d8d):** Help with search (top right or F1; `HelpTopics.cs`, `HelpWindow.cs`); after "Rename episodes..." it offers to open the files; Rename also works in a ripping tab.
**#286 (af6be14):** Help brings the setting into the middle of the panel (it stopped at the bottom edge). The user confirmed it scrolls.
**#287 (35fd256):** the hint is part of the panel (`Ui/HintBubble.cs`), not a tooltip balloon: shown after the scroll and moving with it. 60 cases measured off-screen. Not yet confirmed by the user; the Music tab's hint not seen.
**#288 (13c899f):** renaming a season leaves out only the disc being ripped and the later discs of that season, whose numbers depend on it (`RunClaims.SavingInto`, `rename-series.ps1 -BusyJson`, `Split-SeriesUnitsByBusy`). Not tried beside a real rip.

**#282 (5ce8a9e)**, merged last, after bringing main into it (conflicts only in CHANGELOG.md and neighbouring lines of `RipSessionControl.cs`): a box when a rip ends (files, size, time, or why it failed; Open folder / Show log / Hide), also for music CDs and queue runs (`FinishedCard.cs`, `RipSummary.cs`); progress of all running rips on the taskbar button, red after a failure (`Ui/TaskbarProgress.cs`, `TaskbarState.cs`); "Open logs" under Start rip removed ("Logs" at the top is the one place).
Seen off-screen on the merged tree: the box for a finished and a failed rip, Hide, a small window; Help's hints still in place (60 cases). **Not seen:** the taskbar button on a real taskbar, the box after a real DVD/Blu-ray rip or a real music CD, the Show log button.

**Merged late on 2026-12-27, missed by the last notes:** #279 (the mouse wheel no longer changes a choice; no extra tabs from repeated clicks), #280 (music CDs work without downloading ripaudio; buttons install cyanrip and FLAC), #281 (episode names from TVmaze).

**Tests:** C# 469/469 on the tree with #282 (462/462 at #288), Test-SeriesRetroRename 186/186, Test-SeriesEpisodeRename 188/188. The other PowerShell test files were not run for #288.
**User's copy:** the #282 build (main 5ce8a9e), opened 22:45 and responding. Earlier builds are in `%LOCALAPPDATA%\RipTools\app-previous` (`RipDiscGui-pr281.exe`, `-pr284` to `-pr288`; `-pr288` is the one before this).
**Real rips:** Chappelle's Show (2003) Season 2, both discs, S02-E01 to E13 in `F:\Series\Chappelle's Show (2003)\Season 2\Disc1` and `Disc2`, names checked against pictures from the videos. One 5:18 clip is in `Season 0` as `-S02-D1-Extra01.mp4`, contents not checked. Empty leftover folders `C:\Video\Chappelle's Show\Season1\Disc2` and `Season2` are harmless.
**Testing method that worked:** C# tests from copies of the test output in three parallel parts (SeriesRenamerTests, RipPipelineTests, the rest); window checks with a small program that opens the real forms at x=-6000 and measures the controls, so nothing shows on the desktop.

### 2026-12-28 - NEXT SESSION items

1. In the real window: Help, search "plex": the hint sits at the setting and scrolls with it. Also the Music tab's Cancel hint. Tick the open boxes on #285-#287.
2. Rename a season while one of its discs is ripping (#288).
3. Check #282 in the installed build: the taskbar button on the real taskbar, the box after a real DVD/Blu-ray rip and a real music CD, the Show log button.
4. Make a new beta release when the user wants one (it would carry #276-#288).
5. Tidy, ask first: worktrees `ripdisc-temp-stall` and `ripdisc-cards` (`feature/app-tidy`, merged, remote gone) and the merged local branches; the empty Chappelle's Show folders in `C:\Video`.
6. Carry forward the older NEXT SESSION lists; untracked `ripdisc-config.json.bak-20261029` is still undecided (do not commit, delete or move).

### 2026-12-27 (late evening) - Boxes that close, dark mode, sizes per quality (#276, #277, #278)

**After beta.3, not in any release:** #276 Disc / Title / Save to open and close, and the form keeps the finished rip until a disc goes in, a tab is opened, or the title or drive changes (it used to guess the next disc at once); #277 circled arrow with Collapse / Expand; #278 dark mode (`Ui/Looks.cs`, `Ui/Palette.cs`, `ThemedForm`; setting `DarkMode`), box widths that do not jump (`ScrollArea`), Start rip opens the box that needs something, sizes in the quality choices.
**Sizes measured:** six 30-second samples from two DVDs: High 1.6-2.0 times Standard (average 1.7), Highest 2.0-3.0. No Blu-ray measured. The user wanted 33% checked: it is far more.
**New windows** must inherit `ThemedForm` and take colours from `Theme`, or they stay light. Message boxes stay light (.NET 8 has no dark mode).
**User's copy** (`%LOCALAPPDATA%\RipTools\app`) is newer than beta.3. It has no `ripAudioPath`, so its Music tab does not find ripaudio.
**The World at War S1 D2** was encoded on Standard at 19:08. The disc copies of an unfinished rip are still in `C:\Video\The World at War\Disc2` (same names and sizes): High versions can be made from them without the disc. Offered, not chosen.
**Decided / asked:** Mac and Linux versions are on Roadmap.md; CD ripping without a second download is the next piece of work.

### 2026-12-27 (late evening) - NEXT SESSION items

1. Real checks: dark mode during a rip (also the Music tab and the rename window); a new disc after a finished rip guesses the next numbers; closed boxes remembered after a restart; a missing save drive.
2. First real rip on High.
3. Carry forward the list below.

### 2026-12-27 - Windows app 1.1.0-beta.2 and beta.3 released (#257-#273 MERGED, main = 0bdc073)

**Released:** GitHub pre-releases `v1.1.0-beta.2` (#257-#263) and `v1.1.0-beta.3` (#264-#273), each with RipDiscGui.exe (unsigned) and a sha256 file. C# tests 377/377.
**No real disc has been ripped with beta.3.** Real rips on 2026-12-27 (The World at War) used an earlier build.

**In beta.3:** names for drives (#264); season and disc on tabs (#265); season counter (#266); Start rip offers a look-up, its button fills as overall progress (#267); poster (#268); rename window no longer blocks the app, no 100% at the start (#269); folder named as entered, optional IMDb id, asks when the title exists under another name (#270); Logs window and Yes/No close question (#271); Quality dropdown (#272).

**Quality (#272):** `EncodeQuality` in RipDisc.Core: Standard = HandBrake "Fast 1080p30" (default, **stereo only**), High = "HQ 1080p30 Surround", Highest = "Super HQ 1080p30 Surround" (both stereo + 5.1). Every encode before beta.3 is stereo only. The PowerShell scripts still use Fast 1080p30. The user puts quality before speed, so the graphics chip encoder (QSV, available on this PC) was turned down.
**Slow encodes explained:** three HandBrake encodes shared the i5-10400T; disks were idle. Not a fault.

**User's copy:** desktop `RipDisc.lnk` opens `%LOCALAPPDATA%\RipTools\app\RipDiscGui.exe` (the published beta.3). Earlier copy: `%LOCALAPPDATA%\RipTools\app-previous\RipDiscGui-20261227-1212.exe`. Never overwrite it while the app runs.

**Start menu:** `RipDisc.lnk` there opens the same copy. The old copy in `C:\Users\sjbeale\Apps\RipDisc` went to the Recycle Bin.

**Script PRs merged the same evening (main = cc84abe):** #248 (stall warning after 5 minutes), #243 (`Film-Extra01` names, Blu-ray `.sup` subtitles), #249 (`libraryStyle` jellyfin / plex in the scripts; also fixes Step 3 taking an `.nfo` or poster named after the film for the film), #238 (end screen: "Write it in Gmail" and "Write it in my email app"). All 37 PowerShell test files pass. **None run on a real disc.** Known gap: when Part 2 turns Disc 1's film into Part 1, Disc 1's `.sup` files are not renamed with it.
**Superseded PRs closed, contained in #253:** #237, #240, #241, #242, #244, #246, #247, #250, #252. Their branches are still on GitHub. No PR is open.
**Company name:** the user plans to release under one, not decided. Details are only in the private memory file `company-name.md`: this repo is public, so keep the candidate name out of it.

**Working method:** stacked PRs are squash-merged in order without force-push: check that main's tree equals the previous PR's, push a merge commit that keeps the next branch's own tree, squash, check again. Run tests from a copy of the test output folder, and check the totals (a run cut short still says "Passed").

### 2026-12-27 - NEXT SESSION items

1. Rip a real disc with beta.3, on High: "Reading the disc..." then counting from 0, surround sound kept, time taken and file size, the Logs window, the rename window opening only when ready.
2. The World at War with the year 1973 should ask about the existing folder. Season 5 and Season 0 files from 2026-12-27 still have MakeMKV names (`The World at War-B3_t00.mp4`): offer to rename them.
3. On the next `rip-disc.ps1` rip: Ctrl+click both email links at the end; a Blu-ray should leave `.sup` files beside the film and numbered extras. The stall warning needs a drive that stops answering.
4. Optional: delete the merged branches on GitHub (the nine superseded ones above).
5. Offered, not chosen: wait and retry when a drive drops out; notice a rip stuck on a damaged disc; warn when a later disc's episodes start at 1; encodes taking turns; quality choice in the PowerShell scripts; an execution policy answer for YouTube questions.
6. Before selling: licence (MIT now), UK law on ripping tools, what is paid for, code signing.
7. Carry forward the older NEXT SESSION lists.

### 2026-12-26 - Windows app 1.1.0-beta.1 released (#253, #254, #255 MERGED, main = 04987ab)

**#253 (4ae27c9):** joined the two lines of app work (local `integration/app-build` and the #244-#250 stack) into one, plus new look, Settings, readable log, offline licence keys. Contains #237, #240, #241, #242, #244, #246, #247, #250 and #252 (those PRs are still OPEN and can be closed). NOT in it: #238, #243, #248, #249.
**#254 (0041f55):** Yes / No "Open the finished files now?" when a rip or the queue ends.
**#255 (04987ab):** offers to name a series' episodes with the real `rename-series.ps1` (packed in the exe, written to `%LOCALAPPDATA%\RipTools\app-scripts`); C# series rips now go to `Season N\DiscN`.
**Release:** GitHub pre-release `v1.1.0-beta.1` with RipDiscGui.exe (72 MB, unsigned).
**Licences:** `RipDisc.LicenceTool` issues keys. The private key is outside the repo in `%LOCALAPPDATA%\RipTools\licensing`; never commit it. Nothing is locked.
**Tests:** C# 260/260, 34 PowerShell files. End-to-end through the real window with a stand-in for MakeMKV and the real HandBrake. No disc drive was connected: **no real disc has been ripped with this build.**
**Test traps:** a mapped Q: drive makes Test-RipTickets and Test-ContinuePathAndResume fail. A WinForms harness that uses DoEvents must install WindowsFormsSynchronizationContext itself, or code after an await runs on another thread.

### 2026-12-26 - NEXT SESSION items

1. Real DVD, Blu-ray (box unticked: must land in `Bluray\`), series disc and music CD with the released exe.
2. Close the superseded PRs listed above; decide on #238, #243, #248, #249.
3. Before selling: licence (MIT now), UK law on ripping tools, what is paid for, code signing.
4. Carry forward the older NEXT SESSION lists.

### 2026-12-20 (evening) - App detects MakeMKV-busy drives, Season drop-down (branch `feature/gui-makemkv-busy`, PR open, NOT merged)

Worktree `ripdisc-gui-busy` (from origin/main 6b3c403). Done at the user's request; **nothing run on a real disc and the app window not seen with these changes.**

**Busy drives (2026-12-16 NEXT SESSION item 5):** `BusyDrives.MakeMkvRips` / `MakeMkvRipDrive` / `MakeMkvBusyDrives` in RipDisc.Core; MainForm does one WMI query for cyanrip.exe and makemkvcon*. A drive named by a rip's log is "(busy ...)" and never read; if a rip's drive is unknown the other drives are not read ("not read - a MakeMKV rip is running, drive not known"); Start rip re-checks. Verified live against real rips (Meru D: + Million Dollar Baby G:, later Everest G:) in 70 ms. C# tests 121/121 (5 BusyDrivesTests use the real 2026-12-20 command lines and log lines).

**Season drop-down (user request):** default 1; "0 (extras/specials)" goes to the series' `Season 0` folder; "None (no season folder)". The disc-label season hint still picks the season. Not seen on screen. PowerShell NOT changed: `rip-disc.ps1 -Series` without `-Season` still means no season folder; **user decision pending** whether it should default to Season 1 with `-Season 0` -> Season 0.

**Other facts:**
- User is considering renaming the app (ideas: "Jack the Ripper", "Slick Rip", "Rip Easy"); Slick Rip recommended (Jack the Ripper is a murderer's name and near the "John the Ripper" password cracker; Rip Easy reads like RIP). Availability NOT checked; undecided.
- User wants the PowerShell console to look more like Windows. Options offered, none chosen: Windows Terminal RipDisc profile (recommended quick win), Windows pop-up dialogs for prompts, tidier console output, port more features into the app.
- North Face (H:) rip at 19:37 hit "drive disconnected mid-rip" on attempt 1 (log `C:\Video\logs\North Face_disc1_20261220_193616.log`); outcome unknown.
- Everest Beyond the Limit rip started 20:48 saving to `C:\Video\Everest Beyond the Limit\Season2\Disc1` while the screen earlier showed `-Season 1 -Disc 3 -StartEpisode 5`; user should confirm that was intended.
- Two RipDiscGui.exe copies were running at 20:45/20:46 (origin of one unknown).
- Worktrees: `ripdisc-gui-busy` (keep until the PR merges); `ripdisc-winforms` (branch fix/gui-audio-cd, remote gone, older build) still undecided. Remote branches from the 2026-12-20 cloud session still to delete: `feature/end-screen-share-with-friend`, `feature/publish-windows-app`, `docs/winforms-experimental`.

### 2026-12-20 (evening) - NEXT SESSION items

1. Real checks: open RipDiscGui.exe while a MakeMKV rip runs (its drive shows busy, not read; Start rip refuses it), and look at the Season drop-down (default 1, 0, None).
2. Decide: should `rip-disc.ps1 -Series` default to Season 1 with `-Season 0` -> Season 0?
3. Decide the app's name (Slick Rip recommended; check availability first).
4. Console look: pick one of Windows Terminal profile / pop-up dialogs / tidier output / more features in the app.
5. Confirm the Everest rip's Season 2 / Disc 1 folder was intended; check the North Face (H:) outcome.
6. Decide on worktree `ripdisc-winforms` and the three leftover remote branches.
7. Carry forward the 2026-12-16 and older NEXT SESSION lists unchanged (untracked `ripdisc-config.json.bak-20261029` still undecided: do not commit, delete or move).

### 2026-12-16 / 2026-12-20 - Share-with-a-friend email (#230), publish the Windows app (#234), app marked experimental (#235) (main = 54503c5)

Cloud session (Linux container, no Windows, no drives). All three MERGED via sign-off comment + squash (REST API: `gh pr create`/`gh pr merge` are blocked there, GraphQL is refused). The remote branches `feature/end-screen-share-with-friend`, `feature/publish-windows-app` and `docs/winforms-experimental` could NOT be deleted from that session: delete them from GitHub.

**#230 (e36e005):** `Show-CoffeeBadge` (rip-disc.ps1 and continue-rip.ps1) has a "Share ripdisc with a friend" section (envelope icon) just before the last coffee box. New `Get-ShareEmailUri` builds `mailto:?subject=...&body=...` (no recipient; subject "Free DVD/Blu-ray/CD ripping tool for media server that I've been using"; body points at https://github.com/stephenbeale/ripdisc and its video tutorial, ends "All the best,"). Where `Format-TerminalLink` supports OSC 8 (Windows Terminal, VS Code) the row is ">> Email a friend about ripdisc" + "Ctrl+click to open it in your email app"; elsewhere (conhost) the repo URL is shown instead (the mailto is far wider than the box). The link row pads on visible text only. New tests/Test-ShareEmailLink.ps1 26/26 in pwsh 7.4.6 (Linux): decodes subject/body, every row 72 wide with and without links, section before the last coffee. **Not seen on Windows: Ctrl+click opening the mail app unconfirmed.** ripaudio's end screens were NOT changed.

**#234 (977b137):** user asked whether a friend can get the Windows app: no. The only GitHub release is v1.0.0 (2026-03-11, console RipDisc.exe only); RipDiscGui.exe was never published. `RipDisc\publish.bat` now publishes both RipDisc.exe and RipDiscGui.exe self-contained, single file, `EnableCompressionInSingleFile` (~35 MB and ~72 MB; 68 / 162 MB uncompressed), copies them with `ripdisc-config.sample.json` into `RipDisc\publish\` (git-ignored), and stops at the first failed step. RipDisc/README.md "Publishing for other people" (MakeMKV/HandBrakeCLI still needed; unsigned, so SmartScreen "More info > Run anyway"). Also fixed two literal CRs in README.md (`.\rip-disc.ps1`, `RipTools\rip-tickets` in the resume section). Built in the `mcr.microsoft.com/dotnet/sdk:8.0` container with `-p:EnableWindowsTargeting=true` (Ubuntu's own dotnet package lacks the WindowsDesktop SDK): 0 warnings, 0 errors, valid PE32+ x64 exes. **publish.bat not run on Windows; neither published exe started; C# tests not run there (Windows-only).**

**#235 (54503c5):** README.md and RipDisc/README.md say RipDiscGui.exe is **very much experimental** (no real rip yet, fewer features than the scripts, may change or break; use rip-disc.ps1 for everyday ripping): intro list, a quote-block note in both READMEs, the WinForms project row and the publish table row.

### 2026-12-20 - NEXT SESSION items

1. Delete remote branches `feature/end-screen-share-with-friend`, `feature/publish-windows-app`, `docs/winforms-experimental`.
2. On a real run: Ctrl+click "Email a friend about ripdisc" in Windows Terminal opens a pre-filled email; conhost shows the repo URL with no escape garbage (#230 boxes).
3. Real rip from RipDiscGui.exe (still owed from #228/#232), then run `RipDisc\publish.bat` and start `RipDisc\publish\RipDiscGui.exe` (#234 boxes).
4. Tag v1.1.0 and create the GitHub release with RipDisc.exe, RipDiscGui.exe and ripdisc-config.sample.json attached (user uploads; the cloud session cannot). Then add a "Download the Windows app" README link (keep the experimental note) and consider pointing the share email at it.
5. Optional: the same share section in ripaudio's end screens.
6. Carry forward the 2026-12-16 and older NEXT SESSION lists unchanged; untracked `ripdisc-config.json.bak-20261029` still undecided (do not commit, delete or move).

### 2026-12-21 (evening) - App stack to #250, stall warning (#248), library style (#249); NOTHING merged, none run on a real disc

**Open PRs, none merged, none run on a real disc:**
- **App stack (RipDiscGui.exe), merge in this order:** #240 -> #242 (tabs) -> #244 (open-folder toggle; dialog "Open the folder now?" when off) -> #246 (late drive answer used; "(still reading the disc...)") -> #247 (title/year lookup via the IMDb suggestion feed + TitleLookupDialog; FreeDrive picks the next free drive; tab close always asks; "Save as defaults" + once-per-drive output-drive offer; background-tab % in the caption; "(not connected)" drives; drive released after eject via DiscFinished; Blu-ray subtitle args fixed (`--subtitle scan --subtitle-burned`; HandBrake otherwise burns PGS into the MP4; retry uses `--subtitle none`); auto Blu-ray when an MKV is over 8.5 GB; the "Saved as:" output preview tree (OutputPreview, 3061e03); C# tests 181/181) -> #250 (`feature/gui-library-style`, d3f4d10: Library dropdown Jellyfin/Plex saved as `libraryStyle` in ripdisc-config.json; fixes a Blu-ray beside an existing DVD film being treated as "Feature already exists", and a Plex prefix-renaming bug; C# tests 194/194). **Retarget each next PR to main BEFORE its base branch is deleted.**
- **#248 `fix/rip-stall-warning` (f9b5dab, base main):** rip-disc.ps1 reads MakeMKV output non-blocking (ReadLineAsync + 2 s wait). After 5 min with no MKV bytes written and no change in percentage it beeps, shows a tray notification, puts STALLED in the title and explains (before copying MakeMKV scans every drive, so a hung drive elsewhere blocks it); [S] stops; "working again" if data resumes. `RIPDISC_STALL_SECONDS` for tests. Test-RipStallWatch 16/16 in both shells; suite 33 files pass.
- **#249 `feature/library-style` (055841a, base main):** `libraryStyle` setting: `jellyfin` (default, naming unchanged) or `plex` (`Film (Year).mp4`, " - BluRay", " - pt1", extras in `Other\`). setup.ps1 step 7 asks it. Helpers `Get-FeatureSuffix`, `Get-FeatureExcludePattern`, `Resolve-FeaturePattern` ({FOLDER} placeholder). Also fixes a Disc 3 extras disc moving -Part files into extras. Test-LibraryStyle 35/35; suite 33 files pass. Existing files are not renamed.

**Incidents today:** Winstanley (G: Blu-ray, `F:\Bluray\Winstanley (1975)`) and Oedipus Rex (D:, `F:\DVDs\Oedipus Rex (1967)`) via rip-disc.ps1: G: stopped answering ~18:00 and Oedipus Rex hung at MakeMKV's all-drive scan; after replugging at 21:45 both were writing data (outcome NOT confirmed). Little Big Man Blu-ray had burned-in subtitles: `C:\DVDs\Little Big Man\Little Big Man-Feature-BluRay.mp4` (ffprobe: no subtitle streams); re-rip after #247 and keep the old file until the new one is checked. New Year's Eve rip failed twice when D: disconnected (08:51, 09:10); never ripped.

**Worktrees (remove after the merges):** `ripdisc-gui-open` (feature/gui-open-folder / fix/gui-late-drive-answer; an old RipDiscGui runs from its bin), `ripdisc-gui-lookup` (now on feature/gui-library-style; newest build in its RipDisc bin Release), `ripdisc-stall` (#248), `ripdisc-style` (#249).

### 2026-12-21 (evening) - NEXT SESSION items

1. Check Winstanley and Oedipus Rex finished properly.
2. Real checks: open the newest app build (ripdisc-gui-lookup bin), re-rip Little Big Man Blu-ray (no burned subs) and New Year's Eve; see the Saved as preview, the Library dropdown saving libraryStyle, and a Blu-ray beside an existing DVD film.
3. Real checks for #248 (stall warning after 5 min, "working again", S stops) and #249 (setup step 7, a plex-style rip, jellyfin unchanged); run Test-OutputDriveAndGenre when no rip runs.
4. Merge the app stack #240 -> #242 -> #244 -> #246 -> #247 -> #250 (retarget each first), then #248, #249.
5. Offered, not done: hide MakeMKV 10%/finish-time milestones during the disc scan; app stall warning; rip-disc.ps1 `Get-MakeMkvRips` to see app "dev:X:" rips; app extras named Extra01.. like rip-disc (#243); app Blu-rays into the Bluray folder; rename the existing library to Plex style with undo (only if moving to Plex).
6. Carry forward the 2026-12-16 and older NEXT SESSION lists; untracked `ripdisc-config.json.bak-20261029` still undecided (do not commit, delete or move).

### 2026-12-21 (local session, continued) - Label brackets (#241), app tabs (#242), Blu-ray extras and subtitles (#243); nothing merged

**Open PRs since #239 (all unmerged; #237, #238, #240 are described in the entry below):**
- **#241** `fix/disc-label-brackets` (a4c6aba, worktree `ripdisc-label-clean`). Trigger: a real run showed "Cleaned label: <History Of David Copperfield>". `Clean-DiscName` now replaces `< > : " / \ | ? *` with spaces. Test-EpisodeNaming 35/35 (2 new), TitleSuggestions 115/115, NearMissTitle 37/37. Owed: a real run with that disc.
- **#242** `feature/gui-tabs` (eb0bdca, worktree `ripdisc-tabs`), built ON TOP of #240 (`feature/gui-makemkv-busy`, 955cfef: the app detects MakeMKV-busy drives from the command line and the log's "Drive: X:" line; Season drop-down default 1 / 0 specials / None). RipDiscGui.exe gets unlimited tabs, one rip per tab (old MainForm became the `RipSessionControl` UserControl; MainForm is the tab host: owner-drawn tabs with close cross, "+" tab, Ctrl+T / Ctrl+W / Ctrl+Tab, middle-click, right-click menu; WM_DEVICECHANGE goes to all tabs; closing a running tab or window asks, then stops cleanly; a question from a background tab brings it to front). New RipDisc.Core `RunClaims` (no two tabs share a drive or title; one queue run at a time; other tabs' drives show busy) and `FolderName` (a typed title with illegal characters gets an offer such as "AC/DC: Live" -> "AC DC Live"); `DiscLabel.Clean` drops illegal characters. Build 0 warnings, C# tests 136/136. Seen: window drawn off-screen with 3 tabs; the "+" tab driven through UI Automation on a real window, which briefly appeared on the user's screen (user objected: do not open windows on their desktop without saying so). **Not seen:** two real rips in two tabs, refusal of the same drive or title, closing a running tab/window, a background-tab question, the title-clean offer. Merge #240 first, then #242.
- **#243** `feature/bluray-extras-subtitles` (9309e7d, worktree `ripdisc-extras-subs`), built ON TOP of #237. Trigger: Million Dollar Baby (2004) Blu-ray extras were named `...-title_t01.mp4`..t05 and the user asked for subtitle help. Extras are now `<Film>-Extra01.mp4` in disc order, continuing after existing numbers (`Get-NextExtraFileName`), in rip-disc.ps1 and continue-rip.ps1 (Disc 1, Disc 2+, -Extras disc). Blu-ray films: before the MKVs are deleted, ffmpeg copies the feature's English and forced PGS tracks (all if no English) to `<film>.eng.sup` / `.eng.forced.sup` in one pass, `-n` so nothing is overwritten (`Save-BluraySubtitles`, `Select-SubtitleStreamsToKeep`, `Get-SubtitleSidecarNames`, `Get-MkvSubtitleStreams`, `Rename-SubtitleSidecars` follows the feature rename). The end screen has a SUBTITLES section (`Get-SubtitleHelpLines`: saved files, Jellyfin Open Subtitles plugin search, an OpenSubtitles link by IMDb id via new `$script:PickedImdbId`, Subtitle Edit .sup -> .srt). New Test-BluraySubtitlesAndExtras 20/20 (stand-in tools); Test-NeverTouchExistingFiles 45/45 updated; all 35 PowerShell test files pass including Test-OutputDriveAndGenre 52/52. Real ffprobe JSON checked on a DVD MKV; the ffmpeg sup muxer is present. **Not seen:** a real Blu-ray rip (none to hand), Jellyfin showing the .sup, Disc 2 numbering, the end screen, continue-rip. Gap: the Windows app does not do extras naming or subtitles. The user asked "so bluray subs handled now?" and was told: not until #237 + #243 are merged and pulled; a test rip from `ripdisc-extras-subs` with `-Bluray` was suggested. Not chosen yet.

**Explained, no code:** Blu-ray mode burns in only forced subtitles; full PGS tracks cannot go into MP4 and were lost with the MKVs. The Million Dollar Baby MP4 has no subtitle stream and its MKVs are gone. OpenSubtitles search given: https://www.opensubtitles.org/en/search/sublanguageid-eng/imdbid-0405159

**Done on F: (user's request):** `F:\Bluray\Million Dollar Baby (2004)\extras` renamed title_t01..t05 to `Million Dollar Baby (2004)-Extra01..05.mp4` (57m07s, 2m06s, 19m14s, 24m48s, 13m04s). Artwork in that folder is present (Jellyfin re-saved it 23:20); the scratchpad backup is no longer needed.

**Other:** the user reported the share email link (mailto) opens only the browser; recommended adding a Gmail compose link to #238; not chosen. Deadliest Climb app rip (to C:, 21 GB free): outcome unknown; the old app (from `ripdisc-safe-files`) was still open. Selling: asked whether something built on MakeMKV may be sold. Answer: MakeMKV cannot be redistributed, front-ends that call it are tolerated but nothing is written down (ask its author), and UK CDPA 296ZB / 296ZD make selling circumvention tools an offence (charging money is the serious part); recommended a free ripdisc plus a paid organiser app. No decision.

### 2026-12-21 (local session, continued) - NEXT SESSION items

1. Merge order: #237 then #243; #238 (resolve CHANGELOG); #241; #240 then #242. Each needs its real check or the user's OK.
2. Real Blu-ray test rip from `ripdisc-extras-subs` with `-Bluray` (extras names, .sup files, end screen, Jellyfin).
3. Decide the Gmail compose link for #238's share email.
4. Windows app: extras naming and subtitles (not in the app yet).
5. App real tab checks (#242 list above).
6. Delete `E:\DVDs\Ripdisc Safety Test` after its test (ask first; still untested).
7. Pull main into the main checkout only when no rip is running; remove merged worktrees afterwards.
8. Carry forward the 2026-12-20 list unchanged.

### 2026-12-20 (local session) - Never-touch-existing-files (#237 OPEN), share-link terminal fix (#238 OPEN), selling research; no merges (origin/main = 6b3c403)

Nothing from this session is merged and **nothing was run on a real disc**. Real rips were running from the main checkout the whole time (Everest Beyond the Limit S2 discs 1-4, Everest 2 Beyond the Limit S1, After the Climb discs 1-2, Million Dollar Baby), so the main checkout (on main, 3 commits behind origin/main) was not touched.

**PR #237 OPEN, NOT merged:** `fix/never-touch-existing-files` (a25c9bd, worktree `ripdisc-safe-files`). Rule: a rip only renames, moves or deletes files it made itself (C# app and scripts).
- C#: RipPipeline `_ownFiles`; `ConfirmExistingFilmFolder` ("Add this rip beside it?", default No); encodes go to `FileHelper.ReserveUniqueFilePath` (CreateNew); a failed or cancelled encode deletes only its own partial; image deletion removed; MKV removal is non-recursive (Disc 1 clean-up used to delete Disc 2's MKVs); prefix, rename and extras moves touch own files only; `ProcessRunner.KillTree` waits 10 s.
- Scripts: `$script:OwnRipFiles` limits Step 3; image clean-up removed; MKVs removed only if every encode exists; `-LiteralPath` throughout (brackets in names were wildcards); continue-rip checks a finished encode with `Test-Mp4Complete` / `Get-FinishedEncode` (moov box present and not older than the MKV), and `-Force` keeps the old MP4; `Invoke-SeriesEpisodeRename -OnlyFiles`.
- Tests: new tests/Test-NeverTouchExistingFiles.ps1 45/45 (the old scripts fail it); C# 124/124; every PowerShell test file passes in Windows PowerShell; Test-OutputDriveAndGenre 52/52 (run later, on that branch).
- **Owed on a real disc:** a rip-disc.ps1 DVD rip into a film folder that has artwork; an app rip into an existing film folder (the "Add this rip beside it?" question); continue-rip after an interrupted encode.

**PR #238 OPEN, NOT merged:** `fix/share-email-link` (bdfec11, worktree `ripdisc-share-email`). The end screen said "email is pre-written" but only showed the repo URL, because Windows Terminal does not set WT_SESSION in windows started by Start-Process or a double-click. New `Test-WindowsTerminal` in Load-Config.ps1 (the console window's root owner class is CASCADIA_HOSTING_WINDOW_CLASS, ~0.6 s); plain consoles no longer claim a pre-written email. Test-ShareEmailLink 34/34, all other test files pass. It touches the same files as #237 (different lines); CHANGELOG will conflict: merge one, then update the other.

**NEW BUG, NOT fixed:** Ctrl+click on "Email a friend about ripdisc" (mailto:) only opens the browser with nothing in it. This PC's default mailto handler is an AppX app (AppXydk58wgm44se4b399557yyyj1w7mbmvd, not identified). Offered fix: add a Gmail compose link (`https://mail.google.com/mail/?view=cm&fs=1&su=...&body=...`) beside the mailto link, on #238. Alternative: change the default mailto app in Windows. User has not chosen.

**Million Dollar Baby (2004) Blu-ray** ripped on the OLD scripts into `F:\Bluray\Million Dollar Baby (2004)`. Jellyfin added backdrop.jpg, folder.jpg, landscape.jpg and logo.png at 20:07 mid-rip and the old Step 3 deletes images. Copies were saved in the session scratchpad (`...\scratchpad\mdb-artwork`, which may have been cleared). Restoring them after the rip was offered; the user has not answered. Check whether the artwork survived.

**Safety test folder:** `E:\DVDs\Ripdisc Safety Test` (made by Claude: folder.jpg, backdrop.jpg, movie.nfo, .en.srt, Home video.mp4, a dummy title_t00.mp4, extras\Trailer.mp4; random data; checker script and snapshot were in the scratchpad). Untouched; the test rip was NOT done. Delete the folder after the test (ask the user).

**RipDiscGui.exe** was built from `ripdisc-safe-files` (Release, 0 warnings) and opened. The user started a rip from it, but it was not the safety test: "Deadliest Climb", TV series Season 1, from D:, output drive C: (96% full, 21 GB free), final folder `C:\Series\Deadliest Climb\Season 1`. Advised cancelling and re-running to F:; outcome unknown. Possible app issues to look at: the output drive defaulting to C:, and the title coming from the disc label. The app still cannot detect MakeMKV-busy drives. `ripdisc-config.json` (git-ignored) was copied into `ripdisc-safe-files`.

**Selling research (no code):** the user asked about selling the Windows app with a 30-day trial and a $30-50 lifetime licence, like MakeMKV ($80, DVD free, 30-day Blu-ray trial). Decision: keep the PowerShell CLI free (MIT), stop developing the C# console exe, and put any paid product in a private repo. Advice given: do not sell the ripper.
- UK CDPA ss.296ZB/296ZD make selling circumvention tools an offence even if MakeMKV does the decrypting; payment providers refuse or need written approval (FastSpring, Paddle and Polar are a poor fit; Lemon Squeezy is closing 31 Mar 2027; Gumroad and Stripe need written approval); MakeMKV cannot be redistributed and blocks third-party apps from starting its evaluation (ask its author in writing).
- Better: a separate paid naming/organising app (~25 GBP, trial limited by file count; check TMDb and TheDiscDB commercial terms; FileBot is $80 lifetime / $8 a year). Licence signing would be ECDSA (.NET 8 has no built-in Ed25519).
- The user has not chosen a next step on selling.

**Worktrees (leave alone until the PRs merge):** `ripdisc-safe-files` (#237), `ripdisc-share-email` (#238), `ripdisc-winforms` (undecided, from 2026-12-16).

### 2026-12-20 (local session) - NEXT SESSION items

1. Real-disc safety test (rip into `E:\DVDs\Ripdisc Safety Test` and run the checker), then merge #237; then #238, resolving the CHANGELOG conflict.
2. Decide the Gmail compose link for the share box (the mailto Ctrl+click opens nothing here).
3. Check whether the Million Dollar Baby artwork survived the rip; if deleted, restore it from the saved copies (ask the user first).
4. Find out what happened to the Deadliest Climb rip from the app on C: (and why the app offered C: and that title).
5. Delete `E:\DVDs\Ripdisc Safety Test` after the test (ask the user).
6. After the merges, pull main into the main checkout only when no rip is running; then remove worktrees `ripdisc-safe-files` and `ripdisc-share-email`.
7. Selling: the user to pick (research a separate organiser app, or stay free).
8. Carry forward the 2026-12-16 NEXT SESSION list unchanged; untracked `ripdisc-config.json.bak-20261029` is still undecided (do not commit, delete or move).

### 2026-12-16 - Open PR backlog merged (#212-#227), end-screen wording (#231), app music-CD/busy-drive/progress (#232) (main = 9d9ceb7)

**NONE of today's merges has been run on a real disc.** Full PowerShell suite on main afterwards: 33 files, 1651 tests, 0 failures (Windows PowerShell only; the known pwsh-only Test-SeriesEpisodeRename failure was not re-run in pwsh).

**End-screen Flyweight wording:** ripdisc #231 (142b359) and ripaudio #195 (a6a18ac). The line reads "Cut, annotate and export videos, / ideal for YouTube, Shorts, TikTok" over two rows; a "|" in a tool one-liner splits it over two rows and the link moves to the 4th row. Show-CoffeeBadge from all 7 scripts (2 ripdisc, 5 ripaudio) rendered in Windows PowerShell and pwsh: every row 72 columns. Not seen at the end of a real run.

**Backlog merged (each updated with main, conflicts resolved, tests run, sign-off comment, squash):**
- #212 (261401a) `-Series 4` numeric title question; Test-NumericSeriesTitle 14/14.
- #214 (19db4ea) eject when Step 1 skipped; Test-EjectAfterSkip 6/6.
- #213 (0690ffa) unfinished-rip resume prompt + typed words search. Conflict with #212 in rip-disc.ps1: kept both, unfinished-rip check first, then the numeric-title question. RipTickets 47/47, TitleSuggestions 115/115.
- #216 (033bfd5) partial MakeMKV save stops and asks. Load-Config.ps1 conflict with #212 (both added functions at the same line): the first "keep both" lost two shared closing lines and the file failed to parse; rebuilt as main + #216's 60 lines, fixed in a follow-up commit before merge. PartialMakeMkvSave 26/26. Test-OutputDriveAndGenre hung once on that branch (killed), then passed 52/52 on reruns there and on main: treat as the known occasional hang.
- #225 (ed400f4) music library offer rips after 10 s (was the main checkout's branch). AutoVideoDrive 121 passed, NoDiscGuard 37 passed.
- #227 (4ed8846) films split across discs (`-FilmPart`). Real conflict with #213: Get-ContinueRipCommand keeps both -FilmPart and -AsParams, with #227's `$script:DocumentaryPart` renamed `$script:FeaturePart`. **Gap found and fixed in the merge:** rip tickets did not carry -FilmPart, so a resumed film part would have been named as a whole film; `$ticketRipParams` and `$ticketContinueParams` now carry it. Test-RipTickets 49/49 (2 new); Test-DocumentaryPartNaming check updated (44/44); FilmPart 31/31, MovieFolderNaming 179/179.
- #219 (849332d) 2026-12-04 session notes, placed in date order (#218 closed; the gap hint became #223).

**Housekeeping:** main checkout moved from feature/music-offer-auto-rip to main (that local branch deleted). Removed worktrees and local branches: ripdisc-numeric-title, -eject-skip, -resume, -partial-save, -film-parts, -notes-1204, ripdisc-combined, ripdisc-merge3. Local branch `integration/open-prs` KEPT (unpushed commits, all its PRs are merged; may be deleted).

**#232 RipDiscGui.exe (MERGED 9d9ceb7, at the user's request with real checks owed):**
- Trigger: audio CDs in D: and G:; "From disc" said the label "Audio CD" does not name the title, and Start rip would have sent the CD to MakeMKV. The drive list now marks music CD / DVD / Blu-ray; a music CD's From disc or Start rip asks "Start ripaudio for D: now?" and opens `rip-audio.ps1 -Drive D` in its own PowerShell window (-NoExit -ExecutionPolicy Bypass -File, no -EncodedCommand), -OutputDrive only when changed from the config default; with no ripaudio beside ripdisc it shows the command. New RipDisc.Core `DiscType` (port of Get-DiscTypeLabel) and `RipAudioLauncher` (finds ../ripaudio/rip-audio.ps1 walking up from the exe).
- Busy drives: the app reads ripaudio's drive claims (%LOCALAPPDATA%\RipTools\drive-claims) and running cyanrip "-d X:" command lines (WMI, System.Management 8.0.0) before touching drives; busy drives show "(busy - another rip is using it)" and are never read, ripped or offered to ripaudio. New `BusyDrives` (port of Get-RipDriveClaimLetters / Get-CyanripBusyDrives). Verified live (ripaudio was ripping D: and G:): both found by claims and by cyanrip. **MakeMKV-busy drives are NOT detected by the app yet.**
- Progress bar (user request): MakeMKV runs with --progress=-same; new `ToolProgress` parses "Total progress - N%" and HandBrake "Encoding: task 1 of 1, N % (... ETA ...)". Window shows "Ripping the disc (MakeMKV): 17% - about 25m left", then "Encoding file 2 of 5 (HandBrake): 46% - about 5m left for this file" (bar across all files); progress lines no longer fill the log; console RipDisc.exe redraws one progress line.
- Log text larger (Consolas 11, was 9.5) and word wrap on.
- Build 0 warnings, C# tests 113/113 (34 new). Checked by drawing the window offscreen with sample output. **NOT seen:** a real rip from the app (bar moving), the ripaudio dialog on a free music CD, insert/eject refresh.
- Worktree `ripdisc-winforms` still exists (branch fix/gui-audio-cd, built RipDiscGui.exe, copy of ripdisc-config.json); undecided whether it stays as the place the app runs from.

**Deferred by the user:** running ripaudio INSIDE the app (add a "don't ask"/unattended mode to rip-audio.ps1, ~20 Read-Host prompts, -ProcessQueue already auto-answers several; the app would run it with output in the log panel). User picked it, then said "do this later".

### 2026-12-16 - NEXT SESSION items

1. Real checks for #232: rip a DVD from RipDiscGui.exe and watch the bar; a free music CD -> From disc -> Yes starts ripaudio; insert/eject refresh.
2. Real-disc checks for today's merges, starting with #216 (Extras Season 2 Disc 1 needs re-ripping anyway: `.\rip-disc.ps1 -Series -title "Extras" -Season 2`) and #227 (a film's Disc 2 with -Disc 2 asks Part 2); then #213 resume, #212, #214, #225.
3. Decide: keep or remove the `ripdisc-winforms` worktree; delete local `integration/open-prs`.
4. Later (deferred): rip audio CDs inside the app via an unattended rip-audio.ps1 mode.
5. App: detect drives busy with a MakeMKV rip (only ripaudio/cyanrip detected now).
6. Tag v1.1.0 once some real checks pass (release-manager draft exists).
7. Carry forward the 2026-12-15 and older NEXT SESSION lists unchanged; untracked `ripdisc-config.json.bak-20261029` still undecided (do not commit, delete or move).

### 2026-12-15 - Simple Windows app RipDiscGui.exe (PR #228 MERGED, main = 1f56f53)

**#228 (squash 1f56f53):** user asked for "a simple winforms app for ripdisc". New `RipDisc/RipDisc.WinForms` project (AssemblyName RipDiscGui, net8.0-windows, code-only forms, no designer) over the existing C# `RipPipeline` / `QueueProcessor`. Files: MainForm.cs (title + From disc button, TV series + season, disc, disc drive, output drive with free space, Queue / Blu-ray checkboxes, Start rip / Cancel / Process queue / Open logs, coloured RichTextBox log, status bar), WinFormsRipUI.cs (IRipUI: output via BeginInvoke, Confirm/Choose via Invoke; a dismissed dialog or disposed form returns no/-1), ChoiceDialog.cs. Cancel uses the pipeline's CancellationToken; closing mid-rip asks, cancels, and closes when the pipeline returns.
**Title from the disc label:** new `RipDisc.Core/DiscLabel.cs` (port of `Clean-DiscName` in rip-disc.ps1, returns title + season/disc hints; generic labels like Audio CD, DVD_VIDEO, BDROM give null). Also strips separate `S1` / `D2` tokens, which the PowerShell version does NOT ("SILICON VALLEY S1 D2" -> "Silicon Valley"). Filled when the window opens, on drive change and on WM_DEVICECHANGE (disc insert/eject); a typed title is never replaced automatically; From disc always fills. Optical drives are read off the UI thread with a 3 s limit per drive ("(busy, not answering)"); MakeMKV is never asked. User chose this (label only) over disc-type detection, TheDiscDB, IMDb suggestions or a MakeMKV info query (rejected: slow, can disturb a rip in another drive).
**Tests:** build 0 warnings; C# tests 79/79 (16 new DiscLabelTests). Window opened and screenshotted on this PC: real disc DIRE_STRAITS in D: filled "Dire Straits". **No rip started from the app; insert/eject refresh not seen live** (the two unticked PR boxes).
**Same features as RipDisc.exe:** none of the PowerShell-only features (title discovery, series episode naming, music-CD offer, resume).
**Worktree:** `ripdisc-winforms` now sits on `main` (gh pr merge switched it), so the main checkout cannot check out main until it is removed. Main checkout untouched, still on `feature/music-offer-auto-rip` (commits 8fdeaca, f1e29f7; no PR seen this session).

### 2026-12-15 - NEXT SESSION items

1. Real checks for #228: a real rip from RipDiscGui.exe (build with RipDisc\build.bat; config is found by walking up from the exe), and insert/eject a disc with the window open.
2. Remove the `ripdisc-winforms` worktree (user to decide).
3. Optional: disc-type detection in the app (tick Blu-ray for BDMV, point an audio CD at ripaudio); later a TheDiscDB / IMDb "Look up" button.
4. Optional: make PowerShell `Clean-DiscName` also strip separate S1 / D2 tokens to match the C# DiscLabel.
5. Decide what happens to `feature/music-offer-auto-rip` (main checkout's branch; check whether it has a PR).
6. Carry forward the 2026-12-05 and older NEXT SESSION lists unchanged. Untracked `ripdisc-config.json.bak-20261029` still undecided (do not commit, delete or move).

### 2026-12-07 - Unblock Downloaded Scripts on First Run (branch `fix/unblock-downloaded-scripts-on-first-run`)

Trigger: GitHub traffic (Insights > Traffic) showed real outside visitors beyond the
user and their one known collaborator - mostly their own YouTube video and Reddit
comments driving clicks, but one genuine stranger (replying to the user's own YouTube
comment) reported a PowerShell "unblock file error" after following the README's
Getting Started steps. Diagnosed before any log/repro was available, from the project's
own files: a GitHub ZIP download tags every extracted file with Windows' Mark of the
Web, and PowerShell refuses to load a blocked+unsigned script under `RemoteSigned`
("... is not digitally signed. You cannot run this script..."). `Start.bat` already
neutralizes this for `setup.ps1` itself (`-ExecutionPolicy Bypass`), but nothing
unblocked `rip-disc.ps1`/`continue-rip.ps1`/etc. before README step 3 tells the user to
run them directly in a plain PowerShell window.

**Fix:** `Start.bat` runs `Get-ChildItem -Recurse -Include *.ps1,*.psm1 | Unblock-File`
(under Bypass) before launching `setup.ps1`. `setup.ps1` does the same for itself in a
non-fatal `try`/`catch`, covering the "run `.\setup.ps1` directly" shortcut. The
"skip setup entirely" shortcut has no code path to fix it from (the user's very first
action is the blocked script itself) - covered instead by a new README Troubleshooting
subsection with the exact error text and the one-line manual fix / `-ExecutionPolicy
Bypass` alternative. New `tests/Test-UnblockOnFirstRun.ps1` (13/13): extracts the real
`try`/`catch` from `setup.ps1` via the parser and runs it against a temp dir; confirmed
live on this (Linux) host that `Unblock-File` itself throws "The cmdlet does not support
Linux" and the `try`/`catch` swallows it without halting setup, which is exactly the
same shape of protection a Windows-only edge case (FAT32/network volume, no ADS
support) would need.

**Testing status:** `pwsh` 7.4.6, this (non-Windows) session only. Parser: 0 errors.
Full suite run via `git stash` before/after: identical 11 pre-existing failures both
times (registry drives, `$env:LOCALAPPDATA`, spawning `powershell.exe` - all
Windows-only gaps, none caused by this change). **Not exercised on real Windows** -
`Unblock-File`/Zone.Identifier is NTFS-only and this sandbox cannot reproduce the actual
bug mechanism at all, only the script logic around it. Real confirmation needs: download
the ZIP (not `git clone`, which never sets Mark of the Web) on a Windows machine,
extract, run `Start.bat`, then open a **new** plain PowerShell window and run
`.\rip-disc.ps1` directly - should no longer show the "not digitally signed" error.

**Outstanding Work for Future Sessions:**
- Real-Windows confirmation of this fix (see above).
- The stranger's original report (ripping Workaholics S1, NTSC, UK, episode 1 repeating
  a chunk right at the old ad-break point) is a SEPARATE, unrelated issue - almost
  certainly baked into that disc's own broadcast-master content, not a ripdisc bug. Not
  investigated further this session; no reply was sent (user declined).
- CLAUDE.md session notes here had a one-entry gap before this (last entry was
  2026-12-05; CHANGELOG.md's 2026-12-06 `-RipAudio` entry has no matching CLAUDE.md
  note) - not backfilled this session, out of scope for this fix.

### 2026-12-05 - No-disc guard (#208) and music offer skips the ripping drive (#221) merged (main = 2b3b011)

**#208 MERGED (2d13823):** `fix/no-disc-guard`; CHANGELOG.md/CLAUDE.md conflicts with main resolved by keeping both; full suite 26/26 in Windows PowerShell. Its "all drives empty" PR box was never ticked (merged at the user's request).
**#221 MERGED (2b3b011):** trigger: Death Rides a Horse ripping D:, audio CD in G:, Music library picked, [R] handed D: to rip-audio.ps1 (which warned D: held DEATH_RIDES). While another MakeMKV rip runs, the offer now marks busy drives without asking MakeMKV (`Get-MakeMkvBusyDrives` from the running rip's log / volume label, plus cyanrip and rip-audio claims). New `Select-MusicOfferDrive` offers a free "Audio CD" drive first (default first; MakeMKV never rips an audio CD, so this holds even when a rip's drive cannot be told), else a free drive, never a busy one; none means no [R]. Live check with the rip running: D: busy from its log, G: offered, ~1 s. User confirmed on a real run. Test-AutoVideoDrive 101/101.
**Known failure (pre-existing, also without #221):** in pwsh only, Test-SeriesEpisodeRename "overrides from the edit prompt always win" fails.
**Worktrees:** `ripdisc-library-order` removed (PR #218 CLOSED unmerged; branch still on GitHub). Kept: `ripdisc-combined` (integration/open-prs, 9 local commits, not pushed), `ripdisc-merge3` (detached, local merges), `ripdisc-eject-skip` (#214), `ripdisc-notes-1204` (#219), `ripdisc-numeric-title` (#212), `ripdisc-partial-save` (#216), `ripdisc-resume` (#213).
**Other session:** `feature/series-episode-gap-hint` (24d0927, "WIP, not reviewed") was created and pushed by another session from previously uncommitted SeriesEpisodes.ps1 changes; the main checkout is on it. No PR yet; user has not decided.
**ripaudio (same session):** PR #187 (bordered release-picker table, single release as a one-row table) open, stacked on #183; see ripaudio's CLAUDE.md.

### 2026-12-05 - NEXT SESSION items

1. Decide whether `feature/series-episode-gap-hint` (other session's WIP) gets a PR.
2. Review/merge open PRs #212, #213, #214, #216, #219; then remove worktrees `ripdisc-combined` and `ripdisc-merge3`.
3. Investigate the pwsh-only Test-SeriesEpisodeRename failure above.
4. See ripaudio #187's table on a real CD (ripaudio notes); merge #183 first.
5. Real check of "No disc in any drive" (#208's unticked box).
6. Carry forward the earlier NEXT SESSION lists unchanged. Untracked `ripdisc-config.json.bak-20261029` is still undecided (do not commit, delete or move).


### 2026-12-04 - Library question after the title (PR #218); ripaudio work was the main thread (main = 73e897c)

**Since then (added 2026-12-16):** #218 was closed unmerged; the gap hint became #223 (merged); #208, #210-#214, #216 are merged.

**PR #218 OPEN, not merged** (`feature/library-after-title`, 6a183e3, worktree `ripdisc-library-order`). Base is `fix/no-disc-guard` (stacked on #208). Change its base to `main` before #208's branch is deleted, or GitHub may auto-close it. The library question now comes after the title: internal `-AskLibrary` switch carried in `$script:LaunchParams`; `Read-LibraryChoice` gained `-Series` and `-For "Title (DVD)"`; `Get-AudioCdOffer` asks audio CD or video before the title and replaces the music-library offer. 26 test files pass in Windows PowerShell; in pwsh Test-SeriesEpisodeRename "overrides from the edit prompt always win" fails with or without the change. Merges cleanly with ripdisc's local `integration/open-prs` (worktree `ripdisc-combined`). **Not run on a real disc, and NOT in the main checkout the user runs.**

**Open ripdisc PRs (all unmerged):** #208, #210, #211, #212, #213, #214, #216, #218.

**Main checkout state (left alone):** on `fix/no-disc-guard`, uncommitted SeriesEpisodes.ps1 and tests/Test-SeriesEpisodeRename.ps1 edits that this session did not make (owner unknown; the 2026-12-02 notes say they are the "Missing: E01..." gap hint). Untracked `ripdisc-config.json.bak-20261029` still undecided (do not commit, delete or move). `integration/open-prs` in `ripdisc-combined` is local only.

**ripaudio:** the rest of this session was in the ripaudio repo (PRs #183, #184, #185). See ripaudio's CLAUDE.md under 2026-12-04. The main ripaudio checkout is on its local-only `integration/open-prs`.

### 2026-12-04 - NEXT SESSION items

1. Chris Rea "God's Great Banana Skin" move and tag (ripaudio notes; needs the user's OK).
2. Put #218 into the main ripdisc checkout (needs the user's OK), keeping the uncommitted edits there.
3. Check the Toploader "Onka's Big Moka" rip (ripaudio).
4. Real-disc checks for #218 and the 2026-12-02 list.
5. Merge when the user wants: ripdisc #208 then #218 (retarget to main first), and ripaudio #180, #183, #184, #185.
6. Find out who owns the uncommitted SeriesEpisodes.ps1 edits.
7. Carry forward the 2026-12-02 and older lists unchanged.

### 2026-12-02 - Why no resume prompt or clock ETA, partial-save PR #216, combined branch (main = 3a2df27 at start)

**Why the user saw no "continue unfinished rip" prompt and no clock-time ETA:** both are finished but sit in unmerged PRs (#213 resume, #211 ETA clock). Real rips run from the main checkout, which is on `fix/no-disc-guard` (#208) and has neither. Rips started before #213 have no ticket, so they are never offered for resume.

**PR #216 opened** (`fix/partial-makemkv-save`, worktree `ripdisc-partial-save`). Trigger: Extras S2 Disc 1 on 2026-12-01, MakeMKV saved 3 of 6 episodes (t00, t01, t03) and they were silently encoded as E01-E03 (the third is really episode 4). Now Step 1 reads "N titles saved, M failed" (`Get-MakeMkvSaveSummary`, `Get-PartialRipWarning`, `Read-PartialRipChoice` in Load-Config.ps1), beeps, names the failed titles and asks [C] carry on / [S] stop. Also applies after a stuck-sector watchdog kill (total from "Saving N titles"; the newest file is named as probably cut short and kept). Part-written files of failed titles become `.mkv.failed`. The end screen shows INCOMPLETE DISC. There is no in-place [R]etry: S, then rerun. Test-PartialMakeMkvSave 26/26 in powershell.exe and pwsh; the branch's other test files pass (Test-SeriesRetroRename took ~7 min because encodes were using the CPU; it timed out at 150 s first, then 157/157); Test-OutputDriveAndGenre not run. **Not seen on a real damaged disc.**

**Local combined branch (NOT pushed):** `integration/open-prs` in worktree `ripdisc-combined` = origin/main + all seven open PRs, merged in order #208, #210, #211, #212, #214, #213, #216. Conflicts: CHANGELOG.md and CLAUDE.md (union merge, so CHANGELOG entries there are not newest-first), rip-disc.ps1 (#213 vs #212: kept both, unfinished-rip check first, then the numeric-title question), Load-Config.ps1 (#216 vs #212: both functions kept). Edited scripts parse. **The full suite was still running at session close: result unknown, do not claim a pass.** `ripdisc-config.json` not copied there yet.

**Done on F: late on 2026-12-01 (user's request):** Extras Season 0 files `Extras-S02-E06/E07.mp4` renamed to `Extras-S02-D2-Extra10/Extra11.mp4`; `F:\Series\Extras\Season 2\Disc1` renamed to `Disc1-partial`. Disc 1 still needs re-ripping (clean the disc, preferably drive G:). In Disc1-partial, E03 is really episode 4, and episodes 3, 5, 6 are missing.

**Uncommitted in the main checkout (left alone):** SeriesEpisodes.ps1 and tests/Test-SeriesEpisodeRename.ps1 ("Missing: E01..." gap hint); untracked `ripdisc-config.json.bak-20261029`. Live jobs at ~07:20: MakeMKV Sanjuro (D:) and The Hidden Fortress (G:); HandBrake via continue-rip for Throne of Blood and Seven Samurai to E:. Open feature PRs #208, #210, #211, #212, #213, #214, #216 are all unmerged; no release tagged.

### 2026-12-02 - NEXT SESSION items

1. Run/check the full suite on `ripdisc-combined` if its result was not seen (baseline 0 failures); run Test-OutputDriveAndGenre only when no rip is running.
2. User decision pending: (a) merge all seven PRs (recommended) and switch the main checkout to main once rips finish, keeping the uncommitted gap changes; (b) copy ripdisc-config.json to ripdisc-combined and try it on real discs first; (c) merge only #208, #211, #213. #210 goes with ripaudio #182.
3. Re-rip Extras Season 2 Disc 1 and fix numbering.
4. Real-disc checks per PR, including #216's, then v1.1.0.
5. Decide the fate of the uncommitted gap-hint changes; F:\Series\4\Disc1 cleanup (ask first).
6. Carry forward the 2026-12-01 and older lists.

### 2026-12-01 - Five feature PRs open, none merged (#208, #211, #212, #213, #214) plus end-screen #210; main = b8e42f7

**Decision (user):** PRs only; merge each after a real-disc test. No tag, no GitHub release. Everything below is **NOT yet run on a real disc** unless stated. Each PR lives in its own sibling worktree (kept in place; the user tests from them). The main checkout stayed on `fix/no-disc-guard` with uncommitted `SeriesEpisodes.ps1` / `tests/Test-SeriesEpisodeRename.ps1` changes (a "Missing: E01..." gap message via `Get-SeriesEpisodeGaps`, origin unknown, not committed, stashed or touched) and the untracked `ripdisc-config.json.bak-20261029`.

**#212 `fix/numeric-series-title` (`..\ripdisc-numeric-title`, e21c0fa):** a real `.\rip-disc.ps1 -Series 4` (Detectives season 4) bound 4 to `-title` (`-Series` is a switch), skipped title discovery and ripped to `F:\Series\4` as `4-S01-E01`. New `Resolve-NumericSeriesTitle` (Load-Config.ps1) asks [S] Season N + find the title (Enter) / [T] keep as title / [A] abort, before the drive prompts; with `-Season` given the choice is [F] find title. Test-NumericSeriesTitle 14/14.

**#211 `feature/rip-eta-clock` (`..\ripdisc-eta-clock`, ddf9a6e):** ETA shown as a 24-hour finish time, "ETA ~18:58 (27m left)" ("tomorrow" past midnight), elapsed without seconds (`Format-RipEtaText`). An earlier session left it uncommitted; committed today. Test-MakeMkvProgress 30/30. Noticed: the first 10% milestone fires during the disc scan ("10% complete, ETA ~1m 12s" at 8 s); idea only, not done.

**#213 `feature/rip-resume-prompt` (`..\ripdisc-resume`, 5577b70):** rip tickets in `%LOCALAPPDATA%\RipTools\rip-tickets` (new `RipTickets.ps1`, shared by rip-disc.ps1 and continue-rip.ps1). Written at Step 1, updated per step / MakeMKV milestone / encode file (`PartialFile`), deleted on a normal end (queue mode too); continue-rip removes it on success. The next run asks before the output-drive prompt (no drive access): [C] continue (continue-rip `-FromStep handbrake/organize/open` via `Get-ContinueRipCommand -AsParams` splat, or rip-disc again for Step 1 with "put the disc back in"), [D] discard (no files touched), [S] skip. Only the half-written MP4 written after the ticket marked it is deleted. Live owners (pid + start time) are never offered. Skipped when input is redirected or `RIPDISC_SKIP_RESUME_CHECK=1`. Also in this PR: typed words (3+ chars) at "Pick a title" run a search (offline they become the title). Test-RipTickets 47/47 (both shells), Test-TitleSuggestions 115/115. Rips interrupted before this change have no ticket. Trigger: the Detectives 19:20 / 19:22 runs left MKVs in `C:\Video\The Detectives\Season3\Disc1`, logs with no end marker.

**#214 `fix/eject-when-skipping` (`..\ripdisc-eject-skip`, d19ce4c):** "[3] Continue with existing files" skipped the eject (it lived inside the rip block). Eject now runs on both paths, not with `-NoEject` or an empty drive. Test-EjectAfterSkip 6/6 (fails on old main).

**#208 `fix/no-disc-guard` (main checkout, now c524e2b, pushed):** `Win32_LogicalDisk` (DriveType 5) timed out 3 x 5 s ("general error") while MakeMKV retried bad sectors on D: (Extras S2 disc 1, MEDIUM ERROR / READ OF SCRAMBLED SECTOR), so a second run said "D: is busy ... no other drive holds a DVD or Blu-ray" with Extras Disc 2 in G:. `Get-OpticalDriveMedia` now probes each optical drive on its own, in parallel, through a C# Task helper (`RipDiscDriveProbe`, Add-Type) with a 4 s limit; letters come from `DriveInfo.GetDrives()`; an unanswered drive counts as MediaLoaded with `Unanswered` true. Live: both drives with labels, ~0.2 s per call, ~2.7 s on the first (compile). Test-NoDiscGuard 37/37, Test-AutoVideoDrive 88/88. Still owed: a real second-window run picking G: while D: rips (and the earlier unticked boxes: all drives empty, explicit empty `-Drive`).

**End screens:** ripdisc #210 (drops Waffley) open; ripaudio #182 drops Waffley AND ripdisc (only Flyweight left; a single entry needs a leading comma `,@(...)`), pushed 62ec756, all five ripaudio scripts render 72 wide. Merge #182 together with #210.

**Release-manager check:** proposed v1.1.0 (last release v1.0.0 on 2026-03-11, 126 commits since). The combined tree of #208, #210-#214 on origin/main b8e42f7: 28 test files, 0 failures (baseline main 24 files, 0 failures). Test-OutputDriveAndGenre NOT run (it runs the real script to MakeMKV's drive lookup and hangs while a real rip runs; one hung run was killed). Earlier failures on the resume branch (Test-DiscoveryScan 4 fails, Sanitization 48/49, SeriesRetroRename no result line) did not reproduce on the combined tree, probably caused by the live rips; re-run when idle. Release notes draft and owed-check list: `C:\Users\sjbeale\.claude\agent-memory\release-manager\`.

**Why "an older version" runs:** the user runs from the main checkout on `fix/no-disc-guard`; local main is behind origin/main; today's work is in sibling worktrees. To try a PR before merge, run from its worktree folder after copying `ripdisc-config.json` there (git-ignored).

**Answered, no code:** "Title #2 (2:51:35) was skipped due to navigation error" is MakeMKV's own wording for a play-all title whose navigation is deliberately broken (copy protection); harmless, the episodes rip separately. Offered, not done: a dim "nothing lost" note under that line.

**Real rips today:** The Detectives (1993, tt0096565) seasons 2-5 to `F:\Series\The Detectives`; Extras (2005, tt0445114) Season 2 Disc 1 (D:, label U5_8247343_A) and Disc 2 (G:, U5_8247343_B, `-Disc 2 -StartEpisode 6`). The accidental `F:\Series\4\Disc1` (Detectives season 4 disc 1 under title "4", files `4-S01-E0N`) still exists: user to check/move it; not touched.

### 2026-12-01 - NEXT SESSION items

1. Real-disc checks per PR: #211 ETA line; #212 `-Series 4` prompt; #213 interrupt a rip then resume, and a typed search at "Pick a title"; #214 eject after [3]; #208 "No disc in any drive" with empty drives, explicit empty `-Drive`, and a second window picking G: while D: rips.
2. Then merge in this order: #208, #210 (with ripaudio #182), #211, #212, #214, #213, rebasing and reconciling CHANGELOG each time (newest entries on top); full suite before each merge.
3. Switch the main checkout to main only when no rip is running, keeping the uncommitted SeriesEpisodes gap-message changes; user to decide their fate (own branch, or discard).
4. When idle, run Test-OutputDriveAndGenre and re-run Test-DiscoveryScan, Sanitization and SeriesRetroRename.
5. Tag v1.1.0 after some real checks (draft in the release-manager memory folder).
6. Optional: a dim "nothing lost" note under MakeMKV's "skipped due to navigation error" line; skip the 10% milestone during the disc scan.
7. `F:\Series\4\Disc1` cleanup: user decision (ask first).
8. Carry forward the earlier NEXT SESSION lists unchanged (2026-11-27 and older), including the undecided untracked `ripdisc-config.json.bak-20261029` (do not commit, delete or move).
### 2026-11-27 (evening) - No-disc guard and "anything to rip?" check (branch `fix/no-disc-guard`, PR open, NOT merged; main = cf257dd)

**Trigger 1:** a real run with D: empty. MakeMKV lists drives, not discs, so the scan found 0 titles and auto-discovery offered title searches. **Fix:** NO DISC GUARD after the audio CD guard and before discovery (also runs with -title). `Get-DriveDiscState` returns 'ok' / 'empty' (Win32_CDROMDrive.MediaLoaded false: "No disc in D: - nothing to rip.", [R] Retry / Enter stop) / 'unreadable' (waits up to 15 s, then [R] Retry / [C] Carry on anyway / Enter stop). Helper `Test-DriveMediaLoaded`.
**Trigger 2:** a run asked for output drive and library, then said "D: is busy with another rip, and no other drive holds a DVD or Blu-ray". **Fix:** "ANYTHING TO RIP?" check before the output drive prompt (`Get-FreeDiscSummary`, `Get-NothingToRipMessage` in Load-Config.ps1). Windows only, ~1.5 s: drives with a disc minus running rips (makemkvcon `mkv` processes, cyanrip -d letters, live rip-audio claims). Messages "No disc in any drive - nothing to rip." or "Every disc in a drive (D:) is already being ripped (1 rip running) - nothing new to rip." with [R] Retry / Enter stop. If Windows cannot be asked, it carries on. `RIPDISC_SKIP_DISC_CHECK=1` turns it off; Test-OutputDriveAndGenre sets it for its real-script runs (they hung at the prompt without it).
**Tests:** Test-NoDiscGuard 25/25 (powershell.exe and pwsh); full suite 26 files pass. Live: with The Girl With All the Gifts ripping in D: and no other disc, summary Loaded 1 / Busy 1 / Free 0 with the "already being ripped" message. **Not yet seen with all drives empty.**
**Unticked PR boxes:** all drives empty, `.\rip-disc.ps1` shows "No disc in any drive" before any question; explicit empty `-Drive` with a disc elsewhere shows the per-drive "No disc in X:" guard.

### 2026-11-27 (evening) - NEXT SESSION items

1. Real check of the "No disc in any drive" message with empty drives, then merge `fix/no-disc-guard` via the repo workflow (sign-off comment, `gh pr merge --squash --delete-branch`).
2. ripaudio: build one cyanrip run per track (check cue/log behaviour first), test on a real CD, decide on the draft PR (ripaudio #180). cyanrip writes nothing until the whole disc is done, so its staging is not effective yet; see ripaudio's CLAUDE.md.
3. G: is the WD Elements USB disk (it was also F: in earlier notes).
4. Carry forward the earlier NEXT SESSION lists above unchanged (2026-11-26, 2026-11-25, 2026-11-24 and older, plus the PR boxes #205 end screen and #206 music offer skipping a claimed drive).
5. Still undecided: untracked `ripdisc-config.json.bak-20261029` (do not commit, delete or move).

### 2026-11-27 - Pointer: ripaudio work only (main = f6ac028)

This session mostly ran in the ripaudio repo (launched from here); the only ripdisc code changes were #205 and #206 below. ripaudio PRs #173 (87217f4, `[unknown]` album artist + `-LiteralPath` everywhere), #174 (76c1631, compilations go to `Various`) and #175 (86108ff, Disc N of a set takes its titles from the sibling disc's MusicBrainz release; prints the cdtoc attach link) were merged after a real Pure Guitar Moods rip; none run on a real rip yet. Full notes and the NEXT SESSION list are in ripaudio's CLAUDE.md under 2026-11-27. Later the same day: ripdisc PR #205 (ae99475, matching `Show-CoffeeBadge` redesign with icons, 72 columns, coffee at both ends; ripaudio twin #177; not seen on a real run) and PR #206 (f6ac028, the music-library offer treats drives claimed by rip-audio.ps1 as busy via `Get-RipDriveClaimLetters` reading `%LOCALAPPDATA%\RipTools\drive-claims\<letter>.claim`; ripaudio twin #178; Test-AutoVideoDrive 88/88, suite 25 files; not run live). Pure Guitar Moods Discs 2-4 were fixed by hand (see ripaudio notes). Real-run PR boxes still to tick: #205 end screen, #206 music offer skips a just-claimed drive. ripdisc's own video rips write no claims (optional idea). The ripdisc NEXT SESSION lists above are otherwise unchanged. Untracked `ripdisc-config.json.bak-20261029` is still undecided (do not commit, delete or move).

### 2026-11-26 - Next free drive during a rip (#201), summary tables (#202), end-screen links (#203) (main = bf1e64c)

**#201 MERGED (bf1e64c):** trigger: King George ripping D: (disc:1), Meek's Cutoff in F:, run without `-Drive` timed out after 20 s because the MakeMKV drive query waits behind a running rip (earlier second rips only worked inside the 5 min drive cache). New `Get-MakeMkvRips`, `Get-MakeMkvBusyDrives` (busy letter from the running rip's log "Drive: X:" line whose MakeMKV command names that disc:N and folder; `-DriveIndex` logs not trusted; else a unique volume label matching the title folder), `Get-FreeDriveIndex` (if every other drive is busy and indices are known, the free index is the number left; MakeMKV not queried). A busy default drive goes through `Select-AutoVideoDrive` (switch/ask/stop); `-Drive` naming the busy drive stops at once; the MakeMKV query waits 60 s (not 20 s) while another rip runs. Enter = Y at "[Y] Accept (Enter) / [E] Edit title / [A] Abort". Verified live (D: busy, F: picked, disc:0; the real Meek's Cutoff run worked). Test-AutoVideoDrive 84/84. **Open PR boxes:** Enter at Discovered Metadata on a real run; two free drives with DVDs asks which.

**Summary tables (PR #202, MERGED):** "Discovered Metadata" and "Ready to rip" print as two-column ASCII tables (`Split-TableText`, `Format-InfoTable`, `Write-InfoTable` in rip-disc.ps1; IMDb link on its own row; empty rows dropped; wraps within the column; fits console width; colours kept). tests/Test-InfoTable.ps1 15/15, full suite 25 files pass. CHANGELOG has the entry. **Not yet seen on a real rip.** 

**End-screen links (ripdisc PR #203, ripaudio PR #172, both squash-merged):** the "More free tools by me" section of `Show-CoffeeBadge` was dim and easy to miss. Now "click a link to try one:", tool names bright green, one-liners light grey, URLs bright cyan behind a `>>` marker (no OSC 8; Windows Terminal makes URLs Ctrl+clickable). Every line 64 wide in powershell.exe and pwsh. **Waffley correction:** it was described as "learn a language through colours"; it is a language game (vocab, verbs, typing, speaking). One-liners: ripaudio "Rip audio CDs to FLAC or MP3, fully tagged"; Flyweight "Cut, annotate and export YouTube videos"; Waffley "Language game: vocab, verbs, typing, speaking"; in ripaudio the first entry is ripdisc "Rip DVDs and Blu-rays to MP4, titles looked up". **Open wording question:** the user may want different wording for the ripdisc line. No test covers Show-CoffeeBadge. Not seen on a real rip.

### 2026-11-26 - NEXT SESSION items

1. After real runs, tick #201's two PR boxes (Enter at Discovered Metadata; two free drives with DVDs asks which).
2. See the summary tables (#202) and the new end screen (#203, ripaudio #172) on a real rip, then tick the PR boxes. All three are merged; worktrees removed.
3. Optional: waffley.app's meta description says 6 languages while its README says 7; fix the site.
4. Decide whether the ripdisc one-liner in ripaudio's end screen needs different wording.
5. Still undecided: untracked `ripdisc-config.json.bak-20261029` (do not commit, delete or move).
6. Carry forward the 2026-11-25 lists (real-disc checks for #192, #199 progress bar, #195 end screen; F: leftovers from #185; Snout back on the end screen once snout PR #26 is done).

### 2026-11-25 (evening) - Open PR backlog cleared, leftover progress bar, ripaudio end screen (main = b7274a0, 24 test files pass)

**Merged (each rebased onto main, CHANGELOG conflicts resolved, full suite passing before merge; none run on a real disc):** #184 b46aa7e (manifest append to any columns, no rename without a manifest), #175 af0ed21 (rename-series offers Season 1 for loose files; undo restores names only, files stay in Season N), #182 c916665 (year prompt word order + [N] never ask again), #183 8be408d (titles drop ':' etc. instead of '_'; old '_' folders kept via `Resolve-LegacySafeTitle`).
**#199 b7274a0:** the "stale bar from attempt 1" was not a missing `-Completed` (it already ran after each attempt; the Jean de Florette log shows attempt 2 was also ~21% at 6m18s). Rips run in Windows PowerShell 5.1 in Windows Terminal (default profile), where a Write-Host below a drawn bar leaves a dead copy in the scrollback. `Hide-RipProgressBar` now runs before every Write-Host in the MakeMKV loop. Test-MakeMkvProgress 23/23. **Not seen on a real rip** (possible flicker at each milestone).
**ripaudio #171 (79300f7):** "More free tools by me" (ripdisc, Flyweight, Waffley) in all five ripaudio scripts' `Show-CoffeeBadge`.
**#185 closed** (2026-11-01 evening notes, said #182-#184 were open). Its still-open items, carried here:
- `F:\Documentaries\Strike Force_ The Story of Sukhoi (2007)` has the old `_` name; rename to the no-underscore name? User has not decided. (#183 keeps using the `_` folder for that title until renamed.)
- `F:\Series\Silicon Valley\Season 3\Disc1`: episode titles were lost from 5 names (now `Silicon Valley-S03-E0N.mp4`); restore? Undecided. Do NOT run undo-rename.ps1 there (it would undo ALL rows back to raw names). Backup `rename-manifest.backup-20261101.csv` beside it.
- Check the "Super Carrier Airport at Sea" rip log for read errors ~17:11-17:12 on 2026-11-01 (a test briefly started a second MakeMKV on D:). Never script rip-disc.ps1 past the Ready-to-rip prompt.
- Ideas: "Pick a title" prompt should accept typed text as the title; warn before MakeMKV when disconnected drives will slow the scan; rename-series should leave already-titled S##E## files alone.

**Checked, not acted on:** remote `fix/series-extras-specials` is fully merged (its tip b4ae61a was in #152; the squash 685d9ea has the identical tree), safe to delete. `ripdisc-auto-drive` folder already gone. `ripdisc-config.json.bak-20261029` = the config from before `movieFolderNaming: "title-year"` was added (only difference), safe to delete; still the user's call.

### 2026-11-25 (later) - End screen lists my other free tools (PR #195; main = 3432813 at merge, 24 test files pass)

MERGED. Supersedes the "uncommitted at close" paragraph in the entry below: the end-screen edits were finished and merged as #195, nothing is left on `feature/end-screen-other-projects`.

**#195 (squash 3432813):** `Show-CoffeeBadge` in rip-disc.ps1 and continue-rip.ps1 gains a dim "More free tools by me" section below SiteGround: ripaudio (github.com/stephenbeale/ripaudio), Flyweight (github.com/stephenbeale/flyweight), Waffley (https://waffley.app). The coffee box stays first and brightest (user's request). Rendered; every row is 60 wide; both scripts parse. **Not yet seen at the end of a real rip;** the PR's last test box is unticked.

**Left out on purpose:** Snout. Its live site https://stephenbeale.github.io/snout/ was built with an empty VITE_API_URL, so searches 404, and the Flask API is self-hosted with the user's eBay keys. Added to snout's ROADMAP via snout PR #26 (e7b7fcc): host the API, rebuild, run the tests, then add Snout back here. Jellyfin Catalogue also left out: the live site shows the user's own library (~800 films), so it is not a tool for others; making it reusable would need a template repo without the data.

### 2026-11-25 (later) - NEXT SESSION items

1. See the end-screen section at the end of a real rip, then tick the last box on PR #195.
2. When Snout's roadmap item (snout PR #26) is done, add Snout back to the list in both scripts.
3. Consider the same section in ripaudio's end screen (not started).
4. The 2026-11-24 NEXT SESSION list still applies (see below); the untracked `ripdisc-config.json.bak-20261029` is still undecided: do not commit, delete or move.

### 2026-11-25 - Drive-free check before any drive access, logo (PRs #192, #193, #194, #195; main = 3432813, 24 test files pass)

All three MERGED. **#192 not yet run on real drives.**

**#192 (0be6f33):** "never touch a drive before it is known to be free". Trigger: a real run with ripaudio ripping D: (the default drive) and an audio CD in G:. Music library picked and [R] handed G: to ripaudio correctly, but rip-disc.ps1 had already done `Test-Path D:\` (the drive wake at the start of auto-discovery) before any check. The wake now runs after the audio CD / busy pre-check, and only when the drive is not in `Get-CyanripBusyDrives` and no other MakeMKV is running. Disc-type probing (`Get-DiscTypeLabel`) skips busy cyanrip drives (treated as 'Audio CD'). Test-AutoVideoDrive 62/62 (4 new; the order check fails on old main).
**#193 (ae18ba8):** first logo: assets/logo.svg/png/ico (yellow, black CD with hub ring), README top, `RipDisc.Cli.csproj` ApplicationIcon (built exe checked, icon extracted).
**#194 (9c01a94):** logo changed to the CD inside the flyweight project's film strip frame (dark rounded square, white sprockets, #ffd21f yellow; copied from `C:\Users\sjbeale\source\repos\flyweight\assets\icon.svg`). README render on GitHub verified.

**Also merged later the same day:** #195 (3432813) end screen lists the other free tools (ripaudio, Flyweight, Waffley) in `Show-CoffeeBadge` of rip-disc.ps1 and continue-rip.ps1. Nothing uncommitted left from this session.

### 2026-11-25 - NEXT SESSION items

1. Real-drive checks for #192, then tick its 2 boxes: (a) with ripaudio ripping D:, run rip-disc.ps1 and pick Music; D: is not woken or probed, the offer names G:, [R] hands G: over; (b) a DVD in the default drive still wakes and rips normally.
2. Optional: rebuild RipDisc.exe and check the icon in Explorer and the taskbar.
3. Carry forward the still-open 2026-11-24 NEXT SESSION items below (not repeated here).

### 2026-11-24 - Edit at "Ready to rip", disc-label cleanup, music-while-ripping fixes, README CR fix (PRs #188, #189, #190; main = 32be545, 24 test files pass)

All three MERGED. **Not yet run on real discs** (see NEXT SESSION).

**#188 (4805323):** README: three `.\rip-disc.ps1` examples had a literal carriage return (stray `\r` from #159).
**#189 (871ad3c):** `Clean-DiscName` drops mastering codes (`MICHAEL_COLLINS_B_16X9LB_PAL_1` -> "Michael Collins"); IMDb suggestion lookup retries with fewer leading words when there are no hits; Music library picked while another MakeMKV rip runs now offers ripaudio without probing drives; the drive-lookup timeout message no longer says to kill every MakeMKV (new `Get-MakeMkvProcessInfo`: active rip vs leftover process; it had pointed at the live Michael Collins rip, PID 36936).
**#190 (32be545):** "Ready to rip" prompt is `Enter = start, [E] Edit, [A] Abort`. Edit walks title, year (`-` = none), season (series), disc number, extras only, output drive, disc drive, then restarts rip-disc.ps1 with those params (`Read-ReadyToRipEdit`) so the clash checks re-run. `Get-TitleYear` finds `(YYYY)` anywhere; `Get-MediaFolderName` keeps a title that already holds the year. tests/Test-ReadyToRipEdit.ps1 12/12.

**Fixed by hand on F: (no code):**
- `F:\DVDs\Michael Collins (1996)`: two-sided PAL DVD. Now `Michael Collins (1996) - part1.mp4` (Side A 1:41:21), `- part2.mp4` (Side B 25:49 title, ends in credits), `extras\Michael Collins (1996) - Documentary.mp4` (Side B 51:14, Neil Jordan interview; frames checked). Stray `F:\DVDs\Michael Collins (1996)-extras (1996)` removed.
- Cleanup: removed merged worktrees ripdisc-core-extraction, ripdisc-docs-roadmap, ripdisc-specials (and local branches) and empty folders ripdisc-auto-drive, -bluray-tag, -claude-trim, -pr141-note, -library. Kept ripdisc-manifest / -notes / -sanitize (PRs #184, #185, #183 still OPEN). Remote branch `fix/series-extras-specials` still exists (not deleted).
- ripaudio side (see the ripaudio repo notes): #164-#166 merged; F:\Music Neil Diamond covers and Dire Straits Brothers in Arms titles repaired.

### 2026-11-24 - NEXT SESSION items

1. Real-disc checks, then tick the PR boxes: #189 Music library during a DVD rip shows the ripaudio offer and the timeout message names the active rip; #190 [E] Edit + restart, and "X (1996)-extras" is not asked for a year.
2. Check Jellyfin plays Michael Collins part1/part2 as one film.
3. Open PRs #183 (ripdisc-sanitize), #184 (ripdisc-manifest), #185 (ripdisc-notes): review and merge or close.
4. Musica Surfica (`F:\Music\Various\Musica Surfica`, ripped 2026-10-29) had the all-tracks-tagged-1 bug (fixed in ripaudio #166); it was renamed by another tool and follows the cue order, titles unverified against the album.
5. Optional (user has not chosen): barcode lookup via iTunes then Deezer (no key, no email) when MusicBrainz is down; on 38 logged barcodes iTunes found 20, Deezer 8; iTunes often returns deluxe editions, so use names only when the track count matches.
6. Multi-disc albums: Disc 1 and Disc 2 can pick different releases (Neil Diamond); consider defaulting Disc 2 to Disc 1's release (ripaudio).
7. Delete remote branch `fix/series-extras-specials` if confirmed merged. The untracked `ripdisc-config.json.bak-20261029` is still undecided: do not commit, delete or move.

### 2026-11-22 - Audio CD check before MakeMKV, music library offer, 20 s lookup + retry (branch `fix/audio-cd-before-makemkv`, worktree `ripdisc-audio-guard`)

Trigger: real run, Music library picked, audio CDs in both GP75N drives (D:, G:); "MakeMKV drive query timed out after 60s". MakeMKV retries ILLEGAL MODE reads on audio CDs; with both drives cold that passed 60 s, so the audio CD guard (after the lookup) was never reached. Warm, the same query took 5 s. BU40N was not connected (PnP) at the time.

**Built:** Windows-only pre-check before the lookup (`Get-WindowsOpticalDrives`, `Get-AudioCdShortcutDrive`, `Invoke-AudioCdGuard` shared with the old guard); music-library offer (`Test-MusicLibraryFolder` in Load-Config.ps1, flag set at the library prompt, offer shown in the pre-check); startup lookup 20 s x up to 3 attempts with countdown and [R]etry (user asked for 20 s max).

**Checked live:** real drives, both audio CDs, scripted Read-Host: music offer -> Enter -> guard for D: with "also an audio CD in G:", 2 s, no MakeMKV. Countdown/retry run against a fake makemkvcon (25 s hang, then answers) via a temporary worktree config (removed). Full suite passes. **Not run:** the [R] hand-off into rip-audio.ps1; the retry on a real slow drive.

### 2026-11-01 - Library prompt, setup library folders, year prompt similarity (branch `feature/library-picker`, worktree `ripdisc-library`)

Trigger: real Duxford DVD run. The user wanted to pick a library (Documentaries, Music ...) after the output drive, setup.ps1 to ask for library folders and suggest them, and the year prompt (after editing the title to "Duxford the Second World War Years") offered six unrelated films - skip it when nothing is similar.

**Built:** `Read-LibraryChoice` / `ConvertTo-LibraryChoice` / `Test-SimilarTitle` (Load-Config.ps1); `MediaLibraries.ps1` (scan + "likely library" heuristic, shared with setup.ps1); setup step 5/7 saves `libraryFolders`; `Read-FolderYear` filters by similarity and `-SkipWhenNoSimilar` (the main year prompt only, not the clash fallback). Library prompt only runs when the output drive was prompted and no type switch was given. Also fixed `$name?` in the -Basketball prompt.

**Checked live (worktree):** setup.ps1 with scripted answers on the real F: (ticks correct, config written to the worktree's own git-ignored config); real rip-disc.ps1 via a fake Read-Host: drive F -> library list -> Documentaries -> discovery (D: empty). Full suite 1144/1144 across 23 files. **Not run on a real rip**; user's main-checkout config has no `libraryFolders` yet (run setup.ps1 or the prompt scans F: each run).

### 2026-10-29 (late) - Rip stats, auto drive pick (PRs #170, #171) and NEXT SESSION items (main = 35606dc, all 19 test files pass)

Both PRs MERGED, **neither run on a real disc**.

**PR #170 (squash e93234b):** new `rip-stats.ps1` + shared `RipStats.ps1` (per-type rip time stats and outlier reasons from `C:\Video\logs` and `C:\Music\logs` plus each album's cyanrip log; `-JsonPath` export). `rip-disc.ps1` logs "Estimated finish: ~HH:mm (median of N past <Type> rips ...)". The "Ready to rip" summary always shows the full "Output folder:" path incl. category. Fix: a title already ending "(YYYY)" got the year twice (`Get-MediaFolderName` replaces a trailing year, new `Get-TitleYear` skips the year prompt). Tests: Test-RipStats 29/29, Test-MovieFolderNaming 125/125.

**PR #171 (squash 35606dc):** without `-Drive`, if the default drive holds no DVD/Blu-ray (audio CD, empty, not in MakeMKV's list) or is busy, switch to the one other free drive with a video disc, or ask if several (`Select-AutoVideoDrive`); when nothing better, name PnP-not-present optical drives (`Get-DisconnectedOpticalDrives`). Test-AutoVideoDrive 21/21.

**Findings from rip-stats on real logs:** median start-to-complete: DVD movie 51 min, documentary 52 min, TV series disc 1h07m, album 30 min. About 20% cyanrip paranoia VERIFY is baseline; >1000 fix-ups = damaged disc. Every no-damage slow album was on one of the two HL-DT-ST DVDRAM GP75N drives (median 0.6x real time vs BU40N 0.47x). Logs record no disc region. Dashboard artifact (snapshot): https://claude.ai/artifact/YXUE9569xWopJPHEdZrzNf

### 2026-10-29 (late) - NEXT SESSION items

1. Real-disc checks for #170: Estimated finish line, Output folder line, no doubled year and no year prompt for a "Title (YYYY)" pick.
2. Real-disc checks for #171: audio CD in the default drive + DVD elsewhere switches; two DVDs asks; the disconnected-drives line.
3. Rename doubled-year folders/files once the encodes finish: `F:\DVDs\Jean de Florette (1986) (1986)` and `F:\Surf\Musica Surfica (2008) (2008)` (made before the fix). Ask the user first.
4. Hardware: at 18:5x on 2026-10-29 the BU40N and the second GP75N (fw 1.02) showed Present=False in PnP (dropped off USB); only GP75N 1.01 (D:, audio CD in it) was visible. Reconnect/check the hub (see also the WD Elements/USB root-hub memory).
5. Audio CD still in D: - rip it with ripaudio.
6. Empty folder `C:\Users\sjbeale\source\repos\ripdisc-auto-drive` left behind (was locked by the session) - delete it.
7. Idea not done: ripaudio could warn when a GP75N is picked for audio (slower reads).
8. Still open from the earlier lists below (not repeated): the 2026-10-29 items 1-6 (Step 3 image deletion, continue-rip.ps1 clash/ForeignFeature guard, C# RipDisc.Core lacks #166 fixes, #166 real-disc checks, re-rip 1983 Scarface) and the 2026-10-28 items 1-6 (cable-pull test for #161, README CR lines, Write-Host spacing, real-drive tests, Slow Dance IMDb, ripaudio/ripdisc direction). Note PR #168 has since fixed the image-deletion and continue-rip risks per memory; verify before acting. The untracked `ripdisc-config.json.bak-20261029` is still undecided: do not commit, delete or move.

### 2026-10-29 - Ask for output drive, custom genre folders, offline lookups (PR #169, merged 78c6c6e; 911/911 tests, 17 files)

Trigger: `.\rip-disc.ps1 -Drive G` (no -OutputDrive) sent Jean de Florette to E: silently, via config defaultOutputDrive "E:". The user also wanted unknown switches like -Basketball treated as new folders, and to be told "cannot check title" and carry on when offline. And the "Discovered Metadata" block said `Type: Movie` for a -Documentary run (only the label was wrong; the path was already Documentaries).

**Built:** `Read-OutputDrive` prompt (Enter = config default; the answer is treated as explicit for the continue-rip / ripaudio commands and the [D] relaunch). `-Genre <name>` on both scripts, plus `ValueFromRemainingArguments $UnknownArgs`. `Resolve-CustomGenreArg` asks Y(Enter)/N/A: N = standard DVDs/Bluray folder, and a near-miss typo is flagged via `Get-EditDistance`. Other unknown args exit 1; -Genre with a built-in genre exits 1; a bad folder name exits 1. `Test-InternetConnection` (HTTPS probe, 3 s, live 310 ms) runs once via `Test-OnlineOnce`; offline it skips TheDiscDB/TMDb/IMDb, adds `-Offline` on `Get-SeriesDiscDbLookup` (the hash is still read), drops [R], and `Get-YearLookup` returns $null. `Get-ContentTypeLabel` replaces every inline content-type chain. The helpers live in Load-Config.ps1.

**Tests:** tests/Test-OutputDriveAndGenre.ps1 52/52 (also runs the real rip-disc.ps1 early-exit paths). Test-MovieFolderNaming imports Test-OnlineOnce/Get-YearLookup. C# RipDisc.Core unchanged.

**Still owed (PR #169 test plan):** a real rip with -Basketball, a real run without -OutputDrive, a real offline run.

### 2026-10-29 - First REAL mid-rip drive drop (PR #161 behaviour)

- Jean de Florette DVD on G:. The drive dropped at ~70% of the MKV save (~18:28; STATUS_DEVICE_NOT_CONNECTED). PAUSED prompt -> R -> re-query found "G: is now disc:1 (was disc:0)" and the re-rip started. Verified live: the prompt, retry, and the renumbered-drive lookup.
- Not yet confirmed: that the retry completes, and that the partial MKV from attempt 1 was removed (check C:\Video\Jean de Florette (1986)\Disc1).
- Cost: ~18 min of work redone, ~26 min later finish (expected ~19:00 instead of ~18:34); the retry was slightly slower.
- New cosmetic defect: attempt 1's Write-Progress bar ("Total 21% | Elapsed 6m 18s") stayed on screen into attempt 2. Needs `Write-Progress -Completed` / a reset between attempts.
- Possibly the same USB instability as the failing F: drive (WD Elements); a wiggle-test script is ready but not run.

### 2026-10-29 - NEXT SESSION items (added after PR #169)

1. Three real checks for PR #169: a real rip with -Basketball, a real run without -OutputDrive, a real offline run.
2. Confirm the Jean de Florette retry finished and the partial MKV from attempt 1 was removed (C:\Video\Jean de Florette (1986)\Disc1).
3. Fix the stale Write-Progress bar carried from attempt 1 into attempt 2 (`Write-Progress -Completed` / reset between attempts).

### 2026-10-29 - Scarface folder clash fix (PR #166, merged 7ff567a) and NEXT SESSION items (main = 7ff567a, 809/809 tests, 16 files)

Trigger: the 2026-10-28 real rip of Scarface (1932), picked from the pick list (title "Scarface", year 1932), went into `F:\DVDs\Scarface` (the 1983 film's folder). Config used plain `title` folder naming and the existing-same-name-folder rule beat the year, so Step 3 saw "Feature already exists" and moved the new film into extras. Log: `C:\Video\logs\Scarface_disc1_20261028_202002.log`. The user later moved the 1932 film to `F:\DVDs\Scarface (1932)\Scarface (1932)-Feature.mp4` (1.89 GB, fine).

**The 1983 file was NOT damaged by that run:** `F:\DVDs\Scarface\Scarface-Feature.mp4` is 55 MB, has no moov atom (unplayable), is dated 13/01/2026, and the 10-28 log listed it at 0.05 GB before anything moved. It has been broken since January and needs a re-rip into `F:\DVDs\Scarface (1983)`.

**PR #166 (squash 7ff567a):** pre-rip folder clash check for Disc 1 / documentary part (switches to `Title (Year)` via the picked year or the year prompt, else stops before ripping); the picked year's existing `Title (Year)` folder is preferred over a plain same-name folder; HandBrake outputs de-clashed with `Get-UniqueFilePath` (no silent `-o` overwrite; the recovery script uses the same names); Step 3 ForeignFeature guard (never sweeps into extras beside an existing Feature). New `Get-ExistingFeatureFile` in Load-Config.ps1. Test-MovieFolderNaming 69/69 (12 new tests fail on old main); full suite 809/809. **Not run on a real disc.** continue-rip.ps1 deliberately left with BaseName.mp4 encode naming (existing MP4 = already encoded, for resume).

**Config:** the user's local git-ignored `ripdisc-config.json` now has `movieFolderNaming = "title-year"`. Backup is the untracked `ripdisc-config.json.bak-20261029` (user has not decided; do not commit, delete or move).

**Audit answer** ("will any titles overwrite a main feature from now on?"): no code path overwrites a `-Feature` file now (Rename-Item/Move-Item never use -Force; encode outputs are raw MakeMKV names, now made unique). Remaining risks are items 1-3 below.

### 2026-10-29 - NEXT SESSION items

1. **Step 3 deletes every jpg/png/gif/bmp in the output folder** (rip-disc.ps1 ~line 3300, continue-rip.ps1 ~line 1499). A Disc 2 / `-Extras` / continue run into an existing film folder wipes that film's Jellyfin artwork (folder.jpg, backdrop.jpg etc.); probably why F:\DVDs\Scarface's artwork was rewritten at 21:04 on 10-28. Fix idea: only delete images not present before the run, or skip deletion when the folder pre-existed.
2. **continue-rip.ps1 has no pre-rip folder clash check and no ForeignFeature guard**, so a continue run can still sweep a new film into extras beside an existing Feature. Its `-Force` re-encodes over its own raw names only.
3. **C# RipDisc.Core has none of #166's fixes:** RipPipeline.cs:546 builds the HandBrake output as BaseName.mp4 with no uniqueness, and RipPipeline.cs:574 deletes outputFile on Blu-ray subtitle retry, so a pre-existing raw-named mp4 (not a Feature) could be overwritten or deleted.
4. Real-disc checks for #166: a film whose plain folder holds a Feature gets `Title (Year)`; the refusal message when there is no year.
5. Re-rip the 1983 Scarface into `F:\DVDs\Scarface (1983)`; delete the broken 55 MB `F:\DVDs\Scarface\Scarface-Feature.mp4` only with user confirmation.
6. Still open from the 2026-10-28 list below: cable-pull test for #161, README CR lines, Write-Host spacing, other real-drive tests, Slow Dance IMDb question, ripaudio/ripdisc direction.
7. Friend's release safety: undecided, (a) tags / (b) stable branch / (c) README rollback section; bad release = git revert on main, never force-push.

### 2026-10-28 - NEXT SESSION items (main = 9f1b240, 790/790 tests, 16 files)

All PRs below are MERGED: #162 e362198, #164 c919c5b (replaced #163, auto-closed when its stacked base branch was deleted), #156 8621a43, #161 dbbb24c, #159 9f1b240. #156, #161, #159 were merged without real-hardware tests.

1. **Cable-pull test for #161 is still owed on main** (junk disc, pull USB mid-rip, check beep + tray notification + PAUSED prompt, reconnect, R, rip completes, partial MKV removed).
2. Fix README.md (from #159): two example lines contain a literal carriage return in the middle of the rip-disc.ps1 path (the backslash-r of `.\rip-disc.ps1` was turned into a CR).
3. Fix #159's `Write-Host "Disc: ..."` spacing defect in rip-disc.ps1 (no space before `-ForegroundColor`).
4. Real-drive tests not yet done: audio-CD stop prompt and `[D]` restart; SCARFACE pick-list flow; setup step 6 and the year prompt; Disc 2 reusing a dated folder; #156 watch-drives with a real insert; #159 multi-disc documentary rip.
5. Slow Dance DVD is a 2014 surf film; IMDb tt3453042 (a short) is NOT confirmed as the same film.
6. ripaudio/ripdisc direction (project-manager advice, user has not chosen): backlog cleared; next build a front-door `rip.ps1` launcher in ripdisc dispatching on disc type, later a shared RipCommon module (drives, disconnect/retry, logging, config). Do NOT fully merge ripaudio into ripdisc. ripaudio has no tests. Proposed for ripaudio, not started: text-search pick list when MusicBrainz has no disc-ID match (rip-audio.ps1 ~line 1373), richer multi-release picker (~line 402), -album vs disc sanity check.

### 2026-10-28 - Movie folder naming `Title (Year)` (PR #164, merged c919c5b)

User chose option 3: only `Title` / `Title (Year)`, no IMDb id yet. Setup step 6 saves `movieFolderNaming` (`title` / `title-year`); `-Year` on both scripts. Precedence: `-Year`, then exactly one existing `<title>`/`<title> (YYYY)` folder, then (title-year) the discovery pick's year or the `Read-FolderYear` prompt (Enter/EOF = no year, never aborts). Only the 7 movie/genre-film `$finalOutputDir` lines use `$script:MediaFolderName`; series untouched. Tests: Test-MovieFolderNaming 50/50, full suite 670/670 (13 files). Load-Config read checked against real config files (title-year / bogus / none). **Not run on a real disc.**

**Deferred:** `[imdbid-tt...]` naming needs a bracket audit first (wildcards in `-like` and `-Path`: Get-Item/Test-Path/New-Item/Get-ChildItem on `$finalOutputDir`, the movie-mode prefix `-like` checks in both scripts).

### 2026-10-28 - Title suggestions from the disc (PR #162, merged e362198)

Trigger: user ran `rip-disc.ps1 -title "Slow Dance" -Surf -Drive d -OutputDrive F` while the drive listing already showed `[Slow Dance]`. They asked for the title to be inferred from the disc, with API suggestions, years and IMDb ids.

**Built:** without `-title`, auto-discovery now shows one numbered pick list from TheDiscDB (hash, no key), the cleaned disc label, TMDb (key, plus `external_ids` for IMDb ids) and IMDb's suggestion feed `v2.sg.media-imdb.com/suggestion/<c>/<q>.json` (no key, UNOFFICIAL). Rows show year, `[Movie]`/`[TV]` and IMDb id. With `-title`, the label from the drive listing is compared with the title (NOTE on mismatch, no prompt). The discovery TheDiscDB lookup is reused by `-Series` naming. `tests/Test-TitleSuggestions.ps1` 79/79; full suite 620/620 across 12 files.

**Real-disc run (user, Slow Dance DVD):** the menu worked but the user says the film is 2014 and no 2014 row appeared. IMDb's suggestion feed returns only ~8 hits ranked by popularity, and "slow dance 2014" does find `tt3453042` (a 2014 short; NOT confirmed to be the user's surf film). Added a description line (TMDb overview / IMDb cast) and a check link per row, IMDb's real kind, and `[R] Search again`.

**Second real-disc run:** an audio CD in D: (label "Audio CD") was offered film titles. Fixed: an AUDIO CD GUARD right after the drive match (reuses `Get-DiscTypeLabel`, checked live: D: -> Audio CD, G: -> DVD-Video) prints the ripaudio command and offers [R] start rip-audio.ps1 / [D] rip another drive's video disc. Also `[D] Use a different drive` in the pick list (restarts the script via `Get-RelaunchParams` splat - verified with a throwaway script that switches and exit codes survive), and `[Movie]` hidden (user request). Test-TitleSuggestions 99/99 at that point; the guard and [D] restart have NOT been run end-to-end on a real drive.

**Found live and fixed before commit:** a year-less label merged into IMDb's first same-name hit (2005 Japanese TV series "Slow Dance"), so Enter would have turned on Series mode for a surf film. The bare label now never absorbs search hits; only TheDiscDB does.

**Not done:** no real-disc run of the pick list. TMDb key still unset, so the TMDb path is mocked only. IMDb endpoint verified live 2026-10-28 (about 0.4 s; one 8 s cold-start timeout seen once). Year/IMDb id are shown and logged but NOT used in folder/file names (Jellyfin `Title (Year) [imdbid-tt...]` naming is a possible follow-up). C# side unchanged.

**Still open from before:** PR #161 cable-pull test (#161 now merged; test still owed on main).

### 2026-10-26 - Pause-and-retry on mid-rip drive disconnect (PR #161, MERGED dbbb24c)

**NEXT SESSION: do the cable-pull test for PR #161 on main (merged without it at the user's choice). The user asked to be reminded.**

1. `git checkout main && git pull`.
2. Start a rip on a junk disc.
3. Pull the drive's USB cable partway through.
4. Confirm the beep, the tray notification and the PAUSED prompt.
5. Reconnect, press R, and confirm the rip completes and the partial MKV was removed.
6. Tick the last test-plan box on PR #161.

Trigger: a Cream documentary rip failed when the user knocked the USB cable (MakeMKV `STATUS_DEVICE_NOT_CONNECTED`; Step 1 failed "The drive disconnected ... while MakeMKV was saving titles"). Nothing completed, so nothing is resumable.

**Built (9aa7690, branch off main 87293d4, PowerShell only, C# RipDisc.Core unchanged):** rip-disc.ps1 Step 1 beeps and shows a tray notification (user confirmed it appears), removes that attempt's MKVs, asks [R]etry/[A]bort. R is accepted only once Windows sees a readable disc. Re-queries MakeMKV's disc:N with the drive cache cleared, re-rips the whole disc, max 3 attempts. New tests/Test-DriveDisconnectRetry.ps1 27/27; full suite 568 tests across 12 files. Loop exercised against a fake makemkvcon (renumbered drive, abort, 3 disconnects in a row, -DriveIndex mode). **Untested: a real drive unplug.**

**Also open:**
- Re-rip Cream (Documentary); it still needs doing.
- Possible follow-ups: retry only unfinished titles; C# parity.

### 2026-10-21 - rename-series handles `S1` folders, file-name episode numbers, `._` files (PR #157, merged 45369cf)

Trigger: `rename-series.ps1` on `F:\Series\Parks and Recreation` found only 2 of 6 season folders (`Parks and Recreation S1/S2/S3/S6`, `Season 4`, `season 5`) and macOS `._` AppleDouble files were numbered as episodes ahead of the real files.

**Fixed in #157 (541/541 tests: Test-SeriesEpisodeRename 162, Test-SeriesRetroRename 135):**
- `Get-SeasonFolderNumber` (SeriesRetroRename.ps1) and `Get-SeriesSpecialsRelativeDir` (SeriesEpisodes.ps1) accept `<Title> S1`, `S01` and bare `S6`.
- `._` files ignored in `Invoke-SeriesEpisodeRename`.
- New `Get-SeriesEpisodeFromFileName` (S04E21, S01 Ep02, s1.e3, S02 Episode 4, 4x21). `Get-SeriesTitleClassification` keeps episode numbers from file names (Source `Name`), reserved up front, so a missing episode leaves a gap (Parks S4 has no E20) rather than shifting later numbers. A name number is ignored and flagged when it belongs to another season, is already used, or is claimed by two files. A named file is never a play-all.
- CHANGELOG and rename-series.ps1 help updated.

**Real F: result:** the series was ALREADY renamed at 18:47-18:54 on 2026-10-21 (by the user, from the fix branch build) and the S1/S2/S3/S6 folders became `Parks and Recreation Season 1/2/3/6`. The post-merge `-Apply -Yes` renamed 0 (all 112 already final). Every `rename-manifest.csv` row in all 6 folders was checked: NewName matches the S##/E## in OriginalName, no mismatches; Season 4 ends E19, E21, E22. Each folder has a manifest and `undo-rename.ps1`.

**Open on `F:\Series\Parks and Recreation` (need user decision; media drive NOT touched):**
- (a) Orphaned Jellyfin `*-thumb.jpg` under old names (S2 25, S3 17, S4 21, S5 22) no longer match the renamed videos.
- (b) `._` AppleDouble files remain in Season 4 (21) and season 5 (22).
- (c) Folder `Parks and Recreation season 5` is lowercase (cosmetic).
- (d) Season 6 long episodes flagged "a special?" but kept as episodes: Ep1 43:05, Ep16 1:04:47, Ep19 1:04:35, Ep20 53:03 (probably double/extended; unverified, TMDb key still unset).

### 2026-10-11 - watch-drives.ps1, insert-to-start (branch `feature/watch-drives-insert-to-start`)

`watch-drives.ps1` listens for `Win32_VolumeChangeEvent` (EventType 2) via
`Register-CimIndicationEvent` and opens `rip-disc.ps1 -Drive X:` in a new window for a
DVD-Video or Blu-ray. Idea borrowed from Automatic Ripping Machine (udev on Linux).
`rip-disc.ps1` itself is untouched and still interactive.

- **Antivirus (AVG is the active AV here; Defender is off):** do NOT start PowerShell with
  `-EncodedCommand`, least of all windowless, from scripts or tests. The first draft did;
  AVG's behaviour shield deleted `tests\Test-WatchDrives.ps1` mid-run and that exact path
  now gives "access denied" on create. The tests live in `tests\Test-DriveWatcher.ps1` and
  start no child PowerShell. The new window is launched as
  `-NoExit -File watch-drives.ps1 -RunRipFor X: -LockPath <file>`; extra rip arguments
  travel in the lock file, which `-RunRipFor` deletes when `rip-disc.ps1` returns
  (that deletion is how the watcher knows the drive is free again).
- **Tests:** `Test-DriveWatcher.ps1` 38/38. Listener registers unelevated (smoke-tested).
- **Not done:** no real disc inserted with it running; audio-CD event behaviour unknown;
  the real new-window launch has not been seen on screen.

### 2026-10-06 - rename-series.ps1 Fixes (branch `fix/rename-series-folder-classification`)

Fixed three #151 bugs, plus -WhatIf:
- **One unit per folder.** A Season folder holding files directly is one table and one
  classification, even when names carry "Disc N" tokens. The FileFilter/ReservedExtras
  per-disc units are gone. Only the play-all check still runs per disc (`-GroupOf` ->
  `Get-SeriesTitleClassification -Groups`). Fixes the lone 4:27 extra becoming an episode.
- **`<Show>-Disc N` folders.** These are now recognised (`Get-DiscFolderNumber`,
  `Get-SuggestedStartEpisode`). Disc folders beside exactly one Season folder join that
  season, and season 0 shares S01's numbering.
- **Numeric sort.** Files are sorted with numbers compared as numbers, so `(2)` comes
  before `(10)`. This also applies to live rips.
- **-WhatIf.** `rename-series.ps1` now accepts -WhatIf (`SupportsShouldProcess`), and it
  always means a dry run.

**Tests:** 472/472 pass (`Test-SeriesRetroRename.ps1` 107).

**Real-file test:** run on the copy `C:\Video\Series\Boys From the Black Stuff`.
- Apply gave the extra to Season 0 and E01-E05 across Season 1, -Disc 2 and -Disc 3.
- Undo fully restored the original names. The copy is left at original names.
- RESOLVED: the 1:42:26 Disc 1 title is "The Black Stuff" (1980 Play for Today) and is now S00-E01 on F: via `-MarkSpecial`.
- RESOLVED: the stale F: manifest was kept as `rename-manifest.undone-old.csv`, and the manifest-append bug is fixed (see item 3 below).

**Added later the same day (also on PR #153), 491/491 tests pass (`Test-SeriesRetroRename.ps1` 126):**
1. **Season 0 (S00).** New Kind `Special`, named `<Title>-S00-E##` in the series-level
   `Season 0` folder. Numbering skips existing S00 files and specials already planned by
   earlier folders in the same run. A title at least 1.6x the expected length (TMDb runtime,
   else the median) is FLAGGED "a special?" but stays an episode, because double episodes
   look the same by length. To make a special: `rename-series.ps1 -MarkSpecial`, `-MarkExtra`
   or `-MarkEpisode` (wildcards on original names), or the prompt's edit option, which takes
   `2s` / `2x` / `2e`. `Get-SuggestedStartEpisode` ignores Special rows.
2. **Explicit `-StartEpisode` wins** for the first folder of each season, even over the
   start suggested from earlier discs.
3. **Manifest-after-undo fixed.** When `undo-rename.ps1` undoes every row it renames the
   manifest to `rename-manifest.undone-<stamp>[-n].csv`, so the next apply starts fresh.
4. **EOF at the confirmation prompt now declines** (it used to accept).

**RESULT on F: (2026-10-06, main 46a3281, `F:\Series\Boys From the Black Stuff`) - done:**
- The stale `Season 1` manifest was kept as `rename-manifest.undone-old.csv`.
- `Season 0\` holds `Boys From the Black Stuff-S00-E01.mp4` (The Black Stuff, 1980 Play for Today, 1:42:26)
  and `-S01-Extra01.mp4` (4:27).
- `-Disc 2` holds S01-E01 and E02. `-Disc 3` holds S01-E04 and E05 (applied with `-StartEpisode 4`).
- Every folder has a manifest and undo script.

**Still open (2026-10-06):**
1. Move the Boys From the Black Stuff `-Disc 2` and `-Disc 3` episodes into `Season 1` (they are still in the `-Disc` sibling folders).
2. Re-rip E03 "Shop Thy Neighbour" (60 min, never ripped) later, then rename with `-StartEpisode 3`. Runtimes: E1 54, E2 57, E3 60, E4 68, E5 68.
3. Set the TMDb key; detection is length-only until then.
4. Blackadder Season 1 has 12 files; files 7-12 are suspected duplicates.
5. Old `Specials` folders (Joking Apart on C: and F:) and legacy `DiscN\extras` folders are not migrated to Season 0 (user: ignore for now).
6. Check that Jellyfin shows Season 0.

### 2026-10-06 - Extras folder renamed `Specials` to `Season 0` (on PR #153)

**Decision (user, 2026-10-06):** `Season 0` is the best name for the series-level extras and
specials folder, so new extras go to `<Series>\Season 0\` (manifest NewName `..\..\Season 0\<name>`
or `..\Season 0\<name>`). The `Specials` name from PR #152 is only read now: `undo-rename.ps1`
still accepts `..\Specials\` rows and legacy `extras\`, and number reservation still reads an
existing `Specials` folder and `DiscN\extras`. "Season 0" matches the season-folder pattern
as season 0, so `Get-SeriesRenameUnits` skips season-0 folders (never a unit to rename).
Existing on-disk `Specials` folders are NOT migrated. The `-Specials` option idea below is unrelated.

### 2026-10-05 - rename-series.ps1 (PR #151, merged 71a74c0)

`rename-series.ps1` + `SeriesRetroRename.ps1` rename already-ripped series folders to
`<Title>-S##-E##` (dry run by default; `-Apply` writes `rename-manifest.csv` and
`undo-rename.ps1` before moving). Handles "Series N" / "<Title>-Series N" folders, "Disc N"
tokens in names, and leaves existing `extras\` alone. 84/84 new tests, full suite passing.
Tested with `-Apply` (apply, undo, re-apply) on the copy `C:\Video\Series\Joking Apart`; not yet on F:.
Known open bugs at the time (ALL FIXED in #153): manifest appended after undo (duplicate rows); EOF at the confirm prompt counts as accept;
mixed Disc-N/no-token files classified per unit; `<Show>-Disc N` folders not matched; no S00/too-long warning;
lexical sort of `(1)..(12)` filenames. PR #152 (extras to Specials) was rebased onto main after #151 merged.

### 2026-10-05 - Series Extras Move to `<Series>\Specials` (PR #152)

**Decision:** Jellyfin did not pick up PR #143's `DiscN\extras\` (Silicon Valley S03); its docs
only recognise extras folders at series or season level. The user chose `<Series>\Season 0\`
beside the Season folders. S##-E## renaming (PR #140) was confirmed working on a real disc.

**What changed (PR #152, `fix/series-extras-specials`, worktree `ripdisc-specials`, 77d3b2f):**
extras are named `<Title>-S##-D#-Extra##[-label]` (disc part avoids collisions in the shared
folder). The manifest stays in `DiscN` with NewName `..\..\Season 0\<name>`. `undo-rename.ps1`
accepts that and legacy `extras\<name>`, and removes Season 0 only when empty. Re-runs reserve
numbers from Season 0 and legacy `DiscN\extras`. 411/411 PowerShell tests pass.

**PR history:** #152 was stacked on #151, then rebased onto main after #151 squash-merged.
The Season 0 layout was exercised on real F: media on 2026-10-06 (Boys From the Black Stuff).

**Next steps:**
1. (Done 2026-10-06: Season 0 verified on F: Boys From the Black Stuff.)
2. Real series rip with extras; confirm they land in Season 0.
3. Check how Jellyfin lists the `-S##-D#-Extra##` files in Season 0.
4. Migrate old `DiscN\extras` folders into Season 0 via rename-series.ps1 (not migrated).
5. Housekeeping: stale worktrees `ripdisc-docs-roadmap` and `ripdisc-core-extraction`
   (branches merged) and a stray `nul` file in the ripdisc root.

### 2026-10-04 - Series Episode Naming, Extras Detection, Rename Manifest and Undo

**What changed:** plain `-Series` Step 3 now renames to `<Title>-S##-E##.ext` (extras
`<Title>-S##-Extra##.ext`), files staying in `DiscN`. This reverses the March 2026
prefix-only change (`a3d4c7c`, `Title-S01-D1-title_t00.mp4`), which had dropped episode
numbers because cross-disc auto-detection raced between concurrent rips. That race is
avoided here by NOT auto-detecting at Step 3: numbering is per disc from `-StartEpisode`,
and Disc 2+ without `-StartEpisode` is asked up front (before the rip), pre-filled from
earlier `DiscN` folders. The answer is carried into the failure-time continue command
(`-StartEpisodeExplicit` on `Get-ContinueRipCommand`).

**Shared code:** the logic lives in `SeriesEpisodes.ps1`, dot-sourced by both scripts
(like `Load-Config.ps1`) instead of being duplicated - a deliberate break from the
copy-in-both-scripts convention, given its size (~500 lines). `undo-rename.ps1` is
standalone and is copied next to each `rename-manifest.csv`.

**Extras detection:** TMDb `/tv/{id}/season/{n}` per-episode runtimes when available
(15% / 3 min tolerance, under 60% = extra), median-length fallback otherwise, play-all =
70-130% of the sum of the others. Durations come from the encoded files (Shell
`System.Media.Duration`, HandBrakeCLI `--scan` fallback), not MakeMKV `TINFO:n,9` - the
disc is already ejected by Step 3 and `TINFO` is only parsed in auto-discovery mode.

**Testing status:** `tests/Test-SeriesEpisodeRename.ps1` 88/88; full suite 237/237.
Duration reader checked against one real MP4 (7104 s); MKV duration via the Shell
property is unverified. **Not exercised against a real rip or the live TMDb API**
(TMDb is mocked in the tests).

**Outstanding:** real-disc validation of a Disc 1 + Disc 2 season; check whether Jellyfin
treats `-S02-Extra01` files as extras or ignores them (an `extras\` subfolder is the
alternative); the C# `-processQueue` path does not get the new naming.

### 2026-10-04 (continued) - TheDiscDB Lookup for Series Episode/Extra Mapping

**What changed:** plain `-Series` naming now asks TheDiscDB (thediscdb.com) first, then TMDb
runtimes, then the median heuristic. Code is in `SeriesEpisodes.ps1` (TheDiscDB section at the
end); `-NoDiscDb` on both scripts, `-DiscDbHash` on `continue-rip.ps1`.

**API facts (researched 2026-10-04):** public GraphQL at `https://thediscdb.com/graphql`, no key,
HotChocolate filtering (`where:` on `mediaItems`, `releases`, `discs`). A disc is identified by
`contentHash` = uppercase hex MD5 over each file's size as little-endian Int64, files ordered by
name: Blu-ray = `BDMV/STREAM/*.m2ts` (direct children), DVD = every file directly in `VIDEO_TS`
(source: TheDiscDb/web `DiscScanner.cs`, `HashingExtensions.cs`). Each `Title` has MakeMKV's
`index`, `sourceFile`, `duration` (h:mm:ss), `size`, and `item { title type season episode }`
(`type` = Episode / DeletedScene / Extra / Trailer / ...; no item = unidentified). Response is
`charset=utf-8`. Also available but unused: `globalDiscId` (AACS/DVD disc id) and `fingerprint`.

**Why matching is not by `_tNN` index:** TheDiscDB lists every MakeMKV title (even 9 s clips), so a
user's MakeMKV minimum-length setting shifts `_tNN`; Step 2 also skips the composite. Durations
alone are ambiguous (30 Rock S1D2 has two 0:21:35 episodes). `Get-DiscDbTitleMatches` does an
order-preserving DP alignment on duration (5 s / 1% tolerance), most pairs first, then closest
durations, then least index drift.

**Hash timing:** computed before the rip from the drive listing (disc is ejected after Step 1).
Skipped with `-DriveIndex` but no `-Drive`, because `$driveLetter` is then only the config default.

**Testing status:** `tests/Test-TheDiscDbLookup.ps1` 78/78; full suite 315/315. Live API checked
by hand with 30 Rock S1D2's hash (match, 2 s round trip, ~3 KB). Real-drive check: a Silicon
Valley S2 D2 DVD in E: hashed in 267 ms (27 VIDEO_TS files) and fell back cleanly - but TheDiscDB
has no Silicon Valley entries at all, so a real-disc hash MATCH is still unconfirmed (only the
independent Python implementation agrees). TheDiscDB coverage is mostly Blu-ray; expect DVD misses.
**Not exercised in a real rip.**

### 2026-10-04 (continued) - C# Core Extraction (step 1 towards a WinForms app)

**Decision (user, this session):** build the WinForms app as a new project inside this repo
(`RipDisc.WinForms`, not yet created), on a shared `RipDisc.Core` library, rather than in a new
repo or by wrapping the PowerShell. Still open: whether the PowerShell scripts get frozen once the
C# side catches up, or both stay maintained (every fix twice).

**What changed:** `RipDisc/` is now `RipDisc.sln` with `RipDisc.Core`, `RipDisc.Cli` (still
`RipDisc.exe`) and `RipDisc.Tests` (xUnit, 62 tests - the first C# tests here). The pipeline
(`RipPipeline`, ex-`RipDiscApplication`) talks only to `IRipUI`; `IProcessRunner` and
`IRipEnvironment` (eject, open folder, drive-ready check, handle wait) are seams so tests run the
whole pipeline against fakes in a temp folder. Config now comes from `ripdisc-config.json`.
Details in CHANGELOG.

**Found and fixed:** `-processQueue` merged the just-finished job back in from the queue file
(see CHANGELOG). Long-standing, only in the C# path.

**Worktree:** built in `C:\Users\sjbeale\source\repos\ripdisc-core-extraction` because another
session switched the main checkout to `fix/series-extras-subfolder` mid-task.

**Testing status:** 62/62 tests; CLI smoke-tested (bad-argument usage, closed-stdin abort).
**Not run against a disc.**

**Next for the WinForms track:**
1. `makemkvcon -r` robot-mode spike on a spare disc (progress `PRGV`/`PRGC`/`PRGT`, `MSG` codes,
   licence-expiry text) - feeds a progress bar and better error analysis
2. `RipDisc.WinForms` project: a `WinFormsRipUI` that marshals `IRipUI` calls to the UI thread,
   running `RipPipeline.Run` on a background task with a Cancel button wired to the token
3. Port PowerShell-only behaviour the GUI needs most (see README Feature Parity table)

### 2026-10-04 (continued) - MakeMKV Robot-Mode (-r) Trial, PAUSED

**Status:** started, then paused by the user. Deliberately NOT run against a drive: two live rips
were in progress (Silicon Valley S2 Disc2 on disc:2, S4 Disc1 on disc:0), and an info query makes
MakeMKV scan every drive, which has interfered with concurrent rips before. Only static analysis
and an existing captured fixture were used.

**Existing fixture:** `%TEMP%\makemkv-drive-cache.txt` (real `-r` output, MakeMKV v1.18.4).
Contains an `MSG:1005` start line, `DRV:index,visible,enabled,flags,"drive name","disc name","D:"`
lines (e.g. `DRV:0,2,999,1,"BD-RE HL-DT-ST BD-RE BU40N 1.05 MO4P6N95940","SILICON VALLEY S1 D2","D:"`;
empty slots are `DRV:n,256,999,0,"","",""`), `MSG:5010` "Failed to open disc", `TCOUNT:0`.
Next session: copy it into `RipDisc.Tests` as a fixture.

**Robot format strings (from makemkvcon64.exe):** `MSG:%u,%u,%u,"..."`, `PRGV:%u,%u,%u`,
`PRGT:%u,%u,"`, `PRGC:%u,%u,"`, `DRV:%u,%u,%u,%u,"`, `TCOUNT:%u`, `CINFO:%u,%u,"`,
`TINFO:%u,%u,%u,"`, `SINFO:%u,%u,%u,%u,"`.

**Progress/operation strings:** "Current progress - %u%%  , Total progress - %u%%", "Current
operation: %s", "Current action: %s", "Saving %1 titles into directory %2", "Copy complete. %1
titles saved, %2 failed.", "Operation successfully completed", "Failed to save title %1 to file
%2"; operation names include "Opening DVD disc", "Opening Blu-ray disc", "Processing BD+ code...",
"Decrypting data".

**Licence strings (for a "MakeMKV key expired" detector):** "Evaluation period has expired,
shareware functionality unavailable.", "Evaluation version, evaluation period expired %1 day(s)
ago", "Your temporary key has expired and was removed. Please restart the application.", "This
application version is too old.  Please download the latest version at %1 or enter a registration
key...", "The stored activation key is invalid...".

**KEY FINDING:** "You are trying to start MakeMKV evaluation from a third-party application.
Please launch MakeMKV if you would like to start the evaluation period." A CLI/GUI wrapper cannot
start the Blu-ray evaluation; the MakeMKV GUI must be opened once. Answers part of the earlier
licensing question.

**Unknown:** numeric MSG codes other than 1005 and 5010 - need a real `-r` run.

**Remaining trial steps (only when no rips are active):**
1. `makemkvcon64 -r --progress=-same info disc:N` on a spare disc; capture full output as a fixture
2. C# `MakeMkvRobotParser` in `RipDisc.Core` with tests
3. `RipDisc.WinForms`: `WinFormsRipUI` marshalling `IRipUI` to the UI thread, pipeline on a
   background task, Cancel wired to the `CancellationToken`, progress bar from `PRGV`

**PR #144 test plan still unchecked:** real disc rip with `RipDisc.exe`; `-processQueue` with two
real jobs. Merged to main 2026-10-04 without a real-disc test.

### 2026-10-04 (continued again) - Series Extras Subfolder; `continue-rip.ps1 -Yes` for Series Naming

**Extras location:** plain `-Series` extras now move to `DiscN\extras\` (`$script:SeriesExtrasFolder`
in `SeriesEpisodes.ps1`), matching movie mode's lowercase `Join-Path $finalOutputDir "extras"`.
Per disc, not per season: Extra## is numbered per disc (season level would collide), concurrent
disc rips must not share a folder (PR #41's reason for DiscN), and manifest/undo stay per folder.
Plan rows: `NewName` = path relative to DiscN (`extras\<file>`), `FileName` = bare name. Renames
use `Move-Item` (no `-Force`). Manifest columns deliberately unchanged - adding one would break
`Export-Csv -Append` onto PR #140-era manifests.

**Undo:** `undo-rename.ps1` whitelists exactly `^(?:extras[\\/])?[^\\/:]+$` for `NewName` (plus no
`.`/`..`), moves files back with `Move-Item`, removes `extras\` only when empty.

**`-Yes`:** `continue-rip.ps1 -Yes` -> `Get-AutoStartEpisode` (suggestion, else fallback flagged as a
guess) and `Invoke-SeriesEpisodeRename -AutoAccept`; both logged. `rip-disc.ps1` has no `-Yes` or
other non-interactive flag, so it was not changed (adding one would also have to cover the
Ready-to-rip, title-warning and drive prompts - out of scope).

**Known limitation (deferred by the user):** the C# `-Queue`/`-processQueue` path has none of the
PR #140/#142/this-PR series naming; it writes series files into the Season folder with the older
`Title-S##-` prefix (`PrefixSeriesFiles`). Documented in README.

**Testing status:** `Test-SeriesEpisodeRename.ps1` 109/109 (21 new), `Test-TheDiscDbLookup.ps1` 79/79.
**Not exercised in a real rip**; Jellyfin's handling of `DiscN\extras\` (an extras folder nested
under a non-season folder) is unverified.

### 2026-10-04 - MakeMKV Progress Bar, Milestones and ETA (PR #141)

**What changed:** `rip-disc.ps1` now runs MakeMKV with `--progress=-same` and shows a
`Write-Progress` bar, 10% milestone lines with ETA, and op/action lines. Progress lines are
neutral to the stuck-sector watchdog (they neither reset nor trip it), and the rip-started
marker is narrowed to `Saving N titles|Title #`. Format strings were verified against
`makemkvcon64.exe` v1.18.4. New tests: `tests/Test-MakeMkvProgress.ps1` (9/9 pass).

**Status:** PR #141 squash-merged to main at f52eea0 on 2026-10-04 without a real-disc test; **not hardware-tested** - validate the bar/ETA and watchdog on the next rip.
Developed in the worktree `ripdisc-makemkv-progress` (sibling of the main checkout) because
the main checkout held another session's uncommitted `SeriesEpisodes.ps1` changes on
`feature/thediscdb-lookup`.

**Outstanding:** rip a real disc from this branch and confirm the bar/ETA and watchdog
behaviour. Rebased onto `main` after #142/#143/#145 (TheDiscDB/extras work) landed:
`rip-disc.ps1` merged cleanly; only CHANGELOG/CLAUDE.md needed both entries kept.

### 2026-10-05 (continued)

**C: test of #151** (Joking Apart copy, `C:\Video\Series\Joking Apart`): -Apply, undo and re-apply all worked. The copy was left renamed; D1_t00 was marked as an extra by hand.

**Fix committed on `feature/series-rename-utility`:** `SeriesRetroRename.ps1` (~line 97) FileFilter closures used `.GetNewClosure()`, which cannot see `Get-DiscNumberFromFileName` (dot-sourced into rename-series.ps1's script scope), so folders with "Disc N" tokens failed with "not recognized". Now captures `$discOf = ${function:Get-DiscNumberFromFileName}` and calls `& $discOf $n`. Verified on temp folders; 11 test files pass.
**(Still true:) the new regression test in `tests/Test-SeriesRetroRename.ps1` (rename-series.ps1 via `powershell.exe -File` on the Joking Apart fixture) is INEFFECTIVE:** it still passes against the old buggy code. Marked with a TODO; needs reworking so it fails on the old code.

**PR #152** was rebased and merged (extras folder, now named `Season 0`).

**Open bugs (a-e ALL FIXED in #153, 2026-10-06; kept as history):**
- (a) A folder mixing files with and without "Disc N" tokens is split into separate units: one prompt per unit, episode-vs-extra judged per unit, and a lone file is always the unit median so always becomes an Episode. Real case: `F:\Series\Boys From the Black Stuff\Season 1` - B1_T00-1.mp4 (4:27, 47 MB, clearly an extra) became S01-E01 and the 1:42:26 Disc 1 title became S01-E02. A normal rip-disc -Series run judges all of a disc's titles together. Fix: one table, one prompt, one classification per folder.
- (b) Disc folders named `<Show>-Disc N` not recognised: `^disc\s*(\d+)$` at SeriesRetroRename.ps1:29 needs a prefix allowance like the season regex. Boys From the Black Stuff-Disc 2 and Disc 3 were never processed.
- (c) No specials/S00 concept: only too-SHORT titles are flagged, not too-long. The 1:42:26 title may be "The Black Stuff" (1980 play), i.e. a special. Ideas: `-Specials` parameter; table warning for titles much longer than the median.
- (d) After undo, manifest and undo script remain and the next apply appends to the manifest (duplicate rows).
- (e) End of input at the confirmation prompt counts as "accept" (SeriesEpisodes.ps1 ~541).

**F: status (RESOLVED 2026-10-06):** the stale Season 1 manifest was kept as `rename-manifest.undone-old.csv` and Boys From the Black Stuff was re-run correctly (see the RESULT above).

**Unfinished:** investigate how ripdisc's -Series rip logs detect duration discrepancies, using the Silicon Valley runs as the example (logs: `C:\Video\logs\Silicon Valley_disc*_*.log`). Logs found cover Seasons 1-5; none for Season 6 yet. The user says the runs they meant may be from an EARLIER season, so check the Season 1-5 logs. Then model the retro-rename classification on what the live rip does.
