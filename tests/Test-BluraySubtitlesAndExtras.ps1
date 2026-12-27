<#
.SYNOPSIS
    Blu-ray subtitle tracks saved beside the film, and numbered extras names.

.DESCRIPTION
    Tests the helpers in Load-Config.ps1: which subtitle tracks are kept, their Jellyfin-style
    names, the ffmpeg/ffprobe run (against stand-in tools, so no real MKV is needed), the
    sidecars following the film's rename, the end-screen help, and "Film-Extra01" numbering.

.EXAMPLE
    .\tests\Test-BluraySubtitlesAndExtras.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$script:Passed = 0
$script:Failed = 0
function Assert-True {
    param([bool]$Condition, [string]$Because)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Because" -ForegroundColor Red }
}
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot 'Load-Config.ps1'), [ref]$null, [ref]$null)
foreach ($n in 'Get-NextExtraFileName', 'Select-SubtitleStreamsToKeep', 'Get-SubtitleSidecarNames', 'Get-MkvSubtitleStreams',
               'Save-BluraySubtitles', 'Rename-SubtitleSidecars', 'Get-SubtitleHelpLines') {
    $f = $ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
    if (-not $f) { throw "$n not found in Load-Config.ps1" }
    . ([scriptblock]::Create($f.Extent.Text))
}
function S { param($Index, $Codec = 'hdmv_pgs_subtitle', $Language = 'eng', [switch]$Forced)
    [pscustomobject]@{ Index = $Index; Codec = $Codec; Language = $Language; Forced = [bool]$Forced } }

$tmp = Join-Path ([IO.Path]::GetTempPath()) ("ripdisc-subs-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
    Write-Host "`nWhich tracks are kept" -ForegroundColor Cyan
    $keep = Select-SubtitleStreamsToKeep @((S 3 -Language eng), (S 4 -Language fra), (S 5 -Language eng -Forced), (S 6 -Language deu -Forced), (S 7 -Language spa))
    Assert-True ((@($keep | ForEach-Object Index) -join ',') -eq '3,5,6') 'English, plus every forced track; other languages dropped'
    $keep = Select-SubtitleStreamsToKeep @((S 3 -Language fra), (S 4 -Language deu))
    Assert-True ((@($keep | ForEach-Object Index) -join ',') -eq '3,4') 'no English on the disc: all tracks kept'
    $keep = Select-SubtitleStreamsToKeep @((S 3 -Codec dvd_subtitle), (S 4 -Codec subrip))
    Assert-True (@($keep).Count -eq 0) 'only Blu-ray picture subtitles (PGS) are copied out'
    Assert-True (@(Select-SubtitleStreamsToKeep @()).Count -eq 0) 'no subtitle tracks: nothing kept'

    Write-Host "`nSidecar names" -ForegroundColor Cyan
    $names = Get-SubtitleSidecarNames -VideoBaseName 'title_t00' -Streams @((S 3), (S 5 -Forced), (S 7), (S 8 -Language '')) -Taken @('title_t00.eng.2.sup')
    Assert-True ((@($names | ForEach-Object Name) -join '|') -eq 'title_t00.eng.sup|title_t00.eng.forced.sup|title_t00.eng.3.sup|title_t00.und.sup') `
        "names Jellyfin reads: .eng / .eng.forced; a second English track skips a name already taken; untagged = und ($((@($names | ForEach-Object Name)) -join '|'))"

    Write-Host "`nffprobe/ffmpeg run (stand-in tools)" -ForegroundColor Cyan
    $probe = Join-Path $tmp 'fake-ffprobe.ps1'
    Set-Content -LiteralPath $probe -Value @'
'{"streams":[{"index":3,"codec_name":"hdmv_pgs_subtitle","tags":{"language":"eng"},"disposition":{"forced":0}},{"index":4,"codec_name":"hdmv_pgs_subtitle","tags":{"language":"fra"},"disposition":{"forced":0}},{"index":5,"codec_name":"hdmv_pgs_subtitle","tags":{"language":"eng"},"disposition":{"forced":1}}]}'
exit 0
'@
    $ffmpeg = Join-Path $tmp 'fake-ffmpeg.ps1'
    Set-Content -LiteralPath $ffmpeg -Value @'
$noOverwrite = $args -contains '-n'
"$args" | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'ffmpeg-args.txt')
foreach ($a in $args) { if ("$a" -like '*.sup' -and -not ($noOverwrite -and (Test-Path -LiteralPath $a))) { Set-Content -LiteralPath $a -Value 'PGS' } }
exit 0
'@
    $film = Join-Path $tmp 'Film (2004)'; New-Item -ItemType Directory -Path $film | Out-Null
    $mkv = Join-Path $tmp 'title_t00.mkv'; Set-Content -LiteralPath $mkv -Value 'mkv'
    $mp4 = Join-Path $film 'title_t00.mp4'; Set-Content -LiteralPath $mp4 -Value 'mp4'
    Set-Content -LiteralPath (Join-Path $film 'title_t00.eng.sup') -Value 'SOMEONE ELSES'
    $streams = Get-MkvSubtitleStreams -FfprobePath $probe -Path $mkv
    Assert-True (@($streams).Count -eq 3 -and $streams[2].Forced -and $streams[1].Language -eq 'fra') 'ffprobe JSON read: index, codec, language, forced'
    $saved = @(Save-BluraySubtitles -MkvPath $mkv -VideoPath $mp4 -FfmpegPath $ffmpeg -FfprobePath $probe)
    Assert-True (($saved -join '|') -eq 'title_t00.eng.2.sup|title_t00.eng.forced.sup') "English and forced tracks saved, a name already there skipped ($($saved -join '|'))"
    Assert-True ((Get-Content -LiteralPath (Join-Path $film 'title_t00.eng.sup')) -eq 'SOMEONE ELSES') 'an existing subtitle file is never overwritten'
    $ffArgs = Get-Content -LiteralPath (Join-Path $tmp 'ffmpeg-args.txt')
    Assert-True ($ffArgs -match '-n ' -and $ffArgs -match '-map 0:3 -c copy' -and $ffArgs -match '-map 0:5 -c copy' -and $ffArgs -notmatch '0:4') 'one ffmpeg pass, copy only, never overwrite (-n), French track left out'
    Assert-True (@(Save-BluraySubtitles -MkvPath $mkv -VideoPath $mp4 -FfmpegPath $ffmpeg -FfprobePath (Join-Path $tmp 'missing.ps1') 2>$null).Count -eq 0) 'a failing ffprobe saves nothing and does not stop the rip'

    Write-Host "`nSidecars follow the film's rename" -ForegroundColor Cyan
    Rename-Item -LiteralPath $mp4 -NewName 'Film (2004)-title_t00.mp4'
    foreach ($s in $saved) { Rename-Item -LiteralPath (Join-Path $film $s) -NewName "Film (2004)-$s" }
    $own = @('Film (2004)-title_t00.eng.2.sup', 'Film (2004)-title_t00.eng.forced.sup')
    Set-Content -LiteralPath (Join-Path $film 'Film (2004)-title_t00.fra.sup') -Value 'not ours'
    $renamed = @(Rename-SubtitleSidecars -Dir $film -OldBaseName 'Film (2004)-title_t00' -NewBaseName 'Film (2004)-Feature-BluRay' -OnlyFiles $own)
    Assert-True (($renamed -join '|') -eq 'Film (2004)-Feature-BluRay.eng.2.sup|Film (2004)-Feature-BluRay.eng.forced.sup') "this run's .sup files renamed with the film ($($renamed -join '|'))"
    Assert-True (Test-Path -LiteralPath (Join-Path $film 'Film (2004)-title_t00.fra.sup')) 'a .sup this run did not make is left alone'

    Write-Host "`nEnd-screen help" -ForegroundColor Cyan
    $lines = Get-SubtitleHelpLines -Title 'Million Dollar Baby' -ImdbId 'tt0405159' -Saved @('X-Feature-BluRay.eng.sup')
    Assert-True (($lines -join "`n") -match 'X-Feature-BluRay\.eng\.sup') 'saved files listed'
    Assert-True (($lines -join "`n") -match [regex]::Escape('https://www.opensubtitles.org/en/search/sublanguageid-eng/imdbid-0405159')) 'OpenSubtitles link goes straight to the film by IMDb id'
    $lines = Get-SubtitleHelpLines -Title 'Ran & Kagemusha' -ImdbId $null
    Assert-True (($lines -join "`n") -match 'moviename-Ran%20%26%20Kagemusha') 'no IMDb id: a title search, safely encoded'
    Assert-True (($lines -join "`n") -match 'No subtitle tracks were saved') 'says when nothing was saved'

    Write-Host "`nNumbered extras" -ForegroundColor Cyan
    $extras = Join-Path $film 'extras'; New-Item -ItemType Directory -Path $extras | Out-Null
    Assert-True ((Get-NextExtraFileName -ExtrasDir $extras -FilmName 'Film (2004)' -Extension '.mp4') -eq 'Film (2004)-Extra01.mp4') 'first extra is Extra01'
    foreach ($n in 'Film (2004)-Extra01.mp4', 'Film (2004)-Extra03.mkv', 'Film (2004)-title_t09.mp4', 'Other-Extra07.mp4') { Set-Content -LiteralPath (Join-Path $extras $n) -Value 'x' }
    Assert-True ((Get-NextExtraFileName -ExtrasDir $extras -FilmName 'Film (2004)' -Extension '.mp4') -eq 'Film (2004)-Extra04.mp4') "carries on after this film's highest number (another film's Extra07 ignored)"
    Assert-True ((Get-NextExtraFileName -ExtrasDir $extras -FilmName 'Film (2004)' -Extension '.mp4' -AlsoTaken @('Film (2004)-Extra04.mp4')) -eq 'Film (2004)-Extra05.mp4') 'names planned in this run are skipped'
    Assert-True ((Get-NextExtraFileName -ExtrasDir (Join-Path $film 'none') -FilmName 'Film [Dir]' -Extension '.mp4') -eq 'Film [Dir]-Extra01.mp4') 'no extras folder yet; brackets in the film name are fine'
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n$($script:Passed) passed, $($script:Failed) failed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
