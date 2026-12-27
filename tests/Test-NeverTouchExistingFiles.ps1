<#
.SYNOPSIS
    A rip may only rename, move or delete files it made itself.

.DESCRIPTION
    Runs the real end of Step 2 (removing the MKVs) and the real Step 3 of rip-disc.ps1 and
    continue-rip.ps1, cut out of the scripts, against temp folders that already hold a
    library: films, artwork, .nfo, subtitles and another disc's rip. Every file that was
    there before must be there afterwards with the same name and content.
    No drive, MakeMKV or HandBrake is used.

.EXAMPLE
    .\tests\Test-NeverTouchExistingFiles.ps1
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

function Import-Functions {
    param([string]$File, [string[]]$Names)
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $repoRoot $File), [ref]$null, [ref]$null)
    foreach ($n in $Names) {
        $f = $ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
        if (-not $f) { throw "$n not found in $File" }
        $f.Extent.Text
    }
}
. ([scriptblock]::Create((Import-Functions 'Load-Config.ps1' @('Test-Mp4Complete', 'Get-FinishedEncode', 'Get-RawRipFileNames', 'Remove-EncodedMkvs', 'Get-NextExtraFileName', 'Rename-SubtitleSidecars', 'Save-BluraySubtitles', 'Select-SubtitleStreamsToKeep', 'Get-SubtitleSidecarNames', 'Get-MkvSubtitleStreams')) -join "`n"))
. ([scriptblock]::Create((Import-Functions 'rip-disc.ps1' @('Get-UniqueFilePath')) -join "`n"))

# What the cut-out blocks call
function Write-Log { param($m) $script:Log += "$m" }
function Write-Timestamp { param($m) }
function Set-CurrentStep { param($StepNumber) }
function Show-StepBanner { param($StepNumber) }
function Complete-CurrentStep { }
function Start-Sleep { param($Seconds, $Milliseconds) }
function Start-Process { param($FilePath, $ArgumentList) }
function Stop-WithError { param($Step, $Message) throw "STOP: $Message" }

function Get-Between {
    param([string]$Text, [string]$From, [string]$To)
    $i = $Text.IndexOf($From); if ($i -lt 0) { throw "not found: $From" }
    $j = $Text.IndexOf($To, $i); if ($j -lt 0) { throw "not found: $To" }
    return $Text.Substring($i, $j - $i)
}

# A minimal finished MP4 (ftyp, mdat, moov) of about $SizeMB, or one cut off inside mdat
function New-Mp4 {
    param([string]$Path, [double]$SizeMB = 0, [switch]$CutOff)
    New-Item -ItemType Directory -Force -Path (Split-Path $Path) | Out-Null
    $mdat = [int]($SizeMB * 1MB) + 16
    $s = [System.IO.File]::Create($Path)
    try {
        $s.Write([byte[]](0, 0, 0, 8, 0x66, 0x74, 0x79, 0x70), 0, 8)
        $len = [BitConverter]::GetBytes([int]$mdat); [array]::Reverse($len)
        $s.Write($len, 0, 4); $s.Write([byte[]](0x6D, 0x64, 0x61, 0x74), 0, 4)
        if ($CutOff) { return }
        $s.Position = 8 + $mdat
        $s.Write([byte[]](0, 0, 0, 8, 0x6D, 0x6F, 0x6F, 0x76), 0, 8)
    } finally { $s.Dispose() }
}

$root = Join-Path $env:TEMP "ripdisc-own-files-$([guid]::NewGuid().ToString('N'))"
$startDir = Get-Location
try {
    Write-Host "`nHelpers" -ForegroundColor Cyan
    $h = Join-Path $root 'helpers'
    New-Mp4 (Join-Path $h 'good.mp4'); New-Mp4 (Join-Path $h 'half.mp4') -CutOff
    Set-Content (Join-Path $h 'empty.mp4') -Value $null
    Assert-True (Test-Mp4Complete (Join-Path $h 'good.mp4')) 'finished MP4 recognised'
    Assert-True (-not (Test-Mp4Complete (Join-Path $h 'half.mp4'))) 'cut-off MP4 is not finished'
    Assert-True (-not (Test-Mp4Complete (Join-Path $h 'empty.mp4'))) 'empty MP4 is not finished'

    $m = Join-Path $h 'title_t00.mkv'; Set-Content $m 'mkv'; $mkvItem = Get-Item $m
    $old = Join-Path $h 'title_t00.mp4'; New-Mp4 $old
    (Get-Item $old).LastWriteTimeUtc = $mkvItem.LastWriteTimeUtc.AddDays(-1)
    Assert-True ($null -eq (Get-FinishedEncode -Mkv $mkvItem -Dir $h)) "an older title_t00.mp4 is another rip's, not this MKV's encode"
    $own = Join-Path $h 'title_t00-1.mp4'; New-Mp4 $own
    (Get-Item $own).LastWriteTimeUtc = $mkvItem.LastWriteTimeUtc.AddMinutes(5)
    Assert-True ((Get-FinishedEncode -Mkv $mkvItem -Dir $h).Name -eq 'title_t00-1.mp4') 'the de-clashed "-1" encode is found'
    New-Mp4 $own -CutOff
    (Get-Item $own).LastWriteTimeUtc = $mkvItem.LastWriteTimeUtc.AddMinutes(5)
    Assert-True ($null -eq (Get-FinishedEncode -Mkv $mkvItem -Dir $h)) 'a half-written encode is not "already done"'

    Set-Content -LiteralPath (Join-Path $h '[REC]-t00.mp4') 'x'
    Assert-True ((Split-Path (Get-UniqueFilePath -DestDir $h -FileName '[REC]-t00.mp4') -Leaf) -eq '[REC]-t00-1.mp4') 'a taken name with [brackets] is seen as taken'

    foreach ($leaf in 'rip-disc.ps1', 'continue-rip.ps1') {
        $isContinue = $leaf -eq 'continue-rip.ps1'
        $text = (Get-Content -LiteralPath (Join-Path $repoRoot $leaf) -Raw) -replace "`r`n", "`n"
        $cleanup = Get-Between $text 'Write-Host "`nChecking for successful encodes..."' '# ========== STEP 3: RENAME AND ORGANIZE'
        if ($isContinue) { $cleanup = $cleanup.TrimEnd() -replace '\}$', '' }   # closes "if ($StartFromStepNumber -le 2) {"
        $step3 = Get-Between $text '# ========== STEP 3: RENAME AND ORGANIZE' '# ========== STEP 4: OPEN DIRECTORY'
        $block = [scriptblock]::Create($cleanup + "`n" + $step3)
        $step3Only = [scriptblock]::Create($step3)

        foreach ($case in 'Disc 1', 'Disc 2', 'Extras disc', 'Documentary set', 'One encode missing', 'Tiny encode', 'Resume at Step 3') {
            if ($case -eq 'Resume at Step 3' -and -not $isContinue) { continue }
            Write-Host "`n$leaf - $case, into a folder that is already in use" -ForegroundColor Cyan
            $script:Log = @()
            $dir = Join-Path $root "$leaf-$case"
            $tempRoot = Join-Path $dir 'Video'
            $filmDir = Join-Path $dir 'DVDs\Scarface'
            $extrasDir = Join-Path $filmDir 'extras'
            $finalOutputDir = if ($case -eq 'Extras disc') { $extrasDir } elseif ($case -eq 'Documentary set') { Join-Path $filmDir 'Disc1' } else { $filmDir }
            $makemkvOutputDir = Join-Path $tempRoot 'Scarface\Disc1'

            # The library that was there first
            foreach ($f in 'folder.jpg', 'backdrop.png', 'movie.nfo', 'Scarface.en.srt', 'Home video.mp4', 'extras\Trailer.mp4', 'extras\Scarface-title_t01.mp4') {
                $p = Join-Path $filmDir $f
                New-Item -ItemType Directory -Force -Path (Split-Path $p) | Out-Null
                Set-Content -LiteralPath $p -Value "original $f"
            }
            # Big enough that it used to pass the "largest encode is 10 MB" check for a bad encode,
            # and was picked as the Feature
            New-Mp4 (Join-Path $filmDir 'Another film.mp4') -SizeMB 40
            # Another disc being ripped, and something of the user's in this disc's temp folder
            foreach ($f in 'Scarface\Disc2\title_t00.mkv', 'Scarface\Disc1\notes\keep.txt') {
                $p = Join-Path $tempRoot $f
                New-Item -ItemType Directory -Force -Path (Split-Path $p) | Out-Null
                Set-Content -LiteralPath $p -Value "original $f"
            }
            $before = @{}
            Get-ChildItem -LiteralPath $dir -Recurse -File | ForEach-Object { $before[$_.FullName] = (Get-FileHash -LiteralPath $_.FullName).Hash }

            # This run's rip
            $encodeTargets = @{}
            $sizes = if ($case -eq 'Tiny encode') { 1, 1 } else { 20, 12 }
            foreach ($i in 0, 1) {
                $mkv = Join-Path $makemkvOutputDir "title_t0$i.mkv"
                Set-Content -LiteralPath $mkv -Value 'mkv'
                $encodeTargets[$mkv] = Join-Path $finalOutputDir "title_t0$i.mp4"
                if (-not ($case -eq 'One encode missing' -and $i -eq 1)) { New-Mp4 $encodeTargets[$mkv] -SizeMB $sizes[$i] }
            }
            $sourceMkvPaths = @($encodeTargets.Keys)

            $Disc = if ($case -eq 'Disc 2') { 2 } else { 1 }
            $Extras = $case -eq 'Extras disc'
            $Series = $false; $Season = 0; $StartEpisode = 1; $EpisodeNames = @(); $DriveIndex = 0; $title = 'Scarface'
            $script:IsGenreSeries = $case -eq 'Documentary set'
            $script:GenreLabel = 'Documentary'; $script:TargetDiscLabel = ''
            $isMainFeatureDisc = $Disc -eq 1 -and -not $Extras
            $featurePattern = '-Feature\.[^.]+$'; $featureSuffix = '-Feature'
            $featureExcludePattern = '-Part \d+\.[^.]+$|-Feature(-BluRay)?\.[^.]+$'
            $script:ForeignFeature = $false; $script:FeatureIsOurs = $false; $script:FeaturePart = $false
            $StartFromStepNumber = if ($case -eq 'Resume at Step 3') { 3 } else { 2 }
            $script:OwnRipFiles = @()
            function Resolve-EpisodeNames { param($FileCount, $Supplied, $DiscLabel) return @('') * $FileCount }
            function Get-EpisodeFileName { param($Title, $EpisodeTag, $EpisodeName, $Extension) return "$Title - $EpisodeTag$Extension" }

            $run = if ($case -eq 'Resume at Step 3') { $step3Only } else { $block }
            . $run 6>$null
            Set-Location $startDir

            $harmed = @($before.Keys | Where-Object { -not (Test-Path -LiteralPath $_) -or (Get-FileHash -LiteralPath $_).Hash -ne $before[$_] })
            Assert-True ($harmed.Count -eq 0) "all $($before.Count) existing files unchanged$(if ($harmed) { ': HARMED ' + ($harmed -join ', ') })"

            $mkvsLeft = @($sourceMkvPaths | Where-Object { Test-Path -LiteralPath $_ }).Count
            switch ($case) {
                'Disc 1' {
                    Assert-True ((Get-Item (Join-Path $filmDir 'Scarface-Feature.mp4')).Length -gt 19MB) "this run's largest file is the Feature, not the bigger one already there"
                    Assert-True (Test-Path (Join-Path $extrasDir 'Scarface-Extra01.mp4')) 'the extra gets a numbered name, not title_t01 (the old Scarface-title_t01.mp4 is left alone)'
                    Assert-True ($mkvsLeft -eq 0) 'encoded MKVs removed'
                }
                'Disc 2' { Assert-True ((Test-Path (Join-Path $extrasDir 'Scarface-Extra01.mp4')) -and (Test-Path (Join-Path $extrasDir 'Scarface-Extra02.mp4'))) 'both files moved to extras as Extra01 and Extra02' }
                'Extras disc' {
                    Assert-True ((Test-Path (Join-Path $extrasDir 'Scarface-Extra01.mp4')) -and (Test-Path (Join-Path $extrasDir 'Scarface-Extra02.mp4'))) 'extras disc files renamed in place to Extra01 and Extra02'
                    Assert-True (@(Get-ChildItem $extrasDir -Filter '*title_t0*' | Where-Object { $_.Name -ne 'Scarface-title_t01.mp4' }).Count -eq 0) 'no new file keeps a title_tNN name'
                }
                'Documentary set' { Assert-True (@(Get-ChildItem $filmDir -Filter 'Scarface - E0*.mp4').Count -eq 2) 'episodes numbered in the title folder' }
                'One encode missing' { Assert-True ($mkvsLeft -eq 2) 'MKVs kept when an encode is missing' }
                'Tiny encode' { Assert-True ($mkvsLeft -eq 2) 'MKVs kept when the encodes are tiny, even beside a big film' }
                'Resume at Step 3' {
                    Assert-True (Test-Path (Join-Path $filmDir 'Scarface-Feature.mp4')) "an interrupted rip's files are still organised"
                }
            }
        }
    }

    Write-Host "`nNo unsafe deletes or moves in the rip scripts" -ForegroundColor Cyan
    foreach ($leaf in 'rip-disc.ps1', 'continue-rip.ps1') {
        $lines = Get-Content -LiteralPath (Join-Path $repoRoot $leaf)
        Assert-True (@($lines | Where-Object { $_ -match 'Remove-Item.*-Recurse' }).Count -eq 0) "$leaf`: no recursive delete"
        Assert-True (@($lines | Where-Object { $_ -match '\b(Move|Rename)-Item.*-Force\b' -and $_ -notmatch '\.failed' }).Count -eq 0) "$leaf`: no forced move or rename"
        Assert-True (@($lines | Where-Object { $_ -match '\$(filesToPrefix|largestFile|nonFeatureVideos|videoFiles|episodeFiles) = Get-ChildItem' -and $_ -notmatch 'OwnRipFiles' }).Count -eq 0) "$leaf`: every Step 3 selection is limited to this run's files"
    }
} finally {
    Set-Location $startDir
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "`n$($script:Passed) passed, $($script:Failed) failed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
exit $(if ($script:Failed) { 1 } else { 0 })
