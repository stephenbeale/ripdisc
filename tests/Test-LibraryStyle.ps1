#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for the library style setting (libraryStyle: jellyfin / plex) in Load-Config.ps1,
    and for how rip-disc.ps1 and continue-rip.ps1 use it to name a film's files.

.DESCRIPTION
    Functions are lifted out of Load-Config.ps1 with the parser, so the shipped code is tested.
    Jellyfin style must keep the original names exactly; plex style names the main file after
    its folder ("Film (1970).mp4"), Blu-ray " - BluRay", parts " - pt1", extras in "Other".

.EXAMPLE
    .\tests\Test-LibraryStyle.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$configPath = Join-Path $repoRoot 'Load-Config.ps1'

$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($configPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) { throw "Load-Config.ps1 has parse errors" }
foreach ($name in 'Get-FeatureNamePattern', 'Get-FeatureSuffix', 'Get-FeatureExcludePattern', 'Resolve-FeaturePattern', 'Get-ExistingFeatureFile', 'Rename-FeatureToPartOne') {
    $fn = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true) | Select-Object -First 1
    if (-not $fn) { throw "Function '$name' not found" }
    . ([scriptblock]::Create($fn.Extent.Text))
}
$script:AnyFeaturePattern = '-Feature(-BluRay)?\.[^.]+$'

$script:Passed = 0; $script:Failed = 0
function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($Expected -ceq $Actual) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Because`n        expected: [$Expected]`n        actual:   [$Actual]" -ForegroundColor Red }
}

Write-Host "`nReading the setting" -ForegroundColor Cyan
$cfgText = Get-Content -LiteralPath $configPath -Raw
$line = ([regex]::Match($cfgText, '(?m)^\$script:Config_LibraryStyle = .+$')).Value
$extrasLine = ([regex]::Match($cfgText, '(?m)^\$script:ExtrasFolderName = .+$')).Value
foreach ($case in @(@{ Json = $null; Style = 'jellyfin'; Extras = 'extras' }, @{ Json = '{"libraryStyle":"Plex"}'; Style = 'plex'; Extras = 'Other' },
                    @{ Json = '{"libraryStyle":"kodi"}'; Style = 'jellyfin'; Extras = 'extras' })) {
    $cfg = if ($case.Json) { $case.Json | ConvertFrom-Json } else { $null }
    Invoke-Expression $line; Invoke-Expression $extrasLine
    Assert-Equal $case.Style $script:Config_LibraryStyle "config $($case.Json) -> $($case.Style)"
    Assert-Equal $case.Extras $script:ExtrasFolderName "  extras folder $($case.Extras)"
}

Write-Host "`nJellyfin style keeps the original names" -ForegroundColor Cyan
$script:Config_LibraryStyle = 'jellyfin'
Assert-Equal '-Feature' (Get-FeatureSuffix) 'DVD'
Assert-Equal '-Feature-BluRay' (Get-FeatureSuffix -Bluray) 'Blu-ray'
Assert-Equal '-Part 2' (Get-FeatureSuffix -Part 2) 'part'
Assert-Equal '-Feature\.[^.]+$' (Get-FeatureNamePattern) 'pattern unchanged'
Assert-Equal '-Part \d+\.[^.]+$|-Feature(-BluRay)?\.[^.]+$' (Get-FeatureExcludePattern) 'exclude pattern unchanged'

Write-Host "`nPlex style" -ForegroundColor Cyan
$script:Config_LibraryStyle = 'plex'
Assert-Equal '' (Get-FeatureSuffix) 'DVD: just the folder name'
Assert-Equal ' - BluRay' (Get-FeatureSuffix -Bluray) 'Blu-ray: a version name'
Assert-Equal ' - pt2' (Get-FeatureSuffix -Part 2) 'part: pt2'
$folder = 'Little Big Man (1970)'
$dvd = Resolve-FeaturePattern -Pattern (Get-FeatureNamePattern) -FolderName $folder
$excl = Resolve-FeaturePattern -Pattern (Get-FeatureExcludePattern) -FolderName $folder
Assert-Equal $true ('Little Big Man (1970).mp4' -match $dvd) 'the film matches'
Assert-Equal $false ('Little Big Man (1970)-title_t01.mp4' -match $dvd) 'an extra does not'
Assert-Equal $false ('Little Big Man (1970) - BluRay.mp4' -match $dvd) 'the Blu-ray version is not the DVD'
foreach ($n in 'Little Big Man (1970).mp4', 'Little Big Man (1970) - BluRay.mkv', 'Little Big Man (1970) - pt2.mp4') {
    Assert-Equal $true ($n -match $excl) "kept out of extras: $n"
}
Assert-Equal $false ('Little Big Man (1970)-title_t01.mp4' -match $excl) 'extras are still moved'
Assert-Equal $false ('Creature Feature.mp4' -match (Resolve-FeaturePattern -Pattern (Get-FeatureExcludePattern) -FolderName 'Film [Cut] (1999)')) 'brackets in a folder name are literal'
Assert-Equal $true ('Film [Cut] (1999).mp4' -match (Resolve-FeaturePattern -Pattern (Get-FeatureNamePattern) -FolderName 'Film [Cut] (1999)')) 'brackets: the film matches'

$tmp = Join-Path ([IO.Path]::GetTempPath()) ("ripdisc-style-" + [guid]::NewGuid().ToString('N'))
try {
    $dir = Join-Path $tmp $folder
    New-Item -ItemType Directory -Path $dir | Out-Null
    New-Item -ItemType File -Path (Join-Path $dir 'Little Big Man (1970).mp4') | Out-Null
    New-Item -ItemType File -Path (Join-Path $dir 'Little Big Man (1970)-title_t01.mp4') | Out-Null
    Assert-Equal 'Little Big Man (1970).mp4' (Get-ExistingFeatureFile -FolderPath $dir -Pattern (Get-FeatureNamePattern)) 'finds the film already there (clash check)'
    Assert-Equal $null (Get-ExistingFeatureFile -FolderPath $dir -Pattern (Get-FeatureNamePattern -Bluray)) 'no Blu-ray version yet'
    Assert-Equal 'Little Big Man (1970).mp4 -> Little Big Man (1970) - pt1.mp4' (Rename-FeatureToPartOne -FolderPath $dir) 'Part 2 turns Disc 1 into pt1'
    Assert-Equal '' "$(Rename-FeatureToPartOne -FolderPath $dir)" 'a second call does nothing'
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host "`nThe scripts use the style" -ForegroundColor Cyan
foreach ($s in 'rip-disc.ps1', 'continue-rip.ps1') {
    $body = Get-Content -LiteralPath (Join-Path $repoRoot $s) -Raw
    Assert-Equal $false ($body -match 'Join-Path \$finalOutputDir "extras"') "$s has no fixed `"extras`" folder left"
    Assert-Equal $true ($body.Contains('$extrasDir = Join-Path $finalOutputDir $script:ExtrasFolderName')) "$s extras folder follows the style"
    Assert-Equal $true ($body.Contains('$featureSuffix = Get-FeatureSuffix -Bluray:$Bluray')) "$s main file name follows the style"
    Assert-Equal $true ($body.Contains('$featurePattern = Resolve-FeaturePattern')) "$s fills the folder name into the patterns"
}

# An .nfo or poster named after the film is not the film (Plex names both like the folder)
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("ripdisc-style-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
    foreach ($s in 'rip-disc.ps1', 'continue-rip.ps1') {
        $line = [regex]::Match((Get-Content -LiteralPath (Join-Path $repoRoot $s) -Raw), '\$featureExists = (Get-ChildItem[^\r\n]+)').Groups[1].Value
        $check = [scriptblock]::Create($line)
        foreach ($style in 'plex', 'jellyfin') {
            Get-ChildItem -LiteralPath $tmp -File | Remove-Item
            $featurePattern = Resolve-FeaturePattern -Pattern (Get-FeatureNamePattern -Style $style) -FolderName $folder
            $film = $folder + (Get-FeatureSuffix -Style $style)
            foreach ($ext in '.nfo', '.jpg') { New-Item -ItemType File -Path (Join-Path $tmp "$film$ext") | Out-Null }
            Push-Location $tmp
            try {
                Assert-Equal 0 @(& $check).Count "$s ($style): an .nfo and a poster are not the film"
                New-Item -ItemType File -Path (Join-Path $tmp "$film.mp4") | Out-Null
                Assert-Equal "$film.mp4" "$((& $check).Name)" "$s ($style): the film itself is found"
            } finally { Pop-Location }
        }
    }
} finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host "`n$script:Passed passed, $script:Failed failed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
