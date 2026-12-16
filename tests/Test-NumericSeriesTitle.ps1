#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for the "-Series 4" check: a number given as the title with -Series is asked
    about (season / find title / keep / abort) before any drive prompt.

.DESCRIPTION
    Lifts Resolve-NumericSeriesTitle out of Load-Config.ps1 with the AST parser and feeds
    it scripted answers. No disc, MakeMKV or network.

.EXAMPLE
    .\tests\Test-NumericSeriesTitle.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$configPath = Join-Path $repoRoot 'Load-Config.ps1'
$ripDiscPath = Join-Path $repoRoot 'rip-disc.ps1'

function Get-ScriptAst {
    param([string]$ScriptPath)
    $tokens = $null; $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) { throw "$ScriptPath has parse errors" }
    return $ast
}

$fn = (Get-ScriptAst $configPath).FindAll({
    param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Resolve-NumericSeriesTitle'
}, $true) | Select-Object -First 1
if (-not $fn) { throw "Resolve-NumericSeriesTitle not found in Load-Config.ps1" }
. ([scriptblock]::Create($fn.Extent.Text))

$script:Passed = 0; $script:Failed = 0
$script:Counter = @{ Prompts = 0 }
function Assert-True {
    param([bool]$Condition, [string]$Name)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Name" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Name" -ForegroundColor Red }
}

# Scripted answers; $null = end of input
function New-Reader {
    param([object[]]$Answers)
    $queue = [System.Collections.Queue]::new()
    foreach ($a in $Answers) { $queue.Enqueue($a) }
    $script:Counter.Prompts = 0
    $counter = $script:Counter
    return { param($p) $counter.Prompts++; if ($queue.Count -gt 0) { $queue.Dequeue() } else { $null } }.GetNewClosure()
}

function Invoke-Quiet { param([scriptblock]$Block) & $Block 6>$null }

Write-Host "`nResolve-NumericSeriesTitle" -ForegroundColor Cyan

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title 'Detectives' -Series -ReadInput (New-Reader @('A')) }
Assert-True ($r.Title -eq 'Detectives' -and -not $r.Aborted -and $script:Counter.Prompts -eq 0) 'a word title is left alone, no prompt'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -ReadInput (New-Reader @('A')) }
Assert-True ($r.Title -eq '4' -and $script:Counter.Prompts -eq 0) 'no -Series: a number title is left alone'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '1917' -Series -ReadInput (New-Reader @('A')) }
Assert-True ($r.Title -eq '1917' -and $script:Counter.Prompts -eq 0) 'three or more digits are not asked about'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -ReadInput (New-Reader @('')) }
Assert-True ($r.Title -eq '' -and $r.Season -eq 4 -and -not $r.Aborted) 'Enter: season 4, title cleared for discovery'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -ReadInput (New-Reader @($null)) }
Assert-True ($r.Title -eq '' -and $r.Season -eq 4) 'end of input takes the default (season)'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title ' 4 ' -Series -ReadInput (New-Reader @('s')) }
Assert-True ($r.Title -eq '' -and $r.Season -eq 4) 'lower-case s and padded number'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '24' -Series -ReadInput (New-Reader @('T')) }
Assert-True ($r.Title -eq '24' -and $r.Season -eq 0 -and -not $r.Aborted) '[T] keeps "24" as the title'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -ReadInput (New-Reader @('A')) }
Assert-True ($r.Aborted) '[A] aborts'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -ReadInput (New-Reader @('x', 'S')) }
Assert-True ($r.Season -eq 4 -and $script:Counter.Prompts -eq 2) 'a bad answer asks again'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -Season 2 -ReadInput (New-Reader @('')) }
Assert-True ($r.Title -eq '' -and $r.Season -eq 2) '-Season already given: Enter finds the title, season kept'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '4' -Series -Season 2 -ReadInput (New-Reader @('S', 'F')) }
Assert-True ($r.Season -eq 2 -and $script:Counter.Prompts -eq 2) '-Season already given: [S] is not offered'

$r = Invoke-Quiet { Resolve-NumericSeriesTitle -Title '0' -Series -ReadInput (New-Reader @('')) }
Assert-True ($r.Title -eq '' -and $r.Season -eq 0) '"0" never becomes season 0'

Write-Host "`nrip-disc.ps1 wiring" -ForegroundColor Cyan
$ripText = Get-Content -LiteralPath $ripDiscPath -Raw
$callAt = $ripText.IndexOf('Resolve-NumericSeriesTitle -Title')
$driveAt = $ripText.IndexOf('Read-OutputDrive -Default')
Assert-True ($callAt -gt 0 -and $callAt -lt $driveAt) 'the check runs before the output drive prompt'
Assert-True ($ripText -match "LaunchParams\.Remove\('title'\)") 'a cleared title is dropped from the relaunch params'

Write-Host ""
$total = $script:Passed + $script:Failed
Write-Host "$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
