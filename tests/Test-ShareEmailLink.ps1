#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for the "share with a friend" email link on the end screen.

.DESCRIPTION
    Lifts Get-ShareEmailUri, Format-TerminalLink and Show-CoffeeBadge out of rip-disc.ps1
    and continue-rip.ps1 via the PowerShell AST parser, checks the mailto: link decodes to
    the agreed subject and body, and that every end-screen line is 72 columns wide with and
    without terminal hyperlinks.

.EXAMPLE
    .\tests\Test-ShareEmailLink.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent

$script:Passed = 0
$script:Failed = 0
function Assert-True {
    param([bool]$Condition, [string]$Because)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Because" -ForegroundColor Green }
    else            { $script:Failed++; Write-Host "  FAIL  $Because" -ForegroundColor Red }
}

function Get-FunctionText {
    param([string]$Path, [string]$Name)
    $tokens = $null; $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors -and $parseErrors.Count -gt 0) { throw "$Path has $($parseErrors.Count) parse error(s)." }
    $fn = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true) | Select-Object -First 1
    if (-not $fn) { throw "Function '$Name' not found in $Path" }
    return $fn.Extent.Text
}

$expectedSubject = "Free DVD/Blu-ray/CD ripping tool for media server that I've been using"
$expectedBody = "Hey, I've been using a free tool called ripdisc to rip home media content - it has made things much less manual and faster. You might like to try it out here - (see video tutorial below on how to set it up): https://github.com/stephenbeale/ripdisc`r`n`r`nAll the best,`r`n"
$esc = [char]27

foreach ($scriptName in @('rip-disc.ps1', 'continue-rip.ps1')) {
    Write-Host "`n$scriptName" -ForegroundColor Cyan
    $path = Join-Path $repoRoot $scriptName
    foreach ($name in @('Get-ShareEmailUri', 'Format-TerminalLink', 'Show-CoffeeBadge')) {
        . ([scriptblock]::Create((Get-FunctionText -Path $path -Name $name)))
    }

    $uri = Get-ShareEmailUri
    Assert-True ($uri.StartsWith('mailto:?subject=')) "link is a mailto: with no fixed recipient"
    Assert-True ($uri -notmatch '[\s"<>]') "link has no raw spaces, quotes or angle brackets"
    $query = $uri.Substring('mailto:?'.Length)
    $parts = @{}
    foreach ($pair in $query.Split('&')) {
        $kv = $pair.Split('=', 2)
        $parts[$kv[0]] = [uri]::UnescapeDataString($kv[1])
    }
    Assert-True ($parts.Keys.Count -eq 2) "link has exactly subject and body"
    Assert-True ($parts['subject'] -ceq $expectedSubject) "subject decodes to the agreed text"
    Assert-True ($parts['body'] -ceq $expectedBody) "body decodes to the agreed text with the repo URL"
    Assert-True ($uri.Length -lt 2000) "link is under 2000 characters (mail client limit)"
    $gmail = Get-ShareEmailUri -Gmail
    Assert-True ($gmail.StartsWith('https://mail.google.com/mail/?view=cm&') -and $gmail.Length -lt 2000) "Gmail link opens a new message"
    Assert-True ([uri]::UnescapeDataString([regex]::Match($gmail, '&su=([^&]+)').Groups[1].Value) -ceq $expectedSubject) "Gmail link has the same subject"
    Assert-True ([uri]::UnescapeDataString([regex]::Match($gmail, '&body=([^&]+)').Groups[1].Value) -ceq $expectedBody) "Gmail link has the same text"
    Assert-True ($gmail -notmatch '&to=|[\s"<>]') "Gmail link names no recipient and has no raw spaces"

    foreach ($mode in @('plain', 'links', 'terminal without WT_SESSION')) {
        $savedWt = $env:WT_SESSION; $savedTp = $env:TERM_PROGRAM
        # Write-Host -NoNewline pieces arrive as separate records; rebuild the screen lines.
        $lines = @()
        $current = ''
        foreach ($rec in (& {
            $script:InWindowsTerminal = $mode -like 'terminal*'
            if ($mode -eq 'links') { $env:WT_SESSION = 'test' } else { $env:WT_SESSION = $null; $env:TERM_PROGRAM = $null }
            try { Show-CoffeeBadge 6>&1 } finally { $env:WT_SESSION = $savedWt; $env:TERM_PROGRAM = $savedTp }
        })) {
            $current += [string]$rec.MessageData.Message
            if (-not $rec.MessageData.NoNewLine) { $lines += $current; $current = '' }
        }
        $visible = $lines | ForEach-Object { $_ -replace "$esc\]8;;[^$esc]*$esc\\", '' } | Where-Object { $_ -ne '' }
        $bad = @($visible | Where-Object { $_.Length -ne 72 })
        Assert-True ($bad.Count -eq 0) "[$mode] every box line is 72 columns wide$(if ($bad) { ': ' + ($bad -join ' | ') })"
        $shareIdx  = [array]::IndexOf(@($visible | ForEach-Object { $_ -like '*Know someone with a shelf of DVDs*' }), $true)
        $coffeeIdx = [array]::IndexOf(@($visible | ForEach-Object { $_ -like '*A coffee keeps the tools coming*' }), $true)
        Assert-True ($shareIdx -gt 0 -and $shareIdx -lt $coffeeIdx) "[$mode] share section comes just before the last coffee"
        $joined = $lines -join "`n"
        if ($mode -ne 'plain') {
            Assert-True ($joined.Contains("$esc]8;;$uri$esc\")) "[$mode] the mailto: link is a clickable terminal hyperlink"
            Assert-True ($joined.Contains("$esc]8;;$gmail$esc\")) "[$mode] the Gmail link is one too"
        } else {
            Assert-True (-not $joined.Contains("$esc]")) "[plain] no escape codes in a console without hyperlinks"
            Assert-True ($joined.Contains('>> https://github.com/stephenbeale/ripdisc')) "[plain] the repo URL is shown to pass on"
            Assert-True (-not ($joined -match 'pre-written|already written|Gmail')) "[plain] does not promise an email there is no link for"
        }
    }
}

Write-Host "`n$($script:Passed) passed, $($script:Failed) failed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
