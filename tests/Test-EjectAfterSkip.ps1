#Requires -Version 5.1
<#
.SYNOPSIS
    The disc is ejected after Step 1 even when the MakeMKV rip is skipped
    ([3] Continue with existing files). Structural checks with the AST parser; no drive.
#>
$ErrorActionPreference = 'Stop'
$ripDiscPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'rip-disc.ps1'
$script:Passed = 0; $script:Failed = 0
function Assert-True {
    param([bool]$Condition, [string]$Name)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Name" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Name" -ForegroundColor Red }
}

$tokens = $null; $errs = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($ripDiscPath, [ref]$tokens, [ref]$errs)
Assert-True (-not $errs -or $errs.Count -eq 0) 'rip-disc.ps1 parses'

$skipIf = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and
    $n.Clauses[0].Item1.Extent.Text -eq '$skipMakeMkvRip' }, $false) | Select-Object -First 1
Assert-True ($null -ne $skipIf) 'found the top-level if ($skipMakeMkvRip) { skip } else { rip }'
$ejectCall = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and
    $n.GetCommandName() -eq 'Invoke-OpticalEject' }, $true) | Select-Object -First 1
Assert-True ($null -ne $ejectCall) 'found the eject call'
Assert-True ($ejectCall.Extent.StartOffset -gt $skipIf.Extent.EndOffset) 'the eject runs after the skip/rip branch, so both paths eject'
$text = Get-Content -LiteralPath $ripDiscPath -Raw
Assert-True ($text -match '\} elseif \(\$skipEjectEmpty\) \{') 'a skipped rip with an empty drive does not open the tray'
Assert-True ($text.Contains('DriveInfo (($driveLetter.TrimEnd(''\'').TrimEnd('':'')) + ":")).IsReady')) 'the empty-drive check uses the drive root'

Write-Host ""
$total = $script:Passed + $script:Failed
Write-Host "$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
