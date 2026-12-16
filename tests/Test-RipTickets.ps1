#Requires -Version 5.1
<#
.SYNOPSIS
    Tests for rip tickets: "your rip of X didn't finish - continue now?".

.DESCRIPTION
    Dot-sources RipTickets.ps1 and works in a temp folder. Dead / live owners use real
    processes (ping.exe; no child PowerShell). Get-ContinueRipCommand -AsParams is lifted
    from rip-disc.ps1 with the AST parser. No disc, MakeMKV, HandBrake or network.

.EXAMPLE
    .\tests\Test-RipTickets.ps1
#>

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path $PSScriptRoot -Parent
$ripDiscPath = Join-Path $repoRoot 'rip-disc.ps1'
$continuePath = Join-Path $repoRoot 'continue-rip.ps1'
. (Join-Path $repoRoot 'RipTickets.ps1')

$script:Passed = 0; $script:Failed = 0
function Assert-True {
    param([bool]$Condition, [string]$Name)
    if ($Condition) { $script:Passed++; Write-Host "  PASS  $Name" -ForegroundColor Green }
    else { $script:Failed++; Write-Host "  FAIL  $Name" -ForegroundColor Red }
}
function Assert-Equal {
    param($Expected, $Actual, [string]$Name)
    $ok = "$Expected" -eq "$Actual"
    if (-not $ok) { $Name += " (expected '$Expected', got '$Actual')" }
    Assert-True $ok $Name
}

$script:Counter = @{ Prompts = 0 }
function New-Reader {
    param([object[]]$Answers)
    $queue = [System.Collections.Queue]::new()
    foreach ($a in $Answers) { $queue.Enqueue($a) }
    $script:Counter.Prompts = 0
    $counter = $script:Counter
    return { param($p) $counter.Prompts++; if ($queue.Count -gt 0) { $queue.Dequeue() } else { $null } }.GetNewClosure()
}

# A process id that has already exited
function Get-DeadProcessId {
    $p = Start-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList '/c', 'exit' -WindowStyle Hidden -PassThru
    $p.WaitForExit()
    return $p.Id
}

$root = Join-Path ([System.IO.Path]::GetTempPath()) ("rip-tickets-test-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $root | Out-Null
$dir = Join-Path $root 'tickets'
$live = $null
try {
    $ripParams = @{ title = 'The Detectives'; Series = $true; Season = 2; Drive = 'D:'; OutputDrive = 'F:' }
    $contParams = @{ title = 'The Detectives'; Series = $true; Season = 2; OutputDrive = 'F:'; StartEpisode = 1 }
    $newArgs = @{ Summary = 'TV Series: The Detectives - Season 2, Disc 1'; Title = 'The Detectives'
        MakeMkvDir = 'C:\Video\The Detectives\Season2\Disc1'; FinalDir = 'F:\Series\The Detectives\Season 2\Disc1'
        LogFile = 'C:\Video\logs\x.log'; RipParams = $ripParams; ContinueParams = $contParams; Dir = $dir }

    # New-RipTicket with some of $newArgs replaced (5.1 cannot splat and name the same parameter)
    function New-TestTicket {
        param([hashtable]$Over = @{})
        $a = @{} + $newArgs
        foreach ($k in $Over.Keys) { $a[$k] = $Over[$k] }
        New-RipTicket @a
    }

    Write-Host "`nWriting and finding tickets" -ForegroundColor Cyan
    $mine = New-TestTicket
    Assert-True (Test-Path -LiteralPath $mine) 'New-RipTicket writes a file (folder created)'
    Assert-Equal 0 @(Get-UnfinishedRipTickets -Dir $dir).Count 'a ticket whose rip is still running is not unfinished'
    Assert-Equal 1 @(Get-RipTickets -Dir $dir).Count 'but it is listed'

    $dead = Get-DeadProcessId
    $deadPath = New-TestTicket @{ ProcessId = $dead; MakeMkvDir = 'C:\Video\Other\Disc1'; FinalDir = 'F:\DVDs\Other' }
    $u = @(Get-UnfinishedRipTickets -Dir $dir)
    Assert-True ($u.Count -eq 1 -and $u[0].Path -eq $deadPath) 'a ticket whose process has gone is unfinished'

    $t = Read-RipTicketFile $mine
    $t.ProcessStart = (Get-Date).AddDays(-3).ToString('o')
    Save-RipTicket $t $mine
    Assert-Equal 2 @(Get-UnfinishedRipTickets -Dir $dir).Count 'same process id but a different start time (id reused) is unfinished'
    Remove-Item -LiteralPath $mine

    Write-Host "`nUpdating" -ForegroundColor Cyan
    Update-RipTicket -Path $deadPath -Step 2 -StepName 'HandBrake encoding'
    Update-RipTicket -Path $deadPath -Detail 'encoding file 3 of 6' -PartialFile (Join-Path $root 'C3_t02.mp4')
    $t = Read-RipTicketFile $deadPath
    Assert-True ($t.Step -eq 2 -and $t.StepName -eq 'HandBrake encoding' -and $t.Detail -eq 'encoding file 3 of 6') 'step and detail recorded'
    Assert-True ($t.PartialFile -like '*C3_t02.mp4' -and $t.PartialSince) 'the file being written is recorded with a time'
    Update-RipTicket -Path $deadPath -Step 3 -StepName 'Organize files'
    $t = Read-RipTicketFile $deadPath
    Assert-True ($t.Step -eq 3 -and $t.Detail -eq '' -and $t.PartialFile -eq '') 'a new step clears detail and the partial file'
    Update-RipTicket -Path (Join-Path $dir 'missing.json') -Step 2
    Assert-True (-not (Test-Path (Join-Path $dir 'missing.json'))) 'updating a missing ticket does nothing'

    Write-Host "`nWhat [C] runs" -ForegroundColor Cyan
    $t = Read-RipTicketFile $deadPath; $t.Step = 1
    $r = Get-RipTicketResume $t
    Assert-True ($r.Script -eq 'rip-disc.ps1' -and $r.NeedsDisc -and $r.Params.title -eq 'The Detectives' -and $r.Params.Drive -eq 'D:') 'Step 1: rip the disc again with the same details'
    Assert-True ($r.Params.Season -eq 2 -and $r.Params.Series -eq $true) 'numbers and switches survive the JSON round trip'
    $t.Step = 2
    $r = Get-RipTicketResume $t
    Assert-True ($r.Script -eq 'continue-rip.ps1' -and -not $r.NeedsDisc -and $r.Params.FromStep -eq 'handbrake' -and $r.Params.StartEpisode -eq 1) 'Step 2: continue-rip.ps1 -FromStep handbrake'
    $t.Step = 3; Assert-Equal 'organize' (Get-RipTicketResume $t).Params.FromStep 'Step 3: -FromStep organize'
    $t.Step = 4; Assert-Equal 'open' (Get-RipTicketResume $t).Params.FromStep 'Step 4: -FromStep open'

    Write-Host "`nThe prompt" -ForegroundColor Cyan
    $t = Read-RipTicketFile $deadPath
    Assert-Equal 'continue' (Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('')) 6>$null) 'Enter continues'
    Assert-Equal 'continue' (Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('c')) 6>$null) 'c continues'
    Assert-Equal 'discard' (Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('D')) 6>$null) 'D discards'
    Assert-Equal 'skip' (Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('s')) 6>$null) 'S skips'
    Assert-Equal 'skip' (Read-UnfinishedRipChoice $t -ReadInput (New-Reader @()) 6>$null) 'end of input skips (never acts unasked)'
    $c = Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('x', 'c')) 6>$null
    Assert-True ($c -eq 'continue' -and $script:Counter.Prompts -eq 2) 'junk asks again'
    $text = (& { Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('s')) } 6>&1 | Out-String)
    Assert-True ($text -match "The Detectives - Season 2, Disc 1.*didn't finish" -and $text -match 'Step 3/4 \(Organize files\)') 'the prompt names the rip and where it stopped'
    $t.Step = 1
    $text = (& { Read-UnfinishedRipChoice $t -ReadInput (New-Reader @('s')) } 6>&1 | Out-String)
    Assert-True ($text -match 'put the disc back in') 'Step 1 says the disc is needed'
    Assert-Equal 'today 14:05' (Format-RipTicketAge ([pscustomobject]@{ Updated = (Get-Date '2026-12-01 14:05').ToString('o') }) -Now (Get-Date '2026-12-01 20:00')) 'age: today'
    Assert-Equal 'yesterday 23:50' (Format-RipTicketAge ([pscustomobject]@{ Updated = (Get-Date '2026-11-30 23:50').ToString('o') }) -Now (Get-Date '2026-12-01 08:00')) 'age: yesterday'

    Write-Host "`nThe check" -ForegroundColor Cyan
    $res = Invoke-UnfinishedRipCheck -ScriptRoot $repoRoot -Dir $dir -ReadInput (New-Reader @('s')) 6>$null
    Assert-True ($null -eq $res -and (Test-Path -LiteralPath $deadPath)) '[S] carries on with this run and keeps the ticket'
    $res = Invoke-UnfinishedRipCheck -ScriptRoot $repoRoot -Dir $dir -ReadInput (New-Reader @('d')) 6>$null
    Assert-True ($null -eq $res -and -not (Test-Path -LiteralPath $deadPath)) '[D] deletes only the ticket'

    $partial = Join-Path $root 'C3_t02.mp4'
    Set-Content -LiteralPath $partial -Value 'half'
    $p2 = New-TestTicket @{ ProcessId = (Get-DeadProcessId) }
    Update-RipTicket -Path $p2 -Step 2 -StepName 'HandBrake encoding'
    Update-RipTicket -Path $p2 -Detail 'encoding file 3 of 6' -PartialFile $partial -Now (Get-Date).AddSeconds(-30)
    $res = Invoke-UnfinishedRipCheck -ScriptRoot $repoRoot -Dir $dir -ReadInput (New-Reader @('')) -ProcessId $PID 6>$null
    Assert-True ($res.Script -eq (Join-Path $repoRoot 'continue-rip.ps1') -and $res.Params.FromStep -eq 'handbrake') '[C] returns continue-rip.ps1 with its parameters'
    Assert-True (-not (Test-Path -LiteralPath $partial)) '[C] deletes the half-encoded file'
    $t = Read-RipTicketFile $p2
    Assert-True ([int]$t.ProcessId -eq $PID -and $t.PartialFile -eq '') '[C] hands the ticket to this process'
    Assert-Equal 0 @(Get-UnfinishedRipTickets -Dir $dir).Count 'so it is not offered again while the resume runs'

    $older = Join-Path $root 'C4_t03.mp4'
    Set-Content -LiteralPath $older -Value 'finished earlier'
    (Get-Item -LiteralPath $older).LastWriteTime = (Get-Date).AddHours(-2)
    $p3 = New-TestTicket @{ ProcessId = (Get-DeadProcessId); MakeMkvDir = 'C:\Video\B\Disc1'; FinalDir = 'F:\DVDs\B' }
    Update-RipTicket -Path $p3 -Step 2 -StepName 'HandBrake encoding'
    Update-RipTicket -Path $p3 -PartialFile $older
    $res = Invoke-UnfinishedRipCheck -ScriptRoot $repoRoot -Dir $dir -ReadInput (New-Reader @('c')) 6>$null
    Assert-True (Test-Path -LiteralPath $older) 'a file older than the ticket mark is never deleted'
    Remove-Item -LiteralPath $p3

    Write-Host "`nCleaning up" -ForegroundColor Cyan
    $stale = New-TestTicket @{ ProcessId = (Get-DeadProcessId); MakeMkvDir = 'C:\Video\C\Disc1'; FinalDir = 'F:\DVDs\C' }
    $fresh = New-TestTicket @{ MakeMkvDir = 'C:\Video\C\Disc1'; FinalDir = 'F:\DVDs\C2'; ProcessId = $PID }
    Assert-True (-not (Test-Path -LiteralPath $stale) -and (Test-Path -LiteralPath $fresh)) 'a new rip into the same MakeMKV folder replaces a left-over ticket'

    $live = Start-Process -FilePath "$env:SystemRoot\System32\PING.EXE" -ArgumentList '-n', '30', '127.0.0.1' -WindowStyle Hidden -PassThru
    $other = New-TestTicket @{ ProcessId = $live.Id; MakeMkvDir = 'C:\Video\D\Disc1'; FinalDir = 'F:\DVDs\D' }
    Remove-RipTicketsFor -FinalDir 'F:\DVDs\D' -Dir $dir
    Assert-True (Test-Path -LiteralPath $other) "another window's running rip is never removed"
    $leftover = New-TestTicket @{ ProcessId = (Get-DeadProcessId); MakeMkvDir = 'C:\Video\E\Disc1'; FinalDir = 'F:\DVDs\E' }
    Remove-RipTicketsFor -FinalDir 'f:\dvds\e' -Dir $dir
    Assert-True (-not (Test-Path -LiteralPath $leftover)) 'finishing removes a left-over ticket for the same folder (any case)'
    Remove-RipTicketsFor -FinalDir 'F:\DVDs\C2' -Dir $dir
    Assert-True (-not (Test-Path -LiteralPath $fresh)) "finishing removes this process's own ticket"

    $bad = Join-Path $dir 'broken.json'
    Set-Content -LiteralPath $bad -Value '{ not json'
    Assert-True ($null -eq (Read-RipTicketFile $bad)) 'a damaged ticket file is ignored'
    $null = Get-UnfinishedRipTickets -Dir $dir
    Assert-True $true 'listing survives a damaged ticket'
    Assert-True ($null -eq (New-TestTicket @{ Dir = 'Q:\no\such\drive' })) 'a ticket that cannot be written returns $null (the rip carries on)'

    Write-Host "`nGet-ContinueRipCommand -AsParams" -ForegroundColor Cyan
    $tokens = $null; $errs = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($ripDiscPath, [ref]$tokens, [ref]$errs)
    $fn = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Get-ContinueRipCommand' }, $true) | Select-Object -First 1
    . ([scriptblock]::Create($fn.Extent.Text))
    $common = @{ Title = 'Say "Hi" $5'; RemainingStepNumbers = @(2, 3, 4); Series = $true; Season = 2; Disc = 3; OutputDrive = 'F:'; StartEpisode = 7; EpisodeNames = @('A', 'B'); DiscDbHash = 'ABC' }
    $cmd = Get-ContinueRipCommand @common
    $prm = Get-ContinueRipCommand @common -AsParams
    Assert-True ($prm -is [hashtable]) 'returns a hashtable'
    Assert-True ($prm.title -eq 'Say "Hi" $5' -and $prm.FromStep -eq 'handbrake' -and $prm.Season -eq 2 -and $prm.Disc -eq 3 -and $prm.StartEpisode -eq 7 -and $prm.DiscDbHash -eq 'ABC') 'carries the same values, title kept exactly'
    $cmdNames = @([regex]::Matches($cmd, '(?<=\s)-([A-Za-z]+)') | ForEach-Object { $_.Groups[1].Value.ToLower() } | Sort-Object -Unique)
    $prmNames = @($prm.Keys | ForEach-Object { $_.ToLower() } | Sort-Object -Unique)
    Assert-Equal ($cmdNames -join ',') ($prmNames -join ',') 'the same parameters as the copy-paste command'
    $partPrm = Get-ContinueRipCommand -Title 'Film' -RemainingStepNumbers @(2, 3, 4) -Disc 2 -FilmPart -AsParams
    Assert-True ($partPrm.FilmPart -eq $true -and $partPrm.Disc -eq 2) 'a film part keeps -FilmPart and its disc number'

    Write-Host "`nWiring" -ForegroundColor Cyan
    $rip = Get-Content -LiteralPath $ripDiscPath -Raw
    $cont = Get-Content -LiteralPath $continuePath -Raw
    $checkAt = $rip.IndexOf('Invoke-UnfinishedRipCheck -ScriptRoot')
    Assert-True ($checkAt -gt 0 -and $checkAt -lt $rip.IndexOf('Read-OutputDrive -Default')) 'the check runs before the output drive prompt'
    Assert-True ($rip.IndexOf('$script:RipTicketPath = New-RipTicket') -lt $rip.IndexOf('Set-CurrentStep -StepNumber 1')) 'the ticket is written before Step 1'
    Assert-True ($rip -match "(?s)\`$ticketContinueParams = Get-ContinueRipCommand -AsParams.{0,800}-FilmPart:\`$FilmPart" -and $rip -match "if \(\`$FilmPart\) \{ \`$ticketRipParams\['FilmPart'\]") 'a film part ticket remembers -FilmPart (resume and rerun)'
    Assert-True ($rip -match '(?s)RIP SESSION COMPLETE[^\r\n]*\r?\n\s*Remove-RipTicket \$script:RipTicketPath') 'a finished rip removes its ticket'
    Assert-True ($rip -match 'QUEUE MODE: Job added[^\r\n]*\r?\n\s*Remove-RipTicket') 'a queued rip removes its ticket'
    Assert-True ($cont -match 'CONTINUE SESSION COMPLETE[^\r\n]*\r?\n\s*Remove-RipTicketsFor -FinalDir') 'a finished continue-rip removes the ticket'
    Assert-True ($rip -match 'IsInputRedirected') 'scripted runs (redirected input) skip the check'
} finally {
    if ($live -and -not $live.HasExited) { $live.Kill() }
    Remove-Item -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host ""
$total = $script:Passed + $script:Failed
Write-Host "$($script:Passed)/$total passed" -ForegroundColor $(if ($script:Failed) { 'Red' } else { 'Green' })
if ($script:Failed) { exit 1 }
