# Rip tickets: a small JSON file per running rip, so the next run can say
# "your rip of X didn't finish - continue now?".
#
# rip-disc.ps1 writes one when Step 1 starts, updates it at each step (and each file it
# encodes), and deletes it when the run ends normally. Ctrl+C, a closed window, a crash or
# a Stop-WithError leave it behind; a ticket whose process is gone is an unfinished rip.
# continue-rip.ps1 deletes the matching ticket when it finishes.
#
# Dot-sourced by rip-disc.ps1 and continue-rip.ps1. Only reads/writes files in the ticket
# folder (and, on resume, the one half-written MP4 named in the ticket); no drive access,
# so the check works with every drive empty.

function Get-RipTicketDir {
    if ($env:RIPDISC_TICKET_DIR) { return $env:RIPDISC_TICKET_DIR }
    $base = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [System.IO.Path]::GetTempPath() }
    return (Join-Path $base 'RipTools\rip-tickets')
}

# PowerShell 5.1's ConvertFrom-Json has no -AsHashtable; splatting needs a hashtable.
function ConvertTo-RipTicketHashtable {
    param($Object)
    $h = @{}
    if ($null -eq $Object) { return $h }
    foreach ($p in $Object.PSObject.Properties) { $h[$p.Name] = $p.Value }
    return $h
}

function Read-RipTicketFile {
    param([string]$Path)
    try {
        $t = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        $t | Add-Member -NotePropertyName Path -NotePropertyValue $Path -Force
        return $t
    } catch { return $null }
}

function Save-RipTicket {
    param([object]$Ticket, [string]$Path)
    $copy = [ordered]@{}
    foreach ($p in $Ticket.PSObject.Properties) { if ($p.Name -ne 'Path') { $copy[$p.Name] = $p.Value } }
    $tmp = "$Path.tmp"
    ([pscustomobject]$copy | ConvertTo-Json -Depth 6) | Set-Content -LiteralPath $tmp -Encoding UTF8
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

# Ticket times are stored as round-trip text; pwsh's ConvertFrom-Json hands them back as
# DateTime already, Windows PowerShell as text.
function ConvertTo-RipTicketDate {
    param($Value)
    if ($Value -is [datetime]) { return $Value }
    return [datetime]::Parse("$Value", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind)
}

# Start time of a process as round-trip text, or '' when it cannot be read.
function Get-RipProcessStart {
    param([int]$ProcessId)
    try { return (Get-Process -Id $ProcessId -ErrorAction Stop).StartTime.ToString('o') } catch { return '' }
}

# True while the process that owns the ticket is still running. The start time guards
# against Windows handing the same process id to a later, unrelated process.
function Test-RipTicketAlive {
    param([object]$Ticket)
    try { $proc = Get-Process -Id ([int]$Ticket.ProcessId) -ErrorAction Stop } catch { return $false }
    if (-not $Ticket.ProcessStart) { return $true }
    try { $start = $proc.StartTime } catch { return $true }
    $recorded = ConvertTo-RipTicketDate $Ticket.ProcessStart
    return ([math]::Abs(($start - $recorded).TotalSeconds) -lt 2)
}

function Get-RipTickets {
    param([string]$Dir = (Get-RipTicketDir))
    if (-not (Test-Path -LiteralPath $Dir)) { return @() }
    return @(Get-ChildItem -LiteralPath $Dir -Filter '*.json' -File -ErrorAction SilentlyContinue |
        ForEach-Object { Read-RipTicketFile $_.FullName } | Where-Object { $_ })
}

# Tickets whose rip is no longer running, oldest first.
function Get-UnfinishedRipTickets {
    param([string]$Dir = (Get-RipTicketDir))
    return @(Get-RipTickets -Dir $Dir | Where-Object { -not (Test-RipTicketAlive $_) } | Sort-Object { ConvertTo-RipTicketDate $_.Started })
}

# Removes tickets for the same folder that are either left over (process gone) or owned
# by this process (a ticket picked up with [C] and now being finished here).
function Remove-RipTicketsFor {
    param([string]$FinalDir = '', [string]$MakeMkvDir = '', [string]$Dir = (Get-RipTicketDir), [int]$ProcessId = $PID)
    foreach ($t in Get-RipTickets -Dir $Dir) {
        $same = ($FinalDir -and "$($t.FinalDir)" -ieq $FinalDir) -or ($MakeMkvDir -and "$($t.MakeMkvDir)" -ieq $MakeMkvDir)
        if (-not $same) { continue }
        if ([int]$t.ProcessId -eq $ProcessId -or -not (Test-RipTicketAlive $t)) {
            Remove-Item -LiteralPath $t.Path -Force -ErrorAction SilentlyContinue
        }
    }
}

# Writes a new ticket and returns its path ($null if it could not be written - a ticket
# is a convenience, never a reason to stop a rip).
#   RipParams      - rip-disc.ps1 parameters to rip the disc again (Step 1 resume)
#   ContinueParams - continue-rip.ps1 parameters without -FromStep (Step 2+ resume)
function New-RipTicket {
    param(
        [string]$Summary, [string]$Title, [string]$MakeMkvDir, [string]$FinalDir, [string]$LogFile,
        [hashtable]$RipParams = @{}, [hashtable]$ContinueParams = @{},
        [string]$Dir = (Get-RipTicketDir), [int]$ProcessId = $PID, [datetime]$Now = (Get-Date)
    )
    try {
        if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory -Path $Dir -Force -ErrorAction Stop | Out-Null }
        Remove-RipTicketsFor -FinalDir $FinalDir -MakeMkvDir $MakeMkvDir -Dir $Dir -ProcessId $ProcessId
        $id = '{0}-{1}' -f $Now.ToString('yyyyMMdd-HHmmss'), $ProcessId
        $path = Join-Path $Dir "$id.json"
        $ticket = [pscustomobject][ordered]@{
            Id = $id; ProcessId = $ProcessId; ProcessStart = (Get-RipProcessStart $ProcessId)
            Started = $Now.ToString('o'); Updated = $Now.ToString('o')
            Summary = $Summary; Title = $Title
            Step = 1; StepName = 'MakeMKV rip'; Detail = ''; PartialFile = ''; PartialSince = ''
            MakeMkvDir = $MakeMkvDir; FinalDir = $FinalDir; LogFile = $LogFile
            RipParams = $RipParams; ContinueParams = $ContinueParams
        }
        Save-RipTicket $ticket $path
        return $path
    } catch { return $null }
}

# Records progress. -PartialFile names an output being written right now (cleared by
# passing ''), so a resume knows that file is incomplete.
function Update-RipTicket {
    param([string]$Path, [int]$Step = 0, [string]$StepName, [string]$Detail, [string]$PartialFile, [int]$ProcessId = 0, [datetime]$Now = (Get-Date))
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
    try {
        $t = Read-RipTicketFile $Path
        if (-not $t) { return }
        if ($Step -gt 0) { $t.Step = $Step; $t.Detail = ''; $t.PartialFile = ''; $t.PartialSince = '' }
        if ($PSBoundParameters.ContainsKey('StepName')) { $t.StepName = $StepName }
        if ($PSBoundParameters.ContainsKey('Detail')) { $t.Detail = $Detail }
        if ($PSBoundParameters.ContainsKey('PartialFile')) {
            $t.PartialFile = $PartialFile
            $t.PartialSince = if ($PartialFile) { $Now.ToString('o') } else { '' }
        }
        if ($ProcessId -gt 0) { $t.ProcessId = $ProcessId; $t.ProcessStart = (Get-RipProcessStart $ProcessId) }
        $t.Updated = $Now.ToString('o')
        Save-RipTicket $t $Path
    } catch { }
}

function Remove-RipTicket {
    param([string]$Path)
    if ($Path) { Remove-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue }
}

# What [C] would run for a ticket: Script (file name in the repo), Params (splat), and
# NeedsDisc when it means ripping the disc again.
function Get-RipTicketResume {
    param([object]$Ticket)
    $step = [int]$Ticket.Step
    if ($step -le 1) {
        return [pscustomobject]@{ Script = 'rip-disc.ps1'; Params = (ConvertTo-RipTicketHashtable $Ticket.RipParams); NeedsDisc = $true }
    }
    $fromStep = @{ 2 = 'handbrake'; 3 = 'organize'; 4 = 'open' }[[math]::Min($step, 4)]
    $params = ConvertTo-RipTicketHashtable $Ticket.ContinueParams
    $params['FromStep'] = $fromStep
    return [pscustomobject]@{ Script = 'continue-rip.ps1'; Params = $params; NeedsDisc = $false }
}

# The half-written output named in the ticket, if it is still there and was written
# after the ticket marked it (so it is this run's file, not an older finished one).
function Get-RipTicketPartialFile {
    param([object]$Ticket)
    if (-not $Ticket.PartialFile -or -not (Test-Path -LiteralPath $Ticket.PartialFile)) { return $null }
    $item = Get-Item -LiteralPath $Ticket.PartialFile
    if ($Ticket.PartialSince) {
        $since = ConvertTo-RipTicketDate $Ticket.PartialSince
        if ($item.LastWriteTime -lt $since.AddSeconds(-5)) { return $null }
    }
    return $item
}

function Format-RipTicketAge {
    param([object]$Ticket, [datetime]$Now = (Get-Date))
    $when = (ConvertTo-RipTicketDate $Ticket.Updated).ToLocalTime()
    $day = if ($when.Date -eq $Now.Date) { 'today' } elseif ($when.Date -eq $Now.Date.AddDays(-1)) { 'yesterday' } else { $when.ToString('d MMM') }
    return "$day $($when.ToString('HH:mm'))"
}

# One prompt per unfinished rip. Returns 'continue', 'discard' or 'skip'.
# Enter = continue; end of input = skip (never acts without an answer).
function Read-UnfinishedRipChoice {
    param([object]$Ticket, [scriptblock]$ReadInput = { param($p) Read-Host $p }, [datetime]$Now = (Get-Date))
    $resume = Get-RipTicketResume $Ticket
    Write-Host ""
    Write-Host "Your rip of `"$($Ticket.Summary)`" didn't finish" -ForegroundColor Yellow
    $where = "Step $([int]$Ticket.Step)/4 ($($Ticket.StepName)$(if ($Ticket.Detail) { ", $($Ticket.Detail)" }))"
    Write-Host "  stopped at $where, last seen $(Format-RipTicketAge $Ticket -Now $Now)" -ForegroundColor White
    if ($resume.NeedsDisc) {
        Write-Host "  The disc was still being ripped - [C] rips it again, so put the disc back in." -ForegroundColor Gray
    }
    $partial = Get-RipTicketPartialFile $Ticket
    if ($partial) {
        Write-Host "  $($partial.Name) was half-encoded - [C] deletes it and encodes it again." -ForegroundColor Gray
    }
    if ($Ticket.LogFile) { Write-Host "  Log: $($Ticket.LogFile)" -ForegroundColor DarkGray }
    Write-Host "  [C] Continue now (Enter)   [D] Discard (files are left alone)   [S] Skip for now" -ForegroundColor White
    while ($true) {
        $answer = & $ReadInput "Choice"
        if ($null -eq $answer) { return 'skip' }
        switch ("$answer".Trim().ToUpper()) {
            ''  { return 'continue' }
            'C' { return 'continue' }
            'D' { return 'discard' }
            'S' { return 'skip' }
            default { Write-Host "Type C, D or S." -ForegroundColor Red }
        }
    }
}

# Asks about each unfinished rip. Returns $null (carry on with this run) or the resume
# to run: Script (full path), Params. On [C] the ticket is taken over by this process
# and the half-written file, if any, is deleted.
function Invoke-UnfinishedRipCheck {
    param([string]$ScriptRoot, [string]$Dir = (Get-RipTicketDir), [scriptblock]$ReadInput = { param($p) Read-Host $p }, [int]$ProcessId = $PID)
    foreach ($t in Get-UnfinishedRipTickets -Dir $Dir) {
        $choice = Read-UnfinishedRipChoice -Ticket $t -ReadInput $ReadInput
        if ($choice -eq 'discard') {
            Remove-RipTicket $t.Path
            Write-Host "Discarded - nothing deleted." -ForegroundColor Gray
            continue
        }
        if ($choice -eq 'skip') { continue }
        $resume = Get-RipTicketResume $t
        $partial = Get-RipTicketPartialFile $t
        if ($partial) {
            Remove-Item -LiteralPath $partial.FullName -Force -ErrorAction SilentlyContinue
            Write-Host "Deleted the half-encoded $($partial.Name)." -ForegroundColor Gray
        }
        Update-RipTicket -Path $t.Path -ProcessId $ProcessId -PartialFile ''
        return [pscustomobject]@{ Script = (Join-Path $ScriptRoot $resume.Script); Params = $resume.Params; Ticket = $t }
    }
    return $null
}
