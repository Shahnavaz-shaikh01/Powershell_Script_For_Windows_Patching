#Requires -Version 5.1
# ==============================================================================
# Script Name  : WindowsPatchRemediationTool.ps1
# Version      : 4.5.0
# Author       : Shahnavaz Shaikh
# Last Updated : 18/03/2026
#
# ==============================================================================
# WHAT THIS SCRIPT DOES
# ==============================================================================
#
#   STARTUP -- MONTHLY ARCHIVE CHECK
#     On every launch the script silently checks the Master Dashboard. If the
#     most recent run cycle belongs to a previous month, the dashboard is moved
#     to the Archive folder as Master_Dashboard_MMMyyyy.xlsx and a fresh blank
#     dashboard is created ready for the new month.
#
#   STEP 1 -- EXTRACT HOSTNAMES
#     Reads Incident.xlsx, pulls computer names from each ticket description,
#     and maps each incident to the correct CSEC Control Name using a 3-tier
#     matching engine (Exact -> Fuzzy -> Keyword scoring).
#
#   STEP 2 -- PING HOSTS
#     Pings every extracted machine once to determine Online / Offline status.
#
#   STEP 3 -- TS EXECUTION (BATCH OR SINGLE HOST)
#     Launches UpdateCycle on each Online host via remote PowerShell. Reads the
#     actual terminal output to verify all steps completed -- not just exit code.
#     Also checks Pending Reboot status before executing on each host.
#
#   STEP 4 -- AUTO-RENAME & CONTROL STATUS REFRESH
#     Renames raw Tableau exports using the CSEC code found inside each file,
#     verifies the dataset checklist, then updates Ctrl Stts Cd in the dashboard.
#
#   STEP 5 -- SAVE MASTER DASHBOARD
#     Backs up, saves, and auto-formats the dashboard. Checks if the file is
#     open in Excel before writing to avoid crashes.
#
#   STEP 6 -- WEEKLY REPORT
#     Generates a one-row summary of the latest run. Newest row always on top.
#     Includes Pending Reboot count alongside the standard metrics.
#
#   STEP 7 -- RESTORE LAST BACKUP
#     Finds the most recent backup file and restores it in one click.
#
#   OPTION 9 -- PATCH AUTOMATION HELPER TOOL
#     1 - Configure Time Zone
#     2 - Extract Site Code & Region
#     3 - Build Unified Inventory  (full rebuild each run)
#     4 - Log Scanner -- Single Host
#     5 - Log Scanner -- Batch RED Hosts
#
# ==============================================================================
# PREREQUISITES
# ==============================================================================
#
#   1. PowerShell 5.1 or higher
#   2. ImportExcel module:  Install-Module ImportExcel -Scope CurrentUser
#   3. PathVariables.ps1 must exist in the Input folder next to this script
#   4. UpdateCycle_v4.3.ps1 must exist at the path set in PathVariables.ps1
#   5. WinRM must be enabled on target machines
#
# ==============================================================================


# ==============================================================================
# STARTUP -- LOAD CONFIG
# ==============================================================================

# Set BasePath HERE from $PSScriptRoot before dot-sourcing PathVariables.ps1.
# This guarantees all paths are relative to wherever this script actually lives
# regardless of how PowerShell resolves $PSScriptRoot inside a dot-sourced file.
# Moving the entire folder to a new location or drive requires no changes.
$global:BasePath = $PSScriptRoot

$ConfigPath = "$global:BasePath\Input\PathVariables.ps1"
if (!(Test-Path $ConfigPath)) {
    Write-Host "FATAL: PathVariables.ps1 not found." -ForegroundColor Red
    Write-Host "Expected : $global:BasePath\Input\PathVariables.ps1" -ForegroundColor Yellow
    Write-Host "BasePath resolved to: $global:BasePath" -ForegroundColor Yellow
    Write-Host "Ensure you are running the script from its own folder:" -ForegroundColor Yellow
    Write-Host "  cd ""$global:BasePath""" -ForegroundColor Yellow
    Write-Host "  .\WindowsPatchRemediationTool.ps1" -ForegroundColor Yellow
    Read-Host "Press Enter to exit"
    exit 1
}

. $ConfigPath
Import-Module ImportExcel -ErrorAction Stop

# Ensure all required folders exist before anything else runs
foreach ($folder in @(
    $global:BackupPath,
    $global:ArchivePath,
    (Split-Path $global:ErrorLog -Parent),
    (Split-Path $global:MasterDashboard -Parent)
)) {
    if (!(Test-Path $folder)) { New-Item $folder -ItemType Directory -Force | Out-Null }
}

$global:LastError = $null
$RunCycle         = Get-Date -Format "yyyyMMdd-HHmm"
$TempPath         = "$env:TEMP\PatchAuto_$RunCycle"


# ==============================================================================
# SHARED HELPER FUNCTIONS
# ==============================================================================

function Write-ErrorLog ($Message) {
    $LogDir = Split-Path $global:ErrorLog -Parent
    if (!(Test-Path $LogDir)) { New-Item $LogDir -ItemType Directory -Force | Out-Null }
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $global:ErrorLog -Value "[$Timestamp] $Message"
    $global:LastError = $Message
}

# -- TEST-FILELOCK -------------------------------------------------------------
# Returns $true if the file is currently open/locked by another process (e.g.
# Excel). Called before any dashboard save to prevent write collisions.
function Test-FileLock ($FilePath) {
    if (!(Test-Path $FilePath)) { return $false }
    try {
        $stream = [System.IO.File]::Open(
            $FilePath,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::ReadWrite,
            [System.IO.FileShare]::None
        )
        $stream.Close()
        $stream.Dispose()
        return $false
    } catch {
        return $true
    }
}

function Maintain-Backups {
    if (Test-Path $global:BackupPath) {
        $allBackups = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" |
                      Sort-Object LastWriteTime -Descending
        if ($allBackups.Count -gt 5) {
            $allBackups[5..($allBackups.Count - 1)] | Remove-Item -Force -ErrorAction SilentlyContinue
        }
    }
}

function Set-ConfigVariable ($VarName, $NewValue) {
    if (Test-Path $ConfigPath) {
        $content = Get-Content $ConfigPath -Raw
        $pattern = "(?m)^(`$global:$VarName\s*=\s*)`".*?`""
        if ($content -match $pattern) {
            $content = $content -replace $pattern, "`$1`"$NewValue`""
            Set-Content -Path $ConfigPath -Value $content
        }
    }
}

function Kill-ExcelPackage ($pkg) {
    if ($null -ne $pkg) {
        try { Close-ExcelPackage $pkg -ErrorAction SilentlyContinue } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# -- SET-WORKSHEETORDER -------------------------------------------------------
# Enforces correct tab order on every save regardless of which option was run.
# Desired: Dashboard -> Download Dataset from Tableau -> Weekly Report -> Summary
# Any other sheets (pivot chart sheets etc.) are pushed to the end naturally.
# Uses explicit $pkg.Save() before Dispose to guarantee the order is persisted.
function Set-WorksheetOrder ($FilePath) {
    if (!(Test-Path $FilePath)) { return }
    $desired = @("Summary","Weekly Report","Download Dataset from Tableau","Dashboard")
    Start-Sleep -Milliseconds 250
    $p = $null
    try {
        $p = Open-ExcelPackage $FilePath
        # Apply in reverse so each MoveToStart shifts it to position 1.
        # Final result: Dashboard=1, Download Dataset=2, Weekly Report=3, Summary=4
        foreach ($name in $desired) {
            $ws = $p.Workbook.Worksheets[$name]
            if ($null -ne $ws) { $p.Workbook.Worksheets.MoveToStart($name) }
        }
        $p.Save()
    } catch { } finally {
        if ($null -ne $p) { try { $p.Dispose() } catch {} }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Get-WindowsTimeZone ($tzInput) {
    $tzMap = @{
        'IST'='India Standard Time';    'EST'='Eastern Standard Time';
        'EDT'='Eastern Standard Time';  'PST'='Pacific Standard Time';
        'PDT'='Pacific Standard Time';  'CST'='Central Standard Time';
        'CDT'='Central Standard Time';  'MST'='Mountain Standard Time';
        'MDT'='Mountain Standard Time'; 'GMT'='GMT Standard Time';
        'BST'='GMT Standard Time';      'UTC'='UTC';
        'CET'='Central Europe Standard Time'; 'CEST'='Central Europe Standard Time';
        'GST'='Arabian Standard Time';  'SGT'='Singapore Standard Time';
        'AEST'='AUS Eastern Standard Time'; 'JST'='Tokyo Standard Time';
        'CST_CHINA'='China Standard Time'
    }
    $cleanInput = $tzInput.Trim()
    if ($tzMap.ContainsKey($cleanInput.ToUpper())) {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzMap[$cleanInput.ToUpper()])
    } else {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($cleanInput)
    }
}

function Get-TZAbbrev ($tzId) {
    $abbrevMap = @{
        'India Standard Time'='IST';          'Eastern Standard Time'='EST';
        'Pacific Standard Time'='PST';        'Central Standard Time'='CST';
        'Mountain Standard Time'='MST';       'GMT Standard Time'='GMT';
        'UTC'='UTC';                          'Central Europe Standard Time'='CET';
        'Arabian Standard Time'='GST';        'Singapore Standard Time'='SGT';
        'AUS Eastern Standard Time'='AEST';   'Tokyo Standard Time'='JST';
        'China Standard Time'='CST'
    }
    if ($abbrevMap.ContainsKey($tzId)) { return $abbrevMap[$tzId] }
    return $tzId
}

function Get-TimeWindowString ([int]$startHour, [int]$duration, $tzAbbrev) {
    $endHour  = ($startHour + $duration) % 24
    $startStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $startHour -Minute 0 -Second 0).ToString("hh:mm tt")
    $endStr   = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $endHour   -Minute 0 -Second 0).ToString("hh:mm tt")
    return "$startStr - $endStr $tzAbbrev"
}

# -- TEST-TSOUTPUTVALID --------------------------------------------------------
# Reads actual terminal text from the remote TS script and confirms all key
# steps completed. An extra check (onlyAttempted) catches sessions that opened
# but silently stopped before any maintenance ran.
function Test-TSOutputValid ($OutputText) {
    $result          = @{ Passed = $false; Reason = "" }
    $softDistDeleted = $OutputText -match "SoftwareDistribution folder deleted successfully"
    $wuServiceOk     = $OutputText -match "Windows Update service set to"
    $sessionClosed   = $OutputText -match "Remote session closed"
    $connFailed      = $OutputText -match "Failed to connect" -or $OutputText -match "WinRM cannot"
    $onlyAttempted   = ($OutputText -match "Attempting to create remote session") -and -not $sessionClosed

    if     ($connFailed)              { $result.Reason = "Remote session failed - WinRM/connectivity error" }
    elseif ($onlyAttempted)           { $result.Reason = "Session opened but maintenance steps did not complete" }
    elseif (-not $softDistDeleted)    { $result.Reason = "SoftwareDistribution folder was NOT deleted" }
    elseif (-not $wuServiceOk)        { $result.Reason = "Windows Update service was not re-enabled correctly" }
    elseif (-not $sessionClosed)      { $result.Reason = "Script did not reach a clean completion" }
    else   { $result.Passed = $true;   $result.Reason = "All key steps verified in output" }
    return $result
}

# -- TEST-PENDINGREBOOT --------------------------------------------------------
# Checks three registry locations, the SCCM WMI SDK, and system uptime.
# High uptime (>30 days) is flagged as a reboot recommendation even when no
# registry flag is set -- Windows Update frequently stops surfacing new patches
# to machines that have not rebooted in over 30 days because the servicing
# stack defers evaluation until the pending session is closed by a reboot.
# Returns a hashtable: { Status, UptimeDays, UptimeStr }
function Test-PendingReboot ($ComputerName) {
    $result = @{ Status = "Unknown (WMI Error)"; UptimeDays = -1; UptimeStr = "Unknown" }
    $pending = $false
    try {
        $hkml   = [UInt32]"0x80000002"
        $wmiReg = [WMIClass]"\\$ComputerName\root\default:StdRegProv"

        $cbs = $wmiReg.EnumKey($hkml, "SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\")
        if ($cbs.sNames -contains "RebootPending") { $pending = $true }

        $wuau = $wmiReg.EnumKey($hkml, "SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\")
        if ($wuau.sNames -contains "RebootRequired") { $pending = $true }

        try {
            $ccm = Invoke-WmiMethod -Namespace "ROOT\ccm\ClientSDK" -Class "CCM_ClientUtilities" `
                       -Name "DetermineIfRebootPending" -ComputerName $ComputerName -ErrorAction Stop
            if ($ccm.IsHardRebootPending -or $ccm.RebootPending) { $pending = $true }
        } catch {}

        # Check uptime -- high uptime is a strong indicator that patches are
        # not flowing even when no registry reboot flag is explicitly set.
        try {
            $os = Get-CimInstance Win32_OperatingSystem -ComputerName $ComputerName -ErrorAction Stop
            $span = (Get-Date) - $os.LastBootUpTime
            $result.UptimeDays = $span.Days
            $result.UptimeStr  = "{0} days, {1} hours, {2} minutes" -f $span.Days, $span.Hours, $span.Minutes
        } catch { $result.UptimeDays = -1; $result.UptimeStr = "Could not retrieve uptime" }

    } catch {
        $result.Status = "Unknown (WMI Error)"
        return $result
    }

    if ($pending) {
        $result.Status = "Reboot Pending"
    } elseif ($result.UptimeDays -ge 30) {
        $result.Status = "Reboot Recommended - High Uptime"
    } else {
        $result.Status = "Reboot Not Pending"
    }
    return $result
}

# -- FIND-CONTROLMAPPING -------------------------------------------------------
# 3-Tier matching engine for incident descriptions:
#   T1 - Exact string match
#   T2 - Fuzzy match (lowercase, strip punctuation, collapse spaces)
#   T3 - Keyword scoring (threshold >= 2 to prevent weak single-token hits)
function Find-ControlMapping {
    param([string]$DescriptionText, [array]$ControlMap)
    if ([string]::IsNullOrWhiteSpace($DescriptionText) -or -not $ControlMap) { return $null }

    $t1 = $ControlMap | Where-Object { $_."Control Description" -eq $DescriptionText }
    if ($t1) { return $t1 }

    function Normalize-Str ([string]$s) { return ($s.ToLower() -replace '[^\w\s]', ' ' -replace '\s+', ' ').Trim() }
    $normDesc = Normalize-Str $DescriptionText
    $t2 = $ControlMap | Where-Object { (Normalize-Str $_."Control Description") -eq $normDesc }
    if ($t2) { return $t2 }

    $d      = $DescriptionText.ToLower()
    $scores = @{}
    foreach ($ctrl in $ControlMap) {
        $cLow  = [string]$ctrl."Control Description".ToLower()
        $score = 0
        foreach ($tok in @("workstation","server","cis server","plant","non plant","linux","sharepoint","vmware")) {
            if ($d -match [regex]::Escape($tok) -and $cLow -match [regex]::Escape($tok)) { $score++ }
        }
        foreach ($tok in @("java","adobe","chrome","firefox","7-zip","vmware tools","horizon",".net","dotnet","niagara","wordpress","next.js","esxi","vcenter")) {
            if ($d -match [regex]::Escape($tok) -and $cLow -match [regex]::Escape($tok)) { $score += 2 }
        }
        foreach ($tok in @("30 day","60 day","90 day","120 day")) {
            if ($d -match [regex]::Escape($tok) -and $cLow -match [regex]::Escape($tok)) { $score += 2 }
        }
        foreach ($tok in @("overdue","security update","os version","os build","version")) {
            if ($d -match [regex]::Escape($tok) -and $cLow -match [regex]::Escape($tok)) { $score++ }
        }
        if ($score -gt 0) { $scores[[string]$ctrl."Control Name"] = @{ Score = $score; Ctrl = $ctrl } }
    }
    if ($scores.Count -gt 0) {
        $bestKey   = ($scores.GetEnumerator() | Sort-Object { $_.Value.Score } -Descending | Select-Object -First 1).Key
        $bestScore = $scores[$bestKey].Score
        if ($bestScore -ge 2) { return @($scores[$bestKey].Ctrl) }
    }
    return $null
}

# -- BUILD-WORKNOTES -----------------------------------------------------------
# Generates human-readable work notes in bullet format for pasting into the
# incident ticket. Covers all four outcomes: Offline, Skipped, Failed, Success.
function Build-WorkNotes {
    param($Hostname, $TSResult, $ExecStatus, $Ping, $Uptime, $FullOutput)

    $dateStamp = Get-Date -Format "dd MMM yyyy, HH:mm"
    $divider   = "-" * 45
    $header    = "Date: $dateStamp`n$divider`nHostname : $Hostname`n"

    if ($TSResult -eq "Skipped" -and $Ping -eq "Offline") {
        return "$header`n- Pinged the machine before attempting a connection -- system did not respond.`n- Host was offline at the time of this run.`n- No remote session was opened and no changes were made to the system.`n- Action needed: Confirm the device is powered on and reachable on the network, then re-run."
    }

    if ($TSResult -eq "Skipped" -and $Ping -ne "Offline") {
        $priorCycle = ""
        if ($ExecStatus -match "previous run \(([^)]+)\)") { $priorCycle = " ($($Matches[1]))" }
        return "$header`n- This machine was already patched successfully in a previous run$priorCycle.`n- Skipped this time to avoid running the maintenance sequence twice on the same machine.`n- No changes were made during this run."
    }

    if ($TSResult -eq "Failed") {
        $reason = if ($ExecStatus -match "WinRM|connectivity") {
            "- Machine responded to ping but the remote connection via WinRM failed.`n- Likely a firewall block or WinRM not configured on the target machine."
        } elseif ($ExecStatus -match "SoftwareDistribution") {
            "- Connected to the machine successfully.`n- The SoftwareDistribution folder could not be deleted -- files were locked by the OS during the attempt."
        } elseif ($ExecStatus -match "Windows Update service") {
            "- Connected and deleted the SoftwareDistribution folder successfully.`n- The Windows Update service could not be re-enabled -- may require manual intervention."
        } elseif ($ExecStatus -match "steps did not complete") {
            "- Remote session was opened but the maintenance steps did not run through to completion."
        } else {
            "- Maintenance failed with the following detail: $ExecStatus"
        }
        return "$header`n$reason`n- No confirmed changes were made on the machine.`n- Will need to be re-attempted once the above issue is resolved."
    }

    # Success path -- build detailed notes from actual output
    $gpDetail = if ($FullOutput -match "Deleted file:") {
        "- Found and removed stale policy files older than 14 days from the GroupPolicy\Machine folder."
    } elseif ($FullOutput -match "No files older than 14 days") {
        "- Checked GroupPolicy\Machine folder -- no stale files found, nothing needed to be removed."
    } else {
        "- GroupPolicy\Machine folder was checked for files older than 14 days."
    }

    $retryMatches = @([regex]::Matches($FullOutput, "Attempt #(\d+) to stop"))
    $retryCount   = if ($retryMatches.Count -gt 0) { [int]$retryMatches[$retryMatches.Count - 1].Groups[1].Value } else { 1 }
    $sdDetail     = if ($retryCount -gt 1) {
        "- Deleted the SoftwareDistribution folder -- required $retryCount attempts as files were briefly held by the OS."
    } else {
        "- Deleted the C:\Windows\SoftwareDistribution folder cleanly on the first attempt."
    }

    $uptimeLine = if ($Uptime -and $Uptime -ne "Unavailable") { $Uptime } else {
        $m = [regex]::Match($FullOutput, "System uptime:\s*(.+)")
        if ($m.Success) { $m.Groups[1].Value.Trim() } else { "Not available" }
    }

    return "$header`n$gpDetail`n- Triggered both SCCM evaluation cycles -- Software Update Scan Cycle and Deployment Evaluation Cycle.`n- Stopped and disabled the Windows Update service (wuauserv).`n$sdDetail`n- Re-enabled the Windows Update service with startup type set back to Automatic and restarted it.`n- Remote session disconnected cleanly after all steps completed.`n- System uptime at time of run: $uptimeLine"
}

# -- ARCHIVE-MONTHLYDASHBOARD --------------------------------------------------
# Called once at startup. Reads the most recent Run Cycle from the dashboard.
# If that date belongs to a previous calendar month, the current dashboard file
# is moved to the Archive folder as Master_Dashboard_MMMyyyy.xlsx and a fresh
# blank dashboard with headers only is created for the new month.
function Archive-MonthlyDashboard {
    if (!(Test-Path $global:MasterDashboard)) { return }

    try {
        $dashData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
        if (!$dashData -or @($dashData).Count -eq 0) { return }

        $latestCycle = $dashData |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        if (!$latestCycle -or $latestCycle -notmatch "^(\d{8})") { return }

        $cycleDate = [datetime]::ParseExact($Matches[1], "yyyyMMdd", $null)
        $now       = Get-Date

        # Only archive if data is genuinely from a previous calendar month
        if ($cycleDate.Year -lt $now.Year -or
           ($cycleDate.Year -eq $now.Year -and $cycleDate.Month -lt $now.Month)) {

            $monthName   = $cycleDate.ToString("MMMyyyy")    # e.g. Nov2025
            $archiveName = "Master_Dashboard_$monthName.xlsx"

            if (!(Test-Path $global:ArchivePath)) { New-Item $global:ArchivePath -ItemType Directory -Force | Out-Null }

            $archiveFile = Join-Path $global:ArchivePath $archiveName
            Move-Item $global:MasterDashboard $archiveFile -Force
            Write-Host "  [Archive] Previous month archived as: $archiveName" -ForegroundColor Cyan

            # Create a fresh blank dashboard -- headers only, no data rows
            $OrderedCols = @("Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd",
                             "Ping Status","TS Result","Reboot Status","Execution Status",
                             "Terminal Output","Control Status Summary","TS Summary","Uptime",
                             "Timestamp","Remarks")

            $blankRow = New-Object PSCustomObject
            foreach ($col in $OrderedCols) { $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value "" }
            @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow

            # Delete the dummy data row -- leave only the header row
            $pkg = $null
            try {
                $pkg = Open-ExcelPackage $global:MasterDashboard
                $ws  = $pkg.Workbook.Worksheets["Dashboard"]
                if ($ws -and $ws.Dimension -and $ws.Dimension.End.Row -gt 1) {
                    $ws.DeleteRow(2, $ws.Dimension.End.Row - 1)
                }
                $pkg.Save()
            } catch { } finally {
                if ($pkg) { $pkg.Dispose() }
                [System.GC]::Collect()
                [System.GC]::WaitForPendingFinalizers()
            }

            Write-Host "  [Archive] Fresh dashboard created and ready for $($now.ToString('MMMM yyyy'))." -ForegroundColor Green
            Start-Sleep -Milliseconds 600
        }

    } catch {
        # Do not block startup -- just log the issue
        Write-ErrorLog "Monthly archive check failed: $($_.Exception.Message)"
    }
}


# ==============================================================================
# STARTUP ACTIONS
# ==============================================================================

$global:ControlMap = @()
if (Test-Path $global:ControlMapping) {
    $global:ControlMap = Import-Excel $global:ControlMapping
}

# -- AUTO-CREATE MASTER DASHBOARD ON FIRST RUN ---------------------------------
# If no dashboard file exists, create a blank one with headers only so that
# Stage 1 can write the Download Dataset tab into a properly structured file,
# and the Dashboard worksheet already exists ready for Stage 5 to populate.
if (!(Test-Path $global:MasterDashboard)) {
    Write-Host "  [i] No Master Dashboard found -- creating blank file for first run..." -ForegroundColor Cyan
    $firstRunCols = @("Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd",
                      "Ping Status","TS Result","Reboot Status","Execution Status",
                      "Terminal Output","Control Status Summary","TS Summary","Uptime",
                      "Timestamp","Remarks")
    $blankRow = New-Object PSCustomObject
    foreach ($col in $firstRunCols) { $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value "" }
    @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow
    $initPkg = $null
    try {
        $initPkg = Open-ExcelPackage $global:MasterDashboard
        $initWs  = $initPkg.Workbook.Worksheets["Dashboard"]
        if ($initWs -and $initWs.Dimension -and $initWs.Dimension.End.Row -gt 1) {
            $initWs.DeleteRow(2, $initWs.Dimension.End.Row - 1)
        }
        $initPkg.Save()
    } catch { } finally {
        if ($initPkg) { $initPkg.Dispose() }
        [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    }
    Write-Host "  [i] Blank Master Dashboard created: $global:MasterDashboard" -ForegroundColor Green
    Start-Sleep -Milliseconds 400
}

Archive-MonthlyDashboard


# ==============================================================================
# MAIN MENU LOOP
# ==============================================================================
while ($true) {

    Clear-Host

    # Re-read TZ on every menu redraw so changes always show current value
    $tzObj    = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = Get-TZAbbrev $tzObj.Id

    Write-Host "=== Windows Patch Remediation Tool ===" -ForegroundColor Cyan
    Write-Host ""

    if ($global:LastError) {
        Write-Host "  [!] LAST ERROR:" -ForegroundColor Red
        Write-Host "      $global:LastError" -ForegroundColor Red
        Write-Host ""
    }

    Write-Host "  1 - Extract Hostnames          " -NoNewline; Write-Host "(Parse incidents and map CSEC controls)"                 -ForegroundColor DarkGray
    Write-Host "  2 - Ping Hosts                 " -NoNewline; Write-Host "(Check which systems are currently online)"              -ForegroundColor DarkGray
    Write-Host "  3 - Full Run                   " -NoNewline; Write-Host "(Recommended: Extract, Ping, TS, Rename & Refresh, Save)"-ForegroundColor DarkGray
    Write-Host "  4 - TS Execution (Batch)       " -NoNewline; Write-Host "(Run patching script on all online hosts)"               -ForegroundColor DarkGray
    Write-Host "  5 - TS Execution (Single Host) " -NoNewline; Write-Host "(Enter hostname, run TS, update dashboard)"              -ForegroundColor DarkGray
    Write-Host "  6 - Auto-Rename & Refresh      " -NoNewline; Write-Host "(Rename extracts, verify controls, update dashboard)"    -ForegroundColor DarkGray
    Write-Host "  7 - Weekly Report              " -NoNewline; Write-Host "(Generate summary stats -- newest row on top)"           -ForegroundColor DarkGray
    Write-Host "  8 - Restore Last Backup        " -NoNewline; Write-Host "(Overwrite dashboard with most recent backup)"           -ForegroundColor DarkGray
    Write-Host "  9 - Patch Automation Helper    " -NoNewline; Write-Host "(Inventory and Log Scanner Tools)"                       -ForegroundColor DarkGray
    Write-Host "  0 - Exit"
    Write-Host ""

    $choice = Read-Host "Select option"

    if ($choice -notin @("1","2","3","4","5","6","7","8","9","0")) {
        Write-Host "`n  '$choice' is not a valid option." -ForegroundColor Yellow
        Write-Host "  Press Enter to continue..." -ForegroundColor DarkGray
        Read-Host | Out-Null
        continue
    }

    if ($choice -eq "0") {
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break
    }

    $RanSomething = $false


    # ==========================================================================
    # STAGE 1 -- EXTRACT HOSTNAMES
    # ==========================================================================
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames from incident export..." -ForegroundColor Cyan

        if (!(Test-Path $global:IncidentExport)) {
            Write-Host ""
            Write-Host "  [!] Incident export file not found." -ForegroundColor Red
            Write-Host "  Expected : $global:IncidentExport" -ForegroundColor Yellow
            Write-Host ""
            Write-Host "  What to do:" -ForegroundColor White
            Write-Host "    1. Open ServiceNow and export your incident list as an Excel file." -ForegroundColor DarkGray
            Write-Host "    2. Rename the file to  Incident.xlsx" -ForegroundColor DarkGray
            Write-Host "    3. Place it in the Input folder shown above." -ForegroundColor DarkGray
            Write-Host "    4. The file must have a Number column and a Description column." -ForegroundColor DarkGray
            Write-Host "    5. Re-run this option once the file is in place." -ForegroundColor DarkGray
            Write-Host ""
            Write-Host "  Press Enter to return to the menu..." -ForegroundColor DarkGray
            Read-Host | Out-Null
        } else {
            $rows   = Import-Excel $global:IncidentExport
            $output = @()

            foreach ($r in $rows) {
                if (!$r.Number) { continue }

                $hostname = $null
                if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") { $hostname = $Matches[1].ToUpper() }

                $desc = $null
                if ($r.Description -match "Description[:\s]+(.+)") { $desc = $Matches[1].Trim() }

                $mappedControls = $null; $mapTier = ""
                if ($desc -and $global:ControlMap) {
                    $mappedControls = $global:ControlMap | Where-Object { $_."Control Description" -eq $desc }
                    if ($mappedControls) { $mapTier = "T1-Exact" }

                    if (-not $mappedControls) {
                        function _Norm ([string]$s) { ($s.ToLower() -replace '[^\w\s]',' ' -replace '\s+',' ').Trim() }
                        $normDesc = _Norm $desc
                        $mappedControls = $global:ControlMap | Where-Object { (_Norm $_."Control Description") -eq $normDesc }
                        if ($mappedControls) { $mapTier = "T2-Fuzzy" }
                    }

                    if (-not $mappedControls) {
                        $mappedControls = Find-ControlMapping -DescriptionText $desc -ControlMap $global:ControlMap
                        if ($mappedControls) { $mapTier = "T3-Keyword" }
                    }
                }

                if ($mappedControls) {
                    if ($mapTier -ne "T1-Exact") { Write-Host "    [~] $hostname mapped via $mapTier" -ForegroundColor Yellow }
                    foreach ($m in $mappedControls) {
                        $output += [PSCustomObject]@{
                            Incident    = $r.Number
                            Hostname    = $hostname
                            Description = "$($m.'Control Description') ($($m.'Control Name'))"
                            ControlName = $m."Control Name"
                        }
                    }
                } elseif ($hostname) {
                    Write-Host "    [!] $hostname -- no control mapping found for: $desc" -ForegroundColor Red
                    $output += [PSCustomObject]@{ Incident = $r.Number; Hostname = $hostname; Description = $desc; ControlName = $null }
                }
            }

            if (@($output).Count -eq 0) {
                Write-Host "  No hostnames were extracted." -ForegroundColor Yellow
            } else {
                $output | Sort-Object Hostname -Unique | Export-Excel $global:HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
                Write-Host "  Extracted $(@($output).Count) records. Saved to Hostnames.xlsx" -ForegroundColor Green

                $uniqueControls = @($output | Where-Object { $_.ControlName } | Select-Object -ExpandProperty ControlName -Unique | Sort-Object)
                if ($uniqueControls.Count -gt 0 -and (Test-Path $global:MasterDashboard)) {
                    try {
                        $uniqueControls | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                            Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow
                        Write-Host "  Download Dataset from Tableau tab updated: $($uniqueControls.Count) control code(s)" -ForegroundColor DarkGray
                    } catch { Write-Host "  [i] Could not update Download Dataset tab: $_" -ForegroundColor DarkGray }
                }
            }
            Write-Host "  [OK] Stage 1 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }



    # ==========================================================================
    # STAGE 2 -- PING HOSTS
    # ==========================================================================
    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Pinging extracted hosts to check connectivity..." -ForegroundColor Cyan

        if (!(Test-Path $global:HostnameFile)) {
            Write-Host "  [!] Hostnames file not found." -ForegroundColor Red
            Write-Host "  Expected : $global:HostnameFile" -ForegroundColor Yellow
            Write-Host "  Action   : Run Option 1 (Extract Hostnames) first to generate this file." -ForegroundColor Yellow
            Write-Host "  Note     : If you already ran Option 1, check that the Incident export" -ForegroundColor DarkGray
            Write-Host "             contained valid hostnames in the Description field." -ForegroundColor DarkGray
        } else {
            $hosts       = Import-Excel $global:HostnameFile
            $pingResults = @()

            foreach ($h in $hosts) {
                Write-Host -NoNewline "  Pinging $($h.Hostname)... "
                $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
                if ($alive) { Write-Host "[Online]"  -ForegroundColor Green;    $PingStatus = "Online"  }
                else        { Write-Host "[Offline]" -ForegroundColor DarkGray; $PingStatus = "Offline" }
                $pingResults += [PSCustomObject]@{
                    Incident    = $h.Incident
                    Hostname    = $h.Hostname
                    ControlName = $h.ControlName
                    PingStatus  = $PingStatus
                }
            }

            $pingResults | Export-Excel $global:PingFile -WorksheetName PingResults -AutoSize -ClearSheet
            $online  = @($pingResults | Where-Object { $_.PingStatus -eq "Online"  }).Count
            $offline = @($pingResults | Where-Object { $_.PingStatus -eq "Offline" }).Count
            Write-Host "  Done. Online: $online  Offline: $offline" -ForegroundColor Green
            Write-Host "  [OK] Stage 2 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # LOAD MASTER DASHBOARD (shared by Stages 3-7)
    # ==========================================================================
    if ($choice -in @("3","4","5","6","7")) {
        $OrderedColumns = @("Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd",
                            "Ping Status","TS Result","Reboot Status","Execution Status",
                            "Terminal Output","Control Status Summary","TS Summary","Uptime",
                            "Timestamp","Remarks")
        $master = @()

        if (Test-Path $global:MasterDashboard) {
            try {
                # Import-Excel can return null (empty sheet), a single PSObject
                # (one data row), or an array (multiple rows). Wrapping in @() and
                # piping through Select-Object then filtering empty Run Cycle rows
                # guarantees $master is always a true [Object[]] array, which is
                # required for $master += newRow to work without op_Addition errors.
                # Load all existing dashboard rows into $master.
                # IMPORTANT: Do NOT use ErrorAction Stop here -- an unexpected
                # empty sheet or missing column must never silently wipe $master.
                # We also avoid Select-Object $OrderedColumns on load because it
                # strips any column not in the list, discarding data from rows
                # saved by older versions. Instead load all columns and let
                # Stage 5 normalise on save.
                $loaded = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                $master = @(
                    @($loaded) | Where-Object {
                        $null -ne $_ -and
                        $null -ne $_."Run Cycle" -and
                        [string]$_."Run Cycle" -ne ""
                    }
                )
                # Ensure columns added in v3.7 exist on every loaded row
                foreach ($mRow in $master) {
                    foreach ($col in @("Ctrl Stts Cd","Control Status Summary","Reboot Status","Remarks")) {
                        if ($null -eq $mRow.PSObject.Properties[$col]) {
                            try { $mRow | Add-Member -MemberType NoteProperty -Name $col -Value "" -Force } catch {}
                        }
                    }
                }
            } catch {
                $master = @()
            }
        } elseif ($choice -in @("5","6","7")) {
            Write-Host "  Master Dashboard not found. Run a Full Run first." -ForegroundColor Red
            Write-Host "`n  Press Enter to return to the menu..." -ForegroundColor DarkGray
            Read-Host | Out-Null
            continue
        }
    }


    # ==========================================================================
    # STAGE 3 -- TS EXECUTION (BATCH AND SINGLE HOST)
    # ==========================================================================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan

        $targets = @()

        if ($choice -eq "5") {
            # Single Host -- only ask for hostname, look up everything else automatically
            $SingleHost = (Read-Host "  Enter Target Hostname").Trim().ToUpper()
            if ([string]::IsNullOrWhiteSpace($SingleHost)) {
                Write-Host "  Hostname cannot be empty. Aborting." -ForegroundColor Yellow
                $RanSomething = $false
                continue
            }

            # Auto-fill Incident and Control Name from existing master data if available
            $existingRecord = $master | Where-Object { $_.Hostname -eq $SingleHost } | Select-Object -Last 1
            $SingleInc      = if ($existingRecord -and $existingRecord.Incident)       { $existingRecord.Incident }       else { "" }
            $SingleCtrl     = if ($existingRecord -and $existingRecord."Control Name") { $existingRecord."Control Name" } else { "" }

            Write-Host -NoNewline "  Pinging $SingleHost... "
            $alive = Test-Connection $SingleHost -Count 1 -Quiet -ErrorAction SilentlyContinue
            if ($alive) { Write-Host "[Online]"  -ForegroundColor Green;    $PingStat = "Online"  }
            else        { Write-Host "[Offline]" -ForegroundColor DarkGray; $PingStat = "Offline" }

            $targets = @([PSCustomObject]@{ Hostname = $SingleHost; Incident = $SingleInc; ControlName = $SingleCtrl; PingStatus = $PingStat })

        } else {
            if (!(Test-Path $global:PingFile)) {
                Write-Host "  Ping results not found. Run Ping Hosts first." -ForegroundColor Yellow
            } else {
                $targets = Import-Excel $global:PingFile
            }
        }

        if (@($targets).Count -gt 0) {
            if (!(Test-Path $global:TSScript)) {
                Write-Host "  TS Script not found: $global:TSScript" -ForegroundColor Red
            } else {
                New-Item $TempPath -ItemType Directory -Force | Out-Null

                foreach ($t in $targets) {
                    $Hostname    = $t.Hostname
                    $Incident    = $t.Incident
                    $Ping        = $t.PingStatus
                    $ControlName = $t.ControlName

                    if ($choice -ne "5") {
                        if ($Ping -eq "Online") { Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green }
                        else                    { Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray }
                    }

                    # Initialise all output variables -- ensures Build-WorkNotes never
                    # receives undefined variables even on Skipped/Offline paths
                    $TSResult = ""; $ExecStatus = ""; $TerminalOutput = ""
                    $Uptime   = "Unavailable"; $Reboot = ""; $FullOutput = ""

                    $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                    if ($prevSuccess -and $choice -eq "5") {
                        Write-Host "    [i] Already patched successfully in cycle $($prevSuccess.'Run Cycle')." -ForegroundColor Yellow
                        $force = Read-Host "    Force execution anyway? (Y/N)"
                        if ($force -match "^[Yy]") { $prevSuccess = $null }
                    }

                    if ($prevSuccess) {
                        $TSResult      = "Skipped"
                        $ExecStatus    = "Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                        $TerminalOutput = "TS previously completed successfully."
                        $Reboot        = $prevSuccess."Reboot Status"

                    } elseif ($Ping -eq "Offline") {
                        $TSResult      = "Skipped"
                        $ExecStatus    = "Execution skipped - system offline"
                        $TerminalOutput = "System offline."
                        $Reboot        = "Unknown"

                    } else {
                        # -- REBOOT STATUS CHECK --------------------------------------------------
                        # Checks three locations before running the TS script:
                        #   1. Component Based Servicing registry key (Windows Update / patch installs)
                        #   2. WindowsUpdate Auto Update registry key (WU-triggered reboots)
                        #   3. SCCM WMI SDK (CCM_ClientUtilities - SCCM-triggered reboots)
                        # Why it matters: Running the SoftwareDistribution wipe on a machine that
                        # is already holding a pending reboot can cause the patch cycle to stall
                        # or the machine to reboot mid-maintenance. This is logged to the dashboard
                        # so you know which machines need a reboot before they will go GREEN.
                        Write-Host "    Checking reboot status... " -NoNewline
                        $rebootResult = Test-PendingReboot $Hostname
                        $Reboot = $rebootResult.Status
                        if ($Reboot -eq "Reboot Pending") {
                            Write-Host $Reboot -ForegroundColor Yellow
                            Write-Host "    [!] Registry flags indicate a reboot is pending." -ForegroundColor Yellow
                            Write-Host "        The machine should be rebooted before patching for best results." -ForegroundColor Yellow
                        } elseif ($Reboot -eq "Reboot Recommended - High Uptime") {
                            Write-Host $Reboot -ForegroundColor Yellow
                            Write-Host "    [!] Uptime is $($rebootResult.UptimeDays) days -- Windows Update may not surface new" -ForegroundColor Yellow
                            Write-Host "        patches on machines that have not rebooted in over 30 days." -ForegroundColor Yellow
                            Write-Host "        Recommend rebooting this machine after the maintenance cycle." -ForegroundColor Yellow
                        } else {
                            Write-Host $Reboot -ForegroundColor Green
                        }

                        try {
                            if ($choice -eq "5") {
                                # -- SINGLE HOST: LIVE STREAMING ----------------------------------
                                # Every line the TS script prints appears on the terminal in real
                                # time. Output is simultaneously captured for the dashboard.
                                Write-Host ""
                                Write-Host "    ---- TS Script Output: $Hostname ----" -ForegroundColor DarkCyan
                                $outputLines = [System.Collections.Generic.List[string]]::new()

                                & powershell.exe -ExecutionPolicy Bypass -File $global:TSScript $Hostname 2>&1 |
                                    ForEach-Object {
                                        $line = [string]$_
                                        Write-Host "    $line"
                                        $outputLines.Add($line)
                                    }

                                Write-Host "    ---- End of TS Script Output ----" -ForegroundColor DarkCyan
                                Write-Host ""

                                $FullOutput = $outputLines -join "`n"
                                if (!$FullOutput) { $FullOutput = "" }

                            } else {
                                # -- BATCH: SILENT BACKGROUND EXECUTION ---------------------------
                                # Runs hidden so all hosts process without flooding the terminal.
                                # Output is captured to temp files and read back after completion.
                                $stdout = "$TempPath\$Hostname.out.txt"
                                $stderr = "$TempPath\$Hostname.err.txt"

                                Start-Process powershell.exe -WindowStyle Hidden `
                                    -ArgumentList @("-ExecutionPolicy","Bypass","-File",$global:TSScript,$Hostname) `
                                    -Wait -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                                $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" +
                                              (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                                if (!$FullOutput) { $FullOutput = "" }
                                Remove-Item $stdout, $stderr -ErrorAction SilentlyContinue
                            }

                            $verification = Test-TSOutputValid $FullOutput
                            if ($verification.Passed) {
                                $TSResult   = "Success"
                                $ExecStatus = "Update pipeline maintenance cycle completed -- SoftwareDistribution cleared, SCCM cycles triggered, Windows Update service restored."
                                if ($choice -eq "5") {
                                    Write-Host "    [OK] Maintenance cycle complete on $Hostname." -ForegroundColor Green
                                    Write-Host "         SoftwareDistribution cleared, SCCM cycles triggered, WU service restored." -ForegroundColor Green
                                } else {
                                    Write-Host "    [OK] $Hostname -- Maintenance cycle complete." -ForegroundColor Green
                                }
                            } else {
                                $TSResult   = "Failed"
                                $ExecStatus = "Maintenance cycle incomplete: $($verification.Reason)"
                                Write-Host "    [!!] $Hostname -- Maintenance cycle did not complete." -ForegroundColor Red
                                Write-Host "         Reason: $($verification.Reason)" -ForegroundColor Yellow
                                Write-Host "         Review Terminal Output in dashboard for full details." -ForegroundColor DarkGray
                            }

                            $TerminalOutput = ($FullOutput -split '
?
' | Where-Object { $_ -match '\S' }) -join "`n"
                            if (-not $TerminalOutput) { $TerminalOutput = "Execution finished with no output." }

                            try {
                                $os   = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                                $span = (Get-Date) - $os.LastBootUpTime
                                $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days, $span.Hours, $span.Minutes
                            } catch { $Uptime = "Unavailable" }

                        } catch {
                            $TSResult       = "Failed"
                            $ExecStatus     = "Execution error: $($_.Exception.Message)"
                            $TerminalOutput = $_.Exception.Message
                        }
                    }

                    $TSSummary = Build-WorkNotes -Hostname $Hostname -TSResult $TSResult -ExecStatus $ExecStatus -Ping $Ping -Uptime $Uptime -FullOutput $FullOutput

                    $master += [PSCustomObject]@{
                        "Run Cycle"              = $RunCycle
                        "Incident"               = $Incident
                        "Hostname"               = $Hostname
                        "Control Name"           = $ControlName
                        "Ctrl Stts Cd"           = ""
                        "Ping Status"            = $Ping
                        "TS Result"              = $TSResult
                        "Reboot Status"          = $Reboot
                        "Execution Status"       = $ExecStatus
                        "Terminal Output"        = $TerminalOutput
                        "Control Status Summary" = ""
                        "TS Summary"             = $TSSummary
                        "Uptime"                 = $Uptime
                        "Timestamp"              = Get-Date
                        "Remarks"                = ""
                    }
                }

                # Single Host: save immediately after execution
                if ($choice -eq "5") {
                    Write-Host "  Saving Master Dashboard..." -ForegroundColor DarkGray
                    while (Test-FileLock $global:MasterDashboard) {
                        Read-Host "  [!] Dashboard is open in Excel. Close it and press Enter to retry."
                    }
                    if (Test-Path $global:MasterDashboard) {
                        Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
                        Maintain-Backups
                    }
                    $master | Sort-Object "Run Cycle" -Descending |
                        Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow
                    $pkg = $null
                    try {
                        $pkg = Open-ExcelPackage $global:MasterDashboard
                        $ws  = $pkg.Workbook.Worksheets["Dashboard"]
                        if ($ws) { $ws.Cells.AutoFitColumns(12,50) }
                        $pkg.Save()
                    } catch { } finally { Kill-ExcelPackage $pkg }

                    # Keep Download Dataset tab in sync and enforce sheet order
                    $ctrlsSH = @($master | Where-Object { $_."Control Name" } |
                        Select-Object -ExpandProperty "Control Name" -Unique | Sort-Object)
                    if ($ctrlsSH.Count -gt 0) {
                        try {
                            $ctrlsSH | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                                Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow
                        } catch {}
                    }
                    Set-WorksheetOrder $global:MasterDashboard
                }

                Write-Host "  [OK] Stage 3 complete." -ForegroundColor Green
                $RanSomething = $true
            }
        }
    }


    # ==========================================================================
    # STAGE 4 -- AUTO-RENAME & CONTROL STATUS REFRESH
    # ==========================================================================
    if ($choice -in @("3","6")) {
        Write-Host "`n[STAGE 4] Auto-Renaming Extracts and Refreshing Control Status..." -ForegroundColor Cyan

        # -- PHASE A: RENAME RAW EXTRACTS --------------------------------------
        Write-Host "  Scanning raw extracts for CSEC control names..." -ForegroundColor DarkGray
        if (!(Test-Path $global:ControlDataPath)) { New-Item $global:ControlDataPath -ItemType Directory -Force | Out-Null }

        if (Test-Path $global:RawExtractsPath) {
            $rawFiles = Get-ChildItem -Path $global:RawExtractsPath -Filter "*.xlsx" |
                        Where-Object { $_.Name -notmatch "^\~" }

            foreach ($file in $rawFiles) {
                try {
                    $peekData = Import-Excel $file.FullName -EndRow 20 -NoHeader -ErrorAction Stop
                    $foundControlName = $null

                    foreach ($row in $peekData) {
                        foreach ($prop in $row.PSObject.Properties) {
                            $val   = [string]$prop.Value
                            $match = [regex]::Match($val, "(?i)CSEC[\.\-][A-Z0-9\.\-]+")
                            if ($match.Success) {
                                $foundControlName = ($match.Value.TrimEnd('.-')) -replace '[\\\/\:\*\?\"<>\|]', ''
                                break
                            }
                        }
                        if ($foundControlName) { break }
                    }

                    if ($foundControlName) {
                        Move-Item -Path $file.FullName -Destination (Join-Path $global:ControlDataPath "$foundControlName.xlsx") -Force
                        Write-Host "    [+] $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green
                    }
                } catch {
                    Write-ErrorLog "Rename failed for $($file.Name): $($_.Exception.Message)"
                    Write-Host "    [!] Could not process $($file.Name). Moved to Failed folder." -ForegroundColor Red
                    $failedDir = Join-Path $global:RawExtractsPath "Failed"
                    if (!(Test-Path $failedDir)) { New-Item $failedDir -ItemType Directory -Force | Out-Null }
                    try { Move-Item -Path $file.FullName -Destination "$failedDir\$($file.Name)" -Force } catch {}
                }
            }
        } else {
            Write-Host "  [i] Raw extracts folder not found: $global:RawExtractsPath" -ForegroundColor DarkGray
        }

        # -- PHASE B: DOWNLOAD DATASET CHECKLIST -------------------------------
        if (Test-Path $global:MasterDashboard) {
            try {
                $sheet2Data = Import-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ErrorAction SilentlyContinue
                if ($sheet2Data) {
                    $missingFiles = @()
                    foreach ($s2row in $sheet2Data) {
                        $ctrlCode = [string]$s2row."Control Name"
                        if ([string]::IsNullOrWhiteSpace($ctrlCode)) { continue }
                        if (!(Test-Path (Join-Path $global:ControlDataPath "$ctrlCode.xlsx"))) { $missingFiles += $ctrlCode }
                    }
                    if ($missingFiles.Count -gt 0) {
                        Write-Host "`n  [!] Missing ControlMappingData files:" -ForegroundColor Yellow
                        foreach ($mc in $missingFiles) { Write-Host "      [ ] $mc.xlsx" -ForegroundColor Red }
                        Write-Host "`n      Download from Tableau and place in Input\RawExtracts folder." -ForegroundColor DarkGray
                    } else {
                        Write-Host "  [OK] All dataset files present for this run." -ForegroundColor Green
                    }
                }
            } catch {}
        }

        # -- PHASE C: CONTROL STATUS REFRESH -----------------------------------
        # Option 6 (standalone refresh): refresh ALL rows across all run cycles
        #   so every historical host gets an updated Ctrl Stts Cd.
        # Options 3/4 (Full Run / Batch): only refresh the current run cycle
        #   since previous cycles are already correct and re-reading every file
        #   for all history on every run would be slow.
        $RefreshCycle = if ($choice -eq "6") { $null } else { $RunCycle }

        $allCyclesFound = ($master | Where-Object { $_."Run Cycle" } | Select-Object -ExpandProperty "Run Cycle" -Unique).Count -gt 0
        if (-not $allCyclesFound -and $choice -ne "3" -and $choice -ne "4") {
            Write-Host "  No run cycle found to refresh. Run a Full Run first." -ForegroundColor Yellow
        } else {
            $DatasetCache = @{}
            $currentRows  = if ($null -eq $RefreshCycle) {
                # Refresh ALL rows (option 6)
                $master | Where-Object { $_."Hostname" }
            } else {
                # Refresh only current run cycle rows (options 3/4)
                $master | Where-Object { $_."Run Cycle" -eq $RefreshCycle }
            }

            foreach ($row in $currentRows) {
                $masterHost  = ([string]$row.Hostname).Trim().ToUpper()
                if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
                $controlName = $row."Control Name"
                if (-not $controlName) { continue }

                if (-not $DatasetCache.ContainsKey($controlName)) {
                    $ctrlFile = Join-Path $global:ControlDataPath "$controlName.xlsx"
                    if (Test-Path $ctrlFile) {
                        try {
                            $tempData = Import-Excel $ctrlFile
                            if ($tempData) {
                                if (($tempData[0].PSObject.Properties.Name -join "|") -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                                    $tempData = Import-Excel $ctrlFile -StartRow 2
                                }
                                $hostCol = $null
                                # Try strict match first, then progressively looser matches
                                # to handle Tableau column name variations (trailing spaces,
                                # no space in ComputerName, Host Name with space, etc.)
                                $colNames = $tempData[0].PSObject.Properties.Name
                                foreach ($p in $colNames) {
                                    if ($p.Trim() -match "(?i)^(Computer Name|ComputerName|Hostname|Host Name)$") { $hostCol = $p; break }
                                }
                                # Fallback: any column containing "computer" or "host" and "name"
                                if (-not $hostCol) {
                                    foreach ($p in $colNames) {
                                        if ($p -match "(?i)computer" -or ($p -match "(?i)host" -and $p -match "(?i)name")) { $hostCol = $p; break }
                                    }
                                }
                                # Last resort: column named exactly "Name"
                                if (-not $hostCol) {
                                    foreach ($p in $colNames) {
                                        if ($p.Trim() -eq "Name") { $hostCol = $p; break }
                                    }
                                }
                                $fastLookup = @{}
                                if ($hostCol) {
                                    foreach ($record in $tempData) {
                                        $val = [string]$record.$hostCol
                                        if ($val) { $fastLookup[$val.Trim().ToUpper()] = $record }
                                    }
                                }
                                $DatasetCache[$controlName] = $fastLookup
                            } else { $DatasetCache[$controlName] = @{} }
                        } catch { $DatasetCache[$controlName] = @{} }
                    } else { $DatasetCache[$controlName] = @{} }
                }

                # Safe null-check before indexing -- if the cache entry is null
                # (can happen if the try block exited before setting the value)
                # indexing into null throws "Cannot index into a null array"
                # which is outside the inner try/catch and silently kills Phase C.
                $cacheEntry = $DatasetCache[$controlName]
                $hitRecord  = if ($null -ne $cacheEntry) { $cacheEntry[$masterHost] } else { $null }
                if ($hitRecord) {
                    $sumCtrlStt = ""; $sumLstHrt = ""; $sumOsBuild = ""
                    foreach ($p in $hitRecord.PSObject.Properties) {
                        $cn = $p.Name.Trim()
                        if ($cn -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                        if ($cn -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                        if ($cn -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
                    }
                    $row."Ctrl Stts Cd"           = $sumCtrlStt
                    $row."Control Status Summary"  = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
                }
            }
            Write-Host "  Control Status Refresh complete for cycle: $RefreshCycle" -ForegroundColor Green
        }

        Write-Host "  [OK] Stage 4 complete." -ForegroundColor Green
        $RanSomething = $true
    }


    # ==========================================================================
    # STAGE 5 -- SAVE MASTER DASHBOARD
    # ==========================================================================
    if ($choice -in @("3","4","6")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard is open in Excel. Close it and press Enter to retry."
        }

        if (Test-Path $global:MasterDashboard) {
            Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
            Maintain-Backups
        }

        $master | Sort-Object "Run Cycle" -Descending |
            Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow

        $pkg = $null
        try {
            $pkg = Open-ExcelPackage $global:MasterDashboard

            # Format Dashboard sheet
            $ws = $pkg.Workbook.Worksheets["Dashboard"]
            if ($ws) {
                $ws.Cells.AutoFitColumns(12, 50)
                for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                    $ws.Row($r).Height       = 15
                    $ws.Row($r).CustomHeight = $true
                }
                $ws.Cells[$ws.Dimension.Address].Style.WrapText = $true
            }

        } catch {
            Write-Warning "Dashboard saved but formatting could not be applied: $_"
            Write-ErrorLog "Dashboard formatting failed: $($_.Exception.Message)"
        } finally { Kill-ExcelPackage $pkg }

        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }

        # Always keep Download Dataset from Tableau tab in sync with current
        # Control Names in $master. This ensures the tab survives even when
        # Stage 1 (Extract Hostnames) was not run as part of this session.
        $ctrlsInMaster = @($master | Where-Object { $_."Control Name" } |
            Select-Object -ExpandProperty "Control Name" -Unique | Sort-Object)
        if ($ctrlsInMaster.Count -gt 0) {
            try {
                $ctrlsInMaster | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                    Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow
            } catch {}
        }

        # Enforce correct sheet order: Dashboard, Download Dataset, Weekly Report, Summary
        Set-WorksheetOrder $global:MasterDashboard

        Write-Host "  Master Dashboard saved successfully." -ForegroundColor Green
        Write-Host "  [OK] Stage 5 complete." -ForegroundColor Green
        $RanSomething = $true
    }


    # ==========================================================================
    # STAGE 6 -- WEEKLY REPORT
    # Newest row always on top so the latest run is visible without scrolling.
    # ==========================================================================
    if ($choice -eq "7") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard is open in Excel. Close it and press Enter to retry."
        }

        # -- AUTO-REBUILD UNIFIED INVENTORY -----------------------------------------------
        # Rebuilds inventory from ControlMappingData files so Region/City data is fresh.
        # Warns if any dataset file is older than 7 days (stale Tableau extract).
        # Runs silently with progress lines -- no prompts.
        Write-Host "  [i] Rebuilding Unified Inventory for Region mapping..." -ForegroundColor DarkGray
        $invFiles = Get-ChildItem -Path $global:ControlDataPath -Filter "*.xlsx" -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -notmatch "^~" }
        $staleFiles = @($invFiles | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-7) })
        if ($staleFiles.Count -gt 0) {
            Write-Host "  [!] $($staleFiles.Count) dataset file(s) are older than 7 days -- Region data may be stale." -ForegroundColor Yellow
            Write-Host "      Consider downloading fresh Tableau extracts before running the report." -ForegroundColor Yellow
        }

        # Load SiteCodeAndRegion for City lookup
        $wkScrLookup = @{}
        if (Test-Path $global:SiteCodeRegionFile) {
            try {
                $wkScrRows = Import-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ErrorAction SilentlyContinue
                foreach ($wkr in @($wkScrRows)) {
                    $wkSc = [string]$wkr."Site Code"
                    if (![string]::IsNullOrWhiteSpace($wkSc)) {
                        $wkScrLookup[$wkSc.Trim().ToUpper()] = @{ Region = [string]$wkr."Region"; City = [string]$wkr."City" }
                    }
                }
            } catch {}
        }

        # Build Hostname -> {SiteCode, Region, City} lookup from inventory rebuild
        $hostRegionLookup = @{}
        $invRebuildCount  = 0
        foreach ($invFile in $invFiles) {
            Write-Host "    Processing: $($invFile.BaseName)..." -ForegroundColor DarkGray
            try {
                # Apply same header-row detection as Stage 4 Phase C.
                # CSEC Tableau files have Row 1 as a blank/CSEC-code row and
                # Row 2 as the actual column headers. Load row 1 first, check
                # if it looks like real headers, and re-load from row 2 if not.
                $invData = Import-Excel $invFile.FullName -ErrorAction Stop
                if ($invData -and @($invData).Count -gt 0) {
                    $invColCheck = ($invData[0].PSObject.Properties.Name -join "|")
                    if ($invColCheck -notmatch "(?i)Computer|Host|Site") {
                        $invData = Import-Excel $invFile.FullName -StartRow 2 -ErrorAction Stop
                    }
                }
                $neededInvCols = $invData[0].PSObject.Properties.Name | Where-Object {
                    $_ -match "(?i)(Site|Computer|Host|Region|City)"
                }
                foreach ($invRow in ($invData | Select-Object $neededInvCols)) {
                    $invHost = ""; $invSC = ""; $invReg = ""; $invCity = ""
                    foreach ($invProp in $invRow.PSObject.Properties) {
                        $invCN = $invProp.Name.Trim()
                        if ($invCN -match "(?i)(Computer|Host)\s*Name") { $invHost = [string]$invProp.Value }
                        if ($invCN -match "(?i)^Site\s*Code$")          { $invSC   = [string]$invProp.Value }
                        if ($invCN -match "(?i)^Region$")               { $invReg  = [string]$invProp.Value }
                        if ($invCN -match "(?i)^City$")                 { $invCity = [string]$invProp.Value }
                    }
                    if (![string]::IsNullOrWhiteSpace($invHost)) {
                        $cleanSCInv = $invSC.Trim().ToUpper()
                        # If City/Region blank in dataset, try SiteCodeAndRegion lookup
                        if ([string]::IsNullOrWhiteSpace($invReg) -and $wkScrLookup.ContainsKey($cleanSCInv)) {
                            $invReg  = $wkScrLookup[$cleanSCInv].Region
                            $invCity = $wkScrLookup[$cleanSCInv].City
                        }
                        $hostRegionLookup[$invHost.Trim().ToUpper()] = @{ SiteCode = $cleanSCInv; Region = $invReg; City = $invCity }
                        $invRebuildCount++
                    }
                }
            } catch {}
        }
        Write-Host "  [i] Inventory mapped: $invRebuildCount host record(s) across $(@($invFiles).Count) file(s)." -ForegroundColor DarkGray

        # Save the rebuilt inventory to the Unified Inventory file.
        # This ensures the file is always up to date when Weekly Report is run
        # without needing to manually trigger Helper Option 3 separately.
        if ($invRebuildCount -gt 0) {
            try {
                $invSaveData = @($hostRegionLookup.GetEnumerator() | ForEach-Object {
                    [PSCustomObject]@{
                        "Computer Name"            = $_.Key
                        "Site Code"                = $_.Value.SiteCode
                        "Region"                   = $_.Value.Region
                        "City"                     = $_.Value.City
                    }
                } | Sort-Object "Computer Name")
                $invSaveData | Export-Excel $global:UnifiedInventoryFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
                $pkg_inv = $null
                try {
                    $pkg_inv = Open-ExcelPackage $global:UnifiedInventoryFile
                    $ws_inv  = $pkg_inv.Workbook.Worksheets["Unified Inventory"]
                    if ($ws_inv) { $ws_inv.Cells.AutoFitColumns(12,50) }
                    $pkg_inv.Save()
                } catch {} finally { Kill-ExcelPackage $pkg_inv }
                Write-Host "  [i] Unified Inventory saved: $invRebuildCount records." -ForegroundColor DarkGray
            } catch { Write-ErrorLog "Unified Inventory save failed in Stage 6: $($_.Exception.Message)" }
        }

        # Build a Region lookup keyed by Hostname for use in report stats below.
        # Region data is used only to populate Regions Affected and the pivot --
        # it is never written back to the dashboard rows.
        $reportRegionLookup = @{}
        foreach ($mRow in $master) {
            $mHostKey = ([string]$mRow.Hostname).Trim().ToUpper()
            if (![string]::IsNullOrWhiteSpace($mHostKey) -and $hostRegionLookup.ContainsKey($mHostKey)) {
                $reportRegionLookup[$mHostKey] = $hostRegionLookup[$mHostKey].Region
            }
        }
        Write-Host "  [i] Region lookup ready for report." -ForegroundColor Green

        $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
        $currentData    = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }

        if (-not $latestRunCycle -or @($currentData).Count -eq 0) {
            Write-Host "  No data found for the latest run cycle." -ForegroundColor Yellow
        } else {
            $totalIncidents     = @($currentData).Count
            $onlineCount        = @($currentData | Where-Object { $_."Ping Status" -eq "Online"   }).Count
            $offlineCount       = @($currentData | Where-Object { $_."Ping Status" -eq "Offline"  }).Count
            $successCount       = @($currentData | Where-Object { $_."TS Result"   -eq "Success"  }).Count
            $failedCount        = @($currentData | Where-Object { $_."TS Result"   -eq "Failed"   }).Count
            $skippedCount       = @($currentData | Where-Object { $_."TS Result"   -eq "Skipped"  }).Count
            $prevCompletedCount = @($currentData | Where-Object { $_."Execution Status" -match "previous run" }).Count
            $resolvedAndGreen   = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count
            $stillRed           = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)RED"   }).Count
            $redCount           = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)RED"   }).Count
            $greenCount         = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count
            $pendingReboot      = @($currentData | Where-Object { $_."Reboot Status" -eq "Reboot Pending" }).Count

            $offlineRatePct    = if ($totalIncidents -gt 0) { [math]::Round(($offlineCount     / $totalIncidents) * 100, 1) } else { 0 }
            $resolutionRatePct = if ($totalIncidents -gt 0) { [math]::Round(($resolvedAndGreen / $totalIncidents) * 100, 1) } else { 0 }
            $successRatePct    = if ($onlineCount   -gt 0) { [math]::Round(($successCount      / $onlineCount)   * 100, 1) } else { 0 }
            $controlsAffected  = ($currentData | Where-Object { $_."Control Name" } | Select-Object -ExpandProperty "Control Name" -Unique | Sort-Object) -join ", "

            $Report = [PSCustomObject]@{
                "Report Generated On"              = Get-Date -Format "yyyy-MM-dd HH:mm"
                "Run Cycle"                        = $latestRunCycle
                "Total Tickets"                    = $totalIncidents
                "Online"                           = $onlineCount
                "Offline"                          = $offlineCount
                "Offline Rate %"                   = $offlineRatePct
                "TS Success"                       = $successCount
                "TS Failed"                        = $failedCount
                "Skipped (Offline)"                = ($skippedCount - $prevCompletedCount)
                "Skipped (Prev. Completed)"        = $prevCompletedCount
                "Success Rate % (of Online)"       = $successRatePct
                "Ctrl GREEN"                       = $greenCount
                "Ctrl RED"                         = $redCount
                "Success Still RED"                = $stillRed
                "Reboot Pending"                   = $pendingReboot
                "FULLY RESOLVED (Success + GREEN)" = $resolvedAndGreen
                "Resolution Rate %"                = $resolutionRatePct
                "Controls Affected"                = $controlsAffected
                "Regions Affected"                 = (($currentData | ForEach-Object { $hk = ([string]$_.Hostname).Trim().ToUpper(); if ($reportRegionLookup.ContainsKey($hk)) { $reportRegionLookup[$hk] } } | Where-Object { $_ } | Select-Object -Unique | Sort-Object) -join ", ")
            }

            # Inverted save -- prepend new row so newest is always row 2
            $existingRep = Import-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ErrorAction SilentlyContinue
            $finalRep    = if (@($existingRep).Count -gt 0) { @($Report) + @($existingRep) } else { @($Report) }
            $finalRep | Export-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ClearSheet -BoldTopRow -FreezeTopRow

            $pkg = $null
            try {
                $pkg = Open-ExcelPackage $global:MasterDashboard
                $ws  = $pkg.Workbook.Worksheets["WeeklyReport"]
                if ($ws) { $ws.Cells.AutoFitColumns(15, 45) }
            } catch {
                Write-Warning "Weekly Report saved but formatting could not be applied."
            } finally { Kill-ExcelPackage $pkg }

            # Rebuild Summary sheet -- health board view, one row per unique host.
            # Shows only calculated fields not easily visible in the flat dashboard:
            # current state, run history count, first/last seen, consecutive failures.
            try {
                if (@($master).Count -gt 0) {
                    $summaryRows = $master |
                        Where-Object { $_."Hostname" -and $_."Control Name" } |
                        Group-Object "Hostname" |
                        ForEach-Object {
                            $grp       = $_.Group | Sort-Object "Run Cycle" -Descending
                            $latest    = $grp | Select-Object -First 1
                            $earliest  = $grp | Select-Object -Last 1

                            # Count consecutive failures from most recent run backwards
                            $consecFail = 0
                            foreach ($g in $grp) {
                                if ($g."TS Result" -eq "Failed") { $consecFail++ } else { break }
                            }

                            [PSCustomObject]@{
                                "Control Name"          = $latest."Control Name"
                                "Hostname"              = $latest."Hostname"
                                "Ctrl Stts Cd"          = $latest."Ctrl Stts Cd"
                                "TS Result"             = $latest."TS Result"
                                "Ping Status"           = $latest."Ping Status"
                                "Reboot Status"         = $latest."Reboot Status"
                                "Total Runs"            = @($grp).Count
                                "First Seen"            = $earliest."Run Cycle"
                                "Last Seen"             = $latest."Run Cycle"
                                "Consecutive Failures"  = $consecFail
                            }
                        } | Sort-Object "Control Name","Hostname"

                    if (@($summaryRows).Count -gt 0) {
                        $summaryRows | Export-Excel $global:MasterDashboard -WorksheetName "Summary" `
                            -ClearSheet -BoldTopRow -FreezeTopRow
                        $pkg2 = $null
                        try {
                            $pkg2 = Open-ExcelPackage $global:MasterDashboard
                            $sws  = $pkg2.Workbook.Worksheets["Summary"]
                            if ($sws) {
                                $sws.Cells.AutoFitColumns(12, 50)
                                $lastRow = $sws.Dimension.End.Row
                                for ($sr = 2; $sr -le $lastRow; $sr++) {
                                    # Column 3 = Ctrl Stts Cd, Column 4 = TS Result, Column 10 = Consecutive Failures
                                    $ctrlVal  = $sws.Cells[$sr, 3].Value
                                    $tsVal    = $sws.Cells[$sr, 4].Value
                                    $failVal  = $sws.Cells[$sr, 10].Value

                                    $ctrlCell = $sws.Cells[$sr, 3]
                                    $ctrlCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                                    if     ($ctrlVal -match "(?i)GREEN") { $ctrlCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(198,239,206)) }
                                    elseif ($ctrlVal -match "(?i)RED")   { $ctrlCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255,199,206)) }

                                    $tsCell = $sws.Cells[$sr, 4]
                                    $tsCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                                    if     ($tsVal -eq "Success") { $tsCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(198,239,206)) }
                                    elseif ($tsVal -eq "Failed")  { $tsCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255,199,206)) }
                                    elseif ($tsVal -eq "Skipped") { $tsCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255,235,156)) }

                                    # Highlight hosts with 2+ consecutive failures in red
                                    if ($failVal -and [int]$failVal -ge 2) {
                                        $failCell = $sws.Cells[$sr, 10]
                                        $failCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                                        $failCell.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(255,199,206))
                                        $failCell.Style.Font.Bold = $true
                                    }
                                }
                            }
                            $pkg2.Save()
                        } catch {} finally { Kill-ExcelPackage $pkg2 }
                        Write-Host "  Summary updated: $(@($summaryRows).Count) unique host(s)." -ForegroundColor DarkGray
                    }
                }
            } catch { Write-ErrorLog "Summary rebuild failed: $($_.Exception.Message)" }

            # Enforce correct sheet order and ensure Download Dataset tab is present
            $ctrlsInMaster2 = @($master | Where-Object { $_."Control Name" } |
                Select-Object -ExpandProperty "Control Name" -Unique | Sort-Object)
            if ($ctrlsInMaster2.Count -gt 0) {
                try {
                    $ctrlsInMaster2 | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                        Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow
                } catch {}
            }
            Set-WorksheetOrder $global:MasterDashboard

            Write-Host "  Weekly Report updated. Run: $latestRunCycle  |  Resolved: $resolvedAndGreen / $totalIncidents" -ForegroundColor Green
            Write-Host "  [OK] Stage 6 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 7 -- RESTORE LAST BACKUP
    # ==========================================================================
    if ($choice -eq "8") {
        Write-Host "`n[STAGE 7] Restoring last backup of Master Dashboard..." -ForegroundColor Cyan
        if (!(Test-Path $global:BackupPath)) {
            Write-Host "  Backup folder does not exist." -ForegroundColor Yellow
        } else {
            $lastBackup = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" |
                          Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($lastBackup) {
                Copy-Item $lastBackup.FullName -Destination $global:MasterDashboard -Force
                Write-Host "  Successfully restored: $($lastBackup.Name)" -ForegroundColor Green
                Write-Host "  [OK] Stage 7 complete." -ForegroundColor Green
                $RanSomething = $true
            } else {
                Write-Host "  No backup files found in $global:BackupPath" -ForegroundColor Yellow
            }
        }
    }


    # ==========================================================================
    # OPTION 9 -- PATCH AUTOMATION HELPER TOOL
    # ==========================================================================
    if ($choice -eq "9") {
        while ($true) {
            Clear-Host

            # Re-read TZ on every submenu redraw -- reflects changes made in Sub-Option 1 immediately
            $tzObj    = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
            $tzAbbrev = Get-TZAbbrev $tzObj.Id

            Write-Host "=== Patch Automation Helper Tool ===" -ForegroundColor Cyan
            Write-Host "  Target Time Zone : " -NoNewline; Write-Host "$($tzObj.DisplayName) ($tzAbbrev)" -ForegroundColor Magenta
            Write-Host ""
            Write-Host "  1  - Configure Time Zone            " -NoNewline; Write-Host "(Set target TZ for heartbeat display)"                -ForegroundColor DarkGray
            Write-Host "  2  - Extract Site Code & Region     " -NoNewline; Write-Host "(Scan datasets, append new codes, log changes)"       -ForegroundColor DarkGray
            Write-Host "  3  - Build Unified Inventory        " -NoNewline; Write-Host "(Full rebuild into Output folder)"                    -ForegroundColor DarkGray
            Write-Host "  4  - Reboot Status Check            " -NoNewline; Write-Host "(Check if hosts have a pending reboot)"               -ForegroundColor DarkGray
            Write-Host "       4a - Single Host"                                                                                              -ForegroundColor DarkGray
            Write-Host "       4b - Batch (all hosts from Dashboard)"                                                                         -ForegroundColor DarkGray
            Write-Host "  5  - Log Scanner                    " -NoNewline; Write-Host "(Scan CCM logs for known SCCM/WU error codes)"        -ForegroundColor DarkGray
            Write-Host "       5a - Single Host"                                                                                              -ForegroundColor DarkGray
            Write-Host "       5b - Batch RED Hosts (from Dashboard)"                                                                         -ForegroundColor DarkGray
            Write-Host "  0  - Back to Main Menu"
            Write-Host ""

            $subChoice = Read-Host "Select option"

            if ($subChoice -notin @("1","2","3","4","4a","4b","5","5a","5b","0")) {
                Write-Host "`n  '$subChoice' is not valid." -ForegroundColor Yellow
                Write-Host "  Press Enter to continue..." -ForegroundColor DarkGray
                Read-Host | Out-Null
                continue
            }

            if ($subChoice -eq "0") { break }
            $RanSomething = $false

            # ------------------------------------------------------------------
            # HELPER 1 -- CONFIGURE TIME ZONE
            # Writes the new TZ back to PathVariables.ps1 so it survives restarts.
            # The submenu header will show the updated value on the next redraw.
            # ------------------------------------------------------------------
            if ($subChoice -eq "1") {
                Write-Host "`n[HELPER] Changing target time zone..." -ForegroundColor Cyan
                Write-Host "  Current  : $global:TargetTZ" -ForegroundColor DarkGray
                Write-Host "  Accepts  : IST / EST / CST / PST / UTC / GMT / CET / SGT / AEST / JST" -ForegroundColor DarkGray
                Write-Host "  Or use a full Windows TZ ID e.g. India Standard Time" -ForegroundColor DarkGray
                $newTZ = Read-Host "`n  Enter new Time Zone (or press Enter to cancel)"
                if (![string]::IsNullOrWhiteSpace($newTZ)) {
                    try {
                        $check = Get-WindowsTimeZone $newTZ
                        Set-ConfigVariable "TargetTZ" $check.Id
                        $global:TargetTZ = $check.Id
                        Write-Host "  [OK] Time zone saved: $($check.Id) ($(Get-TZAbbrev $check.Id))" -ForegroundColor Green
                        $RanSomething = $true
                    } catch {
                        Write-Host "  '$newTZ' is not a recognised time zone." -ForegroundColor Red
                    }
                }
            }

            # ------------------------------------------------------------------
            # HELPER 2 & 3 -- EXTRACTION ENGINE (OPTION B -- COLUMN-ONLY LOADING)
            # Loads each control dataset file but immediately narrows to only the
            # columns needed (Site Code, Region, Computer Name, Heartbeat).
            # This reduces memory usage and speeds up per-row processing compared
            # to working with the full column set of each file.
            # ------------------------------------------------------------------
            if ($subChoice -in @("2","3")) {
                Clear-Host
                Write-Host "=== Patch Automation Helper Tool ===" -ForegroundColor Cyan
                Write-Host ""
                Write-Host "[HELPER] Running extraction engine on ControlMappingData files..." -ForegroundColor Magenta

                $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
                $siteCodeRegionMap  = @{}
                $inventoryData      = @()
                $seenKeys           = New-Object System.Collections.Generic.HashSet[string]

                # Pre-load existing site code map only when running Helper 2
                if ($subChoice -eq "2" -and (Test-Path $global:SiteCodeRegionFile)) {
                    try {
                        $scrData = Import-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ErrorAction SilentlyContinue
                        foreach ($r in $scrData) {
                            $sc = [string]$r."Site Code"; $rg = [string]$r."Region"; $cy = [string]$r."City"
                            if (![string]::IsNullOrWhiteSpace($sc)) {
                                $siteCodeRegionMap[$sc.Trim().ToUpper()] = @{ Region = $rg.Trim(); City = $cy.Trim() }
                            }
                        }
                    } catch {}
                }

                $files      = Get-ChildItem -Path $global:ControlDataPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }
                $totalFiles = $files.Count
                $counter    = 1

                foreach ($file in $files) {
                    Write-Progress -Activity "Extracting Data" -Status "Processing: $($file.Name)" `
                        -PercentComplete (($counter / ($totalFiles + 1)) * 100)
                    try {
                        # Scan first 15 rows only to find the header row efficiently
                        $headerRow = 0
                        $huntData  = Import-Excel $file.FullName -EndRow 15 -NoHeader -ErrorAction SilentlyContinue
                        $rIdx      = 1
                        if ($huntData) {
                            foreach ($row in $huntData) {
                                if (($row.PSObject.Properties.Value -join " ") -match "(?i)Site\s*Code|(Computer|Host)\s*Name") {
                                    $headerRow = $rIdx; break
                                }
                                $rIdx++
                            }
                        }

                        if ($headerRow -gt 0) {
                            $DatasetName = $file.BaseName
                            $allData     = Import-Excel $file.FullName -StartRow $headerRow -ErrorAction Stop

                            # OPTION B: Identify and select only the columns we actually need.
                            # Everything else is discarded immediately -- smaller objects, faster loops.
                            $neededCols = $allData[0].PSObject.Properties.Name | Where-Object {
                                $_ -match "(?i)(Site\s*Code|Region|(Computer|Host)\s*Name|Lst\s*Hrt\s*Bt|Last\s*Heartbeat)"
                            }
                            $data = $allData | Select-Object $neededCols

                            foreach ($row in $data) {
                                $sc = ""; $reg = ""; $compName = ""; $rawHbtStr = ""
                                foreach ($prop in $row.PSObject.Properties) {
                                    $colName = $prop.Name.Trim(); $val = [string]$prop.Value
                                    if ($colName -match "(?i)Site\s*Code")                       { $sc       = $val }
                                    if ($colName -match "(?i)Region")                            { $reg      = $val }
                                    if ($colName -match "(?i)(Computer|Host)\s*Name")            { $compName = $val }
                                    if ($colName -match "(?i)Lst\s*Hrt\s*Bt|Last\s*Heartbeat") {
                                        $rawHbtStr = if ($prop.Value -is [double]) {
                                            [datetime]::FromOADate($prop.Value).ToString()
                                        } else { $val }
                                    }
                                }

                                if (![string]::IsNullOrWhiteSpace($sc)) {
                                    $cleanSc = $sc.Trim().ToUpper()
                                    [void]$allUniqueSiteCodes.Add($cleanSc)
                                    if (![string]::IsNullOrWhiteSpace($reg) -and -not $siteCodeRegionMap.ContainsKey($cleanSc)) {
                                        $siteCodeRegionMap[$cleanSc] = $reg.Trim()
                                    }
                                }

                                if (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc)) {
                                    $safeSc    = if ([string]::IsNullOrWhiteSpace($sc))       { "UNKNOWN" } else { $sc.Trim().ToUpper() }
                                    $safeComp  = if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST" } else { $compName.Trim() }
                                    $uniqueKey = "$DatasetName|$safeSc|$safeComp"
                                    if (-not $seenKeys.Contains($uniqueKey)) {
                                        [void]$seenKeys.Add($uniqueKey)
                                        $finalReg  = if ($siteCodeRegionMap.ContainsKey($safeSc)) {
                                            if ($siteCodeRegionMap[$safeSc] -is [hashtable]) { $siteCodeRegionMap[$safeSc].Region } else { $siteCodeRegionMap[$safeSc] }
                                        } else { $reg }
                                        $finalCity2 = if ($siteCodeRegionMap.ContainsKey($safeSc) -and $siteCodeRegionMap[$safeSc] -is [hashtable]) { $siteCodeRegionMap[$safeSc].City } else { "" }
                                        $inventoryData += [PSCustomObject]@{
                                            "Dataset Name"             = $DatasetName
                                            "Site Code"                = $safeSc
                                            "Computer Name"            = $safeComp
                                            "Heartbeat Datetime (UTC)" = $rawHbtStr
                                            "Region"                   = $finalReg
                                            "City"                     = $finalCity2
                                        }
                                    }
                                }
                            }
                        }
                    } catch { Write-ErrorLog "Extraction failed for $($file.Name): $($_.Exception.Message)" }
                    $counter++
                }
                Write-Progress -Activity "Extracting Data" -Completed

                # HELPER 2 -- SITE CODE & REGION
                if ($subChoice -eq "2") {
                    Write-Host "`n[HELPER] Saving to SiteCodeAndRegion.xlsx..." -ForegroundColor Cyan

                    # Backup existing file before any changes
                    if (Test-Path $global:SiteCodeRegionFile) {
                        $scrBackup = "$global:BackupPath\SiteCodeAndRegion_Backup_$(Get-Date -Format "yyyyMMdd_HHmmss").xlsx"
                        try {
                            Copy-Item $global:SiteCodeRegionFile $scrBackup -Force
                            Write-Host "  Backup created: $(Split-Path $scrBackup -Leaf)" -ForegroundColor DarkGray
                        } catch { Write-Host "  [!] Could not create backup: $_" -ForegroundColor Yellow }
                    }

                    $existingMap  = @{}; $existingData = @()
                    if (Test-Path $global:SiteCodeRegionFile) {
                        try {
                            $existingData = Import-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ErrorAction SilentlyContinue
                            foreach ($row in $existingData) {
                                $k = [string]$row."Site Code"
                                if (-not [string]::IsNullOrWhiteSpace($k)) { $existingMap[$k.Trim().ToUpper()] = [string]$row."Region" }
                            }
                        } catch {}
                    }

                    $newRows          = @()
                    $discrepancyRows  = @()
                    $timestampStr     = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ($tzAbbrev)"

                    foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
                        $newReg = $siteCodeRegionMap[$sc]
                        if (-not $existingMap.ContainsKey($sc)) {
                            $newRows += [PSCustomObject]@{ "Site Code" = $sc; "Region" = $newReg; "City" = "" }
                        } else {
                            $oldReg = $existingMap[$sc]
                            if (![string]::IsNullOrWhiteSpace($newReg) -and $oldReg -ne $newReg) {
                                $discrepancyRows += [PSCustomObject]@{
                                    "Site Code"  = $sc;       "Old Region" = $oldReg
                                    "New Region" = $newReg;   "Timestamp"  = $timestampStr
                                }
                            }
                        }
                    }

                    if ($newRows.Count -gt 0) {
                        (@($existingData) + @($newRows)) | Export-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ClearSheet -BoldTopRow -FreezeTopRow
                        Write-Host "  Added $($newRows.Count) new site code(s)." -ForegroundColor Green
                    } else { Write-Host "  No new site codes found." -ForegroundColor DarkGray }

                    if ($discrepancyRows.Count -gt 0) {
                        $discrepancyRows | Export-Excel $global:SiteCodeRegionFile -WorksheetName "Discrepancy_History" -Append -BoldTopRow -FreezeTopRow
                        Write-Host "  Logged $($discrepancyRows.Count) region discrepancy/ies to Discrepancy_History sheet." -ForegroundColor Yellow
                    } else { Write-Host "  No region discrepancies found." -ForegroundColor DarkGray }

                    $pkg = $null
                    try {
                        $pkg = Open-ExcelPackage $global:SiteCodeRegionFile
                        foreach ($sn in @("SiteCode&Region","Discrepancy_History")) {
                            $ws = $pkg.Workbook.Worksheets[$sn]; if ($ws) { $ws.Cells.AutoFitColumns(12,50) }
                        }
                        $pkg.Workbook.Worksheets.MoveToStart("SiteCode&Region")
                    } catch {} finally { Kill-ExcelPackage $pkg }

                    Write-Host "  [OK] Extract Site Code & Region complete." -ForegroundColor Green
                }

                # HELPER 3 -- UNIFIED INVENTORY (FULL REBUILD)
                # Always builds fresh from current ControlDataPath files.
                # Controls added since last run appear. Removed controls drop out.
                if ($subChoice -eq "3") {
                    Write-Host "`n[HELPER] Rebuilding Unified Inventory from scratch..." -ForegroundColor Cyan
                    Write-Host "  Reflects exactly what is in ControlMappingData right now." -ForegroundColor DarkGray

                    if (@($inventoryData).Count -gt 0) {
                        $inventoryData | Export-Excel $global:UnifiedInventoryFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
                        $pkg = $null
                        try {
                            $pkg = Open-ExcelPackage $global:UnifiedInventoryFile
                            $ws  = $pkg.Workbook.Worksheets["Unified Inventory"]
                            if ($ws) { $ws.Cells.AutoFitColumns(12, 50) }
                        } catch {} finally { Kill-ExcelPackage $pkg }
                        Write-Host "  Inventory rebuilt: $(@($inventoryData).Count) host record(s) from $totalFiles dataset file(s)." -ForegroundColor Green
                    } else {
                        Write-Host "  No data found in ControlMappingData to build from." -ForegroundColor Yellow
                    }

                    Write-Host "  [OK] Build Unified Inventory complete." -ForegroundColor Green
                }

                $RanSomething = $true
            }

            # ------------------------------------------------------------------
            # HELPER 4 -- REBOOT STATUS CHECK
            # Checks three registry keys and the SCCM WMI SDK per host to
            # determine if a reboot is pending before patching begins.
            #   4 / 4a = Single Host    4b = Batch from all hosts in Dashboard
            # ------------------------------------------------------------------
            if ($subChoice -in @("4","4a","4b")) {
                $isBatchReboot = ($subChoice -eq "4b")
                $rebootTargets = @()

                if (-not $isBatchReboot) {
                    $rh = (Read-Host "  Enter Target Hostname").Trim()
                    if ($rh) { $rebootTargets += $rh }
                } else {
                    if (!(Test-Path $global:MasterDashboard)) {
                        Write-Host "  Master Dashboard not found." -ForegroundColor Red
                    } else {
                        $rbData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $rebootTargets = @($rbData | Where-Object { $_.Hostname } |
                            Select-Object -ExpandProperty Hostname -Unique)
                        Write-Host "  Checking $($rebootTargets.Count) host(s) from Dashboard..." -ForegroundColor Cyan
                    }
                }

                Write-Host ""
                foreach ($rbHost in $rebootTargets) {
                    Write-Host "  ---- Reboot Status: $rbHost ----" -ForegroundColor DarkCyan
                    if (Test-Connection $rbHost -Count 1 -Quiet -ErrorAction SilentlyContinue) {
                        Write-Host "  Checking CBS registry, WU Auto Update registry, and SCCM WMI SDK..."
                        $rbResult = Test-PendingReboot $rbHost
                        $rbStatus = $rbResult.Status
                        if ($rbStatus -eq "Reboot Pending") {
                            Write-Host "  Status  : $rbStatus" -ForegroundColor Yellow
                            Write-Host "  Uptime  : $($rbResult.UptimeStr)" -ForegroundColor Yellow
                            Write-Host "  Detail  : One or more registry keys indicate a reboot is pending." -ForegroundColor Yellow
                            Write-Host "  Action  : Reboot before the maintenance cycle for a clean WU clear." -ForegroundColor Yellow
                        } elseif ($rbStatus -eq "Reboot Recommended - High Uptime") {
                            Write-Host "  Status  : $rbStatus" -ForegroundColor Yellow
                            Write-Host "  Uptime  : $($rbResult.UptimeStr)" -ForegroundColor Yellow
                            Write-Host "  Detail  : No registry reboot flag set but uptime exceeds 30 days." -ForegroundColor Yellow
                            Write-Host "  Detail  : Windows Update commonly stops surfacing new patches after 30+ days" -ForegroundColor Yellow
                            Write-Host "            without a reboot as the servicing stack defers evaluation." -ForegroundColor Yellow
                            Write-Host "  Action  : Run the maintenance cycle then reboot to allow SCCM to re-evaluate." -ForegroundColor Yellow
                        } elseif ($rbStatus -eq "Unknown (WMI Error)") {
                            Write-Host "  Status  : $rbStatus" -ForegroundColor DarkGray
                            Write-Host "  Detail  : WMI registry provider could not be queried remotely." -ForegroundColor DarkGray
                            Write-Host "  Action  : Check WMI service health and firewall rules on this machine." -ForegroundColor DarkGray
                        } else {
                            Write-Host "  Status  : $rbStatus" -ForegroundColor Green
                            Write-Host "  Uptime  : $($rbResult.UptimeStr)" -ForegroundColor Green
                            Write-Host "  Detail  : No pending reboot found across CBS, WU Auto Update, and SCCM." -ForegroundColor Green
                        }
                    } else {
                        Write-Host "  Status  : Offline" -ForegroundColor DarkGray
                        Write-Host "  Detail  : Cannot check reboot status -- machine did not respond to ping." -ForegroundColor DarkGray
                    }
                    Write-Host "  ---- End Reboot Check ----" -ForegroundColor DarkCyan
                    Write-Host ""
                }
                $RanSomething = $true
            }

            # ------------------------------------------------------------------
            # HELPER 5 -- LOG SCANNER
            # Reads the last 100 lines of 4 SCCM log files on each target and
            # checks for known SCCM/WU hex error codes with plain-English fixes.
            #   5 / 5a = Single Host    5b = Batch -- all RED hosts in Dashboard
            # ------------------------------------------------------------------
            if ($subChoice -in @("5","5a","5b")) {
                $isBatch = ($subChoice -eq "5b")
                $label   = if ($isBatch) { "Batch -- RED Hosts" } else { "Single Host" }

                Write-Host "`n[LOG SCANNER -- $label] Scanning SCCM diagnostic logs..." -ForegroundColor Cyan

                $scanTargets = @()
                if ($subChoice -in @("5","5a")) {
                    $sh = (Read-Host "  Enter Target Hostname").Trim()
                    if ($sh) { $scanTargets += $sh }
                } else {
                    if (!(Test-Path $global:MasterDashboard)) {
                        Write-Host "  Master Dashboard not found." -ForegroundColor Red
                    } else {
                        $dbData      = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $scanTargets = @($dbData | Where-Object { $_."Ctrl Stts Cd" -match "RED" } |
                                         Select-Object -ExpandProperty Hostname -Unique)
                        Write-Host "  Found $($scanTargets.Count) RED host(s) in dashboard." -ForegroundColor Yellow
                    }
                }

                # Known SCCM / Windows Update error codes with plain-English fixes
                $errDict = @{
                    "0x87D00669" = "Content missing on DP -- patch not available locally, check Distribution Point sync."
                    "0x80244007" = "WSUS sync failure -- client cannot reach the update server, check network/proxy."
                    "0x80070070" = "Not enough disk space -- C: drive is full, patch cannot be staged."
                    "0x87D00664" = "Install cancelled -- pending reboot must be completed before patching can proceed."
                    "0x80240438" = "Connection to Windows Update server dropped or blocked by firewall/proxy."
                    "0x80244022" = "HTTP 503 -- WSUS/SCCM service overloaded, wait and retry."
                    "0x80070422" = "Windows Update service is disabled -- enable wuauserv and retry."
                    "0x8024402C" = "Proxy configuration issue -- client cannot reach WSUS through the configured proxy."
                    "0x80244010" = "Too many simultaneous requests -- WSUS server busy, retry after a few minutes."
                    "0x8024200D" = "Update metadata download failed -- package may be corrupt or incomplete."
                    "0x80242016" = "Update scan failed -- WMI repository may need rebuilding on this machine."
                    "0x80070005" = "Access denied -- check SCCM client permissions and WMI namespace access."
                    "0x80004005" = "Unspecified failure -- check WMI service health and SCCM agent status."
                    "0x80070BC9" = "Reboot required -- a previous update is waiting for a reboot before this one can install."
                    "0x87D00607" = "Content download failed -- check DP connectivity and content availability."
                    "0x80073712" = "Servicing stack issue -- run DISM /Online /Cleanup-Image /RestoreHealth on the machine."
                    "0x8007371B" = "CBS transaction error -- Windows component store may be corrupted."
                    "0x80070BC2" = "Reboot pending from a previous install -- machine must reboot before proceeding."
                    "0xC1900101" = "Driver compatibility failure during feature update -- check driver versions."
                    "0x80096004" = "Certificate validation failed -- check Windows root certificate trust chain."
                }

                $logFiles = @("UpdatesDeployment.log","WUAHandler.log","ScanAgent.log","WindowsUpdate.log")
                $logFileList = $logFiles -join ", "

                foreach ($targetHost in $scanTargets) {
                    Write-Host ""
                    Write-Host "  ---- Log Scanner: $targetHost ----" -ForegroundColor DarkCyan

                    if (Test-Connection $targetHost -Count 1 -Quiet -ErrorAction SilentlyContinue) {
                        $errorsFound  = $false
                        $logsChecked  = [System.Collections.Generic.List[string]]::new()
                        $logsNotFound = [System.Collections.Generic.List[string]]::new()

                        foreach ($log in $logFiles) {
                            $logPath = if ($log -eq "WindowsUpdate.log") {
                                "\\$targetHost\C$\Windows\WindowsUpdate.log"
                            } else {
                                "\\$targetHost\C$\Windows\CCM\Logs\$log"
                            }

                            if (Test-Path $logPath) {
                                [void]$logsChecked.Add($log)
                                Write-Host "  Scanning $log (last 100 lines)..." -ForegroundColor DarkGray
                                $tail = Get-Content $logPath -Tail 500 -ErrorAction SilentlyContinue
                                foreach ($k in $errDict.Keys) {
                                    if ($tail -match $k) {
                                        Write-Host "  [ERROR] $k found in $log" -ForegroundColor Yellow
                                        Write-Host "  [FIX]   $($errDict[$k])" -ForegroundColor White
                                        $errorsFound = $true
                                    }
                                }
                            } else {
                                [void]$logsNotFound.Add($log)
                                Write-Host "  $log -- not found on this machine." -ForegroundColor DarkGray
                            }
                        }

                        if ($logsChecked.Count -gt 0 -and -not $errorsFound) {
                            Write-Host "  Checked: $($logsChecked -join ", ")" -ForegroundColor Green
                            Write-Host "  Result : No known SCCM or Windows Update errors found in recent log entries." -ForegroundColor Green
                        }
                        if ($logsChecked.Count -eq 0) {
                            Write-Host "  None of the expected log files were accessible on this machine." -ForegroundColor Yellow
                        }
                    } else {
                        Write-Host "  Status : Offline" -ForegroundColor DarkGray
                        Write-Host "  Detail : Cannot access CCM logs -- machine did not respond to ping." -ForegroundColor DarkGray
                    }
                    Write-Host "  ---- End Log Scanner ----" -ForegroundColor DarkCyan
                }

                $RanSomething = $true
            }

            Write-Host "`n  Press Enter to return to the menu..." -ForegroundColor DarkGray
            Read-Host | Out-Null
        }
        continue
    }


    # Prompt before returning to main menu
    Write-Host ""
    if ($global:LastError) {
        Write-Host "  Press Enter to return to the menu..." -ForegroundColor DarkGray
        Read-Host | Out-Null
        $global:LastError = $null
    } elseif ($RanSomething) {
        Write-Host "  Press Enter to return to the menu..." -ForegroundColor DarkGray
        Read-Host | Out-Null
    }
}
