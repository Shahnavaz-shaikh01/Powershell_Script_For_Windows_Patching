
#Requires -Version 5.1
# ==============================================================================
# Script Name  : WindowsPatchRemediationTool.ps1
# Version      : 6.0.0
# Author       : Shahnavaz Shaikh
# Last Updated : 30/03/2026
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
#     4 - Reboot Status Check (Single / Batch)
#     5 - Log Scanner (Single / Batch / Smart Scan + linked collection)
#     6 - Collect SCCM Logs -- Backup (Single / Batch)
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

$global:BasePath = $PSScriptRoot

$ConfigPath = "$global:BasePath\Input\PathVariables.ps1"
if (!(Test-Path $ConfigPath)) {
    Write-Host "FATAL: PathVariables.ps1 not found." -ForegroundColor Red
    Write-Host "Expected : $global:BasePath\Input\PathVariables.ps1" -ForegroundColor Yellow
    Write-Host "BasePath resolved to: $global:BasePath" -ForegroundColor Yellow
    Read-Host "Press Enter to exit"
    exit 1
}

. $ConfigPath
Import-Module ImportExcel -ErrorAction Stop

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

function Test-FileLock ($FilePath) {
    if (!(Test-Path $FilePath)) { return $false }
    try {
        $stream = [System.IO.File]::Open($FilePath,[System.IO.FileMode]::Open,[System.IO.FileAccess]::ReadWrite,[System.IO.FileShare]::None)
        $stream.Close(); $stream.Dispose(); return $false
    } catch { return $true }
}

function Maintain-Backups {
    if (Test-Path $global:BackupPath) {
        $allBackups = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" | Sort-Object LastWriteTime -Descending
        if ($allBackups.Count -gt 5) { $allBackups[5..($allBackups.Count - 1)] | Remove-Item -Force -ErrorAction SilentlyContinue }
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
    if ($null -ne $pkg) { try { Close-ExcelPackage $pkg -ErrorAction SilentlyContinue } catch {} }
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}

function Get-WorksheetColumnIndex ($ws, [string]$HeaderName) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return $null }
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $header = [string]$ws.Cells[1,$c].Text
        if ($header.Trim() -eq $HeaderName) { return $c }
    }
    return $null
}

function Set-ExcelCellColor ($cell, [string]$FillHex, [string]$FontHex = '000000') {
    if ($null -eq $cell) { return }
    $cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $cell.Style.Fill.BackgroundColor.SetColor([System.Drawing.ColorTranslator]::FromHtml("#$($FillHex.TrimStart('#'))"))
    $cell.Style.Font.Color.SetColor([System.Drawing.ColorTranslator]::FromHtml("#$($FontHex.TrimStart('#'))"))
}

function Apply-WorksheetStatusColors ($ws, [switch]$WeeklyMetrics) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    $valueBasedRules = [ordered]@{
        'Ctrl Stts Cd' = [ordered]@{
            'GREEN'  = @('C6EFCE','006100')
            'RED'    = @('FFC7CE','9C0006')
            'AMBER'  = @('FFEB9C','9C6500')
            'YELLOW' = @('FFEB9C','9C6500')
        }
        'TS Result' = [ordered]@{
            'SUCCESS' = @('C6EFCE','006100')
            'FAILED'  = @('FFC7CE','9C0006')
            'SKIPPED' = @('FFEB9C','9C6500')
        }
        'Ping Status' = [ordered]@{
            'ONLINE'  = @('C6EFCE','006100')
            'OFFLINE' = @('D9D9D9','404040')
        }
        'Reboot Status' = [ordered]@{
            'REBOOT PENDING' = @('FCE4D6','9C6500')
            'HIGH UPTIME'    = @('FCE4D6','9C6500')
            'NOT PENDING'    = @('C6EFCE','006100')
        }
    }

    foreach ($headerName in $valueBasedRules.Keys) {
        $col = Get-WorksheetColumnIndex -ws $ws -HeaderName $headerName
        if ($null -eq $col) { continue }
        for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
            $txt = ([string]($ws.Cells[$r,$col].Text)).Trim().ToUpper()
            if ([string]::IsNullOrWhiteSpace($txt)) { continue }
            foreach ($key in $valueBasedRules[$headerName].Keys) {
                if ($txt -like "*$key*") {
                    $colors = $valueBasedRules[$headerName][$key]
                    Set-ExcelCellColor -cell $ws.Cells[$r,$col] -FillHex $colors[0] -FontHex $colors[1]
                    break
                }
            }
        }
    }

    if ($WeeklyMetrics) {
        $metricRules = [ordered]@{
            'Online'                            = @('C6EFCE','006100')
            'Offline'                           = @('D9D9D9','404040')
            'TS Success'                        = @('C6EFCE','006100')
            'TS Failed'                         = @('FFC7CE','9C0006')
            'Skipped (Offline)'                 = @('FFEB9C','9C6500')
            'Skipped (Prev. Completed)'         = @('D9D9D9','404040')
            'Ctrl GREEN'                        = @('C6EFCE','006100')
            'Ctrl RED'                          = @('FFC7CE','9C0006')
            'Reboot Pending'                    = @('FCE4D6','9C6500')
            'FULLY RESOLVED (Success + GREEN)'  = @('C6EFCE','006100')
        }
        foreach ($headerName in $metricRules.Keys) {
            $col = Get-WorksheetColumnIndex -ws $ws -HeaderName $headerName
            if ($null -eq $col) { continue }
            $colors = $metricRules[$headerName]
            Set-ExcelCellColor -cell $ws.Cells[1,$col] -FillHex $colors[0] -FontHex $colors[1]
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                if (-not [string]::IsNullOrWhiteSpace([string]($ws.Cells[$r,$col].Text))) {
                    Set-ExcelCellColor -cell $ws.Cells[$r,$col] -FillHex $colors[0] -FontHex $colors[1]
                }
            }
        }
    }
}

function Add-PivotLikeSummaryAndDetails ($FilePath, [array]$CurrentData) {
    if (!(Test-Path $FilePath) -or @($CurrentData).Count -eq 0) { return }

    $detailMap = [ordered]@{
        'TS Failed'       = @{ Sheet = 'Detail_TS_Failed';      Rows = @($CurrentData | Where-Object { $_."TS Result" -eq 'Failed' }) }
        'Ctrl RED'        = @{ Sheet = 'Detail_Ctrl_RED';       Rows = @($CurrentData | Where-Object { $_."Ctrl Stts Cd" -match '(?i)RED' }) }
        'Reboot Pending'  = @{ Sheet = 'Detail_RebootPending';  Rows = @($CurrentData | Where-Object { $_."Reboot Status" -eq 'Reboot Pending' }) }
        'Offline'         = @{ Sheet = 'Detail_Offline';        Rows = @($CurrentData | Where-Object { $_."Ping Status" -eq 'Offline' }) }
    }

    $pivotRows = @()
    foreach ($metric in $detailMap.Keys) {
        $sheetName = $detailMap[$metric].Sheet
        $rows = @($detailMap[$metric].Rows)
        if ($rows.Count -gt 0) {
            $rows | Export-Excel $FilePath -WorksheetName $sheetName -ClearSheet -BoldTopRow -FreezeTopRow -TableName (($sheetName -replace '[^A-Za-z0-9]','') + 'Tbl') -TableStyle Medium2
        } else {
            @([PSCustomObject]@{ Message = "No records for $metric in current run." }) | Export-Excel $FilePath -WorksheetName $sheetName -ClearSheet -BoldTopRow -FreezeTopRow -TableName (($sheetName -replace '[^A-Za-z0-9]','') + 'Tbl') -TableStyle Medium2
        }
        $pivotRows += [PSCustomObject]@{ Metric = $metric; Count = $rows.Count; DetailSheet = $sheetName }
    }

    $pivotRows | Export-Excel $FilePath -WorksheetName 'PivotLike' -ClearSheet -BoldTopRow -FreezeTopRow -TableName 'PivotLikeTbl' -TableStyle Medium9

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath

        $pivotWs = $pkg.Workbook.Worksheets['PivotLike']
        if ($pivotWs) {
            for ($r = 2; $r -le $pivotWs.Dimension.End.Row; $r++) {
                $countVal = [string]$pivotWs.Cells[$r,2].Value
                $sheetName = [string]$pivotWs.Cells[$r,3].Value
                $pivotWs.Cells[$r,2].Formula = "HYPERLINK(""#'$sheetName'!A1"",""$countVal"")"
                $pivotWs.Cells[$r,2].Style.Font.UnderLine = $true
                $pivotWs.Cells[$r,2].Style.Font.Color.SetColor([System.Drawing.Color]::Blue)
            }
            $pivotWs.Column(3).Hidden = $true
            $pivotWs.Cells.AutoFitColumns(12, 45)
        }

        foreach ($sheetName in @('Dashboard','Summary','WeeklyReport')) {
            $ws = $pkg.Workbook.Worksheets[$sheetName]
            if ($ws) {
                if ($sheetName -eq 'WeeklyReport') { Apply-WorksheetStatusColors -ws $ws -WeeklyMetrics }
                else { Apply-WorksheetStatusColors -ws $ws }
                $ws.Cells.AutoFitColumns(12,45)
            }
        }

        foreach ($entry in $detailMap.GetEnumerator()) {
            $detailWs = $pkg.Workbook.Worksheets[$entry.Value.Sheet]
            if ($detailWs) {
                Apply-WorksheetStatusColors -ws $detailWs
                $detailWs.Cells.AutoFitColumns(12,45)
            }
        }

        $pkg.Save()
    } catch {
    } finally {
        Kill-ExcelPackage $pkg
    }
}

function Set-WorksheetOrder ($FilePath) {
    if (!(Test-Path $FilePath)) { return }
    $desired = @("PivotLike","Summary","WeeklyReport","Download Dataset from Tableau","Dashboard")
    Start-Sleep -Milliseconds 250
    $p = $null
    try {
        $p = Open-ExcelPackage $FilePath
        foreach ($name in $desired) {
            $ws = $p.Workbook.Worksheets[$name]
            if ($null -ne $ws) { $p.Workbook.Worksheets.MoveToStart($name) }
        }
        $p.Save()
    } catch { } finally {
        if ($null -ne $p) { try { $p.Dispose() } catch {} }
        [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
    }
}

function Get-WindowsTimeZone ($tzInput) {
    $tzMap = @{
        'IST'='India Standard Time';'EST'='Eastern Standard Time';'EDT'='Eastern Standard Time';
        'PST'='Pacific Standard Time';'PDT'='Pacific Standard Time';'CST'='Central Standard Time';
        'CDT'='Central Standard Time';'MST'='Mountain Standard Time';'MDT'='Mountain Standard Time';
        'GMT'='GMT Standard Time';'BST'='GMT Standard Time';'UTC'='UTC';
        'CET'='Central Europe Standard Time';'CEST'='Central Europe Standard Time';
        'GST'='Arabian Standard Time';'SGT'='Singapore Standard Time';
        'AEST'='AUS Eastern Standard Time';'JST'='Tokyo Standard Time';'CST_CHINA'='China Standard Time'
    }
    $cleanInput = $tzInput.Trim()
    if ($tzMap.ContainsKey($cleanInput.ToUpper())) { return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzMap[$cleanInput.ToUpper()]) }
    else { return [System.TimeZoneInfo]::FindSystemTimeZoneById($cleanInput) }
}

function Get-TZAbbrev ($tzId) {
    $abbrevMap = @{
        'India Standard Time'='IST';'Eastern Standard Time'='EST';'Pacific Standard Time'='PST';
        'Central Standard Time'='CST';'Mountain Standard Time'='MST';'GMT Standard Time'='GMT';
        'UTC'='UTC';'Central Europe Standard Time'='CET';'Arabian Standard Time'='GST';
        'Singapore Standard Time'='SGT';'AUS Eastern Standard Time'='AEST';'Tokyo Standard Time'='JST';
        'China Standard Time'='CST'
    }
    if ($abbrevMap.ContainsKey($tzId)) { return $abbrevMap[$tzId] }
    return $tzId
}

function Test-TSOutputValid ($OutputText) {
    $result = @{ Passed = $false; Reason = "" }
    $softDistDeleted = $OutputText -match "SoftwareDistribution folder deleted successfully"
    $wuServiceOk     = $OutputText -match "Windows Update service set to"
    $sessionClosed   = $OutputText -match "Remote session closed"
    $connFailed      = $OutputText -match "Failed to connect" -or $OutputText -match "WinRM cannot"
    $onlyAttempted   = ($OutputText -match "Attempting to create remote session") -and -not $sessionClosed
    if     ($connFailed)           { $result.Reason = "Remote session failed - WinRM/connectivity error" }
    elseif ($onlyAttempted)        { $result.Reason = "Session opened but maintenance steps did not complete" }
    elseif (-not $softDistDeleted) { $result.Reason = "SoftwareDistribution folder was NOT deleted" }
    elseif (-not $wuServiceOk)     { $result.Reason = "Windows Update service was not re-enabled correctly" }
    elseif (-not $sessionClosed)   { $result.Reason = "Script did not reach a clean completion" }
    else   { $result.Passed = $true; $result.Reason = "All key steps verified in output" }
    return $result
}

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
            $ccm = Invoke-WmiMethod -Namespace "ROOT\ccm\ClientSDK" -Class "CCM_ClientUtilities" -Name "DetermineIfRebootPending" -ComputerName $ComputerName -ErrorAction Stop
            if ($ccm.IsHardRebootPending -or $ccm.RebootPending) { $pending = $true }
        } catch {}
        try {
            $os = Get-CimInstance Win32_OperatingSystem -ComputerName $ComputerName -ErrorAction Stop
            $span = (Get-Date) - $os.LastBootUpTime
            $result.UptimeDays = $span.Days
            $result.UptimeStr  = "{0} days, {1} hours, {2} minutes" -f $span.Days, $span.Hours, $span.Minutes
        } catch { $result.UptimeDays = -1; $result.UptimeStr = "Could not retrieve uptime" }
    } catch { $result.Status = "Unknown (WMI Error)"; return $result }
    if ($pending) { $result.Status = "Reboot Pending" }
    elseif ($result.UptimeDays -ge 30) { $result.Status = "Reboot Recommended - High Uptime" }
    else { $result.Status = "Reboot Not Pending" }
    return $result
}

function Find-ControlMapping {
    param([string]$DescriptionText, [array]$ControlMap)
    if ([string]::IsNullOrWhiteSpace($DescriptionText) -or -not $ControlMap) { return $null }
    $t1 = $ControlMap | Where-Object { $_."Control Description" -eq $DescriptionText }
    if ($t1) { return $t1 }
    function Normalize-Str ([string]$s) { return ($s.ToLower() -replace '[^\w\s]', ' ' -replace '\s+', ' ').Trim() }
    $normDesc = Normalize-Str $DescriptionText
    $t2 = $ControlMap | Where-Object { (Normalize-Str $_."Control Description") -eq $normDesc }
    if ($t2) { return $t2 }
    $d = $DescriptionText.ToLower(); $scores = @{}
    foreach ($ctrl in $ControlMap) {
        $cLow = [string]$ctrl."Control Description".ToLower(); $score = 0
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
        $bestKey = ($scores.GetEnumerator() | Sort-Object { $_.Value.Score } -Descending | Select-Object -First 1).Key
        if ($scores[$bestKey].Score -ge 2) { return @($scores[$bestKey].Ctrl) }
    }
    return $null
}

function Build-WorkNotes {
    param($Hostname, $TSResult, $ExecStatus, $Ping, $Uptime, $FullOutput)
    $dateStamp = Get-Date -Format "dd MMM yyyy, HH:mm"
    $divider   = "-" * 45
    $header    = "Date: $dateStamp`n$divider`nHostname : $Hostname`n"
    if ($TSResult -eq "Skipped" -and $Ping -eq "Offline") {
        return "$header`n- Host was offline at the time of this run.`n- No remote session was opened and no changes were made.`n- Action needed: Confirm device is powered on and reachable, then re-run."
    }
    if ($TSResult -eq "Skipped" -and $Ping -ne "Offline") {
        $priorCycle = ""; if ($ExecStatus -match "previous run \(([^)]+)\)") { $priorCycle = " ($($Matches[1]))" }
        return "$header`n- Already patched successfully in a previous run$priorCycle.`n- Skipped to avoid running maintenance twice.`n- No changes were made during this run."
    }
    if ($TSResult -eq "Failed") {
        $reason = if ($ExecStatus -match "WinRM|connectivity") { "- WinRM connection failed -- firewall or WinRM not configured." }
        elseif ($ExecStatus -match "SoftwareDistribution") { "- SoftwareDistribution folder could not be deleted -- files locked." }
        elseif ($ExecStatus -match "Windows Update service") { "- Windows Update service could not be re-enabled." }
        elseif ($ExecStatus -match "steps did not complete") { "- Session opened but maintenance steps did not complete." }
        else { "- Maintenance failed: $ExecStatus" }
        return "$header`n$reason`n- No confirmed changes were made.`n- Re-attempt once the issue is resolved."
    }
    $gpDetail = if ($FullOutput -match "Deleted file:") { "- Removed stale policy files from GroupPolicy\Machine folder." }
    elseif ($FullOutput -match "No files older than 14 days") { "- GroupPolicy\Machine folder checked -- no stale files." }
    else { "- GroupPolicy\Machine folder was checked." }
    $retryMatches = @([regex]::Matches($FullOutput, "Attempt #(\d+) to stop"))
    $retryCount = if ($retryMatches.Count -gt 0) { [int]$retryMatches[$retryMatches.Count - 1].Groups[1].Value } else { 1 }
    $sdDetail = if ($retryCount -gt 1) { "- Deleted SoftwareDistribution folder -- required $retryCount attempts." }
    else { "- Deleted C:\Windows\SoftwareDistribution cleanly on first attempt." }
    $uptimeLine = if ($Uptime -and $Uptime -ne "Unavailable") { $Uptime } else {
        $m = [regex]::Match($FullOutput, "System uptime:\s*(.+)"); if ($m.Success) { $m.Groups[1].Value.Trim() } else { "Not available" }
    }
    return "$header`n$gpDetail`n- Triggered SCCM Software Update Scan Cycle and Deployment Evaluation Cycle.`n- Stopped and disabled wuauserv.`n$sdDetail`n- Re-enabled wuauserv with Automatic startup and restarted it.`n- Remote session disconnected cleanly.`n- System uptime: $uptimeLine"
}

function Archive-MonthlyDashboard {
    if (!(Test-Path $global:MasterDashboard)) { return }
    try {
        $dashData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
        if (!$dashData -or @($dashData).Count -eq 0) { return }
        $latestCycle = $dashData | Where-Object { $_."Run Cycle" } | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
        if (!$latestCycle -or $latestCycle -notmatch "^(\d{8})") { return }
        $cycleDate = [datetime]::ParseExact($Matches[1], "yyyyMMdd", $null); $now = Get-Date
        if ($cycleDate.Year -lt $now.Year -or ($cycleDate.Year -eq $now.Year -and $cycleDate.Month -lt $now.Month)) {
            $archiveName = "Master_Dashboard_$($cycleDate.ToString('MMMyyyy')).xlsx"
            if (!(Test-Path $global:ArchivePath)) { New-Item $global:ArchivePath -ItemType Directory -Force | Out-Null }
            Move-Item $global:MasterDashboard (Join-Path $global:ArchivePath $archiveName) -Force
            Write-Host "  [Archive] Previous month archived as: $archiveName" -ForegroundColor Cyan
            $OrderedCols = @("Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd","Ping Status","TS Result","Reboot Status","Execution Status","Terminal Output","Control Status Summary","TS Summary","Uptime","Timestamp","Remarks")
            $blankRow = New-Object PSCustomObject
            foreach ($col in $OrderedCols) { $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value "" }
            @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow
            $pkg = $null
            try { $pkg = Open-ExcelPackage $global:MasterDashboard; $ws = $pkg.Workbook.Worksheets["Dashboard"]
                if ($ws -and $ws.Dimension -and $ws.Dimension.End.Row -gt 1) { $ws.DeleteRow(2, $ws.Dimension.End.Row - 1) }; $pkg.Save()
            } catch {} finally { if ($pkg) { $pkg.Dispose() }; [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers() }
            Write-Host "  [Archive] Fresh dashboard created for $($now.ToString('MMMM yyyy'))." -ForegroundColor Green
        }
    } catch { Write-ErrorLog "Monthly archive check failed: $($_.Exception.Message)" }
}


# ==============================================================================
# STARTUP ACTIONS
# ==============================================================================

$global:ControlMap = @()
if (Test-Path $global:ControlMapping) { $global:ControlMap = Import-Excel $global:ControlMapping }

if (!(Test-Path $global:MasterDashboard)) {
    Write-Host "  [i] Creating blank Master Dashboard for first run..." -ForegroundColor Cyan
    $firstRunCols = @("Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd","Ping Status","TS Result","Reboot Status","Execution Status","Terminal Output","Control Status Summary","TS Summary","Uptime","Timestamp","Remarks")
    $blankRow = New-Object PSCustomObject
    foreach ($col in $firstRunCols) { $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value "" }
    @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow
    $initPkg = $null
    try { $initPkg = Open-ExcelPackage $global:MasterDashboard; $initWs = $initPkg.Workbook.Worksheets["Dashboard"]
        if ($initWs -and $initWs.Dimension -and $initWs.Dimension.End.Row -gt 1) { $initWs.DeleteRow(2, $initWs.Dimension.End.Row - 1) }; $initPkg.Save()
    } catch {} finally { if ($initPkg) { $initPkg.Dispose() }; [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers() }
    Write-Host "  [i] Blank Master Dashboard created." -ForegroundColor Green
}

Archive-MonthlyDashboard


# ==============================================================================
# MAIN MENU LOOP
# ==============================================================================
while ($true) {

    Clear-Host
    $tzObj    = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = Get-TZAbbrev $tzObj.Id

    Write-Host "=== Windows Patch Remediation Tool v4.6.0 ===" -ForegroundColor Cyan
    Write-Host ""
    if ($global:LastError) { Write-Host "  [!] LAST ERROR: $global:LastError" -ForegroundColor Red; Write-Host "" }

    Write-Host "  1 - Extract Hostnames          " -NoNewline; Write-Host "(Parse incidents and map CSEC controls)"                 -ForegroundColor DarkGray
    Write-Host "  2 - Ping Hosts                 " -NoNewline; Write-Host "(Check which systems are currently online)"              -ForegroundColor DarkGray
    Write-Host "  3 - Full Run                   " -NoNewline; Write-Host "(Recommended: Extract, Ping, TS, Rename & Refresh, Save)"-ForegroundColor DarkGray
    Write-Host "  4 - TS Execution (Batch)       " -NoNewline; Write-Host "(Run patching script on all online hosts)"               -ForegroundColor DarkGray
    Write-Host "  5 - TS Execution (Single Host) " -NoNewline; Write-Host "(Enter hostname, run TS, update dashboard)"              -ForegroundColor DarkGray
    Write-Host "  6 - Auto-Rename & Refresh      " -NoNewline; Write-Host "(Rename extracts, verify controls, update dashboard)"    -ForegroundColor DarkGray
    Write-Host "  7 - Weekly Report              " -NoNewline; Write-Host "(Generate summary stats -- newest row on top)"           -ForegroundColor DarkGray
    Write-Host "  8 - Restore Last Backup        " -NoNewline; Write-Host "(Overwrite dashboard with most recent backup)"           -ForegroundColor DarkGray
    Write-Host "  9 - Patch Automation Helper    " -NoNewline; Write-Host "(Inventory, Log Scanner, and Log Collection)"            -ForegroundColor DarkGray
    Write-Host "  0 - Exit"
    Write-Host ""

    $choice = Read-Host "Select option"
    if ($choice -notin @("1","2","3","4","5","6","7","8","9","0")) {
        Write-Host "`n  '$choice' is not valid." -ForegroundColor Yellow; Read-Host "  Press Enter..." | Out-Null; continue
    }
    if ($choice -eq "0") { Write-Host "Exiting gracefully..." -ForegroundColor Green; break }
    $RanSomething = $false


    # ==========================================================================
    # STAGE 1 -- EXTRACT HOSTNAMES
    # ==========================================================================
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames from incident export..." -ForegroundColor Cyan
        if (!(Test-Path $global:IncidentExport)) {
            Write-Host "  [!] Incident export not found: $global:IncidentExport" -ForegroundColor Red
            Write-Host "  Export from ServiceNow as Incident.xlsx and place in Input folder." -ForegroundColor Yellow
            Read-Host "  Press Enter..." | Out-Null
        } else {
            $rows = Import-Excel $global:IncidentExport; $output = @()
            foreach ($r in $rows) {
                if (!$r.Number) { continue }
                $hostname = $null; if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") { $hostname = $Matches[1].ToUpper() }
                $desc = $null; if ($r.Description -match "Description[:\s]+(.+)") { $desc = $Matches[1].Trim() }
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
                    if (-not $mappedControls) { $mappedControls = Find-ControlMapping -DescriptionText $desc -ControlMap $global:ControlMap; if ($mappedControls) { $mapTier = "T3-Keyword" } }
                }
                if ($mappedControls) {
                    if ($mapTier -ne "T1-Exact") { Write-Host "    [~] $hostname mapped via $mapTier" -ForegroundColor Yellow }

                    # Exclude server-related controls using ControlMapping details
                    $mappedControls = @(
                        $mappedControls | Where-Object {
                            -not (
                                ([string]$_."Control Description" -match '(?i)\bservers?\b') -or
                                ([string]$_."Control Name" -match '(?i)\bservers?\b')
                            )
                        }
                    )

                    if (@($mappedControls).Count -eq 0) {
                        Write-Host "    [i] $hostname excluded -- mapped control is server-related" -ForegroundColor DarkGray
                    }
                    else {
                        foreach ($m in $mappedControls) {
                            $output += [PSCustomObject]@{
                                Incident    = $r.Number
                                Hostname    = $hostname
                                Description = "$($m.'Control Description') ($($m.'Control Name'))"
                                ControlName = $m."Control Name"
                            }
                        }
                    }
                } elseif ($hostname) {
                    Write-Host "    [!] $hostname -- no mapping for: $desc" -ForegroundColor Red
                    $output += [PSCustomObject]@{ Incident=$r.Number; Hostname=$hostname; Description=$desc; ControlName=$null }
                }
            }
            if (@($output).Count -eq 0) { Write-Host "  No hostnames extracted." -ForegroundColor Yellow }
            else {
                $output | Sort-Object Hostname -Unique | Export-Excel $global:HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet -TableName "HostnamesTbl" -TableStyle Medium2
                Write-Host "  Extracted $(@($output).Count) records." -ForegroundColor Green
                $uniqueControls = @($output | Where-Object { $_.ControlName } | Select-Object -ExpandProperty ControlName -Unique | Sort-Object)
                if ($uniqueControls.Count -gt 0 -and (Test-Path $global:MasterDashboard)) {
                    try { $uniqueControls | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } | Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DatasetChecklistTbl" -TableStyle Medium2 } catch {}
                }
            }
            Write-Host "  [OK] Stage 1 complete." -ForegroundColor Green; $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 2 -- PING HOSTS
    # ==========================================================================
    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Pinging hosts..." -ForegroundColor Cyan
        if (!(Test-Path $global:HostnameFile)) { Write-Host "  [!] Run Option 1 first." -ForegroundColor Red }
        else {
            $hosts = Import-Excel $global:HostnameFile; $pingResults = @()
            foreach ($h in $hosts) {
                Write-Host -NoNewline "  Pinging $($h.Hostname)... "
                $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
                if ($alive) { Write-Host "[Online]" -ForegroundColor Green; $PS = "Online" } else { Write-Host "[Offline]" -ForegroundColor DarkGray; $PS = "Offline" }
                $pingResults += [PSCustomObject]@{ Incident=$h.Incident; Hostname=$h.Hostname; ControlName=$h.ControlName; PingStatus=$PS }
            }
            $pingResults | Export-Excel $global:PingFile -WorksheetName PingResults -AutoSize -ClearSheet -TableName "PingResultsTbl" -TableStyle Medium2
            $on = @($pingResults | Where-Object { $_.PingStatus -eq "Online" }).Count; $off = @($pingResults | Where-Object { $_.PingStatus -eq "Offline" }).Count
            Write-Host "  Done. Online: $on  Offline: $off" -ForegroundColor Green
            Write-Host "  [OK] Stage 2 complete." -ForegroundColor Green; $RanSomething = $true
        }
    }


    # ==========================================================================
    # LOAD MASTER DASHBOARD (shared by Stages 3-7)
    # ==========================================================================
    if ($choice -in @("3","4","5","6","7")) {
        $master = @()
        if (Test-Path $global:MasterDashboard) {
            try {
                $loaded = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                $master = @(@($loaded) | Where-Object { $null -ne $_ -and $null -ne $_."Run Cycle" -and [string]$_."Run Cycle" -ne "" })
                foreach ($mRow in $master) {
                    foreach ($col in @("Ctrl Stts Cd","Control Status Summary","Reboot Status","Remarks")) {
                        if ($null -eq $mRow.PSObject.Properties[$col]) { try { $mRow | Add-Member -MemberType NoteProperty -Name $col -Value "" -Force } catch {} }
                    }
                }
            } catch { $master = @() }
        } elseif ($choice -in @("5","6","7")) {
            Write-Host "  Master Dashboard not found. Run a Full Run first." -ForegroundColor Red; Read-Host "  Press Enter..." | Out-Null; continue
        }
    }


    # ==========================================================================
    # STAGE 3 -- TS EXECUTION
    # ==========================================================================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
        $targets = @()
        if ($choice -eq "5") {
            $SingleHost = (Read-Host "  Enter Target Hostname").Trim().ToUpper()
            if ([string]::IsNullOrWhiteSpace($SingleHost)) { Write-Host "  Empty hostname." -ForegroundColor Yellow; continue }
            $existingRecord = $master | Where-Object { $_.Hostname -eq $SingleHost } | Select-Object -Last 1
            $SingleInc  = if ($existingRecord -and $existingRecord.Incident) { $existingRecord.Incident } else { "" }
            $SingleCtrl = if ($existingRecord -and $existingRecord."Control Name") { $existingRecord."Control Name" } else { "" }
            Write-Host -NoNewline "  Pinging $SingleHost... "
            $alive = Test-Connection $SingleHost -Count 1 -Quiet -ErrorAction SilentlyContinue
            if ($alive) { Write-Host "[Online]" -ForegroundColor Green; $PingStat = "Online" } else { Write-Host "[Offline]" -ForegroundColor DarkGray; $PingStat = "Offline" }
            $targets = @([PSCustomObject]@{ Hostname=$SingleHost; Incident=$SingleInc; ControlName=$SingleCtrl; PingStatus=$PingStat })
        } else {
            if (!(Test-Path $global:PingFile)) { Write-Host "  Ping results not found." -ForegroundColor Yellow } else { $targets = Import-Excel $global:PingFile }
        }
        if (@($targets).Count -gt 0 -and (Test-Path $global:TSScript)) {
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            foreach ($t in $targets) {
                $Hostname=$t.Hostname; $Incident=$t.Incident; $Ping=$t.PingStatus; $ControlName=$t.ControlName
                if ($choice -ne "5") { if ($Ping -eq "Online") { Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green } else { Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray } }
                $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"; $Reboot=""; $FullOutput=""
                $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1
                if ($prevSuccess -and $choice -eq "5") {
                    Write-Host "    [i] Already patched in cycle $($prevSuccess.'Run Cycle')." -ForegroundColor Yellow
                    $force = Read-Host "    Force anyway? (Y/N)"; if ($force -match "^[Yy]") { $prevSuccess = $null }
                }
                if ($prevSuccess) { $TSResult="Skipped"; $ExecStatus="Already completed in previous run ($($prevSuccess.'Run Cycle'))"; $TerminalOutput="TS previously completed."; $Reboot=$prevSuccess."Reboot Status" }
                elseif ($Ping -eq "Offline") { $TSResult="Skipped"; $ExecStatus="Execution skipped - system offline"; $TerminalOutput="System offline."; $Reboot="Unknown" }
                else {
                    Write-Host "    Checking reboot status... " -NoNewline
                    $rebootResult = Test-PendingReboot $Hostname; $Reboot = $rebootResult.Status
                    if ($Reboot -match "Pending|High Uptime") { Write-Host $Reboot -ForegroundColor Yellow } else { Write-Host $Reboot -ForegroundColor Green }
                    try {
                        if ($choice -eq "5") {
                            Write-Host "    ---- TS Output: $Hostname ----" -ForegroundColor DarkCyan
                            $outputLines = [System.Collections.Generic.List[string]]::new()
                            & powershell.exe -ExecutionPolicy Bypass -File $global:TSScript $Hostname 2>&1 | ForEach-Object { $line=[string]$_; Write-Host "    $line"; $outputLines.Add($line) }
                            Write-Host "    ---- End TS Output ----" -ForegroundColor DarkCyan
                            $FullOutput = $outputLines -join "`n"; if (!$FullOutput) { $FullOutput = "" }
                        } else {
                            $stdout="$TempPath\$Hostname.out.txt"; $stderr="$TempPath\$Hostname.err.txt"
                            Start-Process powershell.exe -WindowStyle Hidden -ArgumentList @("-ExecutionPolicy","Bypass","-File",$global:TSScript,$Hostname) -Wait -RedirectStandardOutput $stdout -RedirectStandardError $stderr
                            $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                            if (!$FullOutput) { $FullOutput = "" }; Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        }
                        $verification = Test-TSOutputValid $FullOutput
                        if ($verification.Passed) { $TSResult="Success"; $ExecStatus="Maintenance cycle completed." } else { $TSResult="Failed"; $ExecStatus="Incomplete: $($verification.Reason)" }
                        $TerminalOutput = ($FullOutput -split "`r?`n" | Where-Object { $_ -match '\S' }) -join "`n"
                        if (-not $TerminalOutput) { $TerminalOutput = "No output." }
                        try { $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop; $span=(Get-Date)-$os.LastBootUpTime; $Uptime="{0}d {1}h {2}m" -f $span.Days,$span.Hours,$span.Minutes } catch { $Uptime="Unavailable" }
                    } catch { $TSResult="Failed"; $ExecStatus="Error: $($_.Exception.Message)"; $TerminalOutput=$_.Exception.Message }
                }
                $TSSummary = Build-WorkNotes -Hostname $Hostname -TSResult $TSResult -ExecStatus $ExecStatus -Ping $Ping -Uptime $Uptime -FullOutput $FullOutput
                $master += [PSCustomObject]@{ "Run Cycle"=$RunCycle; "Incident"=$Incident; "Hostname"=$Hostname; "Control Name"=$ControlName; "Ctrl Stts Cd"=""; "Ping Status"=$Ping; "TS Result"=$TSResult; "Reboot Status"=$Reboot; "Execution Status"=$ExecStatus; "Terminal Output"=$TerminalOutput; "Control Status Summary"=""; "TS Summary"=$TSSummary; "Uptime"=$Uptime; "Timestamp"=Get-Date; "Remarks"="" }
            }
            if ($choice -eq "5") {
                while (Test-FileLock $global:MasterDashboard) { Read-Host "  [!] Dashboard open in Excel. Close it and press Enter." }
                if (Test-Path $global:MasterDashboard) { Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force; Maintain-Backups }
                $master | Sort-Object "Run Cycle" -Descending | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DashboardTbl" -TableStyle Medium2
                $pkg=$null; try { $pkg=Open-ExcelPackage $global:MasterDashboard; $ws=$pkg.Workbook.Worksheets["Dashboard"]; if($ws){$ws.Cells.AutoFitColumns(12,50); Apply-WorksheetStatusColors -ws $ws}; $pkg.Save() } catch {} finally { Kill-ExcelPackage $pkg }
                Set-WorksheetOrder $global:MasterDashboard
            }
            Write-Host "  [OK] Stage 3 complete." -ForegroundColor Green; $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 4 -- AUTO-RENAME & CONTROL STATUS REFRESH
    # ==========================================================================
    if ($choice -in @("3","6")) {
        Write-Host "`n[STAGE 4] Auto-Renaming Extracts and Refreshing Control Status..." -ForegroundColor Cyan
        if (!(Test-Path $global:ControlDataPath)) { New-Item $global:ControlDataPath -ItemType Directory -Force | Out-Null }
        if (Test-Path $global:RawExtractsPath) {
            $rawFiles = Get-ChildItem -Path $global:RawExtractsPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }
            foreach ($file in $rawFiles) {
                try {
                    $peekData = Import-Excel $file.FullName -EndRow 20 -NoHeader -ErrorAction Stop; $foundControlName = $null
                    foreach ($row in $peekData) { foreach ($prop in $row.PSObject.Properties) { $match = [regex]::Match([string]$prop.Value, "(?i)CSEC[\.\-][A-Z0-9\.\-]+"); if ($match.Success) { $foundControlName = ($match.Value.TrimEnd('.-')) -replace '[\\\/\:\*\?\"<>\|]',''; break } }; if ($foundControlName) { break } }
                    if ($foundControlName) { Move-Item -Path $file.FullName -Destination (Join-Path $global:ControlDataPath "$foundControlName.xlsx") -Force; Write-Host "    [+] $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green }
                } catch { Write-ErrorLog "Rename failed for $($file.Name): $($_.Exception.Message)" }
            }
        }
        # Download Dataset Checklist
        if (Test-Path $global:MasterDashboard) {
            try {
                $sheet2Data = Import-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ErrorAction SilentlyContinue
                if ($sheet2Data) {
                    $missingFiles = @(); foreach ($s2row in $sheet2Data) { $cc=[string]$s2row."Control Name"; if (![string]::IsNullOrWhiteSpace($cc) -and !(Test-Path (Join-Path $global:ControlDataPath "$cc.xlsx"))) { $missingFiles += $cc } }
                    if ($missingFiles.Count -gt 0) { Write-Host "  [!] Missing files:" -ForegroundColor Yellow; foreach ($mc in $missingFiles) { Write-Host "      [ ] $mc.xlsx" -ForegroundColor Red } }
                    else { Write-Host "  [OK] All dataset files present." -ForegroundColor Green }
                }
            } catch {}
        }
        # Control Status Refresh
        $RefreshCycle = if ($choice -eq "6") { $null } else { $RunCycle }
        $DatasetCache = @{}
        $currentRows = if ($null -eq $RefreshCycle) { $master | Where-Object { $_."Hostname" } } else { $master | Where-Object { $_."Run Cycle" -eq $RefreshCycle } }
        foreach ($row in $currentRows) {
            $masterHost = ([string]$row.Hostname).Trim().ToUpper(); if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
            $controlName = $row."Control Name"; if (-not $controlName) { continue }
            if (-not $DatasetCache.ContainsKey($controlName)) {
                $ctrlFile = Join-Path $global:ControlDataPath "$controlName.xlsx"
                if (Test-Path $ctrlFile) {
                    try {
                        $tempData = Import-Excel $ctrlFile; if ($tempData -and (($tempData[0].PSObject.Properties.Name -join "|") -notmatch "(?i)Computer|Host|OS Build|Ctrl")) { $tempData = Import-Excel $ctrlFile -StartRow 2 }
                        $hostCol=$null; $colNames=$tempData[0].PSObject.Properties.Name
                        foreach ($p in $colNames) { if ($p.Trim() -match "(?i)^(Computer Name|ComputerName|Hostname|Host Name)$") { $hostCol=$p; break } }
                        if (-not $hostCol) { foreach ($p in $colNames) { if ($p -match "(?i)computer" -or ($p -match "(?i)host" -and $p -match "(?i)name")) { $hostCol=$p; break } } }
                        $fastLookup=@{}; if ($hostCol) { foreach ($record in $tempData) { $val=[string]$record.$hostCol; if ($val) { $fastLookup[$val.Trim().ToUpper()]=$record } } }
                        $DatasetCache[$controlName]=$fastLookup
                    } catch { $DatasetCache[$controlName]=@{} }
                } else { $DatasetCache[$controlName]=@{} }
            }
            $cacheEntry=$DatasetCache[$controlName]; $hitRecord=if($null -ne $cacheEntry){$cacheEntry[$masterHost]}else{$null}
            if ($hitRecord) {
                $sumCtrlStt=""; $sumLstHrt=""; $sumOsBuild=""
                foreach ($p in $hitRecord.PSObject.Properties) { $cn=$p.Name.Trim(); if($cn -match "(?i)Ctrl Stts"){$sumCtrlStt=[string]$p.Value}; if($cn -match "(?i)Lst Hrt Bt"){$sumLstHrt=[string]$p.Value}; if($cn -match "(?i)OS Build"){$sumOsBuild=[string]$p.Value} }
                $row."Ctrl Stts Cd"=$sumCtrlStt; $row."Control Status Summary"="Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
            }
        }
        Write-Host "  [OK] Stage 4 complete." -ForegroundColor Green; $RanSomething = $true
    }


    # ==========================================================================
    # STAGE 5 -- SAVE MASTER DASHBOARD
    # ==========================================================================
    if ($choice -in @("3","4","6")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan
        while (Test-FileLock $global:MasterDashboard) { Read-Host "  [!] Dashboard open in Excel. Close it and press Enter." }
        if (Test-Path $global:MasterDashboard) { Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force; Maintain-Backups }
        $master | Sort-Object "Run Cycle" -Descending | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DashboardTbl" -TableStyle Medium2
        $pkg=$null
        try { $pkg=Open-ExcelPackage $global:MasterDashboard; $ws=$pkg.Workbook.Worksheets["Dashboard"]
            if ($ws) { $ws.Cells.AutoFitColumns(12,50); for($r=2;$r -le $ws.Dimension.End.Row;$r++){$ws.Row($r).Height=15;$ws.Row($r).CustomHeight=$true}; $ws.Cells[$ws.Dimension.Address].Style.WrapText=$true; Apply-WorksheetStatusColors -ws $ws; $pkg.Save() }
        } catch { Write-Warning "Formatting failed: $_" } finally { Kill-ExcelPackage $pkg }
        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        $ctrlsInMaster = @($master | Where-Object { $_."Control Name" } | Select-Object -ExpandProperty "Control Name" -Unique | Sort-Object)
        if ($ctrlsInMaster.Count -gt 0) { try { $ctrlsInMaster | ForEach-Object { [PSCustomObject]@{ "Control Name"=$_ } } | Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DatasetChecklistTbl" -TableStyle Medium2 } catch {} }
        Set-WorksheetOrder $global:MasterDashboard
        Write-Host "  [OK] Stage 5 complete." -ForegroundColor Green; $RanSomething = $true
    }


    # ==========================================================================
    # STAGE 6 -- WEEKLY REPORT
    # ==========================================================================
    if ($choice -eq "7") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan
        while (Test-FileLock $global:MasterDashboard) { Read-Host "  [!] Dashboard open. Close it and press Enter." }
        $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
        $currentData    = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }
        if (-not $latestRunCycle -or @($currentData).Count -eq 0) { Write-Host "  No data found." -ForegroundColor Yellow }
        else {
            $totalIncidents=$(@($currentData).Count); $onlineCount=@($currentData|Where-Object{$_."Ping Status" -eq "Online"}).Count
            $offlineCount=@($currentData|Where-Object{$_."Ping Status" -eq "Offline"}).Count; $successCount=@($currentData|Where-Object{$_."TS Result" -eq "Success"}).Count
            $failedCount=@($currentData|Where-Object{$_."TS Result" -eq "Failed"}).Count; $skippedCount=@($currentData|Where-Object{$_."TS Result" -eq "Skipped"}).Count
            $prevCompletedCount=@($currentData|Where-Object{$_."Execution Status" -match "previous run"}).Count
            $resolvedAndGreen=@($currentData|Where-Object{$_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN"}).Count
            $redCount=@($currentData|Where-Object{$_."Ctrl Stts Cd" -match "(?i)RED"}).Count; $greenCount=@($currentData|Where-Object{$_."Ctrl Stts Cd" -match "(?i)GREEN"}).Count
            $pendingReboot=@($currentData|Where-Object{$_."Reboot Status" -eq "Reboot Pending"}).Count
            $offlineRatePct=if($totalIncidents -gt 0){[math]::Round(($offlineCount/$totalIncidents)*100,1)}else{0}
            $resolutionRatePct=if($totalIncidents -gt 0){[math]::Round(($resolvedAndGreen/$totalIncidents)*100,1)}else{0}
            $successRatePct=if($onlineCount -gt 0){[math]::Round(($successCount/$onlineCount)*100,1)}else{0}
            $controlsAffected=($currentData|Where-Object{$_."Control Name"}|Select-Object -ExpandProperty "Control Name" -Unique|Sort-Object) -join ", "

            $Report = [PSCustomObject]@{
                "Report Generated On"="$(Get-Date -Format 'yyyy-MM-dd HH:mm')"; "Run Cycle"=$latestRunCycle; "Total Tickets"=$totalIncidents
                "Online"=$onlineCount; "Offline"=$offlineCount; "Offline Rate %"=$offlineRatePct
                "TS Success"=$successCount; "TS Failed"=$failedCount; "Skipped (Offline)"=($skippedCount-$prevCompletedCount); "Skipped (Prev. Completed)"=$prevCompletedCount
                "Success Rate % (of Online)"=$successRatePct; "Ctrl GREEN"=$greenCount; "Ctrl RED"=$redCount
                "Reboot Pending"=$pendingReboot; "FULLY RESOLVED (Success + GREEN)"=$resolvedAndGreen; "Resolution Rate %"=$resolutionRatePct; "Controls Affected"=$controlsAffected
            }
            $existingRep = Import-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ErrorAction SilentlyContinue
            $finalRep = if (@($existingRep).Count -gt 0) { @($Report)+@($existingRep) } else { @($Report) }
            $finalRep | Export-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "WeeklyReportTbl" -TableStyle Medium9
            $pkg=$null; try { $pkg=Open-ExcelPackage $global:MasterDashboard; $ws=$pkg.Workbook.Worksheets["WeeklyReport"]; if($ws){$ws.Cells.AutoFitColumns(15,45); Apply-WorksheetStatusColors -ws $ws -WeeklyMetrics; $pkg.Save()} } catch {} finally { Kill-ExcelPackage $pkg }

            # Summary sheet
            try {
                if (@($master).Count -gt 0) {
                    $summaryRows = $master | Where-Object { $_."Hostname" -and $_."Control Name" } | Group-Object "Hostname" | ForEach-Object {
                        $grp=$_.Group|Sort-Object "Run Cycle" -Descending; $latest=$grp|Select-Object -First 1; $earliest=$grp|Select-Object -Last 1
                        $consecFail=0; foreach($g in $grp){if($g."TS Result" -eq "Failed"){$consecFail++}else{break}}
                        [PSCustomObject]@{ "Control Name"=$latest."Control Name"; "Hostname"=$latest."Hostname"; "Ctrl Stts Cd"=$latest."Ctrl Stts Cd"; "TS Result"=$latest."TS Result"; "Ping Status"=$latest."Ping Status"; "Reboot Status"=$latest."Reboot Status"; "Total Runs"=@($grp).Count; "First Seen"=$earliest."Run Cycle"; "Last Seen"=$latest."Run Cycle"; "Consecutive Failures"=$consecFail }
                    } | Sort-Object "Control Name","Hostname"
                    if (@($summaryRows).Count -gt 0) {
                        $summaryRows | Export-Excel $global:MasterDashboard -WorksheetName "Summary" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "SummaryTbl" -TableStyle Medium2
                    }
                }
            } catch { Write-ErrorLog "Summary rebuild failed: $($_.Exception.Message)" }

            Add-PivotLikeSummaryAndDetails -FilePath $global:MasterDashboard -CurrentData $currentData
            Set-WorksheetOrder $global:MasterDashboard
            Write-Host "  Weekly Report updated. Resolved: $resolvedAndGreen / $totalIncidents" -ForegroundColor Green
            Write-Host "  [OK] Stage 6 complete." -ForegroundColor Green; $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 7 -- RESTORE LAST BACKUP
    # ==========================================================================
    if ($choice -eq "8") {
        Write-Host "`n[STAGE 7] Restoring last backup..." -ForegroundColor Cyan
        if (!(Test-Path $global:BackupPath)) { Write-Host "  Backup folder does not exist." -ForegroundColor Yellow }
        else {
            $lastBackup = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($lastBackup) { Copy-Item $lastBackup.FullName -Destination $global:MasterDashboard -Force; Write-Host "  Restored: $($lastBackup.Name)" -ForegroundColor Green; $RanSomething=$true }
            else { Write-Host "  No backup files found." -ForegroundColor Yellow }
        }
    }


    # ==========================================================================
    # OPTION 9 -- PATCH AUTOMATION HELPER TOOL
    # ==========================================================================
    if ($choice -eq "9") {
        while ($true) {
            Clear-Host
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
            Write-Host "  5  - Log Scanner                    " -NoNewline; Write-Host "(Scan patch logs for SCCM/WU/CBS errors + collect)"    -ForegroundColor DarkGray
            Write-Host "       5a - Single Host"                                                                                              -ForegroundColor DarkGray
            Write-Host "       5b - Batch RED + Failed (current cycle)"                                                                       -ForegroundColor DarkGray
            Write-Host "       5c - Smart Scan (consecutive failures, Success+RED)"                                                           -ForegroundColor DarkGray
            Write-Host "  6  - Collect SCCM Logs (Backup)     " -NoNewline; Write-Host "(Copy patch logs without scanning)"                   -ForegroundColor DarkGray
            Write-Host "       6a - Single Host"                                                                                              -ForegroundColor DarkGray
            Write-Host "       6b - Batch RED Hosts (from Dashboard)"                                                                         -ForegroundColor DarkGray
            Write-Host "  0  - Back to Main Menu"
            Write-Host ""

            $subChoice = Read-Host "Select option"
            if ($subChoice -notin @("1","2","3","4","4a","4b","5","5a","5b","5c","6","6a","6b","0")) {
                Write-Host "`n  '$subChoice' is not valid." -ForegroundColor Yellow; Read-Host "  Press Enter..." | Out-Null; continue
            }
            if ($subChoice -eq "0") { break }
            $RanSomething = $false


            # ------------------------------------------------------------------
            # HELPER 1 -- CONFIGURE TIME ZONE
            # ------------------------------------------------------------------
            if ($subChoice -eq "1") {
                Write-Host "`n[HELPER] Changing target time zone..." -ForegroundColor Cyan
                Write-Host "  Current: $global:TargetTZ" -ForegroundColor DarkGray
                Write-Host "  Accepts: IST / EST / CST / PST / UTC / GMT / CET / SGT / AEST / JST" -ForegroundColor DarkGray
                $newTZ = Read-Host "`n  Enter new Time Zone (or Enter to cancel)"
                if (![string]::IsNullOrWhiteSpace($newTZ)) {
                    try { $check = Get-WindowsTimeZone $newTZ; Set-ConfigVariable "TargetTZ" $check.Id; $global:TargetTZ=$check.Id; Write-Host "  [OK] Saved: $($check.Id)" -ForegroundColor Green; $RanSomething=$true }
                    catch { Write-Host "  '$newTZ' not recognised." -ForegroundColor Red }
                }
            }


            # ------------------------------------------------------------------
            # HELPER 2 & 3 -- EXTRACTION ENGINE
            # ------------------------------------------------------------------
            if ($subChoice -in @("2","3")) {
                Clear-Host; Write-Host "=== Patch Automation Helper Tool ===" -ForegroundColor Cyan; Write-Host ""
                Write-Host "[HELPER] Running extraction engine..." -ForegroundColor Magenta

                $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
                $siteCodeRegionMap  = @{}; $inventoryData = @(); $seenKeys = New-Object System.Collections.Generic.HashSet[string]

                if ($subChoice -eq "2" -and (Test-Path $global:SiteCodeRegionFile)) {
                    try { $scrData = Import-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ErrorAction SilentlyContinue
                        foreach ($r in $scrData) { $sc=[string]$r."Site Code"; if(![string]::IsNullOrWhiteSpace($sc)){$siteCodeRegionMap[$sc.Trim().ToUpper()]=@{Region=[string]$r."Region";City=[string]$r."City"}} }
                    } catch {}
                }

                $files = Get-ChildItem -Path $global:ControlDataPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }
                $totalFiles = $files.Count; $counter = 1

                foreach ($file in $files) {
                    Write-Progress -Activity "Extracting Data" -Status "Processing: $($file.Name)" -PercentComplete (($counter/($totalFiles+1))*100)
                    try {
                        $headerRow=0; $huntData=Import-Excel $file.FullName -EndRow 15 -NoHeader -ErrorAction SilentlyContinue; $rIdx=1
                        if ($huntData) { foreach ($row in $huntData) { if(($row.PSObject.Properties.Value -join " ") -match "(?i)Site\s*Code|(Computer|Host)\s*Name"){$headerRow=$rIdx;break}; $rIdx++ } }
                        if ($headerRow -gt 0) {
                            $DatasetName=$file.BaseName; $allData=Import-Excel $file.FullName -StartRow $headerRow -ErrorAction Stop
                            $neededCols = $allData[0].PSObject.Properties.Name | Where-Object { $_ -match "(?i)(Site\s*Code|Region|(Computer|Host)\s*Name|Lst\s*Hrt\s*Bt|Last\s*Heartbeat)" }
                            $data = $allData | Select-Object $neededCols
                            foreach ($row in $data) {
							$sc=""; $reg=""; $compName=""; $rawHbtStr=""
                                foreach ($prop in $row.PSObject.Properties) {
                                    $colName=$prop.Name.Trim(); $val=[string]$prop.Value
                                    if ($colName -match "(?i)Site\s*Code")            { $sc=$val }
                                    if ($colName -match "(?i)Region")                 { $reg=$val }
                                    if ($colName -match "(?i)(Computer|Host)\s*Name")  { $compName=$val }
                                    if ($colName -match "(?i)Lst\s*Hrt\s*Bt|Last\s*Heartbeat") {
                                        $rawHbtStr = if ($prop.Value -is [double]) { [datetime]::FromOADate($prop.Value).ToString() } else { $val }
                                    }
                                }
                                if (![string]::IsNullOrWhiteSpace($sc)) {
                                    $cleanSc=$sc.Trim().ToUpper(); [void]$allUniqueSiteCodes.Add($cleanSc)
                                    if (![string]::IsNullOrWhiteSpace($reg) -and -not $siteCodeRegionMap.ContainsKey($cleanSc)) { $siteCodeRegionMap[$cleanSc]=$reg.Trim() }
                                }
                                if (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc)) {
                                    $safeSc  = if ([string]::IsNullOrWhiteSpace($sc))       { "UNKNOWN" } else { $sc.Trim().ToUpper() }
                                    $safeComp= if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST" } else { $compName.Trim() }
                                    $uniqueKey="$DatasetName|$safeSc|$safeComp"
                                    if (-not $seenKeys.Contains($uniqueKey)) {
                                        [void]$seenKeys.Add($uniqueKey)
                                        $finalReg = if ($siteCodeRegionMap.ContainsKey($safeSc)) {
                                            if ($siteCodeRegionMap[$safeSc] -is [hashtable]) { $siteCodeRegionMap[$safeSc].Region } else { $siteCodeRegionMap[$safeSc] }
                                        } else { $reg }
                                        $finalCity = if ($siteCodeRegionMap.ContainsKey($safeSc) -and $siteCodeRegionMap[$safeSc] -is [hashtable]) { $siteCodeRegionMap[$safeSc].City } else { "" }
                                        $inventoryData += [PSCustomObject]@{ "Dataset Name"=$DatasetName; "Site Code"=$safeSc; "Computer Name"=$safeComp; "Heartbeat Datetime (UTC)"=$rawHbtStr; "Region"=$finalReg; "City"=$finalCity }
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
                    if (Test-Path $global:SiteCodeRegionFile) {
                        try { Copy-Item $global:SiteCodeRegionFile "$global:BackupPath\SiteCodeAndRegion_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force } catch {}
                    }
                    $existingMap=@{}; $existingData=@()
                    if (Test-Path $global:SiteCodeRegionFile) {
                        try { $existingData=Import-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ErrorAction SilentlyContinue
                            foreach ($row in $existingData) { $k=[string]$row."Site Code"; if(![string]::IsNullOrWhiteSpace($k)){$existingMap[$k.Trim().ToUpper()]=[string]$row."Region"} }
                        } catch {}
                    }
                    $newRows=@(); $discrepancyRows=@(); $timestampStr="$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') ($tzAbbrev)"
                    foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
                        $newReg=$siteCodeRegionMap[$sc]
                        if (-not $existingMap.ContainsKey($sc)) { $newRows += [PSCustomObject]@{ "Site Code"=$sc; "Region"=$newReg; "City"="" } }
                        else { $oldReg=$existingMap[$sc]; if(![string]::IsNullOrWhiteSpace($newReg) -and $oldReg -ne $newReg) { $discrepancyRows += [PSCustomObject]@{ "Site Code"=$sc; "Old Region"=$oldReg; "New Region"=$newReg; "Timestamp"=$timestampStr } } }
                    }
                    if ($newRows.Count -gt 0) {
                        (@($existingData)+@($newRows)) | Export-Excel $global:SiteCodeRegionFile -WorksheetName "SiteCode&Region" -ClearSheet -BoldTopRow -FreezeTopRow
                        Write-Host "  Added $($newRows.Count) new site code(s)." -ForegroundColor Green
                    } else { Write-Host "  No new site codes found." -ForegroundColor DarkGray }
                    if ($discrepancyRows.Count -gt 0) {
                        $discrepancyRows | Export-Excel $global:SiteCodeRegionFile -WorksheetName "Discrepancy_History" -Append -BoldTopRow -FreezeTopRow
                        Write-Host "  Logged $($discrepancyRows.Count) discrepancy/ies." -ForegroundColor Yellow
                    }
                    $pkg=$null; try { $pkg=Open-ExcelPackage $global:SiteCodeRegionFile
                        foreach($sn in @("SiteCode&Region","Discrepancy_History")){$ws=$pkg.Workbook.Worksheets[$sn];if($ws){$ws.Cells.AutoFitColumns(12,50)}}
                        $pkg.Workbook.Worksheets.MoveToStart("SiteCode&Region")
                    } catch {} finally { Kill-ExcelPackage $pkg }
                    Write-Host "  [OK] Extract Site Code & Region complete." -ForegroundColor Green
                }

                # HELPER 3 -- UNIFIED INVENTORY
                if ($subChoice -eq "3") {
                    Write-Host "`n[HELPER] Rebuilding Unified Inventory..." -ForegroundColor Cyan
                    if (@($inventoryData).Count -gt 0) {
                        $inventoryData | Export-Excel $global:UnifiedInventoryFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
                        $pkg=$null; try { $pkg=Open-ExcelPackage $global:UnifiedInventoryFile; $ws=$pkg.Workbook.Worksheets["Unified Inventory"]; if($ws){$ws.Cells.AutoFitColumns(12,50)} } catch {} finally { Kill-ExcelPackage $pkg }
                        Write-Host "  Rebuilt: $(@($inventoryData).Count) records from $totalFiles files." -ForegroundColor Green
                    } else { Write-Host "  No data found." -ForegroundColor Yellow }
                    Write-Host "  [OK] Build Unified Inventory complete." -ForegroundColor Green
                }
                $RanSomething = $true
            }


            # ------------------------------------------------------------------
            # HELPER 4 -- REBOOT STATUS CHECK
            # ------------------------------------------------------------------
            if ($subChoice -in @("4","4a","4b")) {
                $isBatchReboot = ($subChoice -eq "4b"); $rebootTargets = @()
                if (-not $isBatchReboot) { $rh=(Read-Host "  Enter Target Hostname").Trim(); if($rh){$rebootTargets+=$rh} }
                else {
                    if (!(Test-Path $global:MasterDashboard)) { Write-Host "  Master Dashboard not found." -ForegroundColor Red }
                    else { $rbData=Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue; $rebootTargets=@($rbData|Where-Object{$_.Hostname}|Select-Object -ExpandProperty Hostname -Unique); Write-Host "  Checking $($rebootTargets.Count) host(s)..." -ForegroundColor Cyan }
                }
                Write-Host ""
                foreach ($rbHost in $rebootTargets) {
                    Write-Host "  ---- Reboot Status: $rbHost ----" -ForegroundColor DarkCyan
                    if (Test-Connection $rbHost -Count 1 -Quiet -ErrorAction SilentlyContinue) {
                        $rbResult = Test-PendingReboot $rbHost; $rbStatus=$rbResult.Status
                        if ($rbStatus -eq "Reboot Pending") { Write-Host "  Status: $rbStatus" -ForegroundColor Yellow; Write-Host "  Uptime: $($rbResult.UptimeStr)" -ForegroundColor Yellow; Write-Host "  Action: Reboot before patching." -ForegroundColor Yellow }
                        elseif ($rbStatus -match "High Uptime") { Write-Host "  Status: $rbStatus" -ForegroundColor Yellow; Write-Host "  Uptime: $($rbResult.UptimeStr)" -ForegroundColor Yellow; Write-Host "  Action: Run maintenance then reboot." -ForegroundColor Yellow }
                        elseif ($rbStatus -match "Unknown") { Write-Host "  Status: $rbStatus" -ForegroundColor DarkGray; Write-Host "  Action: Check WMI service health." -ForegroundColor DarkGray }
                        else { Write-Host "  Status: $rbStatus" -ForegroundColor Green; Write-Host "  Uptime: $($rbResult.UptimeStr)" -ForegroundColor Green }
                    } else { Write-Host "  Status: Offline" -ForegroundColor DarkGray }
                    Write-Host "  ---- End Reboot Check ----`n" -ForegroundColor DarkCyan
                }
                $RanSomething = $true
            }


            # ------------------------------------------------------------------
            # HELPER 5 -- LOG SCANNER (with linked collection)
            # Reads last 1000 lines of 11 patch-related log files. 75+ error
            # codes from Microsoft docs. After scan, offers to collect logs
            # for hosts with errors. CBS.log only collected when CBS errors
            # (0x800F****) detected. Auto-deletes collections older than 14 days.
            #
            #   5 / 5a = Single Host
            #   5b     = Batch -- RED + Failed from current run cycle
            #   5c     = Smart Scan -- consecutive failures, Success+RED
            # ------------------------------------------------------------------
            if ($subChoice -in @("5","5a","5b","5c")) {
                $isBatch = ($subChoice -in @("5b","5c"))
                $label = switch ($subChoice) { "5b"{"Batch -- RED + Failed"} "5c"{"Smart Scan"} default{"Single Host"} }
                Write-Host "`n[LOG SCANNER -- $label] Scanning patch diagnostic logs..." -ForegroundColor Cyan

                # Auto-cleanup collections older than 14 days
                $sccmLogBase = "$global:BasePath\Logs\SccmLogs"
                if (Test-Path $sccmLogBase) {
                    $stale = Get-ChildItem $sccmLogBase -Directory -ErrorAction SilentlyContinue | Where-Object { $_.CreationTime -lt (Get-Date).AddDays(-14) }
                    if ($stale.Count -gt 0) { $stale | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue; Write-Host "  [Cleanup] Removed $($stale.Count) collection(s) older than 14 days." -ForegroundColor DarkGray }
                }

                $scanTargets = @(); $smartReasons = @{}

                # -- TARGET SELECTION ------------------------------------------------
                if ($subChoice -in @("5","5a")) {
                    $sh = (Read-Host "  Enter Target Hostname").Trim().ToUpper(); if ($sh) { $scanTargets += $sh }
                } elseif ($subChoice -eq "5b") {
                    if (!(Test-Path $global:MasterDashboard)) { Write-Host "  Dashboard not found." -ForegroundColor Red }
                    else {
                        $dbData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $latestCycle5b = $dbData | Where-Object { $_."Run Cycle" } | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
                        if ($latestCycle5b) {
                            $scanTargets = @($dbData | Where-Object { $_."Run Cycle" -eq $latestCycle5b -and ($_."Ctrl Stts Cd" -match "RED" -or $_."TS Result" -eq "Failed") } | Select-Object -ExpandProperty Hostname -Unique)
                            Write-Host "  Cycle: $latestCycle5b -- $($scanTargets.Count) RED/Failed host(s)." -ForegroundColor Yellow
                        }
                    }
                } elseif ($subChoice -eq "5c") {
                    if (!(Test-Path $global:MasterDashboard)) { Write-Host "  Dashboard not found." -ForegroundColor Red }
                    else {
                        $smartData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $hostGroups = $smartData | Where-Object { $_.Hostname } | Group-Object "Hostname"
                        foreach ($grp in $hostGroups) {
                            $sorted = $grp.Group | Sort-Object "Run Cycle" -Descending
                            $latest = $sorted | Select-Object -First 1
                            $ctrlStatus = [string]$latest."Ctrl Stts Cd"; $tsResult = [string]$latest."TS Result"
                            $consecFail = 0; foreach ($g in $sorted) { if ($g."TS Result" -eq "Failed") { $consecFail++ } else { break } }
                            $reason = $null
                            if ($tsResult -eq "Failed") { $reason = "Failed in current cycle" }
                            elseif ($tsResult -eq "Success" -and $ctrlStatus -match "RED") { $reason = "Patched but still RED" }
                            elseif ($consecFail -ge 2) { $reason = "Consecutive failures: $consecFail" }
                            if ($reason) { $smartReasons[$grp.Name] = $reason }
                        }
                        $scanTargets = @($smartReasons.Keys)
                        Write-Host "  Smart Scan: $($scanTargets.Count) host(s):" -ForegroundColor Yellow
                        foreach ($sk in ($smartReasons.GetEnumerator() | Sort-Object Value)) { Write-Host "    $($sk.Key) -- $($sk.Value)" -ForegroundColor DarkGray }
                    }
                }

                # -- ERROR DICTIONARY (75+ codes from Microsoft docs) ----------------
                $errDict = [ordered]@{
                    "0x80240001"="WU Agent unable to provide service -- restart wuauserv."
                    "0x80240002"="WU max capacity -- reboot and retry."
                    "0x80240009"="Another WU operation in progress -- wait or reboot."
                    "0x8024000B"="WU operation cancelled."
                    "0x8024000E"="Invalid XML in update metadata -- update WU Agent."
                    "0x80240016"="Another install in progress or pending restart -- reboot."
                    "0x80240017"="No applicable updates -- may already be installed."
                    "0x80240020"="No interactive user -- log in and retry."
                    "0x80240022"="Failed for all updates -- AV may block SoftwareDistribution."
                    "0x80240025"="Group Policy blocked WU access."
                    "0x80240438"="WU connection dropped -- firewall/proxy."
                    "0x80244004"="Cannot reach WSUS/SUP -- check network."
                    "0x80244007"="WSUS SOAP fault -- check network/proxy."
                    "0x80244010"="Too many WSUS requests -- retry later."
                    "0x80244011"="WUServer policy missing -- SUP assignment broken."
                    "0x80244016"="HTTP 400 from WSUS."
                    "0x80244017"="HTTP 401 from WSUS -- auth required."
                    "0x80244018"="HTTP 403 from WSUS -- denied."
                    "0x80244019"="HTTP 404 from WSUS -- content missing."
                    "0x8024401B"="HTTP 407 Proxy Auth -- configure WinHTTP proxy."
                    "0x8024401C"="HTTP 408 Timeout -- WSUS overloaded."
                    "0x80244022"="HTTP 503 -- WSUS overloaded, wait and retry."
                    "0x80244023"="HTTP 503 Gateway Timeout."
                    "0x8024402C"="Proxy/DNS failure -- check proxy and DNS."
                    "0x8024402F"="External cab errors -- check web filter software."
                    "0x80246001"="Download URL not available."
                    "0x80246002"="File hash mismatch -- re-distribute on DP."
                    "0x80246005"="No network -- check connectivity."
                    "0x80246008"="Failed to connect to BITS -- restart BITS."
                    "0x80246009"="BITS transfer error -- run bitsadmin /list /allusers."
                    "0x8024600A"="Download source changed -- retry."
                    "0x80200053"="BITS validation failed -- firewall filtering."
                    "0x80242006"="Invalid metadata -- rename SoftwareDistribution and catroot2."
                    "0x80242007"="Installer hung -- check maintenance window."
                    "0x80242008"="Update handler cancelled."
                    "0x8024200B"="Installer failure -- check CBS.log."
                    "0x8024200D"="Update needs re-download -- content corrupt."
                    "0x80242014"="Post-reboot pending -- reboot to finish previous update."
                    "0x80242016"="Post-reboot unexpected state."
                    "0x80242017"="SSU required -- install latest servicing stack update first."
                    "0x800F081F"="CBS source missing -- DISM /Online /Cleanup-Image /RestoreHealth then SFC /Scannow."
                    "0x800F0821"="CBS transaction timeout -- increase resources, install KB4493473."
                    "0x800F0825"="Package cannot be uninstalled -- DISM RestoreHealth."
                    "0x800F0831"="CBS store corruption -- DISM RestoreHealth then SFC /Scannow."
                    "0x800F0920"="CBS hang detected -- watchdog expired, increase resources."
                    "0x800F0922"="CBS installers failed -- check .NET, TrustedInstaller perms."
                    "0x800F0826"="Prior pended package failed -- fix that first."
                    "0x87D00215"="Item not found -- deployment/content/cert missing or expired."
                    "0x87D00607"="Content not found on DP -- verify distribution."
                    "0x87D00664"="Update handler job cancelled -- check MW, DP, security software."
                    "0x87D00667"="No maintenance window -- extend or add one."
                    "0x87D00669"="Content download failed -- verify DP, boundary groups, cache."
                    "0x87D00692"="GPO conflict -- WSUS GPO overriding SCCM. Fix GPO."
                    "0x87D01201"="Not enough cache/disk -- clear ccmcache or free C: drive."
                    "0x87D01202"="Client cache smaller than content -- increase cache size."
                    "0x87D00213"="SCCM timeout -- increase max run time."
                    "0x87D0027C"="CI document download timed out."
                    "0x87D00289"="Failed to decompress CI docs -- re-distribute."
                    "0x87D00324"="App not detected after install -- detection method wrong."
                    "0x87D01107"="Failed to access content locations -- check LocationServices.log."
                    "0x80070003"="Path not found -- check CBS.log."
                    "0x80070005"="Access denied -- check file/registry permissions."
                    "0x8007000D"="Invalid data -- corrupt download, re-download."
                    "0x80070020"="File locked -- AV scanning, clean boot and retry."
                    "0x80070070"="Disk full -- free space on C: drive."
                    "0x80070422"="WU service disabled -- sc config wuauserv start=auto."
                    "0x80070490"="Component not found -- check driver architecture."
                    "0x80070570"="File corrupted -- DISM RestoreHealth + SFC /Scannow."
                    "0x80070643"="Fatal MSI error -- enable Windows Installer logging."
                    "0x800706BE"="RPC failure -- check WMI and network."
                    "0x80070BC2"="Reboot pending from previous install -- reboot."
                    "0x80070BC9"="Reboot required to roll back -- check TrustedInstaller GPO."
                    "0x80073701"="Assembly missing -- DISM RestoreHealth."
                    "0x80073712"="Component store corruption -- DISM RestoreHealth."
                    "0x8007371B"="CBS transaction error -- DISM RestoreHealth + SFC /Scannow."
                    "0x80004005"="Unspecified failure -- check WMI and SCCM agent."
                    "0x8000FFFF"="Catastrophic failure -- check malware, drivers, system files."
                    "0x80072EE2"="Connection timed out -- check firewall/proxy to WSUS."
                    "0x80072EE7"="DNS resolution failure."
                    "0x80072EFD"="Connection failed -- check network."
                    "0x80072EFE"="Connection terminated -- check BITS and WU Agent version."
                    "0x80072F8F"="Content decoding failed -- TLS 1.2 not configured."
                    "0x80096004"="Certificate verification failed."
                    "0x80072F0D"="Unknown CA -- WSUS/DP SSL cert not trusted."
                    "0x80D02002"="Timeout to update service -- check firewall."
                    "0x80248000"="WU Agent shutting down -- restart wuauserv."
                    "0x80248001"="Data store in use -- wait or reboot."
                    "0x80248007"="No data in WU store -- rebuild SoftwareDistribution."
                    "0x80248013"="Duplicate update ID -- run wsusutil reset."
                    "0xC1900101"="Driver compatibility failure during upgrade."
                    "0xC1900208"="Incompatible app blocking upgrade -- uninstall it."
                    "0xC190020E"="Not enough disk space for feature update."
                    "0x8024A000"="AU unable to service requests -- restart."
                    "0x8024D009"="WU Agent self-update skipped -- see KB920659."
                    "0x8024A10A"="WU service shutting down -- keep system active."
                    "0xC80001FE"="WU Agent update required -- update manually."
                }

                # -- LOG FILES TO SCAN (11 files, 3 locations) --------------------
                $scanLogFiles = @(
                    @{Name="WUAHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesDeployment.log";Path="Windows\CCM\Logs"}
                    @{Name="UpdatesHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesStore.log";Path="Windows\CCM\Logs"}
                    @{Name="ScanAgent.log";Path="Windows\CCM\Logs"}; @{Name="CAS.log";Path="Windows\CCM\Logs"}
                    @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}; @{Name="DataTransferService.log";Path="Windows\CCM\Logs"}
                    @{Name="PolicyAgent.log";Path="Windows\CCM\Logs"}; @{Name="CBS.log";Path="Windows\Logs\CBS"}
                    @{Name="WindowsUpdate.log";Path="Windows"}
                )

                # -- SCAN EACH TARGET ------------------------------------------------
                $hostsWithErrors = @{}; $hostHasCBS = @{}

                foreach ($targetHost in $scanTargets) {
                    Write-Host "`n  ---- Log Scanner: $targetHost ----" -ForegroundColor DarkCyan
                    if ($subChoice -eq "5c" -and $smartReasons.ContainsKey($targetHost)) { Write-Host "  Reason: $($smartReasons[$targetHost])" -ForegroundColor DarkGray }

                    if (!(Test-Connection $targetHost -Count 1 -Quiet -ErrorAction SilentlyContinue)) {
                        Write-Host "  Status: Offline -- cannot scan." -ForegroundColor DarkGray
                        Write-Host "  ---- End Log Scanner ----" -ForegroundColor DarkCyan; continue
                    }

                    $errorsFound=$false; $cbsErrors=$false
                    $logsChecked=[System.Collections.Generic.List[string]]::new()
                    $logsNotFound=[System.Collections.Generic.List[string]]::new()
                    $findings=[System.Collections.Generic.List[string]]::new()

                    foreach ($logEntry in $scanLogFiles) {
                        $logPath = "\\$targetHost\C$\$($logEntry.Path)\$($logEntry.Name)"
                        if (Test-Path $logPath) {
                            [void]$logsChecked.Add($logEntry.Name)
                            $tail = Get-Content $logPath -Tail 1000 -ErrorAction SilentlyContinue
                            if ($tail) {
                                $joinedTail = $tail -join "`n"
                                foreach ($k in $errDict.Keys) {
                                    if ($joinedTail -match [regex]::Escape($k)) {
                                        $finding = "$k in $($logEntry.Name) -- $($errDict[$k])"
                                        if (-not $findings.Contains($finding)) {
                                            [void]$findings.Add($finding); $errorsFound=$true
                                            if ($k -match "^0x800F") { $cbsErrors=$true }
                                        }
                                    }
                                }
                            }
                        } else { [void]$logsNotFound.Add($logEntry.Name) }
                    }

                    Write-Host "  Scanned: $($logsChecked.Count) of $($scanLogFiles.Count) log(s)" -ForegroundColor DarkGray
                    if ($logsNotFound.Count -gt 0) { Write-Host "  Missing: $($logsNotFound -join ', ')" -ForegroundColor DarkGray }

                    if ($errorsFound) {
                        Write-Host "  Errors found:" -ForegroundColor Yellow
                        foreach ($f in $findings) {
                            $parts = $f -split " -- ", 2
                            Write-Host "    [$($parts[0])]" -ForegroundColor Yellow
                            Write-Host "      FIX: $($parts[1])" -ForegroundColor White
                        }
                        $hostsWithErrors[$targetHost] = $findings; $hostHasCBS[$targetHost] = $cbsErrors
                    } elseif ($logsChecked.Count -gt 0) {
                        Write-Host "  Result: No known errors in recent 1000 lines." -ForegroundColor Green
                    } else { Write-Host "  No log files accessible." -ForegroundColor Yellow }
                    Write-Host "  ---- End Log Scanner ----" -ForegroundColor DarkCyan
                }

                # -- SCAN SUMMARY ----------------------------------------------------
                if ($scanTargets.Count -gt 0) {
                    $cleanCount = $scanTargets.Count - $hostsWithErrors.Count
                    Write-Host "`n  Scan Complete: $($hostsWithErrors.Count) with errors, $cleanCount clean." -ForegroundColor Cyan
                }

                # -- LINKED COLLECTION (opt-in) --------------------------------------
                if ($hostsWithErrors.Count -gt 0) {
                    Write-Host "`n  Errors found on $($hostsWithErrors.Count) host(s):" -ForegroundColor Yellow
                    foreach ($eh in $hostsWithErrors.Keys) {
                        $cbsTag = if ($hostHasCBS[$eh]) { " [CBS errors -- will include CBS.log]" } else { "" }
                        Write-Host "    $eh -- $($hostsWithErrors[$eh].Count) error(s)$cbsTag" -ForegroundColor DarkGray
                    }
                    Write-Host ""
                    $collectChoice = Read-Host "  Collect logs from these hosts for offline review? (Y/N)"

                    if ($collectChoice -match "^[Yy]") {
                        if (!(Test-Path $sccmLogBase)) { New-Item $sccmLogBase -ItemType Directory -Force | Out-Null }

                        $alwaysCollect = @(
                            @{Name="WUAHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesDeployment.log";Path="Windows\CCM\Logs"}
                            @{Name="UpdatesHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesStore.log";Path="Windows\CCM\Logs"}
                            @{Name="ScanAgent.log";Path="Windows\CCM\Logs"}; @{Name="CAS.log";Path="Windows\CCM\Logs"}
                            @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}; @{Name="DataTransferService.log";Path="Windows\CCM\Logs"}
                            @{Name="PolicyAgent.log";Path="Windows\CCM\Logs"}; @{Name="WindowsUpdate.log";Path="Windows"}
                        )
                        $cbsEntry = @{Name="CBS.log";Path="Windows\Logs\CBS"}

                        foreach ($collectHost in $hostsWithErrors.Keys) {
                            Write-Host "`n  Collecting: $collectHost" -ForegroundColor DarkCyan
                            if (!(Test-Connection $collectHost -Count 1 -Quiet -ErrorAction SilentlyContinue)) { Write-Host "    Offline -- skipping." -ForegroundColor DarkGray; continue }

                            $logDateStamp = Get-Date -Format "yyyyMMdd"
                            $logDest = Join-Path $sccmLogBase "$collectHost`_$logDateStamp"
                            if (!(Test-Path $logDest)) { New-Item $logDest -ItemType Directory -Force | Out-Null }

                            $collectCount = 0
                            $filesToCollect = [System.Collections.Generic.List[object]]::new()
                            $alwaysCollect | ForEach-Object { [void]$filesToCollect.Add($_) }
                            if ($hostHasCBS[$collectHost]) {
                                [void]$filesToCollect.Add($cbsEntry)
                                Write-Host "    CBS errors detected -- including CBS.log" -ForegroundColor Yellow
                            } else { Write-Host "    No CBS errors -- skipping CBS.log (saves 50-200 MB)" -ForegroundColor DarkGray }

                            foreach ($cf in $filesToCollect) {
                                $cfRemote = "\\$collectHost\C$\$($cf.Path)\$($cf.Name)"
                                if (Test-Path $cfRemote) {
                                    try { Copy-Item -Path $cfRemote -Destination $logDest -Force -ErrorAction Stop; $collectCount++ }
                                    catch { Write-Host "    ERROR: $($cf.Name) -- $_" -ForegroundColor Red }
                                }
                            }
                            $totalSize = (Get-ChildItem $logDest -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                            $sizeMB = [math]::Round($totalSize / 1MB, 2)
                            Write-Host "    Saved $collectCount file(s) ($sizeMB MB) to: $logDest" -ForegroundColor Green
                        }
                        Write-Host "`n  [OK] Log collection complete." -ForegroundColor Green
                    } else { Write-Host "  Skipped collection." -ForegroundColor DarkGray }
                }
                $RanSomething = $true
            }


            # ------------------------------------------------------------------
            # HELPER 6 -- COLLECT SCCM LOGS (standalone backup)
            # Copies all 11 patch-related log files including CBS.log without
            # scanning. For escalation, CMTrace deep-dive, or pre-offline
            # insurance. Auto-deletes collections older than 14 days.
            #
            #   6 / 6a = Single Host    6b = Batch -- all RED hosts
            # ------------------------------------------------------------------
            if ($subChoice -in @("6","6a","6b")) {
                $isBatchLogs = ($subChoice -eq "6b")
                $logLabel = if ($isBatchLogs) { "Batch -- RED Hosts" } else { "Single Host" }
                Write-Host "`n[COLLECT SCCM LOGS -- $logLabel] Copying all patch logs..." -ForegroundColor Cyan

                $logCollectTargets = @()
                if (-not $isBatchLogs) {
                    $lh = (Read-Host "  Enter Target Hostname").Trim().ToUpper()
                    if ([string]::IsNullOrWhiteSpace($lh)) { Write-Host "  Hostname cannot be empty." -ForegroundColor Yellow }
                    else { $logCollectTargets += $lh }
                } else {
                    if (!(Test-Path $global:MasterDashboard)) { Write-Host "  Dashboard not found." -ForegroundColor Red }
                    else {
                        $lgData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $logCollectTargets = @($lgData | Where-Object { $_."Ctrl Stts Cd" -match "RED" } | Select-Object -ExpandProperty Hostname -Unique)
                        Write-Host "  Found $($logCollectTargets.Count) RED host(s)." -ForegroundColor Yellow
                    }
                }

                $backupLogFiles = @(
                    @{Name="WUAHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesDeployment.log";Path="Windows\CCM\Logs"}
                    @{Name="UpdatesHandler.log";Path="Windows\CCM\Logs"}; @{Name="UpdatesStore.log";Path="Windows\CCM\Logs"}
                    @{Name="ScanAgent.log";Path="Windows\CCM\Logs"}; @{Name="CAS.log";Path="Windows\CCM\Logs"}
                    @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}; @{Name="DataTransferService.log";Path="Windows\CCM\Logs"}
                    @{Name="PolicyAgent.log";Path="Windows\CCM\Logs"}; @{Name="CBS.log";Path="Windows\Logs\CBS"}
                    @{Name="WindowsUpdate.log";Path="Windows"}
                )

                $backupLogBase = "$global:BasePath\Logs\SccmLogs"
                if (!(Test-Path $backupLogBase)) { New-Item $backupLogBase -ItemType Directory -Force | Out-Null }

                # Auto-cleanup
                $staleBackup = Get-ChildItem $backupLogBase -Directory -ErrorAction SilentlyContinue | Where-Object { $_.CreationTime -lt (Get-Date).AddDays(-14) }
                if ($staleBackup.Count -gt 0) { $staleBackup | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue; Write-Host "  [Cleanup] Removed $($staleBackup.Count) collection(s) older than 14 days." -ForegroundColor DarkGray }

                foreach ($bkHost in $logCollectTargets) {
                    Write-Host "`n  ---- Collecting: $bkHost ----" -ForegroundColor DarkCyan
                    if (!(Test-Connection $bkHost -Count 1 -Quiet -ErrorAction SilentlyContinue)) {
                        Write-Host "  Status: Offline -- cannot collect." -ForegroundColor DarkGray
                        Write-Host "  ---- End Collection ----" -ForegroundColor DarkCyan; continue
                    }
                    Write-Host "  Status: Online" -ForegroundColor Green

                    $bkDateStamp = Get-Date -Format "yyyyMMdd"
                    $bkDest = Join-Path $backupLogBase "$bkHost`_$bkDateStamp"
                    if (!(Test-Path $bkDest)) { New-Item $bkDest -ItemType Directory -Force | Out-Null }

                    $bkCopied = 0
                    foreach ($bf in $backupLogFiles) {
                        $bfRemote = "\\$bkHost\C$\$($bf.Path)\$($bf.Name)"
                        if (Test-Path $bfRemote) {
                            try { Copy-Item -Path $bfRemote -Destination $bkDest -Force -ErrorAction Stop; $bkCopied++ }
                            catch { Write-Host "    ERROR: $($bf.Name) -- $_" -ForegroundColor Red }
                        } else { Write-Host "    NOT FOUND: $($bf.Name)" -ForegroundColor DarkYellow }
                    }

                    $bkSize = (Get-ChildItem $bkDest -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
                    $bkSizeMB = [math]::Round($bkSize / 1MB, 2)
                    Write-Host "  Saved: $bkCopied file(s) ($bkSizeMB MB)" -ForegroundColor Green
                    Write-Host "  Path : $bkDest" -ForegroundColor DarkGray
                    Write-Host "  ---- End Collection ----" -ForegroundColor DarkCyan
                }

                if ($logCollectTargets.Count -gt 0) { Write-Host "`n  [OK] Backup log collection complete." -ForegroundColor Green }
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



                