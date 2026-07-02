#Requires -Version 5.1

# ==============================================================================
# Script Name  : WindowsPatchRemediationTool.ps1
# Version      : 11
# Author       : Shahnavaz Shaikh
# Last Updated : 01/07/2026
#
# ==============================================================================
# WINDOWS PATCH REMEDIATION TOOL  --  HOW IT WORKS 
# ==============================================================================
#
# PURPOSE
#   This tool automates the monthly Windows patching workflow end to end:
#   it reads patching incidents, finds the affected machines, patches them,
#   pulls the compliance result back from Tableau reports, and records everything in
#   one Master Dashboard Excel file. An engineer can run the whole cycle or
#   any single step from a simple numbered menu.
#
# ------------------------------------------------------------------------------
# THE OVERALL FLOW (START TO FINISH)
# ------------------------------------------------------------------------------
#
#   0) EXPORT INCIDENTS FROM SERVICENOW (manual, done by the Analyst)
#        - In ServiceNow, export the open patching tickets as "Incident.xlsx".
#        - Place that file in the Input folder. Each ticket describes the
#          machine (Computer Name) and what is overdue (the patch/control).
#        - This file is the starting fuel for the whole tool.
#
#   1) EXTRACT HOSTNAMES  (Menu Option 1)
#        - Reads Incident.xlsx.
#        - Pulls the Computer Name out of each ticket description.
#        - Maps each ticket to the correct CSEC Control using a 4-tier engine:
#            Explicit CSEC code -> Exact text -> Fuzzy text -> Keyword scoring.
#        - Writes the result to Hostnames.xlsx
#          (columns: Incident, Hostname, Description, ControlName).
#        - Also lists the unique controls on the "Download Dataset from Tableau"
#          tab so you know which datasets to pull later.
#
#   2) PING HOSTS  (Menu Option 2)
#        - Pings every extracted machine once.
#        - Marks each host Online or Offline and saves it to the Ping file.
#        - This decides which machines are reachable for patching.
#
#   3) FULL RUN  (Menu Option 3)  <-- the recommended one-click cycle
#        - Runs Stages 1 -> 2 -> 3(TS) -> 4(Rename & Refresh) -> 5(Save) in order.
#        - In plain terms: extract hosts, ping them, patch the online ones,
#          pull the Tableau results, refresh control status, and save the
#          dashboard. Creates a brand new Run Cycle ID for this cycle.
#
#   4) TS EXECUTION - BATCH  (Menu Option 4)
#        - Runs the patch script (UpdateCycle) on ALL online hosts from the
#          ping list, one after another.
#        - Reads the actual terminal output of each run to confirm every step
#          truly completed (not just the exit code). Marks Success / Failed /
#          Skipped and writes work notes. Also creates a new Run Cycle ID.
#
#   5) TS EXECUTION - SINGLE HOST  (Menu Option 5)
#        - Same patch logic as Option 4, but for ONE hostname you type in.
#        - Useful for retrying a single failed machine. Shows the live output
#          on screen and updates that host's row in the dashboard.
#
#   6) AUTO-RENAME & REFRESH  (Menu Option 6)
#        - After you download the fresh dataset files from Tableau, this:
#            a) Renames each raw export using the CSEC code found inside it.
#            b) Checks all expected dataset files are present.
#            c) Refreshes the "Ctrl Stts Cd" (GREEN/RED/etc.) for the latest run.
#        - Does NOT create a new Run Cycle ID (it reuses the latest one).
#          Use this to re-check compliance after patching, without re-patching.
#
#   7) WEEKLY REPORT  (Menu Option 7)
#        - Builds a one-row summary of the latest run at the incident level:
#          total tickets, online/offline, TS success/failed/skipped, GREEN/RED
#          counts, reboots pending, and a "Fully Resolved" figure.
#        - Newest report row is always kept on top for quick status reporting.
#
#   8) RESTORE LAST BACKUP  (Menu Option 8)
#        - The dashboard is auto-backed up before every save. This restores the
#          most recent backup in one click if something looks wrong.
#
#   9) PATCH AUTOMATION HELPER  (Menu Option 9)  -- a sub-menu of utilities
#        1 - Configure Time Zone   (sets the zone used for the Run Cycle ID)
#        2 - Extract Site Code & Region  (scans datasets, logs new codes)
#        3 - Build Unified Inventory     (full host inventory rebuild)
#        4 - Reboot Status Check         (single or batch pending-reboot check)
#        5 - Log Scanner                 (scans SCCM/WU/CBS logs for known errors
#                                          and can collect them for offline review)
#        6 - Collect SCCM Logs           (copies patch logs without scanning)
#
#   STARTUP - MONTHLY ARCHIVE (automatic, every launch)
#        - If the latest run cycle belongs to a previous month, the old
#          dashboard is moved to the Archive folder as
#          Master_Dashboard_MMMyyyy.xlsx and a fresh blank one is created.
#
# ------------------------------------------------------------------------------
# THE MASTER DASHBOARD FILE (Master_Dashboard.xlsx)  --  SHEET LAYOUT
# ------------------------------------------------------------------------------
#
#   This single workbook is the source of truth. It contains these tabs:
#
#   [1] Dashboard  --  the main working sheet, one row per Incident+Host+Control
#        Columns:
#          Run Cycle              - unique ID of the run (e.g. 20260701-0930-IST)
#          Incident               - ServiceNow ticket number
#          Hostname               - target machine
#          Control Name           - the CSEC control being remediated
#          Ctrl Stts Cd           - compliance result from Tableau: GREEN / RED / blank
#          Ping Status            - Online / Offline at run time
#          TS Result              - Success / Failed / Skipped / Manual Action required
#          Reboot Status          - Reboot Pending / Not Pending / High Uptime / Unknown
#          Execution Status       - short reason/outcome of the patch attempt
#          Terminal Output        - the actual captured output from the patch run
#                                   (used to VERIFY each SCCM/WU step really ran)
#          Control Status Summary - heartbeat date, OS build, and control code
#                                   pulled from the Tableau dataset during refresh
#          TS Summary             - human-readable work notes (paste-ready for the ticket)
#          Uptime                 - how long the machine has been up
#          Timestamp              - when the row was written
#          Remarks                - free notes (also used for Manual Action KB refs)
#        (Rows are grouped by Run Cycle + Hostname with Excel +/- outlines, and
#         status cells are color-coded: green=GREEN, red=RED, etc.)
#
#   [2] Download Dataset from Tableau  --  checklist of the unique Control Names
#        for the latest run, so you know exactly which datasets to pull.
#
#   [3] Green Summary  --  latest run only; the clean "ready to close" view.
#        Columns: Run Cycle, Incident, Hostname, Description Count, Ctrl Stts Cd,
#                 Control Name, Remark, Action Taken, Closure Remark, Note Updated On.
#        A host appears here only if ALL its controls are GREEN (no RED/AMBER).
#
#   [4] Green History  --  the audit trail of green hosts over time.
#        Same columns as Green Summary, plus a "Captured On" timestamp so each
#        Option 6 refresh adds a new dated snapshot instead of overwriting.
#        Your Action Taken / Closure Remark notes carry forward automatically.
#
#   [5] WeeklyReport  --  one summary row per run (see Option 7), newest on top.
#
#   [6] GreenSummaryNotes  --  hidden helper sheet that stores your manual
#        remarks by Incident+Hostname so they survive every rebuild.
#
# ------------------------------------------------------------------------------
# WHY THIS TOOL EXISTS (THE SHORT VERSION)
# ------------------------------------------------------------------------------
#   Patching hundreds of machines from ServiceNow tickets by hand is slow and
#   error-prone. This tool turns that into a repeatable, auditable process:
#   one file holds the plan, the patch result, the compliance proof, the work
#   notes for the ticket, and the history -- all color-coded and backed up.
# ==============================================================================
# PREREQUISITES
#   1. PowerShell 5.1 or higher
#   2. ImportExcel module:  Install-Module ImportExcel -Scope CurrentUser
#   3. PathVariables.ps1 must exist in the Input folder next to this script
#   4. WinRM enabled on target machines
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

function Set-CellStatusColor ($Cell, [string]$FillHex, [string]$FontHex = "#000000") {
    if ($null -eq $Cell) { return }
    $Cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Cell.Style.Fill.BackgroundColor.SetColor([System.Drawing.ColorTranslator]::FromHtml($FillHex))
    if ($FontHex) { $Cell.Style.Font.Color.SetColor([System.Drawing.ColorTranslator]::FromHtml($FontHex)) }
}

function Apply-WorksheetStatusColors ($ws) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) { $headerMap[$headerText.Trim()] = $c }
    }

    $statusRules = @{
        'Ctrl Stts Cd' = @(
            @{ Pattern='(?i)^green$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^green\+blank$'; Fill='#FFF2CC'; Font='#7F6000' },
            @{ Pattern='(?i)red'; Fill='#FFC7CE'; Font='#9C0006' },
            @{ Pattern='(?i)amber|yellow'; Fill='#FFEB9C'; Font='#9C6500' }
        )
        'TS Result' = @(
            @{ Pattern='(?i)^success$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^failed$'; Fill='#FFC7CE'; Font='#9C0006' },
            @{ Pattern='(?i)^skipped$'; Fill='#FFEB9C'; Font='#9C6500' },
            @{ Pattern='(?i)^manual action required$'; Fill='#DDEBF7'; Font='#1F4E78' }
        )
        'Ping Status' = @(
            @{ Pattern='(?i)^online$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^offline$'; Fill='#D9D9D9'; Font='#404040' }
        )
        'Reboot Status' = @(
            @{ Pattern='(?i)pending|high uptime'; Fill='#F4B183'; Font='#7F3000' },
            @{ Pattern='(?i)not pending'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)unknown'; Fill='#D9D9D9'; Font='#404040' }
        )
    }

    foreach ($colName in $statusRules.Keys) {
        if ($headerMap.ContainsKey($colName)) {
            $colIndex = [int]$headerMap[$colName]
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $cell = $ws.Cells[$r,$colIndex]
                $valueText = [string]($cell.Text)
                if ([string]::IsNullOrWhiteSpace($valueText)) { continue }
                foreach ($rule in $statusRules[$colName]) {
                    if ($valueText -match $rule.Pattern) {
                        Set-CellStatusColor -Cell $cell -FillHex $rule.Fill -FontHex $rule.Font
                        break
                    }
                }
            }
        }
    }
}

function Apply-WeeklyReportColors ($ws) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    $metricRules = @{
        'TS Success' = @{ Fill='#C6EFCE'; Font='#006100' }
        'Ctrl GREEN' = @{ Fill='#C6EFCE'; Font='#006100' }
        'FULLY RESOLVED (Success + GREEN)' = @{ Fill='#C6EFCE'; Font='#006100' }
        'TS Failed' = @{ Fill='#FFC7CE'; Font='#9C0006' }
        'Ctrl RED' = @{ Fill='#FFC7CE'; Font='#9C0006' }
        'Offline' = @{ Fill='#D9D9D9'; Font='#404040' }
        'Skipped (Prev. Completed)' = @{ Fill='#D9D9D9'; Font='#404040' }
        'Reboot Pending' = @{ Fill='#F4B183'; Font='#7F3000' }
        'Skipped (Offline)' = @{ Fill='#FFEB9C'; Font='#9C6500' }
    }

    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) { $headerMap[$headerText.Trim()] = $c }
    }

    foreach ($headerName in $metricRules.Keys) {
        if ($headerMap.ContainsKey($headerName)) {
            $colIndex = [int]$headerMap[$headerName]
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $cell = $ws.Cells[$r,$colIndex]
                $valueText = [string]($cell.Text)
                if (-not [string]::IsNullOrWhiteSpace($valueText)) {
                    Set-CellStatusColor -Cell $cell -FillHex $metricRules[$headerName].Fill -FontHex $metricRules[$headerName].Font
                }
            }
        }
    }
}

function Get-SortedDashboardRows {
    param([array]$Rows)

    return @(
        $Rows | Sort-Object `
           @{ Expression = { ([string]$_."Run Cycle") -replace '\D','' }; Descending = $true },
            @{ Expression = {
                if ([string]::IsNullOrWhiteSpace([string]$_."Hostname")) { "~~~~" }
                else { ([string]$_."Hostname").Trim().ToUpper() }
            }; Descending = $false },
            @{ Expression = { [string]$_."Incident" }; Descending = $false },
            @{ Expression = { [string]$_."Control Name" }; Descending = $false }
    )
}

function Normalize-HostKey {
    param([string]$HostValue)

    if ([string]::IsNullOrWhiteSpace($HostValue)) { return @() }

    $full  = $HostValue.Trim().ToUpper()
    $short = ($full.Split('.')[0]).Trim().ToUpper()

    $keys = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($full)) { [void]$keys.Add($full) }
    if (-not [string]::IsNullOrWhiteSpace($short) -and $short -ne $full) { [void]$keys.Add($short) }

    return @($keys | Select-Object -Unique)
}

function Ensure-HeadersOnlyWorksheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [string[]]$Headers
    )

    if (!(Test-Path $FilePath)) { return }

    $blankRow = New-Object PSCustomObject
    foreach ($h in $Headers) {
        $blankRow | Add-Member -MemberType NoteProperty -Name $h -Value ""
    }

    @($blankRow) |
        Export-Excel $FilePath `
            -WorksheetName $SheetName `
            -ClearSheet `
            -BoldTopRow `
            -FreezeTopRow

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets[$SheetName]
        if ($ws -and $ws.Dimension -and $ws.Dimension.End.Row -gt 1) {
            $ws.DeleteRow(2, $ws.Dimension.End.Row - 1)
        }
        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
    }
}

function Get-ControlEntriesFromIncidentText {
    param(
        [string]$Text,
        [array]$ControlMap
    )

    $results = New-Object System.Collections.Generic.List[object]
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }

    $seen = New-Object System.Collections.Generic.HashSet[string]
    $rawText = [string]$Text
    $lines = $rawText -split "`r?`n"

    foreach ($line in $lines) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }

        $workingLine = $line.Trim()
        $workingLine = $workingLine -replace '^\s*Description\s*:\s*', ''
        if ($workingLine -notmatch '(?i)CSEC(?:\.[A-Z0-9]+)+') { continue }

        $matches = [regex]::Matches($workingLine, '(?i)CSEC(?:\.[A-Z0-9]+)+')
        if ($matches.Count -eq 0) { continue }

        for ($i = 0; $i -lt $matches.Count; $i++) {
            $ctrlCode = $matches[$i].Value.Trim().ToUpper()
            $start = $matches[$i].Index + $matches[$i].Length
            $end = if ($i -lt ($matches.Count - 1)) { $matches[$i + 1].Index } else { $workingLine.Length }

            $desc = ''
            if ($end -gt $start) {
                $desc = $workingLine.Substring($start, $end - $start)
            }
            $desc = ($desc -replace '^\s*[-:\t ]*', '' -replace '\s+', ' ').Trim()

            if ($seen.Contains($ctrlCode)) { continue }
            [void]$seen.Add($ctrlCode)

            $mapHit = $null
            if ($ControlMap) {
                $mapHit = $ControlMap | Where-Object {
                    ([string]$_."Control Name").Trim().ToUpper() -eq $ctrlCode
                } | Select-Object -First 1
            }

            $finalDesc = if ($mapHit -and -not [string]::IsNullOrWhiteSpace([string]$mapHit."Control Description")) {
                [string]$mapHit."Control Description"
            }
            else {
                $desc
            }

            $results.Add([PSCustomObject]@{
                ControlName        = $ctrlCode
                ControlDescription = $finalDesc
                MatchType          = 'ExplicitControlCode'
            })
        }
    }

    $allCodes = [regex]::Matches($rawText, '(?i)CSEC(?:\.[A-Z0-9]+)+')
    foreach ($m in $allCodes) {
        $ctrlCode = $m.Value.Trim().ToUpper()
        if ($seen.Contains($ctrlCode)) { continue }
        [void]$seen.Add($ctrlCode)

        $mapHit = $null
        if ($ControlMap) {
            $mapHit = $ControlMap | Where-Object {
                ([string]$_."Control Name").Trim().ToUpper() -eq $ctrlCode
            } | Select-Object -First 1
        }

        $results.Add([PSCustomObject]@{
            ControlName        = $ctrlCode
            ControlDescription = if ($mapHit) { [string]$mapHit."Control Description" } else { '' }
            MatchType          = 'ExplicitControlCode'
        })
    }

    return @($results | Sort-Object ControlName -Unique)
}

function Invoke-ControlStatusRefresh {
    param(
        [array]$MasterRows,
        [string]$TargetRunCycle
    )

    $datasetCache = @{}
    $currentRows = @(
        $MasterRows | Where-Object { $_."Run Cycle" -eq $TargetRunCycle }
    )

    if ($currentRows.Count -eq 0) { return ,$MasterRows }

    foreach ($row in $currentRows) {
        $row."Ctrl Stts Cd" = ""
        $row."Control Status Summary" = ""
    }

    $refreshTotal = @($currentRows).Count
    $refreshIndex = 0

    foreach ($row in $currentRows) {
        $refreshIndex++
        Write-Progress -Activity "Refreshing control status" -Status "Row $refreshIndex of $refreshTotal" -PercentComplete ([int](($refreshIndex / [math]::Max(1,$refreshTotal)) * 100))

        $masterHost = ([string]$row.Hostname).Trim().ToUpper()
        $controlName = [string]$row."Control Name"

        if ([string]::IsNullOrWhiteSpace($masterHost)) {
            $row."Control Status Summary" = "Refresh triggered, but Hostname is blank."
            continue
        }

        if ([string]::IsNullOrWhiteSpace($controlName)) {
            $row."Control Status Summary" = "Refresh triggered, but Control Name is blank."
            continue
        }

        if (-not $datasetCache.ContainsKey($controlName)) {
            $ctrlFile = Join-Path $global:ControlDataPath "$controlName.xlsx"

            if (Test-Path $ctrlFile) {
                try {
                    $tempData = Import-Excel $ctrlFile

                    if ($tempData -and (($tempData[0].PSObject.Properties.Name -join "|") -notmatch "(?i)Computer|Host|OS Build|Ctrl|Control\s*Status|Last\s*Heartbeat")) {
                        $tempData = Import-Excel $ctrlFile -StartRow 2
                    }

                    $hostCol = $null
                    if ($tempData -and @($tempData).Count -gt 0) {
                        $colNames = $tempData[0].PSObject.Properties.Name

                        foreach ($p in $colNames) {
                            if ($p.Trim() -match "(?i)^(Computer Name|ComputerName|Hostname|Host Name)$") {
                                $hostCol = $p
                                break
                            }
                        }

                        if (-not $hostCol) {
                            foreach ($p in $colNames) {
                                if ($p -match "(?i)computer" -or ($p -match "(?i)host" -and $p -match "(?i)name")) {
                                    $hostCol = $p
                                    break
                                }
                            }
                        }
                    }

                    $fastLookup = @{}
                    if ($hostCol) {
                        foreach ($record in $tempData) {
                            $val = [string]$record.$hostCol
                            if ([string]::IsNullOrWhiteSpace($val)) { continue }

                            $hostKeys = Normalize-HostKey -HostValue $val
                            foreach ($key in $hostKeys) {
                                if (-not [string]::IsNullOrWhiteSpace($key)) {
                                    $fastLookup[$key] = $record
                                }
                            }
                        }
                    }

                    $datasetCache[$controlName] = $fastLookup
                }
                catch {
                    $datasetCache[$controlName] = @{}
                }
            }
            else {
                $datasetCache[$controlName] = @{}
            }
        }

        $cacheEntry = $datasetCache[$controlName]
        $hitRecord = $null

        if ($null -ne $cacheEntry) {
            foreach ($lookupKey in (Normalize-HostKey -HostValue $masterHost)) {
                if ($cacheEntry.ContainsKey($lookupKey)) {
                    $hitRecord = $cacheEntry[$lookupKey]
                    break
                }
            }
        }

        if ($hitRecord) {
            $sumCtrlStt = ""
            $sumLstHrt  = ""
            $sumOsBuild = ""

            foreach ($p in $hitRecord.PSObject.Properties) {
                $cn = $p.Name.Trim()
                if ($cn -match "(?i)Ctrl\s*Stts|Control\s*Status") { $sumCtrlStt = [string]$p.Value }
                if ($cn -match "(?i)Lst\s*Hrt\s*Bt|Last\s*Heartbeat") { $sumLstHrt = [string]$p.Value }
                if ($cn -match "(?i)OS\s*Build") { $sumOsBuild = [string]$p.Value }
            }

            $row."Ctrl Stts Cd" = $sumCtrlStt

            if ([string]::IsNullOrWhiteSpace($sumCtrlStt)) {
                $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: BLANK"
            }
            else {
                $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
            }
        }
        else {
            $row."Control Status Summary" = "No matching dataset row found for current run."
        }
    }

    Write-Progress -Activity "Refreshing control status" -Completed

    return ,$MasterRows
}

function Apply-DashboardRowGrouping {
    param($ws)

    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) {
            $headerMap[$headerText.Trim()] = $c
        }
    }

    if (-not $headerMap.ContainsKey("Run Cycle")) { return }
    if (-not $headerMap.ContainsKey("Hostname"))  { return }

    $runCol       = [int]$headerMap["Run Cycle"]
    $hostCol      = [int]$headerMap["Hostname"]
    $firstDataRow = 2
    $lastRow      = $ws.Dimension.End.Row

    if ($lastRow -lt $firstDataRow) { return }

    for ($r = $firstDataRow; $r -le $lastRow; $r++) {
        $row = $ws.Row($r)
        $row.OutlineLevel = 0
        $row.Hidden       = $false
        $row.Collapsed    = $false
    }

    $ws.OutLineSummaryBelow = $false

    $groupStart = $firstDataRow
    $prevRun    = [string]$ws.Cells[$firstDataRow,$runCol].Text
    $prevHost   = ([string]$ws.Cells[$firstDataRow,$hostCol].Text).Trim().ToUpper()

    for ($r = $firstDataRow + 1; $r -le ($lastRow + 1); $r++) {
        if ($r -le $lastRow) {
            $curRun  = [string]$ws.Cells[$r,$runCol].Text
            $curHost = ([string]$ws.Cells[$r,$hostCol].Text).Trim().ToUpper()
        }
        else {
            $curRun  = "__END__"
            $curHost = "__END__"
        }

        $sameGroup =
            ($curRun -eq $prevRun) -and
            ($curHost -eq $prevHost) -and
            (-not [string]::IsNullOrWhiteSpace($prevHost))

        if ($sameGroup) { continue }

        $groupEnd = $r - 1

        if ($groupEnd -gt $groupStart) {
            for ($detailRow = $groupStart + 1; $detailRow -le $groupEnd; $detailRow++) {
                $detail = $ws.Row($detailRow)
                $detail.OutlineLevel = 1
                $detail.Hidden       = $true
            }

            $ws.Row($groupStart).Collapsed = $true
        }

        $groupStart = $r
        $prevRun    = $curRun
        $prevHost   = $curHost
    }
}

function Format-DashboardSheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [switch]$ApplyStatusColors,
        [switch]$ApplyWeeklyColors
    )

    if (!(Test-Path $FilePath)) { return }

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets[$SheetName]
        if (-not $ws -or -not $ws.Dimension) { return }

        $ws.View.FreezePanes(2,2)
        $ws.Cells.AutoFitColumns(12,50)
        $ws.Cells[$ws.Dimension.Address].Style.WrapText = $true

        if ($SheetName -eq "Dashboard") {
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $ws.Row($r).Height       = 15
                $ws.Row($r).CustomHeight = $true
            }

            Apply-DashboardRowGrouping $ws
        }

        if ($ApplyStatusColors)  { Apply-WorksheetStatusColors $ws }
        if ($ApplyWeeklyColors)  { Apply-WeeklyReportColors   $ws }

        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
    }
}

function Get-LogLineTimestampString {
    param(
        [string]$Line
    )
    if ([string]::IsNullOrWhiteSpace($Line)) { return "Not found in line" }

    $m = [regex]::Match($Line, '\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}')
    if ($m.Success) { return $m.Value }

    $m = [regex]::Match($Line, '\d{2}[-/]\d{2}[-/]\d{4}\s+\d{2}:\d{2}:\d{2}')
    if ($m.Success) { return $m.Value }

    $m = [regex]::Match($Line, '\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2}')
    if ($m.Success) { return $m.Value }

    return "Not found in line"
}

function Set-WorksheetOrder ($FilePath) {
    if (!(Test-Path $FilePath)) { return }

    $desired = @("WeeklyReport","Green History","Green Summary","Download Dataset from Tableau","Dashboard")

    Start-Sleep -Milliseconds 250
    $p = $null
    try {
        $p = Open-ExcelPackage $FilePath
        foreach ($name in $desired) {
            $ws = $p.Workbook.Worksheets[$name]
            if ($null -ne $ws) {
                $p.Workbook.Worksheets.MoveToStart($name)
            }
        }
        $p.Save()
    }
    catch { }
    finally {
        if ($null -ne $p) { try { $p.Dispose() } catch {} }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

function Get-GreenSummaryNoteKey {
    param(
        [string]$Incident,
        [string]$Hostname
    )

    $inc  = if ([string]::IsNullOrWhiteSpace($Incident)) { '' } else { $Incident.Trim().ToUpper() }
    $hostKey = if ([string]::IsNullOrWhiteSpace($Hostname)) { '' } else { $Hostname.Trim().ToUpper() }

    if ([string]::IsNullOrWhiteSpace($inc) -or [string]::IsNullOrWhiteSpace($hostKey)) { return $null }
    return "$inc|$hostKey"
}

function Import-GreenSummaryNotes {
    param([string]$FilePath)

    $noteMap = @{}
    if (!(Test-Path $FilePath)) { return $noteMap }

    try {
        $rows = Import-Excel $FilePath -WorksheetName "GreenSummaryNotes" -ErrorAction SilentlyContinue
        foreach ($row in @($rows)) {
            $key = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
            if ([string]::IsNullOrWhiteSpace($key)) { continue }

            $noteMap[$key] = [PSCustomObject]@{
                Incident       = [string]$row.Incident
                Hostname       = [string]$row.Hostname
                ActionTaken    = [string]$row."Action Taken"
                ClosureRemark  = [string]$row."Closure Remark"
                NoteUpdatedOn  = [string]$row."Note Updated On"
            }
        }
    }
    catch { }

    return $noteMap
}

function Sync-GreenSummaryNotesFromSheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [hashtable]$NoteMap
    )

    if ($null -eq $NoteMap) { $NoteMap = @{} }
    if (!(Test-Path $FilePath)) { return $NoteMap }

    try {
        $rows = Import-Excel $FilePath -WorksheetName $SheetName -ErrorAction SilentlyContinue
        foreach ($row in @($rows)) {
            $key = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
            if ([string]::IsNullOrWhiteSpace($key)) { continue }

            $actionTaken   = [string]$row."Action Taken"
            $closureRemark = [string]$row."Closure Remark"
            $noteUpdatedOn = [string]$row."Note Updated On"

            if ([string]::IsNullOrWhiteSpace($actionTaken) -and [string]::IsNullOrWhiteSpace($closureRemark)) {
                continue
            }

            if ([string]::IsNullOrWhiteSpace($noteUpdatedOn)) {
                $noteUpdatedOn = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            }

            $NoteMap[$key] = [PSCustomObject]@{
                Incident       = [string]$row.Incident
                Hostname       = [string]$row.Hostname
                ActionTaken    = $actionTaken
                ClosureRemark  = $closureRemark
                NoteUpdatedOn  = $noteUpdatedOn
            }
        }
    }
    catch { }

    return $NoteMap
}

function Save-GreenSummaryNotes {
    param(
        [string]$FilePath,
        [hashtable]$NoteMap
    )

    if (!(Test-Path $FilePath)) { return }
    if ($null -eq $NoteMap) { $NoteMap = @{} }

    $rows = @()
    foreach ($entry in $NoteMap.GetEnumerator() | Sort-Object Name) {
        $n = $entry.Value
        if ($null -eq $n) { continue }

        if ([string]::IsNullOrWhiteSpace([string]$n.ActionTaken) -and [string]::IsNullOrWhiteSpace([string]$n.ClosureRemark)) {
            continue
        }

        $rows += [PSCustomObject]@{
            "Incident"        = [string]$n.Incident
            "Hostname"        = [string]$n.Hostname
            "Action Taken"    = [string]$n.ActionTaken
            "Closure Remark"  = [string]$n.ClosureRemark
            "Note Updated On" = [string]$n.NoteUpdatedOn
        }
    }

    if (@($rows).Count -eq 0) {
        $rows = @([PSCustomObject]@{
            "Incident"        = ""
            "Hostname"        = ""
            "Action Taken"    = ""
            "Closure Remark"  = ""
            "Note Updated On" = ""
        })
    }

    $rows |
        Export-Excel $FilePath `
            -WorksheetName "GreenSummaryNotes" `
            -ClearSheet `
            -BoldTopRow `
            -FreezeTopRow `
            -TableName "GreenSummaryNotesTbl" `
            -TableStyle Medium2

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets["GreenSummaryNotes"]
        if ($ws) {
            $ws.Hidden = 'Hidden'
            if ($ws.Dimension) { $ws.Cells.AutoFitColumns(12,50) }
        }
        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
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

function Get-TargetTZNow {
    # Returns current DateTime in the configured TargetTZ (falls back to local time).
    try {
        $tz = Get-WindowsTimeZone $global:TargetTZ
        return [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $tz).DateTime
    }
    catch {
        return (Get-Date)
    }
}

function Get-RunCycleId {
    try {
        $tz     = Get-WindowsTimeZone $global:TargetTZ
        $tzNow  = [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $tz)
        $abbrev = Get-TZAbbrev $tz.Id
        return ($tzNow.ToString("yyyyMMdd-HHmm") + "-" + $abbrev)
    }
    catch {
        return (Get-Date -Format "yyyyMMdd-HHmm")
    }
}


function Test-TSOutputValid ($OutputText) {
    $result = @{ Passed = $false; Reason = "" }

    if ([string]::IsNullOrWhiteSpace($OutputText)) {
        $result.Reason = "No terminal output captured"
        return $result
    }

    $sessionAttempted = $OutputText -match '(?i)Attempting to create remote session to'
    $connFailed       = $OutputText -match '(?i)Failed to connect to|WinRM cannot'
    $sessionClosed    = $OutputText -match '(?i)TS_MARKER\|SESSION=CLOSED|Remote session closed\.'

    $policyRetrievalOk = $OutputText -match '(?i)TS_MARKER\|POLICY_RETRIEVAL=OK'
    $policyEvalOk      = $OutputText -match '(?i)TS_MARKER\|POLICY_EVAL=OK'
    $scanCycleOk       = $OutputText -match '(?i)TS_MARKER\|SU_SCAN=OK|Software Update Scan Cycle triggered\.'
    $deployCycleOk     = $OutputText -match '(?i)TS_MARKER\|SU_DEPLOY=OK|Software Updates Deployment Evaluation Cycle triggered\.'
    $stateMsgOk        = $OutputText -match '(?i)TS_MARKER\|STATE_MSG=OK'

    $softDistOk        = $OutputText -match '(?i)TS_MARKER\|SOFTDIST=OK|SoftwareDistribution folder deleted successfully\.'
    $softDistFail      = $OutputText -match '(?i)TS_MARKER\|SOFTDIST=FAIL|ERROR: Failed to delete SoftwareDistribution folder after \d+ attempts\.'

    $wuServiceOk       = $OutputText -match '(?i)TS_MARKER\|WUSERVICE=OK|Windows Update service set to ''Automatic'' and started\.'
    $wuServiceFail     = $OutputText -match '(?i)TS_MARKER\|WUSERVICE=FAIL|Failed to enable/start ''wuauserv'''

    if ($connFailed) {
        $result.Reason = "Remote session failed - WinRM/connectivity error"
    }
    elseif ($sessionAttempted -and -not $sessionClosed) {
        $result.Reason = "Session opened but script did not complete cleanly"
    }
    elseif (-not $policyRetrievalOk) {
        $result.Reason = "Machine Policy Retrieval cycle was not confirmed"
    }
    elseif (-not $policyEvalOk) {
        $result.Reason = "Machine Policy Evaluation cycle was not confirmed"
    }
    elseif (-not $scanCycleOk) {
        $result.Reason = "Software Update Scan Cycle was not confirmed"
    }
    elseif (-not $deployCycleOk) {
        $result.Reason = "Software Updates Deployment Evaluation Cycle was not confirmed"
    }
    elseif (-not $stateMsgOk) {
        $result.Reason = "Send Unsent State Message cycle was not confirmed"
    }
    elseif ($softDistFail) {
        $result.Reason = "SoftwareDistribution cleanup failed after all retries"
    }
    elseif (-not $softDistOk) {
        $result.Reason = "SoftwareDistribution cleanup could not be confirmed"
    }
    elseif ($wuServiceFail) {
        $result.Reason = "Windows Update service was not re-enabled correctly"
    }
    elseif (-not $wuServiceOk) {
        $result.Reason = "Windows Update service re-enable could not be confirmed"
    }
    elseif (-not $sessionClosed) {
        $result.Reason = "Script did not reach a clean completion"
    }
    else {
        $result.Passed = $true
        $result.Reason = "All key steps verified in output"
    }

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

function Get-DescriptionsFromIncidentText {
    param(
        [string]$Text,
        [array]$ControlMap
    )

    $results = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }

    function _NormText ([string]$s) {
        if ([string]::IsNullOrWhiteSpace($s)) { return "" }
        return (($s.ToLower() -replace '[^\w\s\>\-\.\/\(\)&]', ' ' -replace '\s+', ' ').Trim())
    }

    $rawText  = [string]$Text
    $normText = _NormText $rawText

    if ($ControlMap) {
        foreach ($ctrl in $ControlMap) {
            $ctrlDesc = [string]$ctrl."Control Description"
            if ([string]::IsNullOrWhiteSpace($ctrlDesc)) { continue }

            $normCtrl = _NormText $ctrlDesc
            if ([string]::IsNullOrWhiteSpace($normCtrl)) { continue }

            if ($normText -like "*$normCtrl*") {
                if (-not $results.Contains($ctrlDesc)) { [void]$results.Add($ctrlDesc) }
            }
        }
    }

    if ($results.Count -eq 0) {
        $pattern = '(?ms)(?:^|\r?\n)\s*Description\s*:\s*(.+?)(?=(?:\r?\n\s*Description\s*:)|(?:\r?\n\s*[A-Za-z][A-Za-z0-9 \-/\(\)&]{1,40}\s*:)|\z)'
        $matches = [regex]::Matches($rawText, $pattern)

        foreach ($m in $matches) {
            $clean = ([string]$m.Groups[1].Value -replace '\r?\n', ' ' -replace '\s+', ' ').Trim(" `t`r`n-")
            if (-not [string]::IsNullOrWhiteSpace($clean) -and -not $results.Contains($clean)) {
                [void]$results.Add($clean)
            }
        }
    }

    if ($results.Count -eq 0) {
        $fallback = [regex]::Match($rawText, 'Description[:\s]+(.+)')
        if ($fallback.Success) {
            $line = ($fallback.Groups[1].Value -replace '\r?\n', ' ' -replace '\s+', ' ').Trim()
            $splitPattern = '\s+(?=(?:Microsoft Operating System \(OS\) Build Security Update|[A-Z0-9][A-Za-z0-9\-\./&\(\) ]+ updates are overdue))'
            $parts = $line -split $splitPattern

            foreach ($part in $parts) {
                $clean = $part.Trim()
                if (-not [string]::IsNullOrWhiteSpace($clean) -and -not $results.Contains($clean)) {
                    [void]$results.Add($clean)
                }
            }
        }
    }

    return @($results | Sort-Object Length, @{ Expression = { $_ } })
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
        elseif ($ExecStatus -match "SoftwareDistribution") { "- SoftwareDistribution cleanup could not be confirmed." }
        elseif ($ExecStatus -match "Windows Update service") { "- Windows Update service could not be re-enabled correctly." }
        elseif ($ExecStatus -match "Policy|Scan Cycle|Deployment Evaluation|State Message") { "- One or more SCCM patch cycles could not be confirmed." }
        elseif ($ExecStatus -match "steps did not complete|did not complete cleanly") { "- Session opened but maintenance steps did not complete." }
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
    return "$header`n$gpDetail`n- Triggered SCCM Machine Policy Retrieval, Machine Policy Evaluation, Software Update Scan, Deployment Evaluation, and Send Unsent State Message cycles.`n- Stopped and disabled wuauserv.`n$sdDetail`n- Re-enabled wuauserv with Automatic startup and restarted it.`n- Remote session disconnected cleanly.`n- System uptime: $uptimeLine"
}

function Get-ManualActionPlan {
    param([string]$ControlName)

    $normalizedControl = if ([string]::IsNullOrWhiteSpace($ControlName)) { '' } else { $ControlName.Trim().ToUpper() }

    switch ($normalizedControl) {
        'CSEC.EP.13' {
            return [PSCustomObject]@{
                ControlName      = 'CSEC.EP.13'
                TSResult         = 'Manual Action required'
                ExecutionStatus  = 'CSEC.EP.13 - Update Mozilla Firefox or uninstall old version'
                Remarks          = 'KB0030122 | OPL: Windows Patch and Update Master'
                TerminalOutput   = 'Manual action path selected. Child TS script not executed for this control.'
                SummaryBody      = @(
                    'Firefox Uninstallation',
                    '',
                    '- Uninstalled Mozilla Firefox Version 143.0.',
                    '- Latest version of Mozilla Firefox is installed on the device.',
                    '- Verified no further action is required from our end.',
                    '- OPL: Windows Patch and Update Master',
                    '- KB0030122',
                    '',
                    'Issue resolved after remediation. System is now compliant.'
                ) -join "`n"
            }
        }
        'CSEC.EP.16' {
            return [PSCustomObject]@{
                ControlName      = 'CSEC.EP.16'
                TSResult         = 'Manual Action required'
                ExecutionStatus  = 'CSEC.EP.16 - VMware Tools update required'
                Remarks          = 'KB0030122 | OPL: Windows Patch and Update Master'
                TerminalOutput   = 'Manual action path selected. Child TS script not executed for this control.'
                SummaryBody      = @(
                    'VMware Tools update',
                    '',
                    '- Logged in to the VDI from vSphere.',
                    '- Updated VMware Tools from \\genmills\desktop\Utilities\VMware\Tools.',
                    '- Restarted the VDI.',
                    '- Verified that no further action is required from our end.',
                    '- OPL: Windows Patch and Update Master',
                    '- KB0030122',
                    '',
                    'Updated VMware Tools.'
                ) -join "`n"
            }
        }
        default { return $null }
    }
}

function Build-ManualActionWorkNotes {
    param(
        [string]$Hostname,
        [psobject]$ManualPlan
    )

    $dateStamp = Get-Date -Format "dd MMM yyyy, HH:mm"
    $divider   = "-" * 45
    $header    = "Date: $dateStamp`n$divider`nHostname : $Hostname`n"
    return "$header`n$($ManualPlan.SummaryBody)"
}


# ==============================================================================
# GREEN REPORTING ENGINE
# ==============================================================================
# Green Summary = latest run cycle only, one row per Incident + Hostname.
# Green History = APPEND-ONLY timestamped snapshots (see Build-GreenHistoryAppend).
#
# QUALIFICATION RULE (zero false positives)
#   For one Incident + Hostname group, look only at rows that have a Control Name.
#     - Any control RED/AMBER/OTHER  -> NOT reported.
#     - All GREEN                    -> "GREEN".
#     - GREEN + BLANK (no red/amber) -> "GREEN+BLANK" (review).
#     - All BLANK                    -> NOT reported.
# ==============================================================================

function Get-GreenStatusClass {
    param([string]$RawStatus)

    if ([string]::IsNullOrWhiteSpace($RawStatus)) { return 'BLANK' }

    $s = $RawStatus.Trim().ToUpper()

    if ($s -eq 'GREEN') { return 'GREEN' }
    if ($s -eq 'RED')   { return 'RED' }
    if ($s -eq 'AMBER' -or $s -eq 'YELLOW') { return 'AMBER' }
    return 'OTHER'
}

function Get-GreenGroupResult {
    param(
        [array]$GroupRows,
        [hashtable]$NoteMap
    )

    if (-not $GroupRows -or @($GroupRows).Count -eq 0) { return $null }

    $runCycle = [string]$GroupRows[0]."Run Cycle"
    $incident = [string]$GroupRows[0].Incident
    $hostname = [string]$GroupRows[0].Hostname

    $controlNames = @()
    $seen         = @{}
    $countGreen   = 0
    $countRed     = 0
    $countAmber   = 0
    $countBlank   = 0
    $countOther   = 0
    $haveControl  = $false

    foreach ($row in $GroupRows) {
        $cnRaw = [string]$row."Control Name"
        if ([string]::IsNullOrWhiteSpace($cnRaw)) { continue }

        $haveControl = $true
        $cnTrim = $cnRaw.Trim()
        $cnKey  = $cnTrim.ToUpper()

        if (-not $seen.ContainsKey($cnKey)) {
            $seen[$cnKey] = $true
            $controlNames += $cnTrim
        }

        $class = Get-GreenStatusClass -RawStatus ([string]$row."Ctrl Stts Cd")
        if     ($class -eq 'GREEN') { $countGreen++ }
        elseif ($class -eq 'RED')   { $countRed++ }
        elseif ($class -eq 'AMBER') { $countAmber++ }
        elseif ($class -eq 'BLANK') { $countBlank++ }
        else                        { $countOther++ }
    }

    if (-not $haveControl) { return $null }

    if ($countRed -gt 0 -or $countAmber -gt 0 -or $countOther -gt 0) { return $null }

    $summaryStatus = ''
    $remarkText    = ''
    if ($countGreen -gt 0 -and $countBlank -eq 0) {
        $summaryStatus = 'GREEN'
        $remarkText    = 'All control rows are explicitly GREEN.'
    }
    elseif ($countGreen -gt 0 -and $countBlank -gt 0) {
        $summaryStatus = 'GREEN+BLANK'
        $remarkText    = 'Review required: one or more control rows are blank.'
    }
    else {
        return $null
    }

    $sortedControls     = @($controlNames | Sort-Object)
    $controlNamesJoined = [string]($sortedControls -join ', ')
    $descCount          = @($sortedControls).Count

    $noteAction  = ''
    $noteClosure = ''
    $noteUpdated = ''
    $noteKey = Get-GreenSummaryNoteKey -Incident $incident -Hostname $hostname
    if ($noteKey -and ($null -ne $NoteMap) -and $NoteMap.ContainsKey($noteKey)) {
        $noteObj = $NoteMap[$noteKey]
        if ($null -ne $noteObj) {
            $noteAction  = [string]$noteObj.ActionTaken
            $noteClosure = [string]$noteObj.ClosureRemark
            $noteUpdated = [string]$noteObj.NoteUpdatedOn
        }
    }

    return [PSCustomObject]@{
        "Run Cycle"         = $runCycle
        "Incident"          = $incident
        "Hostname"          = $hostname
        "Description Count" = $descCount
        "Ctrl Stts Cd"      = $summaryStatus
        "Control Name"      = $controlNamesJoined
        "Remark"            = $remarkText
        "Action Taken"      = $noteAction
        "Closure Remark"    = $noteClosure
        "Note Updated On"   = $noteUpdated
    }
}

function Get-GreenQualifiedRows {
    param(
        [array]$DashboardRows,
        [hashtable]$NoteMap,
        [switch]$LatestRunOnly
    )

    if (-not $DashboardRows -or @($DashboardRows).Count -eq 0) { return @() }
    if ($null -eq $NoteMap) { $NoteMap = @{} }

    $latestRunCycle = ''
    foreach ($row in $DashboardRows) {
        $rc = [string]$row."Run Cycle"
        if (-not [string]::IsNullOrWhiteSpace($rc) -and ([string]::CompareOrdinal($rc, $latestRunCycle) -gt 0)) {
            $latestRunCycle = $rc
        }
    }
    if ([string]::IsNullOrWhiteSpace($latestRunCycle)) { return @() }

    $latestYM = ''
    if ($latestRunCycle -match '^(\d{4})(\d{2})') {
        $latestYM = "$($Matches[1])$($Matches[2])"
    }

    $groups = @{}
    foreach ($row in $DashboardRows) {
        $rc  = [string]$row."Run Cycle"
        $inc = [string]$row.Incident
        $hn  = [string]$row.Hostname

        if ([string]::IsNullOrWhiteSpace($rc) -or
            [string]::IsNullOrWhiteSpace($inc) -or
            [string]::IsNullOrWhiteSpace($hn)) { continue }

        if ($LatestRunOnly) {
            if ($rc -ne $latestRunCycle) { continue }
        }
        else {
            $rowYM = ''
            if ($rc -match '^(\d{4})(\d{2})') { $rowYM = "$($Matches[1])$($Matches[2])" }
            if ($latestYM -ne '' -and $rowYM -ne $latestYM) { continue }
        }

        $incN  = $inc.Trim().ToUpper()
        $hostN = $hn.Trim().ToUpper()
        $runN  = $rc.Trim().ToUpper()

        if ($LatestRunOnly) { $key = "$incN|$hostN" }
        else                { $key = "$runN|$incN|$hostN" }

        if (-not $groups.ContainsKey($key)) { $groups[$key] = @() }
        $groups[$key] += $row
    }

    $bySort = @{}
    foreach ($key in @($groups.Keys)) {
        $rec = Get-GreenGroupResult -GroupRows @($groups[$key]) -NoteMap $NoteMap
        if ($null -eq $rec) { continue }

        $rcDigits = ([string]$rec."Run Cycle") -replace '\D', ''
        $rcNum = [long]0
        [void][long]::TryParse($rcDigits, [ref]$rcNum)
        $rcInverted = 999999999999999 - $rcNum
        $sortKey = ('{0:D15}|{1}|{2}' -f $rcInverted, ([string]$rec."Hostname").ToUpper(), ([string]$rec."Incident").ToUpper())

        $uniqueKey = $sortKey
        $suffix = 0
        while ($bySort.ContainsKey($uniqueKey)) {
            $suffix++
            $uniqueKey = "$sortKey~$suffix"
        }
        $bySort[$uniqueKey] = $rec
    }

    if ($bySort.Count -eq 0) { return @() }

    $orderedKeys = @($bySort.Keys | Sort-Object)
    $out = @()
    foreach ($k in $orderedKeys) { $out += $bySort[$k] }
    return @($out)
}

function Build-GreenHistoryAppend {
    # Append-only Green History. Adds a timestamped snapshot of the currently
    # qualifying green hosts to whatever history already exists, preserving all
    # prior snapshots and merging remarks by Incident|Hostname.
    param(
        [array]$CurrentQualifiedRows,   # from Get-GreenQualifiedRows -LatestRunOnly
        [array]$ExistingHistoryRows,    # rows already on the Green History sheet
        [hashtable]$NoteMap,
        [string]$CapturedOn             # 'yyyy-MM-dd HH:mm:ss' (target timezone)
    )

    if ($null -eq $NoteMap) { $NoteMap = @{} }

    # Which base run cycles already appear in history? (first capture keeps the real ID)
    $seenBaseRun = @{}
    foreach ($ex in @($ExistingHistoryRows)) {
        $rcText = [string]$ex."Run Cycle"
        if ($rcText -match '(\d{8}-\d{4})') { $seenBaseRun[$Matches[1]] = $true }
    }

    # Build the new snapshot rows
    $snapshot = @()
    foreach ($row in @($CurrentQualifiedRows)) {
        $baseId = [string]$row."Run Cycle"
        $rcDisplay = if ($seenBaseRun.ContainsKey($baseId)) { "Refresh only (base: $baseId)" } else { $baseId }

        $inc = [string]$row."Incident"
        $hn  = [string]$row."Hostname"
        $noteAction = ''; $noteClosure = ''; $noteUpdated = ''
        $nk = Get-GreenSummaryNoteKey -Incident $inc -Hostname $hn
        if ($nk -and $NoteMap.ContainsKey($nk)) {
            $n = $NoteMap[$nk]
            $noteAction  = [string]$n.ActionTaken
            $noteClosure = [string]$n.ClosureRemark
            $noteUpdated = [string]$n.NoteUpdatedOn
        }

        $snapshot += [PSCustomObject]@{
            "Captured On"       = $CapturedOn
            "Run Cycle"         = $rcDisplay
            "Incident"          = $inc
            "Hostname"          = $hn
            "Description Count" = $row."Description Count"
            "Ctrl Stts Cd"      = [string]$row."Ctrl Stts Cd"
            "Control Name"      = [string]$row."Control Name"
            "Remark"            = [string]$row."Remark"
            "Action Taken"      = $noteAction
            "Closure Remark"    = $noteClosure
            "Note Updated On"   = $noteUpdated
        }
    }

    # Normalize existing rows to the same shape.
    # Back-stamp old rows that have a blank Captured On using their base Run Cycle time
    # (format yyyyMMdd-HHmm -> yyyy-MM-dd HH:mm:00) so they do not collapse under a blank block.
    $normExisting = @()
    foreach ($ex in @($ExistingHistoryRows)) {
        if ([string]::IsNullOrWhiteSpace([string]$ex."Hostname")) { continue }

        $capOn = [string]$ex."Captured On"
        if ([string]::IsNullOrWhiteSpace($capOn)) {
            $rcRaw = [string]$ex."Run Cycle"
            if ($rcRaw -match '(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})') {
                $capOn = "$($Matches[1])-$($Matches[2])-$($Matches[3]) $($Matches[4]):$($Matches[5]):00"
            }
        }

        $normExisting += [PSCustomObject]@{
            "Captured On"       = $capOn
            "Run Cycle"         = [string]$ex."Run Cycle"
            "Incident"          = [string]$ex."Incident"
            "Hostname"          = [string]$ex."Hostname"
            "Description Count" = $ex."Description Count"
            "Ctrl Stts Cd"      = [string]$ex."Ctrl Stts Cd"
            "Control Name"      = [string]$ex."Control Name"
            "Remark"            = [string]$ex."Remark"
            "Action Taken"      = [string]$ex."Action Taken"
            "Closure Remark"    = [string]$ex."Closure Remark"
            "Note Updated On"   = [string]$ex."Note Updated On"
        }
    }

    # Merge + dedup by Captured On | Incident | Hostname (snapshot wins on same key)
    $merged = @{}
    foreach ($r in @($normExisting + $snapshot)) {
        $key = ('{0}|{1}|{2}' -f ([string]$r."Captured On"), ([string]$r."Incident").ToUpper(), ([string]$r."Hostname").ToUpper())
        $merged[$key] = $r
    }
    if ($merged.Count -eq 0) { return @() }

    # Order newest-first via a STRING sort key only (PS 5.1 safe)
    $bySort = @{}
    foreach ($k in @($merged.Keys)) {
        $r = $merged[$k]
        $tsDigits = ([string]$r."Captured On") -replace '\D',''
        $tsNum = [long]0; [void][long]::TryParse($tsDigits, [ref]$tsNum)
        $tsInverted = 99999999999999999 - $tsNum
        $sortKey = ('{0:D18}|{1}' -f $tsInverted, ([string]$r."Hostname").ToUpper())
        $uniqueKey = $sortKey; $suffix = 0
        while ($bySort.ContainsKey($uniqueKey)) { $suffix++; $uniqueKey = "$sortKey~$suffix" }
        $bySort[$uniqueKey] = $r
    }

    $out = @()
    foreach ($k in @($bySort.Keys | Sort-Object)) { $out += $bySort[$k] }
    return ,@($out)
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

    Write-Host "=== Windows Patch Remediation Tool v12 ===" -ForegroundColor Cyan
    Write-Host "  (Run Cycle timezone: $tzAbbrev)" -ForegroundColor DarkGray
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
        Write-Host "`n  '$choice' is not valid." -ForegroundColor Yellow
        Read-Host "  Press Enter..." | Out-Null
        continue
    }

    if ($choice -eq "0") {
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break
    }

    $RanSomething = $false

    if ($choice -in @("3","4")) {
        $RunCycle = Get-RunCycleId
        $TempPath = "$env:TEMP\PatchAuto_$RunCycle"
    }

    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames from incident export..." -ForegroundColor Cyan
        if (!(Test-Path $global:IncidentExport)) {
            Write-Host "  [!] Incident export not found: $global:IncidentExport" -ForegroundColor Red
            Write-Host "  Export from ServiceNow as Incident.xlsx and place in Input folder." -ForegroundColor Yellow
            Read-Host "  Press Enter..." | Out-Null
        } else {
            $rows = Import-Excel $global:IncidentExport
            $output = @()

            foreach ($r in $rows) {
                if (!$r.Number) { continue }

                $hostname = $null
                if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
                    $hostname = $Matches[1].ToUpper()
                }

                $explicitControls = @(Get-ControlEntriesFromIncidentText -Text $r.Description -ControlMap $global:ControlMap)
                $rowSeenControlNames = New-Object System.Collections.Generic.HashSet[string]
                $rowSeenDescriptions = New-Object System.Collections.Generic.HashSet[string]

                function _NormDesc ([string]$s) {
                    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
                    return (($s.ToLower() -replace '[^\w\s]',' ' -replace '\s+',' ').Trim())
                }

                foreach ($ctrl in $explicitControls) {
                    if ([string]::IsNullOrWhiteSpace([string]$ctrl.ControlName)) { continue }

                    $ctrlNameKey = ([string]$ctrl.ControlName).Trim().ToUpper()
                    if ($rowSeenControlNames.Contains($ctrlNameKey)) { continue }

                    [void]$rowSeenControlNames.Add($ctrlNameKey)

                    $explicitDescNorm = _NormDesc ([string]$ctrl.ControlDescription)
                    if (-not [string]::IsNullOrWhiteSpace($explicitDescNorm)) {
                        [void]$rowSeenDescriptions.Add($explicitDescNorm)
                    }

                    $output += [PSCustomObject]@{
                        Incident    = $r.Number
                        Hostname    = $hostname
                        Description = if ([string]::IsNullOrWhiteSpace([string]$ctrl.ControlDescription)) {
                            $ctrl.ControlName
                        }
                        else {
                            "$($ctrl.ControlDescription) ($($ctrl.ControlName))"
                        }
                        ControlName = $ctrl.ControlName
                    }
                }

                $descList = Get-DescriptionsFromIncidentText -Text $r.Description -ControlMap $global:ControlMap
                if (-not $descList -or $descList.Count -eq 0) {
                    $descList = @($null)
                }

                foreach ($desc in $descList) {
                    $mappedControls = $null
                    $mapTier = ""

                    if ($desc -and $rowSeenDescriptions.Contains((_NormDesc $desc))) {
                        continue
                    }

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
                        if ($mapTier -ne "T1-Exact") {
                            Write-Host "    [~] $hostname mapped via $mapTier --> $desc" -ForegroundColor Yellow
                        }

                        foreach ($m in $mappedControls) {
                            $mappedControlName = ([string]$m."Control Name").Trim().ToUpper()

                            if ($rowSeenControlNames.Contains($mappedControlName)) {
                                continue
                            }

                            [void]$rowSeenControlNames.Add($mappedControlName)

                            $output += [PSCustomObject]@{
                                Incident    = $r.Number
                                Hostname    = $hostname
                                Description = "$($m.'Control Description') ($($m.'Control Name'))"
                                ControlName = $m."Control Name"
                            }
                        }
                    }
                    elseif ($hostname -and $desc) {
                        Write-Host "    [!] $hostname -- no mapping for: $desc" -ForegroundColor Red
                        $output += [PSCustomObject]@{
                            Incident    = $r.Number
                            Hostname    = $hostname
                            Description = $desc
                            ControlName = $null
                        }
                    }
                }
            }

            if (@($output).Count -eq 0) {
                Write-Host "  No hostnames extracted." -ForegroundColor Yellow
            }
            else {
                $output |
                    Sort-Object Incident, Hostname, ControlName -Unique |
                    Export-Excel $global:HostnameFile `
                        -WorksheetName Hostnames `
                        -AutoSize `
                        -ClearSheet `
                        -BoldTopRow

                $hnPkg = $null
                try {
                    $hnPkg = Open-ExcelPackage $global:HostnameFile
                    $hnWs  = $hnPkg.Workbook.Worksheets["Hostnames"]
                    if ($hnWs -and $hnWs.Dimension) {
                        $hnWs.Cells[$hnWs.Dimension.Address].Style.WrapText = $false
                        $hnWs.Cells.AutoFitColumns(12,50)
                    }
                    $hnPkg.Save()
                }
                catch { }
                finally {
                    if ($hnPkg) { $hnPkg.Dispose() }
                    [System.GC]::Collect()
                    [System.GC]::WaitForPendingFinalizers()
                }

                Write-Host "  Extracted $(@($output).Count) records." -ForegroundColor Green

                $uniqueControls = @($output | Where-Object { $_.ControlName } | Select-Object -ExpandProperty ControlName -Unique | Sort-Object)
                if ($uniqueControls.Count -gt 0 -and (Test-Path $global:MasterDashboard)) {
                    try {
                        $uniqueControls | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                            Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DownloadDatasetTbl" -TableStyle Medium2
                        Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Download Dataset from Tableau"
                    } catch {}
                }
            }

            Write-Host "  [OK] Stage 1 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }

    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Pinging hosts..." -ForegroundColor Cyan
        if (!(Test-Path $global:HostnameFile)) {
            Write-Host "  [!] Run Option 1 first." -ForegroundColor Red
        }
        else {
            $hosts = Import-Excel $global:HostnameFile
            $pingResults = @()

            $uniqueHosts = @(
                $hosts |
                Where-Object { $_.Hostname } |
                Select-Object -ExpandProperty Hostname -Unique |
                Sort-Object
            )

            $pingLookup = @{}

            foreach ($hostName in $uniqueHosts) {
                Write-Host -NoNewline "  Pinging $hostName... "
                $alive = Test-Connection $hostName -Count 1 -Quiet -ErrorAction SilentlyContinue

                if ($alive) {
                    Write-Host "[Online]" -ForegroundColor Green
                    $pingLookup[$hostName.ToUpper()] = "Online"
                }
                else {
                    Write-Host "[Offline]" -ForegroundColor DarkGray
                    $pingLookup[$hostName.ToUpper()] = "Offline"
                }

                Start-Sleep -Milliseconds 300
            }

            foreach ($h in $hosts) {
                $hostKey = ([string]$h.Hostname).Trim().ToUpper()
                $PS = if ($pingLookup.ContainsKey($hostKey)) { $pingLookup[$hostKey] } else { "Offline" }

                $pingResults += [PSCustomObject]@{
                    Incident    = $h.Incident
                    Hostname    = $h.Hostname
                    ControlName = $h.ControlName
                    PingStatus  = $PS
                }
            }

            $pingResults | Export-Excel $global:PingFile -WorksheetName PingResults -AutoSize -ClearSheet -BoldTopRow -FreezeTopRow -TableName "PingResultsTbl" -TableStyle Medium2

            $on  = @($pingResults | Where-Object { $_.PingStatus -eq "Online"  }).Count
            $off = @($pingResults | Where-Object { $_.PingStatus -eq "Offline" }).Count

            Write-Host "  Done. Online: $on  Offline: $off" -ForegroundColor Green
            Write-Host "  [OK] Stage 2 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }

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

    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
        $targets = @()

        if ($choice -eq "5") {
            $SingleHost = (Read-Host "  Enter Target Hostname").Trim().ToUpper()
            if ([string]::IsNullOrWhiteSpace($SingleHost)) {
                Write-Host "  Empty hostname." -ForegroundColor Yellow
                continue
            }

            $existingRecord = $master | Where-Object { $_.Hostname -eq $SingleHost } | Select-Object -Last 1
            $SingleInc  = if ($existingRecord -and $existingRecord.Incident) { $existingRecord.Incident } else { "" }
            $SingleCtrl = if ($existingRecord -and $existingRecord."Control Name") { $existingRecord."Control Name" } else { "" }

            Write-Host -NoNewline "  Pinging $SingleHost... "
            $alive = Test-Connection $SingleHost -Count 1 -Quiet -ErrorAction SilentlyContinue
            if ($alive) {
                Write-Host "[Online]" -ForegroundColor Green
                $PingStat = "Online"
            }
            else {
                Write-Host "[Offline]" -ForegroundColor DarkGray
                $PingStat = "Offline"
            }

            $targets = @(
                [PSCustomObject]@{
                    Hostname    = $SingleHost
                    Incident    = $SingleInc
                    ControlName = $SingleCtrl
                    PingStatus  = $PingStat
                }
            )
        }
        else {
            if (!(Test-Path $global:PingFile)) {
                Write-Host "  Ping results not found." -ForegroundColor Yellow
            }
            else {
                $targets = Import-Excel $global:PingFile
            }
        }

        if (@($targets).Count -gt 0 -and (Test-Path $global:TSScript)) {
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            $tsCache = @{}

            foreach ($t in $targets) {
                $Hostname      = $t.Hostname
                $Incident      = $t.Incident
                $Ping          = $t.PingStatus
                $ControlName   = $t.ControlName
                $hostKey       = ([string]$Hostname).Trim().ToUpper()
                $manualPlan    = Get-ManualActionPlan -ControlName $ControlName
                $remarksValue  = ""

                if ($manualPlan) {
                    Write-Host "  [Manual]  $Hostname --> $ControlName" -ForegroundColor Cyan

                    $TSResult       = $manualPlan.TSResult
                    $ExecStatus     = $manualPlan.ExecutionStatus
                    $TerminalOutput = $manualPlan.TerminalOutput
                    $Uptime         = "Unavailable"
                    $Reboot         = "Not Applicable"
                    $FullOutput     = "Manual action required - child TS script not executed for this control."
                    $remarksValue   = $manualPlan.Remarks
                    $TSSummary      = Build-ManualActionWorkNotes -Hostname $Hostname -ManualPlan $manualPlan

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
                        "Remarks"                = $remarksValue
                    }

                    continue
                }

                if ($tsCache.ContainsKey($hostKey)) {
                    $cached = $tsCache[$hostKey]

                    Write-Host "  [Cached]  Reusing TS result for $Hostname --> $ControlName" -ForegroundColor Cyan

                    $TSResult       = $cached.TSResult
                    $ExecStatus     = "TS already executed for this host under control $($cached.ControlName); reused result"
                    $TerminalOutput = $cached.TerminalOutput
                    $Uptime         = $cached.Uptime
                    $Reboot         = $cached.Reboot
                    $FullOutput     = $cached.FullOutput
                    $remarksValue   = ""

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
                        "Remarks"                = $remarksValue
                    }

                    continue
                }

                if ($choice -ne "5") {
                    if ($Ping -eq "Online") {
                        Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green
                    }
                    else {
                        Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray
                    }
                }

                $TSResult       = ""
                $ExecStatus     = ""
                $TerminalOutput = ""
                $Uptime         = "Unavailable"
                $Reboot         = ""
                $FullOutput     = ""
                $remarksValue   = ""

                $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                if ($prevSuccess -and $choice -eq "5") {
                    Write-Host "    [i] Already patched in cycle $($prevSuccess.'Run Cycle')." -ForegroundColor Yellow
                    $force = Read-Host "    Force anyway? (Y/N)"
                    if ($force -match "^[Yy]") { $prevSuccess = $null }
                }

                if ($prevSuccess) {
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                    $TerminalOutput = "TS previously completed."
                    $Reboot         = $prevSuccess."Reboot Status"
                }
                elseif ($Ping -eq "Offline") {
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Execution skipped - system offline"
                    $TerminalOutput = "System offline."
                    $Reboot         = "Unknown"
                }
                else {
                    Write-Host "    Checking reboot status... " -NoNewline
                    $rebootResult = Test-PendingReboot $Hostname
                    $Reboot = $rebootResult.Status

                    if ($Reboot -match "Pending|High Uptime") {
                        Write-Host $Reboot -ForegroundColor Yellow
                    }
                    else {
                        Write-Host $Reboot -ForegroundColor Green
                    }

                    try {
                        if ($choice -eq "5") {
                            Write-Host "    ---- TS Output: $Hostname ----" -ForegroundColor DarkCyan
                            $outputLines = New-Object 'System.Collections.Generic.List[string]'

                            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $global:TSScript $Hostname 2>&1 | ForEach-Object {
                                $line = [string]$_
                                Write-Host "    $line"
                                $outputLines.Add($line)
                            }

                            Write-Host "    ---- End TS Output ----" -ForegroundColor DarkCyan
                            $FullOutput = $outputLines -join "`n"
                            if (!$FullOutput) { $FullOutput = "" }
                        }
                        else {
                            $stdout = "$TempPath\$Hostname.out.txt"
                            $stderr = "$TempPath\$Hostname.err.txt"
                            $argString = "-NoProfile -ExecutionPolicy Bypass -File `"$global:TSScript`" `"$Hostname`""

                            Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -ArgumentList $argString -Wait -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                            $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                            if (!$FullOutput) { $FullOutput = "" }

                            Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        }

                        $verification = Test-TSOutputValid $FullOutput
                        if ($verification.Passed) {
                            $TSResult   = "Success"
                            $ExecStatus = "Maintenance cycle completed."
                        }
                        else {
                            $TSResult   = "Failed"
                            $ExecStatus = "Incomplete: $($verification.Reason)"
                        }

                        $TerminalOutput = ($FullOutput -split "`r?`n" | Where-Object { $_ -match '\S' }) -join "`n"
                        if (-not $TerminalOutput) { $TerminalOutput = "No output." }

                        try {
                            $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                            $span = (Get-Date) - $os.LastBootUpTime
                            $Uptime = "{0}d {1}h {2}m" -f $span.Days, $span.Hours, $span.Minutes
                        }
                        catch {
                            $Uptime = "Unavailable"
                        }
                    }
                    catch {
                        $TSResult       = "Failed"
                        $ExecStatus     = "Error: $($_.Exception.Message)"
                        $TerminalOutput = $_.Exception.Message
                    }
                }

                $TSSummary = Build-WorkNotes -Hostname $Hostname -TSResult $TSResult -ExecStatus $ExecStatus -Ping $Ping -Uptime $Uptime -FullOutput $FullOutput

                if (-not $tsCache.ContainsKey($hostKey)) {
                    $tsCache[$hostKey] = @{
                        ControlName    = $ControlName
                        TSResult       = $TSResult
                        TerminalOutput = $TerminalOutput
                        Uptime         = $Uptime
                        Reboot         = $Reboot
                        FullOutput     = $FullOutput
                    }
                }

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
                    "Remarks"                = $remarksValue
                }
            }

            if ($choice -eq "5") {
                while (Test-FileLock $global:MasterDashboard) {
                    Read-Host "  [!] Dashboard open in Excel. Close it and press Enter."
                }

                if (Test-Path $global:MasterDashboard) {
                    Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
                    Maintain-Backups
                }

                Get-SortedDashboardRows $master |
                    Export-Excel $global:MasterDashboard `
                        -WorksheetName "Dashboard" `
                        -ClearSheet `
                        -BoldTopRow `
                        -FreezeTopRow `
                        -TableName "DashboardTbl" `
                        -TableStyle Medium2

                Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Dashboard" -ApplyStatusColors

                Set-WorksheetOrder $global:MasterDashboard
            }

            Write-Host "  [OK] Stage 3 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }

    if ($choice -in @("3","6")) {
        Write-Host "`n[STAGE 4] Auto-Renaming Extracts and Refreshing Control Status..." -ForegroundColor Cyan
        if (!(Test-Path $global:ControlDataPath)) { New-Item $global:ControlDataPath -ItemType Directory -Force | Out-Null }
        if (Test-Path $global:RawExtractsPath) {
            $rawFiles = Get-ChildItem -Path $global:RawExtractsPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }
            foreach ($file in $rawFiles) {
                try {
                    $peekData = Import-Excel $file.FullName -EndRow 20 -NoHeader -ErrorAction Stop; $foundControlName = $null
                    foreach ($row in $peekData) {
                        foreach ($prop in $row.PSObject.Properties) {
                            $match = [regex]::Match([string]$prop.Value, "(?i)CSEC[\.\-][A-Z0-9\.\-]+")
                            if ($match.Success) { $foundControlName = ($match.Value.TrimEnd('.-')) -replace '[\\\/\:\*\?\"<>\|]',''; break }
                        }
                        if ($foundControlName) { break }
                    }
                    if ($foundControlName) { Move-Item -Path $file.FullName -Destination (Join-Path $global:ControlDataPath "$foundControlName.xlsx") -Force; Write-Host "    [+] $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green }
                } catch { Write-ErrorLog "Rename failed for $($file.Name): $($_.Exception.Message)" }
            }
        }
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
        $RefreshCycle = $null
        if ($choice -eq "6") {
            $RefreshCycle = $master | Where-Object { $_."Run Cycle" } | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
        } else {
            $RefreshCycle = $RunCycle
        }
        Write-Host "  [..] Refreshing control status from dataset files (this can take a moment)..." -ForegroundColor DarkCyan
        $master = Invoke-ControlStatusRefresh -MasterRows $master -TargetRunCycle $RefreshCycle
        Write-Host "  [OK] Stage 4 complete." -ForegroundColor Green; $RanSomething = $true
    }

    if ($choice -in @("3","4","6")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard open in Excel. Close it and press Enter."
        }

        $greenNoteMap = @{}
        $existingGreenHistory = @()
        $greenCapturedOn = (Get-TargetTZNow).ToString('yyyy-MM-dd HH:mm:ss')
        if (Test-Path $global:MasterDashboard) {
            $greenNoteMap = Import-GreenSummaryNotes -FilePath $global:MasterDashboard
            $greenNoteMap = Sync-GreenSummaryNotesFromSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -NoteMap $greenNoteMap
            try { $existingGreenHistory = @(Import-Excel $global:MasterDashboard -WorksheetName "Green History" -ErrorAction SilentlyContinue) } catch { $existingGreenHistory = @() }
        }

        if (Test-Path $global:MasterDashboard) {
            Write-Host "  [..] Backing up current dashboard..." -ForegroundColor DarkCyan
            Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
            Maintain-Backups
        }

        Write-Host "  [..] Writing Dashboard sheet..." -ForegroundColor DarkCyan
        Get-SortedDashboardRows $master |
            Export-Excel $global:MasterDashboard `
                -WorksheetName "Dashboard" `
                -ClearSheet `
                -BoldTopRow `
                -FreezeTopRow `
                -TableName "DashboardTbl" `
                -TableStyle Medium2

        Write-Host "  [..] Formatting Dashboard sheet..." -ForegroundColor DarkCyan
        Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Dashboard" -ApplyStatusColors

        $latestRunCycleForList = $master |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        $ctrlsInMaster = @(
            $master |
            Where-Object {
                $_."Run Cycle" -eq $latestRunCycleForList -and $_."Control Name"
            } |
            Select-Object -ExpandProperty "Control Name" -Unique |
            Sort-Object
        )

        if ($ctrlsInMaster.Count -gt 0) {
            try {
                $ctrlsInMaster |
                    ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                    Export-Excel $global:MasterDashboard `
                        -WorksheetName "Download Dataset from Tableau" `
                        -ClearSheet `
                        -BoldTopRow `
                        -FreezeTopRow `
                        -TableName "DownloadDatasetTbl" `
                        -TableStyle Medium2

                Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Download Dataset from Tableau"
            }
            catch { }
        }

        $greenHeaders = @("Run Cycle","Incident","Hostname","Description Count","Ctrl Stts Cd","Control Name","Remark","Action Taken","Closure Remark","Note Updated On")
        $greenHistoryHeaders = @("Captured On","Run Cycle","Incident","Hostname","Description Count","Ctrl Stts Cd","Control Name","Remark","Action Taken","Closure Remark","Note Updated On")
        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -Headers $greenHeaders
        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHistoryHeaders


        try {
            $dashboardRows = @(
                $master | Where-Object {
                    $null -ne $_."Run Cycle" -and [string]$_."Run Cycle" -ne "" -and
                    $null -ne $_.Incident    -and [string]$_.Incident    -ne "" -and
                    $null -ne $_.Hostname    -and [string]$_.Hostname    -ne ""
                }
            )

            if (@($dashboardRows).Count -eq 0) {
                Write-Host "  [i] Green Summary skipped: no Dashboard rows found." -ForegroundColor Yellow
            }
            else {
                Write-Host "  [..] Building Green Summary and Green History..." -ForegroundColor DarkCyan
                $latestSummaryRows = Get-GreenQualifiedRows -DashboardRows $dashboardRows -NoteMap $greenNoteMap -LatestRunOnly
                $greenHistoryRows  = Build-GreenHistoryAppend -CurrentQualifiedRows $latestSummaryRows -ExistingHistoryRows $existingGreenHistory -NoteMap $greenNoteMap -CapturedOn $greenCapturedOn

                foreach ($row in @($latestSummaryRows + $greenHistoryRows)) {
                    $noteKey = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
                    if ([string]::IsNullOrWhiteSpace($noteKey)) { continue }

                    if (-not $greenNoteMap.ContainsKey($noteKey)) {
                        $greenNoteMap[$noteKey] = [PSCustomObject]@{
                            Incident       = [string]$row.Incident
                            Hostname       = [string]$row.Hostname
                            ActionTaken    = [string]$row."Action Taken"
                            ClosureRemark  = [string]$row."Closure Remark"
                            NoteUpdatedOn  = [string]$row."Note Updated On"
                        }
                    }
                }

                if (@($latestSummaryRows).Count -gt 0) {
                    $latestSummaryRows |
                        Export-Excel $global:MasterDashboard `
                            -WorksheetName "Green Summary" `
                            -ClearSheet `
                            -BoldTopRow `
                            -FreezeTopRow `
                            -TableName "GreenSummaryTbl" `
                            -TableStyle Medium2

                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -ApplyStatusColors
                    Write-Host "  [OK] Green Summary rebuilt for latest run only." -ForegroundColor Green
                }
                else {
                    Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -Headers $greenHeaders
                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -ApplyStatusColors
                    Write-Host "  [i] Green Summary rebuilt and cleared because no latest-run rows qualified." -ForegroundColor Yellow
                }

                if (@($greenHistoryRows).Count -gt 0) {
                    $greenHistoryRows |
                        Export-Excel $global:MasterDashboard `
                            -WorksheetName "Green History" `
                            -ClearSheet `
                            -BoldTopRow `
                            -FreezeTopRow `
                            -TableName "GreenHistoryTbl" `
                            -TableStyle Medium2

                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green History" -ApplyStatusColors
                    Write-Host "  [OK] Green History appended (snapshot captured $greenCapturedOn)." -ForegroundColor Green
                }
                else {
                    Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHistoryHeaders
                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green History" -ApplyStatusColors
                    Write-Host "  [i] Green History unchanged: no qualifying rows this snapshot." -ForegroundColor Yellow
                }

                Save-GreenSummaryNotes -FilePath $global:MasterDashboard -NoteMap $greenNoteMap
            }
        }
        catch {
            $greenErr = "Green Summary / Green History rebuild failed: $($_.Exception.Message)"
            Write-ErrorLog $greenErr
            Write-Host "  [!] $greenErr" -ForegroundColor Red
            Write-Host "      Line: $($_.InvocationInfo.ScriptLineNumber)  Token: $($_.InvocationInfo.Line.Trim())" -ForegroundColor DarkYellow
            Write-Host "      ---- Script Stack Trace ----" -ForegroundColor DarkYellow
            foreach ($stLine in ($_.ScriptStackTrace -split "`r?`n")) { Write-Host "      $stLine" -ForegroundColor DarkGray }
        }
        if ($choice -in @("3","4")) {
            Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue
        }

        Write-Host "  [..] Finalizing sheet order..." -ForegroundColor DarkCyan
        Set-WorksheetOrder $global:MasterDashboard

        Write-Host "  [OK] Stage 5 complete." -ForegroundColor Green
        $RanSomething = $true
    }

    if ($choice -eq "7") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard open. Close it and press Enter."
        }

        $latestRunCycle = $master |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        $currentData = $master | Where-Object {
            $_."Run Cycle" -eq $latestRunCycle -and
            $null -ne $_.Incident -and [string]$_.Incident -ne ""
        }

        if (-not $latestRunCycle -or @($currentData).Count -eq 0) {
            Write-Host "  No data found." -ForegroundColor Yellow
        }
        else {
            $incidentGroups = $currentData | Group-Object Incident
            $totalIncidents = $incidentGroups.Count

            $onlineCount              = 0
            $offlineCount             = 0
            $tsSuccessCount           = 0
            $tsFailedCount            = 0
            $tsSkippedOfflineCount    = 0
            $tsSkippedPrevCompCount   = 0
            $fullyResolvedCount       = 0

            foreach ($grp in $incidentGroups) {
                $rows = $grp.Group

                $pingVals   = $rows | ForEach-Object { [string]$_."Ping Status" }
                $hasOnline  = $pingVals | Where-Object { $_ -match '^(?i)(Online|WinRM Only)$' }
                $hasOffline = $pingVals | Where-Object { $_ -match '^(?i)Offline$' }

                if ($hasOnline -and $hasOnline.Count -gt 0) {
                    $onlineCount++
                }
                elseif ($hasOffline -and $hasOffline.Count -gt 0) {
                    $offlineCount++
                }

                $tsResults    = $rows | ForEach-Object { [string]$_."TS Result" }
                $execStatuses = $rows | ForEach-Object { [string]$_."Execution Status" }

                $hasFailed  = $tsResults -contains "Failed"
                $hasSuccess = $tsResults -contains "Success"
                $allSkipped = ($tsResults.Count -gt 0 -and
                               (@($tsResults | Where-Object { $_ -ne "Skipped" }).Count -eq 0))

                $tsClass = "Other"

                if ($hasFailed) {
                    $tsClass = "Failed"
                    $tsFailedCount++
                }
                elseif ($hasSuccess) {
                    $tsClass = "Success"
                    $tsSuccessCount++
                }
                elseif ($allSkipped) {
                    $allPrev = ($execStatuses.Count -gt 0 -and
                                (@($execStatuses | Where-Object { $_ -notmatch "(?i)previous run" }).Count -eq 0))
                    $allOff  = ($execStatuses.Count -gt 0 -and
                                (@($execStatuses | Where-Object { $_ -notmatch "(?i)offline" }).Count -eq 0))

                    if ($allPrev) {
                        $tsClass = "SkippedPrev"
                        $tsSkippedPrevCompCount++
                    }
                    elseif ($allOff) {
                        $tsClass = "SkippedOffline"
                        $tsSkippedOfflineCount++
                    }
                }

                if ($tsClass -eq "Success") {
                    $ctrlRows = $rows | Where-Object {
                        -not [string]::IsNullOrWhiteSpace($_."Control Name")
                    }

                    if ($ctrlRows.Count -gt 0) {
                        $anyNonGreen = $ctrlRows | Where-Object {
                            $_."Ctrl Stts Cd" -notmatch "(?i)GREEN"
                        }
                        if (@($anyNonGreen).Count -eq 0) {
                            $fullyResolvedCount++
                        }
                    }
                }
            }

            $greenCount      = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count
            $redCount        = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)RED" }).Count
            $pendingReboot   = @($currentData | Where-Object { $_."Reboot Status" -eq "Reboot Pending" }).Count
            $controlsAffected = (
                $currentData |
                Where-Object { $_."Control Name" } |
                Select-Object -ExpandProperty "Control Name" -Unique |
                Sort-Object
            ) -join ", "

            $offlineRatePct    = if ($totalIncidents -gt 0) { [math]::Round(($offlineCount / $totalIncidents) * 100, 1) } else { 0 }
            $successRatePct    = if ($onlineCount    -gt 0) { [math]::Round(($tsSuccessCount / $onlineCount) * 100, 1) } else { 0 }
            $resolutionRatePct = if ($totalIncidents -gt 0) { [math]::Round(($fullyResolvedCount / $totalIncidents) * 100, 1) } else { 0 }

            $Report = [PSCustomObject]@{
                "Report Generated On"              = ((Get-TargetTZNow).ToString('yyyy-MM-dd HH:mm'))
                "Run Cycle"                        = $latestRunCycle
                "Total Tickets"                    = $totalIncidents
                "Online"                           = $onlineCount
                "Offline"                          = $offlineCount
                "Offline Rate %"                   = $offlineRatePct
                "TS Success"                       = $tsSuccessCount
                "TS Failed"                        = $tsFailedCount
                "Skipped (Offline)"                = $tsSkippedOfflineCount
                "Skipped (Prev. Completed)"        = $tsSkippedPrevCompCount
                "Success Rate % (of Online)"       = $successRatePct
                "Ctrl GREEN"                       = $greenCount
                "Ctrl RED"                         = $redCount
                "Reboot Pending"                   = $pendingReboot
                "FULLY RESOLVED (Success + GREEN)" = $fullyResolvedCount
                "Resolution Rate %"                = $resolutionRatePct
                "Controls Affected"                = $controlsAffected
            }

            $existingRep = Import-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ErrorAction SilentlyContinue
            $finalRep    = if (@($existingRep).Count -gt 0) { @($Report) + @($existingRep) } else { @($Report) }

            $finalRep |
                Export-Excel $global:MasterDashboard `
                    -WorksheetName "WeeklyReport" `
                    -ClearSheet `
                    -BoldTopRow `
                    -FreezeTopRow `
                    -TableName "WeeklyReportTbl" `
                    -TableStyle Medium2

            Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "WeeklyReport" -ApplyWeeklyColors
            Set-WorksheetOrder $global:MasterDashboard

            Write-Host "  Weekly Report updated. Fully Resolved: $fullyResolvedCount / $totalIncidents" -ForegroundColor Green
            Write-Host "  [OK] Stage 6 complete." -ForegroundColor Green
            $RanSomething = $true
        }
    }

    if ($choice -eq "8") {
        Write-Host "`n[STAGE 7] Restoring last backup..." -ForegroundColor Cyan
        if (!(Test-Path $global:BackupPath)) { Write-Host "  Backup folder does not exist." -ForegroundColor Yellow }
        else {
            $lastBackup = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($lastBackup) { Copy-Item $lastBackup.FullName -Destination $global:MasterDashboard -Force; Write-Host "  Restored: $($lastBackup.Name)" -ForegroundColor Green; $RanSomething=$true }
            else { Write-Host "  No backup files found." -ForegroundColor Yellow }
        }
    }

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

            if ($subChoice -in @("5","5a","5b","5c")) {
                $isBatch = ($subChoice -in @("5b","5c"))
                $label = switch ($subChoice) {
                    "5b" { "Batch -- RED + Failed" }
                    "5c" { "Smart Scan" }
                    default { "Single Host" }
                }
                Write-Host "`n[LOG SCANNER -- $label] Scanning recent patch logs..." -ForegroundColor Cyan

                $lookbackInput = Read-Host "  Check only logs updated in last how many minutes? (Default: 60)"
                $LookbackMinutes = 60
                if ($lookbackInput -match '^\d+$') {
                    if ([int]$lookbackInput -gt 0) { $LookbackMinutes = [int]$lookbackInput }
                }
                $ScanCutoff = (Get-Date).AddMinutes(-$LookbackMinutes)
                Write-Host "  Using lookback window: last $LookbackMinutes minute(s). Cutoff: $($ScanCutoff.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor DarkGray

                $sccmLogBase = "$global:BasePath\Logs\SccmLogs"
                if (Test-Path $sccmLogBase) {
                    $stale = Get-ChildItem $sccmLogBase -Directory -ErrorAction SilentlyContinue |
                             Where-Object { $_.CreationTime -lt (Get-Date).AddDays(-14) }
                    if ($stale.Count -gt 0) {
                        $stale | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
                        Write-Host "  [Cleanup] Removed $($stale.Count) collection(s) older than 14 days." -ForegroundColor DarkGray
                    }
                }

                $scanTargets = @()
                $smartReasons = @{}

                if ($subChoice -in @("5","5a")) {
                    $sh = (Read-Host "  Enter Target Hostname").Trim().ToUpper()
                    if ($sh) { $scanTargets += $sh }
                }
                elseif ($subChoice -eq "5b") {
                    if (!(Test-Path $global:MasterDashboard)) {
                        Write-Host "  Dashboard not found." -ForegroundColor Red
                    }
                    else {
                        $dbData = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $latestCycle5b = $dbData |
                            Where-Object { $_."Run Cycle" } |
                            Sort-Object "Run Cycle" -Descending |
                            Select-Object -First 1 -ExpandProperty "Run Cycle"

                        if ($latestCycle5b) {
                            $scanTargets = @(
                                $dbData |
                                Where-Object {
                                    $_."Run Cycle" -eq $latestCycle5b -and
                                    (
                                        $_."Ctrl Stts Cd" -match "(?i)RED" -or
                                        $_."TS Result"   -eq   "Failed"
                                    )
                                } |
                                Select-Object -ExpandProperty Hostname -Unique
                            )
                            Write-Host "  Cycle: $latestCycle5b -- $($scanTargets.Count) RED/Failed host(s)." -ForegroundColor Yellow
                        }
                    }
                }
                elseif ($subChoice -eq "5c") {
                    if (!(Test-Path $global:MasterDashboard)) {
                        Write-Host "  Dashboard not found." -ForegroundColor Red
                    }
                    else {
                        $smartData  = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                        $hostGroups = $smartData | Where-Object { $_.Hostname } | Group-Object "Hostname"

                        foreach ($grp in $hostGroups) {
                            $sorted = $grp.Group | Sort-Object "Run Cycle" -Descending
                            $latest = $sorted | Select-Object -First 1
                            $ctrlStatus = [string]$latest."Ctrl Stts Cd"
                            $tsResult   = [string]$latest."TS Result"

                            $consecFail = 0
                            foreach ($g in $sorted) {
                                if ($g."TS Result" -eq "Failed") { $consecFail++ }
                                else { break }
                            }

                            $reason = $null
                            if     ($tsResult -eq "Failed")                 { $reason = "Failed in current cycle" }
                            elseif ($tsResult -eq "Success" -and $ctrlStatus -match "(?i)RED") { $reason = "Patched but still RED" }
                            elseif ($consecFail -ge 2)                      { $reason = "Consecutive failures: $consecFail" }

                            if ($reason) { $smartReasons[$grp.Name] = $reason }
                        }

                        $scanTargets = @($smartReasons.Keys)
                        Write-Host "  Smart Scan: $($scanTargets.Count) host(s):" -ForegroundColor Yellow
                        foreach ($sk in ($smartReasons.GetEnumerator() | Sort-Object Value)) {
                            Write-Host "    $($sk.Key) -- $($sk.Value)" -ForegroundColor DarkGray
                        }
                    }
                }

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
                    "0x80244004"="Cannot reach WSUS/SUP -- check network."
                    "0x80244007"="WSUS SOAP fault -- check network/proxy."
                    "0x80244010"="Too many WSUS requests -- retry later."
                    "0x80244011"="WUServer policy missing -- SUP assignment broken."
                    "0x8024401B"="HTTP 407 Proxy Auth -- configure WinHTTP proxy."
                    "0x80244022"="HTTP 503 -- WSUS overloaded, wait and retry."
                    "0x8024402C"="Proxy/DNS failure -- check proxy and DNS."
                    "0x80246002"="File hash mismatch -- re-distribute on DP."
                    "0x80246008"="Failed to connect to BITS -- restart BITS."
                    "0x80242006"="Invalid metadata -- rename SoftwareDistribution and catroot2."
                    "0x8024200B"="Installer failure -- check CBS.log."
                    "0x80242017"="SSU required -- install latest servicing stack update first."
                    "0x800F081F"="CBS source missing -- DISM RestoreHealth then SFC /Scannow."
                    "0x800F0831"="CBS store corruption -- DISM RestoreHealth then SFC /Scannow."
                    "0x800F0922"="CBS installers failed -- check .NET, TrustedInstaller perms."
                    "0x87D00215"="Item not found -- deployment/content/cert missing or expired."
                    "0x87D00667"="No maintenance window -- extend or add one."
                    "0x87D01201"="Not enough cache/disk -- clear ccmcache or free C: drive."
                    "0x87D00692"="GPO conflict -- WSUS GPO overriding SCCM. Fix GPO."
                    "0x80070005"="Access denied -- check file/registry permissions."
                    "0x80070070"="Disk full -- free space on C: drive."
                    "0x80070422"="WU service disabled -- sc config wuauserv start=auto."
                    "0x80070570"="File corrupted -- DISM RestoreHealth + SFC /Scannow."
                    "0x80070643"="Fatal MSI error -- enable Windows Installer logging."
                    "0x80070BC2"="Reboot pending from previous install -- reboot."
                    "0x80073712"="Component store corruption -- DISM RestoreHealth."
                    "0x80004005"="Unspecified failure -- check WMI and SCCM agent."
                    "0x80072EE2"="Connection timed out -- check firewall/proxy to WSUS."
                    "0x80072EE7"="DNS resolution failure."
                    "0x80072F8F"="Content decoding failed -- TLS 1.2 not configured."
                    "0xC1900101"="Driver compatibility failure during upgrade."
                    "0xC1900208"="Incompatible app blocking upgrade -- uninstall it."
                    "0xC190020E"="Not enough disk space for feature update."
                }

                $scanLogFiles = @(
                    @{Name="WUAHandler.log";            Path="Windows\CCM\Logs"}
                    @{Name="UpdatesDeployment.log";     Path="Windows\CCM\Logs"}
                    @{Name="UpdatesHandler.log";        Path="Windows\CCM\Logs"}
                    @{Name="UpdatesStore.log";          Path="Windows\CCM\Logs"}
                    @{Name="ScanAgent.log";             Path="Windows\CCM\Logs"}
                    @{Name="CAS.log";                   Path="Windows\CCM\Logs"}
                    @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}
                    @{Name="DataTransferService.log";   Path="Windows\CCM\Logs"}
                    @{Name="PolicyAgent.log";           Path="Windows\CCM\Logs"}
                    @{Name="CBS.log";                   Path="Windows\Logs\CBS"}
                    @{Name="WindowsUpdate.log";         Path="Windows"}
                )

                $hostsWithErrors = @{}
                $hostHasCBS      = @{}

                foreach ($targetHost in $scanTargets) {
                    Write-Host "`n  ---- Log Scanner: $targetHost ----" -ForegroundColor DarkCyan
                    if ($subChoice -eq "5c" -and $smartReasons.ContainsKey($targetHost)) {
                        Write-Host "  Reason: $($smartReasons[$targetHost])" -ForegroundColor DarkGray
                    }

                    if (!(Test-Connection $targetHost -Count 1 -Quiet -ErrorAction SilentlyContinue)) {
                        Write-Host "  Status: Offline -- cannot scan." -ForegroundColor DarkGray
                        Write-Host "  ---- End Log Scanner ----" -ForegroundColor DarkCyan
                        continue
                    }

                    $updatedLogs = New-Object System.Collections.Generic.List[string]
                    $staleLogs   = New-Object System.Collections.Generic.List[string]
                    $missingLogs = New-Object System.Collections.Generic.List[string]

                    $findings   = New-Object System.Collections.Generic.List[object]
                    $seenCodes  = New-Object System.Collections.Generic.HashSet[string]
                    $hadErrors  = $false
                    $hasCBSErrs = $false

                    foreach ($logEntry in $scanLogFiles) {
                        $logPath = "\\$targetHost\C$\$($logEntry.Path)\$($logEntry.Name)"

                        if (!(Test-Path $logPath)) {
                            [void]$missingLogs.Add($logEntry.Name)
                            continue
                        }

                        $fi = Get-Item $logPath -ErrorAction SilentlyContinue
                        if (-not $fi) {
                            [void]$missingLogs.Add($logEntry.Name)
                            continue
                        }

                        if ($fi.LastWriteTime -lt $ScanCutoff) {
                            [void]$staleLogs.Add(("{0} ({1})" -f $logEntry.Name, $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')))
                            continue
                        }

                        [void]$updatedLogs.Add(("{0} ({1})" -f $logEntry.Name, $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')))

                        $tail = Get-Content $logPath -Tail 300 -ErrorAction SilentlyContinue
                        if (-not $tail) { continue }

                        $joinedTail = $tail -join "`n"

                        foreach ($code in $errDict.Keys) {
                            if ($joinedTail -notmatch [regex]::Escape($code)) { continue }

                            $key = "$code|$($logEntry.Name)"
                            if ($seenCodes.Contains($key)) { continue }
                            [void]$seenCodes.Add($key)

                            $matchingLines = $tail | Where-Object { $_ -match [regex]::Escape($code) }
                            if (-not $matchingLines -or $matchingLines.Count -eq 0) { continue }

                            $latestLine = [string]$matchingLines[-1]
                            $latestLineTrimmed =
                                if ($latestLine.Length -gt 220) { $latestLine.Substring(0,220) + " ..." }
                                else { $latestLine }

                            $lineTimeStr = Get-LogLineTimestampString -Line $latestLine

                            $findings.Add([PSCustomObject]@{
                                Code       = $code
                                LogName    = $logEntry.Name
                                LogUpdated = $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
                                LineTime   = $lineTimeStr
                                Scope      = "Likely current run"
                                LatestLine = $latestLineTrimmed
                                Fix        = $errDict[$code]
                            })

                            $hadErrors = $true
                            if ($code -match '^0x800F') { $hasCBSErrs = $true }
                        }
                    }

                    Write-Host ""
                    Write-Host "  Updated logs scanned : $($updatedLogs.Count)" -ForegroundColor DarkGray
                    foreach ($u in $updatedLogs) { Write-Host "    [Updated] $u" -ForegroundColor DarkGray }
                    Write-Host "  Skipped old logs     : $($staleLogs.Count)" -ForegroundColor DarkGray
                    foreach ($s in $staleLogs)   { Write-Host "    [Old]     $s" -ForegroundColor DarkGray }
                    Write-Host "  Missing logs         : $($missingLogs.Count)" -ForegroundColor DarkGray
                    if ($missingLogs.Count -gt 0) { Write-Host "    $($missingLogs -join ', ')" -ForegroundColor DarkGray }

                    if ($hadErrors -and $updatedLogs.Count -gt 0) {
                        Write-Host ""
                        Write-Host "  Errors found in recently updated logs:" -ForegroundColor Yellow
                        foreach ($f in $findings) {
                            Write-Host "    [$($f.Code)] in $($f.LogName)" -ForegroundColor Yellow
                            Write-Host "      Log Updated : $($f.LogUpdated)" -ForegroundColor White
                            Write-Host "      Line Time   : $($f.LineTime)"   -ForegroundColor White
                            Write-Host "      Scope       : $($f.Scope)"      -ForegroundColor White
                            Write-Host "      Latest Line : $($f.LatestLine)" -ForegroundColor White
                            Write-Host "      FIX         : $($f.Fix)"        -ForegroundColor White
                        }
                        $hostsWithErrors[$targetHost] = $findings
                        $hostHasCBS[$targetHost]      = $hasCBSErrs
                    }
                    elseif ($updatedLogs.Count -gt 0) {
                        Write-Host "`n  Result: No known errors found in recently updated logs." -ForegroundColor Green
                    }
                    else {
                        Write-Host "`n  Result: No logs updated in the selected time window." -ForegroundColor Yellow
                    }
                    Write-Host "  ---- End Log Scanner ----" -ForegroundColor DarkCyan
                }

                if ($scanTargets.Count -gt 0) {
                    $hostsWithErrCount = $hostsWithErrors.Count
                    $cleanOrNoRecent   = $scanTargets.Count - $hostsWithErrCount
                    Write-Host "`n  Scan Complete: $hostsWithErrCount host(s) with errors in recent logs, $cleanOrNoRecent without." -ForegroundColor Cyan
                }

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
                            @{Name="WUAHandler.log";            Path="Windows\CCM\Logs"}
                            @{Name="UpdatesDeployment.log";     Path="Windows\CCM\Logs"}
                            @{Name="UpdatesHandler.log";        Path="Windows\CCM\Logs"}
                            @{Name="UpdatesStore.log";          Path="Windows\CCM\Logs"}
                            @{Name="ScanAgent.log";             Path="Windows\CCM\Logs"}
                            @{Name="CAS.log";                   Path="Windows\CCM\Logs"}
                            @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}
                            @{Name="DataTransferService.log";   Path="Windows\CCM\Logs"}
                            @{Name="PolicyAgent.log";           Path="Windows\CCM\Logs"}
                            @{Name="WindowsUpdate.log";         Path="Windows"}
                        )
                        $cbsEntry = @{Name="CBS.log"; Path="Windows\Logs\CBS"}
                        foreach ($collectHost in $hostsWithErrors.Keys) {
                            Write-Host "`n  Collecting: $collectHost" -ForegroundColor DarkCyan
                            if (!(Test-Connection $collectHost -Count 1 -Quiet -ErrorAction SilentlyContinue)) {
                                Write-Host "    Offline -- skipping." -ForegroundColor DarkGray; continue
                            }
                            $logDateStamp = Get-Date -Format "yyyyMMdd"
                            $logDest      = Join-Path $sccmLogBase "$collectHost`_$logDateStamp"
                            if (!(Test-Path $logDest)) { New-Item $logDest -ItemType Directory -Force | Out-Null }
                            $collectCount = 0
                            $filesToCollect = New-Object System.Collections.Generic.List[object]
                            $alwaysCollect | ForEach-Object { [void]$filesToCollect.Add($_) }
                            if ($hostHasCBS[$collectHost]) { [void]$filesToCollect.Add($cbsEntry); Write-Host "    CBS errors detected -- including CBS.log" -ForegroundColor Yellow }
                            else { Write-Host "    No CBS errors -- skipping CBS.log (saves 50-200 MB)" -ForegroundColor DarkGray }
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
                    }
                    else { Write-Host "  Skipped collection." -ForegroundColor DarkGray }
                }
                $RanSomething = $true
            }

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
                    @{Name="WUAHandler.log";            Path="Windows\CCM\Logs"}
                    @{Name="UpdatesDeployment.log";     Path="Windows\CCM\Logs"}
                    @{Name="UpdatesHandler.log";        Path="Windows\CCM\Logs"}
                    @{Name="UpdatesStore.log";          Path="Windows\CCM\Logs"}
                    @{Name="ScanAgent.log";             Path="Windows\CCM\Logs"}
                    @{Name="CAS.log";                   Path="Windows\CCM\Logs"}
                    @{Name="ContentTransferManager.log";Path="Windows\CCM\Logs"}
                    @{Name="DataTransferService.log";   Path="Windows\CCM\Logs"}
                    @{Name="PolicyAgent.log";           Path="Windows\CCM\Logs"}
                    @{Name="CBS.log";                   Path="Windows\Logs\CBS"}
                    @{Name="WindowsUpdate.log";         Path="Windows"}
                )

                $backupLogBase = "$global:BasePath\Logs\SccmLogs"
                if (!(Test-Path $backupLogBase)) { New-Item $backupLogBase -ItemType Directory -Force | Out-Null }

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
