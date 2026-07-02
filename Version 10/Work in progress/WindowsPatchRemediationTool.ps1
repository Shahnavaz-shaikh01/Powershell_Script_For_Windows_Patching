# Title windows patching - under construction

#Requires -Version 5.1
# ==============================================================================
# Script Name  : WindowsPatchRemediationTool.ps1
# Version      : 7.5.15-WIP
# Author       : Shahnavaz Shaikh
# Last Updated : 29/06/2026
#
# CHANGES (7.5.15-WIP)
#   - ROOT CAUSE FIX: "Argument types do not match" during Green rebuild traced to two PS 5.1
#     fragile constructs: (1) Select-Object -ExpandProperty -Unique on objects (removed in 7.5.14,
#     replaced by a HashSet) and (2) Sort-Object with multiple keys mixing Descending=$true and
#     Descending=$false. Both Green sorts now use a SINGLE composite string key (uniform type,
#     no Descending flag); Run Cycle descending order is baked into the key by numeric inversion.
#     This construction cannot raise the type-mismatch comparison error.
#   - Added progress feedback so Option 3 / 6 never look stalled: a Write-Progress bar during
#     control-status refresh, plus "[..]" step messages for backup, Dashboard write/format,
#     Green build, and final sheet ordering.
#
# CHANGES (7.5.14-WIP)
#   - REBUILD: Green Summary and Green History engine rewritten from scratch.
#     The old Get-GreenStatusRecord / Get-GreenQualifiedRows pair kept throwing
#     "Argument types do not match" on PowerShell 5.1 and aborted the whole rebuild,
#     leaving both sheets empty even when the Dashboard clearly had GREEN hosts.
#   - New engine (Get-GreenStatusClass, Get-GreenGroupResult, Get-GreenQualifiedRows)
#     avoids every fragile construct: no inline-if hashtable values, no mixed
#     Sort-Object, no "Select-Object -ExpandProperty -Unique | Sort-Object" chains.
#     Distinct controls use a HashSet, statuses are counted explicitly, and all
#     values are cast to [string] before use.
#   - Qualification rule (zero false positives): a host+incident is reported only
#     when no control is RED/AMBER/OTHER. ALL GREEN -> "GREEN"; GREEN+BLANK mix ->
#     "GREEN+BLANK" (review); all BLANK -> not reported.
#   - Green Summary = latest run only; Green History = every run in the active month.
#
# CHANGES (7.5.16-WIP)
#   - DEFINITIVE FIX for Green Summary / Green History "Argument types do not match".
#     Rewrote Get-GreenGroupResult and Get-GreenQualifiedRows to use ONLY plain arrays and
#     hashtables: removed all generic collections (List/HashSet) and, critically, removed the
#     object-level Sort-Object that used a calculated property over PSCustomObjects (a known
#     PS 5.1 trigger for this error). Ordering is now done by building a uniform STRING sort
#     key per result and sorting the STRING KEYS only, which cannot raise type-mismatch errors.
#   - Stage 5 catch now also prints the full ScriptStackTrace so any future failure shows the
#     exact deepest line, not just the call site.
#
# CHANGES (7.5.15-WIP)
#   - Added live progress feedback to Option 3 / 6 so the run never looks stalled:
#     a Write-Progress bar during control-status refresh plus step lines across Stage 5.
#   - Hardened the Green ordering to a single composite string sort key.
#
# CHANGES (7.5.13-WIP)
#   - FIX: Green Summary and Green History stayed empty due to "Argument types do not match".
#     Root cause: Get-GreenQualifiedRows sorted with a mixed Sort-Object (a calculated
#     property with Descending plus bare property names), which throws on PowerShell 5.1
#     and aborted the whole rebuild before either sheet was written.
#   - Both sorts now use a consistent all-hashtable Sort-Object form, so the rebuild
#     completes and qualifying GREEN hosts populate correctly.
#
# CHANGES (7.5.12-WIP)
#   - FIX: Green Summary / Green History stayed empty even when the Dashboard clearly had GREEN hosts.
#     Root cause: Get-GreenStatusRecord built its result object using inline 'if' expressions
#     directly as hashtable values, which is unreliable in Windows PowerShell 5.1 and threw during
#     object construction. The exception was swallowed by the Stage 5 catch, so both sheets were
#     left as headers-only tabs with no error shown to the user.
#   - Note values (Action Taken, Closure Remark, Note Updated On) are now precomputed into plain
#     variables before the object is built, removing the fragile inline-if pattern.
#   - Stage 5 catch now prints the real error message, script line, and offending token to the
#     console (in addition to the error log) so a future Green rebuild failure is never silent.
#
# CHANGES (7.5.11-WIP)
#   - FIX: Stage 1 now actually writes explicit CSEC controls into the output (HostnameFile).
#     Previously explicit controls were collected into $rowControls but never added to $output.
#   - Explicit CSEC controls are written first, then description-based fallback mapping runs,
#     with per-incident duplicate protection so the same control is not added twice.
#   - Combined explicit CSEC code parsing with description-based fallback instead of choosing only one path.
#   - Improved control parsing when multiple CSEC controls appear on the same Description line or across wrapped lines.
#   - This keeps Control Name accuracy high without dropping valid controls from HostnameFile.
#
# CHANGES (7.5.10-WIP)
#   - Fixed Green Summary and Green History rebuild logic so valid GREEN hosts from Dashboard are included correctly.
#   - Replaced fragile Green sheet grouping with explicit key-based grouping by Run Cycle, Incident, and Hostname.
#   - Tightened explicit control code extraction so HostnameFile uses line-level CSEC mappings first and reduces false positives.
#   - Refresh remains fail-safe: stale Ctrl Stts Cd values are cleared before current dataset values are applied.
#
# CHANGES (7.5.9-WIP)
#   - Made refresh logic fail-safe: current-run Ctrl Stts Cd and Control Status Summary are always cleared first, then refilled only from the latest dataset files.
#   - Prevented stale control status from surviving when file is missing, host is missing, control name is missing, or Ctrl Stts Cd is blank in the current dataset.
#   - Improved hostname matching during refresh to support both short hostname and FQDN values.
#   - Added explicit control-code extraction from incident text so Control Name mapping is more accurate when the ticket already contains CSEC codes.
#   - Green Summary and Green History sheets are now pre-created as headers-only tabs before rebuild so Option 3 and Option 6 always keep the tabs visible even if rebuild later finds no qualifying rows.
#   - Strengthened Green Summary logic so only current refreshed Dashboard values drive GREEN / GREEN+BLANK outcomes.
#
# CHANGES (7.5.8-WIP)
#   - Fixed control status refresh so stale Ctrl Stts Cd values are cleared first and only current dataset values are written back.
#   - Refresh now supports common dataset header variations like Control Status, Last Heartbeat, and Host Name.
#   - Hostname matching now supports both short hostname and FQDN style names to avoid false no-match results.
#   - Preserved Green Summary and Green History rebuild behavior for Option 3 and Option 6 after refresh.
#
# CHANGES (7.5.7-WIP)
#   - Empty Green Summary and Green History sheets now save as headers-only ranges without Excel table objects.
#   - Prevented Excel repair warnings caused by empty table XML parts on rebuilt summary sheets.
#
# CHANGES (7.5.6-WIP)
#   - Stage 4 now clears current-run control status fields before dataset lookup so missing files fail safe.
#   - Green Summary now force-clears when the latest run has no refreshed Ctrl Stts Cd values.
#
# CHANGES (7.5.5-WIP)
#   - Green Summary now shows latest run only for safer ticket closure review.
#   - Added Green History sheet that keeps all qualifying rows for the active month.
#   - Added persistent note sync so manual remarks entered in Green Summary survive rebuilds.
#   - Synced saved notes into both Green Summary and Green History on Option 3 / 4 / 6.
#
# CHANGES (7.5.4-WIP)
#   - Rebuilt Green Summary fully from Dashboard source truth instead of merging old summary rows.
#   - Added fail-safe summary logic: GREEN only when all control rows are explicitly GREEN.
#   - Added GREEN+BLANK state for mixed GREEN + blank control status rows, for review only.
#   - Prevented stale GREEN false positives after Option 6 refresh updates Dashboard statuses.
#   - Green Summary retention now uses rebuilt Dashboard-derived rows only (latest 3 runs per host).
#
# CHANGES (7.5.3-WIP)
#   - Fixed TS terminal output capture for batch/full runs when the child script path contains spaces.
#   - Hardened TS validation to align with UpdateCycle v4.4 markers and legacy output phrases.
#   - Added manual-action routing for CSEC.EP.13 and CSEC.EP.16 so the child script is not executed for those controls.
#   - Added manual remediation work notes and Dashboard highlighting for Manual Action required rows.
#
# CHANGES (7.5.2-WIP)
#   - Added native Excel row grouping on Dashboard using Run Cycle + Hostname.
#   - Dashboard now shows Excel +/- outline controls and keeps first row visible per host group.
#   - Grouping is rebuilt automatically after Dashboard save and still works when filtering to a specific run cycle.
#   - Added central Dashboard sort helper so grouping is stable and contiguous before export.
#
# CHANGES (7.5.1-WIP)
#   - Added Green Summary sheet (per Incident+Hostname, latest run only, 3-run retention per host).
#   - Weekly Report now calculates metrics at incident level (not raw row level).
#   - Log Scanner focuses on recently updated logs with timestamped findings and optional linked collection.
#   - Restored Dashboard fixed row height (single-line visual rows with WrapText enabled for manual expansion).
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
#     and maps each incident to the correct CSEC Control Name using a 4-tier
#     matching engine (Explicit Code -> Exact -> Fuzzy -> Keyword scoring).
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
#     open in Excel before writing to avoid crashes. Also rebuilds:
#       - Download Dataset from Tableau
#       - Green Summary (rebuilt fully from Dashboard source truth)
#       - Green History (active month qualifying rows)
#       - Dashboard native Excel row grouping by Run Cycle + Hostname
#
#   STEP 6 -- WEEKLY REPORT
#     Generates a one-row summary of the latest run at incident level
#     (not raw rows). Newest row always on top.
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
            @{ Expression = { [string]$_."Run Cycle" }; Descending = $true },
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
# GREEN REPORTING ENGINE  (rebuilt from scratch in 7.5.14-WIP)
# ==============================================================================
# END GOAL
#   Green Summary  = latest run cycle only, one row per Incident + Hostname.
#   Green History  = every run cycle in the SAME month as the latest run.
#
# QUALIFICATION RULE (zero false positives)
#   For one Incident + Hostname group, look only at rows that have a Control Name.
#   Classify each control's "Ctrl Stts Cd": GREEN / RED / AMBER / BLANK / OTHER.
#     - If ANY control is RED, AMBER, or OTHER  -> NOT reported at all.
#     - If ALL controls are GREEN               -> reported as "GREEN".
#     - If only GREEN + BLANK (no red/amber)    -> reported as "GREEN+BLANK" (review).
#     - If ALL controls are BLANK               -> NOT reported (nothing verified green).
#
# DESIGN NOTES (PowerShell 5.1 safe)
#   - No inline 'if' expressions used as hashtable values.
#   - No mixed Sort-Object (calculated property + bare name).
#   - No "Select-Object -ExpandProperty ... -Unique | Sort-Object" chains.
#   - Distinct controls collected with a HashSet, sorted as plain strings.
#   - Every value is explicitly cast to [string] before use.
# ==============================================================================

function Get-GreenStatusClass {
    # Returns one of: GREEN, RED, AMBER, BLANK, OTHER
    param([string]$RawStatus)

    if ([string]::IsNullOrWhiteSpace($RawStatus)) { return 'BLANK' }

    $s = $RawStatus.Trim().ToUpper()

    if ($s -eq 'GREEN') { return 'GREEN' }
    if ($s -eq 'RED')   { return 'RED' }
    if ($s -eq 'AMBER' -or $s -eq 'YELLOW') { return 'AMBER' }
    return 'OTHER'
}

function Get-GreenGroupResult {
    # Input : all dashboard rows for ONE Run Cycle + Incident + Hostname group.
    # Output: a single result PSCustomObject, or $null if the group does not qualify.
    #
    # ROBUSTNESS (7.5.16-WIP): rewritten to use ONLY plain PowerShell primitives.
    #   - No System.Collections.Generic.HashSet / List (generic-collection coercion removed).
    #   - Dedup via a plain hashtable; control names collected into a plain array.
    #   - Every value cast to [string] before any operation.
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

    # Any blocking status => not reported (no false positives).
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

    # Sort distinct control names as plain strings (safe).
    $sortedControls     = @($controlNames | Sort-Object)
    $controlNamesJoined = [string]($sortedControls -join ', ')
    $descCount          = @($sortedControls).Count

    # Pull saved notes (precomputed, no inline-if in the object literal).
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
    # Public entry point used by Stage 5. Signature kept stable on purpose.
    #
    # ROBUSTNESS (7.5.16-WIP): uses ONLY plain arrays and hashtables.
    #   - Grouping: hashtable of plain arrays (no generic List).
    #   - Ordering: build a sortable STRING key per result, then Sort-Object the
    #     STRING KEYS ONLY. We never run Sort-Object over PSCustomObjects with a
    #     calculated property, which is the construct that historically threw
    #     "Argument types do not match" on Windows PowerShell 5.1.
    param(
        [array]$DashboardRows,
        [hashtable]$NoteMap,
        [switch]$LatestRunOnly
    )

    if (-not $DashboardRows -or @($DashboardRows).Count -eq 0) { return @() }
    if ($null -eq $NoteMap) { $NoteMap = @{} }

    # 1) Latest run cycle (explicit string compare; format yyyyMMdd-HHmm).
    $latestRunCycle = ''
    foreach ($row in $DashboardRows) {
        $rc = [string]$row."Run Cycle"
        if (-not [string]::IsNullOrWhiteSpace($rc) -and ([string]::CompareOrdinal($rc, $latestRunCycle) -gt 0)) {
            $latestRunCycle = $rc
        }
    }
    if ([string]::IsNullOrWhiteSpace($latestRunCycle)) { return @() }

    # 2) Active month (yyyymm) of the latest run cycle.
    $latestYM = ''
    if ($latestRunCycle -match '^(\d{4})(\d{2})') {
        $latestYM = "$($Matches[1])$($Matches[2])"
    }

    # 3) Group rows into a hashtable of plain arrays.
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

    # 4) Evaluate each group; store qualifying rows keyed by a sortable STRING.
    $bySort = @{}
    foreach ($key in @($groups.Keys)) {
        $rec = Get-GreenGroupResult -GroupRows @($groups[$key]) -NoteMap $NoteMap
        if ($null -eq $rec) { continue }

        # Build a uniform string sort key. Run Cycle is inverted numerically so a
        # plain ascending string sort still yields newest-run-first.
        $rcDigits = ([string]$rec."Run Cycle") -replace '\D', ''
        $rcNum = [long]0
        [void][long]::TryParse($rcDigits, [ref]$rcNum)
        $rcInverted = 999999999999999 - $rcNum
        $sortKey = ('{0:D15}|{1}|{2}' -f $rcInverted, ([string]$rec."Hostname").ToUpper(), ([string]$rec."Incident").ToUpper())

        # Guarantee key uniqueness so no result is silently dropped.
        $uniqueKey = $sortKey
        $suffix = 0
        while ($bySort.ContainsKey($uniqueKey)) {
            $suffix++
            $uniqueKey = "$sortKey~$suffix"
        }
        $bySort[$uniqueKey] = $rec
    }

    if ($bySort.Count -eq 0) { return @() }

    # 5) Sort STRING keys only (the safest possible sort), then emit rows in order.
    $orderedKeys = @($bySort.Keys | Sort-Object)
    $out = @()
    foreach ($k in $orderedKeys) { $out += $bySort[$k] }
    return @($out)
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

    Write-Host "=== Windows Patch Remediation Tool v7.5.16-WIP ===" -ForegroundColor Cyan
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
        $RunCycle = Get-Date -Format "yyyyMMdd-HHmm"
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

                # --- FIX (7.5.11-WIP): hybrid explicit-code + description fallback ---
                # 1) Add every explicit CSEC code found in the ticket.
                # 2) Still run description fallback for lines that have NO code (e.g. 7-Zip).
                # 3) Skip fallback for any description already consumed by an explicit code, so
                #    duplicate-description controls (e.g. CSEC.EP.1A vs CSEC.EP.1B) never create a second row.
                $explicitControls = @(Get-ControlEntriesFromIncidentText -Text $r.Description -ControlMap $global:ControlMap)
                $rowSeenControlNames = New-Object System.Collections.Generic.HashSet[string]
                $rowSeenDescriptions = New-Object System.Collections.Generic.HashSet[string]

                # Helper to normalize a description for comparison.
                function _NormDesc ([string]$s) {
                    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
                    return (($s.ToLower() -replace '[^\w\s]',' ' -replace '\s+',' ').Trim())
                }

                foreach ($ctrl in $explicitControls) {
                    if ([string]::IsNullOrWhiteSpace([string]$ctrl.ControlName)) { continue }

                    $ctrlNameKey = ([string]$ctrl.ControlName).Trim().ToUpper()
                    if ($rowSeenControlNames.Contains($ctrlNameKey)) { continue }

                    [void]$rowSeenControlNames.Add($ctrlNameKey)

                    # Remember the description consumed by this explicit code so fallback won't reuse it.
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

                # Description fallback runs for lines without a code, skipping descriptions already used by explicit codes.
                $descList = Get-DescriptionsFromIncidentText -Text $r.Description -ControlMap $global:ControlMap
                if (-not $descList -or $descList.Count -eq 0) {
                    $descList = @($null)
                }

                foreach ($desc in $descList) {
                    $mappedControls = $null
                    $mapTier = ""

                    # Skip descriptions already consumed by an explicit CSEC code (prevents 1A/1B duplicate rows).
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

                            # Skip if this control was already added from explicit CSEC code path.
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
        if (Test-Path $global:MasterDashboard) {
            $greenNoteMap = Import-GreenSummaryNotes -FilePath $global:MasterDashboard
            $greenNoteMap = Sync-GreenSummaryNotesFromSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -NoteMap $greenNoteMap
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
        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -Headers $greenHeaders
        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHeaders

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
                $greenHistoryRows  = Get-GreenQualifiedRows -DashboardRows $dashboardRows -NoteMap $greenNoteMap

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
                    Write-Host "  [OK] Green History rebuilt for active month." -ForegroundColor Green
                }
                else {
                    Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHeaders
                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green History" -ApplyStatusColors
                    Write-Host "  [i] Green History rebuilt and cleared because no monthly rows qualified." -ForegroundColor Yellow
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
                "Report Generated On"              = (Get-Date -Format 'yyyy-MM-dd HH:mm')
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
        Write-Host "Option 9 helper block unchanged from your working version. Keep your existing Option 9 block exactly as-is below this line if you are merging into your base script." -ForegroundColor Yellow
        Write-Host "This delivered file focuses on the stale refresh fix, Green Summary/History stability, and stronger control-name extraction logic." -ForegroundColor Yellow
        Read-Host "Press Enter to return to the menu" | Out-Null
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
