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

$global:BasePath = $PSScriptRoot

. "$PSScriptRoot\Scripts\Modules\Core.Config.ps1"
. "$PSScriptRoot\Scripts\Modules\Core.Common.ps1"
. "$PSScriptRoot\Scripts\Modules\Core.Excel.ps1"
. "$PSScriptRoot\Scripts\Modules\Core.Time.ps1"
. "$PSScriptRoot\Scripts\Modules\Helper.GreenReporting.ps1"
. "$PSScriptRoot\Scripts\Modules\Helper.Menu.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.ExtractHostnames.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.PingHosts.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.TSExecution.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.RefreshControlStatus.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.SaveDashboard.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.WeeklyReport.ps1"
. "$PSScriptRoot\Scripts\Modules\Stage.BackupRestore.ps1"


# ==============================================================================
# SHARED HELPER FUNCTIONS
# ==============================================================================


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




function Test-TSOutputValid ($OutputText) {
    $result = @{ Passed = $false; Reason = "" }

    if ([string]::IsNullOrWhiteSpace($OutputText)) {
        $result.Reason = "No terminal output captured"
        return $result
    }

    $sessionAttempted = $OutputText -match '(?i)Attempting to create remote session to'
    $connFailed       = $OutputText -match '(?i)Failed to connect to'
    $sessionClosed    = $OutputText -match '(?i)Remote session closed\.'

    $accessDenied     = $OutputText -match '(?i)Access is denied'
    $kerberosError    = $OutputText -match '(?i)0x80090322|Kerberos authentication|WinRM cannot process the request'

    $scanCycleOk      = $OutputText -match '(?i)Software Update Scan Cycle triggered\.'
    $deployCycleOk    = $OutputText -match '(?i)Software Updates Deployment Evaluation Cycle triggered\.'

    $softDistOk       = $OutputText -match '(?i)SoftwareDistribution folder deleted successfully\.'
    $softDistFail     = $OutputText -match '(?i)ERROR: Failed to delete SoftwareDistribution folder after \d+ attempts\.'
    $softDistPathErr  = $OutputText -match '(?i)Error deleting SoftwareDistribution folder:'

    $wuServiceOk      = $OutputText -match '(?i)Windows Update service set to ''Automatic'' and started\.'
    $wuServiceFail    = $OutputText -match '(?i)Failed to enable/start ''wuauserv'''
    $wuRunning        = $OutputText -match '(?im)^Status\s*:\s*Running\s*$'

    if ($connFailed -and $accessDenied) {
        $result.Reason = "Remote session failed - access denied"
    }
    elseif ($connFailed -and $kerberosError) {
        $result.Reason = "Remote session failed - WinRM or Kerberos authentication issue"
    }
    elseif ($connFailed) {
        $result.Reason = "Remote session failed - connectivity or WinRM issue"
    }
    elseif ($sessionAttempted -and -not $sessionClosed) {
        $result.Reason = "Remote session opened but did not close cleanly"
    }
    elseif (-not $scanCycleOk) {
        $result.Reason = "Software Update Scan Cycle was not confirmed"
    }
    elseif (-not $deployCycleOk) {
        $result.Reason = "Software Updates Deployment Evaluation Cycle was not confirmed"
    }
    elseif ($softDistFail) {
        $result.Reason = "SoftwareDistribution cleanup failed after all retries"
    }
    elseif (-not $softDistOk -and $softDistPathErr) {
        $result.Reason = "SoftwareDistribution cleanup failed during deletion"
    }
    elseif (-not $softDistOk) {
        $result.Reason = "SoftwareDistribution cleanup was not confirmed"
    }
    elseif ($wuServiceFail) {
        $result.Reason = "Windows Update service was not re-enabled correctly"
    }
    elseif (-not $wuServiceOk) {
        $result.Reason = "Windows Update service restart was not confirmed"
    }
    elseif (-not $wuRunning) {
        $result.Reason = "Windows Update service is not shown as running after restart"
    }
    elseif (-not $sessionClosed) {
        $result.Reason = "Script did not reach a clean completion"
    }
    else {
        $result.Passed = $true
        $result.Reason = "All expected UpdateCycle 4.2 steps were verified in output"
    }

    return $result
}



function Test-PendingReboot ($ComputerName) {
    $result = @{
        Status              = "Unknown (Check Failed)"
        UptimeDays          = -1
        UptimeStr           = "Unknown"
        RestartRequired     = $false
        RestartSources      = @()
        PendingUpdatesState = "NO / UNKNOWN"
        Detail              = "No WUAHandler evidence collected."
        LastScanLine        = $null
    }

    try {
        $hkml   = [UInt32]"0x80000002"
        $wmiReg = [WMIClass]"\\$ComputerName\root\default:StdRegProv"

        try {
            $cbs = $wmiReg.EnumKey($hkml, "SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\")
            if ($cbs.sNames -contains "RebootPending") {
                $result.RestartRequired = $true
                $result.RestartSources += "CBS"
            }
        } catch {}

        try {
            $wuau = $wmiReg.EnumKey($hkml, "SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\")
            if ($wuau.sNames -contains "RebootRequired") {
                $result.RestartRequired = $true
                $result.RestartSources += "WUAU"
            }
        } catch {}

        try {
            $pendingRename = $wmiReg.GetMultiStringValue($hkml, "SYSTEM\CurrentControlSet\Control\Session Manager", "PendingFileRenameOperations")
            if ($pendingRename.sValue -and $pendingRename.sValue.Count -gt 0) {
                $result.RestartRequired = $true
                $result.RestartSources += "PendingFileRename"
            }
        } catch {}

        try {
            $ccm = Invoke-WmiMethod -Namespace "ROOT\ccm\ClientSDK" -Class "CCM_ClientUtilities" -Name "DetermineIfRebootPending" -ComputerName $ComputerName -ErrorAction Stop
            if ($ccm.IsHardRebootPending -or $ccm.RebootPending) {
                $result.RestartRequired = $true
                $result.RestartSources += "SCCM"
            }
        } catch {}
    }
    catch {
        $result.Status = "Unknown (WMI Error)"
        $result.Detail = "Could not complete remote reboot checks: $($_.Exception.Message)"
        return $result
    }

    try {
        $wuaPath = "\\$ComputerName\C$\Windows\CCM\Logs\WUAHandler.log"
        if (Test-Path $wuaPath) {
            $lines = Get-Content -Path $wuaPath -Tail 500 -ErrorAction Stop

            $noUpdatesMatch = $lines | Select-String -Pattern 'no updates are available|no applicable updates|no update is available'
            $pendingMatch   = $lines | Select-String -Pattern 'is not installed|IsInstalled = 0|Pending update|Download required'

            if ($noUpdatesMatch) {
                $result.PendingUpdatesState = "NO / UNKNOWN"
                $result.Detail = "No applicable updates detected in recent WUAHandler entries."
            }
            elseif ($pendingMatch) {
                $result.PendingUpdatesState = "LIKELY"
                $result.Detail = "Evidence of pending or not-installed updates in recent WUAHandler.log entries."
            }
            elseif (-not $result.RestartRequired) {
                $result.PendingUpdatesState = "NO / UNKNOWN"
                $result.Detail = "Could not clearly determine pending state from recent WUAHandler entries."
            }
            else {
                $result.PendingUpdatesState = "NO / UNKNOWN"
                $result.Detail = "Restart required flag seen; pending state is unclear from recent entries."
            }

            $lastScanLineObj = $lines | Select-String -Pattern 'Scan' | Select-Object -Last 1
            if ($lastScanLineObj) {
                $result.LastScanLine = $lastScanLineObj.Line.Trim()
            }
        }
        else {
            $result.Detail = "WUAHandler.log not found."
        }
    }
    catch {
        $result.Detail = "Error reading WUAHandler.log: $($_.Exception.Message)"
    }

    try {
        $os = Get-CimInstance Win32_OperatingSystem -ComputerName $ComputerName -ErrorAction Stop
        $span = (Get-Date) - $os.LastBootUpTime
        $result.UptimeDays = $span.Days
        $result.UptimeStr  = "{0} days, {1} hours, {2} minutes" -f $span.Days, $span.Hours, $span.Minutes
    }
    catch {
        $result.UptimeDays = -1
        $result.UptimeStr  = "Could not retrieve uptime"
    }

    if ($result.RestartRequired) {
        $result.Status = "Reboot Pending"
    }
    elseif ($result.UptimeDays -ge 30) {
        $result.Status = "Reboot Recommended - High Uptime"
    }
    else {
        $result.Status = "Reboot Not Pending"
    }

    $result.RestartSources = @($result.RestartSources | Select-Object -Unique)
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
        $now = Get-Date

        if ($cycleDate.Year -lt $now.Year -or ($cycleDate.Year -eq $now.Year -and $cycleDate.Month -lt $now.Month)) {
            $archiveName = "Master_Dashboard_$($cycleDate.ToString('MMMyyyy')).xlsx"

            if (!(Test-Path $global:ArchivePath)) {
                New-Item $global:ArchivePath -ItemType Directory -Force | Out-Null
            }

            Move-Item $global:MasterDashboard (Join-Path $global:ArchivePath $archiveName) -Force
            Write-Host "  [Archive] Previous month archived as: $archiveName" -ForegroundColor Cyan

            $OrderedCols = @(
                "Run Cycle",
                "Incident",
                "Hostname",
                "Control Name",
                "Ctrl Stts Cd",
                "Ping Status",
                "TS Result",
                "Reboot Status",
                "Execution Status",
                "Terminal Output",
                "Control Status Summary",
                "TS Summary",
                "Uptime",
                "Available Space",
                "Timestamp",
                "Remarks"
            )

            $blankRow = New-Object PSCustomObject
            foreach ($col in $OrderedCols) {
                $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value ""
            }

            @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow

            $pkg = $null
            try {
                $pkg = Open-ExcelPackage $global:MasterDashboard
                $ws = $pkg.Workbook.Worksheets["Dashboard"]
                if ($ws -and $ws.Dimension -and $ws.Dimension.End.Row -gt 1) {
                    $ws.DeleteRow(2, $ws.Dimension.End.Row - 1)
                }
                $pkg.Save()
            }
            catch {}
            finally {
                if ($pkg) { $pkg.Dispose() }
                [System.GC]::Collect()
                [System.GC]::WaitForPendingFinalizers()
            }

            Write-Host "  [Archive] Fresh dashboard created for $($now.ToString('MMMM yyyy'))." -ForegroundColor Green
        }
    }
    catch {
        Write-ErrorLog "Monthly archive check failed: $($_.Exception.Message)"
    }
}


# ==============================================================================
# STARTUP ACTIONS
# ==============================================================================

$global:ControlMap = @()
if (Test-Path $global:ControlMapping) { $global:ControlMap = Import-Excel $global:ControlMapping }

if (!(Test-Path $global:MasterDashboard)) {
    Write-Host "  [i] Creating blank Master Dashboard for first run..." -ForegroundColor Cyan

    $firstRunCols = @(
        "Run Cycle",
        "Incident",
        "Hostname",
        "Control Name",
        "Ctrl Stts Cd",
        "Ping Status",
        "TS Result",
        "Reboot Status",
        "Execution Status",
        "Terminal Output",
        "Control Status Summary",
        "TS Summary",
        "Uptime",
        "Available Space",
        "Timestamp",
        "Remarks"
    )

    $blankRow = New-Object PSCustomObject
    foreach ($col in $firstRunCols) {
        $blankRow | Add-Member -MemberType NoteProperty -Name $col -Value ""
    }

    @($blankRow) | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -BoldTopRow -FreezeTopRow

    $initPkg = $null
    try {
        $initPkg = Open-ExcelPackage $global:MasterDashboard
        $initWs = $initPkg.Workbook.Worksheets["Dashboard"]
        if ($initWs -and $initWs.Dimension -and $initWs.Dimension.End.Row -gt 1) {
            $initWs.DeleteRow(2, $initWs.Dimension.End.Row - 1)
        }
        $initPkg.Save()
    }
    catch {}
    finally {
        if ($initPkg) { $initPkg.Dispose() }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }

    Write-Host "  [i] Blank Master Dashboard created." -ForegroundColor Green
}


Archive-MonthlyDashboard

# ==============================================================================
# MAIN MENU LOOP
# ==============================================================================
while ($true) {

    $tzObj    = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = Get-TZAbbrev $tzObj.Id

    Show-MainMenu -TimeZoneAbbrev $tzAbbrev -LastError $global:LastError

    $choice = Read-Host "Select option"
    if (-not (Test-MainMenuChoice -Choice $choice)) {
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

    Invoke-StageExtractHostnames -Choice $choice -RanSomething ([ref]$RanSomething)
    Invoke-StagePingHosts -Choice $choice -RanSomething ([ref]$RanSomething)

    if ($choice -in @("3","4","5","6","7")) {
        $master = @()
        if (Test-Path $global:MasterDashboard) {
            try {
                $loaded = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ErrorAction SilentlyContinue
                $master = @(@($loaded) | Where-Object { $null -ne $_ -and $null -ne $_."Run Cycle" -and [string]$_."Run Cycle" -ne "" })

                foreach ($mRow in $master) {
                    foreach ($col in @("Ctrl Stts Cd","Control Status Summary","Reboot Status","Remarks")) {
                        if ($null -eq $mRow.PSObject.Properties[$col]) {
                            try { $mRow | Add-Member -MemberType NoteProperty -Name $col -Value "" -Force } catch {}
                        }
                    }
                }
            }
            catch {
                $master = @()
            }
        }
    }

    if ($choice -in @("3","4","5")) {
        Invoke-StageTSExecution -Choice $choice -Master $master -RunCycle $RunCycle -TempPath $TempPath -RanSomething ([ref]$RanSomething) -MasterRef ([ref]$master)
    }

    if ($choice -in @("3","6")) {
        Invoke-StageRefreshControlStatus -Choice $choice -Master $master -RunCycle $RunCycle -RanSomething ([ref]$RanSomething) -MasterRef ([ref]$master)
    }

    if ($choice -in @("3","4","6")) {
        Invoke-StageSaveDashboard -Choice $choice -Master $master -TempPath $TempPath -RanSomething ([ref]$RanSomething)
    }

    if ($choice -eq "7") {
        Invoke-StageWeeklyReport -Choice $choice -Master $master -RanSomething ([ref]$RanSomething)
    }

    if ($choice -eq "8") {
        Invoke-StageBackupRestore -Choice $choice -RanSomething ([ref]$RanSomething)
    }

    if ($choice -eq "9") {
        while ($true) {
            $tzObj    = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
            $tzAbbrev = Get-TZAbbrev $tzObj.Id

            Show-HelperMenu -TimeZoneDisplay $tzObj.DisplayName -TimeZoneAbbrev $tzAbbrev

            $subChoice = Read-Host "Select option"
            if (-not (Test-HelperMenuChoice -Choice $subChoice)) {
                Write-Host "`n  '$subChoice' is not valid." -ForegroundColor Yellow
                Read-Host "  Press Enter..." | Out-Null
                continue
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

                if ($subChoice -eq "7") {
                Write-Host "`n[HELPER] Changing TS profile..." -ForegroundColor Cyan
                Write-Host "  Current TS Profile: $global:TSProfile" -ForegroundColor DarkGray
                Write-Host "  1 - UpdateCycle42" -ForegroundColor DarkGray
                Write-Host "  2 - UpdateFailRemoteV2" -ForegroundColor DarkGray

                $profileChoice = Read-Host "`n  Select TS profile"

                switch ($profileChoice) {
                    "1" {
                        Set-ConfigVariable "TSProfile" "UpdateCycle42"
                        $global:TSProfile = "UpdateCycle42"
                        $global:TSScript  = $global:UpdateCycle42Script
                        Write-Host "  [OK] TS profile set to UpdateCycle42" -ForegroundColor Green
                        $RanSomething = $true
                    }
                    "2" {
                        Set-ConfigVariable "TSProfile" "UpdateFailRemoteV2"
                        $global:TSProfile = "UpdateFailRemoteV2"
                        $global:TSScript  = $global:UpdateFailRemoteV2Script
                        Write-Host "  [OK] TS profile set to UpdateFailRemoteV2" -ForegroundColor Green
                        $RanSomething = $true
                    }
                    default {
                        Write-Host "  Invalid selection. TS profile not changed." -ForegroundColor Yellow
                    }
                }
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
    }
    elseif ($RanSomething) {
        Write-Host "  Press Enter to return to the menu..." -ForegroundColor DarkGray
        Read-Host | Out-Null
    }
}
