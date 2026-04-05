# ==============================================================================
# Script Name : WindowsPatchAutomation.ps1
# Version     : 1.8.0 (Simple Dashboard + Persistent Remarks Column)
# ==============================================================================

$BasePath        = "C:\Temp\Scripts\Automation\WindowsPatchAutomation"
$IncidentExport  = "$BasePath\Input\Incident.xlsx"
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"
$PingFile        = "$BasePath\Output\PingResults.xlsx"
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"
$ControlDataPath = "$BasePath\Input\ControlMappingData"
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"

Import-Module ImportExcel -ErrorAction Stop

$ControlMap = @()
if (Test-Path $ControlMapping) { $ControlMap = Import-Excel $ControlMapping }


<#
# ==============================================================================

Planned Feature Enhancements

# ==============================================================================

Ping Terminal Output & Color-Coding: In Stage 2 (and Stage 3), I will update the console output to explicitly show [Online] in Green and [Offline] in Gray next to the hostname.

Hidden TS Execution: In Stage 3, I will add the -WindowStyle Hidden parameter to the Start-Process command so the new blank PowerShell windows open in the background, keeping your main UI clean.

Sheet Position Independence: The script currently uses -ClearSheet and rewrites the whole dashboard. If sheet positions change, this can cause data loss. I will update the logic so it explicitly reads from and writes to the named "Dashboard" sheet. I will also ensure it preserves existing data even if the column order or sheet index gets moved manually in Excel.

Automatic Backups: Right before Stage 5 writes any data to the Master Dashboard, I will add a logic block to check for a \Backups folder (and create it if it doesn't exist), then copy the current Master Dashboard there with a timestamped filename.

Weekly Report Append Mode (Sheet 3): In Stage 6, I will remove the -ClearSheet flag and add the -Append flag. This will keep a running history of your weekly reports on the same sheet.

Column Width Adjustments: Relying purely on -AutoSize in the ImportExcel module makes columns infinitely wide if there is a long string. I will limit this behavior so your Excel document looks clean (similar to the standard Alt + H + O + I formatting).

Terminal Output Cell Limit: In Stage 3, instead of dumping the entire multi-line $TerminalOutput into the Excel cell (which elongates the rows), I will modify it to only capture and export the first line of the output.

Commenting Out Tableau Sheet Logic: In Stage 5, I will comment out the specific block of code that generates the "Download Dataset from tableau" worksheet, leaving it intact but disabled for future use while you work with the Tableau team.

# ==============================================================================

#>

# ==============================================================================
# INFINITE MENU LOOP
# ==============================================================================
while ($true) {
    Clear-Host
    Write-Host "=== Windows Patch Automation (v1.8.0) ===" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "1 - Extract Hostnames (From Incidents)"
    Write-Host "2 - Ping Hosts (Check if Online)"
    Write-Host "3 - Full Run (Recommended: Extract, Ping, TS, Refresh)"
    Write-Host "4 - TS Execution Only (Run Patching Script)"
    Write-Host "5 - Control Status Refresh Only"
    Write-Host "6 - Generate Simple Weekly Report (Sheet 3)"
    Write-Host "7 - Exit"

    $choice = Read-Host "`nSelect option"
    if ($choice -eq "7") { 
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break 
    }

    # ================= STAGE 1: EXTRACTION =================
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames..." -ForegroundColor Cyan
        $rows = Import-Excel $IncidentExport
        $output = @()

        foreach ($r in $rows) {
            if (!$r.Number) { continue }
            $hostname = $null
            if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") { $hostname = $Matches[1].ToUpper() }
            $desc = $null
            if ($r.Description -match "Description[:\s]+(.+)") { $desc = $Matches[1].Trim() }

            if ($desc -and $ControlMap) {
                $matches = $ControlMap | Where-Object { $_."Control Description" -eq $desc }
                if ($matches) {
                    foreach ($m in $matches) {
                        $output += [PSCustomObject]@{
                            Incident = $r.Number; Hostname = $hostname
                            Description = "$($m.'Control Description') ($($m.'Control Name'))"
                            ControlName = $m."Control Name"
                        }
                    }
                    continue
                }
            }
            if ($hostname -and -not $matches) {
                $output += [PSCustomObject]@{ Incident = $r.Number; Hostname = $hostname; Description = $desc; ControlName = $null }
            }
        }
        $output | Sort-Object Hostname -Unique | Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
        Write-Host "Hostnames.xlsx created successfully."
    }

    # ================= STAGE 2: PING =================
    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Running ping test..." -ForegroundColor Cyan
        if (!(Test-Path $HostnameFile)) { Write-Host "Run extraction first." -ForegroundColor Yellow }
        else {
            $hosts = Import-Excel $HostnameFile
            $pingResults = @()
            foreach ($h in $hosts) {
                Write-Host "Pinging $($h.Hostname)..."
                $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
                $pingResults += [PSCustomObject]@{
                    Incident = $h.Incident; Hostname = $h.Hostname
                    ControlName = $h.ControlName; PingStatus = if ($alive) { "Online" } else { "Offline" }
                }
            }
            $pingResults | Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet
            Write-Host "PingResults.xlsx created successfully."
        }
    }

    # ================= LOAD DASHBOARD (For Stages 3, 4, 5, 6) =================
    if ($choice -in @("3","4","5","6")) {
        # Added "Remarks" to the very end. This ensures your typed notes are never deleted.
        $OrderedColumns = @("Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd", "Ping Status", "TS Result", "Execution Status", "Terminal Output", "Control Status Summary", "TS Summary", "Uptime", "Timestamp", "Remarks")
        $master = @()
        if (Test-Path $MasterDashboard) {
            try { $master = Import-Excel $MasterDashboard | Select-Object $OrderedColumns } catch { $master=@() }
        } elseif ($choice -in @("5","6")) {
            Write-Host "Master Dashboard not found. Cannot run this option standalone." -ForegroundColor Red; continue
        }
    }

    # ================= STAGE 3: TS EXECUTION =================
    if ($choice -in @("3","4")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
        if (!(Test-Path $PingFile)) { Write-Host "Ping results missing." -ForegroundColor Yellow }
        else {
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            $targets = Import-Excel $PingFile

            foreach ($t in $targets) {
                $Hostname = $t.Hostname; $Incident = $t.Incident; $Ping = $t.PingStatus; $ControlName = $t.ControlName
                Write-Host "Processing $Hostname"
                $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"

                $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                if ($prevSuccess) {
                    $TSResult="Skipped"; $ExecStatus="Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                    $TerminalOutput="TS previously completed successfully."
                }
                elseif ($Ping -eq "Offline") {
                    $TSResult="Skipped"; $ExecStatus="Execution skipped - system offline"; $TerminalOutput="System offline."
                }
                else {
                    try {
                        $stdout="$TempPath\$Hostname.out.txt"; $stderr="$TempPath\$Hostname.err.txt"
                        $process = Start-Process powershell.exe -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" -Wait -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr
                        $TerminalOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)

                        if ($process.ExitCode -eq 0) { $TSResult="Success"; $ExecStatus="Maintenance completed successfully" } 
                        else { $TSResult="Failed"; $ExecStatus="Maintenance returned error" }
                        
                        Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        try {
                            $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                            $span = (Get-Date) - $os.LastBootUpTime
                            $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                        } catch { $Uptime="Unavailable" }
                    }
                    catch { $TSResult="Failed"; $ExecStatus="Execution error"; $TerminalOutput=$_.Exception.Message }
                }

                $master += [PSCustomObject]@{
                    "Run Cycle" = $RunCycle; "Incident" = $Incident; "Hostname" = $Hostname; "Control Name" = $ControlName
                    "Ctrl Stts Cd" = ""; "Ping Status" = $Ping; "TS Result" = $TSResult; "Execution Status" = $ExecStatus
                    "Terminal Output" = $TerminalOutput; "Control Status Summary" = ""; "TS Summary" = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"
                    "Uptime" = $Uptime; "Timestamp" = Get-Date; "Remarks" = "" # Blank remarks for new rows
                }
            }
        }
    }

    # ================= STAGE 4: STATUS REFRESH =================
    if ($choice -in @("3","5")) {
        Write-Host "`n[STAGE 4] Running Control Status Refresh..." -ForegroundColor Cyan
        $RefreshCycle = if ($choice -eq "5") { $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle" } else { $RunCycle }

        if (-not $RefreshCycle) { Write-Host "No data found to refresh." -ForegroundColor Yellow } 
        else {
            $DatasetCache = @{}
            $currentRows = $master | Where-Object { $_."Run Cycle" -eq $RefreshCycle }

            foreach ($row in $currentRows) {
                $masterHost = [string]$row.Hostname
                if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
                $masterHost = $masterHost.Trim().ToUpper()
                $controlName = $row."Control Name"
                if (-not $controlName) { continue }

                if (-not $DatasetCache.ContainsKey($controlName)) {
                    $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
                    if (Test-Path $ctrlFile) {
                        $tempData = Import-Excel $ctrlFile
                        if ($tempData) {
                            $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                            if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") { $tempData = Import-Excel $ctrlFile -StartRow 2 }
                            
                            $hostCol = $null
                            foreach ($p in $tempData[0].PSObject.Properties.Name) { if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") { $hostCol = $p; break } }
                            
                            $fastLookup = @{}
                            if ($hostCol) { foreach ($record in $tempData) { $val = [string]$record.$hostCol; if ($val) { $fastLookup[$val.Trim().ToUpper()] = $record } } }
                            $DatasetCache[$controlName] = $fastLookup
                        } else { $DatasetCache[$controlName] = @{} }
                    } else { $DatasetCache[$controlName] = @{} }
                }

                $lookupCache = $DatasetCache[$controlName]
                if ($lookupCache[$masterHost]) {
                    $hostData = $lookupCache[$masterHost]
                    $sumCtrlStt = ""; $sumLstHrt = ""; $sumOsBuild = ""
                    foreach ($p in $hostData.PSObject.Properties) {
                        $cleanName = $p.Name.Trim()
                        if ($cleanName -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                        if ($cleanName -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                        if ($cleanName -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
                    }
                    $row."Ctrl Stts Cd" = $sumCtrlStt
                    $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
                }
            }
        }
    }

    # ================= STAGE 5: SAVE DASHBOARD =================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan
        
        $master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow -AutoSize

        $ControlNames = $master | Where-Object { $_."Control Name" } | Select-Object -ExpandProperty "Control Name" | Sort-Object -Unique
        $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } | Export-Excel $MasterDashboard -WorksheetName "Download Dataset from tableau" -ClearSheet -AutoSize

        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        Write-Host "Data Saved Successfully. Remarks column preserved." -ForegroundColor Green
    }

    # ==============================================================================
    # STAGE 6: DECOUPLED WEEKLY REPORTING (Can be safely deleted without breaking anything)
    # ==============================================================================
    if ($choice -eq "6") {
        Write-Host "`n[STAGE 6] Generating Simple Weekly Report..." -ForegroundColor Cyan
        
        $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
        $currentData = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }

        $totalIncidents = @($currentData).Count
        $offlineCount   = @($currentData | Where-Object { $_."Ping Status" -eq "Offline" }).Count
        $successCount   = @($currentData | Where-Object { $_."TS Result" -eq "Success" }).Count
        $failedCount    = @($currentData | Where-Object { $_."TS Result" -eq "Failed" }).Count
        $resolvedAndGreen = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count

        $Report = [PSCustomObject]@{
            "Report Generated On"       = Get-Date -Format "yyyy-MM-dd HH:mm"
            "Latest Run Cycle Analyzed" = $latestRunCycle
            "Total Tickets Processed"   = $totalIncidents
            "Systems Offline (Skipped)" = $offlineCount
            "Script Executed Successfully"= $successCount
            "Script Executed (Failed)"  = $failedCount
            "FULLY RESOLVED (Success + Green)" = $resolvedAndGreen
        }

        $Report | Export-Excel $MasterDashboard -WorksheetName "WeeklyReport" -ClearSheet -AutoSize -BoldTopRow
        Write-Host "Weekly Report created on WeeklyReport." -ForegroundColor Green
    }

    # Pause before looping back to the menu
    Read-Host "`nPress [Enter] to return to the main menu..."
}