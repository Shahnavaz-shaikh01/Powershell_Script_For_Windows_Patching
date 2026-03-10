# ==============================================================================
# Script Name : WindowsPatchAutomation.ps1
# Author      : Shahnavaz Shaikh
# Version     : 1.8.2 (Smart Control Resolution, Array Fix, Simple Insights)
# ==============================================================================

$BasePath        = "C:\Temp\Scripts\Automation"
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

# ==============================================================================
# INFINITE MENU LOOP
# ==============================================================================
while ($true) {
    Clear-Host
    Write-Host "=== Windows Patch Automation (v1.8.2) ===" -ForegroundColor Cyan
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
        [array]$output = @()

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
            [array]$pingResults = @()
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
        $OrderedColumns = @("Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd", "Ping Status", "TS Result", "Execution Status", "Terminal Output", "Control Status Summary", "TS Summary", "Uptime", "Timestamp", "Remarks")
        
        # Enforce [array] and @() to prevent op_Addition errors on single-row spreadsheets
        [array]$master = @()
        
        if (Test-Path $MasterDashboard) {
            try { 
                [array]$master = @(Import-Excel $MasterDashboard | Select-Object $OrderedColumns) 
            } catch { 
                [array]$master = @() 
            }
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
                    "Uptime" = $Uptime; "Timestamp" = Get-Date; "Remarks" = ""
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

                # SMART FILE RESOLUTION LOGIC
                if (-not $DatasetCache.ContainsKey($controlName)) {
                    $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
                    
                    # If CSEC.EP.1A.xlsx doesn't exist, try removing the 'A' or 'B' (CSEC.EP.1.xlsx)
                    if (-not (Test-Path $ctrlFile)) {
                        if ($controlName -match "^(CSEC\.[A-Za-z]+\.\d+)[A-Z]$") {
                            $parentControl = $Matches[1]
                            $fallbackFile = Join-Path $ControlDataPath "$parentControl.xlsx"
                            if (Test-Path $fallbackFile) { 
                                Write-Host "  -> Falling back to parent dataset: $parentControl.xlsx for $controlName" -ForegroundColor DarkGray
                                $ctrlFile = $fallbackFile 
                            }
                        }
                    }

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
        $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } | Export-Excel $MasterDashboard -WorksheetName "Sheet2" -ClearSheet -AutoSize

        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        Write-Host "Data Saved Successfully. Remarks column preserved." -ForegroundColor Green
    }

    # ================= STAGE 6: SIMPLE WEEKLY REPORTING =================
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

        $Report | Export-Excel $MasterDashboard -WorksheetName "Sheet3_WeeklyReport" -ClearSheet -AutoSize -BoldTopRow
        Write-Host "Weekly Report created on Sheet3_WeeklyReport." -ForegroundColor Green
    }

    Read-Host "`nPress [Enter] to return to the main menu..."
}