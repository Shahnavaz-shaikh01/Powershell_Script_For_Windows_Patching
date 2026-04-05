# ==============================================================================
# Script Name : WindowsPatchAutomation.ps1
# Version     : 1.8.3 (Restore Feature, Auto-Loop, Smart Column Sizing)
# Description : This script automates patching by reading tickets, pinging 
#               computers, running a background fix script, and updating an Excel tracker.
#
# --- V1.8.3 ENHANCEMENTS ---
# 1. Added Option 7: Automatically restores the most recent backup from the \Backups folder.
# 2. Smart AutoFit: Replaced standard -AutoSize with a min/max width constraint 
#    (12 to 50 chars) so columns never stretch too wide.
# 3. Auto-Loop: Removed "Press Enter" prompt, replaced with a smooth 3-second delay.
# ==============================================================================

# --- SETUP: Define where all our files and folders live ---
$BasePath        = "C:\Temp\Scripts\Automation\WindowsPatchAutomation"
$IncidentExport  = "$BasePath\Input\Incident.xlsx"        
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"      
$PingFile        = "$BasePath\Output\PingResults.xlsx"    
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"      
$BackupPath      = "$BasePath\Backups"                    
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"  
$ControlDataPath = "$BasePath\Input\ControlMappingData"   
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"       
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"        

Import-Module ImportExcel -ErrorAction Stop

$ControlMap = @()
if (Test-Path $ControlMapping) { $ControlMap = Import-Excel $ControlMapping }

# ==============================================================================
# MAIN MENU
# ==============================================================================
wwhile ($true) {
    Clear-Host
    $scriptHasErrors = $false
    
    Write-Host "=== WINDOWS PATCH AUTOMATION (v1.8.3) ===" -ForegroundColor Cyan
        
    Write-Host "1 - Extract Hostnames " -NoNewline; Write-Host "(From Incident Export)" -ForegroundColor DarkGray
    Write-Host "2 - Ping Hosts " -NoNewline; Write-Host "(Check if systems are online)" -ForegroundColor DarkGray
    Write-Host "3 - Full Run " -NoNewline; Write-Host "(Extract, Ping, TS Execution, Refresh Controls)" -ForegroundColor DarkGray
    Write-Host "4 - TS Execution Only " -NoNewline; Write-Host "(Run patching script directly)" -ForegroundColor DarkGray
    Write-Host "5 - Control Status Refresh " -NoNewline; Write-Host "(Update patch compliance status)" -ForegroundColor DarkGray
    Write-Host "6 - Weekly Report " -NoNewline; Write-Host "(Generate simple report in Sheet 3)" -ForegroundColor DarkGray
    Write-Host "7 - Restore Backup " -NoNewline; Write-Host "(Undo last changes)" -ForegroundColor DarkGray
    Write-Host "8 - Exit"

    $choice = Read-Host "`nSelect an option"
    if ($choice -eq "8") { 
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break 
    }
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
        Write-Host "Hostnames.xlsx created successfully." -ForegroundColor Green
    }

   # ================= STAGE 2: PING =================
    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Running ping test..." -ForegroundColor Cyan
        if (!(Test-Path $HostnameFile)) { Write-Host "Run extraction first." -ForegroundColor Yellow }
        else {
            $hosts = Import-Excel $HostnameFile
            $pingResults = @()
            
            foreach ($h in $hosts) {
                Write-Host -NoNewline "Pinging $($h.Hostname)... "
                $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
                
                if ($alive) {
                    Write-Host "[Online]" -ForegroundColor Green
                    $PingStatus = "Online"
                } else {
                    Write-Host "[Offline]" -ForegroundColor DarkGray
                    $PingStatus = "Offline"
                }

                $pingResults += [PSCustomObject]@{
                    Incident = $h.Incident; Hostname = $h.Hostname
                    ControlName = $h.ControlName; PingStatus = $PingStatus
                }
            }
            $pingResults | Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet
            Write-Host "PingResults.xlsx created successfully." -ForegroundColor Green
        }
    }

    # ================= LOAD DASHBOARD =================
    if ($choice -in @("3","4","5","6")) {
        $OrderedColumns = @("Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd", "Ping Status", "TS Result", "Execution Status", "Terminal Output", "Control Status Summary", "TS Summary", "Uptime", "Timestamp", "Remarks")
        
        $master = @()
        if (Test-Path $MasterDashboard) {
            try { $master = Import-Excel $MasterDashboard -WorksheetName "Dashboard" | Select-Object $OrderedColumns } catch { $master=@() }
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
                
                if ($Ping -eq "Online") { Write-Host "[Online] Processing $Hostname" -ForegroundColor Green }
                else { Write-Host "[Offline] Processing $Hostname" -ForegroundColor Gray }
                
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
                        
                        $process = Start-Process powershell.exe -WindowStyle Hidden -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" -Wait -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr
                        
                        $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                        
                        $TerminalOutput = ($FullOutput -split '\r?\n' | Where-Object { $_ -match '\S' })[0]
                        if (-not $TerminalOutput) { $TerminalOutput = "Execution finished with no output." }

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
        
        if (Test-Path $MasterDashboard) {
            Write-Host "Creating backup of Master Dashboard..." -ForegroundColor Gray
            if (!(Test-Path $BackupPath)) { New-Item $BackupPath -ItemType Directory -Force | Out-Null }
            $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
            Copy-Item $MasterDashboard "$BackupPath\Master_Dashboard_Backup_$timestamp.xlsx" -Force
        }

        # Removed basic -AutoSize, strictly using formatting here.
        $master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow

        # --- Smart Auto-Fit & Enforce Sheet Ordering ---
        try {
            $pkg = Open-ExcelPackage $MasterDashboard
            $ws = $pkg.Workbook.Worksheets["Dashboard"]
            if ($ws) {
                # This ensures columns auto-fit, but are capped between 12 and 50 characters wide.
                $ws.Cells.AutoFitColumns(12, 50) 
                $pkg.Workbook.Worksheets.MoveToStart("Dashboard")
            }
            Close-ExcelPackage $pkg
        } catch { }

        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        Write-Host "Data Saved Successfully. Dashboard perfectly sized." -ForegroundColor Green
    }

    # ================= STAGE 6: WEEKLY REPORT =================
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
            "Report Generated On"        = Get-Date -Format "yyyy-MM-dd HH:mm"
            "Latest Run Cycle Analyzed"  = $latestRunCycle
            "Total Tickets Processed"    = $totalIncidents
            "Systems Offline (Skipped)"  = $offlineCount
            "Script Executed Successfully"= $successCount
            "Script Executed (Failed)"   = $failedCount
            "FULLY RESOLVED (Success + Green)" = $resolvedAndGreen
        }

        $Report | Export-Excel $MasterDashboard -WorksheetName "WeeklyReport" -Append -BoldTopRow -FreezeTopRow
        
        try {
            $pkg = Open-ExcelPackage $MasterDashboard
            $ws = $pkg.Workbook.Worksheets["WeeklyReport"]
            if ($ws) {
                $ws.Cells.AutoFitColumns(15, 45) # Clean sizing for the report sheet
                $pkg.Workbook.Worksheets.MoveToEnd("WeeklyReport")
            }
            Close-ExcelPackage $pkg
        } catch { } 

        Write-Host "Weekly Report updated successfully (History appended)." -ForegroundColor Green
    }

    # ================= STAGE 7: RESTORE BACKUP =================
    if ($choice -eq "7") {
        Write-Host "`n[STAGE 7] Restoring Last Backup..." -ForegroundColor Cyan
        if (Test-Path $BackupPath) {
            # Find the newest .xlsx file in the Backups folder
            $lastBackup = Get-ChildItem -Path $BackupPath -Filter "*.xlsx" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            
            if ($lastBackup) {
                Copy-Item $lastBackup.FullName -Destination $MasterDashboard -Force
                Write-Host "Successfully restored backup: $($lastBackup.Name)" -ForegroundColor Green
            } else {
                Write-Host "No backup files found in $BackupPath." -ForegroundColor Yellow
            }
        } else {
            Write-Host "Backup folder ($BackupPath) does not exist yet. Run Stage 5 first to create a backup." -ForegroundColor Yellow
        }
    }

    # Replaced 'Read-Host' with an automatic 3-second delay so you can read the success messages
    Start-Sleep -Seconds 3
}