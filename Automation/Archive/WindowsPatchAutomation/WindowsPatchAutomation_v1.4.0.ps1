# ==========================================================

Clear-Host
Write-Host "=== Windows Patch Automation ===" -ForegroundColor Cyan

# ==============================================================================
# CONFIGURATION & FOLDER PATHS
# Define all the paths required for the script to function correctly.
# ==============================================================================
$BasePath        = "C:\Temp\Scripts\Automation"
$IncidentExport  = "$BasePath\Input\Incident.xlsx"             # Raw incidents
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"           # Extracted hosts
$PingFile        = "$BasePath\Output\PingResults.xlsx"         # Ping results
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"           # Main database
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"     # Patching script
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"       # Desc to Control mapping
$ControlDataPath = "$BasePath\Input\ControlMappingData"        # Raw Control files (CSEC.EP.1.xlsx)

# Run cycle acts as a unique ID for this execution (Format: DDMMYYYY-HHMM)
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"             # Temp folder for TS output logs

Import-Module ImportExcel -ErrorAction Stop

# ==============================================================================
# INTERACTIVE MENU
# Allow the analyst to choose which part of the process to run.
# ==============================================================================
Write-Host ""
Write-Host "1 - Extract Hostnames (From Incidents)"
Write-Host "2 - Ping Hosts (Check if Online)"
Write-Host "3 - Full Run (Recommended: Extract, Ping, TS, Refresh)"
Write-Host "4 - TS Execution Only (Run Patching Script)"
Write-Host "5 - Control Status Refresh Only (Update Green/Red Status)"
Write-Host "6 - Generate Insights Report (Analytics for latest cycle)"
Write-Host "7 - Exit"

$choice = Read-Host "Select option"
if ($choice -eq "7") { exit }

# Load Control Mapping file into memory if it exists (Used to map descriptions to Control Names)
$ControlMap = @()
if (Test-Path $ControlMapping) { $ControlMap = Import-Excel $ControlMapping }

# ==============================================================================
# STAGE 1 — HOSTNAME EXTRACTION
# Reads Incident.xlsx, parses the description to find Hostnames and maps 
# them to their specific Control Name using ControlMapping.xlsx.
# ==============================================================================
if ($choice -in @("1","3")) {
    Write-Host "`n[STAGE 1] Extracting hostnames..." -ForegroundColor Cyan
    $rows = Import-Excel $IncidentExport
    $output = @()

    foreach ($r in $rows) {
        if (!$r.Number) { continue } # Skip blank rows

        # Regex search to find "Computer Name: XXXXX" inside the description
        $hostname = $null
        if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
            $hostname = $Matches[1].ToUpper()
        }

        # Regex search to find "Description: XXXXX" inside the description
        $desc = $null
        if ($r.Description -match "Description[:\s]+(.+)") {
            $desc = $Matches[1].Trim()
        }

        # Match description to Control Name
        if ($desc -and $ControlMap) {
            $matches = $ControlMap | Where-Object { $_."Control Description" -eq $desc }
            if ($matches) {
                foreach ($m in $matches) {
                    $controlName = $m."Control Name"
                    $descWithControl = "$($m.'Control Description') ($controlName)"
                    
                    # Add to tracking array
                    $output += [PSCustomObject]@{
                        Incident    = $r.Number
                        Hostname    = $hostname
                        Description = $descWithControl
                        ControlName = $controlName
                    }
                }
                continue # Move to next incident
            }
        }

        # Fallback if no matching control name is found
        if ($hostname -and -not $matches) {
            $output += [PSCustomObject]@{
                Incident    = $r.Number; Hostname = $hostname
                Description = $desc; ControlName = $null
            }
        }
    }

    # Remove duplicates and save to Hostnames.xlsx (-AutoSize auto-fits columns)
    $output | Sort-Object Hostname -Unique | Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
    Write-Host "Hostnames.xlsx created successfully."
}

# ==============================================================================
# STAGE 2 — PING VALIDATION
# Pings every extracted hostname to ensure it's online before wasting time
# trying to run troubleshooting scripts on dead machines.
# ==============================================================================
if ($choice -in @("2","3")) {
    Write-Host "`n[STAGE 2] Running ping test..." -ForegroundColor Cyan
    if (!(Test-Path $HostnameFile)) { Write-Host "Run extraction first." -ForegroundColor Yellow; exit }

    $hosts = Import-Excel $HostnameFile
    $pingResults = @()

    foreach ($h in $hosts) {
        Write-Host "Pinging $($h.Hostname)..."
        # Test-Connection checks if machine responds to a ping
        $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
        $status = if ($alive) { "Online" } else { "Offline" }

        $pingResults += [PSCustomObject]@{
            Incident    = $h.Incident; Hostname = $h.Hostname
            ControlName = $h.ControlName; PingStatus = $status
        }
    }

    # Save to PingResults.xlsx
    $pingResults | Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet
    Write-Host "PingResults.xlsx created successfully."
}

# ==============================================================================
# SHARED SETUP FOR STAGES 3, 4, 5, and 6
# Sets up the exact column order required for the Master Dashboard.
# ==============================================================================
if ($choice -in @("3","4","5","6")) {
    $OrderedColumns = @(
        "Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd",
        "Ping Status", "TS Result", "Execution Status", "Terminal Output",
        "Control Status Summary", "TS Summary", "Uptime", "Timestamp"
    )

    $master = @()
    if (Test-Path $MasterDashboard) {
        try { 
            # Load existing dashboard and enforce strict column order
            $master = Import-Excel $MasterDashboard 
            $master = $master | Select-Object $OrderedColumns
        } catch { $master=@() }
    } elseif ($choice -in @("5","6")) {
        Write-Host "Master Dashboard not found. Cannot run this option standalone." -ForegroundColor Red; exit
    }
}

# ==============================================================================
# STAGE 3 — TS EXECUTION (TROUBLESHOOTING SCRIPT)
# Executes UpdateCycle_v4.2.ps1 on machines that are online and haven't
# already been successfully patched in a previous run.
# ==============================================================================
if ($choice -in @("3","4")) {
    Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
    if (!(Test-Path $PingFile)) { Write-Host "Ping results missing." -ForegroundColor Yellow; exit }

    New-Item $TempPath -ItemType Directory -Force | Out-Null
    $targets = Import-Excel $PingFile

    foreach ($t in $targets) {
        $Hostname = $t.Hostname; $Incident = $t.Incident; $Ping = $t.PingStatus; $ControlName = $t.ControlName
        Write-Host "Processing $Hostname"
        $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"

        # Check if system was successfully processed in the past to avoid duplicate work
        $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

        if ($prevSuccess) {
            $TSResult="Skipped"; $ExecStatus="Already completed in previous run ($($prevSuccess.'Run Cycle'))"
            $TerminalOutput="TS previously completed successfully."
        }
        elseif ($Ping -eq "Offline") {
            $TSResult="Skipped"; $ExecStatus="Execution skipped - system offline"
            $TerminalOutput="System offline."
        }
        else {
            try {
                # Setup temp log files for stdout and stderr
                $stdout="$TempPath\$Hostname.out.txt"; $stderr="$TempPath\$Hostname.err.txt"

                # Execute patching script silently in the background
                $process = Start-Process powershell.exe -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" `
                    -Wait -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                $TerminalOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)

                if ($process.ExitCode -eq 0) {
                    $TSResult="Success"; $ExecStatus="Maintenance completed successfully"
                } else {
                    $TSResult="Failed"; $ExecStatus="Maintenance returned error"
                }
                Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue

                # Calculate System Uptime
                try {
                    $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                    $span = (Get-Date) - $os.LastBootUpTime
                    $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                } catch { $Uptime="Unavailable" }
            }
            catch {
                $TSResult="Failed"; $ExecStatus="Execution error"; $TerminalOutput=$_.Exception.Message
            }
        }

        # Append new record to the Master Array in memory
        $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"
        $master += [PSCustomObject]@{
            "Run Cycle" = $RunCycle; "Incident" = $Incident; "Hostname" = $Hostname; "Control Name" = $ControlName
            "Ctrl Stts Cd" = ""; "Ping Status" = $Ping; "TS Result" = $TSResult; "Execution Status" = $ExecStatus
            "Terminal Output" = $TerminalOutput; "Control Status Summary" = ""; "TS Summary" = $Summary
            "Uptime" = $Uptime; "Timestamp" = Get-Date
        }
    }
}

# ==============================================================================
# STAGE 4 — CONTROL STATUS REFRESH
# Reads dataset files (e.g., CSEC.EP.1.xlsx), matches hostnames via an index,
# and pulls in current compliance data (GREEN/RED).
# ==============================================================================
if ($choice -in @("3","5")) {
    Write-Host "`n[STAGE 4] Running Control Status Refresh..." -ForegroundColor Cyan
    
    # Identify which run cycle to refresh data for
    $RefreshCycle = if ($choice -eq "5") { 
        $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle" 
    } else { $RunCycle }

    if (-not $RefreshCycle) {
        Write-Host "No data found to refresh." -ForegroundColor Yellow
    } else {
        Write-Host "Refreshing data for cycle: $RefreshCycle" -ForegroundColor DarkGray
        $DatasetCache = @{}
        $currentRows = $master | Where-Object { $_."Run Cycle" -eq $RefreshCycle }

        foreach ($row in $currentRows) {
            $masterHost = [string]$row.Hostname
            if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
            $masterHost = $masterHost.Trim().ToUpper()

            $controlName = $row."Control Name"
            if (-not $controlName) { continue }

            # If dataset file isn't loaded into RAM yet, load it now
            if (-not $DatasetCache.ContainsKey($controlName)) {
                $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
                
                # IMPORTANT: If file is missing, it skips gracefully without breaking
                if (Test-Path $ctrlFile) {
                    Write-Host "Caching and Indexing dataset: $controlName..." -ForegroundColor Gray
                    
                    $tempData = Import-Excel $ctrlFile
                    if ($tempData -and $tempData.Count -gt 0) {
                        
                        # Fix for invisible title rows pushing headers down
                        $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                        if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                            $tempData = Import-Excel $ctrlFile -StartRow 2
                        }

                        # Find the correct column name even if it has hidden spaces
                        $hostCol = $null
                        foreach ($p in $tempData[0].PSObject.Properties.Name) {
                            if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") {
                                $hostCol = $p; break
                            }
                        }

                        # Build super-fast lookup dictionary
                        $fastLookup = @{}
                        if ($hostCol) {
                            foreach ($record in $tempData) {
                                $val = [string]$record.$hostCol
                                if (-not [string]::IsNullOrWhiteSpace($val)) {
                                    $fastKey = $val.Trim().ToUpper()
                                    if (-not $fastLookup.ContainsKey($fastKey)) { $fastLookup[$fastKey] = $record }
                                }
                            }
                        }
                        $DatasetCache[$controlName] = $fastLookup
                    } else { $DatasetCache[$controlName] = @{} }
                } else { $DatasetCache[$controlName] = @{} }
            }

            # Extract compliance data and write to memory
            $lookupCache = $DatasetCache[$controlName]
            if ($lookupCache -and $lookupCache.Count -gt 0) {
                $hostData = $lookupCache[$masterHost]

                if ($hostData) {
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
}

# ==============================================================================
# STAGE 5 — SAVING DATA TO DASHBOARD
# Dumps the entire $master array back to Excel using Auto-Fit columns.
# ==============================================================================
if ($choice -in @("3","4","5")) {
    Write-Host "`n[STAGE 5] Updating Master Dashboard..." -ForegroundColor Cyan
    $master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -AutoSize -BoldTopRow -FreezeTopRow -ClearSheet

    # Generates Sheet2 (Unique Control Names)
    Write-Host "[STAGE 5] Running Control Name Scan (Sheet2)..." -ForegroundColor Cyan
    $ControlNames = $master | Where-Object { $_."Control Name" -ne $null -and $_."Control Name" -ne "" } | Select-Object -ExpandProperty "Control Name" | Sort-Object -Unique
    $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } | Export-Excel $MasterDashboard -WorksheetName "Sheet2" -ClearSheet -AutoSize

    if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue } # Cleanup temp files
    Write-Host "`nAutomation execution completed successfully." -ForegroundColor Green
}

# ==============================================================================
# STAGE 6 — GENERATE INSIGHTS REPORT
# Analyzes the latest run cycle to calculate actionable metrics and outputs
# them to Sheet3 ("Insights").
# ==============================================================================
if ($choice -eq "6") {
    Write-Host "`n[STAGE 6] Generating Insights Report..." -ForegroundColor Cyan
    
    # Find latest run cycle
    $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
    $currentData = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }

    # Calculate requested metrics
    $totalProcess = @($currentData).Count
    $sysOffline   = @($currentData | Where-Object { $_."Ping Status" -eq "Offline" }).Count
    
    # Resolved: Script ran successfully AND system is now compliant (Green)
    $sysResolved  = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count
    
    # Pending: Script was skipped, offline, or not run yet
    $sysPending   = @($currentData | Where-Object { $_."TS Result" -eq "Skipped" -or [string]::IsNullOrWhiteSpace($_."TS Result") }).Count
    
    # Red Flag: Script ran successfully, but dataset still shows them as RED/Non-Compliant
    $sysStillRed  = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)RED|NON" }).Count

    # Build report object
    $insightsObj = [PSCustomObject]@{
        "Target Run Cycle"              = $latestRunCycle
        "Total Systems Checked"         = $totalProcess
        "Systems Offline"               = $sysOffline
        "Systems Pending / Skipped"     = $sysPending
        "Resolved (TS Success + GREEN)" = $sysResolved
        "Action Required (TS Success but still RED)" = $sysStillRed
        "Report Timestamp"              = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    }

    # Export to Sheet3 ("Insights")
    $insightsObj | Export-Excel $MasterDashboard -WorksheetName "Insights" -AutoSize -ClearSheet -BoldTopRow
    Write-Host "Insights Report successfully generated on the 'Insights' sheet (Sheet3)." -ForegroundColor Green
}
