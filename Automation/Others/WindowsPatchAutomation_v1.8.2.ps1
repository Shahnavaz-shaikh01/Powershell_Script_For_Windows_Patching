# ==============================================================================
# Script Name : WindowsPatchAutomation.ps1
# Version     : 1.8.2 (Cosmetic UI, Sheet Ordering, Consistent Formatting)
# Description : This script automates patching by reading tickets, pinging 
#               computers, running a background fix script, and updating an Excel tracker.
#
# --- V1.8.2 ENHANCEMENTS (Formatting & UI Only) ---
# 1. Sheet Ordering: Enforces "Dashboard" as the first sheet and "WeeklyReport" 
#    as the last sheet, keeping "Download Dataset from tableau" perfectly in the middle.
# 2. Perfect Auto-Sizing: Applied -AutoSize to all exports so columns automatically 
#    snap to the perfect width (like double-clicking the column header).
# 3. Consistent Headers: Added -BoldTopRow and -FreezeTopRow to all sheets so 
#    they all have the exact same professional, uniform look.
# 4. Safe Appending: Maintained the -Append flag for the Weekly Report.
# ==============================================================================

# --- SETUP: Define where all our files and folders live ---
$BasePath        = "C:\Temp\Scripts\Automation\WindowsPatchAutomation"
$IncidentExport  = "$BasePath\Input\Incident.xlsx"        # Raw tickets from the ticketing system
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"      # Clean list of computer names
$PingFile        = "$BasePath\Output\PingResults.xlsx"    # List showing who is online/offline
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"      # Our main tracking sheet
$BackupPath      = "$BasePath\Backups"                    # Folder to keep safe copies of the dashboard
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"# The actual script that fixes the computers
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"  # Maps ticket descriptions to control names
$ControlDataPath = "$BasePath\Input\ControlMappingData"   # Folder with the Tableau data sheets
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"       # A timestamp tag for this specific run
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"        # A temporary folder to hold script output logs

# Load the tool that lets PowerShell read and write Excel files
Import-Module ImportExcel -ErrorAction Stop

# Load the Control Mapping file if it exists, so we know what controls we are dealing with
$ControlMap = @()
if (Test-Path $ControlMapping) { $ControlMap = Import-Excel $ControlMapping }

# ==============================================================================
# MAIN MENU: Keep showing this menu until the user presses 7 to exit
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
    # What it does: Opens the raw incident Excel file, searches the description 
    # for the computer name, and saves a clean list of unique computers.
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames..." -ForegroundColor Cyan
        $rows = Import-Excel $IncidentExport
        $output = @()

        foreach ($r in $rows) {
            if (!$r.Number) { continue } # Skip empty rows
            
            # Find the computer name in the ticket description
            $hostname = $null
            if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") { $hostname = $Matches[1].ToUpper() }
            
            # Find the control description to match it up later
            $desc = $null
            if ($r.Description -match "Description[:\s]+(.+)") { $desc = $Matches[1].Trim() }

            # Match the description with our Control Mapping file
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
            # If we found a hostname but no exact control match, just add it anyway
            if ($hostname -and -not $matches) {
                $output += [PSCustomObject]@{ Incident = $r.Number; Hostname = $hostname; Description = $desc; ControlName = $null }
            }
        }
        
        # Remove duplicate computers and save to a new Excel file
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
            Write-Host "PingResults.xlsx created successfully."
        }
    }

    # ================= LOAD DASHBOARD =================
    # What it does: Loads our main tracking spreadsheet into memory so Stages 3, 4, 5, and 6 
    # can read past history and add new data to it.
    if ($choice -in @("3","4","5","6")) {
        # This is the exact order we want our columns to appear in the Excel sheet
        $OrderedColumns = @("Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd", "Ping Status", "TS Result", "Execution Status", "Terminal Output", "Control Status Summary", "TS Summary", "Uptime", "Timestamp", "Remarks")
        
        $master = @()
        if (Test-Path $MasterDashboard) {
            # Specifically target the "Dashboard" sheet in case someone moved the sheets around
            try { $master = Import-Excel $MasterDashboard -WorksheetName "Dashboard" | Select-Object $OrderedColumns } catch { $master=@() }
        } elseif ($choice -in @("5","6")) {
            Write-Host "Master Dashboard not found. Cannot run this option standalone." -ForegroundColor Red; continue
        }
    }

    # ================= STAGE 3: TS EXECUTION =================
    # What it does: Looks at the ping results. If a computer is Online and hasn't 
    # already been fixed, it runs the patching script silently in the background.
    if ($choice -in @("3","4")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
        if (!(Test-Path $PingFile)) { Write-Host "Ping results missing." -ForegroundColor Yellow }
        else {
            # Make a temporary folder for text logs
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            $targets = Import-Excel $PingFile

            foreach ($t in $targets) {
                $Hostname = $t.Hostname; $Incident = $t.Incident; $Ping = $t.PingStatus; $ControlName = $t.ControlName
                
                # Show on screen what we are working on
                if ($Ping -eq "Online") { Write-Host "[Online] Processing $Hostname" -ForegroundColor Green }
                else { Write-Host "[Offline] Processing $Hostname" -ForegroundColor Gray }
                
                $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"

                # Check if we already successfully fixed this computer in an older run
                $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                if ($prevSuccess) {
                    $TSResult="Skipped"; $ExecStatus="Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                    $TerminalOutput="TS previously completed successfully."
                }
                elseif ($Ping -eq "Offline") {
                    $TSResult="Skipped"; $ExecStatus="Execution skipped - system offline"; $TerminalOutput="System offline."
                }
                else {
                    # System is online and needs fixing!
                    try {
                        $stdout="$TempPath\$Hostname.out.txt"; $stderr="$TempPath\$Hostname.err.txt"
                        
                        # Run the fix script hidden in the background so it doesn't clutter the screen
                        $process = Start-Process powershell.exe -WindowStyle Hidden -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" -Wait -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr
                        
                        # Combine regular output and error output into one variable
                        $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                        
                        # Grab ONLY the first line of the output so Excel columns don't stretch too wide
                        $TerminalOutput = ($FullOutput -split '\r?\n' | Where-Object { $_ -match '\S' })[0]
                        if (-not $TerminalOutput) { $TerminalOutput = "Execution finished with no output." }

                        # Check if the script succeeded (ExitCode 0 means success)
                        if ($process.ExitCode -eq 0) { $TSResult="Success"; $ExecStatus="Maintenance completed successfully" } 
                        else { $TSResult="Failed"; $ExecStatus="Maintenance returned error" }
                        
                        # Clean up the temporary text files
                        Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        
                        # Try to find out how long the computer has been turned on
                        try {
                            $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                            $span = (Get-Date) - $os.LastBootUpTime
                            $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                        } catch { $Uptime="Unavailable" }
                    }
                    catch { $TSResult="Failed"; $ExecStatus="Execution error"; $TerminalOutput=$_.Exception.Message }
                }

                # Add this computer's new data to our master list
                $master += [PSCustomObject]@{
                    "Run Cycle" = $RunCycle; "Incident" = $Incident; "Hostname" = $Hostname; "Control Name" = $ControlName
                    "Ctrl Stts Cd" = ""; "Ping Status" = $Ping; "TS Result" = $TSResult; "Execution Status" = $ExecStatus
                    "Terminal Output" = $TerminalOutput; "Control Status Summary" = ""; "TS Summary" = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"
                    "Uptime" = $Uptime; "Timestamp" = Get-Date; "Remarks" = "" # Leave remarks blank so manual notes aren't overwritten
                }
            }
        }
    }

    # ================= STAGE 4: STATUS REFRESH =================
    # What it does: Cross-references our list with the Tableau datasets 
    # to grab updated info like OS Build and Heartbeat status.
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

                # Load the Tableau dataset for this specific control if we haven't already
                if (-not $DatasetCache.ContainsKey($controlName)) {
                    $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
                    if (Test-Path $ctrlFile) {
                        $tempData = Import-Excel $ctrlFile
                        if ($tempData) {
                            # Check if the first row is a junk header, if so, skip to row 2
                            $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                            if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") { $tempData = Import-Excel $ctrlFile -StartRow 2 }
                            
                            # Find which column holds the computer name
                            $hostCol = $null
                            foreach ($p in $tempData[0].PSObject.Properties.Name) { if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") { $hostCol = $p; break } }
                            
                            # Cache the data so it's super fast to search
                            $fastLookup = @{}
                            if ($hostCol) { foreach ($record in $tempData) { $val = [string]$record.$hostCol; if ($val) { $fastLookup[$val.Trim().ToUpper()] = $record } } }
                            $DatasetCache[$controlName] = $fastLookup
                        } else { $DatasetCache[$controlName] = @{} }
                    } else { $DatasetCache[$controlName] = @{} }
                }

                # Look up our computer in the cached Tableau data
                $lookupCache = $DatasetCache[$controlName]
                if ($lookupCache[$masterHost]) {
                    $hostData = $lookupCache[$masterHost]
                    $sumCtrlStt = ""; $sumLstHrt = ""; $sumOsBuild = ""
                    
                    # Grab the specific details we need
                    foreach ($p in $hostData.PSObject.Properties) {
                        $cleanName = $p.Name.Trim()
                        if ($cleanName -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                        if ($cleanName -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                        if ($cleanName -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
                    }
                    
                    # Update our master list with these new details
                    $row."Ctrl Stts Cd" = $sumCtrlStt
                    $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
                }
            }
        }
    }

    # ================= STAGE 5: SAVE DASHBOARD =================
    # What it does: Creates a safety backup of the current Excel file, 
    # then writes all our new updates into the main Dashboard sheet.
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan
        
        # Make a backup copy with a timestamp so we never lose data accidentally
        if (Test-Path $MasterDashboard) {
            Write-Host "Creating backup of Master Dashboard..." -ForegroundColor Gray
            if (!(Test-Path $BackupPath)) { New-Item $BackupPath -ItemType Directory -Force | Out-Null }
            $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
            Copy-Item $MasterDashboard "$BackupPath\Master_Dashboard_Backup_$timestamp.xlsx" -Force
        }

        # Save updates strictly to the 'Dashboard' sheet, formatting the columns perfectly
        $master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow -AutoSize

        # Note: Tableau download sheet creation is disabled until we get the new files from that team.
        # I have added -BoldTopRow -FreezeTopRow -AutoSize here so it's perfectly formatted when you uncomment it later!
        <#
        $ControlNames = $master | Where-Object { $_."Control Name" } | Select-Object -ExpandProperty "Control Name" | Sort-Object -Unique
        $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } | Export-Excel $MasterDashboard -WorksheetName "Download Dataset from tableau" -ClearSheet -BoldTopRow -FreezeTopRow -AutoSize
        #>

        # --- Enforce Sheet Ordering ---
        # What it does: Quietly opens the Excel file in the background and makes sure 
        # Dashboard is always sheet #1, keeping things organized.
        try {
            $pkg = Open-ExcelPackage $MasterDashboard
            if ($pkg.Workbook.Worksheets["Dashboard"]) { $pkg.Workbook.Worksheets.MoveToStart("Dashboard") }
            Close-ExcelPackage $pkg
        } catch { } # Ignore if it fails, don't crash the script

        # Clean up temporary folders if we ran Stage 3
        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        Write-Host "Data Saved Successfully. Remarks column preserved." -ForegroundColor Green
    }

    # ================= STAGE 6: WEEKLY REPORT =================
    # What it does: Counts up the totals from our latest run (Success, Failed, Offline) 
    # and appends a nicely formatted new row to the Weekly Report tracking sheet.
    if ($choice -eq "6") {
        Write-Host "`n[STAGE 6] Generating Simple Weekly Report..." -ForegroundColor Cyan
        
        # Grab only the data from the most recent run cycle
        $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
        $currentData = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }

        # Calculate all our summary totals
        $totalIncidents = @($currentData).Count
        $offlineCount   = @($currentData | Where-Object { $_."Ping Status" -eq "Offline" }).Count
        $successCount   = @($currentData | Where-Object { $_."TS Result" -eq "Success" }).Count
        $failedCount    = @($currentData | Where-Object { $_."TS Result" -eq "Failed" }).Count
        $resolvedAndGreen = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count

        # Create the report object
        $Report = [PSCustomObject]@{
            "Report Generated On"        = Get-Date -Format "yyyy-MM-dd HH:mm"
            "Latest Run Cycle Analyzed"  = $latestRunCycle
            "Total Tickets Processed"    = $totalIncidents
            "Systems Offline (Skipped)"  = $offlineCount
            "Script Executed Successfully"= $successCount
            "Script Executed (Failed)"   = $failedCount
            "FULLY RESOLVED (Success + Green)" = $resolvedAndGreen
        }

        # Append this report to the bottom of the existing sheet. Added matching Bold/Freeze formatting.
        $Report | Export-Excel $MasterDashboard -WorksheetName "WeeklyReport" -Append -BoldTopRow -FreezeTopRow -AutoSize
        
        # --- Enforce Sheet Ordering ---
        # Push the Weekly Report to the very end of the workbook so the order stays perfect.
        try {
            $pkg = Open-ExcelPackage $MasterDashboard
            if ($pkg.Workbook.Worksheets["WeeklyReport"]) { $pkg.Workbook.Worksheets.MoveToEnd("WeeklyReport") }
            Close-ExcelPackage $pkg
        } catch { } 

        Write-Host "Weekly Report updated successfully (History appended)." -ForegroundColor Green
    }

    # Pause so the user can read the screen before the menu loops back around
    Read-Host "`nPress [Enter] to return to the main menu..."
}