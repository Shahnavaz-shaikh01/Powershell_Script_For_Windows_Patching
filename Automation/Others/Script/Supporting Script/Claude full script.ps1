#Requires -Version 5.1
# ==============================================================================
# Script Name  : WindowsPatchAutomation.ps1
# Version      : 2.1.0 (Unified Build — Fully Commented)
# Author       : Infrastructure Automation Team
# Last Updated : 2026
#
# ==============================================================================
# WHAT THIS SCRIPT DOES
# ==============================================================================
#
# This is a menu-driven Windows Patch Automation tool designed to reduce manual
# effort during monthly patching cycles. It handles the full end-to-end process
# from reading a ServiceNow incident export all the way to saving results into a
# tracked Excel dashboard.
#
# Here is the flow from start to finish:
#
#   STEP 1 — EXTRACT HOSTNAMES
#     Reads the incident export (Incident.xlsx) and pulls out the computer name
#     from each ticket's description field using pattern matching. It also maps
#     each incident to the correct CSEC Control Name using the ControlMapping
#     file so the dashboard knows which control category each host belongs to.
#
#   STEP 2 — PING HOSTS
#     Takes the extracted hostname list and pings every machine once to check
#     if it is reachable on the network. Results are saved as Online or Offline
#     so the next stage knows which machines are safe to connect to.
#
#   STEP 3 — TS EXECUTION (PATCHING)
#     For each Online host, this stage launches the UpdateCycle script remotely
#     via PowerShell. The script performs the full patching sequence:
#       - Cleans old GroupPolicy files older than 14 days
#       - Triggers SCCM Software Update Scan and Deployment Evaluation cycles
#       - Stops and disables the Windows Update service
#       - Deletes the SoftwareDistribution folder (with retry logic)
#       - Re-enables and starts the Windows Update service
#       - Reads system uptime
#     IMPORTANT: This stage does NOT trust the exit code alone. It reads the
#     actual terminal output and verifies that key steps completed. A host that
#     connected but did not finish all steps is marked FAILED not SUCCESS.
#     This prevents false positives from appearing on the dashboard.
#
#   STEP 4 — CONTROL STATUS REFRESH
#     After patching, this stage reads the Tableau/SCCM extract files stored in
#     the ControlMappingData folder and looks up each host to retrieve its live
#     Ctrl Stts Cd (GREEN/RED), last heartbeat timestamp, and OS Build number.
#     These values are written back into the dashboard rows so you can see
#     whether the control actually turned GREEN after the patch ran.
#
#   STEP 5 — SAVE MASTER DASHBOARD
#     Backs up the existing Master_Dashboard.xlsx to the Backups folder with a
#     timestamp, then saves the updated data. Columns are auto-sized between
#     12 and 50 characters so the sheet always looks clean without being too wide.
#
#   STEP 6 — WEEKLY REPORT
#     Generates a one-row summary of the latest run cycle showing total tickets,
#     offline count, success/fail/skip counts, and fully resolved (Success + GREEN).
#     Each time you run this it appends a new row so you build a running history.
#
#   STEP 7 — RESTORE LAST BACKUP
#     If something went wrong with the dashboard, this option finds the most
#     recent backup file in the Backups folder and restores it in one click.
#
#   OPTION 8 — PATCH AUTOMATION HELPER TOOL (SUBMENU)
#     A separate utility for pre-patching preparation. It can:
#       - Rename raw Tableau extract files using the CSEC control name found
#         inside the file (so the Control Status Refresh can find them by name)
#       - Extract unique Site Codes and Regions from all extract files
#       - Build a Unified Inventory and calculate the best 4-hour patch window
#         per region based on when heartbeat activity is lowest
#       - Run a standalone Control Status Refresh against the dashboard
#
# ==============================================================================
# PREREQUISITES
# ==============================================================================
#
#   1. PowerShell 5.1 or higher (built into Windows 10/11)
#   2. ImportExcel module — install once by running:
#        Install-Module ImportExcel -Scope CurrentUser
#   3. PathVariables.ps1 must exist in the Input folder next to this script.
#      Open it and update the paths to match your environment before first run.
#   4. The TS script (UpdateCycle_v4.2.ps1) must exist at the path defined in
#      PathVariables.ps1 under $global:TSScript
#   5. WinRM must be enabled on target machines for remote execution to work.
#      You can enable it remotely using: Enable-PSRemoting -Force
#
# ==============================================================================
# HOW TO RUN
# ==============================================================================
#
#   Right-click the script and choose "Run with PowerShell"
#   OR open PowerShell and type:
#     powershell -ExecutionPolicy Bypass -File ".\WindowsPatchAutomation.ps1"
#
#   For a first-time full patching run, the recommended order is:
#     Option 1 (Extract) → Option 2 (Ping) → Option 3 (Full Run)
#   Or just use Option 3 (Full Run) which does everything automatically.
#
# ==============================================================================
# VERSION HISTORY
# ==============================================================================
#
#   v2.1.0 — Menu restructured: Helper Tool moved to Option 8 (last).
#             Control Status Refresh added as Option 6 inside the Helper submenu.
#             Full 2-line inline comments added throughout every step.
#             Comprehensive script description header added.
#
#   v2.0.0 — Merged Helper Tool (v4.0) into main script as a submenu.
#             All paths centralised into PathVariables.ps1.
#             False positive fix: TSResult verified against terminal output text.
#             Run Cycle format changed to YYYYMMDD-HHmm for correct sort order.
#             TS Summary now writes complete data (Hostname, Incident, Status).
#             Remarks column auto-populated based on actual outcome.
#             Weekly Report count bug fixed — now filters the correct run cycle.
#             Menu input validation added with warning and menu reprint.
#             Clear-Host moved to top of loop only (not after every run).
#             3-second end-of-loop delay only fires when real work was done.
#             $matches variable collision fixed — renamed to $mappedControls.
#             Empty catch blocks replaced with Write-Warning for visibility.
#
#   v1.8.3 — Added Option 7 (Restore Backup). Smart AutoFit column sizing.
#             Auto-loop with 3-second delay replacing manual Enter prompt.
# ==============================================================================


# ==============================================================================
# STARTUP — LOAD CONFIG FILE
# ==============================================================================

# Try to locate PathVariables.ps1 relative to where this script lives.
# We check three common locations so it works whether you run from the script
# folder directly, a parent folder, or the hardcoded fallback path.
$ConfigPath = "$PSScriptRoot\Input\PathVariables.ps1"
if     (Test-Path "$PSScriptRoot\Input\PathVariables.ps1")    { $ConfigPath = "$PSScriptRoot\Input\PathVariables.ps1" }
elseif (Test-Path "$PSScriptRoot\..\Input\PathVariables.ps1") { $ConfigPath = "$PSScriptRoot\..\Input\PathVariables.ps1" }
elseif (Test-Path "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\PathVariables.ps1") {
    $ConfigPath = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\PathVariables.ps1"
}

# If the config file is missing entirely, stop here with a clear error message.
# Nothing in this script can run without the paths defined in PathVariables.ps1.
if (!(Test-Path $ConfigPath)) {
    Write-Host "FATAL: PathVariables.ps1 not found at: $ConfigPath" -ForegroundColor Red
    Write-Host "Please ensure PathVariables.ps1 exists in the Input folder before running." -ForegroundColor Yellow
    Read-Host "Press Enter to exit"
    exit 1
}

# Dot-source the config file so all $global: variables become available here.
# Think of this like "pasting" the contents of PathVariables.ps1 into this script.
. $ConfigPath

# ImportExcel is a third-party module that lets us read and write .xlsx files.
# If it is not installed, the script stops immediately with a clear error.
Import-Module ImportExcel -ErrorAction Stop

# RunCycle is a timestamp label stamped on every row written to the dashboard.
# Format is YYYYMMDD-HHmm so rows sort correctly in chronological order.
# TempPath is a temporary folder used to capture stdout/stderr from the TS script.
$RunCycle = Get-Date -Format "yyyyMMdd-HHmm"
$TempPath = "$env:TEMP\PatchAuto_$RunCycle"

# Load the ControlMapping file once at startup and store it in memory.
# This maps control descriptions to control names and is reused in Stage 1.
$global:ControlMap = @()
if (Test-Path $global:ControlMapping) {
    $global:ControlMap = Import-Excel $global:ControlMapping
}


# ==============================================================================
# SHARED HELPER FUNCTIONS
# ==============================================================================
# These are reusable blocks of logic called from multiple places in the script.
# Defining them here at the top keeps the main code clean and readable.
# ==============================================================================

function Write-ErrorLog ($Message) {
    # Appends a timestamped error entry to the ErrorLog.txt file.
    # The log folder is created automatically if it does not yet exist.
    $LogDir = Split-Path $global:ErrorLog -Parent
    if (!(Test-Path $LogDir)) { New-Item $LogDir -ItemType Directory -Force | Out-Null }
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $global:ErrorLog -Value "[$Timestamp] ERROR: $Message"
}

function Get-TimeWindowString ([int]$startHour, [int]$duration, $tzAbbrev) {
    # Converts a start hour and duration into a readable time window string.
    # For example: startHour=2, duration=4 returns "02:00 AM - 06:00 AM".
    $endHour  = ($startHour + $duration) % 24
    $startStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $startHour -Minute 0 -Second 0).ToString("hh:mm tt")
    $endStr   = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $endHour   -Minute 0 -Second 0).ToString("hh:mm tt")
    return "$startStr - $endStr $tzAbbrev"
}

function Test-TSOutputValid ($OutputText) {
    # -----------------------------------------------------------------------
    # FALSE POSITIVE GUARD — reads actual terminal output to confirm success.
    #
    # Problem: The TS script can exit with code 0 even if it failed partway
    # through (e.g. connected but couldn't delete SoftwareDistribution).
    # Trusting the exit code alone causes false positives on the dashboard.
    #
    # Solution: This function checks for specific phrases that only appear in
    # the output when a step genuinely completes. If any key phrase is missing,
    # the host is marked FAILED with a reason explaining exactly what was missing.
    # This way a host that "connected but didn't finish" shows up as Failed,
    # not Success, which is what actually happened.
    # -----------------------------------------------------------------------
    $result = @{ Passed = $false; Reason = "" }

    # Each variable below is TRUE if that confirmation phrase exists in the output.
    # These phrases are written by UpdateCycle_v4.2.ps1 when each step completes.
    $softDistDeleted = $OutputText -match "SoftwareDistribution folder deleted successfully"
    $wuServiceOk     = $OutputText -match "Windows Update service set to"
    $sessionClosed   = $OutputText -match "Remote session closed"
    $connFailed      = $OutputText -match "Failed to connect" -or $OutputText -match "WinRM cannot"
    $onlyAttempted   = ($OutputText -match "Attempting to create remote session") -and -not $sessionClosed

    # Check failures in order of priority — most specific first.
    # Return the first failure reason found so the operator knows exactly what went wrong.
    if ($connFailed) {
        $result.Reason = "Remote session failed - WinRM/connectivity error"
    } elseif ($onlyAttempted) {
        $result.Reason = "Session opened but maintenance steps did not complete"
    } elseif (-not $softDistDeleted) {
        $result.Reason = "SoftwareDistribution folder was NOT deleted"
    } elseif (-not $wuServiceOk) {
        $result.Reason = "Windows Update service was not re-enabled correctly"
    } elseif (-not $sessionClosed) {
        $result.Reason = "Script did not reach a clean completion"
    } else {
        # All key phrases found — this is a genuine success.
        $result.Passed = $true
        $result.Reason = "All key steps verified in output"
    }
    return $result
}

function Get-AutoRemarks ($TSResult, $PingStatus, $CtrlSttsCode) {
    # Automatically fills the Remarks column based on the outcome of the run.
    # This replaces blank Remarks rows with meaningful status text so the
    # dashboard always tells the operator what action is needed next.
    if ($PingStatus -eq "Offline")                                         { return "Pending Follow-up - System Offline" }
    if ($TSResult -eq "Success" -and $CtrlSttsCode -match "(?i)GREEN")    { return "Fully Resolved" }
    if ($TSResult -eq "Success" -and $CtrlSttsCode -notmatch "(?i)GREEN") { return "TS Completed - Awaiting Control Status Update" }
    if ($TSResult -eq "Failed")                                            { return "Escalate - Maintenance Failed" }
    if ($TSResult -eq "Skipped")                                           { return "Skipped - Review Required" }
    return ""
}


# ==============================================================================
# MAIN MENU LOOP
# ==============================================================================
# The script runs inside an infinite while loop so it returns to the menu after
# each operation without needing to be restarted. Type 9 to exit cleanly.
# ==============================================================================
while ($true) {

    # Clear the screen only at the very top of the loop, before the menu prints.
    # This means output from the previous run stays visible until the next menu load.
    Clear-Host

    # Resolve the timezone object for the Helper Tool's display header.
    # If the ID in PathVariables.ps1 is invalid, it falls back to local system time.
    $tzObj    = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ) } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = if ($tzObj.Id -eq "India Standard Time") { "IST" } elseif ($tzObj.Id -eq "Eastern Standard Time") { "EST" } else { $tzObj.Id }

    # Print the main menu. Each option uses -NoNewline so the description can be
    # printed in DarkGray on the same line without making the label harder to read.
    Write-Host "=== Windows Patch Automation Suite (v2.1.0) ===" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "1 - Extract Hostnames             " -NoNewline; Write-Host "(Parse incidents and pull computer names)" -ForegroundColor DarkGray
    Write-Host "2 - Ping Hosts                    " -NoNewline; Write-Host "(Check which systems are currently online)" -ForegroundColor DarkGray
    Write-Host "3 - Full Run                      " -NoNewline; Write-Host "(Recommended: Extract, Ping, TS, Refresh, Save)" -ForegroundColor DarkGray
    Write-Host "4 - TS Execution Only             " -NoNewline; Write-Host "(Run patching script on already-pinged hosts)" -ForegroundColor DarkGray
    Write-Host "5 - Control Status Refresh Only   " -NoNewline; Write-Host "(Re-read control data and update dashboard)" -ForegroundColor DarkGray
    Write-Host "6 - Weekly Report                 " -NoNewline; Write-Host "(Append summary stats to WeeklyReport sheet)" -ForegroundColor DarkGray
    Write-Host "7 - Restore Last Backup           " -NoNewline; Write-Host "(Overwrite dashboard with most recent backup)" -ForegroundColor DarkGray
    Write-Host "8 - Patch Automation Helper Tool  " -NoNewline; Write-Host "(Rename extracts, site analytics, patch window planner)" -ForegroundColor DarkGray
    Write-Host "9 - Exit"
    Write-Host ""

    $choice = Read-Host "Select option"

    # Validate that the input is one of the 9 accepted values.
    # Anything else shows a warning and loops back to reprint the menu cleanly.
    if ($choice -notin @("1","2","3","4","5","6","7","8","9")) {
        Write-Host ""
        Write-Host "  '$choice' is not a valid option. Please enter a number between 1 and 9." -ForegroundColor Yellow
        Start-Sleep -Seconds 2
        continue
    }

    # Option 9 breaks the while loop and ends the script gracefully.
    # We handle this before $RanSomething is set to avoid a pointless 3-second wait.
    if ($choice -eq "9") {
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break
    }

    # $RanSomething controls whether the 3-second end-of-loop pause fires.
    # It is set to $true at the end of any stage that actually does real work.
    # This way the delay only happens when there is output worth reading.
    $RanSomething = $false


    # ==========================================================================
    # STAGE 1 — EXTRACT HOSTNAMES
    # Options: 1 (standalone extract) and 3 (Full Run)
    # ==========================================================================
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames from incident export..." -ForegroundColor Cyan

        # Check the incident file exists before trying to open it.
        # If it is missing we warn the operator and skip this stage rather than crashing.
        if (!(Test-Path $global:IncidentExport)) {
            Write-Host "  Incident file not found: $global:IncidentExport" -ForegroundColor Yellow
            Write-Host "  Please place the ServiceNow export at the path above and try again." -ForegroundColor DarkGray
        } else {

            # Import all rows from the incident Excel file into memory.
            # Each row represents one ticket from the ServiceNow export.
            $rows   = Import-Excel $global:IncidentExport
            $output = @()

            foreach ($r in $rows) {

                # Skip any row that has no ticket number — these are blank or header rows.
                # The Number field is the incident ID (e.g. INC0123456).
                if (!$r.Number) { continue }

                # Use a regex pattern to extract the computer name from the Description field.
                # The pattern looks for "Computer Name:" or "Computer Name " followed by the hostname.
                $hostname = $null
                if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
                    $hostname = $Matches[1].ToUpper()
                }

                # Extract the description text from the ticket using a similar regex.
                # This is used to match against the ControlMapping file in the next step.
                $desc = $null
                if ($r.Description -match "Description[:\s]+(.+)") {
                    $desc = $Matches[1].Trim()
                }

                # Look up the description in the ControlMapping file to find the matching
                # CSEC Control Name. This is renamed $mappedControls (not $matches) to avoid
                # a known PowerShell bug where $matches is an automatic regex variable.
                $mappedControls = $null
                if ($desc -and $global:ControlMap) {
                    $mappedControls = $global:ControlMap | Where-Object { $_."Control Description" -eq $desc }
                }

                # If one or more control mappings were found, create one output row per mapping.
                # This handles cases where a single description maps to multiple controls.
                if ($mappedControls) {
                    foreach ($m in $mappedControls) {
                        $output += [PSCustomObject]@{
                            Incident    = $r.Number
                            Hostname    = $hostname
                            Description = "$($m.'Control Description') ($($m.'Control Name'))"
                            ControlName = $m."Control Name"
                        }
                    }
                } elseif ($hostname) {
                    # No control mapping found — still include the host so it appears in ping/TS.
                    # ControlName is left null and can be filled in manually if needed.
                    $output += [PSCustomObject]@{
                        Incident    = $r.Number
                        Hostname    = $hostname
                        Description = $desc
                        ControlName = $null
                    }
                }
            }

            # Warn the operator if nothing came out — usually means the file format is wrong
            # or the Description field doesn't contain "Computer Name:" in the expected format.
            if (@($output).Count -eq 0) {
                Write-Host "  No hostnames were extracted. Check the incident file format." -ForegroundColor Yellow
            } else {
                # Sort by Hostname and deduplicate so each machine appears only once.
                # Export to Hostnames.xlsx which is the input file for Stage 2 (Ping).
                $output | Sort-Object Hostname -Unique | Export-Excel $global:HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
                Write-Host "  Extracted $(@($output).Count) records. Saved to Hostnames.xlsx" -ForegroundColor Green
                $RanSomething = $true
            }
        }
    }


    # ==========================================================================
    # STAGE 2 — PING HOSTS
    # Options: 2 (standalone ping) and 3 (Full Run)
    # ==========================================================================
    if ($choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Pinging extracted hosts to check connectivity..." -ForegroundColor Cyan

        # Hostnames.xlsx must exist before we can ping — it is created by Stage 1.
        # Guide the operator to run extraction first if it is missing.
        if (!(Test-Path $global:HostnameFile)) {
            Write-Host "  Hostname file not found. Run Extract Hostnames first (Option 1)." -ForegroundColor Yellow
        } else {

            # Load the hostname list from the Excel file produced by Stage 1.
            # Each row has an Incident number, Hostname, and ControlName.
            $hosts       = Import-Excel $global:HostnameFile
            $pingResults = @()

            foreach ($h in $hosts) {

                # Send a single ICMP ping to the hostname.
                # -Quiet returns $true (reachable) or $false (no response) instead of the full object.
                # -ErrorAction SilentlyContinue suppresses noise for DNS failures or unreachable hosts.
                Write-Host -NoNewline "  Pinging $($h.Hostname)... "
                $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue

                if ($alive) {
                    Write-Host "[Online]"  -ForegroundColor Green
                    $PingStatus = "Online"
                } else {
                    Write-Host "[Offline]" -ForegroundColor DarkGray
                    $PingStatus = "Offline"
                }

                # Build the result row — this gets written to PingResults.xlsx.
                # Stage 3 reads this file and only runs the TS script on Online hosts.
                $pingResults += [PSCustomObject]@{
                    Incident    = $h.Incident
                    Hostname    = $h.Hostname
                    ControlName = $h.ControlName
                    PingStatus  = $PingStatus
                }
            }

            # Save ping results to file and show a count summary.
            # Online/Offline counts give the operator a quick picture of environment health.
            $pingResults | Export-Excel $global:PingFile -WorksheetName PingResults -AutoSize -ClearSheet
            $online  = @($pingResults | Where-Object { $_.PingStatus -eq "Online"  }).Count
            $offline = @($pingResults | Where-Object { $_.PingStatus -eq "Offline" }).Count
            Write-Host "  Done. Online: $online  Offline: $offline  Saved to PingResults.xlsx" -ForegroundColor Green
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # LOAD MASTER DASHBOARD INTO MEMORY
    # Needed by Stages 3, 4, 5, 6, and 7 before they can do anything.
    # ==========================================================================
    if ($choice -in @("3","4","5","6")) {

        # Define the exact column order we want in the dashboard.
        # Select-Object $OrderedColumns enforces this order even if the saved file
        # has columns in a different sequence from a previous version of the script.
        $OrderedColumns = @(
            "Run Cycle","Incident","Hostname","Control Name","Ctrl Stts Cd",
            "Ping Status","TS Result","Execution Status","Terminal Output",
            "Control Status Summary","TS Summary","Uptime","Timestamp","Remarks"
        )

        $master = @()
        if (Test-Path $global:MasterDashboard) {
            try {
                # Load existing dashboard rows into the $master array.
                # All new rows from this run will be appended to this array before saving.
                $master = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard" | Select-Object $OrderedColumns

                # Ensure the new columns (Ctrl Stts Cd, Control Status Summary) exist on every row.
                # Older dashboard rows may be missing these if they were created before v2.0.
                foreach ($mRow in $master) {
                    foreach ($col in @("Ctrl Stts Cd","Control Status Summary","Remarks")) {
                        if ($null -eq $mRow.PSObject.Properties[$col]) {
                            $mRow | Add-Member -MemberType NoteProperty -Name $col -Value ""
                        }
                    }
                }
            } catch {
                Write-Warning "Could not load Master Dashboard. Starting with empty data. Error: $_"
                $master = @()
            }
        } elseif ($choice -in @("5","6")) {
            # Refresh and Report options cannot run without existing dashboard data.
            # There is nothing to refresh or report on if the file does not exist yet.
            Write-Host "  Master Dashboard not found. Run a Full Run (Option 3) first." -ForegroundColor Red
            continue
        }
    }


    # ==========================================================================
    # STAGE 3 — TS EXECUTION (PATCHING)
    # Options: 3 (Full Run) and 4 (TS Execution Only)
    # ==========================================================================
    if ($choice -in @("3","4")) {
        Write-Host "`n[STAGE 3] Starting TS (patching) execution on online hosts..." -ForegroundColor Cyan

        # PingResults.xlsx must exist — it is the input that tells us who is Online.
        # Without it we have no target list and cannot proceed safely.
        if (!(Test-Path $global:PingFile)) {
            Write-Host "  Ping results not found. Run Ping Hosts first (Option 2)." -ForegroundColor Yellow
        } else {

            # Create a temporary folder to capture stdout and stderr from each remote run.
            # Each host gets its own .out.txt and .err.txt files so outputs don't mix.
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            $targets = Import-Excel $global:PingFile

            foreach ($t in $targets) {

                # Extract fields from the ping results row for use throughout this loop iteration.
                # These are used in logging, dashboard rows, and the TS script call.
                $Hostname    = $t.Hostname
                $Incident    = $t.Incident
                $Ping        = $t.PingStatus
                $ControlName = $t.ControlName

                if ($Ping -eq "Online") { Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green }
                else                    { Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray }

                # Initialise result variables before any branching logic.
                # This ensures every code path produces a complete dashboard row.
                $TSResult       = ""
                $ExecStatus     = ""
                $TerminalOutput = ""
                $Uptime         = "Unavailable"

                # Check if this hostname already has a successful run in the current dashboard data.
                # If it does, we skip it to avoid running the patch script twice on the same machine.
                $prevSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                if ($prevSuccess) {
                    # This host was already patched successfully in a previous run cycle.
                    # Record the cycle it was completed in so the operator can trace it back.
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                    $TerminalOutput = "TS previously completed successfully."
                }
                elseif ($Ping -eq "Offline") {
                    # Host did not respond to ping — remote execution would fail immediately.
                    # Mark as Skipped so the operator knows to follow up when the machine is back.
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Execution skipped - system offline"
                    $TerminalOutput = "System offline."
                }
                else {
                    # Host is Online and has not been patched before — proceed with execution.
                    try {

                        # Define temp file paths for this host's stdout and stderr output.
                        # Using separate files per host prevents any mixing of output between machines.
                        $stdout = "$TempPath\$Hostname.out.txt"
                        $stderr = "$TempPath\$Hostname.err.txt"

                        # Launch the TS (patching) script in a hidden PowerShell window.
                        # -Wait means we pause here until it finishes before moving to the next host.
                        # -PassThru returns the process object so we can check the exit code.
                        # Arguments are passed as an array to safely handle paths with spaces.
                        $process = Start-Process powershell.exe -WindowStyle Hidden `
                            -ArgumentList @("-ExecutionPolicy", "Bypass", "-File", $global:TSScript, $Hostname) `
                            -Wait -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                        # Read stdout and stderr into a single string for analysis.
                        # We combine both streams because some errors are written to stderr.
                        $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                        if (!$FullOutput) { $FullOutput = "" }

                        # -------------------------------------------------------
                        # FALSE POSITIVE GUARD
                        # Do NOT trust the exit code alone to decide success/fail.
                        # The TS script can exit with code 0 even if it connected
                        # but failed to delete SoftwareDistribution or re-enable WU.
                        # We pass the full output to Test-TSOutputValid which checks
                        # for specific confirmation phrases from each step.
                        # Only if ALL key phrases are present is it marked Success.
                        # -------------------------------------------------------
                        $verification = Test-TSOutputValid $FullOutput

                        if ($verification.Passed) {
                            $TSResult   = "Success"
                            $ExecStatus = "Maintenance completed successfully"
                        } else {
                            # Real failure — show the specific reason on screen and in the dashboard.
                            # This replaces a false "Success" with an accurate failure reason.
                            $TSResult   = "Failed"
                            $ExecStatus = $verification.Reason
                            Write-Host "    [!] $Hostname marked Failed: $($verification.Reason)" -ForegroundColor Yellow
                        }

                        # Capture just the first meaningful (non-blank) line for the Terminal Output column.
                        # This gives a quick at-a-glance clue about what happened without filling the cell with walls of text.
                        $TerminalOutput = ($FullOutput -split '\r?\n' | Where-Object { $_ -match '\S' })[0]
                        if (-not $TerminalOutput) { $TerminalOutput = "Execution finished with no output." }

                        # Clean up the temp files for this host now that we have read them.
                        # This keeps the temp folder tidy — the whole folder is deleted after the loop anyway.
                        Remove-Item $stdout, $stderr -ErrorAction SilentlyContinue

                        # Query the remote machine's last boot time to calculate uptime.
                        # This uses CIM (WMI replacement) which requires WinRM to be available.
                        try {
                            $os     = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                            $span   = (Get-Date) - $os.LastBootUpTime
                            $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days, $span.Hours, $span.Minutes
                        } catch {
                            # Uptime query failing is non-fatal — the patch may still have worked.
                            # Log Unavailable rather than crashing the whole run over one metric.
                            $Uptime = "Unavailable"
                        }
                    }
                    catch {
                        # Outer catch — something unexpected happened launching the process itself.
                        # Capture the exception message so the operator can diagnose it.
                        $TSResult       = "Failed"
                        $ExecStatus     = "Execution error"
                        $TerminalOutput = $_.Exception.Message
                    }
                }

                # Build the TS Summary — a multi-line text block stored in the dashboard.
                # It gives the operator a full picture of what happened for this host in one cell.
                $TSSummary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`nPing: $Ping`nResult: $TSResult`n$ExecStatus"

                # Auto-generate the Remarks value based on what happened.
                # Ctrl Stts Cd is blank here — it gets filled in by Stage 4 (Control Status Refresh).
                $AutoRemarks = Get-AutoRemarks -TSResult $TSResult -PingStatus $Ping -CtrlSttsCode ""

                # Append a new row to the $master array for this host.
                # All rows (Online, Offline, Skipped) are recorded so nothing is lost.
                $master += [PSCustomObject]@{
                    "Run Cycle"              = $RunCycle
                    "Incident"               = $Incident
                    "Hostname"               = $Hostname
                    "Control Name"           = $ControlName
                    "Ctrl Stts Cd"           = ""
                    "Ping Status"            = $Ping
                    "TS Result"              = $TSResult
                    "Execution Status"       = $ExecStatus
                    "Terminal Output"        = $TerminalOutput
                    "Control Status Summary" = ""
                    "TS Summary"             = $TSSummary
                    "Uptime"                 = $Uptime
                    "Timestamp"              = Get-Date
                    "Remarks"                = $AutoRemarks
                }
            }
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 4 — CONTROL STATUS REFRESH
    # Options: 3 (Full Run) and 5 (Refresh Only)
    # ==========================================================================
    if ($choice -in @("3","5")) {
        Write-Host "`n[STAGE 4] Running Control Status Refresh..." -ForegroundColor Cyan

        # For standalone refresh (Option 5), find the most recent run cycle in the data.
        # For Full Run (Option 3), use the current run cycle we just created above.
        # Sorting descending on Run Cycle works correctly because format is YYYYMMDD-HHmm.
        $RefreshCycle = if ($choice -eq "5") {
            $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
        } else { $RunCycle }

        if (-not $RefreshCycle) {
            Write-Host "  No run cycle found to refresh. Run a Full Run first." -ForegroundColor Yellow
        } else {

            # $DatasetCache holds already-loaded control data files in memory as hashtables.
            # This means each .xlsx is only read once even if many rows share the same control.
            # Without this, a 20,000-row control file would be re-read for every single dashboard row.
            $DatasetCache = @{}

            # Only refresh rows that belong to the target run cycle.
            # Touching older rows would overwrite historical data with today's control values.
            $currentRows = $master | Where-Object { $_."Run Cycle" -eq $RefreshCycle }

            foreach ($row in $currentRows) {

                # Normalise the hostname to uppercase with no extra spaces.
                # The lookup dictionary keys are also uppercase so the match is case-insensitive.
                $masterHost = [string]$row.Hostname
                if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
                $masterHost  = $masterHost.Trim().ToUpper()
                $controlName = $row."Control Name"

                # Skip rows with no Control Name — we would not know which file to open.
                # These rows will remain with empty Ctrl Stts Cd on the dashboard.
                if (-not $controlName) { continue }

                # Load the control data file into cache if this is the first time we've seen it.
                # The file is named after the control (e.g. CSEC.EP.1.xlsx) and lives in ControlMappingData.
                if (-not $DatasetCache.ContainsKey($controlName)) {
                    $ctrlFile = Join-Path $global:ControlDataPath "$controlName.xlsx"

                    if (Test-Path $ctrlFile) {
                        try {
                            $tempData = Import-Excel $ctrlFile

                            if ($tempData) {
                                # Some extract files have a title row before the real headers.
                                # If the first row does not contain expected column names, skip to row 2.
                                $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                                if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                                    $tempData = Import-Excel $ctrlFile -StartRow 2
                                }

                                # Find the column that holds the computer/hostname.
                                # We check for several common names because different extracts use different headers.
                                $hostCol = $null
                                foreach ($p in $tempData[0].PSObject.Properties.Name) {
                                    if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") { $hostCol = $p; break }
                                }

                                # Build a hashtable keyed by uppercase hostname for O(1) instant lookups.
                                # Without this, matching 82 dashboard rows against a 20,000-row file
                                # would require 1.6 million comparisons. With it, each lookup is instant.
                                $fastLookup = @{}
                                if ($hostCol) {
                                    foreach ($record in $tempData) {
                                        $val = [string]$record.$hostCol
                                        if ($val) { $fastLookup[$val.Trim().ToUpper()] = $record }
                                    }
                                }
                                $DatasetCache[$controlName] = $fastLookup
                            } else {
                                $DatasetCache[$controlName] = @{}
                            }
                        } catch {
                            # File exists but could not be read — log a warning and use empty cache.
                            # This prevents one bad file from stopping the refresh for all other controls.
                            Write-Warning "Could not load control data for $controlName. Error: $_"
                            $DatasetCache[$controlName] = @{}
                        }
                    } else {
                        # Control file does not exist — not necessarily an error, just missing data.
                        # Dashboard rows for this control will keep blank Ctrl Stts Cd values.
                        $DatasetCache[$controlName] = @{}
                    }
                }

                # Perform the O(1) lookup for this host against the cached hashtable.
                # If the host is found, extract the three key fields and write them back to the row.
                $lookupCache = $DatasetCache[$controlName]
                if ($lookupCache[$masterHost]) {
                    $hostData   = $lookupCache[$masterHost]
                    $sumCtrlStt = ""; $sumLstHrt = ""; $sumOsBuild = ""

                    # Use .Trim() on column names because some exports have trailing spaces in headers.
                    # Without this, "Ctrl Stts Cd " (with a space) would not match "Ctrl Stts Cd".
                    foreach ($p in $hostData.PSObject.Properties) {
                        $cleanName = $p.Name.Trim()
                        if ($cleanName -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                        if ($cleanName -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                        if ($cleanName -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
                    }

                    # Write the control status values directly back into the existing dashboard row object.
                    # Because $row is a reference to the object inside $master, this updates $master in place.
                    $row."Ctrl Stts Cd"          = $sumCtrlStt
                    $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"

                    # Now that we have the real Ctrl Stts Cd, update the Remarks column too.
                    # A host that was Success + now GREEN gets "Fully Resolved" instead of the interim remark.
                    $row."Remarks" = Get-AutoRemarks -TSResult $row."TS Result" -PingStatus $row."Ping Status" -CtrlSttsCode $sumCtrlStt
                }
            }
            Write-Host "  Control Status Refresh complete for run cycle: $RefreshCycle" -ForegroundColor Green
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 5 — SAVE MASTER DASHBOARD
    # Options: 3 (Full Run), 4 (TS Only), 5 (Refresh Only)
    # ==========================================================================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan

        # Before overwriting the file, create a timestamped backup copy.
        # If something goes wrong with the save, the operator can restore using Option 7.
        if (Test-Path $global:MasterDashboard) {
            Write-Host "  Creating backup of current dashboard..." -ForegroundColor DarkGray
            if (!(Test-Path $global:BackupPath)) { New-Item $global:BackupPath -ItemType Directory -Force | Out-Null }
            $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
            Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$timestamp.xlsx" -Force
        }

        # Write the full $master array to the Dashboard worksheet, clearing any old data first.
        # BoldTopRow and FreezeTopRow are cosmetic but make the file easier to read and scroll.
        $master | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -ClearSheet -BoldTopRow -FreezeTopRow

        # Apply smart column sizing using AutoFitColumns with min/max bounds.
        # Min 12 stops very short columns from being too narrow to read.
        # Max 50 stops long columns like Terminal Output from stretching across the screen.
        try {
            $pkg = Open-ExcelPackage $global:MasterDashboard
            $ws  = $pkg.Workbook.Worksheets["Dashboard"]
            if ($ws) {
                $ws.Cells.AutoFitColumns(12, 50)
                # Move Dashboard to the first tab so it is always the first sheet the user sees.
                $pkg.Workbook.Worksheets.MoveToStart("Dashboard")
            }
            Close-ExcelPackage $pkg
        } catch {
            Write-Warning "Dashboard saved but column formatting could not be applied. Error: $_"
        }

        # Clean up the temporary folder used for stdout/stderr capture during TS execution.
        # Only remove it for Full Run and TS Only — Refresh Only never created it.
        if ($choice -in @("3","4")) { Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue }
        Write-Host "  Master Dashboard saved successfully." -ForegroundColor Green
        $RanSomething = $true
    }


    # ==========================================================================
    # STAGE 6 — WEEKLY REPORT
    # Option: 6
    # ==========================================================================
    if ($choice -eq "6") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan

        # Find the most recent run cycle by sorting descending on the Run Cycle string.
        # This works correctly because the format YYYYMMDD-HHmm sorts chronologically as text.
        $latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
        $currentData    = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }

        if (-not $latestRunCycle -or @($currentData).Count -eq 0) {
            Write-Host "  No data found for the latest run cycle. Nothing to report." -ForegroundColor Yellow
        } else {

            # Count each category of outcome from the current run cycle's data.
            # wrapping in @() forces single results to be treated as arrays so .Count works correctly.
            $totalIncidents   = @($currentData).Count
            $offlineCount     = @($currentData | Where-Object { $_."Ping Status" -eq "Offline"  }).Count
            $successCount     = @($currentData | Where-Object { $_."TS Result"   -eq "Success"  }).Count
            $failedCount      = @($currentData | Where-Object { $_."TS Result"   -eq "Failed"   }).Count
            $skippedCount     = @($currentData | Where-Object { $_."TS Result"   -eq "Skipped"  }).Count
            $resolvedAndGreen = @($currentData | Where-Object { $_."TS Result" -eq "Success" -and $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count

            # Build a single summary object for this run cycle.
            # Each field becomes a column in the WeeklyReport sheet.
            $Report = [PSCustomObject]@{
                "Report Generated On"              = Get-Date -Format "yyyy-MM-dd HH:mm"
                "Latest Run Cycle Analyzed"        = $latestRunCycle
                "Total Tickets Processed"          = $totalIncidents
                "Systems Offline (Skipped)"        = $offlineCount
                "Script Executed Successfully"     = $successCount
                "Script Executed (Failed)"         = $failedCount
                "Script Skipped"                   = $skippedCount
                "FULLY RESOLVED (Success + Green)" = $resolvedAndGreen
            }

            # Use -Append so each run adds a new row rather than replacing the previous one.
            # This builds a running history of every weekly report — do not use -ClearSheet here.
            $Report | Export-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -Append -BoldTopRow -FreezeTopRow

            # Apply formatting and move WeeklyReport to the last tab position.
            # Wider min (15) here because the column headers are longer than on the Dashboard sheet.
            try {
                $pkg = Open-ExcelPackage $global:MasterDashboard
                $ws  = $pkg.Workbook.Worksheets["WeeklyReport"]
                if ($ws) {
                    $ws.Cells.AutoFitColumns(15, 45)
                    $pkg.Workbook.Worksheets.MoveToEnd("WeeklyReport")
                }
                Close-ExcelPackage $pkg
            } catch {
                Write-Warning "Weekly Report saved but formatting could not be applied. Error: $_"
            }

            Write-Host "  Weekly Report updated. Run: $latestRunCycle | Resolved: $resolvedAndGreen / $totalIncidents" -ForegroundColor Green
            $RanSomething = $true
        }
    }


    # ==========================================================================
    # STAGE 7 — RESTORE LAST BACKUP
    # Option: 7
    # ==========================================================================
    if ($choice -eq "7") {
        Write-Host "`n[STAGE 7] Restoring last backup of Master Dashboard..." -ForegroundColor Cyan

        # Check the Backups folder exists — it is only created the first time Stage 5 runs.
        # If it does not exist yet, there is nothing to restore from.
        if (!(Test-Path $global:BackupPath)) {
            Write-Host "  Backup folder does not exist: $global:BackupPath" -ForegroundColor Yellow
            Write-Host "  Run a Full Run (Option 3) first to create your first backup." -ForegroundColor DarkGray
        } else {

            # Find the most recently modified .xlsx file in the Backups folder.
            # Sort by LastWriteTime descending and take the first result = newest file.
            $lastBackup = Get-ChildItem -Path $global:BackupPath -Filter "*.xlsx" |
                          Sort-Object LastWriteTime -Descending |
                          Select-Object -First 1

            if ($lastBackup) {
                # Copy the backup file over the current Master Dashboard, replacing it completely.
                # -Force overwrites the destination without prompting even if it already exists.
                Copy-Item $lastBackup.FullName -Destination $global:MasterDashboard -Force
                Write-Host "  Successfully restored: $($lastBackup.Name)" -ForegroundColor Green
                $RanSomething = $true
            } else {
                Write-Host "  No .xlsx backup files found in: $global:BackupPath" -ForegroundColor Yellow
            }
        }
    }


    # ==========================================================================
    # OPTION 8 — PATCH AUTOMATION HELPER TOOL (SUBMENU)
    # ==========================================================================
    # This submenu contains pre-patching preparation utilities that are run
    # before the main patch cycle begins. It is placed last on the main menu
    # because it is used less frequently than the core patching options.
    # ==========================================================================
    if ($choice -eq "8") {
        while ($true) {

            # Clear and reprint the submenu on every loop iteration.
            # The timezone display tells the operator which conversion is active for heartbeat data.
            Clear-Host
            Write-Host "=== Patch Automation Helper Tool ===" -ForegroundColor Cyan
            Write-Host "Current Target Time Zone: $($tzObj.DisplayName) ($tzAbbrev)`n" -ForegroundColor DarkCyan

            Write-Host "1 - Configure Time Zones          " -NoNewline; Write-Host "(Set source and target time zones for heartbeat conversion)" -ForegroundColor DarkGray
            Write-Host "2 - Auto-Rename Extracts          " -NoNewline; Write-Host "(Scan files for CSEC control names and rename safely)" -ForegroundColor DarkGray
            Write-Host "3 - Extract Site Code and Region  " -NoNewline; Write-Host "(Pull unique site codes and regions from extract files)" -ForegroundColor DarkGray
            Write-Host "4 - Generate Full Analytics       " -NoNewline; Write-Host "(Unified inventory + optimal 4-hour patch window)" -ForegroundColor DarkGray
            Write-Host "5 - Run End-to-End Pipeline       " -NoNewline; Write-Host "(Rename, site extract, and analytics in one go)" -ForegroundColor DarkGray
            Write-Host "6 - Control Status Refresh        " -NoNewline; Write-Host "(Smart refresh of Ctrl Stts Cd and heartbeat data from control files)" -ForegroundColor DarkGray
            Write-Host "7 - Back to Main Menu"
            Write-Host ""

            $subChoice = Read-Host "Select option"

            # Validate the submenu input the same way as the main menu.
            # Invalid input warns the operator and reprints the submenu.
            if ($subChoice -notin @("1","2","3","4","5","6","7")) {
                Write-Host ""
                Write-Host "  '$subChoice' is not valid. Please enter a number between 1 and 7." -ForegroundColor Yellow
                Start-Sleep -Seconds 2
                continue
            }

            # Option 7 breaks the inner while loop and returns to the main menu.
            # The outer while ($true) loop will then reprint the main menu.
            if ($subChoice -eq "7") { break }

            $RanSomething = $false


            # ------------------------------------------------------------------
            # HELPER SUB-OPTION 1 — CONFIGURE TIME ZONE
            # ------------------------------------------------------------------
            if ($subChoice -eq "1") {
                Write-Host "`n[HELPER] Changing target time zone for heartbeat conversion..." -ForegroundColor Cyan
                Write-Host "  Common IDs: 'India Standard Time', 'Eastern Standard Time', 'UTC', 'Singapore Standard Time'" -ForegroundColor DarkGray

                # Read the new time zone ID from the operator.
                # Pressing Enter without typing cancels the operation and changes nothing.
                $newTZ = Read-Host "Enter exact Time Zone ID (or press Enter to cancel)"

                if (![string]::IsNullOrWhiteSpace($newTZ)) {
                    try {
                        # Validate the ID by asking .NET to resolve it.
                        # If it is invalid, FindSystemTimeZoneById throws an exception.
                        $check = [System.TimeZoneInfo]::FindSystemTimeZoneById($newTZ)
                        $global:TargetTZ = $check.Id
                        Write-Host "  Time zone updated to: $($check.Id)" -ForegroundColor Green
                        $RanSomething = $true
                    } catch {
                        # Invalid ID — explain that nothing was changed so the operator knows to try again.
                        Write-Host "  Invalid Time Zone ID. No changes made. Check the spelling and try again." -ForegroundColor Red
                    }
                }
            }


            # ------------------------------------------------------------------
            # HELPER SUB-OPTION 2 — AUTO-RENAME EXTRACTS (also runs in Option 5)
            # ------------------------------------------------------------------
            if ($subChoice -in @("2","5")) {
                Write-Host "`n[HELPER] Scanning extract files for CSEC control names and renaming..." -ForegroundColor Cyan

                # Ensure both the Backup and Input folders exist before we start.
                # New-Item -Force is safe to call even if they already exist.
                if (!(Test-Path $global:BackupPath))  { New-Item $global:BackupPath  -ItemType Directory -Force | Out-Null }
                if (!(Test-Path $global:InputFolder)) { New-Item $global:InputFolder -ItemType Directory -Force | Out-Null }

                # Get all .xlsx files from the input folder, excluding temp files (starting with ~)
                # and the SiteCode&Region.xlsx output file which we never want to rename.
                $files      = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" |
                              Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
                $totalFiles = $files.Count
                $counter    = 1

                foreach ($file in $files) {
                    Write-Progress -Activity "Renaming Files" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)

                    try {
                        # Read only the first 20 rows and 15 columns of each file to find the CSEC name.
                        # This is much faster than loading the full file which can have thousands of rows.
                        $peekData         = Import-Excel $file.FullName -EndRow 20 -EndColumn 15 -NoHeader -ErrorAction Stop
                        $foundControlName = $null

                        # Scan every cell in the peeked range looking for a CSEC pattern.
                        # The pattern matches values like CSEC.EP.1 or CSEC.EP.1A or CSEC-EP-10.
                        foreach ($row in $peekData) {
                            foreach ($prop in $row.PSObject.Properties) {
                                $val = [string]$prop.Value
                                if ($val.Trim() -match "(?i)^CSEC[\.\-][A-Z0-9\.\-]+$") {
                                    # Strip characters that are invalid in Windows file names.
                                    # This prevents Rename-Item from failing on unusual control names.
                                    $foundControlName = $val.Trim() -replace '[\\\/\:\*\?\"<>\|]', ''
                                    break
                                }
                            }
                            if ($foundControlName) { break }
                        }

                        if ($foundControlName) {
                            $newFilePath = Join-Path $global:InputFolder "$foundControlName.xlsx"

                            # Only rename if the file does not already have the correct name
                            # and a file with the target name does not already exist.
                            if ($file.FullName -ne $newFilePath -and !(Test-Path $newFilePath)) {
                                # Back up the original file before renaming — safety first.
                                # The backup keeps the original name so it can be identified later.
                                Copy-Item $file.FullName -Destination "$global:BackupPath\$($file.Name)" -Force
                                Rename-Item -Path $file.FullName -NewName "$foundControlName.xlsx" -Force
                                Write-Host "  [+] Renamed: $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green
                            }
                        }
                    } catch {
                        # Log the error and continue with the next file rather than stopping everything.
                        # A single unreadable file should not block renaming of all other files.
                        Write-ErrorLog "Rename failed for $($file.Name). Error: $($_.Exception.Message)"
                        Write-Host "  [!] Could not process $($file.Name). See ErrorLog.txt for details." -ForegroundColor Red
                    }
                    $counter++
                }

                Write-Progress -Activity "Renaming Files" -Completed
                Write-Host "  Rename stage complete." -ForegroundColor Green
                $RanSomething = $true
            }


            # ------------------------------------------------------------------
            # HELPER SUB-OPTIONS 3, 4, 5 — INVENTORY, SITE CODES & ANALYTICS
            # ------------------------------------------------------------------
            if ($subChoice -in @("3","4","5")) {
                Write-Host "`n[HELPER] Building Unified Inventory and Patch Analytics..." -ForegroundColor Cyan

                # Initialise all collections used to accumulate data across all extract files.
                # HashSet prevents duplicate site codes and host records from being added twice.
                $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
                $allUniqueSiteCodes  = New-Object System.Collections.Generic.HashSet[string]
                $siteCodeRegionMap   = @{}
                $inventoryData       = @()
                $regionStats         = @{}

                # Resolve the source and target timezone objects for heartbeat conversion.
                # If either ID is invalid, fall back to UTC or local time respectively.
                $tzSourceObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:SourceTZ) } catch { [System.TimeZoneInfo]::Utc }
                $tzTargetObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ) } catch { [System.TimeZoneInfo]::Local }

                # Get all extract files, again excluding temp files and the output file.
                # These should already be renamed to their CSEC control names by Sub-Option 2.
                $files      = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" |
                              Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
                $totalFiles = $files.Count
                $counter    = 1

                foreach ($file in $files) {
                    Write-Progress -Activity "Extracting Data" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)

                    try {
                        # Dynamic Header Hunt: some extract files have a title row above the real headers.
                        # We scan the first 15 rows without using headers to find which row has "Site Code"
                        # or "Computer Name" — that row becomes the true header for the import.
                        $headerRow = 0
                        $huntData  = Import-Excel $file.FullName -EndRow 15 -NoHeader -ErrorAction SilentlyContinue
                        $rIdx      = 1

                        if ($huntData) {
                            foreach ($row in $huntData) {
                                $rowStr = ($row.PSObject.Properties.Value -join " ")
                                if ($rowStr -match "(?i)Site\s*Code" -or $rowStr -match "(?i)(Computer|Host)\s*Name") {
                                    $headerRow = $rIdx
                                    break
                                }
                                $rIdx++
                            }
                        }

                        if ($headerRow -gt 0) {
                            $DatasetName = $file.BaseName
                            $data = Import-Excel $file.FullName -StartRow $headerRow -ErrorAction Stop

                            foreach ($row in $data) {
                                $sc = ""; $reg = ""; $compName = ""; $hrtBtStr = ""; $heartbeatHour = -1

                                # Extract each field by matching column names with flexible regex.
                                # This handles variations like "Site Code", "SiteCode", "Site  Code" etc.
                                foreach ($prop in $row.PSObject.Properties) {
                                    $colName = $prop.Name.Trim()
                                    $val     = [string]$prop.Value

                                    if ($colName -match "(?i)Site\s*Code")                     { $sc       = $val }
                                    if ($colName -match "(?i)Region")                          { $reg      = $val }
                                    if ($colName -match "(?i)(Computer|Host)\s*Name")          { $compName = $val }
                                    if ($colName -match "(?i)Lst\s*Hrt\s*Bt|Last\s*Heartbeat") {

                                        # The heartbeat field can arrive as a DateTime, an OA date number, or a string.
                                        # We handle all three formats to ensure reliable conversion regardless of how
                                        # the Tableau export was generated or formatted.
                                        $rawDate    = $prop.Value
                                        $parsedDate = $null

                                        if     ($rawDate -is [datetime]) { $parsedDate = $rawDate }
                                        elseif ($rawDate -is [double])   { $parsedDate = [datetime]::FromOADate($rawDate) }
                                        else   { try { $parsedDate = [datetime]$val } catch { } }

                                        if ($parsedDate -and $parsedDate.Year -gt 1900) {
                                            # Convert the heartbeat time from the source timezone (usually UTC)
                                            # to the target timezone (usually IST) for local readability.
                                            $unspecifiedDate = [DateTime]::SpecifyKind($parsedDate, [DateTimeKind]::Unspecified)
                                            $convertedDate   = [System.TimeZoneInfo]::ConvertTime($unspecifiedDate, $tzSourceObj, $tzTargetObj)
                                            $hrtBtStr        = $convertedDate.ToString("M/d/yyyy h:mm:ss tt")
                                            $heartbeatHour   = $convertedDate.Hour
                                        } else {
                                            $hrtBtStr = $val
                                        }
                                    }
                                }

                                # Collect unique site codes and map them to their regions.
                                # The map is used later to fill in Region on rows where it was missing.
                                if (![string]::IsNullOrWhiteSpace($sc)) {
                                    $cleanSc = $sc.Trim().ToUpper()
                                    [void]$allUniqueSiteCodes.Add($cleanSc)
                                    if (![string]::IsNullOrWhiteSpace($reg)) { $siteCodeRegionMap[$cleanSc] = $reg.Trim() }
                                }

                                # Build the unique key to prevent duplicate host entries.
                                # The key includes the dataset name so the same hostname in two controls
                                # is treated as two separate records, not duplicates.
                                if (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc)) {
                                    $safeSc    = if ([string]::IsNullOrWhiteSpace($sc))       { "UNKNOWN" } else { $sc.Trim().ToUpper() }
                                    $safeComp  = if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST" } else { $compName.Trim() }
                                    $uniqueKey = "$DatasetName|$safeSc|$safeComp"

                                    if (-not $existingHostRecords.Contains($uniqueKey)) {
                                        [void]$existingHostRecords.Add($uniqueKey)
                                        $finalReg = if ($siteCodeRegionMap.ContainsKey($safeSc)) { $siteCodeRegionMap[$safeSc] } else { $reg }

                                        # Add the host record to the inventory list.
                                        # The timestamp column header includes the timezone abbreviation for clarity.
                                        $inventoryData += [PSCustomObject]@{
                                            "Dataset Name"              = $DatasetName
                                            "Site Code"                 = $safeSc
                                            "Computer Name"             = $safeComp
                                            "Lst Hrt Bt Dt ($tzAbbrev)" = $hrtBtStr
                                            "Region"                    = $finalReg
                                        }

                                        # Record the heartbeat hour for patch window calculation.
                                        # We accumulate how many hosts were active in each hour of the day per region.
                                        if ($heartbeatHour -ge 0 -and $heartbeatHour -le 23) {
                                            $evalReg = if ([string]::IsNullOrWhiteSpace($finalReg)) { "UNKNOWN" } else { $finalReg }
                                            if (-not $regionStats.ContainsKey($evalReg)) {
                                                $regionStats[$evalReg] = @{ Total = 0; Hours = [int[]]::new(24) }
                                            }
                                            $regionStats[$evalReg].Total++
                                            $regionStats[$evalReg].Hours[$heartbeatHour]++
                                        }
                                    }
                                }
                            }
                        }
                    } catch {
                        # Log the error for this file and continue — one bad file should not stop everything.
                        Write-ErrorLog "Failed to extract data from $($file.Name). Error: $($_.Exception.Message)"
                        Write-Host "  [!] Error parsing $($file.Name). See ErrorLog.txt for details." -ForegroundColor Red
                    }
                    $counter++
                }
                Write-Progress -Activity "Extracting Data" -Completed

                Write-Host "`n[HELPER] Saving output files..." -ForegroundColor Cyan

                # Build the Site Code and Region sheet data from the collected unique site codes.
                # Sorted alphabetically so it is easy to scan in Excel.
                $sheet1Data = @()
                foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
                    $sheet1Data += [PSCustomObject]@{
                        "Site Code" = $sc
                        "Region"    = if ($siteCodeRegionMap.ContainsKey($sc)) { $siteCodeRegionMap[$sc] } else { "" }
                    }
                }

                # Calculate the optimal patch window for each region.
                # We slide a 4-hour window across all 24 hours and find the one where fewest
                # hosts were active (lowest heartbeat count = lowest activity = safest patch time).
                # We also find the 8-hour peak window to show when NOT to patch.
                $analyticsData = @()
                foreach ($regKey in $regionStats.Keys) {
                    $stats  = $regionStats[$regKey]
                    $minSum = [int]::MaxValue; $bestPatchStart = 0
                    $maxSum = -1;              $peakStart      = 0

                    for ($i = 0; $i -lt 24; $i++) {
                        # Sum the 4-hour window starting at hour $i, wrapping midnight with modulo.
                        $sum4 = 0
                        for ($j = 0; $j -lt 4; $j++) { $sum4 += $stats.Hours[($i + $j) % 24] }
                        if ($sum4 -lt $minSum) { $minSum = $sum4; $bestPatchStart = $i }

                        # Sum the 8-hour window starting at hour $i for peak activity detection.
                        $sum8 = 0
                        for ($j = 0; $j -lt 8; $j++) { $sum8 += $stats.Hours[($i + $j) % 24] }
                        if ($sum8 -gt $maxSum) { $maxSum = $sum8; $peakStart = $i }
                    }

                    $analyticsData += [PSCustomObject]@{
                        "Region"                                     = $regKey
                        "Total Hosts Analyzed"                       = $stats.Total
                        "Peak Activity (8hr) [$tzAbbrev]"            = Get-TimeWindowString $peakStart      8 ""
                        "Recommended Patch Window (4hr) [$tzAbbrev]" = Get-TimeWindowString $bestPatchStart 4 ""
                    }
                }

                # Ensure the output directory exists before trying to write the file.
                # If the file already exists from a previous run, delete it first to avoid append conflicts.
                $OutDir = Split-Path $global:OutputFile -Parent
                if (!(Test-Path $OutDir)) { New-Item $OutDir -ItemType Directory -Force | Out-Null }
                if (Test-Path $global:OutputFile) { Remove-Item $global:OutputFile -Force -ErrorAction SilentlyContinue }

                # Write the selected sheets based on which sub-option was chosen.
                # Option 3 writes only Site Codes. Option 4 writes only Inventory + Analytics.
                # Option 5 (pipeline) writes all three sheets in one go.
                if ($subChoice -in @("3","5")) {
                    $sheet1Data    | Export-Excel $global:OutputFile -WorksheetName "SiteCode&Region"  -ClearSheet -BoldTopRow -FreezeTopRow
                }
                if ($subChoice -in @("4","5")) {
                    $inventoryData | Export-Excel $global:OutputFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
                    $analyticsData | Export-Excel $global:OutputFile -WorksheetName "Patch Analyzer"    -ClearSheet -BoldTopRow -FreezeTopRow
                }

                # Apply AutoFit formatting to all three sheets and move SiteCode&Region to first tab.
                try {
                    $pkg = Open-ExcelPackage $global:OutputFile
                    foreach ($sheetName in @("SiteCode&Region","Unified Inventory","Patch Analyzer")) {
                        $ws = $pkg.Workbook.Worksheets[$sheetName]
                        if ($ws) { $ws.Cells.AutoFitColumns(12, 50) }
                    }
                    $pkg.Workbook.Worksheets.MoveToStart("SiteCode&Region")
                    Close-ExcelPackage $pkg
                    Write-Host "  Helper Tool output saved successfully." -ForegroundColor Green
                } catch {
                    Write-Warning "File saved but advanced formatting could not be applied. Error: $_"
                }
                $RanSomething = $true
            }


            # ------------------------------------------------------------------
            # HELPER SUB-OPTION 6 — CONTROL STATUS REFRESH (STANDALONE)
            # ------------------------------------------------------------------
            # This is the same logic as Stage 4 in the main menu but run as a
            # standalone tool from within the Helper submenu. It is useful when
            # you want to refresh control statuses without running a full patch cycle.
            # Based on ControlStatusRefresh.ps1 v2.1 with O(1) lookup and column validation.
            # ------------------------------------------------------------------
            if ($subChoice -eq "6") {
                Write-Host "`n[HELPER] Running standalone Control Status Refresh..." -ForegroundColor Cyan

                # Load the master dashboard if not already loaded.
                # This can happen if the operator went straight to the Helper Tool without
                # running any main menu option that loads the dashboard first.
                $helperMaster = @()
                if (Test-Path $global:MasterDashboard) {
                    try {
                        $helperMaster = Import-Excel $global:MasterDashboard -WorksheetName "Dashboard"
                    } catch {
                        Write-Warning "Could not load Master Dashboard. Error: $_"
                    }
                } else {
                    Write-Host "  Master Dashboard not found: $global:MasterDashboard" -ForegroundColor Red
                    Write-Host "  Run a Full Run from the main menu first to create it." -ForegroundColor DarkGray
                    if ($RanSomething) { Start-Sleep -Seconds 3 }
                    continue
                }

                # Add missing columns to every row before processing.
                # This is the critical fix from ControlStatusRefresh.ps1 v2.1 —
                # without it, Export-Excel drops columns that only exist on some rows.
                Write-Host "  Validating dashboard columns..." -ForegroundColor DarkGray
                foreach ($mRow in $helperMaster) {
                    foreach ($col in @("Ctrl Stts Cd","Control Status Summary","Remarks")) {
                        if ($null -eq $mRow.PSObject.Properties[$col]) {
                            $mRow | Add-Member -MemberType NoteProperty -Name $col -Value ""
                        }
                    }
                }

                # Find the most recent run cycle and refresh only those rows.
                # We do not refresh historical rows because that would overwrite old data.
                $latestCycle    = $helperMaster | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
                $rowsToRefresh  = $helperMaster | Where-Object { $_."Run Cycle" -eq $latestCycle }
                $helperDSCache  = @{}

                Write-Host "  Refreshing run cycle: $latestCycle" -ForegroundColor DarkGray

                foreach ($row in $rowsToRefresh) {

                    # Clean and normalise the hostname before lookup.
                    # Uppercase + Trim ensures the dictionary key matches regardless of case or spaces.
                    $masterHost = [string]$row.Hostname
                    if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
                    $masterHost  = $masterHost.Trim().ToUpper()
                    $controlName = $row."Control Name"

                    # If Control Name is missing, try to find it from the ControlMapping file.
                    # This handles older dashboard rows that may not have had a Control Name populated.
                    if (-not $controlName -and $global:ControlMap) {
                        $mapMatch = $global:ControlMap | Where-Object { $_."Control Description" -eq $row.Description } | Select-Object -First 1
                        if ($mapMatch) { $controlName = $mapMatch."Control Name" }
                    }
                    if (-not $controlName) { continue }

                    # Load and cache the control data file using the same O(1) hashtable approach
                    # as Stage 4 — read each file once and build a fast hostname lookup dictionary.
                    if (-not $helperDSCache.ContainsKey($controlName)) {
                        $ctrlFile = Join-Path $global:ControlDataPath "$controlName.xlsx"
                        if (Test-Path $ctrlFile) {
                            Write-Host "  Caching: $controlName..." -ForegroundColor DarkGray
                            try {
                                $tempData = Import-Excel $ctrlFile
                                if ($tempData -and $tempData.Count -gt 0) {

                                    # Skip title row if the first row does not look like real headers.
                                    $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                                    if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                                        $tempData = Import-Excel $ctrlFile -StartRow 2
                                    }

                                    # Find the hostname column name, accounting for minor header variations.
                                    $hostCol = $null
                                    foreach ($p in $tempData[0].PSObject.Properties.Name) {
                                        if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") { $hostCol = $p; break }
                                    }

                                    # Build the O(1) lookup dictionary — same pattern as Stage 4.
                                    # Each key is an uppercase trimmed hostname mapping to the full row object.
                                    $fastLookup = @{}
                                    if ($hostCol) {
                                        foreach ($record in $tempData) {
                                            $val = [string]$record.$hostCol
                                            if (-not [string]::IsNullOrWhiteSpace($val)) {
                                                $key = $val.Trim().ToUpper()
                                                if (-not $fastLookup.ContainsKey($key)) { $fastLookup[$key] = $record }
                                            }
                                        }
                                    }
                                    $helperDSCache[$controlName] = $fastLookup
                                } else { $helperDSCache[$controlName] = @{} }
                            } catch {
                                Write-Warning "Could not load $controlName.xlsx. Error: $_"
                                $helperDSCache[$controlName] = @{}
                            }
                        } else { $helperDSCache[$controlName] = @{} }
                    }

                    # Perform the instant O(1) lookup and extract the three key fields.
                    # Write them back into the row object which updates $helperMaster in place.
                    $lookup = $helperDSCache[$controlName]
                    if ($lookup -and $lookup[$masterHost]) {
                        $hostData   = $lookup[$masterHost]
                        $sumCtrlStt = ""; $sumLstHrt = ""; $sumOsBuild = ""

                        foreach ($p in $hostData.PSObject.Properties) {
                            $cleanName = $p.Name.Trim()
                            if ($cleanName -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                            if ($cleanName -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                            if ($cleanName -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
                        }

                        $row."Ctrl Stts Cd"          = $sumCtrlStt
                        $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"

                        # Recalculate Remarks now that the real control status is known.
                        # A Success + GREEN host gets "Fully Resolved" at this point.
                        $row."Remarks" = Get-AutoRemarks -TSResult $row."TS Result" -PingStatus $row."Ping Status" -CtrlSttsCode $sumCtrlStt
                    } else {
                        Write-Host "  No match found for [$masterHost] in $controlName" -ForegroundColor Yellow
                    }
                }

                # Save the updated dashboard back to the file with backup and smart column sizing.
                Write-Host "  Saving updated dashboard..." -ForegroundColor DarkGray
                if (Test-Path $global:MasterDashboard) {
                    if (!(Test-Path $global:BackupPath)) { New-Item $global:BackupPath -ItemType Directory -Force | Out-Null }
                    $ts = Get-Date -Format "yyyyMMdd_HHmmss"
                    Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$ts.xlsx" -Force
                }

                $helperMaster | Export-Excel $global:MasterDashboard -WorksheetName "Dashboard" -AutoSize -BoldTopRow -FreezeTopRow -ClearSheet

                try {
                    $pkg = Open-ExcelPackage $global:MasterDashboard
                    $ws  = $pkg.Workbook.Worksheets["Dashboard"]
                    if ($ws) {
                        $ws.Cells.AutoFitColumns(12, 50)
                        $pkg.Workbook.Worksheets.MoveToStart("Dashboard")
                    }
                    Close-ExcelPackage $pkg
                } catch {
                    Write-Warning "Dashboard saved but formatting could not be applied. Error: $_"
                }

                Write-Host "  Control Status Refresh completed successfully." -ForegroundColor Green
                $RanSomething = $true
            }


            # Pause at the end of each submenu operation if something ran.
            # This gives the operator time to read the output before the submenu reprints.
            if ($RanSomething) { Start-Sleep -Seconds 3 }
        }

        # After the submenu while loop breaks, jump back to the top of the main loop.
        # This reprints the main menu without triggering the end-of-loop delay below.
        continue
    }


    # Pause for 3 seconds after any main menu option that did real work.
    # This gives the operator time to read success/failure messages before the menu clears.
    if ($RanSomething) { Start-Sleep -Seconds 3 }
}