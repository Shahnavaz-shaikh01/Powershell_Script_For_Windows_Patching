# This function runs Stage 3 of the process.
# It handles task sequence execution for hosts, records the result,
# and updates the working master data with what happened for each host.
function Invoke-StageTSExecution {
    param(
        [string]$Choice,
        [array]$Master,
        [string]$RunCycle,
        [string]$TempPath,
        [ref]$RanSomething,
        [ref]$MasterRef
    )

    # Run this stage only for menu choices 3, 4, or 5.
    if ($Choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan

        # This will hold the hosts that need to be processed in this stage.
        $targets = @()

        # Work on a copy of the current master data.
        # New result rows will be added into this working list.
        $workingMaster = @($Master)

        if ($Choice -eq "5") {
            # Option 5 means run the task sequence for one manually entered host.
            $SingleHost = (Read-Host "  Enter Target Hostname").Trim().ToUpper()

            if ([string]::IsNullOrWhiteSpace($SingleHost)) {
                Write-Host "  Empty hostname." -ForegroundColor Yellow
                $MasterRef.Value = $workingMaster
                return
            }

            # Try to find the most recent existing record for this host.
            # This helps carry forward its Incident and Control Name if available.
            $existingRecord = $workingMaster | Where-Object { $_.Hostname -eq $SingleHost } | Select-Object -Last 1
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

            # Build one target row for the single host run.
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
            # For the normal flow, Stage 3 needs the ping results file from Stage 2.
            if (!(Test-Path $global:PingFile)) {
                Write-Host "  Ping results not found." -ForegroundColor Yellow
            }
            else {
                $targets = Import-Excel $global:PingFile
            }
        }

        # Continue only if there are targets to process and the TS script exists.
        if (@($targets).Count -gt 0 -and (Test-Path $global:TSScript)) {
            New-Item $TempPath -ItemType Directory -Force | Out-Null

            # This cache saves one TS result per host.
            # If the same host appears again under another control, the result is reused.
            $tsCache = @{}

            foreach ($t in $targets) {
                $Hostname      = $t.Hostname
                $Incident      = $t.Incident
                $Ping          = $t.PingStatus
                $ControlName   = $t.ControlName
                $hostKey       = ([string]$Hostname).Trim().ToUpper()
                $manualPlan    = Get-ManualActionPlan -ControlName $ControlName
                $remarksValue  = ""

                # Some controls are marked as manual action only.
                # In that case the child TS script is not run.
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

                    $workingMaster += [PSCustomObject]@{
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

                # If this host was already processed in this same stage run,
                # reuse the saved result instead of running the TS again.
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

                    $workingMaster += [PSCustomObject]@{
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

                # For the normal multi-host flow, show whether the host is online or skipped.
                if ($Choice -ne "5") {
                    if ($Ping -eq "Online") {
                        Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green
                    }
                    else {
                        Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray
                    }
                }

                # Start with blank values for this target.
                $TSResult       = ""
                $ExecStatus     = ""
                $TerminalOutput = ""
                $Uptime         = "Unavailable"
                $Reboot         = ""
                $FullOutput     = ""
                $remarksValue   = ""

                # Check whether this host already had a successful TS result before.
                $prevSuccess = $workingMaster | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

                # For single-host mode, allow the user to force a rerun.
                if ($prevSuccess -and $Choice -eq "5") {
                    Write-Host "    [i] Already patched in cycle $($prevSuccess.'Run Cycle')." -ForegroundColor Yellow
                    $force = Read-Host "    Force anyway? (Y/N)"
                    if ($force -match "^[Yy]") { $prevSuccess = $null }
                }

                if ($prevSuccess) {
                    # Skip if the host was already completed in a previous run.
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Already completed in previous run ($($prevSuccess.'Run Cycle'))"
                    $TerminalOutput = "TS previously completed."
                    $Reboot         = $prevSuccess."Reboot Status"
                }
                elseif ($Ping -eq "Offline") {
                    # Skip if the host is offline.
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
                        if ($Choice -eq "5") {
                            # In single-host mode, show TS output live on screen.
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
                            # In normal mode, run the child script quietly and save output to temp files.
                            $stdout = "$TempPath\$Hostname.out.txt"
                            $stderr = "$TempPath\$Hostname.err.txt"
                            $argString = "-NoProfile -ExecutionPolicy Bypass -File `"$global:TSScript`" `"$Hostname`""

                            # Warning: This line runs the child TS script for the host. Change carefully.
                            Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -ArgumentList $argString -Wait -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                            $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                            if (!$FullOutput) { $FullOutput = "" }

                            # Clean up the temp output files after reading them.
                            Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        }

                        # Check whether the TS output shows a valid successful result.
                        $verification = Test-TSOutputValid $FullOutput
                        if ($verification.Passed) {
                            $TSResult   = "Success"
                            $ExecStatus = "Maintenance cycle completed."
                        }
                        else {
                            $TSResult   = "Failed"
                            $ExecStatus = "Incomplete: $($verification.Reason)"
                        }

                        # Keep a cleaner version of the output with non-empty lines only.
                        $TerminalOutput = ($FullOutput -split "`r?`n" | Where-Object { $_ -match '\S' }) -join "`n"
                        if (-not $TerminalOutput) { $TerminalOutput = "No output." }

                        try {
                            # Get uptime from the remote system.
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

                # Build the work notes summary for this host result.
                $TSSummary = Build-WorkNotes -Hostname $Hostname -TSResult $TSResult -ExecStatus $ExecStatus -Ping $Ping -Uptime $Uptime -FullOutput $FullOutput

                # Save the result in cache so the same host is not executed twice in this run.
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

                # Add the final result row into working master data.
                $workingMaster += [PSCustomObject]@{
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

            if ($Choice -eq "5") {
                # For single-host mode, write the updated master data back to the dashboard right away.
                while (Test-FileLock $global:MasterDashboard) {
                    Read-Host "  [!] Dashboard open in Excel. Close it and press Enter."
                }

                if (Test-Path $global:MasterDashboard) {
                    # Warning: This creates a backup before rewriting the dashboard. Change carefully.
                    Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
                    Maintain-Backups
                }

                # Warning: This rewrites the Dashboard sheet with the updated master data. Change carefully.
                Get-SortedDashboardRows $workingMaster |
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
            $MasterRef.Value = $workingMaster
            $RanSomething.Value = $true
        }
    }
}
