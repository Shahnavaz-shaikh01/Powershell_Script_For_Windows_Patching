# This function runs Stage 6 of the process.
# It builds one weekly summary from the newest run cycle in the master data,
# saves that summary into the WeeklyReport sheet, and then formats the sheet.
function Invoke-StageWeeklyReport {
    param(
        [string]$Choice,
        [array]$Master,
        [ref]$RanSomething
    )

    # Run this stage only when the user picks menu option 7.
    if ($Choice -eq "7") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan

        # Wait until the dashboard file is closed.
        # This avoids save errors if the Excel file is open.
        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard open. Close it and press Enter."
        }

        # Find the newest run cycle in the master data.
        # Sorting in descending order puts the newest one at the top.
        $latestRunCycle = $Master |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        # Keep only rows from the newest run cycle.
        # Also skip rows that do not have a real Incident value.
        $currentData = $Master | Where-Object {
            $_."Run Cycle" -eq $latestRunCycle -and
            $null -ne $_.Incident -and [string]$_.Incident -ne ""
        }

        if (-not $latestRunCycle -or @($currentData).Count -eq 0) {
            Write-Host "  No data found." -ForegroundColor Yellow
        }
        else {
            # Group rows by Incident so each ticket is counted as one unit.
            $incidentGroups = $currentData | Group-Object Incident
            $totalIncidents = $incidentGroups.Count

            # These counters will be filled while checking each incident group.
            $onlineCount            = 0
            $offlineCount           = 0
            $tsSuccessCount         = 0
            $tsFailedCount          = 0
            $tsSkippedOfflineCount  = 0
            $tsSkippedPrevCompCount = 0
            $fullyResolvedCount     = 0

            foreach ($grp in $incidentGroups) {
                $rows = $grp.Group

                # Read all ping values for this incident.
                $pingVals   = $rows | ForEach-Object { [string]$_."Ping Status" }
                $hasOnline  = $pingVals | Where-Object { $_ -match '^(?i)(Online|WinRM Only)$' }
                $hasOffline = $pingVals | Where-Object { $_ -match '^(?i)Offline$' }

                # If any row is online, count the whole incident as online.
                # If not, but at least one row is offline, count it as offline.
                if ($hasOnline -and $hasOnline.Count -gt 0) {
                    $onlineCount++
                }
                elseif ($hasOffline -and $hasOffline.Count -gt 0) {
                    $offlineCount++
                }

                # Read task sequence result and execution status for this incident.
                $tsResults    = $rows | ForEach-Object { [string]$_."TS Result" }
                $execStatuses = $rows | ForEach-Object { [string]$_."Execution Status" }

                # Work out the main TS result for this incident.
                $hasFailed  = $tsResults -contains "Failed"
                $hasSuccess = $tsResults -contains "Success"

                # All skipped means every TS Result row says Skipped.
                $allSkipped = ($tsResults.Count -gt 0 -and (@($tsResults | Where-Object { $_ -ne "Skipped" }).Count -eq 0))

                $tsClass = "Other"

                # Failed has highest priority.
                if ($hasFailed) {
                    $tsClass = "Failed"
                    $tsFailedCount++
                }
                elseif ($hasSuccess) {
                    $tsClass = "Success"
                    $tsSuccessCount++
                }
                elseif ($allSkipped) {
                    # If everything was skipped, decide why it was skipped.
                    $allPrev = ($execStatuses.Count -gt 0 -and (@($execStatuses | Where-Object { $_ -notmatch "(?i)previous run" }).Count -eq 0))
                    $allOff  = ($execStatuses.Count -gt 0 -and (@($execStatuses | Where-Object { $_ -notmatch "(?i)offline" }).Count -eq 0))

                    if ($allPrev) {
                        $tsClass = "SkippedPrev"
                        $tsSkippedPrevCompCount++
                    }
                    elseif ($allOff) {
                        $tsClass = "SkippedOffline"
                        $tsSkippedOfflineCount++
                    }
                }

                # Fully resolved means:
                # 1. the incident has TS Success
                # 2. it has control rows
                # 3. every control row is GREEN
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

            # These counts are row-based counts from the current run cycle data.
            $greenCount = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)GREEN" }).Count
            $redCount   = @($currentData | Where-Object { $_."Ctrl Stts Cd" -match "(?i)RED" }).Count
            $pendingReboot = @($currentData | Where-Object { $_."Reboot Status" -eq "Reboot Pending" }).Count

            # Build one text list of all affected control names.
            $controlsAffected = (
                $currentData |
                Where-Object { $_."Control Name" } |
                Select-Object -ExpandProperty "Control Name" -Unique |
                Sort-Object
            ) -join ", "

            # Calculate report percentages.
            # Offline rate uses total incidents.
            # Success rate uses online incidents only.
            # Resolution rate uses total incidents.
            $offlineRatePct    = if ($totalIncidents -gt 0) { [math]::Round(($offlineCount / $totalIncidents) * 100, 1) } else { 0 }
            $successRatePct    = if ($onlineCount    -gt 0) { [math]::Round(($tsSuccessCount / $onlineCount) * 100, 1) } else { 0 }
            $resolutionRatePct = if ($totalIncidents -gt 0) { [math]::Round(($fullyResolvedCount / $totalIncidents) * 100, 1) } else { 0 }

            # Build one summary row for this weekly run.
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

            # Read older weekly report rows if they already exist.
            # The new report row will be added at the top.
            $existingRep = Import-Excel $global:MasterDashboard -WorksheetName "WeeklyReport" -ErrorAction SilentlyContinue
            $finalRep    = if (@($existingRep).Count -gt 0) { @($Report) + @($existingRep) } else { @($Report) }

            # Warning: This rewrites the WeeklyReport sheet. Change carefully.
            $finalRep |
                Export-Excel $global:MasterDashboard `
                    -WorksheetName "WeeklyReport" `
                    -ClearSheet `
                    -BoldTopRow `
                    -FreezeTopRow `
                    -TableName "WeeklyReportTbl" `
                    -TableStyle Medium2

            # Apply colors and put the sheet in the correct workbook order.
            Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "WeeklyReport" -ApplyWeeklyColors
            Set-WorksheetOrder $global:MasterDashboard

            Write-Host "  Weekly Report updated. Fully Resolved: $fullyResolvedCount / $totalIncidents" -ForegroundColor Green
            Write-Host "  [OK] Stage 6 complete." -ForegroundColor Green
            $RanSomething.Value = $true
        }
    }
}
