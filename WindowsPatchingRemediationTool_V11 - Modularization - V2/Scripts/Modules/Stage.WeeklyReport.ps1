# Stage.WeeklyReport.ps1

function Invoke-StageWeeklyReport {
    param(
        [string]$Choice,
        [array]$Master,
        [ref]$RanSomething
    )

    if ($Choice -eq "7") {
        Write-Host "`n[STAGE 6] Generating Weekly Report..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard open. Close it and press Enter."
        }

        $latestRunCycle = $Master |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        $currentData = $Master | Where-Object {
            $_."Run Cycle" -eq $latestRunCycle -and
            $null -ne $_.Incident -and
            [string]$_.Incident -ne ""
        }

        if (-not $latestRunCycle -or @($currentData).Count -eq 0) {
            Write-Host "  No data found." -ForegroundColor Yellow
            $RanSomething.Value = $true
            return
        }

        $incidentGroups = $currentData | Group-Object Incident
        $totalIncidents = $incidentGroups.Count

        $onlineCount            = 0
        $offlineCount           = 0
        $tsSuccessCount         = 0
        $tsFailedCount          = 0
        $tsSkippedOfflineCount  = 0
        $tsSkippedPrevCompCount = 0
        $fullyResolvedCount     = 0

        foreach ($grp in $incidentGroups) {
            $rows = @($grp.Group)

            $pingVals   = $rows | ForEach-Object { ([string]$_."Ping Status").Trim() }
            $hasOnline  = @($pingVals | Where-Object { $_ -match '^(?i)(Online|WinRM Only)$' }).Count -gt 0
            $hasOffline = @($pingVals | Where-Object { $_ -match '^(?i)Offline$' }).Count -gt 0

            if ($hasOnline) {
                $onlineCount++
            }
            elseif ($hasOffline) {
                $offlineCount++
            }

            $tsResults    = $rows | ForEach-Object { ([string]$_."TS Result").Trim() }
            $execStatuses = $rows | ForEach-Object { ([string]$_."Execution Status").Trim() }

            $hasFailed  = @($tsResults | Where-Object { $_ -eq "Failed" }).Count -gt 0
            $hasSuccess = @($tsResults | Where-Object { $_ -eq "Success" }).Count -gt 0
            $allSkipped = ($tsResults.Count -gt 0 -and @($tsResults | Where-Object { $_ -ne "Skipped" }).Count -eq 0)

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
                $allPrev = ($execStatuses.Count -gt 0 -and @($execStatuses | Where-Object { $_ -notmatch "(?i)previous run" }).Count -eq 0)
                $allOff  = ($execStatuses.Count -gt 0 -and @($execStatuses | Where-Object { $_ -notmatch "(?i)offline" }).Count -eq 0)

                if ($allPrev) {
                    $tsClass = "SkippedPrev"
                    $tsSkippedPrevCompCount++
                }
                elseif ($allOff) {
                    $tsClass = "SkippedOffline"
                    $tsSkippedOfflineCount++
                }
                else {
                    $tsClass = "SkippedOther"
                }
            }

            # Fully resolved stays strict:
            # success + every control row must be exact GREEN only.
            if ($tsClass -eq "Success") {
                $ctrlRows = @(
                    $rows | Where-Object {
                        -not [string]::IsNullOrWhiteSpace([string]$_."Control Name")
                    }
                )

                if ($ctrlRows.Count -gt 0) {
                    $anyNonExactGreen = @(
                        $ctrlRows | Where-Object {
                            (Get-GreenStatusClass -RawStatus ([string]$_."Ctrl Stts Cd")) -ne "GREEN"
                        }
                    ).Count -gt 0

                    if (-not $anyNonExactGreen) {
                        $fullyResolvedCount++
                    }
                }
            }
        }

        # GREEN count includes exact GREEN and GREEN+BLANK.
        $greenCount = @(
            $currentData | Where-Object {
                $statusClass = Get-GreenStatusClass -RawStatus ([string]$_."Ctrl Stts Cd")
                $statusClass -eq "GREEN" -or ([string]$_."Ctrl Stts Cd").Trim().ToUpper() -eq "GREEN+BLANK"
            }
        ).Count

        $redCount = @(
            $currentData | Where-Object {
                (Get-GreenStatusClass -RawStatus ([string]$_."Ctrl Stts Cd")) -eq "RED"
            }
        ).Count

        $pendingReboot = @(
            $currentData | Where-Object {
                ([string]$_."Reboot Status").Trim() -eq "Reboot Pending"
            }
        ).Count

        $controlsAffected = (
            $currentData |
            Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_."Control Name") } |
            Select-Object -ExpandProperty "Control Name" -Unique |
            Sort-Object
        ) -join ", "

        $offlineRatePct    = if ($totalIncidents -gt 0) { [math]::Round(($offlineCount / $totalIncidents) * 100, 1) } else { 0 }
        $successRatePct    = if ($onlineCount -gt 0) { [math]::Round(($tsSuccessCount / $onlineCount) * 100, 1) } else { 0 }
        $resolutionRatePct = if ($totalIncidents -gt 0) { [math]::Round(($fullyResolvedCount / $totalIncidents) * 100, 1) } else { 0 }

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
        $RanSomething.Value = $true
    }
}
