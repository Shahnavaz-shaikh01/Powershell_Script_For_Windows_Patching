function Invoke-StageSaveDashboard {
    param(
        [string]$Choice,
        [array]$Master,
        [string]$TempPath,
        [ref]$RanSomething
    )

    if ($Choice -in @("3","4","6")) {
        Write-Host "`n[STAGE 5] Saving Master Dashboard..." -ForegroundColor Cyan

        while (Test-FileLock $global:MasterDashboard) {
            Read-Host "  [!] Dashboard open in Excel. Close it and press Enter."
        }

        $greenNoteMap = @{}
        $existingGreenHistory = @()
        $greenCapturedOn = (Get-TargetTZNow).ToString('yyyy-MM-dd HH:mm:ss')
        $masterRowCount = @($Master).Count

        Write-Host "  [..] Dashboard rows to save: $masterRowCount" -ForegroundColor DarkGray

        if (Test-Path $global:MasterDashboard) {
            $greenNoteMap = Import-GreenSummaryNotes -FilePath $global:MasterDashboard
            $greenNoteMap = Sync-GreenSummaryNotesFromSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -NoteMap $greenNoteMap
            try {
                $existingGreenHistory = @(Import-Excel $global:MasterDashboard -WorksheetName "Green History" -ErrorAction SilentlyContinue)
            }
            catch {
                $existingGreenHistory = @()
            }
        }

        if (Test-Path $global:MasterDashboard) {
            Write-Host "  [..] Backing up current dashboard..." -ForegroundColor DarkCyan
            Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
            Maintain-Backups
        }

        Write-Host "  [..] Writing Dashboard sheet..." -ForegroundColor DarkCyan
        Get-SortedDashboardRows $Master |
            Export-Excel $global:MasterDashboard `
                -WorksheetName "Dashboard" `
                -ClearSheet `
                -BoldTopRow `
                -FreezeTopRow `
                -TableName "DashboardTbl" `
                -TableStyle Medium2

        Write-Host "  [..] Formatting Dashboard sheet..." -ForegroundColor DarkCyan
        Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Dashboard" -ApplyStatusColors

        $latestRunCycleForList = $Master |
            Where-Object { $_."Run Cycle" } |
            Sort-Object "Run Cycle" -Descending |
            Select-Object -First 1 -ExpandProperty "Run Cycle"

        $ctrlsInMaster = @(
            $Master |
            Where-Object {
                $_."Run Cycle" -eq $latestRunCycleForList -and $_."Control Name"
            } |
            Select-Object -ExpandProperty "Control Name" -Unique |
            Sort-Object
        )

        if ($ctrlsInMaster.Count -gt 0) {
            try {
                Write-Host "  [..] Updating Download Dataset from Tableau sheet..." -ForegroundColor DarkCyan

                $ctrlsInMaster |
                    ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                    Export-Excel $global:MasterDashboard `
                        -WorksheetName "Download Dataset from Tableau" `
                        -ClearSheet `
                        -BoldTopRow `
                        -FreezeTopRow `
                        -TableName "DownloadDatasetTbl" `
                        -TableStyle Medium2

                Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Download Dataset from Tableau"
                Write-Host "  [OK] Download Dataset from Tableau sheet updated with $($ctrlsInMaster.Count) control name(s)." -ForegroundColor Green
            }
            catch {
                Write-Host "  [!] Failed to update Download Dataset from Tableau sheet." -ForegroundColor Yellow
            }
        }
        else {
            Write-Host "  [i] No control names were available for the Download Dataset from Tableau sheet." -ForegroundColor Yellow
        }

        $greenHeaders = @("Run Cycle","Incident","Hostname","Description Count","Ctrl Stts Cd","Control Name","Remark","Action Taken","Closure Remark","Note Updated On")
        $greenHistoryHeaders = @("Captured On","Run Cycle","Incident","Hostname","Description Count","Ctrl Stts Cd","Control Name","Remark","Action Taken","Closure Remark","Note Updated On")

        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -Headers $greenHeaders
        Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHistoryHeaders

        try {
            $dashboardRows = @(
                $Master | Where-Object {
                    $null -ne $_."Run Cycle" -and [string]$_."Run Cycle" -ne "" -and
                    $null -ne $_.Incident    -and [string]$_.Incident    -ne "" -and
                    $null -ne $_.Hostname    -and [string]$_.Hostname    -ne ""
                }
            )

            if (@($dashboardRows).Count -eq 0) {
                Write-Host "  [i] Green Summary and Green History skipped because no dashboard rows were available." -ForegroundColor Yellow
            }
            else {
                Write-Host "  [..] Building Green Summary and Green History using current qualification rules..." -ForegroundColor DarkCyan

                $latestSummaryRows = Get-GreenQualifiedRows -DashboardRows $dashboardRows -NoteMap $greenNoteMap -LatestRunOnly
                $greenHistoryRows  = Build-GreenHistoryAppend -CurrentQualifiedRows $latestSummaryRows -ExistingHistoryRows $existingGreenHistory -NoteMap $greenNoteMap -CapturedOn $greenCapturedOn

                foreach ($row in @($latestSummaryRows + $greenHistoryRows)) {
                    $noteKey = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
                    if ([string]::IsNullOrWhiteSpace($noteKey)) { continue }

                    if (-not $greenNoteMap.ContainsKey($noteKey)) {
                        $greenNoteMap[$noteKey] = [PSCustomObject]@{
                            Incident       = [string]$row.Incident
                            Hostname       = [string]$row.Hostname
                            ActionTaken    = [string]$row."Action Taken"
                            ClosureRemark  = [string]$row."Closure Remark"
                            NoteUpdatedOn  = [string]$row."Note Updated On"
                        }
                    }
                }

                if (@($latestSummaryRows).Count -gt 0) {
                    $latestSummaryRows |
                        Export-Excel $global:MasterDashboard `
                            -WorksheetName "Green Summary" `
                            -ClearSheet `
                            -BoldTopRow `
                            -FreezeTopRow `
                            -TableName "GreenSummaryTbl" `
                            -TableStyle Medium2

                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -ApplyStatusColors
                    Write-Host "  [OK] Green Summary rebuilt with $(@($latestSummaryRows).Count) qualifying row(s)." -ForegroundColor Green
                }
                else {
                    Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -Headers $greenHeaders
                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green Summary" -ApplyStatusColors
                    Write-Host "  [i] Green Summary cleared because no rows qualified under the current rules." -ForegroundColor Yellow
                }

                if (@($greenHistoryRows).Count -gt 0) {
                    $greenHistoryRows |
                        Export-Excel $global:MasterDashboard `
                            -WorksheetName "Green History" `
                            -ClearSheet `
                            -BoldTopRow `
                            -FreezeTopRow `
                            -TableName "GreenHistoryTbl" `
                            -TableStyle Medium2

                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green History" -ApplyStatusColors
                    Write-Host "  [OK] Green History updated with $(@($greenHistoryRows).Count) snapshot row(s). Captured On: $greenCapturedOn" -ForegroundColor Green
                }
                else {
                    Ensure-HeadersOnlyWorksheet -FilePath $global:MasterDashboard -SheetName "Green History" -Headers $greenHistoryHeaders
                    Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Green History" -ApplyStatusColors
                    Write-Host "  [i] Green History remained empty because no rows qualified for snapshot capture." -ForegroundColor Yellow
                }

                Save-GreenSummaryNotes -FilePath $global:MasterDashboard -NoteMap $greenNoteMap
                Write-Host "  [OK] Green Summary notes saved." -ForegroundColor Green
            }
        }
        catch {
            $greenErr = "Green Summary / Green History rebuild failed: $($_.Exception.Message)"
            Write-ErrorLog $greenErr
            Write-Host "  [!] $greenErr" -ForegroundColor Red
            Write-Host "      Line: $($_.InvocationInfo.ScriptLineNumber)  Token: $($_.InvocationInfo.Line.Trim())" -ForegroundColor DarkYellow
            Write-Host "      ---- Script Stack Trace ----" -ForegroundColor DarkYellow
            foreach ($stLine in ($_.ScriptStackTrace -split "`r?`n")) {
                Write-Host "      $stLine" -ForegroundColor DarkGray
            }
        }

        if ($Choice -in @("3","4")) {
            Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue
        }

        Write-Host "  [..] Finalizing worksheet order..." -ForegroundColor DarkCyan
        Set-WorksheetOrder $global:MasterDashboard

        Write-Host "  [OK] Stage 5 complete. Dashboard save flow finished." -ForegroundColor Green
        $RanSomething.Value = $true
    }
}
