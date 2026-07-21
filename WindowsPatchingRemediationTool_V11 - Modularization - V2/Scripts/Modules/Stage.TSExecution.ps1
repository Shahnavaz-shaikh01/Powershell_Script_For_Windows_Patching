# Stage.TSExecution.ps1

function Invoke-StageTSExecution {
    param(
        [string]$Choice,
        [array]$Master,
        [string]$RunCycle,
        [string]$TempPath,
        [ref]$RanSomething,
        [ref]$MasterRef
    )

    function Get-ActiveTSProfile {
        if ($global:TSProfile -and -not [string]::IsNullOrWhiteSpace([string]$global:TSProfile)) {
            return [string]$global:TSProfile
        }
        return "UpdateCycle42"
    }

    function Get-NotCollectedText {
        if ($global:NotCollectedText -and -not [string]::IsNullOrWhiteSpace([string]$global:NotCollectedText)) {
            return [string]$global:NotCollectedText
        }
        return "Not Collected"
    }

    function Ensure-AvailableSpaceColumn {
        param([array]$Rows)

        $defaultValue = Get-NotCollectedText
        foreach ($row in @($Rows)) {
            if ($null -eq $row.PSObject.Properties["Available Space"]) {
                try {
                    $row | Add-Member -MemberType NoteProperty -Name "Available Space" -Value $defaultValue -Force
                } catch {}
            }
        }
    }

    function New-TSResultRow {
        param(
            [string]$RunCycleValue,
            [string]$IncidentValue,
            [string]$HostnameValue,
            [string]$ControlNameValue,
            [string]$CtrlStatusValue,
            [string]$PingValue,
            [string]$TSResultValue,
            [string]$RebootValue,
            [string]$ExecStatusValue,
            [string]$TerminalOutputValue,
            [string]$ControlSummaryValue,
            [string]$TSSummaryValue,
            [string]$UptimeValue,
            [string]$RemarksValue,
            [string]$AvailableSpaceValue
        )

        return [PSCustomObject]@{
            "Run Cycle"              = $RunCycleValue
            "Incident"               = $IncidentValue
            "Hostname"               = $HostnameValue
            "Control Name"           = $ControlNameValue
            "Ctrl Stts Cd"           = $CtrlStatusValue
            "Ping Status"            = $PingValue
            "TS Result"              = $TSResultValue
            "Reboot Status"          = $RebootValue
            "Execution Status"       = $ExecStatusValue
            "Terminal Output"        = $TerminalOutputValue
            "Control Status Summary" = $ControlSummaryValue
            "TS Summary"             = $TSSummaryValue
            "Uptime"                 = $UptimeValue
            "Timestamp"              = Get-Date
            "Remarks"                = $RemarksValue
            "Available Space"        = $AvailableSpaceValue
        }
    }

    function Build-CachedReuseWorkNotes {
        param(
            [string]$Hostname,
            [string]$SourceControl,
            [string]$TSResult,
            [string]$Reboot,
            [string]$Uptime
        )

        $dateStamp = Get-Date -Format "dd MMM yyyy, HH:mm"
        $divider   = "-" * 45
        $header    = "Date: $dateStamp`n$divider`nHostname : $Hostname`n"

        return "$header`n- No second TS run was started for this control row.`n- Reused the host-level TS result captured earlier in this same run.`n- Source Control Row: $SourceControl`n- Reused TS Result: $TSResult`n- Reboot Status at reuse time: $Reboot`n- Uptime at reuse time: $Uptime"
    }

    function Get-AvailableSpaceFromOutput {
        param(
            [string]$OutputText,
            [string]$ProfileName
        )

        $defaultValue = Get-NotCollectedText
        if ([string]::IsNullOrWhiteSpace($OutputText)) { return $defaultValue }
        if ($ProfileName -ne "UpdateFailRemoteV2") { return $defaultValue }

        $m = [regex]::Match($OutputText, 'Available Space\s*-\s*Drive=(?<drive>[^,]+),\s*FreeGB=(?<free>[0-9]+(?:\.[0-9]+)?),\s*TotalGB=(?<total>[0-9]+(?:\.[0-9]+)?)', 'IgnoreCase')
        if ($m.Success) {
            return "$($m.Groups['free'].Value) GB free / $($m.Groups['total'].Value) GB total ($($m.Groups['drive'].Value))"
        }

        return $defaultValue
    }

    function Build-UpdateFailRemoteV2Summary {
        param(
            [string]$OutputText,
            [string]$Hostname
        )

        $dateStamp = Get-Date -Format "dd MMM yyyy, HH:mm"
        $divider   = "-" * 45
        $header    = "Date: $dateStamp`n$divider`nHostname : $Hostname`n"

        if ([string]::IsNullOrWhiteSpace($OutputText)) {
            return "$header`n- No troubleshooting output was captured."
        }

        $reportLines = @(
            $OutputText -split "`r?`n" | Where-Object {
                $_ -match '^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}\s+-\s+'
            }
        )

        if (@($reportLines).Count -gt 0) {
            return "$header`n" + ($reportLines -join "`n")
        }

        return "$header`n" + (($OutputText -split "`r?`n" | Where-Object { $_ -match '\S' }) -join "`n")
    }

    function Get-UpdateFailRemoteV2Assessment {
        param([string]$OutputText)

        $result = [PSCustomObject]@{
            TSResult   = "Failed"
            ExecStatus = "UpdateFailRemoteV2 verification failed: No terminal output captured"
        }

        if ([string]::IsNullOrWhiteSpace($OutputText)) {
            return $result
        }

        $hasCompletion = $OutputText -match '(?i)All requested steps completed on remote machine\.'
        $restartReq    = $OutputText -match '(?i)RestartRequired=YES'
        $lowDisk       = $OutputText -match '(?i)WARNING:\s*Free space below'
        $winrmFail     = $OutputText -match '(?i)WinRM connectivity FAILED:'
        $psSessionFail = $OutputText -match '(?i)Failed to create PSSession:'
        $scanFail      = $OutputText -match '(?i)Update Scan Cycle:\s*Scan cycle FAILED:'
        $deployFail    = $OutputText -match '(?i)Deployment Evaluation Cycle:\s*Deployment evaluation cycle FAILED:'
        $cacheDeleteFail = $OutputText -match '(?i)Failed to delete SoftwareDistribution:'
        $cacheUnknown    = $OutputText -match '(?i)Windows Update cache reset returned no status\.'
        $wuServiceFail   = $OutputText -match '(?i)Failed to re-enable/start wuauserv:'
        $ccmExecFail     = $OutputText -match '(?i)Failed to start CcmExec:'
        $regError        = $OutputText -match '(?i)Error handling registry\.pol:'
        $diskUnknown     = $OutputText -match '(?i)Unable to determine disk space on remote machine\.'
        $rebootDataGap   = $OutputText -match '(?i)Unable to retrieve reboot / WUAHandler analysis from remote machine\.'

        if ($winrmFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 failed - WinRM connectivity test failed."
            return $result
        }

        if ($psSessionFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 failed - remote PowerShell session could not be created."
            return $result
        }

        if ($scanFail -and $deployFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 failed - scan cycle and deployment evaluation cycle did not trigger successfully."
            return $result
        }

        if ($scanFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 failed - scan cycle did not trigger successfully."
            return $result
        }

        if ($deployFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 failed - deployment evaluation cycle did not trigger successfully."
            return $result
        }

        if ($cacheDeleteFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 completed with cache reset failure."
            return $result
        }

        if ($cacheUnknown) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 completed with unknown cache reset state."
            return $result
        }

        if ($wuServiceFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 completed with Windows Update service restart failure."
            return $result
        }

        if ($ccmExecFail) {
            $result.TSResult = "Failed"
            $result.ExecStatus = "UpdateFail_RemoteV2 completed with SCCM service start failure."
            return $result
        }

        if ($hasCompletion) {
            $result.TSResult = "Success"

            $notes = New-Object System.Collections.Generic.List[string]
            if ($restartReq) { [void]$notes.Add("reboot pending detected") }
            if ($lowDisk) { [void]$notes.Add("low disk space detected") }
            if ($regError) { [void]$notes.Add("registry.pol review had errors") }
            if ($diskUnknown) { [void]$notes.Add("available space could not be confirmed") }
            if ($rebootDataGap) { [void]$notes.Add("reboot or WUAHandler analysis was incomplete") }

            if ($notes.Count -gt 0) {
                $result.ExecStatus = "UpdateFail_RemoteV2 completed - " + (($notes | Select-Object -Unique) -join "; ") + "."
            }
            else {
                $result.ExecStatus = "UpdateFail_RemoteV2 completed successfully."
            }

            return $result
        }

        $result.TSResult = "Failed"
        $result.ExecStatus = "UpdateFail_RemoteV2 verification failed: Troubleshooting steps did not reach a confirmed completion state."
        return $result
    }

    if ($Choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan

        $targets = @()
        $workingMaster = @($Master)
        Ensure-AvailableSpaceColumn -Rows $workingMaster
        $activeProfile = Get-ActiveTSProfile
        $defaultAvailableSpace = Get-NotCollectedText

        if ($Choice -eq "5") {
            $SingleHost = (Read-Host "  Enter Target Hostname").Trim().ToUpper()

            if ([string]::IsNullOrWhiteSpace($SingleHost)) {
                Write-Host "  Empty hostname." -ForegroundColor Yellow
                $MasterRef.Value = $workingMaster
                return
            }

            $existingRecord = $workingMaster | Where-Object {
                ([string]$_.Hostname).Trim().ToUpper() -eq $SingleHost
            } | Select-Object -Last 1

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
            if (!(Test-Path $global:PingFile)) {
                Write-Host "  Ping results not found." -ForegroundColor Yellow
            }
            else {
                $targets = Import-Excel $global:PingFile
            }
        }

        if (@($targets).Count -gt 0 -and (Test-Path $global:TSScript)) {
            New-Item $TempPath -ItemType Directory -Force | Out-Null
            $tsCache = @{}

            foreach ($t in $targets) {
                $Hostname      = [string]$t.Hostname
                $Incident      = [string]$t.Incident
                $Ping          = [string]$t.PingStatus
                $ControlName   = [string]$t.ControlName
                $hostKey       = $Hostname.Trim().ToUpper()
                $controlKey    = if ([string]::IsNullOrWhiteSpace($ControlName)) { "" } else { $ControlName.Trim().ToUpper() }
                $manualPlan    = Get-ManualActionPlan -ControlName $ControlName
                $remarksValue  = ""

                if ($manualPlan) {
                    Write-Host "  [Manual]  $Hostname --> $ControlName" -ForegroundColor Cyan

                    $TSResult       = $manualPlan.TSResult
                    $ExecStatus     = $manualPlan.ExecutionStatus
                    $TerminalOutput = "No live TS terminal output was captured. This control follows the manual action path, so the child TS script was not run."
                    $Uptime         = "Unavailable"
                    $Reboot         = "Not Applicable"
                    $FullOutput     = $TerminalOutput
                    $remarksValue   = $manualPlan.Remarks
                    $TSSummary      = Build-ManualActionWorkNotes -Hostname $Hostname -ManualPlan $manualPlan
                    $AvailableSpace = $defaultAvailableSpace

                    $workingMaster += New-TSResultRow `
                        -RunCycleValue $RunCycle `
                        -IncidentValue $Incident `
                        -HostnameValue $Hostname `
                        -ControlNameValue $ControlName `
                        -CtrlStatusValue "" `
                        -PingValue $Ping `
                        -TSResultValue $TSResult `
                        -RebootValue $Reboot `
                        -ExecStatusValue $ExecStatus `
                        -TerminalOutputValue $TerminalOutput `
                        -ControlSummaryValue "" `
                        -TSSummaryValue $TSSummary `
                        -UptimeValue $Uptime `
                        -RemarksValue $remarksValue `
                        -AvailableSpaceValue $AvailableSpace

                    continue
                }

                if ($tsCache.ContainsKey($hostKey)) {
                    $cached = $tsCache[$hostKey]

                    Write-Host "  [Cached]  Reusing TS result for $Hostname --> $ControlName" -ForegroundColor Cyan

                    $TSResult       = $cached.TSResult
                    $ExecStatus     = "Reused host-level TS execution result from earlier in this same run; no second TS run was started for this control row."
                    $TerminalOutput = "No new TS terminal output was captured for this control row. Reused host-level output from earlier in this run for host $Hostname (source control: $($cached.ControlName)).`n`n----- Reused Output Start -----`n$($cached.TerminalOutput)`n----- Reused Output End -----"
                    $Uptime         = $cached.Uptime
                    $Reboot         = $cached.Reboot
                    $FullOutput     = $cached.FullOutput
                    $remarksValue   = ""
                    $AvailableSpace = $cached.AvailableSpace

                    if ($activeProfile -eq "UpdateFailRemoteV2") {
                        $TSSummary = Build-UpdateFailRemoteV2Summary -OutputText $cached.FullOutput -Hostname $Hostname
                    }
                    else {
                        $TSSummary = Build-CachedReuseWorkNotes -Hostname $Hostname -SourceControl $cached.ControlName -TSResult $TSResult -Reboot $Reboot -Uptime $Uptime
                    }

                    $workingMaster += New-TSResultRow `
                        -RunCycleValue $RunCycle `
                        -IncidentValue $Incident `
                        -HostnameValue $Hostname `
                        -ControlNameValue $ControlName `
                        -CtrlStatusValue "" `
                        -PingValue $Ping `
                        -TSResultValue $TSResult `
                        -RebootValue $Reboot `
                        -ExecStatusValue $ExecStatus `
                        -TerminalOutputValue $TerminalOutput `
                        -ControlSummaryValue "" `
                        -TSSummaryValue $TSSummary `
                        -UptimeValue $Uptime `
                        -RemarksValue $remarksValue `
                        -AvailableSpaceValue $AvailableSpace

                    continue
                }

                if ($Choice -ne "5") {
                    if ($Ping -eq "Online") {
                        Write-Host "  [Online]  Processing $Hostname" -ForegroundColor Green
                    }
                    else {
                        Write-Host "  [Offline] Skipping   $Hostname" -ForegroundColor DarkGray
                    }
                }

                $TSResult       = ""
                $ExecStatus     = ""
                $TerminalOutput = ""
                $Uptime         = "Unavailable"
                $Reboot         = ""
                $FullOutput     = ""
                $remarksValue   = ""
                $AvailableSpace = $defaultAvailableSpace

                $prevSuccess = $null
                if (-not [string]::IsNullOrWhiteSpace($controlKey)) {
                    $prevSuccess = $workingMaster | Where-Object {
                        ([string]$_.Hostname).Trim().ToUpper() -eq $hostKey -and
                        ([string]$_."Control Name").Trim().ToUpper() -eq $controlKey -and
                        ([string]$_."TS Result").Trim() -eq "Success" -and
                        ([string]$_."Run Cycle").Trim() -ne $RunCycle
                    } | Sort-Object Timestamp -Descending | Select-Object -First 1
                }

                if ($prevSuccess -and $Choice -eq "5") {
                    Write-Host "    [i] Matching host/control already patched in cycle $($prevSuccess.'Run Cycle')." -ForegroundColor Yellow
                    $force = Read-Host "    Force anyway? (Y/N)"
                    if ($force -match "^[Yy]") { $prevSuccess = $null }
                }

                if ($prevSuccess) {
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Matching host/control already completed successfully in previous run ($($prevSuccess.'Run Cycle'))."
                    $TerminalOutput = "No new TS terminal output was captured for this run. Matching host/control already completed successfully in previous run ($($prevSuccess.'Run Cycle'))."
                    $FullOutput     = $TerminalOutput
                    $Reboot         = [string]$prevSuccess."Reboot Status"
                    $AvailableSpace = if ($prevSuccess.PSObject.Properties["Available Space"]) { [string]$prevSuccess."Available Space" } else { $defaultAvailableSpace }
                }
                elseif ($Ping -eq "Offline") {
                    $TSResult       = "Skipped"
                    $ExecStatus     = "Execution skipped - system offline"
                    $TerminalOutput = "No TS terminal output was captured because the host was offline and the child TS script was not run."
                    $FullOutput     = $TerminalOutput
                    $Reboot         = "Unknown"
                    $AvailableSpace = $defaultAvailableSpace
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

                    if ($rebootResult.RestartRequired) {
                        $restartSourcesText = if ($rebootResult.RestartSources -and $rebootResult.RestartSources.Count -gt 0) {
                            ($rebootResult.RestartSources -join ", ")
                        }
                        else {
                            "Unknown"
                        }

                        Write-Host "      Restart required sources: $restartSourcesText" -ForegroundColor Yellow
                        Write-Host "      Reboot analysis: $($rebootResult.Detail)" -ForegroundColor DarkYellow
                    }
                    else {
                        Write-Host "      Reboot analysis: $($rebootResult.Detail)" -ForegroundColor DarkGray
                    }

                    if ($rebootResult.PendingUpdatesState -eq "LIKELY") {
                        Write-Host "      Pending updates: LIKELY" -ForegroundColor Yellow
                    }
                    else {
                        Write-Host "      Pending updates: NO / UNKNOWN" -ForegroundColor DarkGray
                    }

                    if ($rebootResult.LastScanLine) {
                        Write-Host "      Last scan entry: $($rebootResult.LastScanLine)" -ForegroundColor DarkGray
                    }

                    try {
                        if ($Choice -eq "5") {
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
                            $stdout = "$TempPath\$Hostname.out.txt"
                            $stderr = "$TempPath\$Hostname.err.txt"
                            $argString = "-NoProfile -ExecutionPolicy Bypass -File `"$global:TSScript`" `"$Hostname`""

                            Start-Process -FilePath "powershell.exe" -WindowStyle Hidden -ArgumentList $argString -Wait -RedirectStandardOutput $stdout -RedirectStandardError $stderr

                            $FullOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)
                            if (!$FullOutput) { $FullOutput = "" }

                            Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue
                        }

                        if ($activeProfile -eq "UpdateFailRemoteV2") {
                            $assessment = Get-UpdateFailRemoteV2Assessment -OutputText $FullOutput
                            $TSResult   = [string]$assessment.TSResult
                            $ExecStatus = [string]$assessment.ExecStatus
                            $AvailableSpace = Get-AvailableSpaceFromOutput -OutputText $FullOutput -ProfileName $activeProfile
                        }
                        else {
                            $verification = Test-TSOutputValid $FullOutput
                            if ($verification.Passed) {
                                $TSResult   = "Success"
                                $ExecStatus = "UpdateCycle 4.2 steps verified in terminal output."
                            }
                            else {
                                $TSResult   = "Failed"
                                $ExecStatus = "UpdateCycle 4.2 verification failed: $($verification.Reason)"
                            }
                            $AvailableSpace = $defaultAvailableSpace
                        }

                        $TerminalOutput = ($FullOutput -split "`r?`n" | Where-Object { $_ -match '\S' }) -join "`n"
                        if (-not $TerminalOutput) { $TerminalOutput = "No output was captured from the child TS script." }

                        try {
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
                        if ($activeProfile -eq "UpdateFailRemoteV2") {
                            $ExecStatus = "UpdateFail_RemoteV2 execution error: $($_.Exception.Message)"
                        }
                        else {
                            $ExecStatus = "TS execution error: $($_.Exception.Message)"
                        }
                        $TerminalOutput = $_.Exception.Message
                        $FullOutput     = $_.Exception.Message
                        $AvailableSpace = $defaultAvailableSpace
                    }
                }

                if ($activeProfile -eq "UpdateFailRemoteV2") {
                    $TSSummary = Build-UpdateFailRemoteV2Summary -OutputText $FullOutput -Hostname $Hostname
                }
                else {
                    $TSSummary = Build-WorkNotes -Hostname $Hostname -TSResult $TSResult -ExecStatus $ExecStatus -Ping $Ping -Uptime $Uptime -FullOutput $FullOutput
                }

                if (-not $tsCache.ContainsKey($hostKey)) {
                    $tsCache[$hostKey] = @{
                        ControlName    = $ControlName
                        TSResult       = $TSResult
                        TerminalOutput = $TerminalOutput
                        Uptime         = $Uptime
                        Reboot         = $Reboot
                        FullOutput     = $FullOutput
                        AvailableSpace = $AvailableSpace
                    }
                }

                $workingMaster += New-TSResultRow `
                    -RunCycleValue $RunCycle `
                    -IncidentValue $Incident `
                    -HostnameValue $Hostname `
                    -ControlNameValue $ControlName `
                    -CtrlStatusValue "" `
                    -PingValue $Ping `
                    -TSResultValue $TSResult `
                    -RebootValue $Reboot `
                    -ExecStatusValue $ExecStatus `
                    -TerminalOutputValue $TerminalOutput `
                    -ControlSummaryValue "" `
                    -TSSummaryValue $TSSummary `
                    -UptimeValue $Uptime `
                    -RemarksValue $remarksValue `
                    -AvailableSpaceValue $AvailableSpace
            }

            if ($Choice -eq "5") {
                while (Test-FileLock $global:MasterDashboard) {
                    Read-Host "  [!] Dashboard open in Excel. Close it and press Enter."
                }

                if (Test-Path $global:MasterDashboard) {
                    Copy-Item $global:MasterDashboard "$global:BackupPath\Master_Dashboard_Backup_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx" -Force
                    Maintain-Backups
                }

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
        else {
            if (@($targets).Count -eq 0) {
                Write-Host "  No targets found for TS execution." -ForegroundColor Yellow
            }
            elseif (!(Test-Path $global:TSScript)) {
                Write-Host "  [!] TS script not found: $global:TSScript" -ForegroundColor Red
            }

            $MasterRef.Value = $workingMaster
            $RanSomething.Value = $true
        }
    }
}
