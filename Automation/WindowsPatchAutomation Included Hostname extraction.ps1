# ==========================================================
# Script Name: WindowsPatchAutomation.ps1 
# Description: This script performs maintenance tasks on a remote computer,
#              checks update statuses, and triggers restart notification.
# Version: Version 1.0.0
# Created on: Sat 02/21/2026
# Author: Shahnavaz Shaikh
# ==========================================================

# ==========================================================
# WindowsPatchAutomation.ps1
# Enterprise Production v2.7 (PS 5.1 Safe) - All 6 Options
# ==========================================================

Clear-Host
Write-Host "=== Windows Patch Automation v2.7 ===" -ForegroundColor Cyan

# ================= CONFIG =================
$BasePath        = "C:\Temp\Scripts\Automation"
$IncidentExport  = "$BasePath\Incident.xlsx"
$HostnameFile    = "$BasePath\Hostnames.xlsx"
$PingFile        = "$BasePath\PingResults.xlsx"
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"
$TSScript        = "$BasePath\UpdateCycle_v4.2.ps1"

$RunCycle = Get-Date -Format "yyyyMMdd-HHmm"
$TempPath  = "$env:TEMP\PatchAuto_$RunCycle"

Import-Module ImportExcel -ErrorAction Stop

# ================= SAFETY CHECKS =================
if (!(Test-Path $BasePath)) { 
    New-Item -Path $BasePath -ItemType Directory -Force | Out-Null 
}
if (!(Test-Path $IncidentExport)) {
    Write-Host "Incident file missing." -ForegroundColor Red
    exit
}
if (!(Test-Path $TSScript)) {
    Write-Host "TS script missing." -ForegroundColor Red
    exit
}

# ================= MENU =================
Write-Host ""
Write-Host "1 - Extract hostnames and INC numbers ONLY"
Write-Host "2 - Ping hostnames ONLY" 
Write-Host "3 - FULL pipeline (1+2+TS)"
Write-Host "4 - Resume Hostname stage"
Write-Host "5 - Resume Ping stage"
Write-Host "6 - TS execution ONLY"
Write-Host "7 - Exit"

$choice = Read-Host "Select option"
if ($choice -eq "7") { exit }

# ==========================================================
# 1 & 4 - EXTRACT HOSTNAMES ONLY
# ==========================================================
if ($choice -in @("1","4")) {
    Write-Host "Extracting hostnames and INC numbers..."

    $rows = Import-Excel $IncidentExport
    $output = @()

    foreach ($r in $rows) {
        $incident = $r.Number
        if (!$incident) { continue }

        $desc = $r.Description
        if ($desc -match "Computer Name[:\s]+([A-Za-z0-9\-]+\.?[A-Za-z0-9\-]*)") {
            $hostname = $Matches[1].ToUpper()
            $output += [PSCustomObject]@{
                Incident = $incident
                Hostname = $hostname
            }
        }
    }

    $output | Sort-Object Hostname -Unique | 
        Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet

    Write-Host "Hostnames.xlsx created with $($output.Count) total entries ($($($output | Sort-Object Hostname -Unique).Count) unique hosts)."
    if ($choice -eq "1") { exit }
}

# ==========================================================
# 2 & 5 - PING HOSTNAMES ONLY
# ==========================================================
if ($choice -in @("2","5")) {
    if (!(Test-Path $HostnameFile)) {
        Write-Host "Hostnames.xlsx missing. Run option 1 or 4 first." -ForegroundColor Yellow
        exit
    }

    Write-Host "Pinging hostnames..."

    $hosts = Import-Excel $HostnameFile
    $pingResults = @()

    foreach ($h in $hosts) {
        Write-Host "Pinging $($h.Hostname)"
        $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
        $status = if ($alive) { "Online" } else { "Offline" }

        $pingResults += [PSCustomObject]@{
            Incident   = $h.Incident
            Hostname   = $h.Hostname
            PingStatus = $status
        }
    }

    $pingResults | 
        Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet

    Write-Host "PingResults.xlsx created ($($pingResults.Count) hosts tested)."
    if ($choice -eq "2") { exit }
}

# ==========================================================
# 3 - FULL PIPELINE (Extract + Ping + TS)
# ==========================================================
if ($choice -eq "3") {
    # Step 1: Extract hostnames
    Write-Host "Step 1: Extracting hostnames..."
    $rows = Import-Excel $IncidentExport
    $output = @()

    foreach ($r in $rows) {
        $incident = $r.Number
        if (!$incident) { continue }

        $desc = $r.Description
        if ($desc -match "Computer Name[:\s]+([A-Za-z0-9\-]+\.?[A-Za-z0-9\-]*)") {
            $hostname = $Matches[1].ToUpper()
            $output += [PSCustomObject]@{
                Incident = $incident
                Hostname = $hostname
            }
        }
    }

    $output | Sort-Object Hostname -Unique | 
        Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
    Write-Host "Hostnames.xlsx created."

    # Step 2: Ping validation
    Write-Host "Step 2: Running ping validation..."
    $hosts = Import-Excel $HostnameFile
    $pingResults = @()

    foreach ($h in $hosts) {
        Write-Host "Pinging $($h.Hostname)"
        $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
        $status = if ($alive) { "Online" } else { "Offline" }

        $pingResults += [PSCustomObject]@{
            Incident   = $h.Incident
            Hostname   = $h.Hostname
            PingStatus = $status
        }
    }

    $pingResults | 
        Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet
    Write-Host "PingResults.xlsx created."
}

# ==========================================================
# 6 - TS EXECUTION ONLY
# ==========================================================
if ($choice -in @("3","6")) {
    if (!(Test-Path $PingFile)) {
        Write-Host "PingResults.xlsx missing. Run option 2, 3, or 5 first." -ForegroundColor Yellow
        exit
    }

    Write-Host "Running TS execution..."

    New-Item -Path $TempPath -ItemType Directory -Force | Out-Null
    $targets = Import-Excel $PingFile
    $master = @()

    if (Test-Path $MasterDashboard) {
        try {
            $master = Import-Excel $MasterDashboard
        }
        catch {
            Write-Host "Master dashboard corrupt. Starting fresh."
            $master = @()
        }
    }

    foreach ($t in $targets) {
        $Hostname = $t.Hostname
        $Incident = $t.Incident
        $Ping     = $t.PingStatus

        Write-Host "Processing $Hostname"

        $existing = $master | Where-Object { 
            $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success"
        }
        if ($existing) {
            Write-Host "Already successful. Skipping."
            continue
        }

        $TSResult = ""
        $ExecStatus = ""
        $TerminalOutput = ""
        $Summary = ""
        $Uptime = ""

        if ($Ping -eq "Offline") {
            $TSResult = "Skipped"
            $ExecStatus = "Execution skipped - system offline"
            $TerminalOutput = "System offline."
            $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`nExecution skipped - system offline"
        }
        else {
            try {
                $stdoutFile = "$TempPath\$Hostname.stdout.txt"
                $stderrFile = "$TempPath\$Hostname.stderr.txt"

                $process = Start-Process powershell.exe `
                    -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" `
                    -WindowStyle Hidden `
                    -PassThru `
                    -Wait `
                    -RedirectStandardOutput $stdoutFile `
                    -RedirectStandardError $stderrFile

                $stdout = if (Test-Path $stdoutFile) { Get-Content $stdoutFile -Raw } else { "" }
                $stderr = if (Test-Path $stderrFile) { Get-Content $stderrFile -Raw } else { "" }
                $TerminalOutput = "$stdout`n$stderr".Trim()

                $failurePatterns = @(
                    "Failed to connect",
                    "Access is denied",
                    "error", 
                    "failed",
                    "WinRM",
                    "cannot connect"
                )
                $hasFailure = $failurePatterns | Where-Object { $TerminalOutput -imatch $_ }
                $exitFailed = $process.ExitCode -ne 0

                if ($exitFailed -or $hasFailure) {
                    $TSResult = "Failed"
                    $ExecStatus = "Unable to establish remote session"
                    $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`nUnable to establish remote session"
                }
                else {
                    $TSResult = "Success"
                    $ExecStatus = "Maintenance cycle completed successfully"
                    $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`nMaintenance cycle completed successfully"
                }

                Remove-Item $stdoutFile, $stderrFile -ErrorAction SilentlyContinue

                try {
                    $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                    $span = (Get-Date) - $os.LastBootUpTime
                    $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                }
                catch {
                    $Uptime = "Unavailable"
                }
            }
            catch {
                $TSResult = "Failed"
                $ExecStatus = "Maintenance cycle encountered an error"
                $TerminalOutput = $_.Exception.Message
                $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`nMaintenance cycle encountered an error"
            }
        }

        $master += [PSCustomObject]@{
            "Run Cycle"        = $RunCycle
            "Incident"         = $Incident
            "Hostname"         = $Hostname
            "Ping Status"      = $Ping
            "TS Result"        = $TSResult
            "Execution Status" = $ExecStatus
            "Terminal Output"  = $TerminalOutput
            "Old Terminal Output" = ""
            "TS Summary"       = $Summary
            "Uptime"           = $Uptime
            "Timestamp"        = Get-Date
        }
    }

    Write-Host "Updating Master Dashboard..."

    $master | Export-Excel $MasterDashboard `
        -WorksheetName Dashboard `
        -AutoSize `
        -BoldTopRow `
        -FreezeTopRow `
        -ClearSheet

    Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue
    Write-Host "Automation completed." -ForegroundColor Green
}
