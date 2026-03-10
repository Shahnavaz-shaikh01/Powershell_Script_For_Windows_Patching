# ==========================================================

Clear-Host
Write-Host "=== Windows Patch Automation ===" -ForegroundColor Cyan

# ================= CONFIG =================
$BasePath        = "C:\Temp\Scripts\Automation"
$IncidentExport  = "$BasePath\Input\Incident.xlsx"
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"
$PingFile        = "$BasePath\Output\PingResults.xlsx"
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"
$ControlDataPath = "$BasePath\Input\ControlMappingData"
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"

Import-Module ImportExcel -ErrorAction Stop

# ================= MENU =================
Write-Host ""
Write-Host "1 - Extract Hostnames"
Write-Host "2 - Ping Hosts"
Write-Host "3 - Full Run (Recommended)"
Write-Host "4 - TS Execution Only"
Write-Host "5 - Control Status Refresh Only"
Write-Host "6 - Exit"

$choice = Read-Host "Select option"
if ($choice -eq "6") { exit }

# Load Control Mapping once
$ControlMap = @()
if (Test-Path $ControlMapping) {
    $ControlMap = Import-Excel $ControlMapping
}

# ==========================================================
# STAGE 1 — HOSTNAME EXTRACTION
# ==========================================================
if ($choice -in @("1","3")) {
    Write-Host "`n[STAGE 1] Extracting hostnames..." -ForegroundColor Cyan
    $rows = Import-Excel $IncidentExport
    $output = @()

    foreach ($r in $rows) {
        if (!$r.Number) { continue }

        $hostname = $null
        if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
            $hostname = $Matches[1].ToUpper()
        }

        $desc = $null
        if ($r.Description -match "Description[:\s]+(.+)") {
            $desc = $Matches[1].Trim()
        }

        if ($desc -and $ControlMap) {
            $matches = $ControlMap | Where-Object { $_."Control Description" -eq $desc }

            if ($matches) {
                foreach ($m in $matches) {
                    $controlName = $m."Control Name"
                    $descWithControl = "$($m.'Control Description') ($controlName)"

                    $output += [PSCustomObject]@{
                        Incident    = $r.Number
                        Hostname    = $hostname
                        Description = $descWithControl
                        ControlName = $controlName
                    }
                }
                continue
            }
        }

        if ($hostname -and -not $matches) {
            $output += [PSCustomObject]@{
                Incident    = $r.Number
                Hostname    = $hostname
                Description = $desc
                ControlName = $null
            }
        }
    }

    $output | Sort-Object Hostname -Unique | Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet
    Write-Host "Hostnames.xlsx created."
}

# ==========================================================
# STAGE 2 — PING VALIDATION
# ==========================================================
if ($choice -in @("2","3")) {
    Write-Host "`n[STAGE 2] Running ping test..." -ForegroundColor Cyan
    if (!(Test-Path $HostnameFile)) {
        Write-Host "Run extraction first." -ForegroundColor Yellow
        exit
    }

    $hosts = Import-Excel $HostnameFile
    $pingResults = @()

    foreach ($h in $hosts) {
        Write-Host "Pinging $($h.Hostname)"

        $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
        $status = if ($alive) { "Online" } else { "Offline" }

        $pingResults += [PSCustomObject]@{
            Incident    = $h.Incident
            Hostname    = $h.Hostname
            ControlName = $h.ControlName
            PingStatus  = $status
        }
    }

    $pingResults | Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet
    Write-Host "PingResults.xlsx created."
}

# ==========================================================
# SHARED SETUP FOR STAGES 3, 4, and 5
# ==========================================================
if ($choice -in @("3","4","5")) {
    
    $OrderedColumns = @(
        "Run Cycle", "Incident", "Hostname", "Control Name", "Ctrl Stts Cd",
        "Ping Status", "TS Result", "Execution Status", "Terminal Output",
        "Control Status Summary", "TS Summary", "Uptime", "Timestamp"
    )

    $master = @()
    if (Test-Path $MasterDashboard) {
        try { 
            # Load historical data and force it into the new column structure
            $master = Import-Excel $MasterDashboard 
            $master = $master | Select-Object $OrderedColumns
        } catch { $master=@() }
    } elseif ($choice -eq "5") {
        Write-Host "Master Dashboard not found. Cannot run Control Status Refresh standalone." -ForegroundColor Red
        exit
    }
}

# ==========================================================
# STAGE 3 — TS EXECUTION (SMART RESUME)
# ==========================================================
if ($choice -in @("3","4")) {
    Write-Host "`n[STAGE 3] Starting TS execution..." -ForegroundColor Cyan
    if (!(Test-Path $PingFile)) {
        Write-Host "Ping results missing." -ForegroundColor Yellow
        exit
    }

    New-Item $TempPath -ItemType Directory -Force | Out-Null
    $targets = Import-Excel $PingFile

    foreach ($t in $targets) {
        $Hostname    = $t.Hostname
        $Incident    = $t.Incident
        $Ping        = $t.PingStatus
        $ControlName = $t.ControlName

        Write-Host "Processing $Hostname"

        $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"

        $previousSuccess = $master | Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } | Select-Object -First 1

        if ($previousSuccess) {
            $TSResult="Skipped"
            $ExecStatus="Already completed in previous run ($($previousSuccess.'Run Cycle'))"
            $TerminalOutput="TS previously completed successfully."
        }
        elseif ($Ping -eq "Offline") {
            $TSResult="Skipped"
            $ExecStatus="Execution skipped - system offline"
            $TerminalOutput="System offline."
        }
        else {
            try {
                $stdout="$TempPath\$Hostname.out.txt"
                $stderr="$TempPath\$Hostname.err.txt"

                $process = Start-Process powershell.exe `
                    -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" `
                    -Wait -PassThru `
                    -RedirectStandardOutput $stdout `
                    -RedirectStandardError $stderr

                $TerminalOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) + "`n" + (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)

                if ($process.ExitCode -eq 0) {
                    $TSResult="Success"
                    $ExecStatus="Maintenance completed successfully"
                } else {
                    $TSResult="Failed"
                    $ExecStatus="Maintenance returned error"
                }

                Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue

                try {
                    $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                    $span = (Get-Date) - $os.LastBootUpTime
                    $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                } catch { $Uptime="Unavailable" }
            }
            catch {
                $TSResult="Failed"
                $ExecStatus="Execution error"
                $TerminalOutput=$_.Exception.Message
            }
        }

        $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"

        # Append new record
        $newRow = [PSCustomObject]@{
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
            "TS Summary"             = $Summary
            "Uptime"                 = $Uptime
            "Timestamp"              = Get-Date
        }
        $master += $newRow
    }
}

# ==========================================================
# STAGE 4 — CONTROL STATUS REFRESH
# ==========================================================
if ($choice -in @("3","5")) {
    Write-Host "`n[STAGE 4] Running Control Status Refresh..." -ForegroundColor Cyan
    
    # If running standalone (5), refresh the latest run in the dashboard. If Full Run (3), refresh the new RunCycle.
    $RefreshCycle = if ($choice -eq "5") { 
        $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle" 
    } else { 
        $RunCycle 
    }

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

            if (-not $DatasetCache.ContainsKey($controlName)) {
                $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
                if (Test-Path $ctrlFile) {
                    Write-Host "Caching and Indexing dataset: $controlName..." -ForegroundColor Gray
                    
                    $tempData = Import-Excel $ctrlFile
                    if ($tempData -and $tempData.Count -gt 0) {
                        $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                        if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                            $tempData = Import-Excel $ctrlFile -StartRow 2
                        }

                        $hostCol = $null
                        foreach ($p in $tempData[0].PSObject.Properties.Name) {
                            if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") {
                                $hostCol = $p; break
                            }
                        }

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

# ==========================================================
# STAGE 5 & 6 — EXPORT & CLEANUP
# ==========================================================
if ($choice -in @("3","4","5")) {
    Write-Host "`n[STAGE 5] Updating Master Dashboard..." -ForegroundColor Cyan
    $master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -AutoSize -BoldTopRow -FreezeTopRow -ClearSheet

    Write-Host "[STAGE 6] Running Control Name Scan..." -ForegroundColor Cyan
    $ControlNames = $master |
        Where-Object { $_."Control Name" -ne $null -and $_."Control Name" -ne "" } |
        Select-Object -ExpandProperty "Control Name" |
        Sort-Object -Unique

    $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
        Export-Excel $MasterDashboard -WorksheetName "Sheet2" -ClearSheet -AutoSize

    Write-Host "Control Name Scan completed. Sheet2 updated."

    # Cleanup temp files (Only applies if Stage 3 was run)
    Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue

    Write-Host "`nAutomation completed successfully." -ForegroundColor Green
}
