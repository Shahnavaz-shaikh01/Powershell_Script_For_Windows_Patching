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
$RunCycle        = Get-Date -Format "ddMMyyyy-HHmm"
$TempPath        = "$env:TEMP\PatchAuto_$RunCycle"

Import-Module ImportExcel -ErrorAction Stop

# ================= MENU =================
Write-Host ""
Write-Host "1 - Extract Hostnames"
Write-Host "2 - Ping Hosts"
Write-Host "3 - Full Run (Recommended)"
Write-Host "4 - TS Execution Only"
Write-Host "5 - Exit"

$choice = Read-Host "Select option"
if ($choice -eq "5") { exit }

# Load Control Mapping once
$ControlMap = @()
if (Test-Path $ControlMapping) {
    $ControlMap = Import-Excel $ControlMapping
}

# ==========================================================
# STAGE 1 â€” HOSTNAME EXTRACTION
# ==========================================================
if ($choice -in @("1","3")) {

    Write-Host "Extracting hostnames..."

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

    $output |
        Sort-Object Hostname -Unique |
        Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet

    Write-Host "Hostnames.xlsx created."
}

# ==========================================================
# STAGE 2 â€” PING VALIDATION
# ==========================================================
if ($choice -in @("2","3")) {

    if (!(Test-Path $HostnameFile)) {
        Write-Host "Run extraction first." -ForegroundColor Yellow
        exit
    }

    Write-Host "Running ping test..."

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

    $pingResults |
        Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet

    Write-Host "PingResults.xlsx created."
}

# ==========================================================
# STAGE 3 â€” TS EXECUTION (SMART RESUME)
# ==========================================================
if ($choice -in @("3","4")) {

    if (!(Test-Path $PingFile)) {
        Write-Host "Ping results missing." -ForegroundColor Yellow
        exit
    }

    Write-Host "Starting TS execution..."

    New-Item $TempPath -ItemType Directory -Force | Out-Null

    $targets = Import-Excel $PingFile
    $master = @()

    if (Test-Path $MasterDashboard) {
        try { $master = Import-Excel $MasterDashboard } catch { $master=@() }
    }

    foreach ($t in $targets) {

        $Hostname    = $t.Hostname
        $Incident    = $t.Incident
        $Ping        = $t.PingStatus
        $ControlName = $t.ControlName

        Write-Host "Processing $Hostname"

        $TSResult=""; $ExecStatus=""; $TerminalOutput=""; $Uptime="Unavailable"

        $previousSuccess = $master |
            Where-Object { $_.Hostname -eq $Hostname -and $_."TS Result" -eq "Success" } |
            Select-Object -First 1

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

                $TerminalOutput = (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) +
                                  "`n" +
                                  (Get-Content $stderr -Raw -ErrorAction SilentlyContinue)

                if ($process.ExitCode -eq 0) {
                    $TSResult="Success"
                    $ExecStatus="Maintenance completed successfully"
                }
                else {
                    $TSResult="Failed"
                    $ExecStatus="Maintenance returned error"
                }

                Remove-Item $stdout,$stderr -ErrorAction SilentlyContinue

                try {
                    $os = Get-CimInstance Win32_OperatingSystem -ComputerName $Hostname -ErrorAction Stop
                    $span = (Get-Date) - $os.LastBootUpTime
                    $Uptime = "{0} days, {1} hours, {2} minutes" -f $span.Days,$span.Hours,$span.Minutes
                }
                catch { $Uptime="Unavailable" }
            }
            catch {
                $TSResult="Failed"
                $ExecStatus="Execution error"
                $TerminalOutput=$_.Exception.Message
            }
        }

        $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"

        $master += [PSCustomObject]@{
            "Run Cycle"        = $RunCycle
            "Incident"         = $Incident
            "Hostname"         = $Hostname
            "Control Name"     = $ControlName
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

    Write-Host "Updating dashboard..."
    $master |
        Export-Excel $MasterDashboard `
            -WorksheetName Dashboard `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow `
            -ClearSheet

    # ==========================================================
    # STAGE 4 â€” CONTROL NAME SCAN (NEW)
    # Creates Sheet2 in Master Dashboard for unique control names
    # ==========================================================
    Write-Host "Running Control Name Scan..."

    $Dashboard = Import-Excel $MasterDashboard -WorksheetName "Dashboard"
    $ControlNames = $Dashboard |
        Where-Object { $_."Control Name" -ne $null -and $_."Control Name" -ne "" } |
        Select-Object -ExpandProperty "Control Name" |
        Sort-Object -Unique

    $ControlNames | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
        Export-Excel $MasterDashboard -WorksheetName "Sheet2" -ClearSheet -AutoSize

    Write-Host "Control Name Scan completed. Sheet2 updated in Master Dashboard."

    # Cleanup temp files
    Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue

    Write-Host "Automation completed successfully." -ForegroundColor Green
}
