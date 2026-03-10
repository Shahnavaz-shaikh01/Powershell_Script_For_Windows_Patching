# ==========================================================

Clear-Host
Write-Host "=== Windows Patch Automation ===" -ForegroundColor Cyan


# ================= CONFIG =================
# Central working directory
$BasePath        = "C:\Temp\Scripts\Automation"

# Input / Output files
$IncidentExport  = "$BasePath\Input\Incident.xlsx"          # Incident export from ticketing tool
$HostnameFile    = "$BasePath\Output\Hostnames.xlsx"         # Extracted hostnames
$PingFile        = "$BasePath\Output\PingResults.xlsx"       # Connectivity results
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx" # Final reporting dashboard
$TSScript        = "$BasePath\Script\UpdateCycle_v4.2.ps1"   # Troubleshooting script
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"    # Optional control mapping file

# Unique execution identifier (used for tracking runs)
$RunCycle = Get-Date -Format "ddMMyyyy-HHmm"

# Temporary folder used during execution
$TempPath = "$env:TEMP\PatchAuto_$RunCycle"

# Import Excel module required for reading/writing Excel files
Import-Module ImportExcel -ErrorAction Stop


# ================= SAFETY CHECKS =================
# Ensure working directory exists
if (!(Test-Path $BasePath)) {
    New-Item $BasePath -ItemType Directory -Force | Out-Null
}

# Stop execution if incident file missing
if (!(Test-Path $IncidentExport)) {
    Write-Host "Incident.xlsx missing." -ForegroundColor Red
    exit
}

# Stop execution if TS script missing
if (!(Test-Path $TSScript)) {
    Write-Host "TS Script missing." -ForegroundColor Red
    exit
}


# ================= MENU =================
Write-Host ""
Write-Host "1 - Extract Hostnames"
Write-Host "2 - Ping Hosts"
Write-Host "3 - Full Run (Recommended)"
Write-Host "4 - TS Execution Only"
Write-Host "5 - Exit"

$choice = Read-Host "Select option"
if ($choice -eq "5") { exit }


# Load Control Mapping once (if file exists)
$ControlMap = @()
if (Test-Path $ControlMapping) {
    $ControlMap = Import-Excel $ControlMapping
}


# ==========================================================
# STAGE 1 â€” HOSTNAME EXTRACTION
# Reads Incident.xlsx and extracts computer names
# ==========================================================
if ($choice -in @("1","3")) {

    Write-Host "Extracting hostnames..."

    $rows = Import-Excel $IncidentExport
    $output = @()

    foreach ($r in $rows) {

        # Skip empty rows
        if (!$r.Number) { continue }

        # Extract hostname from description
        $hostname = $null
        if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
            $hostname = $Matches[1].ToUpper()
        }

        # Extract description text
        $desc = $null
        if ($r.Description -match "Description[:\s]+(.+)") {
            $desc = $Matches[1].Trim()
        }

        # Try mapping description â†’ control name
        if ($desc -and $ControlMap) {
            $matches = $ControlMap | Where-Object { $_."Control Description" -eq $desc }

            if ($matches) {
                foreach ($m in $matches) {

                    $controlName = $m."Control Name"
                    $descWithControl = "$($m.'Control Description') ($controlName)"

                    # Add row per control mapping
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

        # If no mapping found, still record hostname
        if ($hostname -and -not $matches) {
            $output += [PSCustomObject]@{
                Incident    = $r.Number
                Hostname    = $hostname
                Description = $desc
                ControlName = $null
            }
        }
    }

    # Export extracted data
    $output |
        Sort-Object Hostname -Unique |
        Export-Excel $HostnameFile -WorksheetName Hostnames -AutoSize -ClearSheet

    Write-Host "Hostnames.xlsx created."
}


# ==========================================================
# STAGE 2 â€” PING VALIDATION
# Checks which machines are reachable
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

        # Ping system once
        $alive = Test-Connection $h.Hostname -Count 1 -Quiet -ErrorAction SilentlyContinue
        $status = if ($alive) { "Online" } else { "Offline" }

        $pingResults += [PSCustomObject]@{
            Incident    = $h.Incident
            Hostname    = $h.Hostname
            ControlName = $h.ControlName
            PingStatus  = $status
        }
    }

    # Save ping results
    $pingResults |
        Export-Excel $PingFile -WorksheetName PingResults -AutoSize -ClearSheet

    Write-Host "PingResults.xlsx created."
}


# ==========================================================
# STAGE 3 â€” TS EXECUTION (SMART RESUME)
# Runs troubleshooting only where required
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

    # Load previous dashboard (execution history)
    if (Test-Path $MasterDashboard) {
        try { $master = Import-Excel $MasterDashboard } catch { $master=@() }
    }

    foreach ($t in $targets) {

        $Hostname    = $t.Hostname
        $Incident    = $t.Incident
        $Ping        = $t.PingStatus
        $ControlName = $t.ControlName

        Write-Host "Processing $Hostname"

        $TSResult=""
        $ExecStatus=""
        $TerminalOutput=""
        $Uptime="Unavailable"

        # ---------- SMART RESUME ----------
        # Skip system if already successful earlier
        $previousSuccess = $master |
            Where-Object {
                $_.Hostname -eq $Hostname -and
                $_."TS Result" -eq "Success"
            } |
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
                # Capture TS output
                $stdout="$TempPath\$Hostname.out.txt"
                $stderr="$TempPath\$Hostname.err.txt"

                $process = Start-Process powershell.exe `
                    -ArgumentList "-ExecutionPolicy Bypass -File `"$TSScript`" $Hostname" `
                    -Wait -PassThru `
                    -RedirectStandardOutput $stdout `
                    -RedirectStandardError $stderr

                # Combine output
                $TerminalOutput =
                    (Get-Content $stdout -Raw -ErrorAction SilentlyContinue) +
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

                # ---------- UPTIME COLLECTION ----------
                try {
                    $os = Get-CimInstance Win32_OperatingSystem `
                          -ComputerName $Hostname `
                          -ErrorAction Stop

                    $span = (Get-Date) - $os.LastBootUpTime

                    $Uptime = "{0} days, {1} hours, {2} minutes" -f `
                        $span.Days,$span.Hours,$span.Minutes
                }
                catch {
                    $Uptime="Unavailable"
                }
            }
            catch {
                $TSResult="Failed"
                $ExecStatus="Execution error"
                $TerminalOutput=$_.Exception.Message
            }
        }

        # Work-notes ready summary
        $Summary = "Hostname: $Hostname`nIncident: $Incident`nRun Cycle: $RunCycle`n$ExecStatus"

        # Add entry into dashboard dataset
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

    # Save dashboard
    $master |
        Export-Excel $MasterDashboard `
            -WorksheetName Dashboard `
            -AutoSize `
            -BoldTopRow `
            -FreezeTopRow `
            -ClearSheet

    # Cleanup temp files
    Remove-Item $TempPath -Recurse -ErrorAction SilentlyContinue

    Write-Host "Automation completed successfully." -ForegroundColor Green
}
