# This function runs Stage 2 of the process.
# It reads the Hostnames file, pings each unique host one time,
# and then saves the online or offline result for every related row.
function Invoke-StagePingHosts {
    param(
        [string]$Choice,
        [ref]$RanSomething
    )

    # Run this stage only when the user picks option 2 or option 3.
    # Option 2 = ping only
    # Option 3 = run the main flow that includes pinging
    if ($Choice -in @("2","3")) {
        Write-Host "`n[STAGE 2] Pinging hosts..." -ForegroundColor Cyan

        # Stage 2 depends on the Hostnames file created by Stage 1.
        # If that file is missing, this stage cannot continue.
        if (!(Test-Path $global:HostnameFile)) {
            Write-Host "  [!] Run Option 1 first." -ForegroundColor Red

            # Mark the stage as handled, even though it stopped early.
            $RanSomething.Value = $true
            return
        }

        # Read all host rows from the Hostnames sheet.
        # One hostname can appear more than once because it may belong
        # to more than one incident or control.
        $hosts = Import-Excel $global:HostnameFile

        # This will store the final ping result rows.
        $pingResults = @()

        # Build one clean list of unique hostnames.
        # This avoids pinging the same host many times.
        $uniqueHosts = @(
            $hosts |
            Where-Object { $_.Hostname } |
            Select-Object -ExpandProperty Hostname -Unique |
            Sort-Object
        )

        # This lookup table stores one ping result per hostname.
        # Example: SERVER01 -> Online
        $pingLookup = @{}

        foreach ($hostName in $uniqueHosts) {
            Write-Host -NoNewline "  Pinging $hostName... "

            # Send one quick ping request.
            # Quiet returns only True or False.
            # SilentlyContinue hides ping errors on screen.
            $alive = Test-Connection $hostName -Count 1 -Quiet -ErrorAction SilentlyContinue

            if ($alive) {
                Write-Host "[Online]" -ForegroundColor Green

                # Save the host result in uppercase form for consistent matching later.
                $pingLookup[$hostName.ToUpper()] = "Online"
            }
            else {
                Write-Host "[Offline]" -ForegroundColor DarkGray

                # If ping does not reply, mark the host as offline.
                $pingLookup[$hostName.ToUpper()] = "Offline"
            }

            # Small pause between pings.
            # This helps avoid sending requests too fast.
            Start-Sleep -Milliseconds 300
        }

        foreach ($h in $hosts) {
            # Make the hostname key match the same cleaned format
            # used in the lookup table above.
            $hostKey = ([string]$h.Hostname).Trim().ToUpper()

            # If a host is missing from the lookup table for any reason,
            # treat it as Offline as a safe fallback.
            $PS = if ($pingLookup.ContainsKey($hostKey)) { $pingLookup[$hostKey] } else { "Offline" }

            # Rebuild each original row and attach the ping result.
            # This keeps Incident and ControlName linked to the host.
            $pingResults += [PSCustomObject]@{
                Incident    = $h.Incident
                Hostname    = $h.Hostname
                ControlName = $h.ControlName
                PingStatus  = $PS
            }
        }

        # Warning: This writes the PingResults sheet and clears the old sheet first.
        # Change carefully because this is the main output of Stage 2.
        $pingResults |
            Export-Excel $global:PingFile `
                -WorksheetName "PingResults" `
                -AutoSize `
                -ClearSheet `
                -BoldTopRow `
                -FreezeTopRow `
                -TableName "PingResultsTbl" `
                -TableStyle Medium2

        # Count how many result rows are Online and Offline.
        # These are row counts, not unique-host counts.
        $on  = @($pingResults | Where-Object { $_.PingStatus -eq "Online" }).Count
        $off = @($pingResults | Where-Object { $_.PingStatus -eq "Offline" }).Count

        Write-Host "  Done. Online: $on  Offline: $off" -ForegroundColor Green
        Write-Host "  [OK] Stage 2 complete." -ForegroundColor Green
        $RanSomething.Value = $true
    }
}
