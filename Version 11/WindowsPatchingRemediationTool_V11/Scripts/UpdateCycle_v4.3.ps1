# -----------------------------------------------
# Script Name: WinPatchCycle.ps1
# Description: Performs Windows Update cache maintenance on a remote endpoint.
#              Clears GroupPolicy stale files, triggers SCCM evaluation cycles,
#              wipes the SoftwareDistribution cache, restores the Windows Update
#              service, then re-triggers SCCM cycles on the clean state.
# Version: 4.3
# Created on: Sat 08/30/2025
# Author: Shahnavaz Shaikh
# Updated: 2026
#   - Two-phase SoftwareDistribution delete: tries clean first, falls back to
#     SilentlyContinue if OS-locked files block the initial attempt.
#   - Success check changed from root folder to Download + DataStore subfolders.
#   - Added Step 8: re-trigger SCCM cycles after cache is clean so SCCM
#     immediately re-evaluates compliance on the fresh state.
#   - Suppressed WMI object dump on cycle triggers (| Out-Null) -- removed
#     per operator preference, raw output retained for visibility.
# -----------------------------------------------

param (
    [string]$RemoteComputer
)

# Support positional argument if -RemoteComputer not provided
if (-not $RemoteComputer -and $args.Count -ge 1) {
    $RemoteComputer = $args[0]
}

# Validate input
if ([string]::IsNullOrWhiteSpace($RemoteComputer)) {
    Write-Host "ERROR: No computer name provided."
    Write-Host "Usage examples:"
    Write-Host "  .\WinPatchCycle.ps1 PC123"
    Write-Host "  .\WinPatchCycle.ps1 -RemoteComputer PC123"
    exit 1
}

Write-Host "Target Computer: $RemoteComputer"

# Try creating a remote session with error handling
try {
    Write-Host "Attempting to create remote session to $RemoteComputer..."
    $session = New-PSSession -ComputerName $RemoteComputer -ErrorAction Stop
} catch {
    Write-Host "Failed to connect to $RemoteComputer"
    Write-Host "Details: $($_.Exception.Message)"
    exit 1
}

# Execute remote commands
Invoke-Command -Session $session -ScriptBlock {

    # Step 1: Delete files older than 14 days in GroupPolicy\Machine
    Write-Host "Step 1: Cleaning up old GroupPolicy files..."
    $folderPath = "C:\Windows\System32\GroupPolicy\Machine"
    if (Test-Path $folderPath) {
        $oldFiles = Get-ChildItem -Path $folderPath -File |
                    Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) }
        if ($oldFiles.Count -gt 0) {
            foreach ($file in $oldFiles) {
                try {
                    Remove-Item $file.FullName -Force
                    Write-Host "Deleted file: $($file.FullName)"
                } catch {
                    Write-Host "Failed to delete file: $($file.FullName) - $($_.Exception.Message)"
                }
            }
        } else {
            Write-Host "No files older than 14 days found in GroupPolicy\Machine."
        }
    } else {
        Write-Host "Folder does not exist: $folderPath"
    }

    # Step 2: Trigger Software Update Scan Cycle
    Write-Host "Step 2: Triggering Software Update Scan Cycle..."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"
    Write-Host "Software Update Scan Cycle triggered."

    # Step 3: Trigger Software Updates Deployment Evaluation Cycle
    Write-Host "Step 3: Triggering Software Updates Deployment Evaluation Cycle..."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"
    Write-Host "Software Updates Deployment Evaluation Cycle triggered."

    # Step 4: Attempt to delete SoftwareDistribution folder with retry logic
    # Two-phase delete:
    #   Phase 1 -- Standard delete with ErrorAction Stop. Works on most machines.
    #   Phase 2 -- Falls back to SilentlyContinue only if Phase 1 hits a locked
    #              file (e.g. ad-selection-attestations.dat on Windows 11).
    #              Locked files in the root are not part of the update cache and
    #              do not affect patching. Success is confirmed by checking that
    #              the Download and DataStore subfolders are gone -- not the root.
    $swDistPath    = "C:\Windows\SoftwareDistribution"
    $maxRetries    = 10
    $retryCount    = 0
    $folderDeleted = $false

    do {
        Write-Host "Step 4: Attempt #$($retryCount + 1) to stop and disable Windows Update service, then delete SoftwareDistribution folder..."

        # Stop Windows Update service if running
        $wuauserv = Get-Service -Name wuauserv -ErrorAction SilentlyContinue
        if ($wuauserv.Status -ne 'Stopped') {
            try {
                Stop-Service wuauserv -Force -ErrorAction Stop
                Write-Host "Service 'wuauserv' stopped successfully."
            } catch {
                Write-Host "Failed to stop 'wuauserv': $($_.Exception.Message)"
            }
        }

        # Disable Windows Update service startup type if needed
        if ($wuauserv.StartType -ne 'Disabled') {
            try {
                Set-Service -Name wuauserv -StartupType Disabled
                Write-Host "Service 'wuauserv' disabled."
            } catch {
                Write-Host "Failed to disable 'wuauserv': $($_.Exception.Message)"
            }
        }

        Write-Host "Attempting to delete: $swDistPath"

        # Phase 1 -- clean delete
        $phase1Success = $false
        try {
            Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction Stop
            $phase1Success = $true
            Write-Host "  Phase 1 delete completed cleanly."
        } catch {
            Write-Host "  Phase 1 encountered a locked file: $($_.Exception.Message)"
            Write-Host "  Switching to Phase 2 -- continuing past locked files..."
            Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction SilentlyContinue
        }

        Start-Sleep -Seconds 2

        # Check whether the two critical subfolders are gone
        $downloadGone  = -not (Test-Path "$swDistPath\Download")
        $dataStoreGone = -not (Test-Path "$swDistPath\DataStore")
        $folderDeleted = $downloadGone -and $dataStoreGone

        if ($folderDeleted) {
            Write-Host "SoftwareDistribution folder deleted successfully."
        } else {
            if (-not $downloadGone)  { Write-Host "  Download subfolder still present. Retrying..." }
            if (-not $dataStoreGone) { Write-Host "  DataStore subfolder still present. Retrying..." }
        }

        $retryCount++
        Start-Sleep -Seconds 2

    } until ($folderDeleted -or $retryCount -ge $maxRetries)

    if (-not $folderDeleted) {
        Write-Host "ERROR: Failed to delete SoftwareDistribution folder after $maxRetries attempts."
    }

    # Step 5: Re-enable and start Windows Update service
    Write-Host "Step 5: Enabling and starting Windows Update service..."
    try {
        Set-Service -Name wuauserv -StartupType Automatic
        Start-Service wuauserv
        Write-Host "Windows Update service set to 'Automatic' and started."
    } catch {
        Write-Host "Failed to enable/start 'wuauserv': $($_.Exception.Message)"
    }

    # Step 6: Check Windows Update service status
    Write-Host "Step 6: Checking Windows Update service status..."
    Get-Service -Name wuauserv | Select-Object Status, Name, DisplayName | Format-Table -AutoSize

    # Step 7: Display system uptime
    Write-Host "Step 7: Calculating system uptime..."
    try {
        $bootTime   = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
        $uptimeSpan = (Get-Date) - $bootTime
        Write-Host ("System uptime: {0} days, {1} hours, {2} minutes" -f $uptimeSpan.Days, $uptimeSpan.Hours, $uptimeSpan.Minutes)
    } catch {
        Write-Host "Failed to calculate system uptime: $($_.Exception.Message)"
    }

    # Step 8: Re-trigger SCCM cycles now that the cache is clean.
    # Steps 2-3 fired before the wipe as a pre-clean signal. Now that
    # SoftwareDistribution is cleared and wuauserv has restarted, SCCM
    # needs to be told to re-scan so it picks up the fresh state and
    # immediately begins a new compliance evaluation.
    Write-Host "Step 8: Re-triggering SCCM cycles on clean cache..."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}" | Out-Null
    Write-Host "Software Update Scan Cycle re-triggered."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}" | Out-Null
    Write-Host "Software Updates Deployment Evaluation Cycle re-triggered."

} # End Invoke-Command ScriptBlock

# Close remote session safely
if ($session) {
    Remove-PSSession $session
    Write-Host "Remote session closed."
}
