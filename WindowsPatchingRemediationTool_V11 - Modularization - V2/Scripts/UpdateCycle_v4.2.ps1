# -----------------------------------------------
# Script Name: UpdateCycle.ps1
# Description: This script performs maintenance tasks on a remote computer,
#              checks update statuses, and triggers restart notification.
# Version: 4.2 

# Created on: Sat 08/30/2025
# Author: Shahnavaz Shaikh
# -----------------------------------------------

param (
    [string]$RemoteComputer
)

# Support positional argument if -RemoteComputer not provided
if (-not $RemoteComputer -and $args.Count -ge 1) {
    $RemoteComputer = $args[0]
}

# Validate input 
# The script checks if you gave a computer name. If you didn’t, it shows an error and tells you how to use the script. Then it stops running so it doesn’t continue without the needed info.

if ([string]::IsNullOrWhiteSpace($RemoteComputer)) {
    Write-Host "ERROR: No computer name provided."
    Write-Host "Usage examples:"
    Write-Host "  .\UpdateCycle.ps1 PC123"
    Write-Host "  .\UpdateCycle.ps1 -RemoteComputer PC123"
    exit 1
}

Write-Host "Target Computer: $RemoteComputer"

# Try creating a remote session with error handling
# The script tries to open a remote connection to the computer. If it works, great — it moves on. If it doesn’t work (like if the computer is off or unreachable), it shows an error message and stops running.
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
        $oldFiles = Get-ChildItem -Path $folderPath -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) }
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
    $swDistPath = "C:\Windows\SoftwareDistribution"
    $maxRetries = 10
    $retryCount = 0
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

        # Attempt to delete SoftwareDistribution folder
        Write-Host "Attempting to delete: $swDistPath"
        try {
            Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction Stop
            Start-Sleep -Seconds 2
            $folderDeleted = -not (Test-Path $swDistPath)
            if ($folderDeleted) {
                Write-Host "SoftwareDistribution folder deleted successfully."
            } else {
                Write-Host "SoftwareDistribution folder still exists. Retrying..."
            }
        } catch {
            Write-Host "Error deleting SoftwareDistribution folder: $($_.Exception.Message)"
            $folderDeleted = $false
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
    Get-Service -Name wuauserv

    # Step 7: Display system uptime
    Write-Host "Step 7: Calculating system uptime..."
    try {
        $bootTime = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
        $uptimeSpan = (Get-Date) - $bootTime
        Write-Host ("System uptime: {0} days, {1} hours, {2} minutes" -f $uptimeSpan.Days, $uptimeSpan.Hours, $uptimeSpan.Minutes)
    } catch {
        Write-Host "Failed to calculate system uptime: $($_.Exception.Message)"
    }

} # End Invoke-Command ScriptBlock

# Close remote session safely
if ($session) {
    Remove-PSSession $session
    Write-Host "Remote session closed."
}
