# -----------------------------------------------
# Script Name: UpdateCycle.ps1
# Description: This script performs maintenance tasks on a remote computer,
#              checks update statuses, and triggers restart notification.
# Version: 4.3
#
# Created on: Sat 08/30/2025
# Updated on: Thu 05/07/2026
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

    function Invoke-SCCMCycle {
        param (
            [string]$CycleName,
            [string]$ScheduleId
        )

        try {
            Write-Host "Triggering: $CycleName"
            Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList $ScheduleId -ErrorAction Stop | Out-Null
            Write-Host "SUCCESS: $CycleName triggered."
        } catch {
            Write-Host "FAILED: $CycleName - $($_.Exception.Message)"
        }
    }

    # Step 1: Delete files older than 14 days in GroupPolicy\Machine
    # The script checks the GroupPolicy\Machine folder for files older than 14 days. If it finds any, it tries to delete them one by one. If none are found, it tells you. If the folder doesn’t exist, it reports that too.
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
    # The script asks SCCM to start a Software Update Scan Cycle so the machine checks for available updates from the management system.
    Write-Host "Step 2: Triggering Software Update Scan Cycle..."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"
    Write-Host "Software Update Scan Cycle triggered."

    # Step 3: Trigger Software Updates Deployment Evaluation Cycle
    # The script asks SCCM to start the Deployment Evaluation Cycle so the machine evaluates which deployed updates are required or applicable.
    Write-Host "Step 3: Triggering Software Updates Deployment Evaluation Cycle..."
    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"
    Write-Host "Software Updates Deployment Evaluation Cycle triggered."

    # Step 4: Attempt to delete SoftwareDistribution folder with retry logic
    # The script stops and disables the Windows Update service, then tries to remove the SoftwareDistribution folder. It keeps retrying up to 10 times if the folder is locked or not removed successfully.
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
    # After cleanup, the script turns the Windows Update service back on and starts it so update operations can continue normally.
    Write-Host "Step 5: Enabling and starting Windows Update service..."
    try {
        Set-Service -Name wuauserv -StartupType Automatic
        Start-Service wuauserv
        Write-Host "Windows Update service set to 'Automatic' and started."
    } catch {
        Write-Host "Failed to enable/start 'wuauserv': $($_.Exception.Message)"
    }

    # Step 6: Check Windows Update service status
    # The script displays the current status of the Windows Update service so you can confirm it is running properly.
    Write-Host "Step 6: Checking Windows Update service status..."
    Get-Service -Name wuauserv

    # Step 7: Display system uptime
    # The script checks when the computer last started and shows how long the system has been running in days, hours, and minutes.
    Write-Host "Step 7: Calculating system uptime..."
    try {
        $bootTime = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
        $uptimeSpan = (Get-Date) - $bootTime
        Write-Host ("System uptime: {0} days, {1} hours, {2} minutes" -f $uptimeSpan.Days, $uptimeSpan.Hours, $uptimeSpan.Minutes)
    } catch {
        Write-Host "Failed to calculate system uptime: $($_.Exception.Message)"
    }

    # Step 8: Trigger only available SCCM client cycles
# The script goes through only the SCCM client cycles available on this machine and triggers each one. This helps refresh policy, inventory, deployment evaluation, update scanning, and other supported client-side actions.
Write-Host "Step 8: Triggering available SCCM client cycles..."

$SCCMCycles = @(
    @{ Name = 'Application Deployment Evaluation Cycle';          Id = '{00000000-0000-0000-0000-000000000121}' },
    @{ Name = 'Discovery Data Collection Cycle';                  Id = '{00000000-0000-0000-0000-000000000003}' },
    @{ Name = 'Hardware Inventory Cycle';                         Id = '{00000000-0000-0000-0000-000000000001}' },
    @{ Name = 'Machine Policy Retrieval & Evaluation Cycle';      Id = '{00000000-0000-0000-0000-000000000021}' },
    @{ Name = 'Software Metering Usage Report Cycle';             Id = '{00000000-0000-0000-0000-000000000031}' },
    @{ Name = 'Software Updates Deployment Evaluation Cycle';     Id = '{00000000-0000-0000-0000-000000000114}' },
    @{ Name = 'Software Update Scan Cycle';                       Id = '{00000000-0000-0000-0000-000000000113}' },
    @{ Name = 'User Policy Retrieval & Evaluation Cycle';         Id = '{00000000-0000-0000-0000-000000000027}' },
    @{ Name = 'Windows Installer Source List Update Cycle';       Id = '{00000000-0000-0000-0000-000000000032}' }
)

foreach ($cycle in $SCCMCycles) {
    Invoke-SCCMCycle -CycleName $cycle.Name -ScheduleId $cycle.Id
    Start-Sleep -Seconds 1
}

Write-Host "All available SCCM client cycles processed."

} # End Invoke-Command ScriptBlock

# Close remote session safely
# The script closes the remote PowerShell session at the end so the connection is cleaned up properly.
if ($session) {
    Remove-PSSession $session
    Write-Host "Remote session closed."
}