# -----------------------------------------------
# Script Name: UpdateCyle.ps1
# Description: This script performs maintenance tasks on a remote computer
# Version: 4.0
# Created on: Sat 08/30/2025
# Author: Shahnavaz Shaikh
# -----------------------------------------------


# Set remote computer name
$remoteComputer = "$1"  # <-- Replace with your actual target computer name

# Step 1: Establish a remote session
$session = New-PSSession -ComputerName $remoteComputer

Invoke-Command -Session $session -ScriptBlock {
    Write-Host "Step 1: Checking for files older than 14 days in C:\Windows\System32\GroupPolicy\Machine..."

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

        # Check service status and stop if running
        $wuauserv = Get-Service -Name wuauserv -ErrorAction SilentlyContinue
        if ($wuauserv.Status -ne 'Stopped') {
            try {
                Stop-Service wuauserv -Force -ErrorAction Stop
                Write-Host "Service 'wuauserv' stopped successfully."
            } catch {
                Write-Host "Failed to stop 'wuauserv': $($_.Exception.Message)"
            }
        }

        # Check startup type and disable if necessary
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

    # Step 6: Check service status
    Write-Host "Step 6: Checking Windows Update service status..."
    Get-Service -Name wuauserv

    # Step 7: Display system uptime
Write-Host "Step 7: Calculating system uptime..."
try {
    $bootTime = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
    $uptimeSpan = (Get-Date) - $bootTime

    $days    = $uptimeSpan.Days
    $hours   = $uptimeSpan.Hours
    $minutes = $uptimeSpan.Minutes

    Write-Host "System uptime: $days days, $hours hours, $minutes minutes"
} catch {
    Write-Host "Failed to calculate system uptime: $($_.Exception.Message)"
}

}

# Step 8: Close remote session
Remove-PSSession $session
Write-Host "Remote session closed."
