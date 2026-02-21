# -----------------------------------------------
# Script Name: UpdateCycle_v4.2_Enhanced.ps1
# Description: Enhanced with log collection and transfer
# Version: 4.3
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
    Write-Host "  .UpdateCycle_v4.2_Enhanced.ps1 PC123"
    Write-Host "  .UpdateCycle_v4.2_Enhanced.ps1 -RemoteComputer PC123"
    exit 1
}

Write-Host "`nTarget Computer: $RemoteComputer`n"

# Create remote session with error handling
try {
    Write-Host "Attempting to create remote session to $RemoteComputer...`n"
    $session = New-PSSession -ComputerName $RemoteComputer -ErrorAction Stop
} catch {
    Write-Host "Failed to connect to $RemoteComputer"
    Write-Host "Details: $($_.Exception.Message)`n"
    exit 1
}

# Define local log destination
$localLogFolder = "C:TempLogs"
if (-not (Test-Path $localLogFolder)) {
    New-Item -Path $localLogFolder -ItemType Directory | Out-Null
}

# Run remote commands
Invoke-Command -Session $session -ScriptBlock {

    # Step 1: Delete files older than 14 days in GroupPolicyMachine
    Write-Host "Step 1: Cleaning up old GroupPolicy files..."
    $folderPath = "C:WindowsSystem32GroupPolicyMachine"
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
            Write-Host "No files older than 14 days found in GroupPolicyMachine."
        }
    } else {
        Write-Host "Folder does not exist: $folderPath"
    }

    Write-Host ""

    # Step 2: Trigger Software Update Scan Cycle
    Write-Host "Step 2: Triggering Software Update Scan Cycle..."
    Invoke-WmiMethod -Namespace rootccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"
    Write-Host "Software Update Scan Cycle triggered.`n"

    # Step 3: Trigger Software Updates Deployment Evaluation Cycle
    Write-Host "Step 3: Triggering Software Updates Deployment Evaluation Cycle..."
    Invoke-WmiMethod -Namespace rootccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"
    Write-Host "Software Updates Deployment Evaluation Cycle triggered.`n"

    # Step 4: Wait for cycles to complete (sleep)
    Write-Host "Waiting 60 seconds for log flush and cycle completion...`n"
    Start-Sleep -Seconds 60

    # Step 5: Attempt to delete SoftwareDistribution folder with retry logic
    $swDistPath = "C:WindowsSoftwareDistribution"
    $maxRetries = 10
    $retryCount = 0
    $folderDeleted = $false

    do {
        Write-Host "Step 5: Attempt #$($retryCount + 1) to stop and disable Windows Update service, then delete SoftwareDistribution folder..."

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

    Write-Host ""

    # Step 6: Re-enable and start Windows Update service
    Write-Host "Step 6: Enabling and starting Windows Update service..."
    try {
        Set-Service -Name wuauserv -StartupType Automatic
        Start-Service wuauserv
        Write-Host "Windows Update service set to 'Automatic' and started.`n"
    } catch {
        Write-Host "Failed to enable/start 'wuauserv': $($_.Exception.Message)"
    }

    # Step 7: Check Windows Update service status
    Write-Host "Step 7: Checking Windows Update service status..."
    Get-Service -Name wuauserv | Format-Table -AutoSize
    Write-Host ""

    # Step 8: Display system uptime
    Write-Host "Step 8: Calculating system uptime..."
    try {
        $bootTime = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
        $uptimeSpan = (Get-Date) - $bootTime
        Write-Host ("System uptime: {0} days, {1} hours, {2} minutes" -f $uptimeSpan.Days, $uptimeSpan.Hours, $uptimeSpan.Minutes)
    } catch {
        Write-Host "Failed to calculate system uptime: $($_.Exception.Message)"
    }

    Write-Host ""

    # Step 9: Collect logs and compress them
    Write-Host "Step 9: Collecting update logs and compressing..."
    $logPath = "C:WindowsCCMLogs"
    $logs = @("WUAHandler.log", "UpdatesDeployment.log", "UpdatesHandler.log", "CAS.log", "DataTransferService.log", "LocationServices.log")
    $existingLogs = $logs | Where-Object { Test-Path (Join-Path $logPath $_) }

    $tempZipPath = "C:Temp"
    if (-not (Test-Path $tempZipPath)) {
        New-Item -Path $tempZipPath -ItemType Directory | Out-Null
    }

    $hostname = $env:COMPUTERNAME
    $zipFile = Join-Path $tempZipPath ("${hostname}_log.zip")

    if (Test-Path $zipFile) {
        Remove-Item -Path $zipFile -Force
    }

    if ($existingLogs.Count -gt 0) {
        Compress-Archive -Path ($existingLogs | ForEach-Object { Join-Path $logPath $_ }) -DestinationPath $zipFile
        Write-Host "Logs compressed into $zipFile`n"
    } else {
        Write-Host "No logs found to compress.`n"
    }

    # Return the zip file path for Copy-Item on local side
    $zipFile

} -OutVariable remoteZipPath | Out-Null

# Copy compressed logs to local folder
$localZipPath = Join-Path $localLogFolder ("${RemoteComputer}_log.zip")
Copy-Item -FromSession $session -Path $remoteZipPath[0] -Destination $localZipPath -Force
Write-Host "Logs copied to local folder: $localZipPath`n"

# Clean up remote zip file
Invoke-Command -Session $session -ScriptBlock {
    param($zip)
    if (Test-Path $zip) {
        Remove-Item $zip -Force
        Write-Host "Remote zip file removed.`n"
    }
} -ArgumentList $remoteZipPath[0]

# Close remote session
if ($session) {
    Remove-PSSession $session
    Write-Host "Remote session closed."
}
