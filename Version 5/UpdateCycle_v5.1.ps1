# -----------------------------------------------
# Script Name: NetworkUpdateAutomation.ps1
# Description: Pings hosts from Excel, logs status, and performs update cycle tasks remotely.
# Version: 5.1
# Date: 05-09-2025
# Author: Shahnavaz Shaikh
# -----------------------------------------------
# Updates in v5.1:
# - Added detailed logging for each step of the remote maintenance tasks.
# - Improved error handling and reporting.
# - Added retry mechanism for deleting SoftwareDistribution folder. 
# - Ensured Windows Update service is properly managed during the process.
# - Added uptime in the output CSV.
# - Saves output files in save directory.
# -----------------------------------------------



# Define file paths
$inputFile = "C:\Temp\WPF\Hostnames.xlsx"
$outputFile = "C:\Temp\WPF\PingResults.csv" # This will create a new CSV file with current date and time in its name.
$logFile = "C:\Temp\WPF\NetworkUpdateLog.txt" # This will create a new log file with current date and time in its name.

# Initialize log
"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Starting script..." | Out-File -FilePath $logFile

# Create Excel COM object and read hostnames
try {
    $excel = New-Object -ComObject Excel.Application # This line creates an Excel COM object (Opens Excel application in the background)
    $workbook = $excel.Workbooks.Open($inputFile) # This line opens the specified Excel file
    $worksheet = $workbook.Sheets.Item(1) # This line selects the first worksheet in the workbook
    $row = 2 # Assuming the first row contains headers (Neglecting the first row) This line will be used to keep the track of the current row number.
    $results = @() # This line stores the results of script like which host is online or offline.

    while ($worksheet.Cells.Item($row, 1).Text -ne "") { # While loop that runs as long as there is a hostname in the first column of the current row.
        $hostname = $worksheet.Cells.Item($row, 1).Text.Trim() # Reads the hostname from current excel cell and trims any leading or trailling spaces just in case.
        Write-Host "`nPinging $hostname..." # Prints a message to console indicating which hostname is being pinged. "'n" is used to add a new line before the message for better readability.
        
        # Ping the hostname and if the ping is successful, mark it as "Online", otherwise "Offline".
        try {
            $ping = Test-Connection -ComputerName $hostname -Count 1 -Quiet -ErrorAction Stop
            $status = if ($ping) { "Online" } else { "Offline" }
       
            # If the ping fails (e.g., host is unreachable), it catches the error and marks the status as "Offline".
        } catch {
            $status = "Offline"
            "[$(Get-Date)] ERROR: Failed to ping $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
        }

        if ($status -eq "Online") {
            # Get boot time and calculate uptime
            $bootTime = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
            $uptime = (Get-Date) - $bootTime

            # Format as "X days, Y hours, Z minutes"
            $uptimeFormatted = "{0} days, {1} hours, {2} minutes" -f $uptime.Days, $uptime.Hours, $uptime.Minutes
        } else {
            $uptimeFormatted = "NA"
        }

        # Log the result
        $results += [PSCustomObject]@{
            Hostname = $hostname
            Status   = $status
            Uptime   = $uptimeFormatted
        }



        # If online, try remote session and run maintenance tasks
if ($status -eq "Online") {
    Write-Host "Attempting to create remote session to $hostname..."
    try {
        $session = New-PSSession -ComputerName $hostname -ErrorAction Stop

        # Execute remote commands
        Invoke-Command -Session $session -ScriptBlock {
            Write-Host "[$env:COMPUTERNAME] Running maintenance tasks..."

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
                    
            # Step 3: Trigger Deployment Evaluation Cycle
            Write-Host "Step 3: Triggering Software Updates Deployment Evaluation Cycle..."
            Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"
            Write-Host "Software Updates Deployment Evaluation Cycle triggered."

            # Step 4: Attempt to delete SoftwareDistribution
            $swDistPath = "C:\Windows\SoftwareDistribution"
            $maxRetries = 5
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

            # Step 5: Restart Windows Update service
            Write-Host "Step 5: Enabling and starting Windows Update service..."
            try {
                Set-Service -Name wuauserv -StartupType Automatic
                Start-Service wuauserv
                Write-Host "Windows Update service set to 'Automatic' and started."
            } catch {
                Write-Host "Failed to enable/start 'wuauserv': $($_.Exception.Message)"
            }
                    
            # Step 6: Display service status
            Write-Host "Step 6: Checking Windows Update service status..."
            Get-Service -Name wuauserv

            # Step 7: Display system uptime
            $bootTime = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
            $uptime = (Get-Date) - $bootTime
            Write-Host ("System uptime: {0} days, {1} hours, {2} minutes" -f $uptime.Days, $uptime.Hours, $uptime.Minutes)
        }

        # Cleanup session
        Remove-PSSession $session
        "[$(Get-Date)] SUCCESS: Maintenance tasks completed on $hostname" | Out-File -Append $logFile
    } catch {
        "[$(Get-Date)] ERROR: Remote session failed for $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
    }
} else {
    "[$(Get-Date)] INFO: Skipping maintenance tasks for offline host $hostname" | Out-File -Append $logFile
}

        $row++
    }

    # Close Excel
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    "[$(Get-Date)] Excel closed successfully." | Out-File -Append $logFile
} catch {
    "[$(Get-Date)] ERROR: Excel processing failed - $($_.Exception.Message)" | Out-File -Append $logFile
    Write-Host "ERROR: Failed to read Excel file."
    exit 1
}

# Export results to CSV
try {
    $results | Export-Csv -Path $outputFile -NoTypeInformation
    Write-Host "`n Ping results exported to $outputFile"
    "[$(Get-Date)] Ping results saved to CSV." | Out-File -Append $logFile
} catch {
    Write-Host "ERROR: Failed to export results."
    "[$(Get-Date)] ERROR: Failed to export to CSV - $($_.Exception.Message)" | Out-File -Append $logFile
}

Write-Host "`nScript completed. Check log at $logFile"
"[$(Get-Date)] Script completed." | Out-File -Append $logFile
