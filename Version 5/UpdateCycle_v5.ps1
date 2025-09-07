# -----------------------------------------------
# Script Name: NetworkUpdateAutomation.ps1
# Description: Pings hosts from Excel, logs status, and performs update cycle tasks remotely.
# Version: 5.0
# Author: Shahnavaz Shaikh
# -----------------------------------------------

# Define file paths
$inputFile = "C:\Temp\WPF\Hostnames.xlsx"
$outputFile = "C:\Temp\WPF\PingResults.csv"
$logFile = "C:\Temp\WPF\NetworkUpdateLog.txt"

# Initialize log
"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Starting script..." | Out-File -FilePath $logFile

# Create Excel COM object and read hostnames
try {
    $excel = New-Object -ComObject Excel.Application
    $workbook = $excel.Workbooks.Open($inputFile)
    $worksheet = $workbook.Sheets.Item(1)
    $row = 2
    $results = @()

    while ($worksheet.Cells.Item($row, 1).Text -ne "") {
        $hostname = $worksheet.Cells.Item($row, 1).Text.Trim()
        Write-Host "`nPinging $hostname..."
        try {
            $ping = Test-Connection -ComputerName $hostname -Count 1 -Quiet -ErrorAction Stop
            $status = if ($ping) { "Online" } else { "Offline" }
        } catch {
            $status = "Offline"
            "[$(Get-Date)] ERROR: Failed to ping $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
        }

        $results += [PSCustomObject]@{
            Hostname = $hostname
            Status   = $status
        }

        # If online, try remote session and run maintenance tasks
        if ($status -eq "Online") {
            Write-Host "Attempting remote session to $hostname..."
            try {
                $session = New-PSSession -ComputerName $hostname -ErrorAction Stop

                Invoke-Command -Session $session -ScriptBlock {
                    Write-Host "[$env:COMPUTERNAME] Running maintenance tasks..."

                    # Step 1: Cleanup old files
                    $folderPath = "C:\Windows\System32\GroupPolicy\Machine"
                    if (Test-Path $folderPath) {
                        $oldFiles = Get-ChildItem -Path $folderPath -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) }
                        foreach ($file in $oldFiles) {
                            try {
                                Remove-Item $file.FullName -Force
                            } catch {}
                        }
                    }

                    # Step 2: Trigger Software Update Scan Cycle
                    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"

                    # Step 3: Trigger Deployment Evaluation Cycle
                    Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"

                    # Step 4: Attempt to delete SoftwareDistribution
                    $swDistPath = "C:\Windows\SoftwareDistribution"
                    $maxRetries = 5
                    $retry = 0
                    $deleted = $false

                    do {
                        try {
                            Stop-Service -Name wuauserv -Force -ErrorAction SilentlyContinue
                            Set-Service -Name wuauserv -StartupType Disabled -ErrorAction SilentlyContinue
                            Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction Stop
                            Start-Sleep -Seconds 2
                            $deleted = -not (Test-Path $swDistPath)
                        } catch {
                            Start-Sleep -Seconds 2
                        }
                        $retry++
                    } until ($deleted -or $retry -ge $maxRetries)

                    # Step 5: Restart Windows Update service
                    Set-Service -Name wuauserv -StartupType Automatic
                    Start-Service -Name wuauserv

                    # Step 6: Display service status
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
    Write-Host "`n✅ Ping results exported to $outputFile"
    "[$(Get-Date)] Ping results saved to CSV." | Out-File -Append $logFile
} catch {
    Write-Host "ERROR: Failed to export results."
    "[$(Get-Date)] ERROR: Failed to export to CSV - $($_.Exception.Message)" | Out-File -Append $logFile
}

Write-Host "`n🎉 Script completed. Check log at $logFile"
"[$(Get-Date)] Script completed." | Out-File -Append $logFile
