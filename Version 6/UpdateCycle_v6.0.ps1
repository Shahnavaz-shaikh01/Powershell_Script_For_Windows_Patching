# -----------------------------------------------
# Script Name: NetworkUpdateAutomation.ps1
# Description: Pings hosts from Excel, logs status, and performs update cycle tasks remotely.
# Version: 6.0
# Date: 2025-09-30
# Author: Shahnavaz Shaikh (Updated by ChatGPT)
# -----------------------------------------------

# ========================== CONFIGURATION ==========================

# Input and base paths
$inputFile = "C:\Temp\WPF\Hostnames.xlsx"
$baseOutputDir = "C:\Temp\WPF"
$timestamp = Get-Date -Format "yyyy-MM-dd"
$outputDir = Join-Path -Path $baseOutputDir -ChildPath "Script_Output_$timestamp"
$logFile = Join-Path -Path $baseOutputDir -ChildPath "NetworkUpdateLog_$timestamp.txt"
$outputCsv = Join-Path -Path $baseOutputDir -ChildPath "Ping_Results_$timestamp.csv"

# Create output directory
if (-not (Test-Path -Path $outputDir)) {
    New-Item -ItemType Directory -Path $outputDir | Out-Null
}

# Initialize master log
"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Starting script..." | Out-File -FilePath $logFile

# ========================== EXCEL HOSTNAME LOAD ==========================

try {
    $excel = New-Object -ComObject Excel.Application
    $workbook = $excel.Workbooks.Open($inputFile)
    $worksheet = $workbook.Sheets.Item(1)
    $row = 2
    $results = @()
}
catch {
    "[$(Get-Date)] ERROR: Failed to open Excel file - $($_.Exception.Message)" | Out-File -Append $logFile
    exit 1
}

# ========================== MAIN LOOP ==========================

while ($worksheet.Cells.Item($row, 1).Text -ne "") {
    $hostname = $worksheet.Cells.Item($row, 1).Text.Trim()
    Write-Host "`nProcessing host: $hostname"
    $status = "Offline"
    $uptimeFormatted = "NA"
    $hostLogFile = Join-Path -Path $outputDir -ChildPath "$hostname"

    # ====================== PING HOST ======================
    try {
        if (Test-Connection -ComputerName $hostname -Count 1 -Quiet -ErrorAction Stop) {
            $status = "Online"
            Write-Host "$hostname is online."
        }
        else {
            Write-Host "$hostname is offline."
        }
    } catch {
        Write-Host "Ping failed for $hostname - $($_.Exception.Message)"
    }

    # Prepare individual log file
    $hostLogFile += "_status_$status.txt"
    "[$(Get-Date)] Host: $hostname | Status: $status" | Out-File -FilePath $hostLogFile

    # ====================== IF ONLINE, PERFORM TASKS ======================
    if ($status -eq "Online") {
        try {
            Write-Host "Attempting remote session to $hostname..."
            $session = New-PSSession -ComputerName $hostname -ErrorAction Stop

            Invoke-Command -Session $session -ScriptBlock {
                param($hostname)

                function Log {
                    param([string]$msg)
                    $logEntry = "[$(Get-Date -Format 'HH:mm:ss')] $msg"
                    Write-Host $logEntry
                    $logEntry
                }

                Log "Running maintenance tasks on $env:COMPUTERNAME..."

                # Step 1: Clean GroupPolicy Machine folder
                Log "Step 1: Cleaning GroupPolicy files older than 14 days..."
                $folderPath = "C:\Windows\System32\GroupPolicy\Machine"
                if (Test-Path $folderPath) {
                    $oldFiles = Get-ChildItem -Path $folderPath -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) }
                    foreach ($file in $oldFiles) {
                        try {
                            Remove-Item $file.FullName -Force
                            Log "Deleted file: $($file.FullName)"
                        } catch {
                            Log "Failed to delete file: $($file.FullName) - $($_.Exception.Message)"
                        }
                    }
                }

                # Step 2: Trigger software update scan cycle
                Log "Step 2: Triggering Software Update Scan Cycle..."
                Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"

                # Step 3: Trigger deployment evaluation cycle
                Log "Step 3: Triggering Deployment Evaluation Cycle..."
                Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"

                # Step 4: Attempt delete of SoftwareDistribution
                $swDistPath = "C:\Windows\SoftwareDistribution"
                $maxRetries = 5
                $folderDeleted = $false
                $retry = 0

                do {
                    Log "Attempt $($retry + 1): Stop 'wuauserv' and delete SoftwareDistribution folder..."
                    try {
                        Stop-Service wuauserv -Force -ErrorAction SilentlyContinue
                        Set-Service -Name wuauserv -StartupType Disabled
                        Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction Stop
                        Start-Sleep -Seconds 2
                        $folderDeleted = -not (Test-Path $swDistPath)
                    } catch {
                        Log "Failed attempt $($retry + 1): $($_.Exception.Message)"
                    }
                    $retry++
                    Start-Sleep -Seconds 2
                } until ($folderDeleted -or $retry -ge $maxRetries)

                if ($folderDeleted) {
                    Log "SoftwareDistribution folder deleted successfully."
                } else {
                    Log "Failed to delete SoftwareDistribution folder after $maxRetries attempts."
                }

                # Step 5: Re-enable and start Windows Update service
                Log "Step 5: Restarting Windows Update service..."
                try {
                    Set-Service -Name wuauserv -StartupType Automatic
                    Start-Service -Name wuauserv
                    Log "Windows Update service restarted."
                } catch {
                    Log "Failed to restart 'wuauserv': $($_.Exception.Message)"
                }

                # Step 6: Display service status
                Log "Step 6: Checking 'wuauserv' status..."
                $svc = Get-Service -Name wuauserv
                Log "Service status: $($svc.Status)"

                # Step 7: Uptime
                $bootTime = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
                $uptime = (Get-Date) - $bootTime
                $formatted = "{0} days, {1} hours, {2} minutes" -f $uptime.Days, $uptime.Hours, $uptime.Minutes
                Log "System uptime: $formatted"
            } -ArgumentList $hostname | Tee-Object -FilePath $hostLogFile -Append

            Remove-PSSession $session
            "[$(Get-Date)] SUCCESS: Completed tasks on $hostname" | Out-File -Append $logFile
        }
        catch {
            "[$(Get-Date)] ERROR: Remote session failed for $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
            "Remote session failed: $($_.Exception.Message)" | Out-File -Append $hostLogFile
        }

        # Get local uptime (if session failed, fallback)
        try {
            $uptime = (Get-CimInstance -ComputerName $hostname -Class Win32_OperatingSystem).LastBootUpTime
            $uptimeFormatted = (Get-Date) - $uptime
            $uptimeFormatted = "{0} days, {1} hours, {2} minutes" -f $uptimeFormatted.Days, $uptimeFormatted.Hours, $uptimeFormatted.Minutes
        } catch {
            $uptimeFormatted = "NA"
        }
    } else {
        "Host is offline. Skipping maintenance tasks." | Out-File -Append $hostLogFile
        "[$(Get-Date)] INFO: Skipping $hostname (Offline)" | Out-File -Append $logFile
    }

    # Collect result for CSV
    $results += [PSCustomObject]@{
        Hostname = $hostname
        Status   = $status
        Uptime   = $uptimeFormatted
    }

    $row++
}

# Cleanup Excel COM
$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
"[$(Get-Date)] Excel closed successfully." | Out-File -Append $logFile

