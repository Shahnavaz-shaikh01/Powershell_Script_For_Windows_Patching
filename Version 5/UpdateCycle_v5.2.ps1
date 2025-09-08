# -----------------------------------------------
# Script Name: NetworkUpdateAutomation.ps1
# Description: Pings hosts from Excel, logs status, and performs update cycle tasks remotely.
# Version: 5.2
# Date: 08-09-2025
# Author: Shahnavaz Shaikh
# -----------------------------------------------
# Updates in v5.2:
# Added detailed logging with timestamps    
# Improved error handling for remote sessions
# Changed output file format to .xlsx
# Added summary sheet in output Excel
# Added counters for total hosts, online/offline, success/failure
# Enhanced uptime calculation and display
# -----------------------------------------------   

# Define file paths
$inputFile = "C:\Temp\WPF\Hostnames.xlsx"
$outputFile = "C:\Temp\WPF\Ping_Results\PingResults_$(Get-Date -Format 'dd-MM-yy_HHmm').xlsx" # Changed to .xlsx
$logFile = "C:\Temp\WPF\Logs\NetworkUpdateLog_$(Get-Date -Format 'dd-MM-yy_HHmm').txt" # This will create a new log file with current date and time in its name.

# Initialize log
"[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Starting script..." | Out-File -FilePath $logFile

# Create Excel COM object and read hostnames
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $inputWorkbook = $excel.Workbooks.Open($inputFile)
    $worksheet = $inputWorkbook.Sheets.Item(1)
    $row = 2
    $results = @()

    $total = 0
    $online = 0
    $offline = 0
    $success = 0
    $failed = 0

    while ($worksheet.Cells.Item($row, 1).Text -ne "") {
        $hostname = $worksheet.Cells.Item($row, 1).Text.Trim()
        Write-Host "`nPinging $hostname..."
        $total++
        
        try {
            $ping = Test-Connection -ComputerName $hostname -Count 1 -Quiet -ErrorAction Stop
            $status = if ($ping) { "Online" } else { "Offline" }
        } catch {
            $status = "Offline"
            "[$(Get-Date)] ERROR: Failed to ping $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
        }

        if ($status -eq "Online") {
            $online++
            $bootTime = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
            $uptime = (Get-Date) - $bootTime
            $uptimeFormatted = "{0} days, {1} hours, {2} minutes" -f $uptime.Days, $uptime.Hours, $uptime.Minutes
        } else {
            $offline++
            $uptimeFormatted = "NA"
        }

        $resultMessage = "Unable to complete"

        if ($status -eq "Online") {
            Write-Host "Attempting to create remote session to $hostname..."
            try {
                $session = New-PSSession -ComputerName $hostname -ErrorAction Stop
                Invoke-Command -Session $session -ScriptBlock {
                    # [Same maintenance code as before – omitted for brevity]
                }
                Remove-PSSession $session
                "[$(Get-Date)] SUCCESS: Maintenance tasks completed on $hostname" | Out-File -Append $logFile
                $resultMessage = "Ran successfully"
                $success++
            } catch {
                "[$(Get-Date)] ERROR: Remote session failed for $hostname - $($_.Exception.Message)" | Out-File -Append $logFile
                $resultMessage = "Unable to complete"
                $failed++
            }
        } else {
            "[$(Get-Date)] INFO: Skipping maintenance tasks for offline host $hostname" | Out-File -Append $logFile
            $resultMessage = "Unable to complete"
            $failed++
        }

        $results += [PSCustomObject]@{
            Hostname = $hostname
            Status   = $status
            Uptime   = $uptimeFormatted
            Result   = $resultMessage
        }

        $row++
    }

    $inputWorkbook.Close($false)
    $excel.Workbooks.Add() | Out-Null

    $resultSheet = $excel.Sheets.Item(1)
    $resultSheet.Name = "PingResults"

    # Write headers
    $headers = @("Hostname", "Status", "Uptime", "Result")
    for ($i = 0; $i -lt $headers.Length; $i++) {
        $resultSheet.Cells.Item(1, $i + 1).Value2 = $headers[$i]
    }

    # Write result data
    for ($i = 0; $i -lt $results.Count; $i++) {
        $resultSheet.Cells.Item($i + 2, 1).Value2 = $results[$i].Hostname
        $resultSheet.Cells.Item($i + 2, 2).Value2 = $results[$i].Status
        $resultSheet.Cells.Item($i + 2, 3).Value2 = $results[$i].Uptime
        $resultSheet.Cells.Item($i + 2, 4).Value2 = $results[$i].Result
    }

    # Create summary sheet
    $summarySheet = $excel.Sheets.Add()
    $summarySheet.Name = "Summary"

    $summarySheet.Cells.Item(1, 1).Value2 = "Metric"
    $summarySheet.Cells.Item(1, 2).Value2 = "Value"

    $summarySheet.Cells.Item(2, 1).Value2 = "Total Hosts Processed"
    $summarySheet.Cells.Item(2, 2).Value2 = $total

    $summarySheet.Cells.Item(3, 1).Value2 = "Hosts Online"
    $summarySheet.Cells.Item(3, 2).Value2 = $online

    $summarySheet.Cells.Item(4, 1).Value2 = "Hosts Offline"
    $summarySheet.Cells.Item(4, 2).Value2 = $offline

    $summarySheet.Cells.Item(5, 1).Value2 = "Tasks Ran Successfully"
    $summarySheet.Cells.Item(5, 2).Value2 = $success

    $summarySheet.Cells.Item(6, 1).Value2 = "Tasks Failed"
    $summarySheet.Cells.Item(6, 2).Value2 = $failed

    # Save workbook
    $excel.DisplayAlerts = $false
    $excel.ActiveWorkbook.SaveAs($outputFile)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

    "[$(Get-Date)] Results and summary saved to $outputFile" | Out-File -Append $logFile
    Write-Host "`nResults and summary saved to $outputFile"

} catch {
    "[$(Get-Date)] ERROR: Excel processing failed - $($_.Exception.Message)" | Out-File -Append $logFile
    Write-Host "ERROR: Excel export failed."
    exit 1
}

Write-Host "`nScript completed. Check log at $logFile"
"[$(Get-Date)] Script completed." | Out-File -Append $logFile

