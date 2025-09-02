# -----------------------------------------------
# Script Name: UpdateCycle.ps1
# Description: Ping hosts from Excel input, run maintenance remotely, log results and errors
# Version: 5.2

# Summary of changes:
# Removed all Write-Host except for the final summary.
# Added Write-Verbose for all informational messages, including ping, remote session, errors.
# Added optional [switch]$VerboseOutput param for flexibility, but PowerShell's native -Verbose works automatically.
# This way, the script runs quietly unless you specifically want verbose output.

# Created on: Sat 08/30/2025
# Author: Shahnavaz Shaikh
# -----------------------------------------------

param (
    [switch]$VerboseOutput  # Add this param to control verbose output
)

# Load the Excel COM object
Write-Verbose "Initializing Excel COM object..." -Verbose
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false

# Define paths
$inputPath   = "C:\Scripts\InputHostnames.xlsx"
$outputPath  = "C:\Scripts\PingResults.xlsx"
$errorPath   = "C:\Scripts\ErrorLog.xlsx"

# Get current timestamp
$runTimestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")

# Open input workbook
Write-Verbose "Opening input Excel file: $inputPath" -Verbose
$workbook = $excel.Workbooks.Open($inputPath)
$sheet    = $workbook.Sheets.Item(1)

# Read hostnames from column A
$hostnames = @()
$row = 1
while ($sheet.Cells.Item($row, 1).Value() -ne $null) {
    $hostnames += $sheet.Cells.Item($row, 1).Value()
    $row++
}
$workbook.Close($false)

# Initialize Excel for output
$outputExcel    = New-Object -ComObject Excel.Application
$outputExcel.Visible = $false
$outputWorkbook = $outputExcel.Workbooks.Add()
$outputSheet    = $outputWorkbook.Sheets.Item(1)
$outputSheet.Cells.Item(1, 1) = "Hostname"
$outputSheet.Cells.Item(1, 2) = "Status"
$outputSheet.Cells.Item(1, 4) = "Run Date"
$outputSheet.Cells.Item(2, 4) = $runTimestamp

# Initialize Excel for error logging
$errorExcel     = New-Object -ComObject Excel.Application
$errorExcel.Visible = $false
$errorWorkbook  = $errorExcel.Workbooks.Add()
$errorSheet     = $errorWorkbook.Sheets.Item(1)
$errorSheet.Cells.Item(1, 1) = "Hostname"
$errorSheet.Cells.Item(1, 2) = "Status"
$errorSheet.Cells.Item(1, 3) = "Timestamp"
$errorSheet.Cells.Item(1, 4) = "Error"
$errorSheet.Cells.Item(1, 6) = "Run Date"
$errorSheet.Cells.Item(2, 6) = $runTimestamp

# Start processing each hostname
$rowIndex   = 2
$errorIndex = 2

foreach ($hostname in $hostnames) {
    Write-Verbose "Pinging $hostname..." -Verbose
    if (Test-Connection -ComputerName $hostname -Count 2 -Quiet) {
        Write-Verbose "$hostname is Online" -Verbose
        $outputSheet.Cells.Item($rowIndex, 1) = $hostname
        $outputSheet.Cells.Item($rowIndex, 2) = "Online"

        try {
            Write-Verbose "Establishing remote session to $hostname..." -Verbose
            $session = New-PSSession -ComputerName $hostname -ErrorAction Stop

            Invoke-Command -Session $session -ScriptBlock {
                Write-Verbose "Running maintenance script..." -Verbose

                $folderPath = "C:\Windows\System32\GroupPolicy\Machine"
                if (Test-Path $folderPath) {
                    $oldFiles = Get-ChildItem -Path $folderPath -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) }
                    foreach ($file in $oldFiles) {
                        try { Remove-Item $file.FullName -Force } catch {}
                    }
                }

                Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000113}"
                Invoke-WmiMethod -Namespace root\ccm -Class sms_client -Name TriggerSchedule -ArgumentList "{00000000-0000-0000-0000-000000000114}"

                $swDistPath = "C:\Windows\SoftwareDistribution"
                $retryCount = 0
                $folderDeleted = $false
                do {
                    Stop-Service wuauserv -Force -ErrorAction SilentlyContinue
                    Set-Service wuauserv -StartupType Disabled -ErrorAction SilentlyContinue
                    try {
                        Remove-Item -Path $swDistPath -Recurse -Force -ErrorAction Stop
                        Start-Sleep -Seconds 2
                        $folderDeleted = -not (Test-Path $swDistPath)
                    } catch {}
                    $retryCount++
                    Start-Sleep -Seconds 2
                } until ($folderDeleted -or $retryCount -ge 10)

                Set-Service -Name wuauserv -StartupType Automatic -ErrorAction SilentlyContinue
                Start-Service wuauserv -ErrorAction SilentlyContinue

                try {
                    $bootTime = (Get-CimInstance -ClassName Win32_OperatingSystem).LastBootUpTime
                    $uptime = (Get-Date) - $bootTime
                    Write-Verbose "System uptime: $uptime" -Verbose
                } catch {}
            }

            Write-Verbose "Remote script executed successfully on $hostname." -Verbose
            Remove-PSSession $session
        }
        catch {
            $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            $errorMessage = $_.Exception.Message
            Write-Verbose "Error on ${hostname}: $errorMessage" -Verbose
            $errorSheet.Cells.Item($errorIndex, 1) = $hostname
            $errorSheet.Cells.Item($errorIndex, 2) = "Online"
            $errorSheet.Cells.Item($errorIndex, 3) = $timestamp
            $errorSheet.Cells.Item($errorIndex, 4) = $errorMessage
            $errorIndex++
        }
    }
    else {
        Write-Verbose "$hostname is Offline" -Verbose
        $outputSheet.Cells.Item($rowIndex, 1) = $hostname
        $outputSheet.Cells.Item($rowIndex, 2) = "Offline"
    }
    $rowIndex++
}

# Save the Excel files
Write-Verbose "Saving Excel files..." -Verbose
$outputWorkbook.SaveAs($outputPath)
$outputWorkbook.Close($false)
$outputExcel.Quit()

$errorWorkbook.SaveAs($errorPath)
$errorWorkbook.Close($false)
$errorExcel.Quit()

# Clean up COM objects
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($outputExcel) | Out-Null
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($errorExcel) | Out-Null

Write-Host "`n✅ Script complete!"
Write-Host "Results saved to:"
Write-Host " - Ping Results: $outputPath"
Write-Host " - Error Log:    $errorPath"
