#Requires -Version 5.1
# =====================================================================
# WINDOWS PATCH AUTOMATION HELPER TOOL
# =====================================================================
# Hello! This script is designed to make Windows patching prep much easier.
# When you download raw Excel reports from your patching tools, they are
# often messy, poorly named, and hard to read.
#
# This script does three main things to help you:
# 1. It looks inside the messy files and renames them properly.
# 2. It grabs all the scattered computer names, site codes, and heartbeat
#    times, and puts them into one clean "Unified Inventory" sheet.
# 3. It acts as an analyst. It looks at when the computers are online
#    and tells you the best, quietest time to push your Windows updates
#    without interrupting the users in different regions.
#
# Setup: Put raw Excel files in the \Input\SiteCode&Region_PasteTableauDataHere folder.
# Output: It creates a master file in the \Output folder automatically.
# =====================================================================

# Step 1: Find and load the Master Configuration file dynamically.
# This checks if the script is in the root folder or the Script folder and connects to PathVariables.ps1.
$ConfigPath = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\PathVariables.ps1"
if (Test-Path "$PSScriptRoot\Input\PathVariables.ps1") { $ConfigPath = "$PSScriptRoot\Input\PathVariables.ps1" }
elseif (Test-Path "$PSScriptRoot\..\Input\PathVariables.ps1") { $ConfigPath = "$PSScriptRoot\..\Input\PathVariables.ps1" }

# Step 2: Read the variables from the config file and load the Excel module.
# If the Excel module is missing, the script stops safely without causing damage.
. $ConfigPath
Import-Module ImportExcel -ErrorAction Stop

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

function Write-ErrorLog ($Message) {
    # Step 3: Create a safe way to log background errors.
    # If a file is locked, it writes the error to ErrorLog.txt instead of crashing.
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $global:ErrorLog -Value "[$Timestamp] ERROR: $Message"
}

function Get-TimeWindowString ([int]$startHour, [int]$duration, $tzAbbrev) {
    # Step 4: Convert 24-hour math into a readable AM/PM format.
    # This takes the calculated start hour and turns it into "10:00 PM - 02:00 AM".
    $endHour = ($startHour + $duration) % 24
    $startStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $startHour -Minute 0 -Second 0).ToString("hh:mm tt")
    $endStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $endHour -Minute 0 -Second 0).ToString("hh:mm tt")
    return "$startStr - $endStr $tzAbbrev"
}

# ==============================================================================
# MAIN MENU
# ==============================================================================

# Step 5: Keep the main menu looping on the screen.
# This waits for your command and only stops when you choose the Exit option.
while ($true) {
    Clear-Host
    
    # Step 6: Find the short abbreviation for our target time zone (like IST).
    # This keeps the on-screen menu looking clean and easy to read.
    $tzObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ) } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = if ($tzObj.Id -eq "India Standard Time") { "IST" } elseif ($tzObj.Id -eq "Eastern Standard Time") { "EST" } else { $tzObj.Id }

    Write-Host "=== WINDOWS PATCH AUTOMATION HELPER TOOL ===" -ForegroundColor Cyan
    Write-Host "Current Target Time Zone: $($tzObj.DisplayName) ($tzAbbrev)`n" -ForegroundColor DarkCyan
    
    Write-Host "1 - Change Target Time Zone" 
    Write-Host "2 - Rename Raw Files Only"
    Write-Host "3 - Process Unified Inventory & Analytics"
    Write-Host "4 - Full Run (Renames datasets, maps Site Codes, and calculates best patch times)"
    Write-Host "5 - Exit"

    $choice = Read-Host "`nSelect option"
    if ($choice -eq "5") { 
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break 
    }

    # ================= STAGE 0: CHANGE TIME ZONE =================
    if ($choice -eq "1") {
        Write-Host "`n[STAGE 0] Change Target Time Zone..." -ForegroundColor Cyan
        Write-Host "Standard Options: 'India Standard Time', 'Eastern Standard Time', 'UTC', etc."
        $newTZ = Read-Host "Enter exact Time Zone ID (or press Enter to cancel)"
        
        # Step 7: Update the time zone if the user typed a valid location.
        # If they type a bad name, we catch the error and keep the old time zone.
        if (![string]::IsNullOrWhiteSpace($newTZ)) {
            try {
                $check = [System.TimeZoneInfo]::FindSystemTimeZoneById($newTZ)
                $global:TargetTZ = $check.Id
                Write-Host "Time zone successfully updated to: $($check.Id)" -ForegroundColor Green
            } catch {
                Write-Host "Invalid Time Zone ID. Reverting to previous setting." -ForegroundColor Red
            }
        }
    }

    # ================= STAGE 1: BACKUP & RENAME =================
    if ($choice -in @("2","4")) {
        Write-Host "`n[STAGE 1] Backing up and renaming raw files..." -ForegroundColor Cyan
        
        # Step 8: Ensure the Backup folder and Input folders actually exist.
        # If they don't, we create them silently so the script doesn't fail.
        if (!(Test-Path $global:BackupPath)) { New-Item $global:BackupPath -ItemType Directory -Force | Out-Null }
        if (!(Test-Path $global:InputFolder)) { New-Item $global:InputFolder -ItemType Directory -Force | Out-Null }
        
        $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
        $totalFiles = $files.Count
        $counter = 1

        foreach ($file in $files) {
            # Step 9: Show a progress bar while renaming.
            # This visually proves the script is working through the folder.
            Write-Progress -Activity "Renaming Files" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)
            
            try {
                # Step 10: Peek at the first 15 rows of the Excel file.
                # We do this fast read to hunt for the Control Name without loading the whole file.
                $peekData = Import-Excel $file.FullName -NoHeader -EndRow 15 -ErrorAction Stop
                $foundControlName = $null

                foreach ($row in $peekData) {
                    foreach ($prop in $row.PSObject.Properties) {
                        $val = [string]$prop.Value
                        if ($val -match "(?i)Control\s*Name") {
                            $foundControlName = "Found_Control_File_$counter"
                        }
                        elseif ($val -match "^[A-Z]+\.[A-Z]+\.\d+$") {
                            $foundControlName = $val -replace '[\\\/\:\*\?\"<>\|]', ''
                            break
                        }
                    }
                    if ($foundControlName) { break }
                }

                # Step 11: Copy the original file to the backup folder, then rename it.
                # Your raw files are safely preserved while the working folder gets organized.
                if ($foundControlName) {
                    $newPath = Join-Path $global:InputFolder "$foundControlName.xlsx"
                    if ($file.FullName -ne $newPath -and !(Test-Path $newPath)) {
                        Copy-Item $file.FullName -Destination "$global:BackupPath\$($file.Name)" -Force
                        Rename-Item -Path $file.FullName -NewName "$foundControlName.xlsx" -Force
                        Write-Host "  [+] Renamed to: $foundControlName.xlsx" -ForegroundColor Green
                    }
                }
            } catch {
                Write-ErrorLog "Failed to read or rename $($file.Name). Error: $($_.Exception.Message)"
                Write-Host "  [!] Error processing $($file.Name). Check ErrorLog.txt" -ForegroundColor Red
            }
            $counter++
        }
        Write-Progress -Activity "Renaming Files" -Completed
    }

    # ================= STAGE 2: INVENTORY & ANALYTICS =================
    if ($choice -in @("3","4")) {
        Write-Host "`n[STAGE 2] Building Unified Inventory & Analytics..." -ForegroundColor Cyan
        
        # Step 12: Set up memory tables to organize the data.
        # We use HashSets to make sure we don't accidentally log duplicate computers.
        $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
        $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
        $siteCodeRegionMap = @{}
        $inventoryData = @()
        $regionStats = @{}

        $tzSourceObj = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:SourceTZ)
        $tzTargetObj = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ)

        # ----------------------------------------------------------------------
        # >>> TABLEAU SINGLE-FILE LOGIC (COMMENTED OUT FOR FUTURE USE) <<<
        #
        # INSTRUCTIONS: When the Tableau team provides ONE single workbook with 
        # multiple sheets, comment out "BLOCK A" below, and uncomment "BLOCK B".
        # ----------------------------------------------------------------------

        <# 
        # ==== BLOCK B: TABLEAU SINGLE-FILE METHOD ====
        $tableauFile = "$global:InputFolder\MasterTableauExport.xlsx"
        if (Test-Path $tableauFile) {
            $sheetNames = (Get-ExcelSheetInfo -Path $tableauFile).Name
            $totalSheets = $sheetNames.Count
            $counter = 1

            foreach ($sheetName in $sheetNames) {
                Write-Progress -Activity "Extracting Data" -Status "Reading Sheet: $sheetName" -PercentComplete (($counter / $totalSheets) * 100)
                $DatasetName = $sheetName # The sheet name IS the Control Name!
                
                # Import data assuming row 1 is headers
                $data = Import-Excel $tableauFile -WorksheetName $sheetName -ErrorAction SilentlyContinue
                
                # (You would copy the 'foreach ($row in $data)' loop from Block A into here)
                
                $counter++
            }
        }
        #>

        # ==== BLOCK A: CURRENT MULTI-FILE METHOD ====
        $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
        $totalFiles = $files.Count
        $counter = 1

        foreach ($file in $files) {
            # Step 13: Update the progress bar for the extraction phase.
            # This reads the newly renamed files from the input folder.
            Write-Progress -Activity "Extracting Data" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)
            
            try {
                # Step 14: Scan down the file to find where the actual headers begin.
                # Reports often have junk at the top, so we look for the "Site Code" column.
                $peekData = Import-Excel $file.FullName -NoHeader -EndRow 15
                $headerRow = 0
                for ($i = 0; $i -lt $peekData.Count; $i++) {
                    $rowVals = $peekData[$i].PSObject.Properties.Value -join "|"
                    if ($rowVals -match "(?i)Site\s*Code") { $headerRow = ($i + 1); break }
                }

                if ($headerRow -gt 0) {
                    $DatasetName = $file.BaseName
                    $data = Import-Excel $file.FullName -StartRow $headerRow -ErrorAction Stop

                    # Step 15: Read every row of the file and pull out the required fields.
                    # We grab the computer name, region, and heartbeat time.
                    foreach ($row in $data) {
                        $sc = ""; $reg = ""; $compName = ""; $hrtBtStr = ""; $heartbeatHour = -1
                        
                        foreach ($prop in $row.PSObject.Properties) {
                            $colName = $prop.Name.Trim()
                            $val = [string]$prop.Value

                            if ($colName -match "(?i)Site\s*Code") { $sc = $val }
                            if ($colName -match "(?i)Region") { $reg = $val }
                            if ($colName -match "(?i)(Computer|Host)\s*Name") { $compName = $val }
                            if ($colName -match "(?i)Lst\s*Hrt\s*Bt") { 
                                
                                # Step 16: Translate the raw heartbeat time into the target time zone.
                                # If the date format is completely broken, we fallback to plain text.
                                $rawDate = $prop.Value
                                $parsedDate = $null
                                
                                if ($rawDate -is [datetime]) { $parsedDate = $rawDate }
                                else { try { $parsedDate = [datetime]$val } catch { } }

                                if ($parsedDate -and $parsedDate.Year -gt 1900) {
                                    $unspecifiedDate = [DateTime]::SpecifyKind($parsedDate, [DateTimeKind]::Unspecified)
                                    $convertedDate = [System.TimeZoneInfo]::ConvertTime($unspecifiedDate, $tzSourceObj, $tzTargetObj)
                                    $hrtBtStr = $convertedDate.ToString("M/d/yyyy h:mm:ss tt")
                                    $heartbeatHour = $convertedDate.Hour
                                } else {
                                    $hrtBtStr = $val
                                }
                            }
                        }

                        # Step 17: Log the computer if we haven't seen it yet.
                        # This avoids putting the exact same computer in the inventory twice.
                        if (![string]::IsNullOrWhiteSpace($sc)) {
                            [void]$allUniqueSiteCodes.Add($sc)
                            if (![string]::IsNullOrWhiteSpace($reg)) { $siteCodeRegionMap[$sc.ToUpper()] = $reg }
                        }

                        if (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc)) {
                            $safeSc = if ([string]::IsNullOrWhiteSpace($sc)) { "UNKNOWN" } else { $sc }
                            $safeComp = if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST" } else { $compName }
                            
                            $uniqueKey = "$DatasetName|$safeSc|$safeComp"
                            
                            if (-not $existingHostRecords.Contains($uniqueKey)) {
                                [void]$existingHostRecords.Add($uniqueKey) 
                                
                                $inventoryData += [PSCustomObject]@{ 
                                    "Dataset Name" = $DatasetName; "Site Code" = $safeSc; 
                                    "Computer Name" = $safeComp; "Lst Hrt Bt Dt ($tzAbbrev)" = $hrtBtStr; 
                                    "Region" = $reg 
                                }

                                # Step 18: Build a heat map of when computers check in.
                                # We tally up the hour of the day each computer was last seen online.
                                if ($heartbeatHour -ge 0 -and $heartbeatHour -le 23) {
                                    $evalReg = $siteCodeRegionMap[$safeSc.ToUpper()]
                                    if ([string]::IsNullOrWhiteSpace($evalReg)) { $evalReg = $reg }
                                    if ([string]::IsNullOrWhiteSpace($evalReg)) { $evalReg = "UNKNOWN" }

                                    if (-not $regionStats.ContainsKey($evalReg)) { $regionStats[$evalReg] = @{ Total = 0; Hours = [int[]]::new(24) } }
                                    $regionStats[$evalReg].Total++
                                    $regionStats[$evalReg].Hours[$heartbeatHour]++
                                }
                            }
                        }
                    }
                }
            } catch {
                Write-ErrorLog "Failed to extract data from $($file.Name). Error: $($_.Exception.Message)"
                Write-Host "  [!] Error parsing $($file.Name). Check ErrorLog.txt" -ForegroundColor Red
            }
            $counter++
        }
        Write-Progress -Activity "Extracting Data" -Completed

        # ================= STAGE 3: EXPORT & FORMAT =================
        Write-Host "`n[STAGE 3] Generating Output & Dashboards..." -ForegroundColor Cyan
        
        # Step 19: Build the clean Site Code and Region list for Sheet 1.
        # This keeps everything sorted alphabetically.
        $sheet1Data = @()
        foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
            $sheet1Data += [PSCustomObject]@{ "Site Code" = $sc; "Region" = $siteCodeRegionMap[$sc.ToUpper()] }
        }

        # Step 20: Do the math to find the absolute best patching window.
        # It scans the heat map for the quietest 4-hour block for every region.
        $analyticsData = @()
        foreach ($regKey in $regionStats.Keys) {
            $stats = $regionStats[$regKey]
            $minSum = [int]::MaxValue; $bestPatchStart = 0
            $maxSum = -1; $peakStart = 0
            
            for ($i=0; $i -lt 24; $i++) {
                $sum4 = 0; for ($j=0; $j -lt 4; $j++) { $sum4 += $stats.Hours[($i+$j)%24] }
                if ($sum4 -lt $minSum) { $minSum = $sum4; $bestPatchStart = $i }
                
                $sum8 = 0; for ($j=0; $j -lt 8; $j++) { $sum8 += $stats.Hours[($i+$j)%24] }
                if ($sum8 -gt $maxSum) { $maxSum = $sum8; $peakStart = $i }
            }

            $analyticsData += [PSCustomObject]@{
                "Region" = $regKey; "Total Hosts Analyzed" = $stats.Total
                "Peak Activity (8hr) [$tzAbbrev]" = Get-TimeWindowString $peakStart 8 ""
                "Recommended Patch Window (4hr) [$tzAbbrev]" = Get-TimeWindowString $bestPatchStart 4 ""
            }
        }

        # Step 21: Save all of our data into the final Output spreadsheet.
        # We also ensure the destination folder exists before saving.
        Write-Host "Saving Excel file..." -ForegroundColor DarkGray
        $OutDir = Split-Path $global:OutputFile -Parent
        if (!(Test-Path $OutDir)) { New-Item $OutDir -ItemType Directory -Force | Out-Null }

        $sheet1Data | Export-Excel $global:OutputFile -WorksheetName "SiteCode&Region" -ClearSheet -BoldTopRow -FreezeTopRow
        $inventoryData | Export-Excel $global:OutputFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
        $analyticsData | Export-Excel $global:OutputFile -WorksheetName "Patch Analyzer" -ClearSheet -BoldTopRow -FreezeTopRow

        # Step 22: Automatically stretch the Excel columns so they are easy to read.
        # We put a limit of 50 characters so the columns don't get ridiculously wide.
        try {
            $pkg = Open-ExcelPackage $global:OutputFile
            foreach ($sheetName in @("SiteCode&Region", "Unified Inventory", "Patch Analyzer")) {
                $ws = $pkg.Workbook.Worksheets[$sheetName]
                if ($ws) { $ws.Cells.AutoFitColumns(12, 50) }
            }
            $pkg.Workbook.Worksheets.MoveToStart("SiteCode&Region")
            Close-ExcelPackage $pkg
            Write-Host "Data Saved Successfully. Dashboards perfectly sized." -ForegroundColor Green
        } catch {
            Write-Host "File saved, but advanced formatting skipped." -ForegroundColor Yellow
        }
    }

    # Step 23: Pause the screen for 3 seconds before restarting the menu.
    # This gives you enough time to read the success messages before the screen clears.
    Start-Sleep -Seconds 3
}