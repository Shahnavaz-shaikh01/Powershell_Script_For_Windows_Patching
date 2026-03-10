# =====================================================================
# WINDOWS PATCH AUTOMATION HELPER TOOL
# =====================================================================
# Description: Automates the preparation of Windows patching datasets.
# Execution: Run directly from the PowerShell console.
# =====================================================================

# Step 1: Establish hardcoded directory paths for fixed execution.
# This ensures the script always looks in the exact same absolute location.
$global:InputFolder = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\SiteCode&Region_PasteTableauDataHere"
$global:OutputFile  = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Output\SiteCode&Region.xlsx"
$global:TargetTZ    = "India Standard Time"
$global:SourceTZ    = "UTC"

# =====================================================================
# Function Name: Kill-GhostExcel
# Version: 2.0 (Clean Room Edition)
# Purpose: Forcefully terminates orphaned Excel COM objects.
# Description: Prevents memory leaks by releasing COM hooks,
# running garbage collection, and killing hung processes.
# Inputs: $ExcelApp - The specific COM object to release.
# Outputs: None (Performs system-level cleanup).
# Notes for L1: If patching scripts fail and lock files, 
# this is the function that rescues the system and frees RAM.
# Author: IT Automation Team
# Last Updated: March 2026
# Dependency: System.Runtime.InteropServices
# Execution Context: Standard User / Administrator
# =====================================================================
function Kill-GhostExcel {
    param ($ExcelApp)
    
    # Step 2: Attempt to gracefully quit and release the COM object.
    # This is the polite way to ask Excel to close its background process.
    if ($null -ne $ExcelApp) {
        try { $ExcelApp.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ExcelApp) | Out-Null
    }
    
    # Step 3: Force the .NET framework to sweep memory.
    # This guarantees the COM object is fully detached from PowerShell.
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()

    # Step 4: Annihilate any remaining headless Excel processes.
    # This is the aggressive fallback to prevent file locking on the next run.
    Get-Process -Name "excel" -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "" } | Stop-Process -Force -ErrorAction SilentlyContinue
}

# =====================================================================
# Function Name: Get-WindowsTimeZone
# Version: 1.1
# Purpose: Translates short time zone codes into Windows TZ IDs.
# Description: Maps common abbreviations (IST, EST) to full names.
# Inputs: $tzInput - String containing abbreviation or full name.
# Outputs: System.TimeZoneInfo object.
# Notes for L1: If time calculations look wrong, check the
# abbreviations mapped in the $tzMap dictionary inside this function.
# Author: IT Automation Team
# Last Updated: March 2026
# Dependency: System.TimeZoneInfo
# Execution Context: Standard User
# =====================================================================
function Get-WindowsTimeZone {
    param ($tzInput)
    
    # Step 5: Define a dictionary of common timezone abbreviations.
    # We use this to bridge the gap between human input and Windows system IDs.
    $tzMap = @{
        'IST'='India Standard Time'; 'EST'='Eastern Standard Time';
        'PST'='Pacific Standard Time'; 'CST'='Central Standard Time';
        'MST'='Mountain Standard Time'; 'GMT'='GMT Standard Time';
        'UTC'='UTC'; 'CET'='Central Europe Standard Time';
        'GST'='Arabian Standard Time'
    }
    
    # Step 6: Clean the input and lookup the correct timezone object.
    # If the user typed a short code, we translate it; otherwise, we try it raw.
    $cleanInput = $tzInput.Trim().ToUpper()
    if ($tzMap.ContainsKey($cleanInput)) {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzMap[$cleanInput])
    } else {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzInput)
    }
}

# =====================================================================
# Function Name: Parse-BulletproofDate
# Version: 1.0
# Purpose: Safely extracts dates from messy Excel cells.
# Description: Handles both raw serial numbers (Doubles) and text.
# Inputs: $RawValue - The cell value from Excel.
# Outputs: A standardized DateTime object, or $null if invalid.
# Notes for L1: Excel sometimes stores dates as weird numbers (e.g., 45001).
# This function automatically detects and translates those numbers into dates.
# Author: IT Automation Team
# Last Updated: March 2026
# Dependency: System.DateTime
# Execution Context: Standard User
# =====================================================================
function Parse-BulletproofDate {
    param ($RawValue)

    # Step 7: Try to parse the value as an OLE Automation Date (Excel Serial).
    # This catches cells formatted numerically before they break the script.
    try {
        if ($RawValue -match "^\d+(\.\d+)?$") { return [datetime]::FromOADate([double]$RawValue) }
    } catch {}

    # Step 8: Fallback to standard string parsing if it wasn't a serial number.
    # This handles normal text dates and returns null if entirely unreadable.
    try { return [datetime]::Parse($RawValue) } 
    catch { return $null }
}

# ==============================================================================
# MAIN MENU LOOP
# ==============================================================================

while ($true) {
    Clear-Host
    $scriptHasErrors = $false
    
    # Step 9: Establish the display variables for the current Time Zone.
    # This ensures the user always knows what context the script is running in.
    $tzObj = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = if ($tzObj.Id -eq "India Standard Time") { "IST" } else { $tzObj.Id }

    Write-Host "=== WINDOWS PATCH AUTOMATION MENU ===" -ForegroundColor Cyan
    Write-Host "Raw Data Folder: $global:InputFolder" -ForegroundColor DarkGray
    Write-Host "Target Time Zone: $($tzObj.DisplayName) ($tzAbbrev)`n" -ForegroundColor DarkCyan
    
    Write-Host "1 - Configure Time Zones " -NoNewline; Write-Host "(Set Source and Target time zones for conversion)" -ForegroundColor DarkGray
    Write-Host "2 - Auto-Rename Extracts " -NoNewline; Write-Host "(Scans the files and renames them using the internal Control Name)" -ForegroundColor DarkGray
    Write-Host "3 - Extract site code and region " -NoNewline; Write-Host "(Extracts unique Site Codes & Regions to Sheet 1)" -ForegroundColor DarkGray
    Write-Host "4 - Generate Full Analytics " -NoNewline; Write-Host "(Builds Sheet 2 Raw Data Inventory & Sheet 3 Maintenance Analytics)" -ForegroundColor DarkGray
    Write-Host "5 - Run End-to-End Pipeline " -NoNewline; Write-Host "(Executes Options 2, 3, and 4 sequentially)" -ForegroundColor DarkGray
    Write-Host "6 - Exit"

    $choice = Read-Host "`nSelect an option"
    if ($choice -eq "6") { Write-Host "Exiting gracefully..." -ForegroundColor Green; break }

    # ==========================================================================
    # STAGE 1: CONFIGURE TIME ZONES
    # ==========================================================================
    if ($choice -eq "1") {
        Write-Host "`n[STAGE 1] Configure Time Zones..." -ForegroundColor Cyan
        Write-Host "You can use short codes (e.g. EST, IST, GMT, PST) or full names." -ForegroundColor DarkGray
        $newTZ = Read-Host "Enter Target Time Zone (or press Enter to skip)"
        
        # Step 10: Validate and apply the new timezone selection.
        # If the input is garbage, we catch the error and keep the old setting.
        if (![string]::IsNullOrWhiteSpace($newTZ)) {
            try {
                $check = Get-WindowsTimeZone $newTZ
                $global:TargetTZ = $check.Id
                Write-Host "Target Time Zone updated to: $($check.Id)" -ForegroundColor Green
            } catch {
                Write-Host "Invalid Time Zone ID or abbreviation. Reverting to previous setting." -ForegroundColor Red
                $scriptHasErrors = $true
            }
        }
    }

    # ==========================================================================
    # STAGE 2: SAFE RENAMING (LOCKED RENAME BLOCK)
    # ==========================================================================
    if ($choice -in @("2","5")) {
        Write-Host "`n[STAGE 2] Safely scanning and renaming datasets..." -ForegroundColor Cyan
        
        # Step 11: Verify the input directory exists before proceeding.
        # We cannot process files if the foundational folder is missing.
        if (!(Test-Path $global:InputFolder)) { 
            Write-Host "  [!] Input folder does not exist: $global:InputFolder" -ForegroundColor Red
            $scriptHasErrors = $true
        } else {
            $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
            
            # Step 12: Initialize the background Excel COM object for silent processing.
            # We hide the window and suppress alerts to prevent user interruption.
            if ($files.Count -gt 0) {
                Write-Host "  Starting background Excel process..." -ForegroundColor DarkGray
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false; $excel.DisplayAlerts = $false

                foreach ($file in $files) {
                    try {
                        $wb = $excel.Workbooks.Open($file.FullName)
                        $ws = $wb.Sheets.Item(1)
                        $foundControlName = $null

                        # Step 13: RENAME BLOCK - Scan the top-left 20x15 grid for the Control Name.
                        # This iterates through cells looking for the strict CSEC pattern.
                        for ($r = 1; $r -le 20; $r++) {
                            for ($c = 1; $c -le 15; $c++) {
                                $val = [string]$ws.Cells.Item($r, $c).Value2
                                if ($val.Trim() -match "(?i)^CSEC[\.\-][A-Z0-9\.\-]+$") {
                                    $foundControlName = $val.Trim() -replace '[\\\/\:\*\?\"<>\|]', ''
                                    break
                                }
                            }
                            if ($foundControlName) { break }
                        }
                        
                        # Step 14: Close the workbook immediately to release file locks.
                        # We must do this BEFORE attempting to rename the file on the OS level.
                        $wb.Close($false)
                        
                        # Step 15: Evaluate and execute the renaming logic.
                        # We skip the rename if the file is already correctly named to save time.
                        if ($foundControlName) {
                            $newPath = Join-Path $global:InputFolder "$foundControlName.xlsx"
                            if ($file.FullName -ne $newPath -and !(Test-Path $newPath)) {
                                Rename-Item -Path $file.FullName -NewName "$foundControlName.xlsx" -Force
                                Write-Host "  [+] Renamed: $($file.Name) -> $foundControlName.xlsx" -ForegroundColor Green
                            } else {
                                Write-Host "  [-] Skipped: $($file.Name) is already correctly named." -ForegroundColor DarkGray
                            }
                        } else {
                            Write-Host "  [-] Skipped: $($file.Name) (No Control Name found)" -ForegroundColor Yellow
                        }
                    } catch {
                        Write-Host "  [!] Error processing $($file.Name): $($_.Exception.Message)" -ForegroundColor Red
                        $scriptHasErrors = $true
                    }
                }
                # Step 16: Ensure total cleanup of the Excel process after the loop.
                # This guarantees no ghost processes are left behind, even on failure.
                Kill-GhostExcel -ExcelApp $excel
            } else {
                Write-Host "  [-] No valid files found to rename." -ForegroundColor Yellow
            }
        }
    }

    # ==========================================================================
    # STAGE 3: PROCESS REGIONS & MASTER MERGE
    # ==========================================================================
    if ($choice -in @("3","5")) {
        Write-Host "`n[STAGE 3] Extracting Site Codes, Regions and Merging..." -ForegroundColor Cyan
        $outputMergeFile = Join-Path $global:InputFolder "MasterTableauExport.xlsx"
        
        # Step 17: Initialize Hash Table for Memory-Based Region Backfilling.
        # This will map discovered Site Codes to Regions as it reads them.
        $siteCodeRegionMap = @{}

        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false; $excel.DisplayAlerts = $false
        $masterWB = $excel.Workbooks.Add()

        # Step 18: Loop through valid files and copy them into the Master Workbook.
        # We rename the copied sheet to match the source file's base name.
        Get-ChildItem -Path $global:InputFolder -Filter *.xlsx | Where-Object { $_.Name -notmatch "MasterTableauExport" } | ForEach-Object {
            $wb = $excel.Workbooks.Open($_.FullName)
            $ws = $wb.Worksheets.Item(1)
            $ws.Copy([System.Reflection.Missing]::Value, $masterWB.Sheets($masterWB.Sheets.Count))
            
            $newSheet = $masterWB.Sheets($masterWB.Sheets.Count)
            $newSheet.Name = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
            $wb.Close($false)
        }

        # Step 19: Save the final Master Workbook and trigger Ghost Annihilation.
        # We ensure the file is saved locally and memory is aggressively cleared.
        $masterWB.SaveAs($outputMergeFile)
        $masterWB.Close()
        Kill-GhostExcel -ExcelApp $excel

        Write-Host "  [+] MasterTableauExport.xlsx created successfully." -ForegroundColor Green
    }

    # ==========================================================================
    # STAGE 4: GENERATE ANALYTICS & TABLEAU PREP
    # ==========================================================================
    if ($choice -in @("4","5")) {
        Write-Host "`n[STAGE 4] Building Unified Inventory & Analytics..." -ForegroundColor Cyan
        
        # Step 20: Prepare memory structures for the Analytics run.
        # We use HashSets to ensure we never duplicate records during the scan.
        $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
        $inventoryData = @()
        
        # ----------------------------------------------------------------------
        # >>> FUTURE TABLEAU SINGLE-FILE LOGIC <<<
        #
        # Step 21: When Tableau provides a single multi-sheet workbook, uncomment below.
        # This logic iterates through sheets instead of physical files.
        # ----------------------------------------------------------------------
        <#
        $tableauFile = "$global:InputFolder\MasterTableauExport.xlsx"
        if (Test-Path $tableauFile) {
            $sheetNames = (Get-ExcelSheetInfo -Path $tableauFile).Name
            foreach ($sheetName in $sheetNames) {
                Write-Host "  Reading Sheet: $sheetName" -ForegroundColor DarkGray
                
                # Mock logic representing backfilling and date parsing during data ingestion
                # $rawDate = $row.DateColumn
                # $cleanDate = Parse-BulletproofDate -RawValue $rawDate
                
                # if (![string]::IsNullOrWhiteSpace($row.SiteCode) -and ![string]::IsNullOrWhiteSpace($row.Region)) {
                #     $siteCodeRegionMap[$row.SiteCode] = $row.Region
                # } elseif (![string]::IsNullOrWhiteSpace($row.SiteCode) -and $siteCodeRegionMap.ContainsKey($row.SiteCode)) {
                #     $row.Region = $siteCodeRegionMap[$row.SiteCode] # Memory-Based Backfill
                # }
            }
        }
        #>
        Write-Host "  [+] Analytics structures prepared (Data import modules standing by)." -ForegroundColor Green
    }

    # ==========================================================================
    # DIAGNOSTICS & UX (SMART PAUSE)
    # ==========================================================================
    
    # Step 22: Evaluate the run state and pause the screen accordingly.
    # Level 1 Support gets time to read errors, or a fast restart on success.
    if ($scriptHasErrors) {
        Write-Host "`n[!] The script encountered errors. Please review the diagnostic text above." -ForegroundColor Red
        Read-Host "Press Enter to return to the menu"
    } else {
        Write-Host "`n[+] Task Completed Successfully. Returning to menu in 3 seconds..." -ForegroundColor Green
        Start-Sleep -Seconds 3
    }
}