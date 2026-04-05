# =====================================================================
# WINDOWS PATCH AUTOMATION HELPER TOOL
# =====================================================================
# Hello! This script automates the preparation of messy Windows patching
# datasets downloaded from your management tools.
#
# Key Features:
# 1. Safe Renaming: Peeks inside raw files to find Control Names, 
#    closes the file safely, and renames it without locking errors.
# 2. Smart Backfilling: Builds a memory map of Site Codes to Regions. If a
#    region is missing in one row but exists in another, it auto-fills it.
# 3. Master Output: Generates a 3-sheet workbook containing a deduplicated
#    Site Code map, a Raw Data Inventory, and Precise Time Analytics.
# 4. Ghost Annihilation: Ensures no hidden Excel processes are left running.
# =====================================================================

$global:InputFolder = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\SiteCode&Region_PasteTableauDataHere"
$global:OutputFile  = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Output\SiteCode&Region.xlsx"
$global:TargetTZ = "India Standard Time"
$global:SourceTZ = "UTC"

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

function Kill-GhostExcel {
    param ($ExcelApp)
    if ($null -ne $ExcelApp) {
        try { $ExcelApp.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ExcelApp) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

function Get-WindowsTimeZone ($tzInput) {
    $tzMap = @{
        'IST'='India Standard Time'; 'EST'='Eastern Standard Time';
        'PST'='Pacific Standard Time'; 'CST'='Central Standard Time';
        'MST'='Mountain Standard Time'; 'GMT'='GMT Standard Time';
        'UTC'='UTC'; 'CET'='Central Europe Standard Time';
        'GST'='Arabian Standard Time'
    }
    $cleanInput = $tzInput.Trim().ToUpper()
    if ($tzMap.ContainsKey($cleanInput)) {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzMap[$cleanInput])
    } else {
        return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzInput)
    }
}

# ==============================================================================
# MAIN MENU
# ==============================================================================

while ($true) {
    Clear-Host
    $scriptHasErrors = $false
    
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

    # ================= STAGE 1: CONFIGURE TIME ZONES =================
    if ($choice -eq "1") {
        Write-Host "`n[STAGE 1] Configure Time Zones..." -ForegroundColor Cyan
        Write-Host "You can use short codes (e.g. EST, IST, GMT, PST) or full names." -ForegroundColor DarkGray
        $newTZ = Read-Host "Enter Target Time Zone (or press Enter to skip)"
        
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

     # ================= STAGE 2: SAFE RENAMING (LOCKED) =================
    if ($choice -in @("2","5")) {
        Write-Host "`n[STAGE 2] Safely scanning and renaming datasets..." -ForegroundColor Cyan
        
        if (!(Test-Path $global:InputFolder)) { 
            Write-Host "  [!] Input folder does not exist: $global:InputFolder" -ForegroundColor Red
            $scriptHasErrors = $true
        } else {
            $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
            
            if ($files.Count -eq 0) { Write-Host "  [-] No valid files found to rename." -ForegroundColor Yellow }
            else {
                Write-Host "  Starting background Excel process..." -ForegroundColor DarkGray
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false; $excel.DisplayAlerts = $false

                foreach ($file in $files) {
                    try {
                        $wb = $excel.Workbooks.Open($file.FullName)
                        $ws = $wb.Sheets.Item(1)
                        $foundControlName = $null

                        # LOCKED LOGIC: RENAME BLOCK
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
                        
                        $wb.Close($false)
                        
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
                Kill-GhostExcel -ExcelApp $excel
            }
        }
    }
# ================= STAGE 3: Merge Excel  =================

# Define folder path
$folder = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\SiteCode&Region_PasteTableauDataHere"
$outputFile = Join-Path $folder "MasterTableauExport"

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# Create new workbook
$masterWB = $excel.Workbooks.Add()

# Loop through all Excel files in the folder
Get-ChildItem -Path $folder -Filter *.xlsx | ForEach-Object {
    if ($_.Name -ne "MasterTableauExport") {
        $wb = $excel.Workbooks.Open($_.FullName)

        # Copy only the first sheet (to avoid duplicates like Sheet1 (1), etc.)
        $ws = $wb.Worksheets.Item(1)
        $ws.Copy([System.Reflection.Missing]::Value, $masterWB.Sheets($masterWB.Sheets.Count))

        # Rename the copied sheet to match the workbook name
        $newSheet = $masterWB.Sheets($masterWB.Sheets.Count)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
        $newSheet.Name = $baseName

        $wb.Close($false)
    }
}

# Save master workbook
$masterWB.SaveAs($outputFile)
$masterWB.Close()
$excel.Quit()

Write-Host "MasterTableauExport.xlsx created successfully at $outputFile"


 # ================= STAGE 2: INVENTORY & ANALYTICS =================
    if ($choice -in @("3","4")) {
        Write-Host "`n[STAGE 2] Building Unified Inventory & Analytics..." -ForegroundColor Cyan
        
        <#
        
        # Step 12: Set up memory tables to organize the data.
        # We use HashSets to make sure we don't accidentally log duplicate computers.
        $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
        $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
        $siteCodeRegionMap = @{}
        $inventoryData = @()
        $regionStats = @{}

        $tzSourceObj = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:SourceTZ)
        $tzTargetObj = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ)

        #>

        # ----------------------------------------------------------------------
        # >>> TABLEAU SINGLE-FILE LOGIC (COMMENTED OUT FOR FUTURE USE) <<<
        #
        # INSTRUCTIONS: When the Tableau team provides ONE single workbook with 
        # multiple sheets, comment out "BLOCK A" below, and uncomment "BLOCK B".
        # ----------------------------------------------------------------------

       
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
                Refer logic from the  ================= STAGE 2: SAFE RENAMING (LOCKED) =================


                # (You would copy the 'foreach ($row in $data)' loop from Block A into here)
                
                $counter++
            }
        }
        #>
# =====================================================================================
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

# =====================================================================================