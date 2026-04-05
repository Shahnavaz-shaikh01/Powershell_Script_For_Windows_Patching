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

    # ================= STAGE 3: DASHBOARDS (MAP, INVENTORY, ANALYTICS) =================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3] Parsing data and generating requested sheets..." -ForegroundColor Cyan
        
        if (!(Test-Path $global:InputFolder)) { 
            Write-Host "  [!] Input folder does not exist." -ForegroundColor Red; $scriptHasErrors = $true 
        } else {
            $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
            $siteCodeRegionMap = @{}
            $inventoryData = @()
            $regionStats = @{}

            $tzSourceObj = try { Get-WindowsTimeZone $global:SourceTZ } catch { [System.TimeZoneInfo]::Utc }
            $tzTargetObj = try { Get-WindowsTimeZone $global:TargetTZ } catch { [System.TimeZoneInfo]::Local }

            $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
            
            if ($files.Count -eq 0) { Write-Host "  [-] No data files found." -ForegroundColor Yellow }
            else {
                Write-Host "  Starting background Excel batch engine..." -ForegroundColor DarkGray
                $excel = New-Object -ComObject Excel.Application
                $excel.Visible = $false; $excel.DisplayAlerts = $false

                $idx = 1
                foreach ($file in $files) {
                    Write-Host "  [$idx/$($files.Count)] Parsing: $($file.Name)" -ForegroundColor Gray
                    try {
                        $wb = $excel.Workbooks.Open($file.FullName)
                        foreach ($ws in $wb.Sheets) {
                            $lastRow = $ws.UsedRange.Rows.Count + $ws.UsedRange.Row - 1
                            $lastCol = $ws.UsedRange.Columns.Count + $ws.UsedRange.Column - 1
                            if ($lastRow -lt 2) { continue }
                            
                            $dataArray = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastRow, $lastCol)).Value2
                            
                            $hRow = 0; $scCol = 0; $regCol = 0; $compCol = 0; $hbCol = 0
                            
                            for ($r = 1; $r -le 15; $r++) {
                                for ($c = 1; $c -le $lastCol; $c++) {
                                    $v = [string]$dataArray[$r, $c]
                                    if ($v -match "(?i)Site\s*Code") { $hRow = $r; $scCol = $c }
                                    if ($v -match "(?i)Region") { $regCol = $c }
                                    if ($v -match "(?i)(Computer|Host)\s*Name") { $compCol = $c }
                                    if ($v -match "(?i)(Lst\s*Hrt\s*Bt|Last\s*Heartbeat)") { $hbCol = $c }
                                }
                                if ($hRow -gt 0) { break }
                            }

                            if ($hRow -gt 0) {
                                for ($r = $hRow + 1; $r -le $lastRow; $r++) {
                                    $sc = if ($scCol -gt 0) { [string]$dataArray[$r, $scCol] } else { "" }
                                    $reg = if ($regCol -gt 0) { [string]$dataArray[$r, $regCol] } else { "" }
                                    $comp = if ($compCol -gt 0) { [string]$dataArray[$r, $compCol] } else { "" }
                                    $rawHb = if ($hbCol -gt 0) { $dataArray[$r, $hbCol] } else { $null }
                                    
                                    $cleanSc = $sc.Trim().ToUpper()

                                    if (![string]::IsNullOrWhiteSpace($cleanSc)) {
                                        [void]$allUniqueSiteCodes.Add($cleanSc)
                                        if (![string]::IsNullOrWhiteSpace($reg)) {
                                            $siteCodeRegionMap[$cleanSc] = $reg.Trim()
                                        }
                                    }

                                    if (![string]::IsNullOrWhiteSpace($comp)) {
                                        $hrtStr = "N/A"; $hr = -1
                                        
                                        if ($rawHb -is [double]) { 
                                            $dt = [DateTime]::SpecifyKind([datetime]::FromOADate($rawHb), [DateTimeKind]::Unspecified)
                                            $conv = [System.TimeZoneInfo]::ConvertTime($dt, $tzSourceObj, $tzTargetObj)
                                            $hrtStr = $conv.ToString("M/d/yyyy h:mm tt"); $hr = $conv.Hour
                                        } elseif (![string]::IsNullOrWhiteSpace($rawHb)) {
                                            try {
                                                $parsedDt = [datetime][string]$rawHb
                                                $dt = [DateTime]::SpecifyKind($parsedDt, [DateTimeKind]::Unspecified)
                                                $conv = [System.TimeZoneInfo]::ConvertTime($dt, $tzSourceObj, $tzTargetObj)
                                                $hrtStr = $conv.ToString("M/d/yyyy h:mm tt"); $hr = $conv.Hour
                                            } catch {
                                                $hrtStr = [string]$rawHb
                                            }
                                        }

                                        $inventoryData += [PSCustomObject]@{ 
                                            "Control Name" = $file.BaseName
                                            "Site Code" = $cleanSc
                                            "Computer Name" = $comp.Trim()
                                            "Heartbeat" = $hrtStr
                                            "Hour" = $hr
                                        }
                                    }
                                }
                            }
                        }
                        $wb.Close($false)
                    } catch {
                        Write-Host "  [!] Error parsing $($file.Name): $($_.Exception.Message)" -ForegroundColor Red
                        $scriptHasErrors = $true
                    }
                    $idx++
                }

                Write-Host "  Generating Master Excel Workbook..." -ForegroundColor Cyan
                
                $outputDir = Split-Path $global:OutputFile -Parent
                if (!(Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }

                if (Test-Path $global:OutputFile) {
                    $outWb = $excel.Workbooks.Open($global:OutputFile)
                    $excel.DisplayAlerts = $false
                    foreach ($sh in $outWb.Sheets) {
                        if ( ($choice -in @("3","5") -and $sh.Name -eq "SiteCode&Region") -or 
                             ($choice -in @("4","5") -and $sh.Name -match "Raw Data Inventory|Precise Maintenance Time") ) {
                            $sh.Delete()
                        }
                    }
                } else {
                    $outWb = $excel.Workbooks.Add()
                }

                # --- Build Sheet 1 ---
                if ($choice -in @("3","5")) {
                    $wsSc = $outWb.Sheets.Add()
                    $wsSc.Name = "SiteCode&Region"
                    $wsSc.Cells.Item(1,1).Value2 = "Site Code"; $wsSc.Cells.Item(1,2).Value2 = "Region"
                    $wsSc.Rows.Item(1).Font.Bold = $true
                    
                    $row = 2
                    foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
                        $wsSc.Cells.Item($row, 1).Value2 = $sc
                        $wsSc.Cells.Item($row, 2).Value2 = if ($siteCodeRegionMap.ContainsKey($sc)) { $siteCodeRegionMap[$sc] } else { "" }
                        $row++
                    }
                    $wsSc.Columns.AutoFit() | Out-Null
                }

                # --- Build Sheets 2 & 3 ---
                if ($choice -in @("4","5")) {
                    $wsInv = $outWb.Sheets.Add(); $wsInv.Name = "Raw Data Inventory"
                    $wsInv.Cells.Item(1,1).Value2 = "Control Name"; $wsInv.Cells.Item(1,2).Value2 = "Site Code"
                    $wsInv.Cells.Item(1,3).Value2 = "Computer Name"; $wsInv.Cells.Item(1,4).Value2 = "Lst Hrt Bt Dt ($tzAbbrev)"
                    $wsInv.Cells.Item(1,5).Value2 = "Region"
                    $wsInv.Rows.Item(1).Font.Bold = $true
                    
                    $row = 2
                    foreach ($item in $inventoryData) {
                        $wsInv.Cells.Item($row, 1).Value2 = $item."Control Name"
                        $wsInv.Cells.Item($row, 2).Value2 = $item."Site Code"
                        $wsInv.Cells.Item($row, 3).Value2 = $item."Computer Name"
                        $wsInv.Cells.Item($row, 4).Value2 = $item.Heartbeat
                        
                        $finalReg = if ($siteCodeRegionMap.ContainsKey($item."Site Code")) { $siteCodeRegionMap[$item."Site Code"] } else { "" }
                        $wsInv.Cells.Item($row, 5).Value2 = $finalReg
                        
                        if ($item.Hour -ge 0) {
                            $eReg = if (![string]::IsNullOrWhiteSpace($finalReg)) { $finalReg } else { "Unknown" }
                            if (!$regionStats[$eReg]) { $regionStats[$eReg] = @{ Total=0; Hours=[int[]]::new(24) } }
                            $regionStats[$eReg].Total++; $regionStats[$eReg].Hours[$item.Hour]++
                        }
                        $row++
                    }
                    $wsInv.Columns.AutoFit() | Out-Null

                    # ================= PRECISE TIME ANALYTICS =================
                    $wsAn = $outWb.Sheets.Add(); $wsAn.Name = "Precise Maintenance Time"
                    $wsAn.Cells.Item(1,1).Value2 = "Region"
                    $wsAn.Cells.Item(1,2).Value2 = "Total Hosts Evaluated"
                    $wsAn.Cells.Item(1,3).Value2 = "Recommended Precise Patch Time"
                    $wsAn.Rows.Item(1).Font.Bold = $true
                    
                    $row = 2
                    foreach ($k in $regionStats.Keys) {
                        $st = $regionStats[$k]
                        $maxHosts = -1
                        $bestHour = 0
                        
                        # Find the SINGLE exact hour where the most hosts are active
                        for ($i=0; $i -lt 24; $i++) {
                            if ($st.Hours[$i] -gt $maxHosts) {
                                $maxHosts = $st.Hours[$i]
                                $bestHour = $i
                            }
                        }
                        
                        $exactTimeStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $bestHour -Minute 0 -Second 0).ToString("h:mm tt") + " $tzAbbrev"

                        $wsAn.Cells.Item($row, 1).Value2 = $k
                        $wsAn.Cells.Item($row, 2).Value2 = $st.Total
                        $wsAn.Cells.Item($row, 3).Value2 = $exactTimeStr
                        $row++
                    }
                    $wsAn.Columns.AutoFit() | Out-Null
                }

                try { $outWb.Sheets.Item("SiteCode&Region").Activate() } catch {}
                if (Test-Path $global:OutputFile) { $outWb.Save() } else { $outWb.SaveAs($global:OutputFile) }
                $outWb.Close()
                
                Kill-GhostExcel -ExcelApp $excel
                Write-Host "  [+] Master file successfully generated at: $global:OutputFile" -ForegroundColor Green
            }
        }
    }

    if ($scriptHasErrors) { 
        Write-Host "`n[!] Run completed with errors. Please review the text above." -ForegroundColor Yellow
        Read-Host "Press Enter to return to menu" 
    } else { 
        Write-Host "`nTask Complete!" -ForegroundColor Green
        Start-Sleep -Seconds 3 
    }
}