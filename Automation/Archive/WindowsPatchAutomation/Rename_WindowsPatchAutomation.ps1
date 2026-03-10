# =====================================================================
# Configuration & Global Variables
# =====================================================================
$global:basePath = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Script\Supporting Script"
$global:outputFileName = "SiteCode&Regiosn.xlsx"
$global:outputPath = Join-Path $global:basePath $global:outputFileName

# --- TIME ZONE CONFIGURATION ---
# Use standard Windows Time Zone IDs. (Run 'Get-TimeZone -ListAvailable' in PS to see all options)
$global:sourceTimeZone = "UTC"                 # The timezone your raw Excel data is currently in
$global:targetTimeZone = "India Standard Time" # The timezone you want the output to be converted to

# =====================================================================
# Helper Functions
# =====================================================================
function Initialize-Excel {
    if ($null -eq $global:excel) {
        Write-Host "Starting Excel in the background..." -ForegroundColor Cyan
        $global:excel = New-Object -ComObject Excel.Application
        $global:excel.Visible = $false
        $global:excel.DisplayAlerts = $false
    }
}

function Cleanup-Excel {
    Write-Host "Cleaning up background processes..." -ForegroundColor DarkGray
    if ($null -ne $global:excel) {
        $global:excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($global:excel) | Out-Null
        $global:excel = $null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

function Format-Sheet ($ws) {
    $ws.Rows.Item(1).Font.Bold = $true
    $ws.Activate()
    $global:excel.ActiveWindow.SplitColumn = 0
    $global:excel.ActiveWindow.SplitRow = 1
    $global:excel.ActiveWindow.FreezePanes = $true

    $ws.UsedRange.Columns.AutoFit() | Out-Null
    $colCount = $ws.UsedRange.Columns.Count
    for ($c = 1; $c -le $colCount; $c++) {
        $col = $ws.Columns.Item($c)
        if ($col.ColumnWidth -lt 12) { $col.ColumnWidth = 12 }
        elseif ($col.ColumnWidth -gt 50) { $col.ColumnWidth = 50 }
    }
}

function Get-TimeWindowString ([int]$startHour, [int]$duration, $tzAbbrev) {
    $endHour = ($startHour + $duration) % 24
    $startStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $startHour -Minute 0 -Second 0).ToString("hh:mm tt")
    $endStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $endHour -Minute 0 -Second 0).ToString("hh:mm tt")
    return "$startStr - $endStr $tzAbbrev"
}

# =====================================================================
# Core Processing Engine
# =====================================================================
function Run-Processing {
    param ([switch]$DoRename, [switch]$DoAnalytics)

    Initialize-Excel

    # Initialize TimeZone Objects
    try {
        $tzSource = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:sourceTimeZone)
        $tzTarget = [System.TimeZoneInfo]::FindSystemTimeZoneById($global:targetTimeZone)
        
        # Try to grab a short abbreviation for the headers
        $tzAbbrev = $tzTarget.Id
        if ($tzTarget.Id -eq "India Standard Time") { $tzAbbrev = "IST" }
        elseif ($tzTarget.Id -eq "Eastern Standard Time") { $tzAbbrev = "EST" }
        
    } catch {
        Write-Host "[!] Invalid TimeZone ID in config. Falling back to Local System Time." -ForegroundColor Red
        $tzSource = [System.TimeZoneInfo]::Local
        $tzTarget = [System.TimeZoneInfo]::Local
        $tzAbbrev = "Local"
    }

    # Setup Memory Tracking
    $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
    $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
    $siteCodeRegionMap = @{}
    
    $inventoryDataToAppend = @()
    $regionStats = @{} 

    # --- Setup Output File ---
    if (Test-Path $global:outputPath) {
        $outputWb = $global:excel.Workbooks.Open($global:outputPath)
        $global:excel.DisplayAlerts = $false
        foreach ($sheet in $outputWb.Sheets) {
            if ($sheet.Name -match "SiteCode|Unified|Analyzer") { $sheet.Delete() }
        }
    } else {
        $outputWb = $global:excel.Workbooks.Add()
    }

    $sheet1 = $outputWb.Sheets.Add(); $sheet1.Name = "SiteCode&Region"
    $sheet2 = $outputWb.Sheets.Add([Type]::Missing, $sheet1); $sheet2.Name = "Unified Inventory"
    $sheet3 = $outputWb.Sheets.Add([Type]::Missing, $sheet2); $sheet3.Name = "Patch Analyzer"

    # Set Headers
    $sheet1.Cells.Item(1, 1).Value2 = "Site Code"; $sheet1.Cells.Item(1, 2).Value2 = "Region"
    $sheet2.Cells.Item(1, 1).Value2 = "Dataset Name"; $sheet2.Cells.Item(1, 2).Value2 = "Site Code"; $sheet2.Cells.Item(1, 3).Value2 = "Computer Name"; $sheet2.Cells.Item(1, 4).Value2 = "Lst Hrt Bt Dt ($tzAbbrev)"; $sheet2.Cells.Item(1, 5).Value2 = "Region"
    $sheet3.Cells.Item(1, 1).Value2 = "Region"; $sheet3.Cells.Item(1, 2).Value2 = "Total Hosts Analyzed"; $sheet3.Cells.Item(1, 3).Value2 = "Peak Activity (8hr) [$tzAbbrev]"; $sheet3.Cells.Item(1, 4).Value2 = "Recommended Patch Window (4hr) [$tzAbbrev]"

    # --- Process Files ---
    $files = Get-ChildItem -Path $global:basePath -Filter "*.xlsx" | Where-Object { 
        $_.Name -notmatch "^\~" -and $_.Name -ne $global:outputFileName 
    }

    foreach ($file in $files) {
        Write-Host "`nScanning: $($file.Name)" -ForegroundColor Green
        $wb = $global:excel.Workbooks.Open($file.FullName)
        $foundControlName = $null
        
        foreach ($ws in $wb.Sheets) {
            $wsLastRow = $ws.UsedRange.Rows.Count + $ws.UsedRange.Row - 1
            $wsLastCol = $ws.UsedRange.Columns.Count + $ws.UsedRange.Column - 1
            if ($wsLastRow -lt 2) { continue }

            $dataArray = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($wsLastRow, $wsLastCol)).Value2
            
            [int]$headerRow = 0; [int]$siteCodeCol = 0; [int]$regionCol = 0; [int]$controlNameCol = 0
            [int]$compCol = 0; [int]$heartbeatCol = 0
            
            # Find Headers
            for ([int]$r = 1; $r -le [math]::Min(15, $wsLastRow); $r++) {
                $foundHeaderInRow = $false
                for ([int]$c = 1; $c -le $wsLastCol; $c++) {
                    if ($null -ne $dataArray[$r, $c]) {
                        $str = $dataArray[$r, $c].ToString().Replace([char]160, ' ').Trim()
                        if ($str -match "(?i)Site\s*Code") { $headerRow = $r; $siteCodeCol = $c; $foundHeaderInRow = $true }
                        if ($str -match "(?i)Control\s*Name") { $headerRow = $r; $controlNameCol = $c; $foundHeaderInRow = $true }
                        if ($str -match "(?i)Region") { $regionCol = $c }
                        if ($str -match "(?i)(Computer|Host)\s*Name") { $compCol = $c; $foundHeaderInRow = $true }
                        if ($str -match "(?i)Lst\s*Hrt\s*Bt\s*Dt") { $heartbeatCol = $c }
                    }
                }
                if ($foundHeaderInRow) { break } 
            }

            if ($headerRow -gt 0) {
                # Find Dataset Name
                $datasetName = "Unknown"
                if ($controlNameCol -gt 0 -and ($headerRow + 1) -le $wsLastRow) {
                    $ctrlCellVal = $dataArray[($headerRow + 1), $controlNameCol]
                    if (![string]::IsNullOrWhiteSpace($ctrlCellVal)) {
                        $datasetName = $ctrlCellVal.ToString().Trim()
                        $foundControlName = $datasetName -replace '[\\\/\:\*\?\"<>\|]', ''
                    }
                }
                
                if ([string]::IsNullOrWhiteSpace($foundControlName) -and $headerRow -gt 1) {
                    for ([int]$r = 1; $r -lt $headerRow; $r++) {
                        for ([int]$c = 1; $c -le $wsLastCol; $c++) {
                            $fbCellVal = $dataArray[$r, $c]
                            if (![string]::IsNullOrWhiteSpace($fbCellVal)) {
                                $datasetName = $fbCellVal.ToString().Trim()
                                $foundControlName = $datasetName -replace '[\\\/\:\*\?\"<>\|]', ''
                                break
                            }
                        }
                        if ($datasetName -ne "Unknown") { break }
                    }
                }

                # Extract Data
                for ([int]$r = ($headerRow + 1); $r -le $wsLastRow; $r++) {
                    $sc = ""; $reg = ""; $compName = ""; $hrtBtStr = ""
                    $heartbeatHour = -1
                    
                    if ($siteCodeCol -gt 0 -and $null -ne $dataArray[$r, $siteCodeCol]) { $sc = $dataArray[$r, $siteCodeCol].ToString().Trim() }
                    if ($regionCol -gt 0 -and $null -ne $dataArray[$r, $regionCol]) { $reg = $dataArray[$r, $regionCol].ToString().Trim() }
                    if ($compCol -gt 0 -and $null -ne $dataArray[$r, $compCol]) { $compName = $dataArray[$r, $compCol].ToString().Trim() }
                    
                    # --- TIME ZONE EXTRACTION & CONVERSION ---
                    if ($heartbeatCol -gt 0 -and $null -ne $dataArray[$r, $heartbeatCol]) { 
                        $rawDate = $dataArray[$r, $heartbeatCol]
                        $parsedDate = $null
                        
                        if ($rawDate -is [double]) { 
                            $parsedDate = [datetime]::FromOADate($rawDate)
                        } else { 
                            # SAFER PARSING METHOD: Bypass TryParse completely
                            try {
                                $parsedDate = [datetime]($rawDate.ToString().Trim())
                            } catch { 
                                $parsedDate = $null 
                            }
                        }

                        if ($null -ne $parsedDate -and $parsedDate.Year -gt 1900) {
                            # Strip existing kind, assume it is SourceTZ, convert to TargetTZ
                            $unspecifiedDate = [DateTime]::SpecifyKind($parsedDate, [DateTimeKind]::Unspecified)
                            $convertedDate = [System.TimeZoneInfo]::ConvertTime($unspecifiedDate, $tzSource, $tzTarget)
                            
                            $hrtBtStr = $convertedDate.ToString("M/d/yyyy h:mm:ss tt")
                            $heartbeatHour = $convertedDate.Hour
                        } else {
                            $hrtBtStr = $rawDate.ToString().Trim() # Fallback to raw string if unparseable
                        }
                    }

                    if (![string]::IsNullOrWhiteSpace($sc)) {
                        [void]$allUniqueSiteCodes.Add($sc)
                        if (![string]::IsNullOrWhiteSpace($reg)) { $siteCodeRegionMap[$sc.ToUpper()] = $reg }
                    }

                    if ($DoAnalytics -and (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc))) {
                        $safeSc = if ([string]::IsNullOrWhiteSpace($sc)) { "UNKNOWN" } else { $sc }
                        $safeComp = if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST_$r" } else { $compName }
                        
                        $uniqueKey = "$datasetName|$safeSc|$safeComp"
                        
                        if (-not $existingHostRecords.Contains($uniqueKey)) {
                            [void]$existingHostRecords.Add($uniqueKey) 
                            
                            # Log for Sheet 2
                            $inventoryDataToAppend += [PSCustomObject]@{ 
                                DatasetName=$datasetName; SiteCode=$safeSc; ComputerName=$safeComp; HrtBt=$hrtBtStr; Region=$reg 
                            }

                            # Analytics Processing (uses Converted Time)
                            if ($heartbeatHour -ge 0 -and $heartbeatHour -le 23) {
                                $evalReg = $siteCodeRegionMap[$safeSc.ToUpper()]
                                if ([string]::IsNullOrWhiteSpace($evalReg)) { $evalReg = $reg }
                                if ([string]::IsNullOrWhiteSpace($evalReg)) { $evalReg = "UNKNOWN" }

                                if (-not $regionStats.ContainsKey($evalReg)) {
                                    $regionStats[$evalReg] = @{ Total = 0; Hours = [int[]]::new(24) }
                                }
                                $regionStats[$evalReg].Total++
                                $regionStats[$evalReg].Hours[$heartbeatHour]++
                            }
                        }
                    }
                }
            }
        }
        
        $oldPath = $file.FullName
        $wb.Close($false)
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
        $wb = $null
        [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()

        if ($DoRename -and ![string]::IsNullOrWhiteSpace($foundControlName) -and $foundControlName -ne "Unknown") {
            $newFileName = "$foundControlName.xlsx"
            $newPath = Join-Path $global:basePath $newFileName
            if ($oldPath -ne $newPath -and !(Test-Path $newPath)) {
                Rename-Item -Path $oldPath -NewName $newFileName -ErrorAction SilentlyContinue
                Write-Host "  [+] Renamed to: $newFileName" -ForegroundColor Cyan
            }
        }
    }

    if ($DoAnalytics) {
        # --- Write Sheet 1 (Unique Sites) ---
        Write-Host "`nRebuilding Sheet 1 (Unique Sites)..." -ForegroundColor Cyan
        $r = 2
        foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
            $sheet1.Cells.Item($r, 1).Value2 = $sc
            $sheet1.Cells.Item($r, 2).Value2 = $siteCodeRegionMap[$sc.ToUpper()]
            $r++
        }

        # --- Write Sheet 2 (Unified Inventory) ---
        Write-Host "Rebuilding Sheet 2 (Unified Inventory)..." -ForegroundColor Cyan
        $startRow = 2
        foreach ($item in $inventoryDataToAppend) {
            $sheet2.Cells.Item($startRow, 1).Value2 = $item.DatasetName
            $sheet2.Cells.Item($startRow, 2).Value2 = $item.SiteCode
            $sheet2.Cells.Item($startRow, 3).Value2 = $item.ComputerName
            $sheet2.Cells.Item($startRow, 4).Value2 = $item.HrtBt
            
            $bestReg = $siteCodeRegionMap[$item.SiteCode.ToUpper()]
            if ([string]::IsNullOrWhiteSpace($bestReg)) { $bestReg = $item.Region }
            $sheet2.Cells.Item($startRow, 5).Value2 = $bestReg
            
            $startRow++
        }

        # --- Write Sheet 3 (Patch Analyzer) ---
        Write-Host "Calculating Patch Windows for Sheet 3..." -ForegroundColor Magenta
        $startRow = 2
        
        foreach ($regKey in $regionStats.Keys) {
            $stats = $regionStats[$regKey]
            $hourlyArray = $stats.Hours
            
            $minSum = [int]::MaxValue; $bestPatchStart = 0
            $maxSum = -1; $peakStart = 0
            
            # Find Best Patch Window (Quietest 4 contiguous hours)
            for ($i=0; $i -lt 24; $i++) {
                $sum = 0
                for ($j=0; $j -lt 4; $j++) { $sum += $hourlyArray[($i+$j)%24] }
                if ($sum -lt $minSum) { $minSum = $sum; $bestPatchStart = $i }
            }
            
            # Find Peak Window (Busiest 8 contiguous hours)
            for ($i=0; $i -lt 24; $i++) {
                $sum = 0
                for ($j=0; $j -lt 8; $j++) { $sum += $hourlyArray[($i+$j)%24] }
                if ($sum -gt $maxSum) { $maxSum = $sum; $peakStart = $i }
            }

            $sheet3.Cells.Item($startRow, 1).Value2 = $regKey
            $sheet3.Cells.Item($startRow, 2).Value2 = $stats.Total
            $sheet3.Cells.Item($startRow, 3).Value2 = Get-TimeWindowString $peakStart 8 ""
            $sheet3.Cells.Item($startRow, 4).Value2 = Get-TimeWindowString $bestPatchStart 4 ""
            
            $sheet3.Cells.Item($startRow, 4).Font.Bold = $true
            $sheet3.Cells.Item($startRow, 4).Font.Color = 0x008000 
            
            $startRow++
        }
    }

    # --- Apply Smart Formatting ---
    Write-Host "Applying Smart AutoFit & Headers..." -ForegroundColor Yellow
    Format-Sheet $sheet1
    if ($DoAnalytics) { 
        Format-Sheet $sheet2 
        Format-Sheet $sheet3
    }

    # --- Save ---
    if (Test-Path $global:outputPath) { $outputWb.Save() } 
    else { $outputWb.SaveAs($global:outputPath, 51) }
    $outputWb.Close($false)
    
    Write-Host "`nTask Complete!" -ForegroundColor Green
}

# =====================================================================
# Main Menu Loop
# =====================================================================
try {
    while ($true) {
        Clear-Host
        Write-Host "===============================================" -ForegroundColor Cyan
        Write-Host "       WINDOWS PATCH AUTOMATION MENU           " -ForegroundColor Cyan
        Write-Host "===============================================" -ForegroundColor Cyan
        Write-Host "1. Rename Files Only"
        Write-Host "2. Process Unified Inventory & Patch Analytics"
        Write-Host "3. Full Run (Rename + Inventory + Analytics)"
        Write-Host "4. Exit"
        Write-Host "-----------------------------------------------"
        
        $choice = Read-Host "Select an option (1-4)"
        
        switch ($choice) {
            '1' { Run-Processing -DoRename; Start-Sleep 3 }
            '2' { Run-Processing -DoAnalytics; Start-Sleep 3 }
            '3' { Run-Processing -DoRename -DoAnalytics; Start-Sleep 3 }
            '4' { Write-Host "Exiting gracefully..." -ForegroundColor Yellow; break }
            default { Write-Host "Invalid option. Try again." -ForegroundColor Red; Start-Sleep 2 }
        }
        
        if ($choice -eq '4') { break }
    }
} finally {
    Cleanup-Excel
}