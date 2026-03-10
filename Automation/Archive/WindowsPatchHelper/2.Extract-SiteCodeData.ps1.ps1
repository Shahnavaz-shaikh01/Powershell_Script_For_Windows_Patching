# =====================================================================
# Configuration
# =====================================================================
$basePath = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Script\Supporting Script"
$outputFileName = "SiteCode&Regiosn.xlsx"
$outputPath = Join-Path $basePath $outputFileName

# =====================================================================
# Setup Excel COM Object & Variables
# =====================================================================
Write-Host "Starting Excel application in the background..." -ForegroundColor Cyan
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$existingRecords = New-Object System.Collections.Generic.HashSet[string]
$newDataToAppend = @()

# NEW: A dictionary to memorize Site Codes and their corresponding Regions
$siteCodeRegionMap = @{}

try {
    # =====================================================================
    # 1. Setup the Output File & Memorize Existing Regions
    # =====================================================================
    if (Test-Path $outputPath) {
        Write-Host "Found existing output file. Reading existing records and regions..." -ForegroundColor Yellow
        $outputWb = $excel.Workbooks.Open($outputPath)
        $outputWs = $outputWb.Sheets.Item(1)
        
        $xlUp = -4162
        $lastRow = $outputWs.Cells.Item($outputWs.Rows.Count, 2).End($xlUp).Row
        
        if ($lastRow -ge 2) {
            # Read columns A (Dataset), B (Site Code), and C (Region)
            $range = $outputWs.Range("A2:C$lastRow")
            $values = $range.Value2
            
            if ($values -is [array]) {
                $rowCount = $values.GetLength(0)
                for ($i = 1; $i -le $rowCount; $i++) {
                    $ds = if ($null -ne $values[$i, 1]) { $values[$i, 1].ToString().Trim() } else { "" }
                    $sc = if ($null -ne $values[$i, 2]) { $values[$i, 2].ToString().Trim() } else { "" }
                    $reg = if ($null -ne $values[$i, 3]) { $values[$i, 3].ToString().Trim() } else { "" }
                    
                    if (![string]::IsNullOrWhiteSpace($sc)) { 
                        [void]$existingRecords.Add("$ds|$sc") 
                        
                        # Memorize the region if it exists!
                        if (![string]::IsNullOrWhiteSpace($reg)) {
                            $siteCodeRegionMap[$sc.ToUpper()] = $reg
                        }
                    }
                }
            }
        }
    } else {
        Write-Host "Output file not found. A new one will be created." -ForegroundColor Yellow
        $outputWb = $excel.Workbooks.Add()
        $outputWs = $outputWb.Sheets.Item(1)
        
        $outputWs.Cells.Item(1, 1).Value2 = "Dataset Name"
        $outputWs.Cells.Item(1, 2).Value2 = "Site Code"
        $outputWs.Cells.Item(1, 3).Value2 = "Region"
        $outputWs.Range("A1:C1").Font.Bold = $true
    }

    # =====================================================================
    # 2. Open EVERY Excel File in the Folder
    # =====================================================================
    $files = Get-ChildItem -Path $basePath -Filter "*.xlsx" | Where-Object { 
        $_.Name -notmatch "^\~" -and $_.Name -ne $outputFileName 
    }

    foreach ($file in $files) {
        Write-Host "`nScanning file: $($file.Name)" -ForegroundColor Green
        $wb = $excel.Workbooks.Open($file.FullName)
        
        foreach ($ws in $wb.Sheets) {
            $wsLastRow = $ws.UsedRange.Rows.Count + $ws.UsedRange.Row - 1
            $wsLastCol = $ws.UsedRange.Columns.Count + $ws.UsedRange.Column - 1
            
            if ($wsLastRow -lt 2) { continue }

            $range = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($wsLastRow, $wsLastCol))
            $dataArray = $range.Value2

            # -----------------------------------------------------------------
            # DYNAMIC ROW HUNTING
            # -----------------------------------------------------------------
            $headerRow = 0
            $siteCodeCol = 0
            $regionCol = 0
            
            for ($r = 1; $r -le [math]::Min(15, $wsLastRow); $r++) {
                for ($c = 1; $c -le $wsLastCol; $c++) {
                    $val = $dataArray[$r, $c]
                    if ($null -ne $val) {
                        $str = $val.ToString().Replace([char]160, ' ').Trim()
                        if ($str -match "(?i)Site\s*Code") {
                            $headerRow = $r
                            $siteCodeCol = $c
                            break
                        }
                    }
                }
                if ($headerRow -gt 0) { break } 
            }

            if ($headerRow -gt 0) {
                # Find Region
                for ($c = 1; $c -le $wsLastCol; $c++) {
                    $val = $dataArray[$headerRow, $c]
                    if ($null -ne $val) {
                        $str = $val.ToString().Replace([char]160, ' ').Trim()
                        if ($str -match "(?i)Region") { $regionCol = $c; break }
                    }
                }

                # Find Dataset Name
                $datasetName = "Unknown"
                if ($headerRow -gt 1) {
                    for ($r = 1; $r -lt $headerRow; $r++) {
                        for ($c = 1; $c -le $wsLastCol; $c++) {
                            $cellValue = $dataArray[$r, $c]
                            if (![string]::IsNullOrWhiteSpace($cellValue)) {
                                $datasetName = $cellValue.ToString().Trim()
                                break
                            }
                        }
                        if ($datasetName -ne "Unknown") { break }
                    }
                }

                Write-Host "  -> Sheet '$($ws.Name)': Found Dataset '$datasetName' | SiteCode at Row $headerRow Col $siteCodeCol | Region at Col $regionCol" -ForegroundColor Gray

                # Extract Data
                for ($r = ($headerRow + 1); $r -le $wsLastRow; $r++) {
                    $siteCodeVal = $dataArray[$r, $siteCodeCol] 
                    
                    if (![string]::IsNullOrWhiteSpace($siteCodeVal)) {
                        $sc = $siteCodeVal.ToString().Trim()
                        
                        # NEW: If we found a region here, memorize it in our dictionary!
                        $reg = ""
                        if ($regionCol -gt 0) {
                            $regVal = $dataArray[$r, $regionCol] 
                            if (![string]::IsNullOrWhiteSpace($regVal)) {
                                $reg = $regVal.ToString().Trim()
                                $siteCodeRegionMap[$sc.ToUpper()] = $reg
                            }
                        }

                        $uniqueKey = "$datasetName|$sc"
                        if (-not $existingRecords.Contains($uniqueKey)) {
                            [void]$existingRecords.Add($uniqueKey) 
                            
                            $newDataToAppend += [PSCustomObject]@{
                                DatasetName = $datasetName
                                SiteCode = $sc
                                Region = $reg
                            }
                        }
                    }
                }
            } else {
                Write-Host "  -> Sheet '$($ws.Name)': Skipped (Could not find 'Site Code' header)" -ForegroundColor DarkGray
            }
        }
        $wb.Close($false) 
    }

    # =====================================================================
    # 3. Write Data to Output File
    # =====================================================================
    Write-Host "`n" 
    if ($newDataToAppend.Count -gt 0) {
        Write-Host "Adding $($newDataToAppend.Count) new unique records to the output file..." -ForegroundColor Cyan
        
        $xlUp = -4162
        $startRow = $outputWs.Cells.Item($outputWs.Rows.Count, 2).End($xlUp).Row + 1
        if ($startRow -lt 2) { $startRow = 2 }

        foreach ($item in $newDataToAppend) {
            $outputWs.Cells.Item($startRow, 1).Value2 = $item.DatasetName
            $outputWs.Cells.Item($startRow, 2).Value2 = $item.SiteCode
            $outputWs.Cells.Item($startRow, 3).Value2 = $item.Region
            $startRow++
        }
    } else {
        Write-Host "No new records found. Moving to region mapping..." -ForegroundColor Cyan
    }

    # =====================================================================
    # 4. NEW: Cross-Reference and Backfill Missing Regions
    # =====================================================================
    $finalLastRow = $outputWs.Cells.Item($outputWs.Rows.Count, 2).End($xlUp).Row
    if ($finalLastRow -ge 2 -and $siteCodeRegionMap.Count -gt 0) {
        Write-Host "Cross-referencing and filling in missing Regions..." -ForegroundColor Cyan
        
        # Read columns B and C to check for blanks
        $range = $outputWs.Range("B2:C$finalLastRow")
        $finalValues = $range.Value2
        $mappedCount = 0

        if ($finalValues -is [array]) {
            for ($i = 1; $i -le $finalValues.GetLength(0); $i++) {
                $sc = if ($null -ne $finalValues[$i, 1]) { $finalValues[$i, 1].ToString().Trim() } else { "" }
                $reg = if ($null -ne $finalValues[$i, 2]) { $finalValues[$i, 2].ToString().Trim() } else { "" }
                
                # If the region cell is blank, check if we know the region from elsewhere
                if ([string]::IsNullOrWhiteSpace($reg) -and ![string]::IsNullOrWhiteSpace($sc)) {
                    $upperSc = $sc.ToUpper()
                    if ($siteCodeRegionMap.ContainsKey($upperSc)) {
                        # $i + 1 because the array starts at 1, but row starts at 2
                        $outputWs.Cells.Item($i + 1, 3).Value2 = $siteCodeRegionMap[$upperSc]
                        $mappedCount++
                    }
                }
            }
        }
        Write-Host "Successfully mapped missing regions for $mappedCount rows!" -ForegroundColor Green
    }
    
    $outputWs.Columns.AutoFit() | Out-Null

    # =====================================================================
    # Save & Cleanup
    # =====================================================================
    $xlOpenXMLWorkbook = 51
    if (Test-Path $outputPath) {
        $outputWb.Save()
        Write-Host "Output file updated successfully at $outputPath" -ForegroundColor Green
    } else {
        $outputWb.SaveAs($outputPath, $xlOpenXMLWorkbook)
        Write-Host "New output file created successfully at $outputPath" -ForegroundColor Green
    }
    
    $outputWb.Close($false)

} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Write-Host "Script execution completed." -ForegroundColor Green
}