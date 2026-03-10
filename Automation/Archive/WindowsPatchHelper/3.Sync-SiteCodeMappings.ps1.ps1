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

# Memory lists to track data across both sheets
$existingRecords = New-Object System.Collections.Generic.HashSet[string]
$allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
$siteCodeRegionMap = @{}
$newDataToAppend = @()

try {
    # =====================================================================
    # 1. Setup the Output File (Two Sheets)
    # =====================================================================
    if (Test-Path $outputPath) {
        Write-Host "Found existing output file. Reading existing records..." -ForegroundColor Yellow
        $outputWb = $excel.Workbooks.Open($outputPath)
        
        # Assign existing sheets to variables
        $sheet1 = $outputWb.Sheets.Item("SiteCode&Region")
        $sheet2 = $outputWb.Sheets.Item("With Control Names")
        
        # Read Sheet 2 to memorize existing detailed records and regions
        $xlUp = -4162
        $lastRow2 = $sheet2.Cells.Item($sheet2.Rows.Count, 2).End($xlUp).Row
        
        if ($lastRow2 -ge 2) {
            $range = $sheet2.Range("A2:C$lastRow2")
            $values = $range.Value2
            
            if ($values -is [array]) {
                for ($i = 1; $i -le $values.GetLength(0); $i++) {
                    $ds = if ($null -ne $values[$i, 1]) { $values[$i, 1].ToString().Trim() } else { "" }
                    $sc = if ($null -ne $values[$i, 2]) { $values[$i, 2].ToString().Trim() } else { "" }
                    $reg = if ($null -ne $values[$i, 3]) { $values[$i, 3].ToString().Trim() } else { "" }
                    
                    if (![string]::IsNullOrWhiteSpace($sc)) { 
                        [void]$existingRecords.Add("$ds|$sc") 
                        [void]$allUniqueSiteCodes.Add($sc)
                        
                        if (![string]::IsNullOrWhiteSpace($reg)) {
                            $siteCodeRegionMap[$sc.ToUpper()] = $reg
                        }
                    }
                }
            }
        }
    } else {
        Write-Host "Output file not found. A new one will be created with two sheets." -ForegroundColor Yellow
        $outputWb = $excel.Workbooks.Add()
        
        # Setup Sheet 1 (Unique Master List)
        $sheet1 = $outputWb.Sheets.Item(1)
        $sheet1.Name = "SiteCode&Region"
        
        # Setup Sheet 2 (Detailed Data)
        $sheet2 = $outputWb.Sheets.Add([Type]::Missing, $sheet1)
        $sheet2.Name = "With Control Names"
        
        # Set Headers for Sheet 2
        $sheet2.Cells.Item(1, 1).Value2 = "Dataset Name"
        $sheet2.Cells.Item(1, 2).Value2 = "Site Code"
        $sheet2.Cells.Item(1, 3).Value2 = "Region"
        $sheet2.Range("A1:C1").Font.Bold = $true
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

            # DYNAMIC ROW HUNTING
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

                Write-Host "  -> Sheet '$($ws.Name)': Found Dataset '$datasetName'" -ForegroundColor Gray

                # Extract Data
                for ($r = ($headerRow + 1); $r -le $wsLastRow; $r++) {
                    $siteCodeVal = $dataArray[$r, $siteCodeCol] 
                    
                    if (![string]::IsNullOrWhiteSpace($siteCodeVal)) {
                        $sc = $siteCodeVal.ToString().Trim()
                        [void]$allUniqueSiteCodes.Add($sc) # Track for Sheet 1
                        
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
            }
        }
        $wb.Close($false) 
    }

    # =====================================================================
    # 3. Write Data to Sheet 2 (Detailed Data & Backfill Regions)
    # =====================================================================
    Write-Host "`nUpdating 'With Control Names' Sheet..." -ForegroundColor Cyan
    $xlUp = -4162
    
    if ($newDataToAppend.Count -gt 0) {
        $startRow = $sheet2.Cells.Item($sheet2.Rows.Count, 2).End($xlUp).Row + 1
        if ($startRow -lt 2) { $startRow = 2 }

        foreach ($item in $newDataToAppend) {
            $sheet2.Cells.Item($startRow, 1).Value2 = $item.DatasetName
            $sheet2.Cells.Item($startRow, 2).Value2 = $item.SiteCode
            $sheet2.Cells.Item($startRow, 3).Value2 = $item.Region
            $startRow++
        }
    }
    
    # Backfill missing regions in Sheet 2
    $finalLastRow2 = $sheet2.Cells.Item($sheet2.Rows.Count, 2).End($xlUp).Row
    if ($finalLastRow2 -ge 2 -and $siteCodeRegionMap.Count -gt 0) {
        $range = $sheet2.Range("B2:C$finalLastRow2")
        $finalValues = $range.Value2
        if ($finalValues -is [array]) {
            for ($i = 1; $i -le $finalValues.GetLength(0); $i++) {
                $sc = if ($null -ne $finalValues[$i, 1]) { $finalValues[$i, 1].ToString().Trim() } else { "" }
                $reg = if ($null -ne $finalValues[$i, 2]) { $finalValues[$i, 2].ToString().Trim() } else { "" }
                
                if ([string]::IsNullOrWhiteSpace($reg) -and ![string]::IsNullOrWhiteSpace($sc)) {
                    $upperSc = $sc.ToUpper()
                    if ($siteCodeRegionMap.ContainsKey($upperSc)) {
                        $sheet2.Cells.Item($i + 1, 3).Value2 = $siteCodeRegionMap[$upperSc]
                    }
                }
            }
        }
    }
    $sheet2.Columns.AutoFit() | Out-Null

    # =====================================================================
    # 4. Write Data to Sheet 1 (Unique, Sorted Site Codes & Regions)
    # =====================================================================
    Write-Host "Rebuilding 'SiteCode&Region' Sheet (Unique and Sorted)..." -ForegroundColor Cyan
    
    # Clear the entire sheet to rebuild it fresh and perfectly sorted
    $sheet1.UsedRange.ClearContents() | Out-Null
    
    # Set Headers
    $sheet1.Cells.Item(1, 1).Value2 = "Site Code"
    $sheet1.Cells.Item(1, 2).Value2 = "Region"
    $sheet1.Range("A1:B1").Font.Bold = $true

    # Sort the unique Site Codes alphabetically
    $sortedSiteCodes = $allUniqueSiteCodes | Sort-Object
    
    $r = 2
    foreach ($sc in $sortedSiteCodes) {
        $sheet1.Cells.Item($r, 1).Value2 = $sc
        
        # Attach the region if we have one in our dictionary, otherwise leave blank
        $reg = ""
        if ($siteCodeRegionMap.ContainsKey($sc.ToUpper())) {
            $reg = $siteCodeRegionMap[$sc.ToUpper()]
        }
        $sheet1.Cells.Item($r, 2).Value2 = $reg
        $r++
    }
    
    $sheet1.Columns.AutoFit() | Out-Null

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