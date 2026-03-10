#Requires -Version 5.1
# =====================================================================
# WINDOWS PATCH AUTOMATION HELPER TOOL
# Version     : 4.0.0 (Ultimate Build with RENAME BLOCK & Dynamic Headers)
# =====================================================================

$ConfigPath = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\PathVariables.ps1"
if (Test-Path "$PSScriptRoot\Input\PathVariables.ps1") { $ConfigPath = "$PSScriptRoot\Input\PathVariables.ps1" }
elseif (Test-Path "$PSScriptRoot\..\Input\PathVariables.ps1") { $ConfigPath = "$PSScriptRoot\..\Input\PathVariables.ps1" }

. $ConfigPath
Import-Module ImportExcel -ErrorAction Stop

$global:TargetTZ = "India Standard Time"
$global:SourceTZ = "UTC"

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

function Write-ErrorLog ($Message) {
    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -Path $global:ErrorLog -Value "[$Timestamp] ERROR: $Message"
}

function Get-TimeWindowString ([int]$startHour, [int]$duration, $tzAbbrev) {
    $endHour = ($startHour + $duration) % 24
    $startStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $startHour -Minute 0 -Second 0).ToString("hh:mm tt")
    $endStr = (Get-Date -Year 2000 -Month 1 -Day 1 -Hour $endHour -Minute 0 -Second 0).ToString("hh:mm tt")
    return "$startStr - $endStr $tzAbbrev"
}

# ==============================================================================
# MAIN MENU
# ==============================================================================

while ($true) {
    Clear-Host
    
    $tzObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ) } catch { [System.TimeZoneInfo]::Local }
    $tzAbbrev = if ($tzObj.Id -eq "India Standard Time") { "IST" } elseif ($tzObj.Id -eq "Eastern Standard Time") { "EST" } else { $tzObj.Id }

    Write-Host "=== WINDOWS PATCH AUTOMATION HELPER TOOL ===" -ForegroundColor Cyan
    Write-Host "Current Target Time Zone: $($tzObj.DisplayName) ($tzAbbrev)`n" -ForegroundColor DarkCyan
    
    Write-Host "1 - Configure Time Zones" 
    Write-Host "    (Sets the source and target time zones for accurate heartbeat conversion)" -ForegroundColor Gray
    
    Write-Host "2 - Auto-Rename Extracts (OLD RENAME BLOCK)"
    Write-Host "    (Safely scans internal files for CSEC Control Names and renames them)" -ForegroundColor Gray
    
    Write-Host "3 - Extract Site Code and Region"
    Write-Host "    (Extracts unique Site Codes and Regions using dynamic header hunting)" -ForegroundColor Gray
    
    Write-Host "4 - Generate Full Analytics"
    Write-Host "    (Compiles the Unified Inventory and calculates the 4-hour optimal patch window)" -ForegroundColor Gray
    
    Write-Host "5 - Run End-to-End Pipeline"
    Write-Host "    (Executes renaming, site extraction, and analytics sequentially)" -ForegroundColor Gray
    
    Write-Host "6 - Exit"

    $choice = Read-Host "`nSelect option"
    if ($choice -eq "6") { 
        Write-Host "Exiting gracefully..." -ForegroundColor Green
        break 
    }

    # ================= STAGE 1: CHANGE TIME ZONE =================
    if ($choice -eq "1") {
        Write-Host "`n[STAGE 1] Change Target Time Zone..." -ForegroundColor Cyan
        Write-Host "Standard Options: 'India Standard Time', 'Eastern Standard Time', 'UTC', etc." -ForegroundColor DarkGray
        $newTZ = Read-Host "Enter exact Time Zone ID (or press Enter to cancel)"
        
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

    # ================= STAGE 2: BACKUP & RENAME (OLD RENAME BLOCK) =================
    if ($choice -in @("2","5")) {
        Write-Host "`n[STAGE 2] Backing up and renaming raw files..." -ForegroundColor Cyan
        
        if (!(Test-Path $global:BackupPath)) { New-Item $global:BackupPath -ItemType Directory -Force | Out-Null }
        if (!(Test-Path $global:InputFolder)) { New-Item $global:InputFolder -ItemType Directory -Force | Out-Null }
        
        $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
        $totalFiles = $files.Count
        $counter = 1

        foreach ($file in $files) {
            Write-Progress -Activity "Renaming Files" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)
            
            try {
                # RENAME BLOCK LOGIC: Fast scan 20x15 grid for CSEC pattern
                $peekData = Import-Excel $file.FullName -EndRow 20 -EndColumn 15 -NoHeader -ErrorAction Stop
                $foundControlName = $null

                foreach ($row in $peekData) {
                    foreach ($prop in $row.PSObject.Properties) {
                        $val = [string]$prop.Value
                        if ($val.Trim() -match "(?i)^CSEC[\.\-][A-Z0-9\.\-]+$") {
                            $foundControlName = $val.Trim() -replace '[\\\/\:\*\?\"<>\|]', ''
                            break
                        }
                    }
                    if ($foundControlName) { break }
                }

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

    # ================= STAGE 3 & 4: INVENTORY, HEADERS & ANALYTICS =================
    if ($choice -in @("3","4","5")) {
        Write-Host "`n[STAGE 3 & 4] Building Unified Inventory & Analytics..." -ForegroundColor Cyan
        
        $existingHostRecords = New-Object System.Collections.Generic.HashSet[string]
        $allUniqueSiteCodes = New-Object System.Collections.Generic.HashSet[string]
        $siteCodeRegionMap = @{}
        $inventoryData = @()
        $regionStats = @{}

        $tzSourceObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:SourceTZ) } catch { [System.TimeZoneInfo]::Utc }
        $tzTargetObj = try { [System.TimeZoneInfo]::FindSystemTimeZoneById($global:TargetTZ) } catch { [System.TimeZoneInfo]::Local }

        $files = Get-ChildItem -Path $global:InputFolder -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" -and $_.Name -ne "SiteCode&Region.xlsx" }
        $totalFiles = $files.Count
        $counter = 1

        foreach ($file in $files) {
            Write-Progress -Activity "Extracting Data" -Status "Processing: $($file.Name)" -PercentComplete (($counter / ($totalFiles + 1)) * 100)
            
            try {
                # DYNAMIC HEADER HUNT: Scan first 15 rows for the true header
                $headerRow = 0
                $huntData = Import-Excel $file.FullName -EndRow 15 -NoHeader -ErrorAction SilentlyContinue
                $rIdx = 1
                
                if ($huntData) {
                    foreach ($row in $huntData) {
                        $rowStr = ($row.PSObject.Properties.Value -join " ")
                        if ($rowStr -match "(?i)Site\s*Code" -or $rowStr -match "(?i)(Computer|Host)\s*Name") {
                            $headerRow = $rIdx
                            break
                        }
                        $rIdx++
                    }
                }

                if ($headerRow -gt 0) {
                    $DatasetName = $file.BaseName
                    $data = Import-Excel $file.FullName -StartRow $headerRow -ErrorAction Stop

                    foreach ($row in $data) {
                        $sc = ""; $reg = ""; $compName = ""; $hrtBtStr = ""; $heartbeatHour = -1
                        
                        foreach ($prop in $row.PSObject.Properties) {
                            $colName = $prop.Name.Trim()
                            $val = [string]$prop.Value

                            if ($colName -match "(?i)Site\s*Code") { $sc = $val }
                            if ($colName -match "(?i)Region") { $reg = $val }
                            if ($colName -match "(?i)(Computer|Host)\s*Name") { $compName = $val }
                            if ($colName -match "(?i)Lst\s*Hrt\s*Bt|Last\s*Heartbeat") { 
                                
                                $rawDate = $prop.Value
                                $parsedDate = $null
                                
                                if ($rawDate -is [datetime]) { $parsedDate = $rawDate }
                                elseif ($rawDate -is [double]) { $parsedDate = [datetime]::FromOADate($rawDate) }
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

                        if (![string]::IsNullOrWhiteSpace($sc)) {
                            $cleanSc = $sc.Trim().ToUpper()
                            [void]$allUniqueSiteCodes.Add($cleanSc)
                            if (![string]::IsNullOrWhiteSpace($reg)) { $siteCodeRegionMap[$cleanSc] = $reg.Trim() }
                        }

                        if (![string]::IsNullOrWhiteSpace($compName) -or ![string]::IsNullOrWhiteSpace($sc)) {
                            $safeSc = if ([string]::IsNullOrWhiteSpace($sc)) { "UNKNOWN" } else { $sc.Trim().ToUpper() }
                            $safeComp = if ([string]::IsNullOrWhiteSpace($compName)) { "NO_HOST" } else { $compName.Trim() }
                            
                            $uniqueKey = "$DatasetName|$safeSc|$safeComp"
                            
                            if (-not $existingHostRecords.Contains($uniqueKey)) {
                                [void]$existingHostRecords.Add($uniqueKey) 
                                
                                $finalReg = if ($siteCodeRegionMap.ContainsKey($safeSc)) { $siteCodeRegionMap[$safeSc] } else { $reg }
                                
                                $inventoryData += [PSCustomObject]@{ 
                                    "Dataset Name" = $DatasetName; "Site Code" = $safeSc; 
                                    "Computer Name" = $safeComp; "Lst Hrt Bt Dt ($tzAbbrev)" = $hrtBtStr; 
                                    "Region" = $finalReg 
                                }

                                if ($heartbeatHour -ge 0 -and $heartbeatHour -le 23) {
                                    $evalReg = if ([string]::IsNullOrWhiteSpace($finalReg)) { "UNKNOWN" } else { $finalReg }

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

        Write-Host "`n[STAGE 5] Generating Output & Dashboards..." -ForegroundColor Cyan
        
        $sheet1Data = @()
        foreach ($sc in ($allUniqueSiteCodes | Sort-Object)) {
            $sheet1Data += [PSCustomObject]@{ "Site Code" = $sc; "Region" = if ($siteCodeRegionMap.ContainsKey($sc)) { $siteCodeRegionMap[$sc] } else { "" } }
        }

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

        Write-Host "Saving Excel file..." -ForegroundColor DarkGray
        $OutDir = Split-Path $global:OutputFile -Parent
        if (!(Test-Path $OutDir)) { New-Item $OutDir -ItemType Directory -Force | Out-Null }

        if (Test-Path $global:OutputFile) { Remove-Item $global:OutputFile -Force -ErrorAction SilentlyContinue }

        if ($choice -in @("3","5")) {
            $sheet1Data | Export-Excel $global:OutputFile -WorksheetName "SiteCode&Region" -ClearSheet -BoldTopRow -FreezeTopRow
        }
        if ($choice -in @("4","5")) {
            $inventoryData | Export-Excel $global:OutputFile -WorksheetName "Unified Inventory" -ClearSheet -BoldTopRow -FreezeTopRow
            $analyticsData | Export-Excel $global:OutputFile -WorksheetName "Patch Analyzer" -ClearSheet -BoldTopRow -FreezeTopRow
        }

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

    Start-Sleep -Seconds 3
}