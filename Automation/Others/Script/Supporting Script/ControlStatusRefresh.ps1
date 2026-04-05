# ==========================================================
# Script Name : ControlStatusRefresh.ps1
# Version     : 2.1 (Fixed Export-Excel Dropped Columns)
# ==========================================================

Clear-Host
Write-Host "=== Control Status Refresh (Smart Extract) ===" -ForegroundColor Cyan

# ================= CONFIG =================
$BasePath        = "C:\Temp\Scripts\Automation"
$MasterDashboard = "$BasePath\Master_Dashboard.xlsx"
$ControlMapping  = "$BasePath\Input\ControlMapping.xlsx"
$ControlDataPath = "$BasePath\Input\ControlMappingData"

Import-Module ImportExcel -ErrorAction Stop

# ================= CACHE DATASETS =================
$DatasetCache = @{}

# ================= LOAD MASTER DASHBOARD =================
Write-Host "Loading Master Dashboard..."
$master = Import-Excel $MasterDashboard -WorksheetName "Dashboard"

# [CRITICAL FIX] Add new columns to the ENTIRE master array so Export-Excel sees them
Write-Host "Validating dashboard columns..."
foreach ($mRow in $master) {
    foreach ($col in @("Ctrl Stts Cd", "Control Status Summary")) {
        if ($null -eq $mRow.PSobject.Properties[$col]) {
            $mRow | Add-Member -MemberType NoteProperty -Name $col -Value ""
        }
    }
}

$latestRunCycle = $master | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 | Select-Object -ExpandProperty "Run Cycle"
$currentRows = $master | Where-Object { $_."Run Cycle" -eq $latestRunCycle }
$descMap = Import-Excel $ControlMapping

# ================= PROCESS HOSTS =================
foreach ($row in $currentRows) {
    
    # Extract Master Hostname safely
    $masterHost = [string]$row.Hostname
    if ([string]::IsNullOrWhiteSpace($masterHost)) { continue }
    $masterHost = $masterHost.Trim().ToUpper()

    $controlName = $row."Control Name"
    if (-not $controlName -and $descMap) {
        $match = $descMap | Where-Object { $_."Control Description" -eq $row.Description } | Select-Object -First 1
        if ($match) { $controlName = $match."Control Name" }
    }

    if (-not $controlName) { continue }

    # ================= SMART FILE LOADING & INDEXING =================
    if (-not $DatasetCache.ContainsKey($controlName)) {
        $ctrlFile = Join-Path $ControlDataPath "$controlName.xlsx"
        if (Test-Path $ctrlFile) {
            Write-Host "Caching and Indexing dataset: $controlName..." -ForegroundColor Gray
            
            $tempData = Import-Excel $ctrlFile
            if ($tempData -and $tempData.Count -gt 0) {
                
                # SMART IMPORT: Check if actual headers got pushed to Row 2
                $propString = ($tempData[0].PSObject.Properties.Name) -join "|"
                if ($propString -notmatch "(?i)Computer|Host|OS Build|Ctrl") {
                    Write-Host "  -> Title Row detected. Adjusting import to Row 2..." -ForegroundColor DarkGray
                    $tempData = Import-Excel $ctrlFile -StartRow 2
                }

                # FIND HOST COLUMN (Ignores hidden trailing spaces in the header)
                $hostCol = $null
                foreach ($p in $tempData[0].PSObject.Properties.Name) {
                    if ($p.Trim() -match "(?i)^(Computer Name|Hostname|Name)$") {
                        $hostCol = $p
                        break
                    }
                }

                # BUILD HIGH-SPEED LOOKUP DICTIONARY
                $fastLookup = @{}
                if ($hostCol) {
                    foreach ($record in $tempData) {
                        $val = [string]$record.$hostCol
                        if (-not [string]::IsNullOrWhiteSpace($val)) {
                            $fastKey = $val.Trim().ToUpper()
                            if (-not $fastLookup.ContainsKey($fastKey)) {
                                $fastLookup[$fastKey] = $record
                            }
                        }
                    }
                }
                $DatasetCache[$controlName] = $fastLookup
            } else {
                $DatasetCache[$controlName] = @{}
            }
        } else { 
            $DatasetCache[$controlName] = @{} 
        }
    }

    # ================= FAST MATCHING & EXTRACTION =================
    $lookupCache = $DatasetCache[$controlName]

    if ($lookupCache -and $lookupCache.Count -gt 0) {
        # O(1) Instant Lookup instead of scanning 20,000 rows
        $hostData = $lookupCache[$masterHost]

        if ($hostData) {
            $sumCtrlStt = ""
            $sumLstHrt  = ""
            $sumOsBuild = ""

            # Extract values dynamically to ignore spaces in column names
            foreach ($p in $hostData.PSObject.Properties) {
                $cleanName = $p.Name.Trim()
                if ($cleanName -match "(?i)Ctrl Stts")  { $sumCtrlStt = [string]$p.Value }
                if ($cleanName -match "(?i)Lst Hrt Bt") { $sumLstHrt  = [string]$p.Value }
                if ($cleanName -match "(?i)OS Build")   { $sumOsBuild = [string]$p.Value }
            }

            $row."Ctrl Stts Cd" = $sumCtrlStt
            $row."Control Status Summary" = "Lst Hrt Bt Dt: $sumLstHrt`nOS Build Nm: $sumOsBuild`nCtrl Stts Cd: $sumCtrlStt"
        }
        else {
            Write-Host "No match for [$masterHost] in $controlName" -ForegroundColor Yellow
        }
    }
}

# ================= SAVE UPDATED DASHBOARD =================
Write-Host "Updating Master Dashboard..." -ForegroundColor Cyan
$master | Export-Excel $MasterDashboard -WorksheetName "Dashboard" -AutoSize -BoldTopRow -FreezeTopRow -ClearSheet

Write-Host "Control Status Refresh completed successfully." -ForegroundColor Green