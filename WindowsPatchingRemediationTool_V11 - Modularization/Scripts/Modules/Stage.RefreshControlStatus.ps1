# This function runs Stage 4 of the process.
# It tries to rename raw control extract files, checks whether all needed
# dataset files exist, and then refreshes control status in the master data.
function Invoke-StageRefreshControlStatus {
    param(
        [string]$Choice,
        [array]$Master,
        [string]$RunCycle,
        [ref]$RanSomething,
        [ref]$MasterRef
    )

    # Run this stage only for menu choice 3 or 6.
    if ($Choice -in @("3","6")) {
        Write-Host "`n[STAGE 4] Auto-Renaming Extracts and Refreshing Control Status..." -ForegroundColor Cyan

        # Make sure the target folder for renamed control files exists.
        if (!(Test-Path $global:ControlDataPath)) {
            New-Item $global:ControlDataPath -ItemType Directory -Force | Out-Null
        }

        # If the raw extracts folder exists, look for Excel files inside it.
        if (Test-Path $global:RawExtractsPath) {
            # Skip temporary Excel files that usually start with ~.
            $rawFiles = Get-ChildItem -Path $global:RawExtractsPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }

            foreach ($file in $rawFiles) {
                try {
                    # Read only the first few rows to quickly find the control name.
                    $peekData = Import-Excel $file.FullName -EndRow 20 -NoHeader -ErrorAction Stop
                    $foundControlName = $null

                    foreach ($row in $peekData) {
                        foreach ($prop in $row.PSObject.Properties) {
                            # Look for a control name pattern like CSEC.xxx inside any cell.
                            $match = [regex]::Match([string]$prop.Value, "(?i)CSEC[\.\-][A-Z0-9\.\-]+")
                            if ($match.Success) {
                                # Clean the name so it can safely be used as a file name.
                                $foundControlName = ($match.Value.TrimEnd('.-')) -replace '[\\\/\:\*\?\"<>\|]',''
                                break
                            }
                        }

                        if ($foundControlName) {
                            break
                        }
                    }

                    if ($foundControlName) {
                        # Warning: This renames and moves the raw extract file. Change carefully.
                        Move-Item -Path $file.FullName -Destination (Join-Path $global:ControlDataPath "$foundControlName.xlsx") -Force
                        Write-Host "    [+] $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green
                    }
                }
                catch {
                    Write-ErrorLog "Rename failed for $($file.Name): $($_.Exception.Message)"
                }
            }
        }

        # Check whether every control listed in the dashboard dataset sheet has a matching file.
        if (Test-Path $global:MasterDashboard) {
            try {
                $sheet2Data = Import-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ErrorAction SilentlyContinue
                if ($sheet2Data) {
                    $missingFiles = @()

                    foreach ($s2row in $sheet2Data) {
                        $cc = [string]$s2row."Control Name"

                        # If the control name exists but its file is missing, track it.
                        if (![string]::IsNullOrWhiteSpace($cc) -and !(Test-Path (Join-Path $global:ControlDataPath "$cc.xlsx"))) {
                            $missingFiles += $cc
                        }
                    }

                    if ($missingFiles.Count -gt 0) {
                        Write-Host "  [!] Missing files:" -ForegroundColor Yellow
                        foreach ($mc in $missingFiles) {
                            Write-Host "      [ ] $mc.xlsx" -ForegroundColor Red
                        }
                    }
                    else {
                        Write-Host "  [OK] All dataset files present." -ForegroundColor Green
                    }
                }
            }
            catch {}
        }

        $RefreshCycle = $null
        if ($Choice -eq "6") {
            # For option 6, refresh the newest run cycle found in master data.
            $RefreshCycle = $Master | Where-Object { $_."Run Cycle" } | Sort-Object "Run Cycle" -Descending | Select-Object -First 1 -ExpandProperty "Run Cycle"
        }
        else {
            # For other allowed choices, use the run cycle passed into the function.
            $RefreshCycle = $RunCycle
        }

        Write-Host "  [..] Refreshing control status from dataset files (this can take a moment)..." -ForegroundColor DarkCyan

        # Warning: This refresh updates the master control status data. Change carefully.
        $updatedMaster = Invoke-ControlStatusRefresh -MasterRows $Master -TargetRunCycle $RefreshCycle
        $MasterRef.Value = $updatedMaster

        Write-Host "  [OK] Stage 4 complete." -ForegroundColor Green
        $RanSomething.Value = $true
    }
}
