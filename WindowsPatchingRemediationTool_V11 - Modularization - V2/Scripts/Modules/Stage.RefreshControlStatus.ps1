# Stage.RefreshControlStatus.ps1

function Invoke-StageRefreshControlStatus {
    param(
        [string]$Choice,
        [array]$Master,
        [string]$RunCycle,
        [ref]$RanSomething,
        [ref]$MasterRef
    )

    if ($Choice -in @("3","6")) {
        Write-Host "`n[STAGE 4] Auto-Renaming Extracts and Refreshing Control Status..." -ForegroundColor Cyan

        if (!(Test-Path $global:ControlDataPath)) {
            New-Item $global:ControlDataPath -ItemType Directory -Force | Out-Null
        }

        $renamedCount = 0
        $unmatchedRawFiles = @()

        if (Test-Path $global:RawExtractsPath) {
            $rawFiles = Get-ChildItem -Path $global:RawExtractsPath -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~" }

            foreach ($file in $rawFiles) {
                try {
                    $peekData = Import-Excel $file.FullName -EndRow 20 -NoHeader -ErrorAction Stop
                    $foundControlName = $null

                    foreach ($row in $peekData) {
                        foreach ($prop in $row.PSObject.Properties) {
                            $match = [regex]::Match([string]$prop.Value, "(?i)CSEC[\.\-][A-Z0-9\.\-]+")
                            if ($match.Success) {
                                $foundControlName = ($match.Value.TrimEnd('.-')) -replace '[\\\/\:\*\?\"<>\|]',''
                                break
                            }
                        }

                        if ($foundControlName) {
                            break
                        }
                    }

                    if ($foundControlName) {
                        Move-Item -Path $file.FullName -Destination (Join-Path $global:ControlDataPath "$foundControlName.xlsx") -Force
                        Write-Host "    [+] $($file.Name) --> $foundControlName.xlsx" -ForegroundColor Green
                        $renamedCount++
                    }
                    else {
                        $unmatchedRawFiles += $file.Name
                        Write-Host "    [!] Could not identify control name inside $($file.Name). File was not renamed." -ForegroundColor Yellow
                    }
                }
                catch {
                    Write-ErrorLog "Rename failed for $($file.Name): $($_.Exception.Message)"
                    Write-Host "    [!] Rename failed for $($file.Name)" -ForegroundColor Red
                }
            }
        }

        if ($renamedCount -gt 0) {
            Write-Host "  [OK] Renamed $renamedCount raw extract file(s)." -ForegroundColor Green
        }

        if ($unmatchedRawFiles.Count -gt 0) {
            Write-Host "  [!] Some raw extract files could not be matched to a control name." -ForegroundColor Yellow
        }

        $missingFiles = @()

        if (Test-Path $global:MasterDashboard) {
            try {
                $sheet2Data = Import-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ErrorAction SilentlyContinue
                if ($sheet2Data) {
                    foreach ($s2row in $sheet2Data) {
                        $cc = [string]$s2row."Control Name"
                        if (![string]::IsNullOrWhiteSpace($cc) -and !(Test-Path (Join-Path $global:ControlDataPath "$cc.xlsx"))) {
                            $missingFiles += $cc
                        }
                    }

                    if ($missingFiles.Count -gt 0) {
                        Write-Host "  [!] Missing dataset files:" -ForegroundColor Yellow
                        foreach ($mc in $missingFiles) {
                            Write-Host "      [ ] $mc.xlsx" -ForegroundColor Red
                        }
                        Write-Host "  [!] Refresh will continue, but rows for missing control files may remain blank or show no dataset match." -ForegroundColor Yellow
                    }
                    else {
                        Write-Host "  [OK] All dataset files expected by the dashboard are present." -ForegroundColor Green
                    }
                }
                else {
                    Write-Host "  [!] Download Dataset from Tableau sheet is empty or not available." -ForegroundColor Yellow
                }
            }
            catch {
                Write-Host "  [!] Could not read the Download Dataset from Tableau sheet." -ForegroundColor Yellow
            }
        }

        $RefreshCycle = $null
        if ($Choice -eq "6") {
            $RefreshCycle = $Master |
                Where-Object { $_."Run Cycle" } |
                Sort-Object "Run Cycle" -Descending |
                Select-Object -First 1 -ExpandProperty "Run Cycle"
        }
        else {
            $RefreshCycle = $RunCycle
        }

        if ([string]::IsNullOrWhiteSpace($RefreshCycle)) {
            Write-Host "  [!] No run cycle was found to refresh." -ForegroundColor Yellow
            $MasterRef.Value = $Master
            $RanSomething.Value = $true
            return
        }

        $targetRowCount = @(
            $Master | Where-Object { $_."Run Cycle" -eq $RefreshCycle }
        ).Count

        Write-Host "  [..] Refreshing control status from dataset files for run cycle: $RefreshCycle" -ForegroundColor DarkCyan
        Write-Host "  [..] Rows targeted for refresh: $targetRowCount" -ForegroundColor DarkGray

        $updatedMaster = Invoke-ControlStatusRefresh -MasterRows $Master -TargetRunCycle $RefreshCycle
        $MasterRef.Value = $updatedMaster

        Write-Host "  [OK] Stage 4 complete. Control status refresh finished for run cycle: $RefreshCycle" -ForegroundColor Green
        $RanSomething.Value = $true
    }
}
