# This function runs Stage 1 of the process.
# It reads the incident export file, looks for hostnames inside the incident text,
# tries to match each incident description to a control, and saves the results
# into the Hostnames output sheet.
function Invoke-StageExtractHostnames {
    param(
        [string]$Choice,
        [ref]$RanSomething
    )

    # Run this stage only when the user picks option 1 or option 3.
    # Option 1 = extract only
    # Option 3 = run the main multi-stage flow
    if ($choice -in @("1","3")) {
        Write-Host "`n[STAGE 1] Extracting hostnames from incident export..." -ForegroundColor Cyan

        # Make sure the incident export file exists before trying to read it.
        if (!(Test-Path $global:IncidentExport)) {
            Write-Host "  [!] Incident export not found: $global:IncidentExport" -ForegroundColor Red
            Write-Host "  Export from ServiceNow as Incident.xlsx and place in Input folder." -ForegroundColor Yellow
            Read-Host "  Press Enter..." | Out-Null
        } else {
            # Read all rows from the incident export file.
            $rows = Import-Excel $global:IncidentExport

            # This will hold the final extracted records.
            $output = @()

            foreach ($r in $rows) {
                # Skip rows that do not have an incident number.
                if (!$r.Number) { continue }

                $hostname = $null

                # Looks for a value like "Computer Name: ABC123" inside the incident description.
                # If found, store the hostname in uppercase for consistent matching later.
                if ($r.Description -match "Computer Name[:\s]+([A-Za-z0-9\-\.]+)") {
                    $hostname = $Matches[1].ToUpper()
                }

                # First, try to pull controls that are clearly mentioned in the incident text.
                $explicitControls = @(Get-ControlEntriesFromIncidentText -Text $r.Description -ControlMap $global:ControlMap)

                # Keep track of what was already added for this one incident row.
                # This helps prevent duplicate control names or duplicate description matches.
                $rowSeenControlNames = New-Object System.Collections.Generic.HashSet[string]
                $rowSeenDescriptions = New-Object System.Collections.Generic.HashSet[string]

                # This helper cleans description text so small differences
                # like punctuation, spacing, or letter case do not block a match.
                function _NormDesc ([string]$s) {
                    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
                    return (($s.ToLower() -replace '[^\w\s]',' ' -replace '\s+',' ').Trim())
                }

                foreach ($ctrl in $explicitControls) {
                    # Skip entries that do not have a usable control name.
                    if ([string]::IsNullOrWhiteSpace([string]$ctrl.ControlName)) { continue }

                    $ctrlNameKey = ([string]$ctrl.ControlName).Trim().ToUpper()

                    # If this control was already added for this incident row, skip it.
                    if ($rowSeenControlNames.Contains($ctrlNameKey)) { continue }

                    # Save this control name so it is not added again.
                    [void]$rowSeenControlNames.Add($ctrlNameKey)

                    # Also save the cleaned description text so later logic knows
                    # this description was already handled by an explicit control match.
                    $explicitDescNorm = _NormDesc ([string]$ctrl.ControlDescription)
                    if (-not [string]::IsNullOrWhiteSpace($explicitDescNorm)) {
                        [void]$rowSeenDescriptions.Add($explicitDescNorm)
                    }

                    # Add one output row for this incident and control.
                    # If there is no control description, use the control name as the description text.
                    $output += [PSCustomObject]@{
                        Incident    = $r.Number
                        Hostname    = $hostname
                        Description = if ([string]::IsNullOrWhiteSpace([string]$ctrl.ControlDescription)) {
                            $ctrl.ControlName
                        }
                        else {
                            "$($ctrl.ControlDescription) ($($ctrl.ControlName))"
                        }
                        ControlName = $ctrl.ControlName
                    }
                }

                # Next, extract description text that might map to controls.
                $descList = Get-DescriptionsFromIncidentText -Text $r.Description -ControlMap $global:ControlMap

                # If no descriptions were found, still run one pass with $null.
                # This keeps the flow steady for the rest of the logic.
                if (-not $descList -or $descList.Count -eq 0) {
                    $descList = @($null)
                }

                foreach ($desc in $descList) {
                    $mappedControls = $null
                    $mapTier = ""

                    # Skip descriptions already covered by the earlier explicit control match step.
                    if ($desc -and $rowSeenDescriptions.Contains((_NormDesc $desc))) {
                        continue
                    }

                    if ($desc -and $global:ControlMap) {
                        # Tier 1: exact description match.
                        $mappedControls = $global:ControlMap | Where-Object { $_."Control Description" -eq $desc }
                        if ($mappedControls) { $mapTier = "T1-Exact" }

                        if (-not $mappedControls) {
                            # Tier 2: softer text match after normalizing both sides.
                            function _Norm ([string]$s) { ($s.ToLower() -replace '[^\w\s]',' ' -replace '\s+',' ').Trim() }
                            $normDesc = _Norm $desc
                            $mappedControls = $global:ControlMap | Where-Object { (_Norm $_."Control Description") -eq $normDesc }
                            if ($mappedControls) { $mapTier = "T2-Fuzzy" }
                        }

                        if (-not $mappedControls) {
                            # Tier 3: keyword-based match as a final fallback.
                            $mappedControls = Find-ControlMapping -DescriptionText $desc -ControlMap $global:ControlMap
                            if ($mappedControls) { $mapTier = "T3-Keyword" }
                        }
                    }

                    if ($mappedControls) {
                        # Show a message only when the match needed something other than exact matching.
                        if ($mapTier -ne "T1-Exact") {
                            Write-Host "    [~] $hostname mapped via $mapTier --> $desc" -ForegroundColor Yellow
                        }

                        foreach ($m in $mappedControls) {
                            $mappedControlName = ([string]$m."Control Name").Trim().ToUpper()

                            # Do not add the same mapped control twice for one incident row.
                            if ($rowSeenControlNames.Contains($mappedControlName)) {
                                continue
                            }

                            [void]$rowSeenControlNames.Add($mappedControlName)

                            # Add the matched control into the output list.
                            $output += [PSCustomObject]@{
                                Incident    = $r.Number
                                Hostname    = $hostname
                                Description = "$($m.'Control Description') ($($m.'Control Name'))"
                                ControlName = $m."Control Name"
                            }
                        }
                    }
                    elseif ($hostname -and $desc) {
                        # If there is a hostname and description but no control mapping was found,
                        # still keep the row so the missing mapping is visible for review.
                        Write-Host "    [!] $hostname -- no mapping for: $desc" -ForegroundColor Red
                        $output += [PSCustomObject]@{
                            Incident    = $r.Number
                            Hostname    = $hostname
                            Description = $desc
                            ControlName = $null
                        }
                    }
                }
            }

            if (@($output).Count -eq 0) {
                Write-Host "  No hostnames extracted." -ForegroundColor Yellow
            }
            else {
                # Warning: This writes the Hostnames output sheet and clears the old sheet first.
                # Change carefully because this is the main Stage 1 output file.
                $output |
                    Sort-Object Incident, Hostname, ControlName -Unique |
                    Export-Excel $global:HostnameFile `
                        -WorksheetName Hostnames `
                        -AutoSize `
                        -ClearSheet `
                        -BoldTopRow

                $hnPkg = $null
                try {
                    $hnPkg = Open-ExcelPackage $global:HostnameFile
                    $hnWs  = $hnPkg.Workbook.Worksheets["Hostnames"]
                    if ($hnWs -and $hnWs.Dimension) {
                        # Keep long text on one line and adjust column widths for readability.
                        $hnWs.Cells[$hnWs.Dimension.Address].Style.WrapText = $false
                        $hnWs.Cells.AutoFitColumns(12,50)
                    }
                    $hnPkg.Save()
                }
                catch { }
                finally {
                    if ($hnPkg) { $hnPkg.Dispose() }

                    # Release the Excel file cleanly after saving.
                    [System.GC]::Collect()
                    [System.GC]::WaitForPendingFinalizers()
                }

                Write-Host "  Extracted $(@($output).Count) records." -ForegroundColor Green

                # Build a unique control list from the extracted output.
                # This list is later used in the Tableau dataset sheet.
                $uniqueControls = @($output | Where-Object { $_.ControlName } | Select-Object -ExpandProperty ControlName -Unique | Sort-Object)
                if ($uniqueControls.Count -gt 0 -and (Test-Path $global:MasterDashboard)) {
                    try {
                        # Warning: This refreshes the "Download Dataset from Tableau" sheet.
                        # It clears the old contents and replaces them with the latest control list.
                        $uniqueControls | ForEach-Object { [PSCustomObject]@{ "Control Name" = $_ } } |
                            Export-Excel $global:MasterDashboard -WorksheetName "Download Dataset from Tableau" -ClearSheet -BoldTopRow -FreezeTopRow -TableName "DownloadDatasetTbl" -TableStyle Medium2

                        # Apply normal workbook formatting to the refreshed sheet.
                        Format-DashboardSheet -FilePath $global:MasterDashboard -SheetName "Download Dataset from Tableau"
                    } catch {}
                }
            }

            Write-Host "  [OK] Stage 1 complete." -ForegroundColor Green
            $RanSomething.Value = $true
        }
    }

}
