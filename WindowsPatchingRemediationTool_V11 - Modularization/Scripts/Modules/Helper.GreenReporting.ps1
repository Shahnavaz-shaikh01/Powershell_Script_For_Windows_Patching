# ==============================================================================
# GREEN REPORTING ENGINE
# ==============================================================================
# Green Summary = latest run cycle only, one row per Incident + Hostname.
# Green History = APPEND-ONLY timestamped snapshots (see Build-GreenHistoryAppend).
#
# QUALIFICATION RULE (zero false positives)
#   For one Incident + Hostname group, look only at rows that have a Control Name.
#     - Any control RED/AMBER/OTHER  -> NOT reported.
#     - All GREEN                    -> "GREEN".
#     - GREEN + BLANK (no red/amber) -> "GREEN+BLANK" (review).
#     - All BLANK                    -> NOT reported.
# ==============================================================================

# This function makes one clean key from Incident and Hostname.
function Get-GreenSummaryNoteKey {
    param(
        [string]$Incident,
        [string]$Hostname
    )

    # Clean both values so matching stays steady.
    $inc  = if ([string]::IsNullOrWhiteSpace($Incident)) { '' } else { $Incident.Trim().ToUpper() }
    $hostKey = if ([string]::IsNullOrWhiteSpace($Hostname)) { '' } else { $Hostname.Trim().ToUpper() }

    # If either value is missing, no key can be made.
    if ([string]::IsNullOrWhiteSpace($inc) -or [string]::IsNullOrWhiteSpace($hostKey)) { return $null }

    return "$inc|$hostKey"
}

# This function reads saved Green Summary notes from the hidden notes sheet.
function Import-GreenSummaryNotes {
    param([string]$FilePath)

    $noteMap = @{}
    if (!(Test-Path $FilePath)) { return $noteMap }

    try {
        $rows = Import-Excel $FilePath -WorksheetName "GreenSummaryNotes" -ErrorAction SilentlyContinue
        foreach ($row in @($rows)) {
            $key = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
            if ([string]::IsNullOrWhiteSpace($key)) { continue }

            # Store notes by Incident + Hostname key.
            $noteMap[$key] = [PSCustomObject]@{
                Incident       = [string]$row.Incident
                Hostname       = [string]$row.Hostname
                ActionTaken    = [string]$row."Action Taken"
                ClosureRemark  = [string]$row."Closure Remark"
                NoteUpdatedOn  = [string]$row."Note Updated On"
            }
        }
    }
    catch { }

    return $noteMap
}

# This function pulls note changes from a sheet and updates the note map.
function Sync-GreenSummaryNotesFromSheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [hashtable]$NoteMap
    )

    if ($null -eq $NoteMap) { $NoteMap = @{} }
    if (!(Test-Path $FilePath)) { return $NoteMap }

    try {
        $rows = Import-Excel $FilePath -WorksheetName $SheetName -ErrorAction SilentlyContinue
        foreach ($row in @($rows)) {
            $key = Get-GreenSummaryNoteKey -Incident ([string]$row.Incident) -Hostname ([string]$row.Hostname)
            if ([string]::IsNullOrWhiteSpace($key)) { continue }

            $actionTaken   = [string]$row."Action Taken"
            $closureRemark = [string]$row."Closure Remark"
            $noteUpdatedOn = [string]$row."Note Updated On"

            # Skip rows that do not have any note text.
            if ([string]::IsNullOrWhiteSpace($actionTaken) -and [string]::IsNullOrWhiteSpace($closureRemark)) {
                continue
            }

            # Add a time if the note does not already have one.
            if ([string]::IsNullOrWhiteSpace($noteUpdatedOn)) {
                $noteUpdatedOn = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            }

            $NoteMap[$key] = [PSCustomObject]@{
                Incident       = [string]$row.Incident
                Hostname       = [string]$row.Hostname
                ActionTaken    = $actionTaken
                ClosureRemark  = $closureRemark
                NoteUpdatedOn  = $noteUpdatedOn
            }
        }
    }
    catch { }

    return $NoteMap
}

# This function saves the note map back into the hidden notes sheet.
function Save-GreenSummaryNotes {
    param(
        [string]$FilePath,
        [hashtable]$NoteMap
    )

    if (!(Test-Path $FilePath)) { return }
    if ($null -eq $NoteMap) { $NoteMap = @{} }

    $rows = @()
    foreach ($entry in $NoteMap.GetEnumerator() | Sort-Object Name) {
        $n = $entry.Value
        if ($null -eq $n) { continue }

        # Skip empty note records.
        if ([string]::IsNullOrWhiteSpace([string]$n.ActionTaken) -and [string]::IsNullOrWhiteSpace([string]$n.ClosureRemark)) {
            continue
        }

        $rows += [PSCustomObject]@{
            "Incident"        = [string]$n.Incident
            "Hostname"        = [string]$n.Hostname
            "Action Taken"    = [string]$n.ActionTaken
            "Closure Remark"  = [string]$n.ClosureRemark
            "Note Updated On" = [string]$n.NoteUpdatedOn
        }
    }

    # Keep the sheet structure even when there are no real notes yet.
    if (@($rows).Count -eq 0) {
        $rows = @([PSCustomObject]@{
            "Incident"        = ""
            "Hostname"        = ""
            "Action Taken"    = ""
            "Closure Remark"  = ""
            "Note Updated On" = ""
        })
    }

    # Warning: This rebuilds the GreenSummaryNotes sheet. Change carefully.
    $rows |
        Export-Excel $FilePath `
            -WorksheetName "GreenSummaryNotes" `
            -ClearSheet `
            -BoldTopRow `
            -FreezeTopRow `
            -TableName "GreenSummaryNotesTbl" `
            -TableStyle Medium2

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets["GreenSummaryNotes"]
        if ($ws) {
            # Hide this helper sheet from normal view.
            $ws.Hidden = 'Hidden'
            if ($ws.Dimension) { $ws.Cells.AutoFitColumns(12,50) }
        }
        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
    }
}

# This function turns a raw status into a simple status group.
function Get-GreenStatusClass {
    param([string]$RawStatus)

    # Blank means no status was given.
    if ([string]::IsNullOrWhiteSpace($RawStatus)) { return 'BLANK' }

    # Clean the text so matching is easier.
    $s = $RawStatus.Trim().ToUpper()

    if ($s -eq 'GREEN') { return 'GREEN' }
    if ($s -eq 'RED')   { return 'RED' }

    # Treat AMBER and YELLOW as the same result.
    if ($s -eq 'AMBER' -or $s -eq 'YELLOW') { return 'AMBER' }

    # Anything else goes into OTHER.
    return 'OTHER'
}

# This function checks one Incident + Hostname group and decides if it qualifies.
function Get-GreenGroupResult {
    param(
        [array]$GroupRows,
        [hashtable]$NoteMap
    )

    if (-not $GroupRows -or @($GroupRows).Count -eq 0) { return $null }

    $runCycle = [string]$GroupRows[0]."Run Cycle"
    $incident = [string]$GroupRows[0].Incident
    $hostname = [string]$GroupRows[0].Hostname

    $controlNames = @()
    $seen         = @{}
    $countGreen   = 0
    $countRed     = 0
    $countAmber   = 0
    $countBlank   = 0
    $countOther   = 0
    $haveControl  = $false

    foreach ($row in $GroupRows) {
        $cnRaw = [string]$row."Control Name"
        if ([string]::IsNullOrWhiteSpace($cnRaw)) { continue }

        $haveControl = $true
        $cnTrim = $cnRaw.Trim()
        $cnKey  = $cnTrim.ToUpper()

        # Keep each control name only once.
        if (-not $seen.ContainsKey($cnKey)) {
            $seen[$cnKey] = $true
            $controlNames += $cnTrim
        }

        $class = Get-GreenStatusClass -RawStatus ([string]$row."Ctrl Stts Cd")
        if     ($class -eq 'GREEN') { $countGreen++ }
        elseif ($class -eq 'RED')   { $countRed++ }
        elseif ($class -eq 'AMBER') { $countAmber++ }
        elseif ($class -eq 'BLANK') { $countBlank++ }
        else                        { $countOther++ }
    }

    # If there are no real control rows, skip this group.
    if (-not $haveControl) { return $null }

    # Warning: This is the main pass or fail rule. Change carefully.
    if ($countRed -gt 0 -or $countAmber -gt 0 -or $countOther -gt 0) { return $null }

    $summaryStatus = ''
    $remarkText    = ''
    if ($countGreen -gt 0 -and $countBlank -eq 0) {
        $summaryStatus = 'GREEN'
        $remarkText    = 'All control rows are explicitly GREEN.'
    }
    elseif ($countGreen -gt 0 -and $countBlank -gt 0) {
        $summaryStatus = 'GREEN+BLANK'
        $remarkText    = 'Review required: one or more control rows are blank.'
    }
    else {
        return $null
    }

    # Sort control names to keep the output neat and steady.
    $sortedControls     = @($controlNames | Sort-Object)
    $controlNamesJoined = [string]($sortedControls -join ', ')
    $descCount          = @($sortedControls).Count

    $noteAction  = ''
    $noteClosure = ''
    $noteUpdated = ''
    $noteKey = Get-GreenSummaryNoteKey -Incident $incident -Hostname $hostname

    # Pull saved notes if this incident and host already have them.
    if ($noteKey -and ($null -ne $NoteMap) -and $NoteMap.ContainsKey($noteKey)) {
        $noteObj = $NoteMap[$noteKey]
        if ($null -ne $noteObj) {
            $noteAction  = [string]$noteObj.ActionTaken
            $noteClosure = [string]$noteObj.ClosureRemark
            $noteUpdated = [string]$noteObj.NoteUpdatedOn
        }
    }

    return [PSCustomObject]@{
        "Run Cycle"         = $runCycle
        "Incident"          = $incident
        "Hostname"          = $hostname
        "Description Count" = $descCount
        "Ctrl Stts Cd"      = $summaryStatus
        "Control Name"      = $controlNamesJoined
        "Remark"            = $remarkText
        "Action Taken"      = $noteAction
        "Closure Remark"    = $noteClosure
        "Note Updated On"   = $noteUpdated
    }
}

# This function finds all rows that qualify for green reporting.
function Get-GreenQualifiedRows {
    param(
        [array]$DashboardRows,
        [hashtable]$NoteMap,
        [switch]$LatestRunOnly
    )

    if (-not $DashboardRows -or @($DashboardRows).Count -eq 0) { return @() }
    if ($null -eq $NoteMap) { $NoteMap = @{} }

    $latestRunCycle = ''
    foreach ($row in $DashboardRows) {
        $rc = [string]$row."Run Cycle"

        # Find the newest run cycle.
        if (-not [string]::IsNullOrWhiteSpace($rc) -and ([string]::CompareOrdinal($rc, $latestRunCycle) -gt 0)) {
            $latestRunCycle = $rc
        }
    }
    if ([string]::IsNullOrWhiteSpace($latestRunCycle)) { return @() }

    $latestYM = ''
    if ($latestRunCycle -match '^(\d{4})(\d{2})') {
        $latestYM = "$($Matches[1])$($Matches[2])"
    }

    $groups = @{}
    foreach ($row in $DashboardRows) {
        $rc  = [string]$row."Run Cycle"
        $inc = [string]$row.Incident
        $hn  = [string]$row.Hostname

        # Skip rows that are missing key values.
        if ([string]::IsNullOrWhiteSpace($rc) -or
            [string]::IsNullOrWhiteSpace($inc) -or
            [string]::IsNullOrWhiteSpace($hn)) { continue }

        if ($LatestRunOnly) {
            if ($rc -ne $latestRunCycle) { continue }
        }
        else {
            $rowYM = ''
            if ($rc -match '^(\d{4})(\d{2})') { $rowYM = "$($Matches[1])$($Matches[2])" }

            # Keep only rows from the same year and month as the latest run.
            if ($latestYM -ne '' -and $rowYM -ne $latestYM) { continue }
        }

        $incN  = $inc.Trim().ToUpper()
        $hostN = $hn.Trim().ToUpper()
        $runN  = $rc.Trim().ToUpper()

        # LatestRunOnly groups by Incident + Hostname only.
        if ($LatestRunOnly) { $key = "$incN|$hostN" }
        else                { $key = "$runN|$incN|$hostN" }

        if (-not $groups.ContainsKey($key)) { $groups[$key] = @() }
        $groups[$key] += $row
    }

    $bySort = @{}
    foreach ($key in @($groups.Keys)) {
        $rec = Get-GreenGroupResult -GroupRows @($groups[$key]) -NoteMap $NoteMap
        if ($null -eq $rec) { continue }

        # Warning: This sort key controls final row order. Change carefully.
        $rcDigits = ([string]$rec."Run Cycle") -replace '\D', ''
        $rcNum = [long]0
        [void][long]::TryParse($rcDigits, [ref]$rcNum)
        $rcInverted = 999999999999999 - $rcNum
        $sortKey = ('{0:D15}|{1}|{2}' -f $rcInverted, ([string]$rec."Hostname").ToUpper(), ([string]$rec."Incident").ToUpper())

        $uniqueKey = $sortKey
        $suffix = 0
        while ($bySort.ContainsKey($uniqueKey)) {
            $suffix++
            $uniqueKey = "$sortKey~$suffix"
        }
        $bySort[$uniqueKey] = $rec
    }

    if ($bySort.Count -eq 0) { return @() }

    $orderedKeys = @($bySort.Keys | Sort-Object)
    $out = @()
    foreach ($k in $orderedKeys) { $out += $bySort[$k] }
    return @($out)
}

# This function adds a new green snapshot to history without removing old history.
function Build-GreenHistoryAppend {
    # Append-only Green History. Adds a timestamped snapshot of the currently
    # qualifying green hosts to whatever history already exists, preserving all
    # prior snapshots and merging remarks by Incident|Hostname.
    param(
        [array]$CurrentQualifiedRows,   # from Get-GreenQualifiedRows -LatestRunOnly
        [array]$ExistingHistoryRows,    # rows already on the Green History sheet
        [hashtable]$NoteMap,
        [string]$CapturedOn             # 'yyyy-MM-dd HH:mm:ss' (target timezone)
    )

    if ($null -eq $NoteMap) { $NoteMap = @{} }

    # Track run cycles that are already in history.
    $seenBaseRun = @{}
    foreach ($ex in @($ExistingHistoryRows)) {
        $rcText = [string]$ex."Run Cycle"
        if ($rcText -match '(\d{8}-\d{4})') { $seenBaseRun[$Matches[1]] = $true }
    }

    # Build the new snapshot rows.
    $snapshot = @()
    foreach ($row in @($CurrentQualifiedRows)) {
        $baseId = [string]$row."Run Cycle"

        # If this run cycle already exists, mark it as a refresh only.
        $rcDisplay = if ($seenBaseRun.ContainsKey($baseId)) { "Refresh only (base: $baseId)" } else { $baseId }

        $inc = [string]$row."Incident"
        $hn  = [string]$row."Hostname"
        $noteAction = ''; $noteClosure = ''; $noteUpdated = ''
        $nk = Get-GreenSummaryNoteKey -Incident $inc -Hostname $hn

        if ($nk -and $NoteMap.ContainsKey($nk)) {
            $n = $NoteMap[$nk]
            $noteAction  = [string]$n.ActionTaken
            $noteClosure = [string]$n.ClosureRemark
            $noteUpdated = [string]$n.NoteUpdatedOn
        }

        $snapshot += [PSCustomObject]@{
            "Captured On"       = $CapturedOn
            "Run Cycle"         = $rcDisplay
            "Incident"          = $inc
            "Hostname"          = $hn
            "Description Count" = $row."Description Count"
            "Ctrl Stts Cd"      = [string]$row."Ctrl Stts Cd"
            "Control Name"      = [string]$row."Control Name"
            "Remark"            = [string]$row."Remark"
            "Action Taken"      = $noteAction
            "Closure Remark"    = $noteClosure
            "Note Updated On"   = $noteUpdated
        }
    }

    # Make old rows use the same shape as new rows.
    $normExisting = @()
    foreach ($ex in @($ExistingHistoryRows)) {
        if ([string]::IsNullOrWhiteSpace([string]$ex."Hostname")) { continue }

        $capOn = [string]$ex."Captured On"
        if ([string]::IsNullOrWhiteSpace($capOn)) {
            $rcRaw = [string]$ex."Run Cycle"

            # Fill missing capture time from the run cycle text.
            if ($rcRaw -match '(\d{4})(\d{2})(\d{2})-(\d{2})(\d{2})') {
                $capOn = "$($Matches[1])-$($Matches[2])-$($Matches[3]) $($Matches[4]):$($Matches[5]):00"
            }
        }

        $normExisting += [PSCustomObject]@{
            "Captured On"       = $capOn
            "Run Cycle"         = [string]$ex."Run Cycle"
            "Incident"          = [string]$ex."Incident"
            "Hostname"          = [string]$ex."Hostname"
            "Description Count" = $ex."Description Count"
            "Ctrl Stts Cd"      = [string]$ex."Ctrl Stts Cd"
            "Control Name"      = [string]$ex."Control Name"
            "Remark"            = [string]$ex."Remark"
            "Action Taken"      = [string]$ex."Action Taken"
            "Closure Remark"    = [string]$ex."Closure Remark"
            "Note Updated On"   = [string]$ex."Note Updated On"
        }
    }

    # Warning: This merge key decides which history rows are treated as the same.
    $merged = @{}
    foreach ($r in @($normExisting + $snapshot)) {
        $key = ('{0}|{1}|{2}' -f ([string]$r."Captured On"), ([string]$r."Incident").ToUpper(), ([string]$r."Hostname").ToUpper())
        $merged[$key] = $r
    }
    if ($merged.Count -eq 0) { return @() }

    # Warning: This sort logic keeps the newest history rows first. Change carefully.
    $bySort = @{}
    foreach ($k in @($merged.Keys)) {
        $r = $merged[$k]
        $tsDigits = ([string]$r."Captured On") -replace '\D',''
        $tsNum = [long]0; [void][long]::TryParse($tsDigits, [ref]$tsNum)
        $tsInverted = 99999999999999999 - $tsNum
        $sortKey = ('{0:D18}|{1}' -f $tsInverted, ([string]$r."Hostname").ToUpper())

        $uniqueKey = $sortKey
        $suffix = 0
        while ($bySort.ContainsKey($uniqueKey)) {
            $suffix++
            $uniqueKey = "$sortKey~$suffix"
        }
        $bySort[$uniqueKey] = $r
    }

    $out = @()
    foreach ($k in @($bySort.Keys | Sort-Object)) { $out += $bySort[$k] }
    return @($out)
}
