# This function safely closes the Excel package and clears memory.
function Kill-ExcelPackage ($pkg) {
    if ($null -ne $pkg) { try { Close-ExcelPackage $pkg -ErrorAction SilentlyContinue } catch {} }

    # Warning: This cleanup helps release Excel file locks. Change carefully.
    [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()
}

# This function gives a cell a background color and text color.
function Set-CellStatusColor ($Cell, [string]$FillHex, [string]$FontHex = "#000000") {
    if ($null -eq $Cell) { return }

    $Cell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
    $Cell.Style.Fill.BackgroundColor.SetColor([System.Drawing.ColorTranslator]::FromHtml($FillHex))

    # Sets the text color if one was given.
    if ($FontHex) { $Cell.Style.Font.Color.SetColor([System.Drawing.ColorTranslator]::FromHtml($FontHex)) }
}

# This function colors status cells in a worksheet based on their text.
function Apply-WorksheetStatusColors ($ws) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    # Builds a quick map of header names and column numbers.
    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) { $headerMap[$headerText.Trim()] = $c }
    }

    # Warning: These rules control the sheet color logic. Change carefully.
    $statusRules = @{
        'Ctrl Stts Cd' = @(
            @{ Pattern='(?i)^green$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^green\+blank$'; Fill='#FFF2CC'; Font='#7F6000' },
            @{ Pattern='(?i)red'; Fill='#FFC7CE'; Font='#9C0006' },
            @{ Pattern='(?i)amber|yellow'; Fill='#FFEB9C'; Font='#9C6500' }
        )
        'TS Result' = @(
            @{ Pattern='(?i)^success$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^failed$'; Fill='#FFC7CE'; Font='#9C0006' },
            @{ Pattern='(?i)^skipped$'; Fill='#FFEB9C'; Font='#9C6500' },
            @{ Pattern='(?i)^manual action required$'; Fill='#DDEBF7'; Font='#1F4E78' }
        )
        'Ping Status' = @(
            @{ Pattern='(?i)^online$'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)^offline$'; Fill='#D9D9D9'; Font='#404040' }
        )
        'Reboot Status' = @(
            @{ Pattern='(?i)pending|high uptime'; Fill='#F4B183'; Font='#7F3000' },
            @{ Pattern='(?i)not pending'; Fill='#C6EFCE'; Font='#006100' },
            @{ Pattern='(?i)unknown'; Fill='#D9D9D9'; Font='#404040' }
        )
    }

    foreach ($colName in $statusRules.Keys) {
        if ($headerMap.ContainsKey($colName)) {
            $colIndex = [int]$headerMap[$colName]
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $cell = $ws.Cells[$r,$colIndex]
                $valueText = [string]($cell.Text)
                if ([string]::IsNullOrWhiteSpace($valueText)) { continue }

                foreach ($rule in $statusRules[$colName]) {
                    if ($valueText -match $rule.Pattern) {
                        Set-CellStatusColor -Cell $cell -FillHex $rule.Fill -FontHex $rule.Font
                        break
                    }
                }
            }
        }
    }
}

# This function colors weekly report columns using fixed colors.
function Apply-WeeklyReportColors ($ws) {
    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    # Warning: These rules decide the weekly report colors. Change carefully.
    $metricRules = @{
        'TS Success' = @{ Fill='#C6EFCE'; Font='#006100' }
        'Ctrl GREEN' = @{ Fill='#C6EFCE'; Font='#006100' }
        'FULLY RESOLVED (Success + GREEN)' = @{ Fill='#C6EFCE'; Font='#006100' }
        'TS Failed' = @{ Fill='#FFC7CE'; Font='#9C0006' }
        'Ctrl RED' = @{ Fill='#FFC7CE'; Font='#9C0006' }
        'Offline' = @{ Fill='#D9D9D9'; Font='#404040' }
        'Skipped (Prev. Completed)' = @{ Fill='#D9D9D9'; Font='#404040' }
        'Reboot Pending' = @{ Fill='#F4B183'; Font='#7F3000' }
        'Skipped (Offline)' = @{ Fill='#FFEB9C'; Font='#9C6500' }
    }

    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) { $headerMap[$headerText.Trim()] = $c }
    }

    foreach ($headerName in $metricRules.Keys) {
        if ($headerMap.ContainsKey($headerName)) {
            $colIndex = [int]$headerMap[$headerName]
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $cell = $ws.Cells[$r,$colIndex]
                $valueText = [string]($cell.Text)
                if (-not [string]::IsNullOrWhiteSpace($valueText)) {
                    Set-CellStatusColor -Cell $cell -FillHex $metricRules[$headerName].Fill -FontHex $metricRules[$headerName].Font
                }
            }
        }
    }
}

# This function sorts dashboard rows in a fixed order.
function Get-SortedDashboardRows {
    param([array]$Rows)

    # Warning: This sort order controls how the dashboard is shown. Change carefully.
    return @(
        $Rows | Sort-Object `
            @{ Expression = { [string]$_."Run Cycle" }; Descending = $true },
            @{ Expression = {
                # Blank host names are pushed to the end.
                if ([string]::IsNullOrWhiteSpace([string]$_."Hostname")) { "~~~~" }
                else { ([string]$_."Hostname").Trim().ToUpper() }
            }; Descending = $false },
            @{ Expression = { [string]$_."Run Cycle" }; Descending = $true },
            @{ Expression = { [string]$_."Incident" }; Descending = $false },
            @{ Expression = { [string]$_."Control Name" }; Descending = $false }
    )
}

# This function keeps only the header row in a worksheet.
function Ensure-HeadersOnlyWorksheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [string[]]$Headers
    )

    if (!(Test-Path $FilePath)) { return }

    # Makes one blank row so the headers can be created.
    $blankRow = New-Object PSCustomObject
    foreach ($h in $Headers) {
        $blankRow | Add-Member -MemberType NoteProperty -Name $h -Value ""
    }

    # Warning: This rebuilds the sheet header area. Change carefully.
    @($blankRow) |
        Export-Excel $FilePath `
            -WorksheetName $SheetName `
            -ClearSheet `
            -BoldTopRow `
            -FreezeTopRow

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets[$SheetName]

        # Removes extra rows and keeps only the top header row.
        if ($ws -and $ws.Dimension -and $ws.Dimension.End.Row -gt 1) {
            $ws.DeleteRow(2, $ws.Dimension.End.Row - 1)
        }

        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
    }
}

# This function groups matching dashboard rows so details can stay hidden.
function Apply-DashboardRowGrouping {
    param($ws)

    if ($null -eq $ws -or $null -eq $ws.Dimension) { return }

    $headerMap = @{}
    for ($c = 1; $c -le $ws.Dimension.End.Column; $c++) {
        $headerText = [string]($ws.Cells[1,$c].Text)
        if (-not [string]::IsNullOrWhiteSpace($headerText)) {
            $headerMap[$headerText.Trim()] = $c
        }
    }

    if (-not $headerMap.ContainsKey("Run Cycle")) { return }
    if (-not $headerMap.ContainsKey("Hostname"))  { return }

    $runCol       = [int]$headerMap["Run Cycle"]
    $hostCol      = [int]$headerMap["Hostname"]
    $firstDataRow = 2
    $lastRow      = $ws.Dimension.End.Row

    if ($lastRow -lt $firstDataRow) { return }

    # Clears old grouping first.
    for ($r = $firstDataRow; $r -le $lastRow; $r++) {
        $row = $ws.Row($r)
        $row.OutlineLevel = 0
        $row.Hidden       = $false
        $row.Collapsed    = $false
    }

    $ws.OutLineSummaryBelow = $false

    $groupStart = $firstDataRow
    $prevRun    = [string]$ws.Cells[$firstDataRow,$runCol].Text
    $prevHost   = ([string]$ws.Cells[$firstDataRow,$hostCol].Text).Trim().ToUpper()

    for ($r = $firstDataRow + 1; $r -le ($lastRow + 1); $r++) {
        if ($r -le $lastRow) {
            $curRun  = [string]$ws.Cells[$r,$runCol].Text
            $curHost = ([string]$ws.Cells[$r,$hostCol].Text).Trim().ToUpper()
        }
        else {
            # Marks the end so the last group is also handled.
            $curRun  = "__END__"
            $curHost = "__END__"
        }

        $sameGroup =
            ($curRun -eq $prevRun) -and
            ($curHost -eq $prevHost) -and
            (-not [string]::IsNullOrWhiteSpace($prevHost))

        if ($sameGroup) { continue }

        $groupEnd = $r - 1

        if ($groupEnd -gt $groupStart) {
            for ($detailRow = $groupStart + 1; $detailRow -le $groupEnd; $detailRow++) {
                $detail = $ws.Row($detailRow)
                $detail.OutlineLevel = 1
                $detail.Hidden       = $true
            }

            # Warning: This makes the first row act like the group header. Change carefully.
            $ws.Row($groupStart).Collapsed = $true
        }

        $groupStart = $r
        $prevRun    = $curRun
        $prevHost   = $curHost
    }
}

# This function puts worksheets in the wanted order.
function Set-WorksheetOrder ($FilePath) {
    if (!(Test-Path $FilePath)) { return }

    # Warning: This list controls the final sheet order. Change carefully.
    $desired = @("WeeklyReport","Green History","Green Summary","Download Dataset from Tableau","Dashboard")

    Start-Sleep -Milliseconds 250
    $p = $null
    try {
        $p = Open-ExcelPackage $FilePath
        foreach ($name in $desired) {
            $ws = $p.Workbook.Worksheets[$name]
            if ($null -ne $ws) {
                $p.Workbook.Worksheets.MoveToStart($name)
            }
        }
        $p.Save()
    }
    catch { }
    finally {
        if ($null -ne $p) { try { $p.Dispose() } catch {} }

        # Helps fully release the Excel file after work is done.
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# This function formats one worksheet and applies extra dashboard options.
function Format-DashboardSheet {
    param(
        [string]$FilePath,
        [string]$SheetName,
        [switch]$ApplyStatusColors,
        [switch]$ApplyWeeklyColors
    )

    if (!(Test-Path $FilePath)) { return }

    $pkg = $null
    try {
        $pkg = Open-ExcelPackage $FilePath
        $ws  = $pkg.Workbook.Worksheets[$SheetName]
        if (-not $ws -or -not $ws.Dimension) { return }

        # Freezes the top row and first column for easier viewing.
        $ws.View.FreezePanes(2,2)
        $ws.Cells.AutoFitColumns(12,50)
        $ws.Cells[$ws.Dimension.Address].Style.WrapText = $true

        if ($SheetName -eq "Dashboard") {
            # Keeps dashboard row height fixed.
            for ($r = 2; $r -le $ws.Dimension.End.Row; $r++) {
                $ws.Row($r).Height       = 15
                $ws.Row($r).CustomHeight = $true
            }

            Apply-DashboardRowGrouping $ws
        }

        if ($ApplyStatusColors)  { Apply-WorksheetStatusColors $ws }
        if ($ApplyWeeklyColors)  { Apply-WeeklyReportColors   $ws }

        # Warning: This saves all sheet formatting changes. Change carefully.
        $pkg.Save()
    }
    catch { }
    finally {
        Kill-ExcelPackage $pkg
    }
}
