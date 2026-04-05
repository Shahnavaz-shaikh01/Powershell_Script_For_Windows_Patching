# Define folder path
$folder = "C:\Temp\Scripts\Automation\WindowsPatchAutomation\Input\SiteCode&Region_PasteTableauDataHere"
$outputFile = Join-Path $folder "Compliance Data.xlsx"

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# Create new workbook
$masterWB = $excel.Workbooks.Add()

# Loop through all Excel files in the folder
Get-ChildItem -Path $folder -Filter *.xlsx | ForEach-Object {
    if ($_.Name -ne "Compliance Data.xlsx") {
        $wb = $excel.Workbooks.Open($_.FullName)

        # Copy only the first sheet (to avoid duplicates like Sheet1 (1), etc.)
        $ws = $wb.Worksheets.Item(1)
        $ws.Copy([System.Reflection.Missing]::Value, $masterWB.Sheets($masterWB.Sheets.Count))

        # Rename the copied sheet to match the workbook name
        $newSheet = $masterWB.Sheets($masterWB.Sheets.Count)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
        $newSheet.Name = $baseName

        $wb.Close($false)
    }
}

# Save master workbook
$masterWB.SaveAs($outputFile)
$masterWB.Close()
$excel.Quit()

Write-Host "Compliance Data.xlsx created successfully at $outputFile"
