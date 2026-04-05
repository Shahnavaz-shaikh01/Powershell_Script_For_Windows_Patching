══════════════════════════════════════════════════════════════

CrowdStrike Compliance Incident Extractor

══════════════════════════════════════════════════════════════

INPUT: incident.xlsx (place in same folder as this script)

OUTPUT: Output.xlsx (saved in same folder as this script)



How to export from ServiceNow:

1. Go to ServiceNow → Incident list

2. Filter: Short description CONTAINS "CSEC.CS"

3. Columns: number, short_description, description

4. Right-click column header → Export → Excel (.xlsx)

5. Save as "incident.xlsx" in the same folder as this script

══════════════════════════════════════════════════════════════

── BASE PATH = Script's own directory ────────────────────────

$BasePath = $PSScriptRoot $InputXlsx = Join-Path $BasePath "incident.xlsx" $OutputXlsx = Join-Path $BasePath "Output.xlsx" $LogFile = Join-Path $BasePath "extractor_log.txt"

── FUNCTIONS ─────────────────────────────────────────────────

function Get-IncidentNumber { param([string]$Text) if ($Text -match '(INC\d{7,})') { return $Matches[1] } return "N/A" }

function Get-Control { param([string]$Text) if ($Text -match '(CSEC.CS.\d+)') { return $Matches[1] } return "N/A" }

function Get-DeviceName { param([string]$Text) if ($Text -match 'Device\sName\s:\s*(\S+)') { return $Matches[1] } return "N/A" }

function Get-SiteCode { param([string]$Text) if ($Text -match 'Site\scode\s:\s*(\S+)') { return $Matches[1] } return "N/A" }

function Get-EPDescription { param([string]$Text) if ($Text -match 'Description\s*:\s*(.+?)(?:\r?\n|$)') { return $Matches[1].Trim() } return "N/A" }

══════════════════════════════════════════════════════════════

INPUT: Load from incident.xlsx

══════════════════════════════════════════════════════════════

Install ImportExcel module if not present

if (-not (Get-Module -ListAvailable -Name ImportExcel)) { Write-Host "Installing ImportExcel module..." -ForegroundColor Yellow Install-Module -Name ImportExcel -Force -Scope CurrentUser } Import-Module ImportExcel

if (-not (Test-Path $InputXlsx)) { Write-Host "Input file not found: $InputXlsx" -ForegroundColor Red Write-Host "Place 'incident.xlsx' in the same folder as this script." -ForegroundColor Yellow exit 1 }

$xlsData = Import-Excel -Path $InputXlsx Write-Host "Loaded $($xlsData.Count) rows from incident.xlsx" -ForegroundColor Cyan

══════════════════════════════════════════════════════════════

PROCESS: Extract fields from each incident

══════════════════════════════════════════════════════════════

$results = @()

foreach ($row in $xlsData) { $combined = "$($row.number): $($row.short_description) $($row.description)"

$obj = [PSCustomObject]@{
    "Incident #"     = Get-IncidentNumber -Text $combined
    "Control"        = Get-Control        -Text $combined
    "Device Name"    = Get-DeviceName     -Text $combined
    "Site Code"      = Get-SiteCode       -Text $combined
    "EP Description" = Get-EPDescription  -Text $combined
}
$results += $obj


}

══════════════════════════════════════════════════════════════

OUTPUT: Display + Export to XLSX

══════════════════════════════════════════════════════════════

$results | Format-Table -AutoSize -Wrap

Remove old output if exists

if (Test-Path $OutputXlsx) { Remove-Item $OutputXlsx -Force }

Export to XLSX

$results | Export-Excel -Path $OutputXlsx -WorksheetName "CrowdStrike Incidents" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -TableStyle Medium6

Write-Host "" Write-Host "Output saved to: $OutputXlsx" -ForegroundColor Green

Write log

$logEntry = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Processed $($results.Count) incidents -> $OutputXlsx" Add-Content -Path $LogFile -Value $logEntry Write-Host "Log updated: $LogFile" -ForegroundColor Cyan