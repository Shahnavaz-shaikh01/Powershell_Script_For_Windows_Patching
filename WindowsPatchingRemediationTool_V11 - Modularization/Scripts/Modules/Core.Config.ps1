$ConfigPath = "$global:BasePath\Input\PathVariables.ps1"
if (!(Test-Path $ConfigPath)) {
    Write-Host "FATAL: PathVariables.ps1 not found." -ForegroundColor Red
    Write-Host "Expected : $global:BasePath\Input\PathVariables.ps1" -ForegroundColor Yellow
    Write-Host "BasePath resolved to: $global:BasePath" -ForegroundColor Yellow
    Read-Host "Press Enter to exit"
    exit 1
}

. $ConfigPath
Import-Module ImportExcel -ErrorAction Stop

foreach ($folder in @(
    $global:BackupPath,
    $global:ArchivePath,
    (Split-Path $global:ErrorLog -Parent),
    (Split-Path $global:MasterDashboard -Parent)
)) {
    if (!(Test-Path $folder)) { New-Item $folder -ItemType Directory -Force | Out-Null }
}

$global:LastError = $null
$RunCycle         = Get-Date -Format "yyyyMMdd-HHmm"
$TempPath         = "$env:TEMP\PatchAuto_$RunCycle"
