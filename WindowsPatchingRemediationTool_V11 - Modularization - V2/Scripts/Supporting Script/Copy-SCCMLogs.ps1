<#
.SYNOPSIS
    Copies patch-related SCCM logs from a remote machine to the local machine.

.DESCRIPTION
    - Prompts for the remote hostname
    - Connects via admin share (C$)
    - Copies only patch remediation logs (11 files across 3 sources)
    - Saves to: C:\Temp\Scripts\Automation\WindowsPatchRemediationTool\Logs\SccmLogs\<ComputerName>_<yyyyMMdd>

.USAGE
    .\Copy-SCCMLogs.ps1
    .\Copy-SCCMLogs.ps1 -LocalPath "D:\Logs"

.PREREQUISITES
    - Admin rights on the remote machine (script uses the C$ admin share)
    - Network access - port 445 (SMB) must be open
    - SCCM client installed on the remote machine

.LOGS COLLECTED
    SCCM_Patch_Logs (from C:\Windows\CCM\Logs):
        WUAHandler.log              - WU scan results
        UpdatesDeployment.log       - Enforcement / install failures
        UpdatesHandler.log          - Update management lifecycle
        UpdatesStore.log            - Compliance state (pending in reports)
        ScanAgent.log               - Was a scan triggered?
        CAS.log                     - Content download (stuck %)
        ContentTransferManager.log  - BITS/DP transfer details
        DataTransferService.log     - Low-level data transfer errors
        PolicyAgent.log             - Did the machine receive the policy?

    CBS_Log (from C:\Windows\Logs\CBS):
        CBS.log                     - OS-level install failure / rollback

    WindowsUpdate_Log (from C:\Windows):
        WindowsUpdate.log           - WU agent activity and download errors
#>

param (
    [Parameter(Mandatory = $false)]
    [string]$LocalPath = "C:\Temp\Scripts\Automation\WindowsPatchRemediationTool\Logs\SccmLogs"
)

# ── Prompt for hostname ─────────────────────────────────────────
$RemoteComputer = Read-Host "Enter the remote computer hostname"
if ([string]::IsNullOrWhiteSpace($RemoteComputer)) {
    Write-Host "  ERROR: Hostname cannot be empty." -ForegroundColor Red
    exit 1
}

# ── 1. Define log sources (patch remediation only) ──────────────
$logSources = @(
    @{ Name = "SCCM_Patch_Logs"; Path = "Windows\CCM\Logs"; Files = @(
        "WUAHandler.log",
        "UpdatesDeployment.log",
        "UpdatesHandler.log",
        "UpdatesStore.log",
        "ScanAgent.log",
        "CAS.log",
        "ContentTransferManager.log",
        "DataTransferService.log",
        "PolicyAgent.log"
    )}
    @{ Name = "CBS_Log";           Path = "Windows\Logs\CBS"; Files = @("CBS.log") }
    @{ Name = "WindowsUpdate_Log"; Path = "Windows";           Files = @("WindowsUpdate.log") }
)

# ── 2. Build base destination path ──────────────────────────────
$datestamp   = Get-Date -Format "yyyyMMdd"
$destination = Join-Path $LocalPath "$RemoteComputer`_$datestamp"

# ── 3. Test connectivity ────────────────────────────────────────
Write-Host "`n[1/4] Testing connectivity to $RemoteComputer ..." -ForegroundColor Cyan
if (-not (Test-Connection -ComputerName $RemoteComputer -Count 2 -Quiet)) {
    Write-Host "  ERROR: $RemoteComputer is not reachable. Check hostname/network." -ForegroundColor Red
    exit 1
}
Write-Host "  $RemoteComputer is online." -ForegroundColor Green

# ── 4. Create local destination folder ──────────────────────────
Write-Host "`n[2/4] Preparing local destination ..." -ForegroundColor Cyan
if (-not (Test-Path $destination)) {
    New-Item -Path $destination -ItemType Directory -Force | Out-Null
}
Write-Host "  Local folder: $destination" -ForegroundColor Green

# ── 5. Copy logs from each source ──────────────────────────────
Write-Host "`n[3/4] Copying logs from all sources ..." -ForegroundColor Cyan
$totalCopied  = 0
$totalSkipped = 0

foreach ($source in $logSources) {
    $remotePath = "\\$RemoteComputer\C$\$($source.Path)"
    $subFolder  = Join-Path $destination $source.Name

    Write-Host "`n  ── $($source.Name) ──" -ForegroundColor Yellow

    if (-not (Test-Path $remotePath)) {
        Write-Host "     SKIPPED: Path not found -> $remotePath" -ForegroundColor DarkYellow
        $totalSkipped++
        continue
    }

    if (-not (Test-Path $subFolder)) {
        New-Item -Path $subFolder -ItemType Directory -Force | Out-Null
    }

    try {
        $count = 0
        foreach ($fileName in $source.Files) {
            $filePath = Join-Path $remotePath $fileName
            if (Test-Path $filePath) {
                Copy-Item -Path $filePath -Destination $subFolder -Force -ErrorAction Stop
                $count++
            } else {
                Write-Host "     NOT FOUND: $fileName" -ForegroundColor DarkYellow
            }
        }
        $totalCopied += $count
        Write-Host "     Copied $count of $($source.Files.Count) file(s)" -ForegroundColor Green
    }
    catch {
        Write-Host "     ERROR: $_" -ForegroundColor Red
    }
}

# ── 6. Summary ──────────────────────────────────────────────────
Write-Host "`n[4/4] Collection complete.`n" -ForegroundColor Cyan

$totalSize = (Get-ChildItem $destination -Recurse -File | Measure-Object -Property Length -Sum).Sum
$sizeMB    = [math]::Round($totalSize / 1MB, 2)

Write-Host "════════════════════════════════════════════" -ForegroundColor DarkGray
Write-Host "  Collection Summary" -ForegroundColor Cyan
Write-Host "────────────────────────────────────────────" -ForegroundColor DarkGray
Write-Host "  Remote Machine  : $RemoteComputer"
Write-Host "  Destination     : $destination"
Write-Host "  Sources Copied  : $($logSources.Count - $totalSkipped) of $($logSources.Count)"
Write-Host "  Total Files     : $totalCopied"
Write-Host "  Total Size      : $sizeMB MB"
Write-Host "════════════════════════════════════════════`n" -ForegroundColor DarkGray