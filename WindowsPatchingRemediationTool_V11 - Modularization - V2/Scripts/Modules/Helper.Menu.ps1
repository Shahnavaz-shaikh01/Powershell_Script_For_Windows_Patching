function Show-MainMenu {
    param(
        [string]$TimeZoneAbbrev,
        [string]$LastError
    )

    Clear-Host
    Write-Host "=== Windows Patch Remediation Tool ===" -ForegroundColor Cyan
    Write-Host "  (Run Cycle timezone: $TimeZoneAbbrev)" -ForegroundColor DarkGray
    Write-Host ""

    if ($LastError) {
        Write-Host "  [!] LAST ERROR: $LastError" -ForegroundColor Red
        Write-Host ""
    }

    Write-Host "  1 - Extract Hostnames          " -NoNewline
    Write-Host "(Parse incidents and map CSEC controls)" -ForegroundColor DarkGray
    Write-Host "  2 - Ping Hosts                 " -NoNewline
    Write-Host "(Check which systems are currently online)" -ForegroundColor DarkGray
    Write-Host "  3 - Full Run                   " -NoNewline
    Write-Host "(Recommended: Extract, Ping, TS, Rename & Refresh, Save)" -ForegroundColor DarkGray
    Write-Host "  4 - TS Execution (Batch)       " -NoNewline
    Write-Host "(Run patching script on all online hosts)" -ForegroundColor DarkGray
    Write-Host "  5 - TS Execution (Single Host) " -NoNewline
    Write-Host "(Enter hostname, run TS, update dashboard)" -ForegroundColor DarkGray
    Write-Host "  6 - Auto-Rename & Refresh      " -NoNewline
    Write-Host "(Rename extracts, verify controls, update dashboard)" -ForegroundColor DarkGray
    Write-Host "  7 - Weekly Report              " -NoNewline
    Write-Host "(Generate summary stats -- newest row on top)" -ForegroundColor DarkGray
    Write-Host "  8 - Restore Last Backup        " -NoNewline
    Write-Host "(Overwrite dashboard with most recent backup)" -ForegroundColor DarkGray
    Write-Host "  9 - Patch Automation Helper    " -NoNewline
    Write-Host "(Inventory, Log Scanner, and Log Collection)" -ForegroundColor DarkGray
    Write-Host "  0 - Exit"
    Write-Host ""
}


function Test-MainMenuChoice {
    param([string]$Choice)

    return $Choice -in @("1","2","3","4","5","6","7","8","9","0")
}


function Show-HelperMenu {
    param(
        [string]$TimeZoneDisplay,
        [string]$TimeZoneAbbrev
    )

    Clear-Host
    Write-Host "=== Patch Automation Helper Tool ===" -ForegroundColor Cyan
    Write-Host "  Target Time Zone : " -NoNewline
    Write-Host "$TimeZoneDisplay ($TimeZoneAbbrev)" -ForegroundColor Magenta
    Write-Host ""
    Write-Host "  1  - Configure Time Zone            " -NoNewline
    Write-Host "(Set target TZ for heartbeat display)" -ForegroundColor DarkGray
    Write-Host "  2  - Extract Site Code & Region     " -NoNewline
    Write-Host "(Scan datasets, append new codes, log changes)" -ForegroundColor DarkGray
    Write-Host "  3  - Build Unified Inventory        " -NoNewline
    Write-Host "(Full rebuild into Output folder)" -ForegroundColor DarkGray
    Write-Host "  4  - Reboot Status Check            " -NoNewline
    Write-Host "(Check if hosts have a pending reboot)" -ForegroundColor DarkGray
    Write-Host "       4a - Single Host" -ForegroundColor DarkGray
    Write-Host "       4b - Batch (all hosts from Dashboard)" -ForegroundColor DarkGray
    Write-Host "  5  - Log Scanner                    " -NoNewline
    Write-Host "(Scan patch logs for SCCM/WU/CBS errors + collect)" -ForegroundColor DarkGray
    Write-Host "       5a - Single Host" -ForegroundColor DarkGray
    Write-Host "       5b - Batch RED + Failed (current cycle)" -ForegroundColor DarkGray
    Write-Host "       5c - Smart Scan (consecutive failures, Success+RED)" -ForegroundColor DarkGray
    Write-Host "  6  - Collect SCCM Logs (Backup)     " -NoNewline
    Write-Host "(Copy patch logs without scanning)" -ForegroundColor DarkGray
    Write-Host "       6a - Single Host" -ForegroundColor DarkGray
    Write-Host "       6b - Batch RED Hosts (from Dashboard)" -ForegroundColor DarkGray
    Write-Host "  7  - Configure TS Profile        " -NoNewline
    Write-Host "(Switch between UpdateCycle42 and UpdateFailRemoteV2)" -ForegroundColor DarkGray
    Write-Host "  0  - Back to Main Menu"
    Write-Host ""
}


function Test-HelperMenuChoice {
    param([string]$Choice)

    return $Choice -in @("1","2","3","4","4a","4b","5","5a","5b","5c","6","6a","6b","7","0")
}

