# This function runs Stage 7 of the process.
# It finds the newest backup file and restores it as the main dashboard file.
function Invoke-StageBackupRestore {
    param(
        [string]$Choice,
        [ref]$RanSomething
    )

    # Run this stage only when the user picks menu option 8.
    if ($Choice -eq "8") {
        Write-Host "`n[STAGE 7] Restoring last backup..." -ForegroundColor Cyan

        # If the backup folder does not exist, there is nothing to restore.
        if (!(Test-Path $global:BackupPath)) {
            Write-Host "  Backup folder does not exist." -ForegroundColor Yellow
        }
        else {
            # Get the newest backup file by modified time.
            $lastBackup = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" |
                Sort-Object LastWriteTime -Descending |
                Select-Object -First 1

            if ($lastBackup) {
                # Warning: This overwrites the current master dashboard file. Change carefully.
                Copy-Item $lastBackup.FullName -Destination $global:MasterDashboard -Force
                Write-Host "  Restored: $($lastBackup.Name)" -ForegroundColor Green
                $RanSomething.Value = $true
            }
            else {
                Write-Host "  No backup files found." -ForegroundColor Yellow
            }
        }
    }
}
