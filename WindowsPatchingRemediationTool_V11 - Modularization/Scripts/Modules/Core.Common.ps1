# This function writes an error message into the error log file.
function Write-ErrorLog ($Message) {
    # Gets the folder path from the full log file path.
    $LogDir = Split-Path $global:ErrorLog -Parent

    # Creates the folder if it does not exist yet.
    if (!(Test-Path $LogDir)) { New-Item $LogDir -ItemType Directory -Force | Out-Null }

    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    # Warning: This line writes to the main error log file. Change carefully.
    Add-Content -Path $global:ErrorLog -Value "[$Timestamp] $Message"

    # Saves the latest error message for quick use later.
    $global:LastError = $Message
}

# This function checks if a file is being used by something else.
function Test-FileLock ($FilePath) {
    # If the file does not exist, it is not locked.
    if (!(Test-Path $FilePath)) { return $false }

    try {
        # Warning: This line tests full file access. Change carefully.
        $stream = [System.IO.File]::Open($FilePath,[System.IO.FileMode]::Open,[System.IO.FileAccess]::ReadWrite,[System.IO.FileShare]::None)

        # Close the test connection if the file opened successfully.
        $stream.Close(); $stream.Dispose(); return $false
    } catch { return $true }
}

# This function keeps only the newest backup files.
function Maintain-Backups {
    if (Test-Path $global:BackupPath) {
        # Gets backup files and puts the newest ones first.
        $allBackups = Get-ChildItem -Path $global:BackupPath -Filter "Master_Dashboard_Backup_*.xlsx" | Sort-Object LastWriteTime -Descending

        # Deletes older backups if there are more than 5.
        if ($allBackups.Count -gt 5) { $allBackups[5..($allBackups.Count - 1)] | Remove-Item -Force -ErrorAction SilentlyContinue }
    }
}

# This function updates one config value inside the config file.
function Set-ConfigVariable ($VarName, $NewValue) {
    if (Test-Path $ConfigPath) {
        $content = Get-Content $ConfigPath -Raw

        # Warning: This pattern finds the exact config line to replace. Change carefully.
        $pattern = "(?m)^(`$global:$VarName\s*=\s*)`".*?`""

        if ($content -match $pattern) {
            $content = $content -replace $pattern, "`$1`"$NewValue`""

            # Saves the updated config back into the file.
            Set-Content -Path $ConfigPath -Value $content
        }
    }
}

# This function makes clean host name keys for matching.
function Normalize-HostKey {
    param([string]$HostValue)

    # Returns an empty list if the input is blank.
    if ([string]::IsNullOrWhiteSpace($HostValue)) { return @() }

    # Full name in clean uppercase form.
    $full  = $HostValue.Trim().ToUpper()

    # Short name means the part before the first dot.
    $short = ($full.Split('.')[0]).Trim().ToUpper()

    $keys = New-Object System.Collections.Generic.List[string]

    # Add the full name if it has a value.
    if (-not [string]::IsNullOrWhiteSpace($full)) { [void]$keys.Add($full) }

    # Add the short name too, but only if it is different.
    if (-not [string]::IsNullOrWhiteSpace($short) -and $short -ne $full) { [void]$keys.Add($short) }

    # Removes duplicates before returning the list.
    return @($keys | Select-Object -Unique)
}
