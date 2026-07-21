param (
    [string]$RemoteComputer
)

# -----------------------------------------------
# Script Name: UpdateFail_RemoteV2.ps1
# Description: This script performs remote update troubleshooting steps
#              without interactive prompts so it can be used by the main tool
#              for single-host or batch execution.
# Version: 2.0
# Author: Shahnavaz Shaikh
# -----------------------------------------------

# Support positional argument if -RemoteComputer not provided
if (-not $RemoteComputer -and $args.Count -ge 1) {
    $RemoteComputer = $args[0]
}

# Validate input
# The script checks if you gave a computer name.
# If not, it shows usage examples and stops.
if ([string]::IsNullOrWhiteSpace($RemoteComputer)) {
    Write-Host "ERROR: No computer name provided."
    Write-Host "Usage examples:"
    Write-Host "  .\UpdateFail_RemoteV2.ps1 PC123"
    Write-Host "  .\UpdateFail_RemoteV2.ps1 -RemoteComputer PC123"
    exit 1
}

$RemoteComputer = $RemoteComputer.Trim().ToUpper()

# ------------------ CONFIG ------------------ #

# Age threshold in days for registry.pol
$MaxRegistryPolAgeDays = 14

# Disk free space warning threshold (GB)
$MinFreeSpaceGB = 5

# Wait times after update cycle triggers
$WaitAfterScanSeconds   = 60
$WaitAfterDeploySeconds = 60

# ------------------ HELPER ------------------ #

# This helper prints one timestamped line to the console.
# The main tool can capture these lines inside Terminal Output.
function Add-Report {
    param([string]$Text)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Write-Host "$timestamp - $Text"
}

# ------------------ MAIN LOGIC ------------------ #

$session = $null

try {
    Add-Report "Script started."
    Write-Host "Target Computer: $RemoteComputer"
    Add-Report "Target computer: $RemoteComputer"

    # 1) Test WinRM connectivity first
    Write-Host "Testing WinRM connectivity to $RemoteComputer using current credentials..."
    Add-Report "Testing WinRM connectivity to $RemoteComputer using current credentials..."

    try {
    Test-WSMan -ComputerName $RemoteComputer -ErrorAction Stop | Out-Null
    Write-Host "WinRM connectivity to ${RemoteComputer}: OK"
    Add-Report "WinRM connectivity to ${RemoteComputer}: OK."
}
catch {
    Write-Host "Failed WinRM connectivity test to $RemoteComputer"
    Write-Host "Details: $($_.Exception.Message)"
    Add-Report "WinRM connectivity FAILED: $($_.Exception.Message)"
    exit 1
}


    # 2) Create remote PowerShell session
    Write-Host "Attempting to create remote session to $RemoteComputer..."
    Add-Report "Creating PSSession to $RemoteComputer..."

    try {
        $session = New-PSSession -ComputerName $RemoteComputer -ErrorAction Stop
        Add-Report "PSSession created successfully."
    }
    catch {
        Write-Host "Failed to connect to $RemoteComputer"
        Write-Host "Details: $($_.Exception.Message)"
        Add-Report "Failed to create PSSession: $($_.Exception.Message)"
        exit 1
    }

    # 3) Analyze reboot state and WUAHandler.log
    Write-Host "Step 0: Analyzing reboot state and WUAHandler.log..."
    Add-Report "Analyzing reboot state and WUAHandler.log on remote."

    $wuaSummary = Invoke-Command -Session $session -ScriptBlock {
        $result = [PSCustomObject]@{
            Exists          = $false
            RestartRequired = $false
            RestartSources  = @()
            PendingUpdates  = $false
            Detail          = "WUAHandler.log not found."
            LastScanLine    = $null
        }

        try {
            if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') {
                $result.RestartRequired = $true
                $result.RestartSources += 'CBS'
            }
        } catch {}

        try {
            if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') {
                $result.RestartRequired = $true
                $result.RestartSources += 'WUAU'
            }
        } catch {}

        try {
            $val = Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name 'PendingFileRenameOperations' -ErrorAction SilentlyContinue
            if ($val -and $val.PendingFileRenameOperations -and $val.PendingFileRenameOperations.Length -gt 0) {
                $result.RestartRequired = $true
                $result.RestartSources += 'PendingFileRename'
            }
        } catch {}

        try {
            $ccmUtil = Get-WmiObject -Namespace 'root\ccm\ClientSDK' -Class 'CCM_ClientUtilities' -ErrorAction Stop
            $status  = $ccmUtil.DetermineIfRebootPending()
            if ($status -and $status.RebootPending) {
                $result.RestartRequired = $true
                $result.RestartSources += 'SCCM'
            }
        } catch {}

        $wuaPath = "C:\Windows\CCM\Logs\WUAHandler.log"
        if (-not (Test-Path $wuaPath)) {
            return $result
        }

        $result.Exists = $true

        try {
            $lines = Get-Content -Path $wuaPath -Tail 500

            $noUpdatesMatch = $lines | Select-String -Pattern 'no updates are available|no applicable updates|no update is available'
            $pendingMatch   = $lines | Select-String -Pattern 'is not installed|IsInstalled = 0|Pending update|Download required'

            if ($noUpdatesMatch) {
                $result.PendingUpdates = $false
                $result.Detail = "No applicable updates detected in recent WUAHandler entries."
            }
            elseif ($pendingMatch) {
                $result.PendingUpdates = $true
                $result.Detail = "Evidence of pending or not-installed updates in recent WUAHandler.log entries."
            }
            elseif (-not $result.RestartRequired) {
                $result.PendingUpdates = $false
                $result.Detail = "Could not clearly determine pending state from recent WUAHandler entries."
            }
            else {
                $result.PendingUpdates = $false
                $result.Detail = "Restart required flag seen; pending state is unclear from recent entries."
            }

            $lastScanLineObj = $lines | Select-String -Pattern 'Scan' | Select-Object -Last 1
            if ($lastScanLineObj) {
                $result.LastScanLine = $lastScanLineObj.Line.Trim()
            }
        }
        catch {
            $result.Detail = "Error reading WUAHandler.log: $($_.Exception.Message)"
        }

        return $result
    }

    if ($wuaSummary) {
        $restartText = if ($wuaSummary.RestartRequired) { "YES" } else { "NO" }
        $pendingText = if ($wuaSummary.PendingUpdates) { "LIKELY" } else { "NO / UNKNOWN" }
        $sourcesText = if ($wuaSummary.RestartSources -and $wuaSummary.RestartSources.Count -gt 0) {
            ($wuaSummary.RestartSources | Sort-Object -Unique) -join ', '
        }
        else {
            "None"
        }

        Write-Host "Reboot check summary:"
        Write-Host "  RestartRequired : $restartText"
        Write-Host "  Sources         : $sourcesText"
        Write-Host "  PendingUpdates  : $pendingText"
        Write-Host "  Detail          : $($wuaSummary.Detail)"
        if ($wuaSummary.LastScanLine) {
            Write-Host "  LastScanLine    : $($wuaSummary.LastScanLine)"
        }

        Add-Report "Reboot check - RestartRequired=$restartText, Sources=$sourcesText, PendingUpdates=$pendingText, Detail='$($wuaSummary.Detail)'"
        if ($wuaSummary.LastScanLine) {
            Add-Report "Last scan entry: $($wuaSummary.LastScanLine)"
        }
    }
    else {
        Write-Host "Unable to retrieve reboot / WUAHandler analysis from remote machine."
        Add-Report "Unable to retrieve reboot / WUAHandler analysis from remote machine."
    }

    # 4) Check registry.pol age and delete only if older than threshold
    Write-Host "Step 1: Checking registry.pol..."
    Add-Report "Checking registry.pol on remote machine."

    $regResult = Invoke-Command -Session $session -ScriptBlock {
        param($maxAgeDays)

        $regPolPath = "C:\Windows\System32\GroupPolicy\Machine\registry.pol"
        $obj = [PSCustomObject]@{
            Exists     = $false
            LastWrite  = $null
            AgeDays    = $null
            Deleted    = $false
            Error      = $null
        }

        try {
            if (Test-Path $regPolPath) {
                $obj.Exists = $true
                $item = Get-Item $regPolPath
                $obj.LastWrite = $item.LastWriteTime
                $obj.AgeDays = (New-TimeSpan -Start $item.LastWriteTime -End (Get-Date)).TotalDays

                if ($obj.AgeDays -gt $maxAgeDays) {
                    try {
                        Remove-Item -Path $regPolPath -Force -ErrorAction Stop
                        $obj.Deleted = $true
                    }
                    catch {
                        $obj.Error = "Failed to delete registry.pol: $($_.Exception.Message)"
                    }
                }
            }
        }
        catch {
            $obj.Error = "Error checking registry.pol: $($_.Exception.Message)"
        }

        return $obj
    } -ArgumentList $MaxRegistryPolAgeDays

    if ($regResult.Exists) {
        $ageRounded = [math]::Round($regResult.AgeDays, 1)
        Add-Report "registry.pol found. LastWrite=$($regResult.LastWrite), AgeDays=$ageRounded"

        if ($regResult.Deleted) {
            Write-Host "registry.pol older than $MaxRegistryPolAgeDays days and deleted."
            Add-Report "registry.pol older than $MaxRegistryPolAgeDays days. Deleted=TRUE."
        }
        elseif ($regResult.Error) {
            Write-Host "Error handling registry.pol: $($regResult.Error)"
            Add-Report "Error handling registry.pol: $($regResult.Error)"
        }
        else {
            Write-Host "registry.pol within age threshold; not deleted."
            Add-Report "registry.pol within age threshold; not deleted."
        }
    }
    else {
        Write-Host "registry.pol not found."
        Add-Report "registry.pol not found."
    }

    # 5) Check free space on system drive
    Write-Host "Step 2: Checking free disk space..."
    Add-Report "Checking free disk space on remote machine."

    $diskInfo = Invoke-Command -Session $session -ScriptBlock {
        $os = Get-WmiObject -Class Win32_OperatingSystem
        $sysDrive = $os.SystemDrive
        $drive = Get-WmiObject Win32_LogicalDisk -Filter ("DeviceID='{0}'" -f $sysDrive)

        [PSCustomObject]@{
            SystemDrive = $sysDrive
            FreeGB      = [math]::Round($drive.FreeSpace / 1GB, 2)
            TotalGB     = [math]::Round($drive.Size / 1GB, 2)
        }
    }

    if ($diskInfo) {
        Write-Host "Available Space: Drive=$($diskInfo.SystemDrive), FreeGB=$($diskInfo.FreeGB), TotalGB=$($diskInfo.TotalGB)"
        Add-Report "Available Space - Drive=$($diskInfo.SystemDrive), FreeGB=$($diskInfo.FreeGB), TotalGB=$($diskInfo.TotalGB)"

        if ($diskInfo.FreeGB -lt $MinFreeSpaceGB) {
            Write-Host "WARNING: Free space below $MinFreeSpaceGB GB; this can block updates."
            Add-Report "WARNING: Free space below $MinFreeSpaceGB GB; this can block updates."
        }
    }
    else {
        Write-Host "Unable to determine disk space on remote machine."
        Add-Report "Unable to determine disk space on remote machine."
    }

    # 6) Trigger update scan and deployment evaluation cycles
    Write-Host "Step 3: Triggering Software Update Scan and Deployment Evaluation cycles..."
    Add-Report "Triggering Software Update Scan and Deployment Evaluation cycles."

    $updateResult = Invoke-Command -Session $session -ScriptBlock {
        $namespace   = "root\ccm"
        $class       = "sms_client"
        $scanGuid    = "{00000000-0000-0000-0000-000000000113}"
        $deployGuid  = "{00000000-0000-0000-0000-000000000114}"

        $result = [PSCustomObject]@{
            ScanStatus   = ""
            DeployStatus = ""
        }

        try {
            Invoke-WmiMethod -Namespace $namespace -Class $class -Name TriggerSchedule -ArgumentList $scanGuid | Out-Null
            $result.ScanStatus = "Scan cycle triggered successfully."
        }
        catch {
            $result.ScanStatus = "Scan cycle FAILED: $($_.Exception.Message)"
        }

        Start-Sleep -Seconds $using:WaitAfterScanSeconds

        try {
            Invoke-WmiMethod -Namespace $namespace -Class $class -Name TriggerSchedule -ArgumentList $deployGuid | Out-Null
            $result.DeployStatus = "Deployment evaluation cycle triggered successfully."
        }
        catch {
            $result.DeployStatus = "Deployment evaluation cycle FAILED: $($_.Exception.Message)"
        }

        Start-Sleep -Seconds $using:WaitAfterDeploySeconds

        return $result
    }

    if ($updateResult) {
        Write-Host "Update Scan Cycle: $($updateResult.ScanStatus)"
        Write-Host "Deployment Evaluation Cycle: $($updateResult.DeployStatus)"
        Add-Report "Update Scan Cycle: $($updateResult.ScanStatus)"
        Add-Report "Deployment Evaluation Cycle: $($updateResult.DeployStatus)"
    }
    else {
        Write-Host "Update cycle trigger returned no status."
        Add-Report "Update cycle trigger returned no status."
    }

    # 7) Reset SoftwareDistribution and make sure services are back
    Write-Host "Step 4: Resetting Windows Update cache (SoftwareDistribution)..."
    Add-Report "Resetting Windows Update cache (SoftwareDistribution) on remote machine."

    $resetResult = Invoke-Command -Session $session -ScriptBlock {
        $result = [PSCustomObject]@{
            Deleted           = $false
            DeleteError       = $null
            ServiceError      = $null
            CcmExecStarted    = $false
            CcmExecStartError = $null
        }

        $wuaService = "wuauserv"
        $sdPath     = "C:\Windows\SoftwareDistribution"

        try {
            Stop-Service -Name $wuaService -Force -ErrorAction SilentlyContinue
            Set-Service -Name $wuaService -StartupType Disabled -ErrorAction SilentlyContinue
        }
        catch {
            $result.ServiceError = "Failed to stop/disable wuauserv: $($_.Exception.Message)"
        }

        if (Test-Path $sdPath) {
            try {
                Remove-Item -Path $sdPath -Recurse -Force -ErrorAction Stop
                $result.Deleted = $true
            }
            catch {
                try {
                    Stop-Service -Name $wuaService -Force -ErrorAction SilentlyContinue
                    Set-Service -Name $wuaService -StartupType Disabled -ErrorAction SilentlyContinue
                    Start-Sleep -Seconds 5
                    Remove-Item -Path $sdPath -Recurse -Force -ErrorAction Stop
                    $result.Deleted = $true
                }
                catch {
                    $result.DeleteError = "Failed to delete SoftwareDistribution: $($_.Exception.Message)"
                }
            }
        }

        try {
            Set-Service -Name $wuaService -StartupType Automatic -ErrorAction SilentlyContinue
            Start-Service -Name $wuaService -ErrorAction SilentlyContinue
        }
        catch {
            if (-not $result.ServiceError) {
                $result.ServiceError = "Failed to re-enable/start wuauserv: $($_.Exception.Message)"
            }
        }

        try {
            $svc = Get-Service -Name 'CcmExec' -ErrorAction SilentlyContinue
            if ($svc -and $svc.Status -ne 'Running') {
                Start-Service -Name 'CcmExec' -ErrorAction SilentlyContinue
                $result.CcmExecStarted = $true
            }
        }
        catch {
            $result.CcmExecStartError = "Failed to start CcmExec: $($_.Exception.Message)"
        }

        return $result
    }

    if ($resetResult) {
        if ($resetResult.Deleted) {
            Write-Host "SoftwareDistribution deleted successfully on remote machine."
            Add-Report "SoftwareDistribution deleted successfully on remote machine."
        }
        elseif ($resetResult.DeleteError) {
            Write-Host $resetResult.DeleteError
            Add-Report $resetResult.DeleteError
        }
        else {
            Write-Host "SoftwareDistribution folder not deleted (did not exist or unknown state)."
            Add-Report "SoftwareDistribution folder not deleted (did not exist or unknown state)."
        }

        if ($resetResult.ServiceError) {
            Write-Host $resetResult.ServiceError
            Add-Report $resetResult.ServiceError
        }

        if ($resetResult.CcmExecStarted) {
            Write-Host "CcmExec service was not running and has been started."
            Add-Report "CcmExec service was not running and has been started."
        }

        if ($resetResult.CcmExecStartError) {
            Write-Host $resetResult.CcmExecStartError
            Add-Report $resetResult.CcmExecStartError
        }
    }
    else {
        Write-Host "Windows Update cache reset returned no status."
        Add-Report "Windows Update cache reset returned no status."
    }

    Write-Host "All automated troubleshooting steps completed on $RemoteComputer."
    Add-Report "All requested steps completed on remote machine."
}
finally {
    if ($session) {
        Remove-PSSession $session -ErrorAction SilentlyContinue
        Write-Host "Remote session closed."
        Add-Report "PSSession removed."
    }
}
