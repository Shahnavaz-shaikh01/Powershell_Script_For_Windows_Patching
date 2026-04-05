param (
    [string]$RemoteComputer
)

# Support positional argument if -RemoteComputer not provided
if (-not $RemoteComputer -and $args.Count -ge 1) {
    $RemoteComputer = $args[0]
}

# Validate input
if ([string]::IsNullOrWhiteSpace($RemoteComputer)) {
    Write-Host "ERROR: No computer name provided." -ForegroundColor Red
    Write-Host ""
    Write-Host "Usage examples:" -ForegroundColor Yellow
    Write-Host "  .\Get-RemoteInstalledApplications.ps1 PC123"
    Write-Host "  .\Get-RemoteInstalledApplications.ps1 -RemoteComputer PC123"
    exit 1
}

Write-Host "Target Computer: $RemoteComputer" -ForegroundColor Cyan

# Try creating a remote session with error handling
try {
    Write-Host "Attempting to create remote session to $RemoteComputer..." -ForegroundColor Cyan
    $session = New-PSSession -ComputerName $RemoteComputer -ErrorAction Stop
}
catch {
    Write-Host "Failed to connect to $RemoteComputer" -ForegroundColor Red
    Write-Host "Details: $($_.Exception.Message)" -ForegroundColor DarkRed
    exit 1
}

try {
    # Run remote command to collect installed applications
    $apps = Invoke-Command -Session $session -ScriptBlock {

        $paths = @(
            "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKLM:\Software\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
            "HKCU:\Software\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
        )

        Get-ItemProperty -Path $paths -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName } |
            Select-Object `
                @{Name = 'ComputerName';   Expression = { $env:COMPUTERNAME } },
                @{Name = 'DisplayName';    Expression = { $_.DisplayName } },
                @{Name = 'DisplayVersion'; Expression = { $_.DisplayVersion } },
                @{Name = 'Publisher';      Expression = { $_.Publisher } },
                @{Name = 'InstallDate';    Expression = {
                        if ($_.InstallDate -and $_.InstallDate -match '^\d{8}$') {
                            # Convert YYYYMMDD to readable date if present
                            [datetime]::ParseExact($_.InstallDate, 'yyyyMMdd', $null)
                        } else {
                            $_.InstallDate
                        }
                    }
                }

    }

    if (-not $apps) {
        Write-Host "No application data returned from $RemoteComputer." -ForegroundColor Yellow
        return
    }

    # Sort once locally
    $apps = $apps | Sort-Object DisplayName

    # Show a preview on screen
    Write-Host "`nSample results from ${RemoteComputer}:" -ForegroundColor Cyan
    $apps | Select-Object -First 50 | Format-Table -AutoSize

    # Build local output path
    $timestamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
    $outputDir  = "C:\Temp"
    $outputFile = "InstalledApplications_{0}_{1}.csv" -f $RemoteComputer, $timestamp
    $outputPath = Join-Path $outputDir $outputFile

    # Ensure folder exists
    if (-not (Test-Path -Path $outputDir)) {
        New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
    }

    # Export full result to CSV on *local* machine
    $apps | Export-Csv -Path $outputPath -NoTypeInformation -Encoding UTF8

    Write-Host "`nFull results exported to: $outputPath" -ForegroundColor Green
}
finally {
    if ($session) {
        Remove-PSSession $session
    }
}