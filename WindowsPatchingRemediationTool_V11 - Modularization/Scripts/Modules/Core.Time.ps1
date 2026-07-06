# This function turns a short time zone name into a Windows time zone name.
function Get-WindowsTimeZone ($tzInput) {
    # Warning: This map is important for time zone matching. Change carefully.
    $tzMap = @{
        'IST'='India Standard Time';'EST'='Eastern Standard Time';'EDT'='Eastern Standard Time';
        'PST'='Pacific Standard Time';'PDT'='Pacific Standard Time';'CST'='Central Standard Time';
        'CDT'='Central Standard Time';'MST'='Mountain Standard Time';'MDT'='Mountain Standard Time';
        'GMT'='GMT Standard Time';'BST'='GMT Standard Time';'UTC'='UTC';
        'CET'='Central Europe Standard Time';'CEST'='Central Europe Standard Time';
        'GST'='Arabian Standard Time';'SGT'='Singapore Standard Time';
        'AEST'='AUS Eastern Standard Time';'JST'='Tokyo Standard Time';'CST_CHINA'='China Standard Time'
    }

    # Removes extra spaces from the input.
    $cleanInput = $tzInput.Trim()

    # If the short name is in the map, use the full Windows name.
    if ($tzMap.ContainsKey($cleanInput.ToUpper())) { return [System.TimeZoneInfo]::FindSystemTimeZoneById($tzMap[$cleanInput.ToUpper()]) }
    else { return [System.TimeZoneInfo]::FindSystemTimeZoneById($cleanInput) }
}

# This function gives the short name for a full time zone name.
function Get-TZAbbrev ($tzId) {
    $abbrevMap = @{
        'India Standard Time'='IST';'Eastern Standard Time'='EST';'Pacific Standard Time'='PST';
        'Central Standard Time'='CST';'Mountain Standard Time'='MST';'GMT Standard Time'='GMT';
        'UTC'='UTC';'Central Europe Standard Time'='CET';'Arabian Standard Time'='GST';
        'Singapore Standard Time'='SGT';'AUS Eastern Standard Time'='AEST';'Tokyo Standard Time'='JST';
        'China Standard Time'='CST'
    }

    # Returns the short name if it exists.
    if ($abbrevMap.ContainsKey($tzId)) { return $abbrevMap[$tzId] }

    # If no short name is found, return the original value.
    return $tzId
}

# This function gets the current time in the chosen target time zone.
function Get-TargetTZNow {
    try {
        $tz = Get-WindowsTimeZone $global:TargetTZ

        # Converts the current time to the target time zone.
        return [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $tz).DateTime
    }
    catch {
        # If time zone conversion fails, use the local computer time.
        return (Get-Date)
    }
}

# This function makes a run ID using the target time and time zone short name.
function Get-RunCycleId {
    try {
        $tz     = Get-WindowsTimeZone $global:TargetTZ
        $tzNow  = [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, $tz)
        $abbrev = Get-TZAbbrev $tz.Id

        # Warning: This format may be used by logs or file names. Change carefully.
        return ($tzNow.ToString("yyyyMMdd-HHmm") + "-" + $abbrev)
    }
    catch {
        # Fallback if time zone work fails.
        return (Get-Date -Format "yyyyMMdd-HHmm")
    }
}
