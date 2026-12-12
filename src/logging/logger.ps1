
function ConvertTo-MonitoringLogTimestamp {

    param(
        $Value
    )

    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) {
        return $null
    }

    $timestamp = [datetimeoffset]::MinValue
    if ($Value -is [datetimeoffset]) {
        $timestamp = [datetimeoffset]$Value
    }
    elseif ($Value -is [datetime]) {
        $dateTime = [datetime]$Value
        if ($dateTime.Kind -eq [System.DateTimeKind]::Unspecified) {
            $localOffset = [System.TimeZoneInfo]::Local.GetUtcOffset($dateTime)
            $timestamp = [datetimeoffset]::new($dateTime, $localOffset)
        }
        else {
            $timestamp = [datetimeoffset]::new($dateTime)
        }
    }
    elseif (-not [datetimeoffset]::TryParse(
            [string]$Value,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeLocal,
            [ref]$timestamp
        )) {
        return $null
    }

    return $timestamp.ToUniversalTime().ToString("o")
}


function Write-MonitoringLog {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [Parameter(Mandatory = $true)]
        $Classification,

        [bool]$AlertGenerated = $false,

        [string]$ErrorMessage = "",

        [string]$ProjectRoot = (Get-Location).Path
    )

    try {

        # Create logs directory if it does not exist
        $logDirectory = Join-Path $ProjectRoot "logs"

        if (!(Test-Path $logDirectory)) {
            New-Item -ItemType Directory -Path $logDirectory -Force |
                Out-Null
        }

        # Create one log file per day
        $date = Get-Date -Format "yyyy-MM-dd"

        $logFile = Join-Path $logDirectory "monitoring-$date.jsonl"

        # Collect matched conditions
        $matchedConditions = @()

        if ($null -ne $Classification.MatchedFailures) {
            $matchedConditions += @(
                $Classification.MatchedFailures
            )
        }

        if ($null -ne $Classification.MatchedSuccesses) {
            $matchedConditions += @(
                $Classification.MatchedSuccesses
            )
        }

        if ($null -ne $Classification.MatchedRecoveries) {
            $matchedConditions += @(
                $Classification.MatchedRecoveries
            )
        }

        $receivedTime = $null
        $receivedTimeStatus = "Missing"
        if ($null -ne $Email.PSObject.Properties["ReceivedTime"]) {
            if ($null -ne $Email.ReceivedTime) {
                $receivedTime = ConvertTo-MonitoringLogTimestamp `
                    -Value $Email.ReceivedTime
                $receivedTimeStatus = if ($null -eq $receivedTime) {
                    "Invalid"
                }
                else {
                    "Available"
                }
            }
        }
        $processedAt = $null
        if ($null -ne $Email.PSObject.Properties["ProcessedAt"]) {
            $processedAt = ConvertTo-MonitoringLogTimestamp `
                -Value $Email.ProcessedAt
        }
        if ($null -eq $processedAt) {
            $processedAt = (Get-Date).ToUniversalTime().ToString("o")
        }

        # Prepare structured log entry
        $logEntry = [PSCustomObject]@{
            EventId          = [guid]::NewGuid().ToString()
            TimestampUtc     = (Get-Date).ToUniversalTime().ToString("o")
            ReceivedTime     = $receivedTime
            ReceivedTimeStatus = $receivedTimeStatus
            ProcessedAt      = $processedAt
            Sender           = "[redacted]"
            Classification   = [string]$Classification.Status
            Reason           = [string]$Classification.Reason
            MatchedConditions = @($matchedConditions)
            AlertGenerated   = $AlertGenerated
            ErrorMessage     = $ErrorMessage
        }

        # Convert to compact JSON (one JSON object per line)
        $json = $logEntry | ConvertTo-Json -Depth 5 -Compress

        # Append without overwriting previous entries
        Add-Content -Path $logFile -Value $json -Encoding UTF8

        Write-Host "Monitoring log saved successfully." -ForegroundColor Green

        return $logFile
    }
    catch {
        Write-Host "Failed to write monitoring log." -ForegroundColor Red
        throw [System.IO.IOException]::new(
            "Unable to write the monitoring log."
        )
    }
}
