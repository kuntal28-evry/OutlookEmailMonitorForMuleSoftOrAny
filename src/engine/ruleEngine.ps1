
function Get-MonitoringConfiguration {

    param(
        [string]$ProjectRoot = (Get-Location).Path
    )

    $senderPath = Join-Path $ProjectRoot "config/senders.json"
    $rulePath = Join-Path $ProjectRoot "config/rules.json"

    if (!(Test-Path -LiteralPath $senderPath -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "Required configuration file is missing: senders.json."
        )
    }

    if (!(Test-Path -LiteralPath $rulePath -PathType Leaf)) {
        throw [System.IO.FileNotFoundException]::new(
            "Required configuration file is missing: rules.json."
        )
    }

    try {
        $senders = Get-Content -LiteralPath $senderPath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file senders.json is unreadable or contains invalid JSON."
        )
    }

    try {
        $rules = Get-Content -LiteralPath $rulePath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file rules.json is unreadable or contains invalid JSON."
        )
    }

    if (
        $null -eq $senders -or
        $null -eq $senders.PSObject.Properties["senders"] -or
        $senders.senders -isnot [array] -or
        $senders.senders.Count -eq 0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file senders.json must define a non-empty senders array."
        )
    }

    $senderIds = @()
    foreach ($sender in $senders.senders) {
        if (
            $null -eq $sender -or
            [string]::IsNullOrWhiteSpace([string]$sender.id) -or
            [string]::IsNullOrWhiteSpace([string]$sender.email) -or
            $sender.PSObject.Properties["enabled"] -eq $null -or
            $sender.enabled -isnot [bool]
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Each sender in senders.json must define id, email, and enabled."
            )
        }

        $senderIds += [string]$sender.id
    }

    if (
        $null -eq $rules -or
        $null -eq $rules.PSObject.Properties["rules"] -or
        $rules.rules -isnot [array] -or
        $rules.rules.Count -eq 0
    ) {
        throw [System.IO.InvalidDataException]::new(
            "Configuration file rules.json must define a non-empty rules array."
        )
    }

    $conditionProperties = @(
        "failureConditions",
        "successConditions",
        "recoveryConditions",
        "finalSuccessConditions",
        "finalFailureConditions"
    )

    foreach ($rule in $rules.rules) {
        if (
            $null -eq $rule -or
            [string]::IsNullOrWhiteSpace([string]$rule.id) -or
            [string]::IsNullOrWhiteSpace([string]$rule.senderId) -or
            $rule.PSObject.Properties["enabled"] -eq $null -or
            $rule.enabled -isnot [bool] -or
            $senderIds -notcontains [string]$rule.senderId
        ) {
            throw [System.IO.InvalidDataException]::new(
                "Each rule must define id, senderId, enabled, and a configured sender."
            )
        }

        foreach ($propertyName in $conditionProperties) {
            $conditionProperty = $rule.PSObject.Properties[$propertyName]
            if ($null -eq $conditionProperty -or $conditionProperty.Value -isnot [array]) {
                throw [System.IO.InvalidDataException]::new(
                    "Each rule must define all condition properties as arrays."
                )
            }

            foreach ($condition in $conditionProperty.Value) {
                if ([string]::IsNullOrWhiteSpace([string]$condition)) {
                    throw [System.IO.InvalidDataException]::new(
                        "Rule condition arrays cannot contain empty values."
                    )
                }
            }
        }
    }

    return [PSCustomObject]@{
        Senders = $senders.senders
        Rules   = $rules.rules
    }
}


function Get-ApplicableRules {

    param(
        [string]$SenderEmail,
        $Configuration
    )

    # Find the configured and enabled sender
    $sender = $Configuration.Senders |
        Where-Object {
            $_.enabled -eq $true -and
            $_.email.Trim() -ieq $SenderEmail.Trim()
        } |
        Select-Object -First 1

    if ($null -eq $sender) {
        return @()
    }

    # Find enabled rules assigned to this sender
    $applicableRules = @(
        $Configuration.Rules |
            Where-Object {
                $_.enabled -eq $true -and
                $_.senderId -eq $sender.id
            }
    )

    return $applicableRules
}
