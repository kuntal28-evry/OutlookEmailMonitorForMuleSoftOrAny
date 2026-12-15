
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


function Get-ApplicableMonitoringSource {

    param(
        [string]$SenderEmail,
        $Configuration
    )

    if ($null -eq $Configuration.PSObject.Properties["Sources"]) {
        return $null
    }

    $ruleSourceIds = @(
        foreach ($rule in @($Configuration.Rules)) {
            if ($rule.enabled -eq $true) {
                foreach ($sourceId in @($rule.sourceIds)) {
                    [string]$sourceId
                }
            }
        }
    )
    $matchingSources = @(
        foreach ($source in @($Configuration.Sources)) {
            if (
                $source.enabled -ne $true -or
                $ruleSourceIds -notcontains [string]$source.id
            ) {
                continue
            }

            if ($source.senderMatch.mode -eq "any") {
                $source
                continue
            }

            $hasMatchingAddress = @(
                $source.senderMatch.addresses |
                    Where-Object {
                        $_.enabled -eq $true -and
                        [string]::Equals(
                            ([string]$_.email).Trim(),
                            ([string]$SenderEmail).Trim(),
                            [System.StringComparison]::OrdinalIgnoreCase
                        )
                    }
            ).Count -gt 0
            if ($hasMatchingAddress) {
                $source
            }
        }
    )

    if ($matchingSources.Count -gt 1) {
        throw [System.IO.InvalidDataException]::new(
            "The sender matches multiple enabled monitoring sources; resolve the source overlap in email-sources.json."
        )
    }
    if ($matchingSources.Count -eq 0) {
        return $null
    }

    return $matchingSources[0]
}


function Get-ApplicableRules {

    param(
        [string]$SenderEmail,
        $Configuration
    )

    if ($null -ne $Configuration.PSObject.Properties["Sources"]) {
        $source = Get-ApplicableMonitoringSource `
            -SenderEmail $SenderEmail `
            -Configuration $Configuration
        if ($null -eq $source) {
            return @()
        }
        $sourceId = [string]$source.id
        return @(
            $Configuration.Rules |
                Where-Object {
                    $_.enabled -eq $true -and
                    @($_.sourceIds) -contains $sourceId
                }
        )
    }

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


function Get-GeneralMonitoringConfiguration {

    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    if (-not (Get-Command Import-EmailMonitorConfiguration -ErrorAction SilentlyContinue)) {
        throw [System.InvalidOperationException]::new(
            "The V2 email configuration loader must be loaded before general monitoring."
        )
    }

    $previousSnapshot = $null
    try {
        $previousSnapshot = Get-CurrentEmailMonitorConfiguration
    }
    catch [System.InvalidOperationException] {
        $previousSnapshot = $null
    }

    try {
        $configuration = Import-EmailMonitorConfiguration -ProjectRoot $ProjectRoot
        $referencedSourceIds = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        foreach ($rule in @($configuration.Rules)) {
            if ($rule.enabled -eq $true) {
                if (
                    $rule.type -eq "classification" -and
                    $rule.outcome -eq "PASS"
                ) {
                    throw [System.IO.InvalidDataException]::new(
                        "General monitoring uses SUCCESS rather than PASS; PASS rules belong to a separate evaluator."
                    )
                }
                foreach ($sourceId in @($rule.sourceIds)) {
                    $null = $referencedSourceIds.Add([string]$sourceId)
                }
            }
        }

        $addresses = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        foreach ($source in @($configuration.Sources)) {
            if (
                $source.enabled -ne $true -or
                -not $referencedSourceIds.Contains([string]$source.id)
            ) {
                continue
            }

            if ($source.senderMatch.mode -ne "allowlist") {
                throw [System.IO.InvalidDataException]::new(
                    "General monitoring requires an explicit sender allowlist for source '$($source.id)'."
                )
            }
            if (
                $source.outlook.mailbox.type -ne "default" -or
                @($source.outlook.folders).Count -ne 1 -or
                @($source.outlook.folders[0]).Count -ne 1 -or
                $source.outlook.folders[0][0] -ine "Inbox"
            ) {
                throw [System.IO.InvalidDataException]::new(
                    "General monitoring currently supports only the default Outlook Inbox for source '$($source.id)'."
                )
            }

            foreach ($address in @($source.senderMatch.addresses)) {
                if ($address.enabled -ne $true) {
                    continue
                }
                if (-not $addresses.Add(([string]$address.email).Trim())) {
                    throw [System.IO.InvalidDataException]::new(
                        "Enabled general monitoring sources cannot share a sender address."
                    )
                }
            }
        }

        return $configuration
    }
    catch {
        $script:EmailMonitorActiveConfiguration = $previousSnapshot
        throw
    }
}
