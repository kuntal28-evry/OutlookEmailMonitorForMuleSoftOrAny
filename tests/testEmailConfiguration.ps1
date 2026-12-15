$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $projectRoot "src\engine\configurationLoader.ps1")

$script:passed = 0
$script:tempRoots = [System.Collections.Generic.List[string]]::new()


function Assert-EmailConfigurationTest {

    param(
        [bool]$Condition,
        [string]$Name
    )

    if (-not $Condition) {
        throw "FAILED: $Name"
    }
    $script:passed++
    Write-Host "PASS: $Name"
}


function New-EmailConfigurationTestRoot {

    param(
        [string]$SourcesJson,
        [string]$RulesJson,
        [switch]$OmitSources,
        [switch]$OmitRules
    )

    $root = Join-Path `
        ([System.IO.Path]::GetTempPath()) `
        ("EmailMonitorConfigurationTest-" + [guid]::NewGuid().ToString("N"))
    $config = Join-Path $root "config"
    $null = New-Item -ItemType Directory -Path $config -Force
    $script:tempRoots.Add($root)
    if (-not $OmitSources) {
        [System.IO.File]::WriteAllText(
            (Join-Path $config "email-sources.json"),
            $SourcesJson,
            [System.Text.Encoding]::UTF8
        )
    }
    if (-not $OmitRules) {
        [System.IO.File]::WriteAllText(
            (Join-Path $config "email-rules.json"),
            $RulesJson,
            [System.Text.Encoding]::UTF8
        )
    }
    return $root
}


function ConvertTo-EmailConfigurationJson {

    param($Document)

    return ConvertTo-Json -InputObject $Document -Depth 30
}


function Get-EmailConfigurationError {

    param([string]$Root)

    try {
        Import-EmailMonitorConfiguration -ProjectRoot $Root | Out-Null
        return $null
    }
    catch {
        return $_.Exception.Message
    }
}


$sourcesPath = Join-Path $projectRoot "config\email-sources.json"
$rulesPath = Join-Path $projectRoot "config\email-rules.json"
$validSourcesJson = Get-Content -LiteralPath $sourcesPath -Raw
$validRulesJson = Get-Content -LiteralPath $rulesPath -Raw
$validSourcesDocument = ConvertFrom-Json -InputObject $validSourcesJson
$validRulesDocument = ConvertFrom-Json -InputObject $validRulesJson

try {
    $loaded = Import-EmailMonitorConfiguration -ProjectRoot $projectRoot
    Assert-EmailConfigurationTest `
        -Condition (
            $loaded.Sources.Count -eq 3 -and
            $loaded.Rules.Count -eq 9 -and
            $loaded.Rules[0].type -eq "detection" -and
            $loaded.Rules[0].outcome -eq "UNKNOWN" -and
            @($loaded.Rules | Where-Object { $_.type -eq "classification" }).Count -eq 8 -and
            @(
                $loaded.Rules |
                    Where-Object {
                        $_.id -in @(
                            "customer-sync-http-status-failure",
                            "customer-sync-explicit-failure-status",
                            "customer-sync-explicit-success-status"
                        )
                    }
            ).Count -eq 3
        ) `
        -Name "Valid sources, detection-only BUG rule, and CustomerSync rules load"

    $bugSource = $loaded.Sources |
        Where-Object { $_.id -eq "bug-mail" }
    $muleSoftSource = $loaded.Sources |
        Where-Object { $_.id -eq "mulesoft" }
    Assert-EmailConfigurationTest `
        -Condition (
            $bugSource.senderMatch.mode -eq "allowlist" -and
            $bugSource.senderMatch.addresses[0].email -eq "123@gmail.com" -and
            $muleSoftSource.senderMatch.mode -eq "any" -and
            $muleSoftSource.senderMatch.addresses.Count -eq 0
        ) `
        -Name "BUG allowlist and explicit MuleSoft unrestricted mode are represented"

    Assert-EmailConfigurationTest `
        -Condition (
            @(
                $loaded.Rules |
                    Where-Object {
                        $_.type -eq "classification" -and
                        $_.conditions.any[0].operator -eq "containsIgnoringNegation"
                    }
            ).Count -eq 5
        ) `
        -Name "CustomerSync rules use the negation-aware literal operator"

    Assert-EmailConfigurationTest `
        -Condition ([object]::ReferenceEquals(
            $loaded,
            (Get-CurrentEmailMonitorConfiguration)
        )) `
        -Name "Successfully loaded configuration becomes the active snapshot"

    $missingSourcesRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson $validRulesJson `
        -OmitSources
    $errorText = Get-EmailConfigurationError -Root $missingSourcesRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*email-sources.json*missing*") `
        -Name "Missing source configuration is rejected with a clear file error"

    $missingRulesRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson $validRulesJson `
        -OmitRules
    $errorText = Get-EmailConfigurationError -Root $missingRulesRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*email-rules.json*missing*") `
        -Name "Missing rule configuration is rejected with a clear file error"

    $invalidJsonRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson "{"
    $errorText = Get-EmailConfigurationError -Root $invalidJsonRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*email-rules.json*Invalid JSON*") `
        -Name "Malformed JSON is rejected with a clear file error"

    $missingPropertyDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validSourcesDocument)
    $missingPropertyDocument.sources[0].PSObject.Properties.Remove("application")
    $missingPropertyRoot = New-EmailConfigurationTestRoot `
        -SourcesJson (ConvertTo-EmailConfigurationJson $missingPropertyDocument) `
        -RulesJson $validRulesJson
    $errorText = Get-EmailConfigurationError -Root $missingPropertyRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Missing required property 'application'*") `
        -Name "Missing required JSON properties are rejected"

    $duplicateSourceDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validSourcesDocument)
    $duplicateSourceDocument.sources += $duplicateSourceDocument.sources[0]
    $duplicateSourceRoot = New-EmailConfigurationTestRoot `
        -SourcesJson (ConvertTo-EmailConfigurationJson $duplicateSourceDocument) `
        -RulesJson $validRulesJson
    $errorText = Get-EmailConfigurationError -Root $duplicateSourceRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Duplicate identifier*customer-sync*") `
        -Name "Duplicate source identifiers are rejected"

    $duplicateRuleDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $duplicateRuleDocument.rules += $duplicateRuleDocument.rules[0]
    $duplicateRuleRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $duplicateRuleDocument)
    $errorText = Get-EmailConfigurationError -Root $duplicateRuleRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Duplicate identifier*bug-subject-detection*") `
        -Name "Duplicate rule identifiers are rejected"

    $unknownSourceDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $unknownSourceDocument.rules[0].sourceIds = @("missing-source")
    $unknownSourceRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $unknownSourceDocument)
    $errorText = Get-EmailConfigurationError -Root $unknownSourceRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Unknown source reference*missing-source*") `
        -Name "Unknown source references are rejected"

    $unsupportedOperatorDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $unsupportedOperatorDocument.rules[0].conditions.all[0].operator =
        "executePowerShell"
    $unsupportedOperatorRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $unsupportedOperatorDocument)
    $errorText = Get-EmailConfigurationError -Root $unsupportedOperatorRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Unsupported operator*executePowerShell*") `
        -Name "Unsupported operators are rejected without execution"

    $invalidRegexDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $invalidRegexDocument.rules[0].conditions.all[0].operator = "regex"
    $invalidRegexDocument.rules[0].conditions.all[0].value = "(["
    $invalidRegexRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $invalidRegexDocument)
    $errorText = Get-EmailConfigurationError -Root $invalidRegexRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Invalid regular expression*") `
        -Name "Invalid regular expressions are rejected"

    $invalidOutcomeDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $invalidOutcomeDocument.rules[0].outcome = "ALERT"
    $invalidOutcomeRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $invalidOutcomeDocument)
    $errorText = Get-EmailConfigurationError -Root $invalidOutcomeRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Unsupported outcome*ALERT*") `
        -Name "Invalid outcomes are rejected"

    $invalidClassificationGroupDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $invalidClassificationGroupDocument.rules[1].classificationGroup =
        "untrusted-script"
    $invalidClassificationGroupRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $invalidClassificationGroupDocument)
    $errorText = Get-EmailConfigurationError -Root $invalidClassificationGroupRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Classification group must be*") `
        -Name "Unsupported classification precedence groups are rejected"

    $detectionOutcomeDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $detectionOutcomeDocument.rules[0].outcome = "FAILURE"
    $detectionOutcomeRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $detectionOutcomeDocument)
    $errorText = Get-EmailConfigurationError -Root $detectionOutcomeRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Detection-only rules must use outcome 'UNKNOWN'*") `
        -Name "Detection-only rules cannot silently classify a message"

    $unknownPropertyDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validSourcesDocument)
    $unknownPropertyDocument.sources[0] |
        Add-Member -MemberType NoteProperty -Name "runPowerShell" -Value "Write-Host unsafe"
    $unknownPropertyRoot = New-EmailConfigurationTestRoot `
        -SourcesJson (ConvertTo-EmailConfigurationJson $unknownPropertyDocument) `
        -RulesJson $validRulesJson
    $errorText = Get-EmailConfigurationError -Root $unknownPropertyRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Unknown property 'runPowerShell'*") `
        -Name "Unknown properties are rejected rather than interpreted"

    $unknownRulePropertyDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validRulesDocument)
    $unknownRulePropertyDocument |
        Add-Member -MemberType NoteProperty -Name "script" -Value "Write-Host unsafe"
    $unknownRulePropertyRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson (ConvertTo-EmailConfigurationJson $unknownRulePropertyDocument)
    $errorText = Get-EmailConfigurationError -Root $unknownRulePropertyRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Unknown property 'script'*") `
        -Name "Unknown rule-document properties are rejected"

    $invalidTypeDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validSourcesDocument)
    $invalidTypeDocument.sources[0].enabled = "true"
    $invalidTypeRoot = New-EmailConfigurationTestRoot `
        -SourcesJson (ConvertTo-EmailConfigurationJson $invalidTypeDocument) `
        -RulesJson $validRulesJson
    $errorText = Get-EmailConfigurationError -Root $invalidTypeRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Expected a JSON boolean*") `
        -Name "Invalid field types are rejected"

    $malformedFolderDocument = ConvertFrom-Json `
        -InputObject (ConvertTo-EmailConfigurationJson $validSourcesDocument)
    $malformedFolderDocument.sources[0].outlook.folders = @("Inbox")
    $malformedFolderRoot = New-EmailConfigurationTestRoot `
        -SourcesJson (ConvertTo-EmailConfigurationJson $malformedFolderDocument) `
        -RulesJson $validRulesJson
    $errorText = Get-EmailConfigurationError -Root $malformedFolderRoot
    Assert-EmailConfigurationTest `
        -Condition ($errorText -like "*Expected a JSON array*") `
        -Name "Malformed folder structure is rejected without Outlook discovery"

    $validReloadRoot = New-EmailConfigurationTestRoot `
        -SourcesJson $validSourcesJson `
        -RulesJson $validRulesJson
    $priorSnapshot = Import-EmailMonitorConfiguration `
        -ProjectRoot $validReloadRoot
    $badReloadRules = ConvertFrom-Json -InputObject $validRulesJson
    $badReloadRules.rules[0].outcome = "INVALID"
    [System.IO.File]::WriteAllText(
        (Join-Path $validReloadRoot "config\email-rules.json"),
        (ConvertTo-EmailConfigurationJson $badReloadRules),
        [System.Text.Encoding]::UTF8
    )
    $errorText = Get-EmailConfigurationError -Root $validReloadRoot
    $currentSnapshot = Get-CurrentEmailMonitorConfiguration
    Assert-EmailConfigurationTest `
        -Condition (
            $null -ne $errorText -and
            [object]::ReferenceEquals($priorSnapshot, $currentSnapshot) -and
            $currentSnapshot.Rules[0].outcome -eq "UNKNOWN"
        ) `
        -Name "Invalid rule-file reload does not replace the last valid snapshot"

    $badReloadSources = ConvertFrom-Json -InputObject $validSourcesJson
    $badReloadSources.sources[0].enabled = "invalid"
    [System.IO.File]::WriteAllText(
        (Join-Path $validReloadRoot "config\email-sources.json"),
        (ConvertTo-EmailConfigurationJson $badReloadSources),
        [System.Text.Encoding]::UTF8
    )
    $errorText = Get-EmailConfigurationError -Root $validReloadRoot
    Assert-EmailConfigurationTest `
        -Condition (
            $null -ne $errorText -and
            [object]::ReferenceEquals(
                $priorSnapshot,
                (Get-CurrentEmailMonitorConfiguration)
            )
        ) `
        -Name "Invalid source-file reload also preserves the complete prior snapshot"

    $goodReloadRules = ConvertFrom-Json -InputObject $validRulesJson
    $goodReloadRules.rules[0].reason = "Valid replacement snapshot."
    [System.IO.File]::WriteAllText(
        (Join-Path $validReloadRoot "config\email-sources.json"),
        $validSourcesJson,
        [System.Text.Encoding]::UTF8
    )
    [System.IO.File]::WriteAllText(
        (Join-Path $validReloadRoot "config\email-rules.json"),
        (ConvertTo-EmailConfigurationJson $goodReloadRules),
        [System.Text.Encoding]::UTF8
    )
    $reloaded = Import-EmailMonitorConfiguration -ProjectRoot $validReloadRoot
    Assert-EmailConfigurationTest `
        -Condition (
            -not [object]::ReferenceEquals($priorSnapshot, $reloaded) -and
            $reloaded.Rules[0].reason -eq "Valid replacement snapshot."
        ) `
        -Name "A fully valid replacement atomically becomes the active snapshot"

    Write-Host ""
    Write-Host "Email configuration tests passed: $script:passed"
}
finally {
    foreach ($tempRoot in $script:tempRoots) {
        if (Test-Path -LiteralPath $tempRoot -PathType Container) {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force -ErrorAction Stop
        }
    }
}
