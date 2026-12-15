$script:EmailMonitorConfigurationLoaderProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)
if ($null -eq $script:EmailMonitorActiveConfiguration) {
    $script:EmailMonitorActiveConfiguration = $null
}

$script:EmailMonitorConfigurationAllowedOutcomes = @(
    "FAILURE",
    "PASS",
    "SUCCESS",
    "UNKNOWN"
)
$script:EmailMonitorConfigurationAllowedOperators = @(
    "equals",
    "notEquals",
    "contains",
    "containsIgnoringNegation",
    "notContains",
    "startsWith",
    "endsWith",
    "regex",
    "in",
    "exists",
    "notExists",
    "greaterThan",
    "greaterThanOrEqual",
    "lessThan",
    "lessThanOrEqual",
    "equalsField"
)
$script:EmailMonitorConfigurationRegexTimeout =
    [System.TimeSpan]::FromMilliseconds(250)


function Stop-EmailMonitorConfigurationValidation {

    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath,

        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $formattedMessage = "{0} at {1}: {2}" -f @(
        $FileName,
        $JsonPath,
        $Message
    )
    throw [System.IO.InvalidDataException]::new($formattedMessage)
}


function Assert-EmailMonitorObjectShape {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath,

        [Parameter(Mandatory = $true)]
        [string[]]$RequiredProperties,

        [Parameter(Mandatory = $true)]
        [string[]]$AllowedProperties
    )

    if ($null -eq $Value -or $Value -isnot [System.Management.Automation.PSCustomObject]) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a JSON object."
    }

    $actualProperties = @(
        $Value.PSObject.Properties | ForEach-Object { $_.Name }
    )
    foreach ($actualProperty in $actualProperties) {
        if ($AllowedProperties -cnotcontains $actualProperty) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -Message "Unknown property '$actualProperty'."
        }
    }

    foreach ($requiredProperty in $RequiredProperties) {
        if ($actualProperties -cnotcontains $requiredProperty) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -Message "Missing required property '$requiredProperty'."
        }
    }
}


function Assert-EmailMonitorString {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath,

        [switch]$AllowEmpty
    )

    if ($Value -isnot [string]) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a string."
    }
    if (-not $AllowEmpty -and [string]::IsNullOrWhiteSpace($Value)) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Value must not be empty."
    }
}


function Assert-EmailMonitorBoolean {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    if ($Value -isnot [bool]) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a JSON boolean."
    }
}


function Assert-EmailMonitorArray {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath,

        [switch]$AllowEmpty
    )

    if ($Value -isnot [array]) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a JSON array."
    }
    if (-not $AllowEmpty -and $Value.Count -eq 0) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Array must contain at least one item."
    }
}


function Assert-EmailMonitorIdentifier {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    Assert-EmailMonitorString `
        -Value $Value `
        -FileName $FileName `
        -JsonPath $JsonPath
    if ($Value -notmatch "^[A-Za-z][A-Za-z0-9-]{0,63}$") {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Identifier must start with a letter and contain only letters, digits, or hyphens (maximum 64 characters)."
    }
}


function Assert-EmailMonitorUniqueIdentifier {

    param(
        [System.Collections.Generic.HashSet[string]]$Identifiers,

        [Parameter(Mandatory = $true)]
        [string]$Identifier,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    if (-not $Identifiers.Add($Identifier)) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Duplicate identifier '$Identifier'."
    }
}


function Test-EmailMonitorEmailAddress {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Address
    )

    if ($Address -notmatch "^[^@\s]+@[^@\s]+\.[^@\s]+$") {
        return $false
    }

    try {
        $parsed = [System.Net.Mail.MailAddress]::new($Address)
        return [string]::Equals(
            $parsed.Address,
            $Address,
            [System.StringComparison]::OrdinalIgnoreCase
        )
    }
    catch {
        return $false
    }
}


function Read-EmailMonitorConfigurationFile {

    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    $relativePath = Join-Path "config" $FileName
    $path = Join-Path $ProjectRoot $relativePath
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $relativePath `
            -JsonPath "$" `
            -Message "Configuration file is missing."
    }

    try {
        $json = [System.IO.File]::ReadAllText(
            $path,
            [System.Text.Encoding]::UTF8
        )
    }
    catch {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $relativePath `
            -JsonPath "$" `
            -Message "Configuration file could not be read."
    }

    try {
        $document = ConvertFrom-Json -InputObject $json -ErrorAction Stop
    }
    catch {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $relativePath `
            -JsonPath "$" `
            -Message ("Invalid JSON: {0}" -f $_.Exception.Message)
    }

    return [PSCustomObject]@{
        FileName = $relativePath
        Document = $document
    }
}


function Assert-EmailMonitorSchemaVersion {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    if (
        ($Value -isnot [int]) -and
        ($Value -isnot [long])
    ) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath "$.schemaVersion" `
            -Message "Expected integer schema version 1."
    }
    if ([long]$Value -ne 1) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath "$.schemaVersion" `
            -Message "Unsupported schema version '$Value'; supported version is 1."
    }
}


function Assert-EmailMonitorMailbox {

    param(
        $Mailbox,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    if (
        $null -eq $Mailbox -or
        $Mailbox -isnot [System.Management.Automation.PSCustomObject]
    ) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a mailbox object."
    }
    if ($null -eq $Mailbox.PSObject.Properties["type"]) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Missing required property 'type'."
    }

    Assert-EmailMonitorString `
        -Value $Mailbox.type `
        -FileName $FileName `
        -JsonPath "$JsonPath.type"
    switch -CaseSensitive ([string]$Mailbox.type) {
        "default" {
            Assert-EmailMonitorObjectShape `
                -Value $Mailbox `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("type") `
                -AllowedProperties @("type")
        }
        "smtpAddress" {
            Assert-EmailMonitorObjectShape `
                -Value $Mailbox `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("type", "address") `
                -AllowedProperties @("type", "address")
            Assert-EmailMonitorString `
                -Value $Mailbox.address `
                -FileName $FileName `
                -JsonPath "$JsonPath.address"
            if (-not (Test-EmailMonitorEmailAddress -Address $Mailbox.address)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$JsonPath.address" `
                    -Message "Expected a valid SMTP address."
            }
        }
        default {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$JsonPath.type" `
                -Message "Unsupported mailbox type '$($Mailbox.type)'."
        }
    }
}


function Assert-EmailMonitorSources {

    param(
        $Document,

        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    Assert-EmailMonitorObjectShape `
        -Value $Document `
        -FileName $FileName `
        -JsonPath "$" `
        -RequiredProperties @("schemaVersion", "sources") `
        -AllowedProperties @("schemaVersion", "sources")
    Assert-EmailMonitorSchemaVersion `
        -Value $Document.schemaVersion `
        -FileName $FileName
    Assert-EmailMonitorArray `
        -Value $Document.sources `
        -FileName $FileName `
        -JsonPath "$.sources"

    $sourceIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    for ($sourceIndex = 0; $sourceIndex -lt $Document.sources.Count; $sourceIndex++) {
        $source = $Document.sources[$sourceIndex]
        $sourcePath = "$.sources[$sourceIndex]"
        Assert-EmailMonitorObjectShape `
            -Value $source `
            -FileName $FileName `
            -JsonPath $sourcePath `
            -RequiredProperties @(
                "id", "name", "application", "enabled", "outlook", "senderMatch"
            ) `
            -AllowedProperties @(
                "id", "name", "application", "enabled", "outlook", "senderMatch"
            )
        Assert-EmailMonitorIdentifier `
            -Value $source.id `
            -FileName $FileName `
            -JsonPath "$sourcePath.id"
        Assert-EmailMonitorUniqueIdentifier `
            -Identifiers $sourceIds `
            -Identifier $source.id `
            -FileName $FileName `
            -JsonPath "$sourcePath.id"
        Assert-EmailMonitorString `
            -Value $source.name `
            -FileName $FileName `
            -JsonPath "$sourcePath.name"
        Assert-EmailMonitorString `
            -Value $source.application `
            -FileName $FileName `
            -JsonPath "$sourcePath.application"
        Assert-EmailMonitorBoolean `
            -Value $source.enabled `
            -FileName $FileName `
            -JsonPath "$sourcePath.enabled"

        Assert-EmailMonitorObjectShape `
            -Value $source.outlook `
            -FileName $FileName `
            -JsonPath "$sourcePath.outlook" `
            -RequiredProperties @("mailbox", "folders") `
            -AllowedProperties @("mailbox", "folders")
        Assert-EmailMonitorMailbox `
            -Mailbox $source.outlook.mailbox `
            -FileName $FileName `
            -JsonPath "$sourcePath.outlook.mailbox"
        Assert-EmailMonitorArray `
            -Value $source.outlook.folders `
            -FileName $FileName `
            -JsonPath "$sourcePath.outlook.folders"

        $folderPaths = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        for (
            $folderIndex = 0;
            $folderIndex -lt $source.outlook.folders.Count;
            $folderIndex++
        ) {
            $folder = $source.outlook.folders[$folderIndex]
            $folderPath = "$sourcePath.outlook.folders[$folderIndex]"
            Assert-EmailMonitorArray `
                -Value $folder `
                -FileName $FileName `
                -JsonPath $folderPath
            $segments = [System.Collections.Generic.List[string]]::new()
            for ($segmentIndex = 0; $segmentIndex -lt $folder.Count; $segmentIndex++) {
                $segment = $folder[$segmentIndex]
                Assert-EmailMonitorString `
                    -Value $segment `
                    -FileName $FileName `
                    -JsonPath "$folderPath[$segmentIndex]"
                if (
                    $segment -match "[\\/]" -or
                    $segment -eq "." -or
                    $segment -eq ".."
                ) {
                    Stop-EmailMonitorConfigurationValidation `
                        -FileName $FileName `
                        -JsonPath "$folderPath[$segmentIndex]" `
                        -Message "Folder entries must be individual folder names, not path strings."
                }
                $segments.Add($segment)
            }
            if (-not $folderPaths.Add(($segments -join [char]0x1F))) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath $folderPath `
                    -Message "Duplicate folder path."
            }
        }

        Assert-EmailMonitorObjectShape `
            -Value $source.senderMatch `
            -FileName $FileName `
            -JsonPath "$sourcePath.senderMatch" `
            -RequiredProperties @("mode", "addresses") `
            -AllowedProperties @("mode", "addresses")
        Assert-EmailMonitorArray `
            -Value $source.senderMatch.addresses `
            -FileName $FileName `
            -JsonPath "$sourcePath.senderMatch.addresses" `
            -AllowEmpty

        $senderMode = [string]$source.senderMatch.mode
        if (@("allowlist", "any") -cnotcontains $senderMode) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$sourcePath.senderMatch.mode" `
                -Message "Sender mode must be 'allowlist' or 'any'."
        }
        if ($senderMode -eq "any" -and $source.senderMatch.addresses.Count -gt 0) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$sourcePath.senderMatch.addresses" `
                -Message "Addresses must be empty when sender mode is 'any'."
        }
        if ($senderMode -eq "allowlist" -and $source.senderMatch.addresses.Count -eq 0) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$sourcePath.senderMatch.addresses" `
                -Message "At least one address is required for sender mode 'allowlist'."
        }

        $senderAddresses = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        for (
            $senderIndex = 0;
            $senderIndex -lt $source.senderMatch.addresses.Count;
            $senderIndex++
        ) {
            $sender = $source.senderMatch.addresses[$senderIndex]
            $senderPath = "$sourcePath.senderMatch.addresses[$senderIndex]"
            Assert-EmailMonitorObjectShape `
                -Value $sender `
                -FileName $FileName `
                -JsonPath $senderPath `
                -RequiredProperties @("email", "enabled") `
                -AllowedProperties @("email", "enabled")
            Assert-EmailMonitorString `
                -Value $sender.email `
                -FileName $FileName `
                -JsonPath "$senderPath.email"
            if (-not (Test-EmailMonitorEmailAddress -Address $sender.email)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$senderPath.email" `
                    -Message "Expected a valid sender email address."
            }
            if (-not $senderAddresses.Add([string]$sender.email)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$senderPath.email" `
                    -Message "Duplicate sender address."
            }
            Assert-EmailMonitorBoolean `
                -Value $sender.enabled `
                -FileName $FileName `
                -JsonPath "$senderPath.enabled"
        }
    }

    return $sourceIds
}


function Assert-EmailMonitorFieldReference {

    param(
        $Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    Assert-EmailMonitorString `
        -Value $Value `
        -FileName $FileName `
        -JsonPath $JsonPath
    if (
        @(
            "subject",
            "sender.address",
            "source.id",
            "emailType",
            "body.text",
            "email.content"
        ) `
            -ccontains [string]$Value
    ) {
        return
    }
    if ($Value -match "^body\.fields\.[A-Za-z][A-Za-z0-9_]*$") {
        return
    }

    Stop-EmailMonitorConfigurationValidation `
        -FileName $FileName `
        -JsonPath $JsonPath `
        -Message "Unsupported condition field '$Value'."
}


function Assert-EmailMonitorRegex {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Pattern,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    if ($Pattern.Length -gt 2048) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Regular expression exceeds the 2048-character limit."
    }
    try {
        $null = [regex]::new(
            $Pattern,
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase `
                -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant,
            $script:EmailMonitorConfigurationRegexTimeout
        )
    }
    catch {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Invalid regular expression."
    }
}


function Assert-EmailMonitorNumericText {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Value,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath
    )

    [decimal]$parsedValue = 0
    if (-not [decimal]::TryParse(
            $Value,
            [System.Globalization.NumberStyles]::Number,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [ref]$parsedValue
        )) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Numeric comparison value must be a decimal number."
    }
}


function Assert-EmailMonitorCondition {

    param(
        $Condition,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [string]$JsonPath,

        [int]$Depth = 1,

        [Parameter(Mandatory = $true)]
        [ref]$LeafCount
    )

    if ($Depth -gt 8) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Condition nesting cannot exceed eight levels."
    }
    if (
        $null -eq $Condition -or
        $Condition -isnot [System.Management.Automation.PSCustomObject]
    ) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "Expected a condition object."
    }

    $propertyNames = @($Condition.PSObject.Properties | ForEach-Object { $_.Name })
    if (
        $propertyNames.Count -eq 1 -and
        @("all", "any") -ccontains $propertyNames[0]
    ) {
        $groupName = $propertyNames[0]
        $groupConditions = $Condition.$groupName
        Assert-EmailMonitorArray `
            -Value $groupConditions `
            -FileName $FileName `
            -JsonPath "$JsonPath.$groupName"
        for ($index = 0; $index -lt $groupConditions.Count; $index++) {
            Assert-EmailMonitorCondition `
                -Condition $groupConditions[$index] `
                -FileName $FileName `
                -JsonPath "$JsonPath.$groupName[$index]" `
                -Depth ($Depth + 1) `
                -LeafCount $LeafCount
        }
        return
    }

    if (
        $propertyNames -contains "all" -or
        $propertyNames -contains "any"
    ) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "A condition group must contain exactly one of 'all' or 'any'."
    }

    if (
        $null -eq $Condition.PSObject.Properties["field"] -or
        $null -eq $Condition.PSObject.Properties["operator"]
    ) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "A condition leaf requires 'field' and 'operator'."
    }
    Assert-EmailMonitorString `
        -Value $Condition.field `
        -FileName $FileName `
        -JsonPath "$JsonPath.field"
    Assert-EmailMonitorFieldReference `
        -Value $Condition.field `
        -FileName $FileName `
        -JsonPath "$JsonPath.field"
    Assert-EmailMonitorString `
        -Value $Condition.operator `
        -FileName $FileName `
        -JsonPath "$JsonPath.operator"
    $operator = [string]$Condition.operator
    if ($script:EmailMonitorConfigurationAllowedOperators -cnotcontains $operator) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath "$JsonPath.operator" `
            -Message "Unsupported operator '$operator'."
    }

    switch -CaseSensitive ($operator) {
        { $_ -in @("exists", "notExists") } {
            Assert-EmailMonitorObjectShape `
                -Value $Condition `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("field", "operator") `
                -AllowedProperties @("field", "operator")
        }
        "in" {
            Assert-EmailMonitorObjectShape `
                -Value $Condition `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("field", "operator", "values") `
                -AllowedProperties @("field", "operator", "values")
            Assert-EmailMonitorArray `
                -Value $Condition.values `
                -FileName $FileName `
                -JsonPath "$JsonPath.values"
            foreach ($value in $Condition.values) {
                Assert-EmailMonitorString `
                    -Value $value `
                    -FileName $FileName `
                    -JsonPath "$JsonPath.values"
            }
        }
        "equalsField" {
            Assert-EmailMonitorObjectShape `
                -Value $Condition `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("field", "operator", "otherField") `
                -AllowedProperties @("field", "operator", "otherField")
            Assert-EmailMonitorFieldReference `
                -Value $Condition.otherField `
                -FileName $FileName `
                -JsonPath "$JsonPath.otherField"
        }
        default {
            Assert-EmailMonitorObjectShape `
                -Value $Condition `
                -FileName $FileName `
                -JsonPath $JsonPath `
                -RequiredProperties @("field", "operator", "value") `
                -AllowedProperties @("field", "operator", "value")
            Assert-EmailMonitorString `
                -Value $Condition.value `
                -FileName $FileName `
                -JsonPath "$JsonPath.value"
            if ($operator -eq "regex") {
                Assert-EmailMonitorRegex `
                    -Pattern $Condition.value `
                    -FileName $FileName `
                    -JsonPath "$JsonPath.value"
            }
            if (
                $operator -in @(
                    "greaterThan",
                    "greaterThanOrEqual",
                    "lessThan",
                    "lessThanOrEqual"
                )
            ) {
                Assert-EmailMonitorNumericText `
                    -Value $Condition.value `
                    -FileName $FileName `
                    -JsonPath "$JsonPath.value"
            }
        }
    }

    $LeafCount.Value++
    if ($LeafCount.Value -gt 128) {
        Stop-EmailMonitorConfigurationValidation `
            -FileName $FileName `
            -JsonPath $JsonPath `
            -Message "A rule cannot contain more than 128 condition leaves."
    }
}


function Assert-EmailMonitorRules {

    param(
        $Document,

        [Parameter(Mandatory = $true)]
        [string]$FileName,

        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.HashSet[string]]$SourceIds
    )

    Assert-EmailMonitorObjectShape `
        -Value $Document `
        -FileName $FileName `
        -JsonPath "$" `
        -RequiredProperties @("schemaVersion", "fieldSets", "emailTypes", "rules") `
        -AllowedProperties @("schemaVersion", "fieldSets", "emailTypes", "rules")
    Assert-EmailMonitorSchemaVersion `
        -Value $Document.schemaVersion `
        -FileName $FileName
    Assert-EmailMonitorArray `
        -Value $Document.fieldSets `
        -FileName $FileName `
        -JsonPath "$.fieldSets" `
        -AllowEmpty
    Assert-EmailMonitorArray `
        -Value $Document.emailTypes `
        -FileName $FileName `
        -JsonPath "$.emailTypes" `
        -AllowEmpty
    Assert-EmailMonitorArray `
        -Value $Document.rules `
        -FileName $FileName `
        -JsonPath "$.rules"

    $fieldSetIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    for ($setIndex = 0; $setIndex -lt $Document.fieldSets.Count; $setIndex++) {
        $fieldSet = $Document.fieldSets[$setIndex]
        $setPath = "$.fieldSets[$setIndex]"
        Assert-EmailMonitorObjectShape `
            -Value $fieldSet `
            -FileName $FileName `
            -JsonPath $setPath `
            -RequiredProperties @("id", "fields") `
            -AllowedProperties @("id", "fields")
        Assert-EmailMonitorIdentifier `
            -Value $fieldSet.id `
            -FileName $FileName `
            -JsonPath "$setPath.id"
        Assert-EmailMonitorUniqueIdentifier `
            -Identifiers $fieldSetIds `
            -Identifier $fieldSet.id `
            -FileName $FileName `
            -JsonPath "$setPath.id"
        Assert-EmailMonitorArray `
            -Value $fieldSet.fields `
            -FileName $FileName `
            -JsonPath "$setPath.fields"

        $fieldNames = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        $labels = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        for ($fieldIndex = 0; $fieldIndex -lt $fieldSet.fields.Count; $fieldIndex++) {
            $field = $fieldSet.fields[$fieldIndex]
            $fieldPath = "$setPath.fields[$fieldIndex]"
            Assert-EmailMonitorObjectShape `
                -Value $field `
                -FileName $FileName `
                -JsonPath $fieldPath `
                -RequiredProperties @("name", "labels", "valueType", "optional") `
                -AllowedProperties @("name", "labels", "valueType", "optional")
            Assert-EmailMonitorIdentifier `
                -Value $field.name `
                -FileName $FileName `
                -JsonPath "$fieldPath.name"
            if (-not $fieldNames.Add([string]$field.name)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$fieldPath.name" `
                    -Message "Duplicate field name within field set."
            }
            Assert-EmailMonitorArray `
                -Value $field.labels `
                -FileName $FileName `
                -JsonPath "$fieldPath.labels"
            foreach ($label in $field.labels) {
                Assert-EmailMonitorString `
                    -Value $label `
                    -FileName $FileName `
                    -JsonPath "$fieldPath.labels"
                if (-not $labels.Add([string]$label)) {
                    Stop-EmailMonitorConfigurationValidation `
                        -FileName $FileName `
                        -JsonPath "$fieldPath.labels" `
                        -Message "Duplicate label within field set."
                }
            }
            if (@("text", "integer") -cnotcontains [string]$field.valueType) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$fieldPath.valueType" `
                    -Message "Field valueType must be 'text' or 'integer'."
            }
            Assert-EmailMonitorBoolean `
                -Value $field.optional `
                -FileName $FileName `
                -JsonPath "$fieldPath.optional"
        }
    }

    $emailTypeIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    for ($typeIndex = 0; $typeIndex -lt $Document.emailTypes.Count; $typeIndex++) {
        $emailType = $Document.emailTypes[$typeIndex]
        $typePath = "$.emailTypes[$typeIndex]"
        Assert-EmailMonitorObjectShape `
            -Value $emailType `
            -FileName $FileName `
            -JsonPath $typePath `
            -RequiredProperties @(
                "id", "value", "sourceIds", "fieldSetId",
                "subjectPatterns", "subjectApplicationPatterns"
            ) `
            -AllowedProperties @(
                "id", "value", "sourceIds", "fieldSetId",
                "subjectPatterns", "subjectApplicationPatterns"
            )
        Assert-EmailMonitorIdentifier `
            -Value $emailType.id `
            -FileName $FileName `
            -JsonPath "$typePath.id"
        Assert-EmailMonitorUniqueIdentifier `
            -Identifiers $emailTypeIds `
            -Identifier $emailType.id `
            -FileName $FileName `
            -JsonPath "$typePath.id"
        Assert-EmailMonitorString `
            -Value $emailType.value `
            -FileName $FileName `
            -JsonPath "$typePath.value"
        Assert-EmailMonitorString `
            -Value $emailType.fieldSetId `
            -FileName $FileName `
            -JsonPath "$typePath.fieldSetId"
        if (-not $fieldSetIds.Contains([string]$emailType.fieldSetId)) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$typePath.fieldSetId" `
                -Message "Unknown field set reference '$($emailType.fieldSetId)'."
        }

        Assert-EmailMonitorArray `
            -Value $emailType.sourceIds `
            -FileName $FileName `
            -JsonPath "$typePath.sourceIds"
        $seenTypeSources = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        foreach ($sourceId in $emailType.sourceIds) {
            Assert-EmailMonitorIdentifier `
                -Value $sourceId `
                -FileName $FileName `
                -JsonPath "$typePath.sourceIds"
            if (-not $SourceIds.Contains([string]$sourceId)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$typePath.sourceIds" `
                    -Message "Unknown source reference '$sourceId'."
            }
            if (-not $seenTypeSources.Add([string]$sourceId)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$typePath.sourceIds" `
                    -Message "Duplicate source reference '$sourceId'."
            }
        }

        Assert-EmailMonitorArray `
            -Value $emailType.subjectPatterns `
            -FileName $FileName `
            -JsonPath "$typePath.subjectPatterns"
        for (
            $patternIndex = 0;
            $patternIndex -lt $emailType.subjectPatterns.Count;
            $patternIndex++
        ) {
            $subjectPattern = $emailType.subjectPatterns[$patternIndex]
            $patternPath = "$typePath.subjectPatterns[$patternIndex]"
            Assert-EmailMonitorObjectShape `
                -Value $subjectPattern `
                -FileName $FileName `
                -JsonPath $patternPath `
                -RequiredProperties @("operator", "value") `
                -AllowedProperties @("operator", "value")
            if (
                @("equals", "contains", "startsWith", "regex") `
                    -cnotcontains [string]$subjectPattern.operator
            ) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$patternPath.operator" `
                    -Message "Unsupported subject operator."
            }
            Assert-EmailMonitorString `
                -Value $subjectPattern.value `
                -FileName $FileName `
                -JsonPath "$patternPath.value"
            if ($subjectPattern.operator -eq "regex") {
                Assert-EmailMonitorRegex `
                    -Pattern $subjectPattern.value `
                    -FileName $FileName `
                    -JsonPath "$patternPath.value"
            }
        }

        Assert-EmailMonitorArray `
            -Value $emailType.subjectApplicationPatterns `
            -FileName $FileName `
            -JsonPath "$typePath.subjectApplicationPatterns" `
            -AllowEmpty
        for (
            $patternIndex = 0;
            $patternIndex -lt $emailType.subjectApplicationPatterns.Count;
            $patternIndex++
        ) {
            Assert-EmailMonitorString `
                -Value $emailType.subjectApplicationPatterns[$patternIndex] `
                -FileName $FileName `
                -JsonPath "$typePath.subjectApplicationPatterns[$patternIndex]"
            Assert-EmailMonitorRegex `
                -Pattern $emailType.subjectApplicationPatterns[$patternIndex] `
                -FileName $FileName `
                -JsonPath "$typePath.subjectApplicationPatterns[$patternIndex]"
        }
    }

    $ruleIds = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )
    for ($ruleIndex = 0; $ruleIndex -lt $Document.rules.Count; $ruleIndex++) {
        $rule = $Document.rules[$ruleIndex]
        $rulePath = "$.rules[$ruleIndex]"
        Assert-EmailMonitorObjectShape `
            -Value $rule `
            -FileName $FileName `
            -JsonPath $rulePath `
            -RequiredProperties @(
                "id", "name", "type", "enabled", "priority",
                "sourceIds", "conditions", "outcome", "reason"
            ) `
            -AllowedProperties @(
                "id", "name", "type", "enabled", "priority",
                "sourceIds", "conditions", "outcome", "reason",
                "classificationGroup"
            )
        Assert-EmailMonitorIdentifier `
            -Value $rule.id `
            -FileName $FileName `
            -JsonPath "$rulePath.id"
        Assert-EmailMonitorUniqueIdentifier `
            -Identifiers $ruleIds `
            -Identifier $rule.id `
            -FileName $FileName `
            -JsonPath "$rulePath.id"
        Assert-EmailMonitorString `
            -Value $rule.name `
            -FileName $FileName `
            -JsonPath "$rulePath.name"
        Assert-EmailMonitorString `
            -Value $rule.type `
            -FileName $FileName `
            -JsonPath "$rulePath.type"
        if (@("detection", "classification") -cnotcontains [string]$rule.type) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.type" `
                -Message "Rule type must be 'detection' or 'classification'."
        }
        $classificationGroupProperty =
            $rule.PSObject.Properties["classificationGroup"]
        if ($rule.type -eq "classification") {
            if ($null -eq $classificationGroupProperty) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$rulePath.classificationGroup" `
                    -Message "Classification rules require a classificationGroup."
            }
            Assert-EmailMonitorString `
                -Value $rule.classificationGroup `
                -FileName $FileName `
                -JsonPath "$rulePath.classificationGroup"
            if (
                @("ordinary", "recovery", "final") `
                    -cnotcontains [string]$rule.classificationGroup
            ) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$rulePath.classificationGroup" `
                    -Message "Classification group must be 'ordinary', 'recovery', or 'final'."
            }
        }
        elseif ($null -ne $classificationGroupProperty) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.classificationGroup" `
                -Message "Detection-only rules cannot define a classificationGroup."
        }
        Assert-EmailMonitorBoolean `
            -Value $rule.enabled `
            -FileName $FileName `
            -JsonPath "$rulePath.enabled"
        if (
            ($rule.priority -isnot [int]) -and
            ($rule.priority -isnot [long])
        ) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.priority" `
                -Message "Priority must be an integer."
        }
        if ([long]$rule.priority -lt -100000 -or [long]$rule.priority -gt 100000) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.priority" `
                -Message "Priority must be between -100000 and 100000."
        }

        Assert-EmailMonitorArray `
            -Value $rule.sourceIds `
            -FileName $FileName `
            -JsonPath "$rulePath.sourceIds"
        $seenRuleSources = [System.Collections.Generic.HashSet[string]]::new(
            [System.StringComparer]::OrdinalIgnoreCase
        )
        foreach ($sourceId in $rule.sourceIds) {
            Assert-EmailMonitorIdentifier `
                -Value $sourceId `
                -FileName $FileName `
                -JsonPath "$rulePath.sourceIds"
            if (-not $SourceIds.Contains([string]$sourceId)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$rulePath.sourceIds" `
                    -Message "Unknown source reference '$sourceId'."
            }
            if (-not $seenRuleSources.Add([string]$sourceId)) {
                Stop-EmailMonitorConfigurationValidation `
                    -FileName $FileName `
                    -JsonPath "$rulePath.sourceIds" `
                    -Message "Duplicate source reference '$sourceId'."
            }
        }

        Assert-EmailMonitorString `
            -Value $rule.outcome `
            -FileName $FileName `
            -JsonPath "$rulePath.outcome"
        if ($script:EmailMonitorConfigurationAllowedOutcomes -cnotcontains $rule.outcome) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.outcome" `
                -Message "Unsupported outcome '$($rule.outcome)'."
        }
        if ($rule.type -eq "detection" -and $rule.outcome -ne "UNKNOWN") {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.outcome" `
                -Message "Detection-only rules must use outcome 'UNKNOWN'."
        }
        if (
            $rule.type -eq "classification" -and
            $rule.classificationGroup -eq "recovery" -and
            $rule.outcome -ne "UNKNOWN"
        ) {
            Stop-EmailMonitorConfigurationValidation `
                -FileName $FileName `
                -JsonPath "$rulePath.outcome" `
                -Message "Recovery classification rules must use outcome 'UNKNOWN'."
        }
        Assert-EmailMonitorString `
            -Value $rule.reason `
            -FileName $FileName `
            -JsonPath "$rulePath.reason"

        [int]$leafCount = 0
        Assert-EmailMonitorCondition `
            -Condition $rule.conditions `
            -FileName $FileName `
            -JsonPath "$rulePath.conditions" `
            -LeafCount ([ref]$leafCount)
    }
}


function Import-EmailMonitorConfiguration {

    [CmdletBinding()]
    param(
        [string]$ProjectRoot = $script:EmailMonitorConfigurationLoaderProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        throw [System.ArgumentException]::new(
            "A project root is required to load email monitor configuration."
        )
    }
    try {
        $resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
    }
    catch {
        throw [System.ArgumentException]::new(
            "The email monitor project root is invalid."
        )
    }
    if (-not (Test-Path -LiteralPath $resolvedRoot -PathType Container)) {
        throw [System.IO.DirectoryNotFoundException]::new(
            "Email monitor project root does not exist."
        )
    }

    $sourceDocument = Read-EmailMonitorConfigurationFile `
        -ProjectRoot $resolvedRoot `
        -FileName "email-sources.json"
    $ruleDocument = Read-EmailMonitorConfigurationFile `
        -ProjectRoot $resolvedRoot `
        -FileName "email-rules.json"
    $sourceIds = Assert-EmailMonitorSources `
        -Document $sourceDocument.Document `
        -FileName $sourceDocument.FileName
    Assert-EmailMonitorRules `
        -Document $ruleDocument.Document `
        -FileName $ruleDocument.FileName `
        -SourceIds $sourceIds

    $candidate = [PSCustomObject]@{
        SchemaVersion = 1
        ProjectRoot = $resolvedRoot
        LoadedAt = [datetimeoffset]::UtcNow.ToString("o")
        Sources = $sourceDocument.Document.sources
        FieldSets = $ruleDocument.Document.fieldSets
        EmailTypes = $ruleDocument.Document.emailTypes
        Rules = $ruleDocument.Document.rules
    }

    $script:EmailMonitorActiveConfiguration = $candidate
    return $candidate
}


function Get-CurrentEmailMonitorConfiguration {

    if ($null -eq $script:EmailMonitorActiveConfiguration) {
        throw [System.InvalidOperationException]::new(
            "No valid email monitor configuration has been loaded in this session."
        )
    }
    return $script:EmailMonitorActiveConfiguration
}
