
$script:DeduplicationProjectRoot = Split-Path -Parent (
    Split-Path -Parent $PSScriptRoot
)

function Resolve-DeduplicationProjectRoot {

    param(
        [string]$ProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = $script:DeduplicationProjectRoot
    }

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        throw "Unable to determine the OutlookEmailMonitor project root."
    }

    return [System.IO.Path]::GetFullPath($ProjectRoot)
}


function Get-ProcessedEmailStatePath {

    param(
        [string]$ProjectRoot
    )

    $resolvedProjectRoot = Resolve-DeduplicationProjectRoot `
        -ProjectRoot $ProjectRoot

    return Join-Path $resolvedProjectRoot "state\processedEmails.json"
}


function Get-ProcessedEmailState {

    param(
        [string]$ProjectRoot
    )

    $statePath = Get-ProcessedEmailStatePath -ProjectRoot $ProjectRoot

    try {
        $stateFileExists = Test-Path `
            -LiteralPath $statePath `
            -PathType Leaf `
            -ErrorAction Stop
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to access the processed email state file."
        )
    }

    if (-not $stateFileExists) {
        throw [System.IO.FileNotFoundException]::new(
            "Processed email state file is missing."
        )
    }

    try {
        $state = Get-Content -LiteralPath $statePath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        throw [System.IO.InvalidDataException]::new(
            "Processed email state is unreadable or contains invalid JSON; it was not changed."
        )
    }

    if ($null -eq $state) {
        throw [System.IO.InvalidDataException]::new(
            "Processed email state is empty or invalid; it was not changed."
        )
    }

    $legacyProperty = $state.PSObject.Properties["processedEntryIds"]
    $identifierProperty = $state.PSObject.Properties["processedIdentifiers"]

    if ($null -eq $legacyProperty -and $null -eq $identifierProperty) {
        throw [System.IO.InvalidDataException]::new(
            "Processed email state has no supported identifier arrays; it was not changed."
        )
    }

    $legacyEntryIds = @()
    if ($null -ne $legacyProperty) {
        if ($legacyProperty.Value -isnot [array]) {
            throw [System.IO.InvalidDataException]::new(
                "Processed email state processedEntryIds must be an array; it was not changed."
            )
        }
        $legacyEntryIds = @($state.processedEntryIds)
    }

    $processedIdentifiers = @()
    if ($null -ne $identifierProperty) {
        if ($identifierProperty.Value -isnot [array]) {
            throw [System.IO.InvalidDataException]::new(
                "Processed email state processedIdentifiers must be an array; it was not changed."
            )
        }
        $processedIdentifiers = @($state.processedIdentifiers)
    }

    return [PSCustomObject]@{
        processedEntryIds   = $legacyEntryIds
        processedIdentifiers = $processedIdentifiers
    }
}


function Get-EmailProcessingIdentifier {

    param(
        [Parameter(Mandatory = $true)]
        $Email
    )

    $internetMessageId = [string]$Email.InternetMessageId
    if (-not [string]::IsNullOrWhiteSpace($internetMessageId)) {
        return "InternetMessageId:$($internetMessageId.Trim())"
    }

    $storeId = [string]$Email.StoreID
    $entryId = [string]$Email.EntryID

    if (
        -not [string]::IsNullOrWhiteSpace($storeId) -and
        -not [string]::IsNullOrWhiteSpace($entryId)
    ) {
        return "StoreID:$($storeId.Trim())|EntryID:$($entryId.Trim())"
    }

    throw "Email has no reliable identifier; it cannot be checked or registered."
}


function Get-EmailIdentifierFingerprint {

    param(
        [Parameter(Mandatory = $true)]
        [string]$Identifier
    )

    if ([string]::IsNullOrWhiteSpace($Identifier)) {
        throw [System.ArgumentException]::new(
            "A reliable email identifier is required to create a fingerprint."
        )
    }

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($Identifier)
        return ([System.BitConverter]::ToString(
            $sha256.ComputeHash($bytes)
        )).Replace("-", "")
    }
    finally {
        $sha256.Dispose()
    }
}


function Test-ProcessedIdentifierExists {

    param(
        [array]$Identifiers,
        [string]$Identifier
    )

    foreach ($storedIdentifier in $Identifiers) {
        if ([string]::Equals(
                [string]$storedIdentifier,
                $Identifier,
                [System.StringComparison]::Ordinal
            )) {
            return $true
        }
    }

    return $false
}


function Test-IsEmailProcessed {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [string]$ProjectRoot
    )

    $identifier = Get-EmailProcessingIdentifier -Email $Email
    $state = Get-ProcessedEmailState -ProjectRoot $ProjectRoot

    return Test-ProcessedIdentifierExists `
        -Identifiers @($state.processedIdentifiers) `
        -Identifier $identifier
}


function Add-ProcessedEmail {

    param(
        [Parameter(Mandatory = $true)]
        $Email,

        [string]$ProjectRoot
    )

    $identifier = Get-EmailProcessingIdentifier -Email $Email
    $statePath = Get-ProcessedEmailStatePath -ProjectRoot $ProjectRoot

    $state = Get-ProcessedEmailState -ProjectRoot $ProjectRoot

    if (Test-ProcessedIdentifierExists `
            -Identifiers @($state.processedIdentifiers) `
            -Identifier $identifier) {
        return $false
    }

    $updatedIdentifiers = @()
    foreach ($storedIdentifier in @($state.processedIdentifiers)) {
        if (
            -not [string]::IsNullOrWhiteSpace([string]$storedIdentifier) -and
            -not (Test-ProcessedIdentifierExists `
                -Identifiers $updatedIdentifiers `
                -Identifier ([string]$storedIdentifier))
        ) {
            $updatedIdentifiers += [string]$storedIdentifier
        }
    }
    $updatedIdentifiers += $identifier

    $legacyEntryIds = @()
    foreach ($entryId in @($state.processedEntryIds)) {
        if (
            -not [string]::IsNullOrWhiteSpace([string]$entryId) -and
            -not (Test-ProcessedIdentifierExists `
                -Identifiers $legacyEntryIds `
                -Identifier ([string]$entryId))
        ) {
            $legacyEntryIds += [string]$entryId
        }
    }

    $updatedState = [PSCustomObject]@{
        processedEntryIds    = $legacyEntryIds
        processedIdentifiers = $updatedIdentifiers
    }

    $temporaryPath = "$statePath.tmp"

    $updatedState |
        ConvertTo-Json -Depth 5 |
        Set-Content -Path $temporaryPath -Encoding UTF8

    Move-Item -Path $temporaryPath -Destination $statePath -Force

    return $true
}
