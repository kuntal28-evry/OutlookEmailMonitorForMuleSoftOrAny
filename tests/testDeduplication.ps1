Write-Host "`nStarting Deduplication Tests..." -ForegroundColor Cyan

$projectRoot = Split-Path -Parent $PSScriptRoot
$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) (
    "OutlookEmailMonitor-Deduplication-" + [guid]::NewGuid().ToString()
)
$moduleDirectory = Join-Path $testRoot "src\engine"
$stateDirectory = Join-Path $testRoot "state"
$stateFile = Join-Path $stateDirectory "processedEmails.json"

try {
    New-Item -ItemType Directory -Path $moduleDirectory -Force |
        Out-Null
    New-Item -ItemType Directory -Path $stateDirectory -Force |
        Out-Null

    Copy-Item `
        -Path (Join-Path $projectRoot "src\engine\deduplication.ps1") `
        -Destination (Join-Path $moduleDirectory "deduplication.ps1")

    [PSCustomObject]@{
        processedEntryIds = @("LEGACY-ENTRY-001", "LEGACY-ENTRY-002")
    } |
        ConvertTo-Json -Depth 5 |
        Set-Content -Path $stateFile -Encoding UTF8

    . (Join-Path $moduleDirectory "deduplication.ps1")

    Push-Location ([System.IO.Path]::GetTempPath())
    try {
        $state = Get-ProcessedEmailState

        if (
            $state.processedEntryIds.Count -ne 2 -or
            $state.processedEntryIds -notcontains "LEGACY-ENTRY-001" -or
            $state.processedEntryIds -notcontains "LEGACY-ENTRY-002"
        ) {
            throw "The legacy processedEntryIds state was not loaded."
        }

        $stateWithEmptyRoot = Get-ProcessedEmailState -ProjectRoot ""
        if ($stateWithEmptyRoot.processedEntryIds.Count -ne 2) {
            throw "An empty project root did not fall back to the module location."
        }

        $emailWithMessageId = [PSCustomObject]@{
            InternetMessageId = "<same-message@example.test>"
            StoreID = "store-one"
            EntryID = "entry-one"
        }

        if (Test-IsEmailProcessed -Email $emailWithMessageId) {
            throw "An unregistered InternetMessageId was incorrectly detected."
        }

        if (-not (Add-ProcessedEmail -Email $emailWithMessageId)) {
            throw "The first InternetMessageId registration failed."
        }

        $sameMessageIdDifferentEntry = [PSCustomObject]@{
            InternetMessageId = "<same-message@example.test>"
            StoreID = "another-store"
            EntryID = "another-entry"
        }

        if (-not (Test-IsEmailProcessed -Email $sameMessageIdDifferentEntry)) {
            throw "The same InternetMessageId was not detected as a duplicate."
        }

        if (Add-ProcessedEmail -Email $sameMessageIdDifferentEntry) {
            throw "A repeated InternetMessageId was registered twice."
        }

        $differentMessageId = [PSCustomObject]@{
            InternetMessageId = "<different-message@example.test>"
            StoreID = "store-one"
            EntryID = "entry-one"
        }

        if (Test-IsEmailProcessed -Email $differentMessageId) {
            throw "Different InternetMessageIds were treated as duplicates."
        }

        if (-not (Add-ProcessedEmail -Email $differentMessageId)) {
            throw "A different InternetMessageId was not registered."
        }

        $fallbackEmail = [PSCustomObject]@{
            InternetMessageId = ""
            StoreID = "store-fallback"
            EntryID = "entry-fallback"
        }

        if (-not (Add-ProcessedEmail -Email $fallbackEmail)) {
            throw "The StoreID and EntryID fallback was not registered."
        }

        $sameFallback = [PSCustomObject]@{
            InternetMessageId = $null
            StoreID = "store-fallback"
            EntryID = "entry-fallback"
        }

        if (-not (Test-IsEmailProcessed -Email $sameFallback)) {
            throw "The StoreID and EntryID fallback did not detect a duplicate."
        }

        $differentStore = [PSCustomObject]@{
            InternetMessageId = ""
            StoreID = "another-store"
            EntryID = "entry-fallback"
        }

        if (Test-IsEmailProcessed -Email $differentStore) {
            throw "An EntryID from another store was treated as a duplicate."
        }

        $missingIdentifiers = [PSCustomObject]@{
            InternetMessageId = ""
            StoreID = ""
            EntryID = ""
        }
        $missingIdentifierCheckFailed = $false
        try {
            Test-IsEmailProcessed -Email $missingIdentifiers | Out-Null
        }
        catch {
            $missingIdentifierCheckFailed = $true
        }
        if (-not $missingIdentifierCheckFailed) {
            throw "Duplicate checking did not fail safely without identifiers."
        }

        $missingIdentifierRegistrationFailed = $false
        try {
            Add-ProcessedEmail -Email $missingIdentifiers | Out-Null
        }
        catch {
            $missingIdentifierRegistrationFailed = $true
        }
        if (-not $missingIdentifierRegistrationFailed) {
            throw "An email without reliable identifiers was registered."
        }

        $updatedState = Get-Content -Path $stateFile -Raw | ConvertFrom-Json
        if (
            $updatedState.processedEntryIds.Count -ne 2 -or
            $updatedState.processedEntryIds -notcontains "LEGACY-ENTRY-001" -or
            $updatedState.processedEntryIds -notcontains "LEGACY-ENTRY-002"
        ) {
            throw "Legacy processed email identifiers were not preserved."
        }

        if ($updatedState.processedIdentifiers.Count -ne 3) {
            throw "Expected unique InternetMessageId and fallback identifiers."
        }

        Write-Host "[PASS] Reliable identifiers, fallback, compatibility, and duplicates" `
            -ForegroundColor Green
    }
    finally {
        Pop-Location
    }
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        Remove-Item -LiteralPath $testRoot -Recurse -Force
    }
}
