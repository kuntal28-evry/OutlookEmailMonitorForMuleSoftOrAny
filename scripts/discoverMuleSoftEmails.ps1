[CmdletBinding()]
param(
    [ValidateRange(1, 10000)]
    [int]$MaxItems = 500
)

$ErrorActionPreference = "Stop"
$script:MuleSoftDiscoveryProjectRoot = [System.IO.Path]::GetFullPath(
    (Split-Path -Parent $PSScriptRoot)
)

. (Join-Path $script:MuleSoftDiscoveryProjectRoot "scripts\validateMuleSoftInbox.ps1")


function Get-MuleSoftRecentCandidatePreview {

    param(
        [Parameter(Mandatory = $true)]
        $Inbox,

        [ValidateRange(1, 10000)]
        [int]$MaxItems = 500,

        $Configuration
    )

    if ($null -eq $Configuration) {
        $Configuration = Get-MuleSoftEmailConfiguration
    }

    try {
        $items = $Inbox.Items
        $items.Sort("[ReceivedTime]", $true)
        $totalItems = [int]$items.Count
    }
    catch {
        throw [System.IO.IOException]::new(
            "Unable to prepare a newest-first Inbox metadata snapshot."
        )
    }

    $scanCount = [Math]::Min($totalItems, $MaxItems)
    $candidates = [System.Collections.Generic.List[object]]::new()
    $readErrors = 0
    $storeId = ""
    try {
        $storeId = [string]$Inbox.StoreID
    }
    catch {
        $storeId = ""
    }
    if ([string]::IsNullOrWhiteSpace($storeId)) {
        try {
            $storeId = [string]$Inbox.Store.StoreID
        }
        catch {
            $storeId = ""
        }
    }

    for ($index = 1; $index -le $scanCount; $index++) {
        try {
            $item = $items.Item($index)
            if ($item.Class -ne 43) {
                continue
            }

            $subject = [string]$item.Subject
            $section = Find-MuleSoftEmailType `
                -Subject $subject `
                -Configuration $Configuration
            if ($null -eq $section) {
                continue
            }

            $identity = Get-MuleSoftItemIdentity `
                -Item $item `
                -StoreID $storeId
            $subjectMetadata = Get-MuleSoftSubjectMetadata `
                -Subject $subject `
                -Configuration $Configuration
            $receivedTime = $null
            $senderName = $null
            $senderEmailAddress = $null
            try {
                $receivedTime = $item.ReceivedTime
            }
            catch {
                $receivedTime = $null
            }
            try {
                $senderName = [string]$item.SenderName
            }
            catch {
                $senderName = $null
            }
            try {
                $senderEmailAddress = [string]$item.SenderEmailAddress
            }
            catch {
                $senderEmailAddress = $null
            }

            $receivedTimeText = if ($receivedTime -is [datetime]) {
                $receivedTime.ToString("yyyy-MM-dd HH:mm:ss.fff")
            }
            elseif ($receivedTime -is [datetimeoffset]) {
                $receivedTime.ToString("yyyy-MM-dd HH:mm:ss.fff zzz")
            }
            else {
                "Unavailable"
            }
            $candidates.Add([PSCustomObject]@{
                Subject = $subject
                ReceivedTime = $receivedTimeText
                SenderName = $senderName
                SenderEmailAddress = $senderEmailAddress
                ApplicationName = $subjectMetadata.ApplicationName
                ErrorCode = $subjectMetadata.ErrorCode
                CorrelationId = $subjectMetadata.CorrelationId
                IdentifierType = $identity.IdentifierType
                TargetIdentifierSha256 = $identity.Fingerprint
            })
        }
        catch {
            $readErrors++
            Write-Warning "Could not read Inbox metadata at item index $index."
        }
    }

    return [PSCustomObject]@{
        TotalInboxItems = $totalItems
        ItemsScanned = $scanCount
        CandidateCount = $candidates.Count
        ReadErrors = $readErrors
        Candidates = $candidates.ToArray()
    }
}


if ($MyInvocation.InvocationName -ne ".") {
    if (
        [System.Threading.Thread]::CurrentThread.ApartmentState -ne
        [System.Threading.ApartmentState]::STA
    ) {
        throw [System.InvalidOperationException]::new(
            "Run MuleSoft Inbox discovery from Windows PowerShell with -STA."
        )
    }

    $exclusivity = $null
    try {
        $exclusivity = Enter-MuleSoftValidationExclusivity `
            -ProjectRoot $script:MuleSoftDiscoveryProjectRoot
        $productionBefore = Get-MuleSoftProductionSnapshot `
            -ProjectRoot $script:MuleSoftDiscoveryProjectRoot
        $configuration = Get-MuleSoftEmailConfiguration

        Write-Host "`nConnecting to Outlook..." -ForegroundColor Cyan
        $connection = Connect-Outlook
        $scan = Get-MuleSoftRecentCandidatePreview `
            -Inbox $connection.Inbox `
            -MaxItems $MaxItems `
            -Configuration $configuration

        $productionAfter = Get-MuleSoftProductionSnapshot `
            -ProjectRoot $script:MuleSoftDiscoveryProjectRoot
        if (-not (Compare-MuleSoftProductionSnapshots `
                    -Before $productionBefore `
                    -After $productionAfter)) {
            throw [System.IO.IOException]::new(
                "Production state, logs, or reports changed during metadata-only discovery."
            )
        }

        Write-Host "`n========== MULESOFT METADATA DISCOVERY ==========" `
            -ForegroundColor Cyan
        Write-Host "Inbox items available : $($scan.TotalInboxItems)"
        Write-Host "Newest items scanned  : $($scan.ItemsScanned)"
        Write-Host "Candidate count       : $($scan.CandidateCount)"
        Write-Host "Metadata read errors  : $($scan.ReadErrors)"

        if ($scan.CandidateCount -gt 0) {
            $scan.Candidates |
                Sort-Object ReceivedTime -Descending |
                Format-List `
                    Subject,
                    ReceivedTime,
                    SenderName,
                    SenderEmailAddress,
                    ApplicationName,
                    ErrorCode,
                    CorrelationId,
                    IdentifierType,
                    TargetIdentifierSha256 `
                    -Force
        }
        else {
            Write-Host "No matching MuleSoft candidates were found."
        }
        Write-Host "`nMetadata-only discovery completed; no email body was read."
        Write-Host "Production state, logs, and reports are unchanged."
    }
    finally {
        if ($null -ne $exclusivity) {
            if ($exclusivity.Acquired) {
                $exclusivity.Mutex.ReleaseMutex()
            }
            $exclusivity.Mutex.Dispose()
        }
    }
}
