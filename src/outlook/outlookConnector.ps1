
function Connect-Outlook {

    Write-Host "Connecting to Outlook..."

    try {
        # Connect to the installed Classic Outlook application
        $outlook = New-Object -ComObject Outlook.Application

        # Access Outlook's messaging system
        $namespace = $outlook.GetNamespace("MAPI")

        # Access the default Inbox (6 represents Inbox)
        $inbox = $namespace.GetDefaultFolder(6)

        # Return the connection details
        $connection = [PSCustomObject]@{
            Outlook   = $outlook
            Namespace = $namespace
            Inbox     = $inbox
        }

        Write-Host "Outlook connected successfully!" -ForegroundColor Green
        return $connection
    }
    catch {
        Write-Host "Outlook connection failed!" -ForegroundColor Red
        throw [System.IO.IOException]::new(
            "Unable to connect to Classic Outlook."
        )
    }
}
