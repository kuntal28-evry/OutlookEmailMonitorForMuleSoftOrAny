param(
    [ValidateRange(1, 2147483647)]
    [int]$PollIntervalSeconds = 60,

    [ValidateRange(1, 2147483647)]
    [int]$Limit = 10,

    [string]$ProjectRoot = (
        Split-Path -Parent $PSScriptRoot
    )
)

$resolvedRoot = [System.IO.Path]::GetFullPath($ProjectRoot)
$powershellExecutable = (Get-Process -Id $PID).Path
$mainScript = Join-Path $resolvedRoot "src\main.ps1"

if (-not (Test-Path -LiteralPath $mainScript -PathType Leaf)) {
    throw "The existing main entry point was not found."
}

$preview = [PSCustomObject]@{
    TaskName = "OutlookEmailMonitor-Continuous"
    UserContext = "Interactive logged-on user"
    StartIn = $resolvedRoot
    Execute = $powershellExecutable
    Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$mainScript`" -Continuous -PollIntervalSeconds $PollIntervalSeconds -Limit $Limit"
    Trigger = "AtLogon (or a consciously chosen equivalent)"
    RestartCount = 3
    RestartIntervalMinutes = 1
    ExecutionTimeLimit = "Unlimited"
    MultipleInstances = "Ignore or stop duplicate via application lock"
    PasswordRequired = $false
    RegistrationAction = "Preview only; no task was registered"
}

$preview |
    Format-List

Write-Host "TASK_SCHEDULER_PREVIEW_ONLY" -ForegroundColor Cyan

Write-Host "`nSuggested manual registration command (not executed):" `
    -ForegroundColor Yellow
Write-Host "Register-ScheduledTask -TaskName '$($preview.TaskName)' -Action (New-ScheduledTaskAction -Execute '$($preview.Execute)' -Argument '-NoProfile -ExecutionPolicy Bypass -File ""$mainScript"" -Continuous -PollIntervalSeconds $PollIntervalSeconds -Limit $Limit' -WorkingDirectory '$($preview.StartIn)') -Trigger (New-ScheduledTaskTrigger -AtLogon) -Settings (New-ScheduledTaskSettingsSet -RestartCount $($preview.RestartCount) -RestartInterval (New-TimeSpan -Minutes $($preview.RestartIntervalMinutes)) -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew) -User `$env:USERNAME"
