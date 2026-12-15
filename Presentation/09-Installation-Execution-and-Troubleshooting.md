# Installation, Execution, and Troubleshooting

## 1. Prerequisites

- Windows with Windows PowerShell (the repository targets Windows PowerShell
  5.1 conventions).
- Installed Classic Outlook with the intended profile configured.
- An interactive signed-in session. Outlook-dependent commands should use
  `-STA`.
- Project configuration reviewed and approved for the intended mailbox.
- For dashboard actions, a local browser and permission to bind a loopback
  HTTP listener.
- Tests use synthetic data; no Outlook connection is required to run the
  offline tests.

Microsoft Graph, an external database, a new package manager dependency, and
an installed Task Scheduler job are not prerequisites because they are not
implemented in the current POC.

## 2. Project layout (operationally important)

| Directory | Purpose |
|---|---|
| `config/` | JSON source, rule, evaluator, optional AI, template, and tracking settings. |
| `src/` | PowerShell modules for orchestration, Outlook, rules, persistence, reporting, and optional analysis. |
| `scripts/` | User-facing entry points and isolated validation helpers. |
| `tests/` | Offline PowerShell tests and synthetic fixtures. |
| `state/` | Processed IDs, locks/heartbeat, scan/review state, and notification history. |
| `logs/` | JSONL monitoring and operational logs. |
| `reports/` | Dashboards, incident snapshots, failure register, and generated reports. |

Do not delete or reset local state to “fix” a dashboard. A dashboard is built
from persisted records and will be incomplete if its backing files are
removed.

## 3. One-time or continuous monitoring

From the project root, a normal one-time scan is:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\src\main.ps1"
```

Continuous monitoring uses the same script:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\src\main.ps1" -Continuous -PollIntervalSeconds 60 -Limit 10
```

`-Limit` sets batch size, not the total number of emails for a snapshot.
Continuous mode attempts reconnection after recoverable failures. Stop with
Ctrl+C and allow its `finally` block to update shutdown state/release the
lock. Do not use `-ApplyFlagging`; the integrated entry point rejects it.

The README also shows a `-Limit 1000` synthetic test-mailbox example. Use it
only in an approved test profile; it does not impose a total scan cap.

## 4. General Failure Dashboard

Launch from the project root:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\openGeneralFailureDashboard.ps1"
```

The server runs a recent Inbox scan before opening the page and remains active
for the **Refresh / Scan Inbox** and **Mark as Reviewed** actions. It binds to
loopback. Stop the local server with Ctrl+C. A second dashboard session may
conflict with its review/scan service or the monitor lock; follow the
displayed error rather than deleting lock/state files.

The browser can show persisted older data after a scan error, but scan status,
error, and last successful scan time distinguish it from a new successful
scan.

## 5. Other dashboard/report commands

Open the Windows Forms local operational dashboard:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\openDashboard.ps1"
```

Open the separate MuleSoft rolling failure dashboard:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\openMuleSoftFailureDashboard.ps1"
```

Generate daily local reports without Outlook, from project root:

```powershell
. .\src\reporting\reporting.ps1
Export-DailyMonitoringReports -ProjectRoot (Get-Location).Path -ReportDate (Get-Date)
```

## 6. Safe single-email processing and re-evaluation

Persistent single-email processing requires a fingerprint obtained through
the project's preview/validation process. The script processes exactly the
matching Inbox target:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\processSingleEmailPersistently.ps1" -TargetIdentifierSha256 "<64-hex-fingerprint>"
```

To re-evaluate an already processed email, provide the same fingerprint,
`-Reevaluate`, and an explicit reason:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\processSingleEmailPersistently.ps1" -TargetIdentifierSha256 "<64-hex-fingerprint>" -Reevaluate -ReevaluationReason "Recheck after an approved rules update"
```

The workflow checks an exact target fingerprint before body access; it does
not reclassify all old UNKNOWN records during an ordinary scan. It writes an
audit record and does not rewrite processed-email state.

`discoverMuleSoftEmails.ps1` is metadata-only. It is not a classification
command. `validateMuleSoftInbox.ps1` is a separate isolated workflow with a
TEST-only guard. Inspect the scripts' parameter blocks before selecting any
additional switches; do not infer a live command from the dashboard.

## 7. Run tests

Focused General HTML test:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testGeneralFailureHtmlReport.ps1"
```

The complete suite is the PowerShell loop documented in
[the QA chapter](./08-Testing-Strategy-and-QA.md#4-test-execution-command).
The test architecture uses synthetic data and temporary directories. Do not
launch the real monitor or Outlook as a substitute for offline regression
testing.

Task Scheduler support is a preview only:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\previewScheduledTask.ps1" -PollIntervalSeconds 60 -Limit 10
```

This prints a proposal; it does not register a scheduled task. Do not execute
the displayed registration example without separate authorization and design
review.

## 8. Where to look when something fails

| Symptom | Safe next check |
|---|---|
| Outlook cannot connect | Verify Classic Outlook is installed, open, and has the approved profile. Check the console's generic connection error. Do not change mailbox contents. |
| Dashboard startup reports scan failure | Read the visible scan error and last successful scan time. Confirm PowerShell is `-STA`; do not infer that persisted old data was refreshed. |
| Body-read failure | The main cycle records a processing error and leaves the item retryable if processed-state registration was not reached. Check the safe exception type/stage; do not print the body. |
| Item skipped as unconfigured | Review V2 source allowlists and enabled rules locally. Do not paste sender addresses into shared docs/screenshots. |
| Duplicate skipped | Confirm canonical identifier selection and existing processed state. Do not delete the state file to force a retry. |
| General dashboard omits an old failure | Verify its persisted failure record and ReceivedTime; records outside the rolling seven-day interval are intentionally not active rows. |
| Error fields show `Not captured` | Confirm the message contains an explicitly labelled supported field and that a recent failure record was persisted; extraction does not infer values. |
| MuleSoft dashboard is stale | Check the scan status/output and `[TEST]` subject requirement. The General and MuleSoft scanners are separate. |
| Review click fails | Keep the local server running; supply a name; verify the page came from the loopback origin. Do not hand-edit JSON state. |
| Lock file is present | Check whether a monitor process is active. The runtime checks owner PID/mutex; do not remove an active lock. |
| Invalid state/config JSON | Back up and inspect with the project maintainer. The code intentionally fails instead of silently resetting state. |

## 9. Log and report inspection

Logs are JSONL and may be inspected locally by date. They intentionally omit
email body content and redact sender addresses, but can include classification,
timestamps, matched rule conditions, and safe error details. Failure-register
and incident data are also local operational records. Restrict access and do
not share raw files or screenshots without review.

The dashboard reads persisted files. If its scan status is `Failed`, use the
last successful timestamp as the freshness indicator. Do not treat successful
HTML generation as proof that an Inbox scan succeeded.

## 10. Known operational limits

- No approved unattended deployment or 24x7 guarantee.
- Outlook COM requires an interactive desktop profile and may be interrupted
  by sleep, sign-out, Outlook restart, profile changes, or mailbox changes.
- Local files do not provide central backup, access governance, or retention.
- The Inbox collection is not transactional.
- Dashboard `Refresh / Scan Inbox` is a real scan action; use only with an
  approved mailbox and account.
- Documentation examples are not permission to run a live scan.
