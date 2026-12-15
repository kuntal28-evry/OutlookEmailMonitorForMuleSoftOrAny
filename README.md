# Outlook Email Monitoring Automation

A Windows PowerShell proof of concept (POC) for monitoring the Classic Outlook
Inbox, applying deterministic sender-specific rules, preventing repeat
processing, and producing local operational records. Optional AI analysis is
local-only and disabled by default.

This is not a guaranteed unattended service and is not production-ready.

## Business problem and solution

Manually reviewing incoming operational email can delay awareness of failures
and make it difficult to tell whether a message has already been handled.
This POC demonstrates a bounded Windows-based workflow that reads configured
sender emails from Classic Outlook, applies deterministic rules, classifies
results, prevents repeat processing, and records local operational information
for review. It is an evaluation aid, not an incident-response or remediation
service.

## Architecture

| Area | Responsibility |
| --- | --- |
| `src/outlook/outlookConnector.ps1` | Connects to Classic Outlook through COM and opens the default Inbox. |
| `src/email/emailReader.ps1` | Reads normal Inbox batches and provides a metadata-first, date-bounded MuleSoft candidate scan that reads bodies only for matching candidates. |
| `src/email/muleSoftEmailEvaluator.ps1` | Evaluates supplied MuleSoft emails using the existing configured classification contract. |
| `src/engine/ruleEngine.ps1` | Loads sender/rule configuration and selects enabled rules. |
| `src/engine/classifier.ps1` | Deterministically classifies each email as `SUCCESS`, `FAILURE`, or `UNKNOWN`. |
| `src/engine/deduplication.ps1` | Checks and records reliable identifiers and creates stable SHA-256 email fingerprints. |
| `src/actions/notification.ps1` | Prepares local failure-alert content and tracks generation status; it does not send email. |
| `src/actions/flagEmail.ps1` | Supports existing preview behavior; the integrated `src/main.ps1` entry point rejects `-ApplyFlagging` for the read-only workflow. |
| `src/logging/logger.ps1` | Writes structured monitoring records with separate received/processed timestamps and no email bodies or sender addresses. |
| `src/ai/` | Optional Ollama-only interpretation, failure-analysis, and recurring-pattern advisories. |
| `src/reporting/incidentReporting.ps1` | Exports local incident JSON/CSV snapshots and a privacy-safe general failure HTML dashboard from persisted records. |
| `src/reporting/muleSoftEvaluationReporting.ps1` | Writes timestamped HTML/CSV reports and append-only JSONL history for actual isolated MuleSoft evaluations. |
| `src/reporting/muleSoftFailureDashboard.ps1` | Builds the rolling 7-day MuleSoft failure HTML dashboard and persists separate review metadata. |
| `src/reporting/failureEmailTracking.ps1` | Persists deduplicated failure-email metadata and provides bounded local search/export. |
| `src/reporting/reporting.ps1` | Builds daily reports from local logs and state without opening Outlook. |
| `src/reporting/dashboard.ps1` | Reads local files for the Windows Forms dashboard; filtered CSV export creates a separate output file. |
| `src/runtime/execution.ps1` | Provides the single-instance lock, heartbeat, and operational log. |
| `src/main.ps1` | Loads modules and runs one cycle or continuous monitoring. |
| `scripts/openMuleSoftFailureDashboard.ps1` | Serves the generated failure dashboard and persists review actions through a loopback-only local listener. |
| `scripts/discoverMuleSoftEmails.ps1` | Discovers configured MuleSoft candidates from metadata and outputs a fingerprint; it does not read candidate bodies. |
| `scripts/validateMuleSoftInbox.ps1` | Validates one fingerprint-selected MuleSoft message by reading only that selected message body. |

`src/email/emailParser.ps1` is currently empty and is not part of the active
processing path; the reader supplies email fields directly to the rule engine
and classifier.

### Isolated dynamic checkpoint engine (Phase 1)

`src/engine/checkpointEngine.ps1` is an isolated evaluator for configurable
service checkpoints. It is not loaded by `src/main.ps1`, does not connect to
Outlook, and does not change current monitoring behavior. Its configuration
is in `config/checkpoints.json`; each entry specifies a unique ID, title,
enabled state, expected status, accepted pass/fail/partial-pass values, and
accepted status codes. Add or edit checkpoint definitions in JSON without
changing PowerShell source. The canonical `expectedStatus` must also appear in
that checkpoint's `acceptedPassValues`.

Dot-source the engine and pass synthetic or otherwise approved result objects
to `Invoke-CheckpointEvaluation`:

```powershell
. ".\src\engine\checkpointEngine.ps1"
$results = @(
    [PSCustomObject]@{
        CheckpointId = "API-GATEWAY"
        Status = "HEALTHY"
        StatusCode = 200
    }
)
$evaluation = Invoke-CheckpointEvaluation -CheckpointResults $results
$evaluation.OverallResult
$evaluation.Results | Format-Table CheckpointId, Title, ActualStatus, ActualStatusCode, Result, Reason -AutoSize
```

Only explicitly accepted status values determine PASS, FAIL, or PARTIAL PASS.
An HTTP status code alone never implies success: missing/unexpected codes,
missing or unrecognized statuses, absent results, disabled checkpoints, and
unknown checkpoint IDs are reported as UNKNOWN. Duplicate IDs in configuration
are rejected. Overall precedence is FAIL, then UNKNOWN, then PARTIAL PASS, then
PASS; disabled checkpoints are reported but excluded from the overall result.
Run `tests\testCheckpointEngine.ps1` for synthetic-only validation.

### Isolated MuleSoft email evaluator

`src/email/muleSoftEmailEvaluator.ps1` evaluates an email-like object without
Outlook COM or integration with `main.ps1`. Its configurable subject patterns,
field labels, accepted alert error codes, and count validation patterns are
stored in `config/muleSoftEmailEvaluation.json`. The evaluator returns email
type, application, correlation ID, classification, reason, extracted fields,
incomplete-field markers, and an evaluation timestamp. It normalizes plain
text line endings, HTML line breaks/tables, HTML entities, common whitespace,
and bounded label markup before matching configured field labels. It never
returns or logs the email body. A configured subject pattern can supply the
application identifier when the body omits it. Configured trailing-parenthesis
patterns support both alert and success subjects (for example,
`(anb-ncino-del)`). Field labels tolerate spacing variations, and an Error Code
value on the immediately following non-field line is supported. The evaluator
does not infer an error code from the subject.

The evaluator returns `PASS`, `FAILURE`, or `UNKNOWN`:

- **Application alerts:** Error Code `400` or `500` is `FAILURE`. A missing,
  malformed, or otherwise unconfigured code is `UNKNOWN`; an alert is never
  classified as `PASS`. Missing optional details do not override a valid
  configured failure code.
- **Success notifications:** The total, successful, and failed record counts
  must all be non-negative integers. Missing, negative, decimal, non-numeric,
  or out-of-range values produce `UNKNOWN`. Inconsistent totals produce
  `FAILURE` (`Total` must equal `Successful + Failed`); any failed records
  produce `FAILURE`. `PASS` requires consistent counts, zero failed records,
  and every record successful. Counts `0/0/0` produce `UNKNOWN` because they
  do not confirm that an execution occurred.

The four test fixtures in `tests\fixtures\muleSoftEmails.json` are synthetic
examples using the field labels specified for this evaluator; placeholder
values such as `[Flow Name]` remain visible in extracted fields and are marked
incomplete. They are test fixtures and do not contain live mailbox content.

Run the isolated tests with:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftEmailEvaluator.ps1"
```

### Read-only MuleSoft Inbox discovery and single-email evaluation

`scripts\discoverMuleSoftEmails.ps1` scans only the newest 500 Inbox items by
default (adjustable with `-MaxItems`). It checks metadata and configured
subject patterns only; it never reads any candidate body. The output includes
candidate count, subject, received time, sender, identifier type, and the
SHA-256 fingerprint needed for a separate evaluation. Application, error
code, and correlation ID are shown only when safely present in the subject.
Raw Outlook identifiers are not displayed.

`scripts\validateMuleSoftInbox.ps1` accepts only a target fingerprint. It scans
reliable identifiers independently of subject, requires exactly one match,
rechecks identity and MuleSoft format, and requires the selected subject to
start with `[TEST]` immediately before reading its body. `[PROD]`, untagged,
and other environment subjects are rejected before body access. Metadata-only
discovery remains unchanged and may display candidates from any environment;
the operator must choose a verified `[TEST]` fingerprint. Its
body-to-evaluator handoff is tested with synthetic Outlook-like HTML and
plain-text bodies. Invalid, missing, ambiguous, or non-TEST selections fail
before any body is read. It is not a batch evaluator.
Both operations run under the existing monitor mutex and abort if the monitor
lock exists. Evaluation output is written only to a short-lived directory
under the current user's temporary directory, read back for display, and
removed on exit. Neither operation modifies monitoring state, logs,
notification history, dashboard data, or Outlook messages. Discovery does not
classify email bodies; its summary is metadata candidate/read-error counts,
not PASS/FAILURE counts. Use Windows PowerShell STA:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\discoverMuleSoftEmails.ps1"
$targetFingerprint = Read-Host "Paste the SHA-256 fingerprint for the verified [TEST] email"
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\validateMuleSoftInbox.ps1" -TargetIdentifierSha256 $targetFingerprint
```

Run synthetic safety tests without Outlook:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftInboxValidation.ps1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftEvaluationReporting.ps1"
```

After the isolated validator returns an evaluation and confirms that the
existing production-file snapshot remained unchanged, it writes reporting
outputs only under `reports/mulesoft-evaluations/`:

- `MuleSoft_Evaluation_Report_yyyy-MM-dd_HHmmss.html` is the timestamped
  manager-readable HTML report. The filename timestamp is UTC; a numeric suffix
  is added if another report already uses that timestamp.
- `MuleSoft_Evaluation_Report_yyyy-MM-dd_HHmmss.csv` is the matching CSV
  export, with one row per newly recorded evaluation.
- `MuleSoft_Evaluation_History.jsonl` is a separate append-only history. An
  exact repeated evaluation (same target fingerprint and `EvaluatedAt`) is
  skipped rather than appended twice.

The report contains only the evaluation result and sanitized extracted fields;
it does not contain the complete email body. `ProductionFilesUnchanged`
describes the existing state, logs, and reports snapshot during isolated
evaluation, before these dedicated report outputs are created. Report
generation errors are surfaced and do not change the classification. History
records are appended logically by staging the complete updated JSONL in the
same directory and atomically replacing the prior file only after staging
succeeds. Existing history is validated first; malformed, incomplete,
duplicate, or invalid-UTF-8 records fail closed without replacing it.

`ReceivedTime` is preserved as supplied by Outlook. If Outlook supplies no
offset, the report does not assign one. `EvaluatedAt` retains the evaluator's
UTC offset and marks evaluation-start time, captured immediately before field
extraction and classification; no completion timestamp is currently emitted.
`ReportGeneratedAt` and the filename timestamp are UTC. No timestamp is
silently converted or relabeled.

Open the newest existing HTML report with PowerShell:

```powershell
$reportDirectory = ".\reports\mulesoft-evaluations"
$htmlReport = Get-ChildItem `
    -LiteralPath $reportDirectory `
    -Filter "MuleSoft_Evaluation_Report_*.html" `
    -File |
    Sort-Object LastWriteTimeUtc -Descending |
    Select-Object -First 1
if ($null -eq $htmlReport) {
    throw "No MuleSoft evaluation HTML report exists."
}
Invoke-Item -LiteralPath $htmlReport.FullName
```

The synthetic evaluator, isolation, and reporting tests use synthetic inputs;
the reporting tests write under temporary test roots and do not create reports
from fixtures in the project's reporting directory.

## Prerequisites and setup

- Windows with Windows PowerShell 5.1.
- Classic Outlook installed and configured in the interactive user profile for
  any live Inbox run.
- No package installation is required.
- Ollama and a local model are optional; they are not required for deterministic
  monitoring or tests.

Open PowerShell and change to the project root:

```powershell
Set-Location "C:\Users\KuntalMandal\OneDrive - Tieto\Desktop\OutlookEmailMonitor"
```

Review the active V2 general-monitoring configuration before running:

- `config/email-sources.json`: enabled sources, Outlook location, and sender
  allowlists.
- `config/email-rules.json`: source-linked detection/classification rules,
  conditions, outcomes, and priority. The BUG rule is detection-only and has
  `UNKNOWN` outcome; CustomerSync retains its existing classification
  precedence.
- `config/senders.json` and `config/rules.json` are retained as legacy files;
  the V2 general monitoring path does not load them.
- `config/templates.json`: local failure-alert template. Alert generation
  does not send the result.
- `config/ai.json`: AI is disabled by default.
- `config/failurePatterns.json`: recurring-pattern analysis is disabled by
  default.
- `config/failureEmailTracking.json`: controls the display timezone, page size,
  and whether sender email addresses may be stored and displayed. Address
  exposure defaults to `false`.

Sources use an explicit sender allowlist and a structurally declared Outlook
location. For example:

```json
{
  "schemaVersion": 1,
  "sources": [
    {
      "id": "example-monitor",
      "name": "Example Monitor",
      "application": "Example",
      "enabled": true,
      "outlook": {
        "mailbox": { "type": "default" },
        "folders": [["Inbox"]]
      },
      "senderMatch": {
        "mode": "allowlist",
        "addresses": [
          { "email": "monitor@example.test", "enabled": true }
        ]
      }
    }
  ]
}
```

Rules refer to source IDs and use declarative `all`/`any` conditions. Do not
add executable code to JSON. Unknown properties, invalid operators, malformed
patterns, and unknown source references are rejected before Outlook
processing. A failed configuration reload does not replace the last valid
snapshot.

## Run monitoring

Run one Inbox snapshot (the default batch size is 10):

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\src\main.ps1" -Limit 10
```

Run continuously with a 60-second polling interval:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\src\main.ps1" -Continuous -PollIntervalSeconds 60 -Limit 10
```

For an approved synthetic-mailbox run using 1,000-item batches:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\src\main.ps1" -Limit 1000
```

`-Limit 1000` sets the batch size; it does not cap the total messages in the
Inbox snapshot. The monitor continues through every batch in that snapshot.
Use this command only after synthetic messages have been delivered to the
configured test mailbox.

Stop continuous monitoring with **Ctrl+C**. The integrated monitoring entry point rejects `-ApplyFlagging` to keep this
workflow read-only. Failure alerts are prepared and recorded locally; email is
never sent automatically.

Regular monitoring and isolated MuleSoft validation are different workflows.
The general monitor first reads message metadata, checks deduplication and
configured sender sources, then reads bodies only for eligible messages. It
may update local state, logs, and reports. The discovery script reads metadata
only; the separate isolated validator reads the body only after one exact
fingerprint match. Use the isolated workflow for a MuleSoft test-email
demonstration rather than treating discovery as classification or using a
broad Inbox scan.

`-Limit` is a batch size, not a total-message cap. Each cycle captures the
current Inbox item count, sorts the snapshot oldest-first, and drains it in
batches. Successfully processed emails are skipped after restart; failures
before the required monitoring log and state write remain retryable. Emails
arriving after the snapshot are handled in a later polling cycle. Outlook COM
does not provide a transactional Inbox snapshot, so changes during a cycle can
affect indexing and ordering.

### Persistent single-email processing

The persistent command requires the SHA-256 fingerprint produced by the
read-only single-email preview. Open Classic Outlook and run:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\processSingleEmailPersistently.ps1" -TargetIdentifierSha256 "<64-hex-fingerprint>"
```

It uses the project's Classic Outlook COM connector and searches metadata in
the default Inbox only. Exactly one MailItem must match the fingerprint;
missing or ambiguous matches are rejected. Nonmatching message bodies are never read.
After a unique match, the command revalidates the fingerprint immediately
before body access, then uses the normal classification and reporting
pipeline.

Normal runs continue to skip previously processed messages. Re-evaluation is
separate and explicit: it requires the same exact fingerprint, `-Reevaluate`,
and a non-empty reason. For example:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\processSingleEmailPersistently.ps1" -TargetIdentifierSha256 "<64-hex-fingerprint>" -Reevaluate -ReevaluationReason "Recheck after the CustomerSync rules update"
```

Re-evaluation is limited to an already processed matching email. It does not
send notifications, flag or otherwise modify the Outlook item, or rewrite
processed-email state. Each result is written as a new record under
`reports/email-reevaluations/`; those records are retained as history. Failure
tracking and the general dashboard project the latest result: a new failure
updates the active failure view, while a success or unknown result removes only
that email from the active failure view. Original register entries, incident
snapshots, and manual-review records are retained. Re-evaluation preserves
existing incident review state when a failure incident is refreshed.

Legacy `processedEntryIds` values are preserved, but an EntryID without its
original StoreID cannot be safely converted into the current store-aware
identifier. Such legacy-only values may not suppress a repeat after upgrade;
the application intentionally avoids treating an unscoped EntryID as a
reliable cross-store match.

## State, deduplication, logging, and reporting

The regular monitor stores processed identifiers in
`state/processedEmails.json`. It uses `InternetMessageId` when available and
otherwise uses the pair `StoreID + EntryID`; an email without a reliable
identifier is not registered. Duplicate checking and registration use the same
identifier-generation logic. Registration happens after classification and a
successful required monitoring-log write, so an email that fails before that
point remains eligible for retry. The runtime mutex and lock prevent concurrent
monitor runs from racing on shared state.

Monitoring and operational logs are local JSON Lines files below `logs/`.
Daily reports, incident snapshots, and failure-email records are local outputs
under `reports/`; the dashboard reads local data and does not connect to
Outlook. These files can contain identifiers or email metadata even though
email bodies are not written to ordinary logs or reports. Treat operational
directories as sensitive and follow the access and retention guidance below.

## Dashboard and reports

Launch the local dashboard (source data is read-only; CSV export creates a
separate output file):

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\openDashboard.ps1"
```

The dashboard has no web server or network listener and no Outlook controls.
Use **Refresh data** to reread local sources. Missing, invalid, partial, or stale
data is distinguished from a valid zero count. The **Failure email tracking**
tab filters by received-date range, sender, classification, and subject, with
newest/oldest sorting, bounded pagination, and a local CSV export action.
Received and processed timestamps are shown separately in the configured
timezone. Sender addresses are redacted unless
`config/failureEmailTracking.json` explicitly enables their exposure.
Dashboard summaries never show EntryID, StoreID, or InternetMessageId.

### Rolling 7-day MuleSoft failure dashboard

Each successful monitoring cycle also refreshes one HTML dashboard at
`reports/mulesoft-failure-dashboard.html`. It evaluates configured MuleSoft
messages with the existing MuleSoft evaluator and displays every `FAILURE`
received in the rolling interval `[now - 7 days, now]`; the monitor's `-Limit`
batch size does not cap this separate scan. Inbox metadata is checked first,
and the dashboard scan reads bodies only for recent subjects matching the
configured MuleSoft email types. It does not change classification rules or
modify Outlook messages.

Open the actionable dashboard from a separate PowerShell window:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\openMuleSoftFailureDashboard.ps1"
```

The script serves the HTML only on `127.0.0.1`, opens the browser, and must
remain running while **Mark as Reviewed** actions are used. Stop it with
**Ctrl+C**. The regular Windows Forms dashboard remains local-file-only and
unchanged.

The general failure HTML dashboard is also loopback-actionable. Generate or
refresh it from a normal monitoring run or with
`Write-GeneralFailureHtmlReport`, then open it through:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\openGeneralFailureDashboard.ps1"
```

The server listens only on `127.0.0.1`, prompts for the reviewer name, and
stores review records in `state/generalFailureReviewState.json`. Review state
and incident review status survive dashboard regeneration and subsequent
monitoring scans. Existing incident, failure, processed-email, and
notification history are retained.

Review records are kept in the separate
`state/muleSoftFailureDashboardState.json` file. Each fingerprint is stored
once; re-scans preserve review status, reviewer name, original received time,
and review timestamp. The reviewer name is requested on the first review and
then reused. Received and reviewed timestamps are stored with their UTC offset.
Classic Outlook COM may return `ReceivedTime` without an explicit offset; in
that case the reader attaches the Windows local timezone offset for that
received time. Expired failures disappear from the active HTML view but remain
in this review history file. The dashboard's HTML and state writes use atomic
replacement; invalid existing state is rejected rather than overwritten.

Generate daily reports without connecting to Outlook:

```powershell
. .\src\reporting\reporting.ps1
Export-DailyMonitoringReports `
    -ProjectRoot (Get-Location).Path `
    -ReportDate (Get-Date)
```

Outputs are stored below `reports/daily/`. Incident JSON and CSV snapshots are
stored below `reports/incidents/`; they distinguish deterministic facts from
optional AI advice and do not automatically resolve incidents. Failure-email
records are appended to date-partitioned `reports/failure-emails/` JSONL files;
hashed deduplication references are kept in
`state/failureEmailRegisterIndex/`. Neither contains email bodies.

### General failure HTML dashboard

The general failure dashboard is published at
`reports/general-failure-dashboard.html` from persisted incident snapshots and
the general failure register. It shows every persisted failure with a valid
`ReceivedTime` in the inclusive rolling interval `[now - 7 days, now]`;
`ProcessedAt` does not determine eligibility, and the report is not limited to
the current page size. Older failures leave the active dashboard while their
review history remains persisted. Each pending failure has an independent
review action, with total, pending, and reviewed counts. The dashboard launcher
scans the configured default Inbox before opening the page; the page also has
a **Refresh / Scan Inbox** action. Scans reuse the configured source allowlists
and general monitoring pipeline, process all Inbox items in batches, and read
bodies only after metadata eligibility checks. A scan error is shown with the
last successful scan time; existing failure and review records are retained.
The review and scan actions are served from a loopback-only local listener.
Sender addresses, mailbox identifiers, fingerprints, and email bodies are
excluded from the report; unavailable fields are shown as `Not captured`.
The existing tracking reader has a 50,000-record safety limit for one matching
query; exceeding it fails report generation instead of silently truncating
results. Existing JSON, JSONL, CSV, and MuleSoft reports are unchanged.

Launch the dashboard from the project directory using Windows PowerShell STA
so the existing Classic Outlook connector can run:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\openGeneralFailureDashboard.ps1"
```

## Tests

Run the synthetic end-to-end test (mock Outlook objects; no Outlook or Ollama
connection):

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testEndToEnd.ps1"
```

Run every test script in a separate PowerShell process:

```powershell
$failedTests = [System.Collections.Generic.List[string]]::new()
Get-ChildItem ".\tests\test*.ps1" -File | Sort-Object Name | ForEach-Object {
    Write-Host "`n=== $($_.Name) ==="
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $_.FullName
    if ($LASTEXITCODE -ne 0) {
        $failedTests.Add($_.Name)
    }
}
if ($failedTests.Count -gt 0) {
    throw ("Failed test scripts: " + ($failedTests -join ", "))
}
Write-Host "All test scripts passed."
```

The test suite uses synthetic data and temporary directories. The end-to-end
test checks reader batching, configured sender matching, deterministic
classification, recovery/conflicting statuses, duplicates and restart
behavior, local alert history, incident and recurring-pattern reports,
dashboard summaries, missing identifiers, and privacy redaction.
`testFailureEmailTracking.ps1` also exercises persistence, filters, pagination,
CSV privacy, duplicate prevention across a simulated restart, and 1,000
synthetic failure records.

The rolling MuleSoft dashboard has dedicated offline tests:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftFailureReader.ps1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftFailureDashboard.ps1"
```

They use synthetic Outlook-like objects and temporary state; they do not
connect to Outlook.

### Recorded final audit results

The final read-only project audit recorded:

- **25/25** regression test scripts passed.
- **35** MuleSoft evaluator checks passed.
- **14** Inbox isolation checks passed.
- **53** PowerShell files parsed with zero errors.
- **8** JSON files validated with zero errors.

These are results from that audit, not a production-readiness claim. Rerun the
relevant tests and validations after future code or configuration changes.

## Optional local AI

`config/ai.json` defaults to:

```json
{
  "enabled": false,
  "model": "llama3.2:latest",
  "timeoutSeconds": 30
}
```

Only enable AI after reviewing the privacy and human-review implications.
Check an already-installed local model with `ollama list`; do not install or
download a model as part of this POC unless separately approved. The interpreter
uses only `http://127.0.0.1:11434`, bypasses proxies, and does not call an
external AI API. With AI enabled, interpretation is advisory for deterministic
`UNKNOWN` results, and separate failure analysis runs only for deterministic
`FAILURE` results. Local outages do not change deterministic classification or
stop normal monitoring. All AI suggestions require human review. AI never
sends notifications, flags email, resolves incidents, or performs remediation.

Recurring-pattern analysis is separately controlled in
`config/failurePatterns.json` and is also disabled by default. It analyzes
approved, redacted historical incident/log evidence, not email bodies. Similar
phrases do not establish a common root cause.

## Privacy and security

- Email bodies are read in memory for classification but are not written to
  monitoring logs, incident reports, or the dashboard.
- Monitoring logs redact sender addresses. Failure-email records redact sender
  addresses by default and apply safe-text redaction to subjects and reasons.
  Setting `exposeSenderEmailAddress` to `true` stores/displays addresses and
  should only be used for authorized local investigations or demonstrations.
  Tests use synthetic privacy markers.
- `state/processedEmails.json` and `state/notificationHistory.json` contain
  identifiers needed for duplicate prevention and notification history. Treat
  `state/`, `logs/`, and `reports/` as local operational data, restrict access
  using Windows file permissions, and do not share them casually.
- AI prompts treat email text as untrusted input and provide no command or
  Outlook-action interface. AI is disabled by default.
- No email is sent automatically. Do not use `-ApplyFlagging` in a POC or
  against a real mailbox.
- A failed required monitoring-log write prevents email registration.
  Operational-log and lock-cleanup failures emit generic warnings rather than
  silently appearing successful.
- Task Scheduler remains a preview only. The preview script does not register
  a task.

## Runtime files and operational limits

- Lock: `state/monitor.lock`
- Heartbeat: `state/health.json`
- Monitoring logs: `logs/monitoring-YYYY-MM-DD.jsonl`
- Operational logs: `logs/operational-YYYY-MM-DD.jsonl`
- Reports: `reports/daily/` and `reports/incidents/`

Classic Outlook COM depends on a compatible desktop Outlook installation and
interactive user session. Outlook/profile changes, desktop sign-out, sleep,
network interruption, application restarts, mailbox changes, or loss of the
interactive session can interrupt monitoring. Locks, retries, and heartbeats
provide operational signals but cannot guarantee unattended 24x7 operation.
There is no approved unattended production deployment documented for this POC.

The Task Scheduler preview can be inspected without registering anything:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\previewScheduledTask.ps1" -PollIntervalSeconds 60 -Limit 10
```

Do not run a registration command as part of this POC. Any future Microsoft
Graph integration must be a separate, explicitly approved enhancement with
organizational approval, permission review, and an approved authentication and
secret-storage design. Microsoft Graph is not currently used by this project.

## POC release materials

- [Release checklist](./docs/POC-release-checklist.md)
- [Demonstration guide](./docs/POC-demonstration-guide.md)
