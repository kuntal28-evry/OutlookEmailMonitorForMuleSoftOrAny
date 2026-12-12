# OutlookEmailMonitor POC Demonstration Guide

## Safe synthetic demonstration

Open Windows PowerShell 5.1 and change to the project directory:

```powershell
Set-Location "C:\Users\KuntalMandal\OneDrive - Tieto\Desktop\OutlookEmailMonitor"
```

1. Run the synthetic end-to-end test. It uses mocked Outlook items and a
   temporary project directory; it does not connect to Outlook or Ollama:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testEndToEnd.ps1"
   ```

2. Run the complete regression suite using the command in the README. Explain
   that tests execute in separate processes and use synthetic fixtures.
3. Launch the local dashboard:

   ```powershell
   powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\openDashboard.ps1"
   ```

4. Point out the data availability indicators, stale/missing heartbeat
   behavior, deterministic classification totals, incident review status,
   notification generation counts, AI-disabled state, and recurring-pattern
   advisory status. Use **Refresh data** to demonstrate a read-only refresh.
5. Close the dashboard. Do not expose local sender configuration, state files,
   raw log lines, email identifiers, or email content in screenshots.

## Rolling 7-day MuleSoft failure dashboard

This demonstration reads the live Classic Outlook Inbox through the existing
read-only COM integration. It does not send, flag, delete, move, or otherwise
modify Outlook messages. Do not pass `-ApplyFlagging`; the integrated entry
point rejects it.

1. Run one monitoring cycle from the project directory:

   ```powershell
   powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\src\main.ps1" -Limit 10
   ```

   The standard monitor's batch size does not limit the separate dashboard
   scan. The scan examines recent Inbox metadata, then reads bodies only for
   subjects matching configured MuleSoft email types. It evaluates those
   messages with the existing MuleSoft evaluator and writes the rolling
   last-7-days view to
   `reports/mulesoft-failure-dashboard.html`. Classification rules are not
   changed.

2. In a second PowerShell window, start the review-action host:

   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\openMuleSoftFailureDashboard.ps1"
   ```

   It opens the local dashboard in a browser and prints its loopback URL. Keep
   this command running while using review actions; stop it with **Ctrl+C**.
   The action host binds only to `127.0.0.1`.

3. Explain the total, pending, and reviewed counts. Each row shows the received
   timestamp with offset, subject, application, error code/message, correlation
   ID, and review status. **Mark as Reviewed** saves to
   `state/muleSoftFailureDashboardState.json`; the first action asks for a
   reviewer name and reuses it afterward.

   If Classic Outlook supplies `ReceivedTime` without an offset, the dashboard
   attaches the Windows local timezone offset for that received time.

4. Run the monitoring command again and refresh the browser page. Existing
   fingerprints remain unique and previously reviewed failures stay reviewed.
   Failures outside the rolling window are omitted from the active table but
   their review records remain in the separate state file.

The HTML is regenerated at the same path; no timestamped copies are created.
The existing Windows Forms dashboard is a separate, local-file-only view.
Synthetic dashboard tests do not connect to Outlook. No live Inbox
demonstration result is implied by those tests.

## MuleSoft discovery and isolated validation

Use this workflow for a MuleSoft test-email demonstration. It is separate from
the regular monitor and does not classify messages during discovery.

1. Discover candidate messages by configured metadata patterns:

   ```powershell
   powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\discoverMuleSoftEmails.ps1"
   ```

   Discovery checks metadata only. It does not read candidate bodies. Use the
   displayed fingerprint to distinguish individual messages, including
   messages with identical subjects.
2. Select only an approved `[TEST]` message. Do not use `[PROD]` examples or
   unrelated messages. Discovery is metadata-only and does not filter by
   environment, so verify the displayed subject before copying its
   fingerprint. The validator independently rejects `[PROD]`, untagged, or
   other environment subjects before reading a body. Run:

   ```powershell
   $targetFingerprint = Read-Host "Paste the SHA-256 fingerprint for the verified [TEST] email"
   powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File ".\scripts\validateMuleSoftInbox.ps1" -TargetIdentifierSha256 $targetFingerprint
   ```

   The validator requires one matching identity, rechecks it, and reads only
   that selected `[TEST]` message's body. It checks the subject again
   immediately before body access. It is not a batch evaluator. If the
   identity is missing, invalid, ambiguous, or the subject is not `[TEST]`, it
   stops before reading a body and does not generate a report. Do not
   substitute exact-subject matching or run validation concurrently.
3. Explain the result without displaying or copying the email body:

   - Application alert Error Code `400` or `500` means `FAILURE`. A missing,
     invalid, or unconfigured code means `UNKNOWN`; alerts do not classify as
     `PASS`.
   - A success notification is `PASS` only when all three non-negative integer
     counts are consistent, all records succeeded, and the total is greater
     than zero. Any failed records or inconsistent totals mean `FAILURE`.
     Missing, negative, malformed, or out-of-range counts mean `UNKNOWN`;
     `0/0/0` is `UNKNOWN`.
   - Discovery metadata is not an evaluation result. Do not claim that a
     missing or unrecognized body field passed validation.

## MuleSoft evaluation reports

After an actual fingerprint-selected validation completes and the isolated
validator confirms its pre-report production-file snapshot, it creates
timestamped outputs under:

```text
reports\mulesoft-evaluations\
```

- HTML: `MuleSoft_Evaluation_Report_yyyy-MM-dd_HHmmss.html`
- CSV: `MuleSoft_Evaluation_Report_yyyy-MM-dd_HHmmss.csv`
- Append-only history: `MuleSoft_Evaluation_History.jsonl`

The HTML and CSV share a UTC-based filename timestamp. The HTML report also
shows its generation timestamp, evaluation timestamps, received timestamps,
classification totals, and sanitized field details. The JSONL history appends
one record per new evaluation. An exact repeated result for the same target
fingerprint and evaluation timestamp is not appended again. Before each
update, existing JSONL is validated; the new complete history is staged beside
the original and atomically replaces it only after staging succeeds. Invalid,
incomplete, duplicate, or invalid-UTF-8 records fail closed, leaving existing
history untouched.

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

Timestamp meanings:

- `ReceivedTime` is preserved as supplied by Outlook. If its value has no
  offset, the report leaves it without an offset rather than assuming a time
  zone.
- `EvaluatedAt` is the evaluation-start timestamp, captured immediately
  before field extraction and classification; it retains its explicit UTC
  offset. No `EvaluationCompletedAt` is currently recorded.
- `ReportGeneratedAt` and the timestamp in report filenames use UTC.

`ProductionFilesUnchanged` refers to the state/log/report snapshot during
isolated evaluation, before the new dedicated reporting outputs are written.
Synthetic tests do not create reports from their sample evaluations in the
project's reporting directory. This manager demonstration does not run live
validation or create a report.

To verify report generation without Outlook, run the focused synthetic test.
It writes only under a temporary test root and cleans up afterward:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftEvaluationReporting.ps1"
```

## Optional controlled live demonstration

Only proceed with explicit mailbox-owner and organizational approval. Use the
approved interactive Outlook profile and a dedicated test mailbox where
possible. Do not use the synthetic test command against Outlook; it does not
need Outlook.

The regular monitor is not the isolated MuleSoft validator: it reads bodies
for its Inbox batch and can write local state, logs, and reports. Use the
fingerprint-selected workflow above for a MuleSoft message. If demonstrating
the regular monitor separately, run a single cycle without `-ApplyFlagging`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\src\main.ps1" -Limit 10
```

Review the console summary, then open the dashboard to show local operational
metrics. The application does not send generated alerts. No Outlook item is
flagged unless the explicit `-ApplyFlagging` switch is supplied; do not use
that switch in the POC. Avoid continuous monitoring unless specifically
approved; if used, stop with Ctrl+C and explain that Classic Outlook COM
depends on the interactive desktop session.

## Close

- Confirm no scheduled task was registered.
- Confirm AI remains disabled unless separately approved.
- Confirm no Outlook item was flagged or otherwise modified.
- Explain the POC limitations and separate approval required for any future
  Microsoft Graph work.
- Explain that no approved unattended production deployment exists for this
  POC; Microsoft Graph is not implemented and would require separate
  organizational approval and permission/authentication review.

## Recorded final audit verification

The final read-only project audit recorded 25/25 regression scripts passed,
35 MuleSoft evaluator checks passed, 14 Inbox isolation checks passed, 53
PowerShell files parsed with zero errors, and 8 JSON files validated with zero
errors. These results are not production-readiness approval; rerun tests after
code or configuration changes.
