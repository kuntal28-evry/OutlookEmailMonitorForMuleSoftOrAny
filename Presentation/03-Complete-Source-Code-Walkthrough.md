# Complete Source Code Walkthrough

This chapter is a practical reading map through the implementation. The full
definition list for every source module is in
[the project inventory](./14-Project-File-Inventory.md); here, the focus is
the execution path and the functions that explain its design.

## 1. Start with the two different workflows

### Regular monitoring

The executable entry point is [src/main.ps1](../src/main.ps1). When run as a
script, it calls `Start-OutlookEmailMonitor`. That function:

1. Rejects `-ApplyFlagging`.
2. Dot-sources the connector, reader, V2 configuration loader, rule engine,
   classifier, deduplication, optional AI modules, local actions, logger, and
   runtime modules.
3. Loads validated configuration and processed state.
4. Acquires the application-wide execution lock.
5. Connects to Outlook and calls `Invoke-MonitoringCycle` for one-time mode,
   or `Start-ContinuousMonitoring` for polling mode.
6. Attempts to refresh the separate MuleSoft dashboard.
7. Updates heartbeat/operational records and releases the lock in `finally`.

The principal per-message function is
[`Invoke-MonitoringCycle`](../src/main.ps1#L189). Its logical blocks are:

1. **Validate request:** check received-time range and any explicit
   re-evaluation fingerprint/reason.
2. **Capture a batch snapshot:** `New-OutlookEmailBatchContext` records the
   current collection size; `Get-OutlookEmailBatch -MetadataOnly` returns
   metadata and an item reference.
3. **Filter before body access:** apply a requested ReceivedTime window,
   identify an explicitly targeted re-evaluation, skip already processed
   identifiers, and select configured rules/source.
4. **Read and enrich:** only then call `Get-OutlookEmailBody`, extract
   labelled fields, and set `ProcessedAt`.
5. **Classify:** `Get-EmailClassification` chooses configured V2 rules or
   legacy rule evaluation based on the input shape.
6. **Optional advisory work:** pattern analysis and local AI are separately
   guarded by configuration; they do not replace deterministic classification.
7. **Persist side effects:** for normal processing, create local notification
   history/content, write monitoring log, write incident report and failure
   register when the status is `FAILURE`, then register the processed
   identifier.
8. **Continue safely:** item exceptions increment `ProcessingErrors` and are
   reported; later items in a safe batch can still be considered.

`Limit` is a batch size. The reader advances through the captured collection;
the monitor is not intended to stop after the first batch. Outlook does not
provide a transactional snapshot, so concurrent mailbox changes remain a
limitation.

### Persistent single-email workflow

The one-item entry point is
[scripts/processSingleEmailPersistently.ps1](../scripts/processSingleEmailPersistently.ps1),
which loads [src/engine/persistentSingleEmail.ps1](../src/engine/persistentSingleEmail.ps1).
`Invoke-PersistentSingleEmailProcessing` locates one item by a caller-provided
SHA-256 identifier fingerprint, verifies the exact target before processing,
acquires the regular monitor lock, creates a one-item adapter, and invokes the
same monitoring cycle. If `-Reevaluate` is used, a reason is mandatory and an
already processed target is required. Re-evaluation writes an audit event and
does not rewrite processed-email state.

## 2. Source modules by responsibility

| File | Why it exists / key implementation |
|---|---|
| [src/main.ps1](../src/main.ps1#L189) | Orchestrates batches, eligibility, classification, local notification/reporting, processed state, continuous polling, and safe diagnostics. |
| [src/outlook/outlookConnector.ps1](../src/outlook/outlookConnector.ps1#L2) | `Connect-Outlook` creates Classic Outlook COM, MAPI namespace, and default Inbox references. |
| [src/email/emailReader.ps1](../src/email/emailReader.ps1#L1) | Captures sorted batches, creates metadata-only records, reads eligible bodies, extracts general fields, and discovers guarded recent MuleSoft candidates. |
| [src/engine/configurationLoader.ps1](../src/engine/configurationLoader.ps1#L1) | Strict V2 JSON shape/type/reference/regex validation; only a valid candidate replaces the session snapshot. |
| [src/engine/ruleEngine.ps1](../src/engine/ruleEngine.ps1#L1) | Loads V2 general monitoring configuration and selects a single applicable source and its rules; retains legacy config loading functions. |
| [src/engine/classifier.ps1](../src/engine/classifier.ps1#L1) | Evaluates supported predicates, negation-aware phrases, priorities, and conflict outcomes. |
| [src/engine/deduplication.ps1](../src/engine/deduplication.ps1#L1) | Builds canonical IDs and SHA-256 fingerprints; checks/adds processed IDs in local JSON. |
| [src/engine/persistentSingleEmail.ps1](../src/engine/persistentSingleEmail.ps1#L1) | Finds one selected item, compares its fingerprint, captures Outlook item references in deferred getters, and invokes the common cycle. |
| [src/engine/checkpointEngine.ps1](../src/engine/checkpointEngine.ps1#L1) | Evaluates a separate generic checkpoint-results document; not the Outlook message monitor. |
| [src/email/emailParser.ps1](../src/email/emailParser.ps1) | Empty placeholder in the inspected tree; no functions or active parser implementation. |
| [src/email/muleSoftEmailEvaluator.ps1](../src/email/muleSoftEmailEvaluator.ps1#L1) | Separate subject-type selection, labelled-field extraction, and configured alert/count evaluation. |
| [src/reporting/failureEmailTracking.ps1](../src/reporting/failureEmailTracking.ps1#L1) | Appends and queries durable failure records, indexes hashes, supports re-evaluation audit history and export. |
| [src/reporting/incidentReporting.ps1](../src/reporting/incidentReporting.ps1#L1) | Creates sanitized incident snapshots, lifecycle updates, general dashboard records/HTML, review persistence, and loopback routes. |
| [src/reporting/generalFailureDashboardScan.ps1](../src/reporting/generalFailureDashboardScan.ps1#L1) | Orchestrates dashboard startup/manual Inbox scans and persists status/error/last-success data. |
| [src/reporting/muleSoftFailureDashboard.ps1](../src/reporting/muleSoftFailureDashboard.ps1#L1) | Separate MuleSoft failure/review state, rolling view, atomic HTML, and loopback action host. |
| [src/reporting/muleSoftEvaluationReporting.ps1](../src/reporting/muleSoftEvaluationReporting.ps1#L1) | Stores isolated MuleSoft evaluation history and produces CSV/HTML evaluation reports. |
| [src/reporting/dashboard.ps1](../src/reporting/dashboard.ps1#L1) | Windows Forms dashboard that summarizes local monitoring/state/report data; no web listener. |
| [src/reporting/reporting.ps1](../src/reporting/reporting.ps1#L1) | Reads local JSONL data and produces daily summary/failure/notification reports. |
| [src/actions/notification.ps1](../src/actions/notification.ps1#L1) | Generates local failure-alert content and tracks local notification status/history; does not send an email. |
| [src/actions/flagEmail.ps1](../src/actions/flagEmail.ps1#L1) | Provides a safe default preview but also contains an explicit `-Apply` path that can change Outlook flags; the integrated main entry point rejects that option. |
| [src/logging/logger.ps1](../src/logging/logger.ps1#L1) | Writes redacted structured monitoring JSONL records. |
| [src/runtime/execution.ps1](../src/runtime/execution.ps1#L1) | Uses a named mutex and lock file, heartbeat JSON, and append-only operational JSONL. |
| [src/ai/ollamaInterpreter.ps1](../src/ai/ollamaInterpreter.ps1#L1) | Optional local Ollama connectivity and interpretation; disabled by default. |
| [src/ai/failureAnalysis.ps1](../src/ai/failureAnalysis.ps1#L1) | Optional advisory analysis for deterministic failures; validates model output and requires human review. |
| [src/ai/failurePatternAnalysis.ps1](../src/ai/failurePatternAnalysis.ps1#L1) | Optional, disabled-by-default analysis of redacted historical patterns. |

## 3. Selected function walkthroughs

### `New-OutlookEmailBatchContext` and `Get-OutlookEmailBatch`

In [src/email/emailReader.ps1](../src/email/emailReader.ps1#L1), the context
function reads the Outlook `Items` collection, sorts by `[ReceivedTime]`,
captures a count, and tries to capture the Inbox store ID. The batch function
iterates indexes within the snapshot, ignores non-MailItem class values, and
reads metadata properties with per-property error boundaries. In metadata-only
mode, it sets `Body`/`BodyFormat` to null and retains the original item under
`OutlookItem`. This object is a deliberate hand-off: the caller can decide
whether the body is justified before accessing it.

### `Get-OutlookEmailBody`

[`Get-OutlookEmailBody`](../src/email/emailReader.ps1#L351) accepts either a
synthetic email with a `Body` property or a metadata adapter with an
`OutlookItem`. If a `DeferredBodyGetter` scriptblock exists, it invokes it;
otherwise it reads `.Body` from the saved item. It then reads `BodyFormat`,
removes the item reference from the proxy, and returns the body string. Errors
are wrapped with a safe message and retained as an inner exception; diagnostic
state records the failing stage, not message content.

### `Get-EmailProcessingIdentifier`

[`Get-EmailProcessingIdentifier`](../src/engine/deduplication.ps1#L115)
creates one canonical string for duplicate checks and persistence:

```powershell
if (-not [string]::IsNullOrWhiteSpace($internetMessageId)) {
    return "InternetMessageId:$($internetMessageId.Trim())"
}
return "StoreID:$($storeId.Trim())|EntryID:$($entryId.Trim())"
```

The fallback is accepted only when both store and entry IDs are available.
`Get-EmailIdentifierFingerprint` hashes the exact identifier with SHA-256 for
review and safe single-item selection; the fingerprint is not the canonical
processed-state key itself.

### `Get-GeneralEmailExtractedFields`

[`Get-GeneralEmailExtractedFields`](../src/email/emailReader.ps1#L199)
searches normalized body lines for explicit labels and common aliases. Error
codes are preserved as text; their category/validation status is derived only
when the label/value shape qualifies. A generic numeric application identifier
is not assumed to be an HTTP status. Extracted fields are copied onto the
classification object and into failure/incident persistence.

### `Get-ConfiguredEmailClassification`

[`Get-ConfiguredEmailClassification`](../src/engine/classifier.ps1#L360)
evaluates each enabled rule, collecting detections separately from
classification rules. It selects the maximum priority among matching
classification rules. If the highest priority contains more than one distinct
outcome, the result is `UNKNOWN`; otherwise the single highest-priority
outcome wins. A recovery-only result is deliberately `UNKNOWN`, since recovery
was mentioned but final success was not confirmed.

### `Set-GeneralFailureIncidentReviewed`

In [src/reporting/incidentReporting.ps1](../src/reporting/incidentReporting.ps1#L1089),
the review function validates incident/fingerprint formats, obtains a named
mutex, checks the action token, requires a reviewer name (using the submitted
name or configured fallback), finds the original received time where
available, persists the review record atomically, appends an incident snapshot
with review status, regenerates the dashboard, and releases the mutex in
`finally`. A repeated request for an already reviewed incident returns
unchanged instead of creating another review.

## 4. Entry-point scripts

| Script | Purpose |
|---|---|
| [scripts/openGeneralFailureDashboard.ps1](../scripts/openGeneralFailureDashboard.ps1) | Loads general dashboard dependencies and starts startup scan + loopback dashboard server. |
| [scripts/openMuleSoftFailureDashboard.ps1](../scripts/openMuleSoftFailureDashboard.ps1) | Starts the separate MuleSoft dashboard server. |
| [scripts/openDashboard.ps1](../scripts/openDashboard.ps1) | Opens the local Windows Forms operational dashboard. |
| [scripts/processSingleEmailPersistently.ps1](../scripts/processSingleEmailPersistently.ps1) | Processes one fingerprint-selected Inbox email persistently; optional explicit re-evaluation. |
| [scripts/runSingleEmailValidation.ps1](../scripts/runSingleEmailValidation.ps1) | Single-email preview/validation helpers and isolated test runner. |
| [scripts/discoverMuleSoftEmails.ps1](../scripts/discoverMuleSoftEmails.ps1) | Metadata-only candidate preview; not a classification result. |
| [scripts/validateMuleSoftInbox.ps1](../scripts/validateMuleSoftInbox.ps1) | Isolated selected-message validation with scratch-path/exclusivity/snapshot protections. |
| [scripts/readEmails.ps1](../scripts/readEmails.ps1) | Legacy/manual read entry point. |
| [scripts/classfyEmail.ps1](../scripts/classfyEmail.ps1) | Historical spelling/entry-point artifact; verify its current use before relying on it. |
| [scripts/connectOUtlook.ps1](../scripts/connectOUtlook.ps1) | Historical/manual connector artifact; integrated monitoring uses `Connect-Outlook`. |
| [scripts/previewScheduledTask.ps1](../scripts/previewScheduledTask.ps1) | Prints a Task Scheduler proposal only; does not register a task. |

## 5. PowerShell concepts used in this repository

| Concept | How it appears here |
|---|---|
| `param(...)` | Declares inputs such as `-Limit`, `-ProjectRoot`, and fingerprints. Parameter attributes enforce mandatory values, ranges, and regex formats. |
| `[CmdletBinding()]` | Enables advanced-function behavior such as common parameters and consistent parameter binding. |
| Function | A named unit such as `Invoke-MonitoringCycle`; it accepts parameters and returns objects or throws. |
| Variable / scope | `$script:` retains module-level state, `$Global:` is used for shared dashboard review cache, and local variables hold per-call values. |
| Array / generic list | `@(...)` handles collections; `List[object]` is used where items are appended efficiently. |
| Hashtable | Used for lookup data, rule maps, and synchronized body-read diagnostic stages. |
| `PSCustomObject` | A simple named-property record for email metadata, scan summaries, classifications, and state. |
| Pipeline | `Get-Content | ConvertFrom-Json` passes output from one command to another. |
| Scriptblock | `ScanAction` and deferred body getters are executable blocks passed as values. |
| Dot-sourcing | `. $modulePath` loads function definitions into the current PowerShell scope without starting a child process. |
| `try/catch/finally` | Converts failures into explicit outcomes and ensures mutex/listener cleanup. |
| `throw` | Stops unsafe or invalid processing and surfaces a terminating error. |
| `-ErrorAction Stop` | Promotes non-terminating cmdlet errors into catchable errors for controlled handling. |
| JSON / JSONL | JSON is used for state and incident snapshots; JSONL stores one appendable record per line. |
| Atomic file replacement | A temporary file is fully written before move/replace; a backup may be created while replacing an existing file. |
| COM object | Outlook objects expose properties/methods through Windows COM; they are live proxies, not ordinary detached records. |
| Script property / closure | A deferred getter captures the selected Outlook item and target fingerprint using `GetNewClosure()`. |
| HTML rendering | Report values are escaped before insertion; review/scan actions use a same-origin local HTTP request. |

## 6. Important boundaries and limitations

- `emailParser.ps1` is empty; field extraction resides in
  `emailReader.ps1` and the separate MuleSoft evaluator.
- `checkpointEngine.ps1` handles checkpoint-result JSON and is not an Outlook
  email classification module.
- Legacy `senders.json`/`rules.json` loading remains in the code, but the
  active general-monitor entry point loads V2 `email-sources.json` and
  `email-rules.json`.
- The optional AI and failure-pattern components do not establish facts or
  perform remediation. Both are controlled by configuration and disabled by
  default.
- `flagEmail.ps1` contains a real flag mutation when explicitly invoked with
  `-Apply`; the integrated `src/main.ps1` workflow rejects `-ApplyFlagging`.
  This difference is an operational safety boundary, not a reason to run the
  mutation path.
- No production Outlook run, state/report inspection, or test run was
  performed for this documentation package.
