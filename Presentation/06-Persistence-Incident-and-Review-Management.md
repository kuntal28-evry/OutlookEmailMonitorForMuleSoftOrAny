# Persistence, Incident Management, and Review

## 1. Storage map

| Data | Local path | Format / purpose |
|---|---|---|
| Processed identifiers | `state/processedEmails.json` | JSON arrays for canonical identifiers and preserved legacy EntryIDs. |
| Runtime heartbeat and lock | `state/health.json`, `state/monitor.lock` | Current process status, last successful cycle, and single-run coordination. |
| Monitoring records | `logs/monitoring-YYYY-MM-DD.jsonl` | One redacted JSON object per event; classification, times, matched conditions, and alert state. |
| Operational events | `logs/operational-YYYY-MM-DD.jsonl` | UTC timestamp, process/event/status, and safe detail. |
| Failure register | `reports/failure-emails/YYYY-MM-DD.jsonl` | Date-partitioned confirmed failure facts and extracted labelled fields. |
| Failure register indexes | `state/failureEmailRegisterIndex/` | Hashed duplicate-detection/index data for failure records. |
| Incident snapshots | `reports/incidents/INC-<hash>/incident-*.json` | Appendable snapshots of incident facts, lifecycle, and report data. |
| Re-evaluation audit | `reports/email-reevaluations/` | A new audit result for an explicitly re-evaluated email. |
| General review state | `state/generalFailureReviewState.json` | Incident reference, fingerprint, received time where available, review status, reviewer, and reviewed timestamp. |
| General scan state | `state/generalFailureDashboardScanState.json` | Last attempt, status/error, last successful scan, and scan counters. |
| MuleSoft dashboard state | `state/muleSoftFailureDashboardState.json` | MuleSoft failures and their separate review state. |
| Notification history | `state/notificationHistory.json` | Local generated/pending/failed/suppressed status; not a sent-mail record. |
| Generated dashboard | `reports/general-failure-dashboard.html` | Rebuilt view of persisted active records; not the source of truth. |

These are relative repository paths. Treat all local operational directories
as sensitive; state may contain identifiers and reports may contain sanitized
email-derived fields.

## 2. Processed-email duplicate protection

`Get-EmailProcessingIdentifier` chooses the Internet Message ID, or else a
pair of StoreID and EntryID. `Get-EmailIdentifierFingerprint` hashes that
canonical ID for workflows that need a compact fingerprint. The processed
state stores canonical identifiers; the code does not register an item without
a reliable ID.

`Invoke-MonitoringCycle` checks the same identifier before reading a
duplicate's body. A successful ordinary cycle writes its required monitoring
log before calling `Add-ProcessedEmail`; errors before the required writes do
not make the email look successfully processed. A repeat scan therefore skips
previously registered identifiers. The runtime monitor lock reduces races
between concurrent normal monitor executions.

Legacy `processedEntryIds` are preserved when reading/writing state, but an
EntryID without its original StoreID cannot be safely converted into a
store-aware identifier.

## 3. Failure records and incident references

Only deterministic `FAILURE` results enter the normal failure-register path.
`Add-FailureEmailRecord` writes sanitized structured data including
ReceivedTime, ProcessedAt, source/application, classification, matched
conditions, and the explicitly extracted fields. It uses a reliable
identifier-derived hash to prevent adding the same failure repeatedly.

`Get-IncidentReference` hashes the reliable canonical identifier and forms an
`INC-` reference from part of the digest. Incident snapshots contain
deterministic facts separately from optional AI advice. The general dashboard
joins the failure register to its latest incident snapshot when available;
legacy or partial data is handled with safe defaults or surfaced as
unavailable.

Lifecycle status and human review status are different concepts. Lifecycle
state is updated through `Set-IncidentLifecycleState`; review changes through
the review action. Neither a dashboard refresh nor a generated report
automatically resolves an incident.

## 4. Review persistence

### General failures

`Set-GeneralFailureIncidentReviewed` persists one record per incident
reference in `state/generalFailureReviewState.json`. The record includes:

- `IncidentReference`
- `Fingerprint`
- `OriginalReceivedTime` when it can be found in the failure register
- `ReviewStatus` (`Required` or `Reviewed`)
- `ReviewerName`
- `ReviewedAt`

The action checks the 64-hex fingerprint and incident-reference formats,
checks the stored action token, requires a reviewer name (the submitted name
or the previously configured reviewer), and uses a named mutex before writing.
If the incident was already reviewed, the action is idempotent and reports no
change. The function also writes a new incident snapshot with the reviewed
status and regenerates the HTML report.

The review state is separate from the active seven-day list. Aging out of the
dashboard does not delete the persisted review record. Regenerating the
dashboard joins review state back by incident reference; repeated scans do not
reset a saved review to `Required`.

### MuleSoft failures

MuleSoft review state is separate and keyed by email fingerprint in
`state/muleSoftFailureDashboardState.json`. It keeps a record once, and
`Update-MuleSoftFailureDashboard` updates the active fields without
reinitializing `ReviewStatus`, `ReviewerName`, or `ReviewedAt`. Review
validation and writes are protected by a named mutex and action token.

The General Dashboard maps the MuleSoft review state into its common row
shape. A General review and MuleSoft review are dispatched to their respective
handlers.

## 5. Timestamp representation: important nuance

Received and processed timestamps are preserved separately. Persisted
timestamps are ISO-8601 strings and retain an offset or UTC marker. Dashboard
display converts timestamps into the configured display timezone.

**Review timestamps are offset-aware, but the general review action currently
defaults to `DateTimeOffset.Now` and serializes with `ToString("o")`; it does
not normalize the stored value to UTC first.** This preserves the exact
instant together with the local offset, and the dashboard displays local
time, but it does not meet a strict “UTC-only storage plus retained local
offset” interpretation. MuleSoft review similarly serializes the supplied
offset-aware `DateTimeOffset`. This behavior should be treated as a
documented implementation gap, not silently described as UTC storage.

The dashboard's displayed time uses the configured timezone in
`failureEmailTracking.json` (or its documented default). The text display
format omits a literal timezone suffix, so users should agree which configured
local timezone is in effect.

## 6. Re-evaluation and audit history

Normal monitoring does not silently reclassify a previously processed email.
The persistent single-email workflow requires:

1. The exact existing message fingerprint.
2. `-Reevaluate`.
3. A non-empty reason.
4. The target to exist in processed state.

It rechecks the fingerprint immediately before body access, compares with the
previous classification, writes an audit event, and leaves processed-email
state untouched. The failure-register/dashboard projection reflects the
latest evaluation while prior incident/review history is retained. The audit
record does not imply that Outlook itself was changed.

## 7. Atomicity and recovery

- General review state and dashboard scan state are written to a unique
  temporary file, then moved or atomically replaced; a backup file is used
  during replacement.
- General dashboard HTML is written to a temporary file and replaces the
  previous report only after the new file is complete.
- MuleSoft state and HTML use the same temporary-write/replacement idea.
- Incident snapshots use unique filenames rather than overwriting old
  snapshots.
- Monitoring and operational JSONL logs append records; they are not whole
  file atomic snapshots.
- Malformed state is rejected with a clear error; it is not silently reset.

No automatic backup-retention/restore service, central replication, or
enterprise archival policy is implemented. Temporary backup cleanup can
produce a warning even when replacement succeeded.

## 8. Duplicate scans and review continuity

There are two related but distinct duplicate controls:

1. Processed state prevents repeated general monitoring of an already
   processed canonical email identifier.
2. The failure register and dashboard match a stable hashed identifier or
   fingerprint before adding/updating a persisted failure row.

For MuleSoft dashboard refresh, existing records are marked inactive in the
candidate set, then current failures are reactivated or added. Existing review
fields are preserved when a matching fingerprint is found. The dashboard's
rolling view filters inactive/old rows but state retains the historical
record.

## 9. References

- [src/engine/deduplication.ps1](../src/engine/deduplication.ps1)
- [src/reporting/failureEmailTracking.ps1](../src/reporting/failureEmailTracking.ps1)
- [src/reporting/incidentReporting.ps1](../src/reporting/incidentReporting.ps1)
- [src/reporting/generalFailureDashboardScan.ps1](../src/reporting/generalFailureDashboardScan.ps1)
- [src/reporting/muleSoftFailureDashboard.ps1](../src/reporting/muleSoftFailureDashboard.ps1)
- [src/runtime/execution.ps1](../src/runtime/execution.ps1)
- [src/actions/notification.ps1](../src/actions/notification.ps1)
