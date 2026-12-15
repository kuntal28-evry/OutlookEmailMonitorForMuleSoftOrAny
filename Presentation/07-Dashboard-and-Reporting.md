# Dashboard and Reporting

## 1. There are three different dashboard/report views

| View | Implementation | Data / behavior |
|---|---|---|
| **General Failure Dashboard** | `reports/general-failure-dashboard.html`, opened by `scripts/openGeneralFailureDashboard.ps1` | Combines persisted general failure/incident data with enabled MuleSoft failure-dashboard records, filters by ReceivedTime, and supports scan/review actions through loopback HTTP. |
| **MuleSoft Failure Dashboard** | `reports/mulesoft-failure-dashboard.html`, opened by `scripts/openMuleSoftFailureDashboard.ps1` | Separate MuleSoft state, evaluator, review records, and loopback action host. |
| **Operational dashboard** | `src/reporting/dashboard.ps1`, opened by `scripts/openDashboard.ps1` | Windows Forms summary of local operational data. No HTTP listener and no Outlook controls. |

The General Failure Dashboard is not the MuleSoft-only dashboard. It projects
MuleSoft failures into a common table only when the configured MuleSoft
source is enabled.

## 2. Startup and manual scan behavior

`scripts/openGeneralFailureDashboard.ps1` dot-sources the dependencies and
calls `Start-GeneralFailureDashboardServer`. Before it opens the browser, the
server calls `Invoke-GeneralFailureDashboardInboxScan`. A manual
**Refresh / Scan Inbox** button posts to `/scan`; the server validates the
request, calls the same scan function, regenerates the report, and returns
scan status.

The scan loads configuration and calls the existing monitoring cycle for the
recent seven-day ReceivedTime range in batches. It also attempts the separate
MuleSoft scan when the source is enabled. The scan state records:

- Last attempt timestamp.
- Status (`NotScanned`, `Succeeded`, or `Failed`).
- Last successful scan timestamp.
- Error summary and counts.

If Outlook is unavailable, the body read fails, or an item fails during a
scan, the persisted records are preserved; the previous successful scan time
is retained, and the page displays the failure status/error. The page may
still display older persisted records, but labels them with the current scan
status instead of presenting the scan as successful.

## 3. Persisted input and seven-day window

`Get-GeneralFailureDashboardRecords` reads the date-partitioned failure
register, incident snapshots, separate general review state, and—when enabled—
MuleSoft dashboard state. It deduplicates common rows and carries forward
review metadata. The final active-row filter uses the record's **ReceivedTime**
compared to the inclusive interval:

```text
[Now - 7 days, Now]
```

It does not use ProcessedAt for inclusion. It does not impose a five-row
limit. Failures outside the active interval are omitted from this HTML view,
while local review history remains persisted. A failure is not newly
classified by report generation; the report projects data already stored.

The failure-register query has a safety limit of 50,000 matching records for a
query; exceeding that limit fails report generation rather than silently
truncating the source.

## 4. What the General Dashboard displays

The report includes:

- Total failures, pending reviews, and reviewed failures.
- Incident reference, subject, application, source, classification.
- Received and processed times.
- Matched failure conditions.
- Error code, error category, error message, and error description.
- Review status, reviewer, reviewed time, lifecycle state, and action.
- Last scan status, last successful scan time, and scan error where present.

It explicitly excludes the full email body, sender address, mailbox identifiers,
and raw email fingerprint. Text values are HTML-escaped. Missing values are
shown as `Not captured` rather than inferred.

One edge case exists for incomplete/historical data: the summary counts both
`Required` and `Not captured` review states as pending, while a button is
rendered only for `Required`. A row with a missing review state can therefore
contribute to Pending Reviews without an actionable button. Normal persisted
failure records are initialized as `Required`; this caveat concerns partial or
legacy records and should be covered if that data is expected.

### Current data-shape limitation

General failure records can carry the explicitly extracted error fields into
the failure register and incident snapshots. The General Dashboard's
MuleSoft-to-common-row adapter currently fills `ErrorCategory` and
`ErrorDescription` with `Not captured`; it does carry the configured MuleSoft
Error Code and Error Message. Those two fields will therefore remain blank for
MuleSoft rows unless another persisted record supplies them during row
deduplication. This is a known projection gap in
`ConvertTo-GeneralFailureDashboardMuleSoftRecord`.

The separate MuleSoft-only dashboard currently renders the extracted
Correlation ID. The General Dashboard omits it. This is a privacy-policy
inconsistency to review before sharing MuleSoft dashboard output; the
documentation does not assume that exposing correlation IDs is approved.

## 5. Manual review click: browser to disk

For a pending record, the report creates a button with incident reference,
fingerprint, source, and action token. On click:

1. Browser JavaScript asks for a reviewer name with `window.prompt`.
2. It posts JSON to `/review` on the same local origin.
3. The server checks the request origin, content type, and maximum body size.
4. The server dispatches to `Set-GeneralFailureIncidentReviewed` or
   `Set-MuleSoftFailureReviewed`.
5. The selected handler validates formats and an action token, requires a
   reviewer name, protects state with a mutex, and persists the review.
6. General review state is atomically replaced and a new incident snapshot is
   written; MuleSoft review state is atomically updated.
7. The report is regenerated from persisted state and the browser reloads.

The action is not a browser-only toggle. Repeated actions on a reviewed item
are idempotent and do not create another state record. Each failure row has an
independent action. Reviewer identity is not authenticated against a corporate
identity service; it is user-entered local metadata.

## 6. Display and timestamp behavior

Persisted ReceivedTime, ProcessedAt, and ReviewedAt values retain an ISO
timestamp/offset. The HTML formatting helper converts these instants to the
configured display timezone and shows local wall time to milliseconds. The
dashboard therefore displays a local time rather than raw UTC. The stored
review timestamp is offset-aware, but the General action does not normalize
the stored value to `Z`; see [the persistence note](./06-Persistence-Incident-and-Review-Management.md#5-timestamp-representation-important-nuance).

## 7. HTML and local service

`New-GeneralFailureDashboardHtml` generates the table and JavaScript from
persisted objects; `ConvertTo-GeneralFailureHtmlText` escapes values before
insertion. The page posts only to its own server. The server binds to
`http://127.0.0.1:<port>/`, selects an available port by default, and accepts
the home page, `/scan`, and `/review` routes. It stays running until stopped;
the browser being closed does not stop the PowerShell host. Use Ctrl+C in the
server process to stop it.

The General Dashboard GET handler regenerates HTML from persisted data. A
browser refresh does not itself run a new Inbox scan; the server's startup scan
or explicit button does. The dashboard doesn't use temporary in-memory test
data as its source.

## 8. Failure, restart, and regeneration behavior

- **New successful scan:** update scan state and persisted records, then
  regenerate the view.
- **Scan error:** preserve prior failure/review state; show failure and last
  successful scan time.
- **Dashboard restart:** rerun startup scan, then reconstruct the view from
  local data.
- **HTML regeneration:** reread persisted records; do not make reviewed
  records pending again.
- **Application restart:** JSON/JSONL state remains on disk and is loaded
  again.
- **Older-than-seven-day record:** excluded from the active view, not deleted
  from historical review state.

## 9. Other reports

- `src/reporting/reporting.ps1` produces daily reports from local logs/state.
- `src/reporting/incidentReporting.ps1` generates incident JSON/CSV snapshots
  and the General Failure Dashboard.
- `src/reporting/muleSoftEvaluationReporting.ps1` produces isolated MuleSoft
  evaluation history/report outputs.
- `src/reporting/dashboard.ps1` reads local files for the Windows Forms
  summary.

These outputs are not interchangeable. In particular, a candidate preview,
an incident JSON snapshot, the MuleSoft dashboard, and the General Dashboard
have different sources and purposes.

## 10. References

- [scripts/openGeneralFailureDashboard.ps1](../scripts/openGeneralFailureDashboard.ps1)
- [src/reporting/generalFailureDashboardScan.ps1](../src/reporting/generalFailureDashboardScan.ps1)
- [src/reporting/incidentReporting.ps1](../src/reporting/incidentReporting.ps1)
- [src/reporting/muleSoftFailureDashboard.ps1](../src/reporting/muleSoftFailureDashboard.ps1)
- [src/reporting/dashboard.ps1](../src/reporting/dashboard.ps1)
- [src/reporting/reporting.ps1](../src/reporting/reporting.ps1)
