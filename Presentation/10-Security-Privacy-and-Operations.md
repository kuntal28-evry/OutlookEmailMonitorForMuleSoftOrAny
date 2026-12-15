# Security, Privacy, and Operational Considerations

## 1. Trust boundaries

The application crosses four local boundaries:

1. Outlook COM data enters the process.
2. Email-derived metadata and selected error fields enter local persistence.
3. A local browser receives generated HTML and submits review/scan actions.
4. Optional local Ollama features receive prompts if enabled.

There is no Microsoft Graph access or external database in the inspected
implementation. Local state is still sensitive and should be protected with
Windows file permissions and organizational retention controls.

## 2. Outlook read-only behavior

The integrated `src/main.ps1` entry point rejects `-ApplyFlagging`; its
normal path reads metadata/body and writes local files. It does not send,
move, delete, reply to, or mark emails read. The separate
`src/actions/flagEmail.ps1` contains `Set-OutlookEmailFlag -Apply`, which can
modify an Outlook flag if invoked directly with the option. Therefore, the
precise claim is that the **integrated monitoring path is read-only**, not
that every helper in the repository is incapable of mutation.

The available POC command examples do not request the mutating flag path.
Tests use synthetic objects and check that the integrated workflow leaves
them unchanged.

## 3. TEST-only MuleSoft gate

`Get-OutlookRecentMuleSoftEmails` uses metadata to match configured MuleSoft
subjects, then requires a `[TEST]` prefix immediately before adding a
candidate for body evaluation. The isolated validator has an explicit
`Assert-MuleSoftTestEmailSubject` check. Do not weaken or bypass either
boundary. The MuleSoft source's general sender-match mode is broad (`any`), so
the test gate and distinct evaluator workflow are important safety controls.

## 4. Email content and privacy

- The regular reader holds body content in memory for classification; it does
  not write the entire body to normal monitoring logs or the dashboard.
- The general reader extracts only explicitly labelled values and stores
  specific field values required for reporting.
- Failure-record and incident/report helpers redact sender-address patterns,
  credential-like values, and token-looking content; values are length-limited
  where applicable.
- The General Dashboard excludes sender email, mailbox IDs, fingerprints, and
  full body content. It includes subject and selected extracted error fields,
  which can still be sensitive.
- Monitoring logs redact sender addresses. `config/failureEmailTracking.json`
  can explicitly enable sender-address exposure; do not enable this casually.
- MuleSoft evaluation may capture a correlation ID. The General Dashboard
  does not display it, but the separate MuleSoft-only dashboard currently
  renders it. This is a privacy-policy inconsistency to resolve before sharing
  that dashboard; do not assume correlation IDs are approved for display.
- AI features are disabled by default; enabling them can pass email-derived
  text to a configured local Ollama endpoint.

## 5. HTML injection and output handling

The General Dashboard uses `ConvertTo-GeneralFailureHtmlText` before writing
data into HTML. Report fields are sanitized/redacted earlier in persistence
and escaped again at rendering. This protects the browser from treating
message text as markup or script. HTML escaping is not a substitute for
minimizing persisted data.

## 6. Local review / scan service

Both actionable dashboard servers bind specifically to `127.0.0.1` with
`HttpListener`, not a wildcard LAN address. Their handlers validate the
request origin, JSON content type, body-size limit, route, action token, and
identifier shapes; report responses include no-store/security headers.
Action tokens are generated from cryptographically secure random bytes and
are embedded in the locally served page.

These controls reduce cross-origin/unintended access, but this is not a
corporate authenticated service. Reviewer name is user-entered text, local
browser/process trust is assumed, and there is no role-based access control,
TLS endpoint, centralized identity, or remote access design. Keep the listener
local and stop it when not needed.

## 7. Persistence integrity and concurrency

- Runtime uses a mutex plus lock file to prevent competing monitor processes
  for the same project.
- General review and MuleSoft dashboard state have their own mutexes.
- State and HTML are written to temporary files before atomic replacement;
  malformed existing state fails closed rather than resetting.
- Incident snapshots use unique names; JSONL logs/registers append.
- Repeated review actions are idempotent and duplicate failure identifiers
  are rejected or updated rather than multiplied.

Atomic replacement protects against partial writes but is not a cryptographic
signature, access-control boundary, backup strategy, or guarantee against
disk corruption. Local state can be manually changed by users with filesystem
access.

## 8. Error diagnostics

The monitoring path uses safe summaries rather than logging body content.
Where a body-read exception is wrapped, the inner exception type/HRESULT and
the stage label can be surfaced. Operational records include only a safe
detail. Some low-level catch blocks intentionally replace COM errors with a
generic public message; do not promise full COM exception diagnostics for
every failure mode.

Failed Inbox scans preserve the previous success timestamp and records, and
show a clear error status. A failed scan must not be presented as a fresh
successful result.

## 9. Optional AI and pattern features

`config/ai.json` defaults to disabled. The Ollama module targets a local
loopback endpoint; AI interpretation is advisory for deterministic UNKNOWN
outcomes, and failure analysis is only attempted for deterministic FAILURE
outcomes. Pattern analysis is separately controlled and disabled by default.
AI cannot send mail, change an Outlook item, resolve an incident, or perform
remediation.

## 10. Operational / production-readiness gaps

- Classic Outlook COM and an interactive session limit reliable unattended
  operation.
- No approved Task Scheduler registration exists; the script is preview-only.
- No Microsoft Graph integration or centrally managed identity model.
- No central database, replicated backup, retention automation, or disaster
  recovery service.
- No enterprise review authentication/authorization.
- No service-level objective or production capacity/availability evidence.
- The default Inbox snapshot can change during scanning.
- Local reports and error fields require privacy review and access management.
- General review timestamps are stored with an offset, not normalized to UTC;
  see [the data-format note](./06-Persistence-Incident-and-Review-Management.md#5-timestamp-representation-important-nuance).
- MuleSoft rows projected into the General Dashboard currently lack an
  ErrorCategory/ErrorDescription mapping.

## 11. Operational checklist

- Confirm mailbox-owner and security approval before live Outlook access.
- Use a controlled test profile and synthetic messages for regression.
- Review sender allowlists and the `[TEST]` gate.
- Keep `-ApplyFlagging` disabled and do not directly invoke mutating helpers.
- Restrict filesystem access to `state/`, `logs/`, and `reports/`.
- Verify scan status and last successful scan time on the dashboard.
- Stop loopback servers after the review session.
- Avoid copying raw reports/logs or real addresses into tickets, screenshots,
  or presentation slides.
