# OutlookEmailMonitor POC Release Checklist

Use this checklist before a controlled demonstration. A completed checklist
does not make the application production-ready or guarantee 24x7 availability.

## Scope and approvals

- [ ] Confirm the demonstration is limited to the approved POC scope.
- [ ] Obtain mailbox-owner and organizational approval before any live Inbox
      access.
- [ ] Use synthetic fixtures for all automated tests.
- [ ] Keep Microsoft Graph and any new permissions out of this release.
- [ ] Keep Task Scheduler in preview mode; do not register a task.
- [ ] Explain that this POC has no approved unattended production deployment
      and requires an interactive Windows session with Classic Outlook.
- [ ] Explain that any future Microsoft Graph integration requires separate
      organizational approval and permission/authentication review.

## Environment and configuration

- [ ] Confirm Windows PowerShell 5.1 and Classic Outlook prerequisites.
- [ ] Confirm Outlook is configured only for the intended approved profile.
- [ ] Review `config/email-sources.json`, `config/email-rules.json`, and
      `config/templates.json` locally; do not include sensitive addresses in
      screenshots or shared artifacts. Keep the legacy sender/rule files.
- [ ] Confirm `config/ai.json` remains disabled unless local AI use is
      explicitly approved.
- [ ] Confirm `config/failurePatterns.json` remains disabled unless pattern
      analysis is explicitly approved.
- [ ] Confirm the presenter will not use `-ApplyFlagging`.

## Validation and data protection

- [ ] Run `tests/testEndToEnd.ps1` and the complete `tests/test*.ps1` suite.
- [ ] Run the focused MuleSoft evaluator and Inbox isolation tests.
- [ ] Confirm tests use temporary directories and synthetic mailbox objects.
- [ ] Review state/log/report locations and restrict their Windows file access.
- [ ] Confirm no email body, sender address, token, or credential appears in
      logs, incident exports, dashboard output, or demo screenshots.
- [ ] Confirm no existing state, logs, or reports are overwritten or deleted.
- [ ] Confirm all incident lifecycle states remain human-controlled.
- [ ] Confirm no email is sent and no Outlook item is modified during the demo.
- [ ] For MuleSoft live evaluation, use metadata discovery followed by the
      fingerprint-selected validator for one approved `[TEST]` message. Do not
      treat discovery as classification or validate production messages.

## Demonstration readiness

- [ ] Use [the demonstration guide](./POC-demonstration-guide.md).
- [ ] Present the synthetic end-to-end result before any live demonstration.
- [ ] If live access is approved, run a single cycle first and keep flagging
      disabled.
- [ ] Show the dashboard as a local, read-only summary and refresh it once.
- [ ] Explain missing/stale data, Outlook COM session dependency, and retry
      limitations.
- [ ] Stop any continuous process with Ctrl+C and confirm shutdown completes.
- [ ] Do not claim production readiness, guaranteed unattended operation, or
      24x7 availability.

## Recorded final audit verification

The final read-only audit recorded these results:

- 25/25 regression test scripts passed.
- 35 MuleSoft evaluator checks passed.
- 14 Inbox isolation checks passed.
- 53 PowerShell files parsed with zero errors.
- 8 JSON files validated with zero errors.

These are historical audit results, not a production-readiness approval. Rerun
the relevant tests after code or configuration changes before relying on them
for a later demonstration.
