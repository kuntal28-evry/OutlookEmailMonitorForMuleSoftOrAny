# OutlookEmailMonitor
## Manager Demonstration Package — 10–15 Minute Script

**Audience:** ANBTX management  
**Duration:** 12–15 minutes  
**Mode:** Offline, synthetic-test demonstration only  
**Safety:** Do not start Outlook, send email, run Inbox discovery, or run live
email validation.

## Before the meeting

- Use Windows PowerShell 5.1.
- Open the project folder in a terminal.
- Use only the synthetic test scripts listed below.
- Do not run `src/main.ps1`, `scripts/discoverMuleSoftEmails.ps1`, or
  `scripts/validateMuleSoftInbox.ps1` during this demonstration.
- Do not display mailbox contents, real sender addresses, identifiers, or
  production logs/reports.
- Treat the test results below as previously completed evidence. This package
  does not claim that tests were rerun for this meeting.

## Agenda and presenter script

| Time | Step | Presenter explanation |
| --- | --- | --- |
| 0:00–1:30 | Business problem | “The POC explores a consistent way to triage configured operational email, classify outcomes, and avoid processing the same message repeatedly. We are evaluating an approach, not presenting a production service.” |
| 1:30–3:30 | Architecture | Show `architecture.md`. Explain the regular Outlook path and the separate MuleSoft evaluator. Emphasize that the evaluator is not part of the regular monitor. |
| 3:30–4:30 | Safety boundary | Explain that today’s demonstration is synthetic. Discovery normally reads metadata only; isolated validation requires a fingerprint and reads only one selected body. Neither live script is being run today. |
| 4:30–7:30 | Evaluator evidence | Run the synthetic evaluator test below. Explain representative PASS, FAILURE, and UNKNOWN cases using `test-evidence.md`. |
| 7:30–10:00 | Isolation evidence | Run the Inbox isolation test below. Explain that its mocked objects verify no body reads during discovery and no non-target body reads during selected validation. |
| 10:00–12:30 | Regression record | Present the previously completed 25/25 regression-script result, syntax result, and JSON validation result. Do not imply those full checks were rerun live in this meeting. |
| 12:30–15:00 | Limitations and discussion | Cover the interactive Classic Outlook dependency, lack of approved unattended deployment, Graph approval requirement, and the unconfirmed negative-count test email. Invite questions about POC scope and next approvals. |

## Commands for the synthetic demonstration

Change to the project root:

```powershell
Set-Location "C:\Users\KuntalMandal\OneDrive - Tieto\Desktop\OutlookEmailMonitor"
```

Run the MuleSoft evaluator tests. They use synthetic inputs and do not connect
to Outlook:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftEmailEvaluator.ps1"
```

Previously recorded result: **35 evaluator checks passed**. The script prints
individual `PASS:` assertions and ends with
`MuleSoft email evaluator tests passed: 35` when all assertions pass.

Run the Inbox isolation tests. They use mocked Outlook-like objects:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testMuleSoftInboxValidation.ps1"
```

Previously recorded result: **14 Inbox isolation checks passed**. The script
prints individual `PASS:` assertions and ends with
`MuleSoft Inbox validation tests passed: 14` when all assertions pass.

The full regression suite has already been recorded as **25/25 scripts
passed**. For reproducibility outside the timed demonstration, the README
contains the existing command that runs every `tests/test*.ps1` script in a
separate PowerShell process. Do not treat the recorded outcome as a result of
the current meeting unless that suite is actually run.

## What to say about test outcomes

- A synthetic success notification with counts `13/13/0` is `PASS`.
- A synthetic alert with Error Code `400` or `500` is `FAILURE`.
- A success notification with failed records or inconsistent counts is
  `FAILURE`.
- Missing, negative, malformed, or out-of-range count values are `UNKNOWN`;
  `0/0/0` is also `UNKNOWN`.
- Explain that these are deterministic evaluator rules and synthetic test
  examples, not proof of a live mailbox result.

## Important outstanding test note

A negative-count test email has been sent, but its isolated validation result
has not yet been confirmed. Do not describe that email as a confirmed
`UNKNOWN` result. The configured rule predicts `UNKNOWN` if the negative value
is extracted, but that is expected behavior—not an observed result. Do not
run its live validation as part of this demonstration.

## Close

“The completed offline evidence supports a controlled POC demonstration. It
does not establish production readiness, unattended operation, measured
business savings, or a confirmed live result for the negative-count email.
Any live mailbox use or future Microsoft Graph integration requires separate
organizational approval.”
