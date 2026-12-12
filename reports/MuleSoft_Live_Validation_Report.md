# MuleSoft Live Inbox Validation Report

**Validation date:** 2026-12-11  
**Project:** `C:\Users\KuntalMandal\OneDrive - Tieto\Desktop\OutlookEmailMonitor`

## Pre-validation offline checks

- MuleSoft evaluator tests: **30 passed**.
- Inbox isolation tests: **14 passed**.
- Full regression suite: **25/25 scripts passed**.
- PowerShell syntax: **53 files parsed without errors**.
- Configuration JSON: **8 files valid**.
- Evaluator classifications are `PASS`, `FAILURE`, and `UNKNOWN`;
  `0/0/0` evaluates to `UNKNOWN`.
- Discovery contains no `.Body` access; isolated validation reads the selected
  item only after unique fingerprint resolution and identity verification.

## Discovery summary

Read-only discovery scanned the newest **500** Inbox items using configured MuleSoft subject patterns.

| Measure | Result |
| --- | ---: |
| Inbox items scanned | 500 |
| MuleSoft candidates found | 10 |
| `[TEST]` emails identified | 8 |
| `[PROD]` candidates excluded from body validation | 2 |
| Other non-TEST candidates excluded | 0 |
| Metadata read errors | 0 |

Discovery read metadata only. It did not read candidate bodies. Emails with
identical subjects were retained separately and selected using their distinct
SHA-256 identifier fingerprints.

## Per-email validation results

Application identifiers below were available as trailing parenthetical values
in the subjects. The evaluator did not populate `Application` for these
messages where the body lacked a recognized Application Name field.

| # | Received time | Subject | Application identifier | Correlation ID | Email type | Error code / counts (Total/Successful/Failed) | Actual | Expected | Result | Reason |
| ---: | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | 2026-12-11 23:00:58.220 | `[TEST] MuleSoft Application Alert: Error in ARP SMS SFTP flow (anb-arp-sms-del)` | `anb-arp-sms-del` | Unavailable | `MULESOFT_APPLICATION_ALERT` | Error Code unavailable | UNKNOWN | UNKNOWN | UNKNOWN | Error Code is missing or invalid. |
| 2 | 2026-12-11 23:00:10.398 | `[TEST] MuleSoft Application Notification: Successfully Completed Exception Tracking process (anb-exception-track)` | `anb-exception-track` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 75 / 75 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 3 | 2026-12-11 22:59:46.591 | `[TEST] MuleSoft Application Notification: Successfully Completed Customer Data Integration (anb-customer-data)` | `anb-customer-data` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 250 / 250 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 4 | 2026-12-11 22:59:24.318 | `[TEST] MuleSoft Application Notification: Successfully Completed PaymentSync process (anb-payment-sync)` | `anb-payment-sync` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 75 / 75 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 5 | 2026-12-11 22:58:42.391 | `[TEST] MuleSoft Application Notification: Successfully Completed Loan Processing (anb-loan-prc)` | `anb-loan-prc` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 25 / 25 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 6 | 2026-12-11 22:58:21.997 | `[TEST] MuleSoft Application Notification: Successfully Completed ARP SMS Reconciliation (anb-arp-sms-del)` | `anb-arp-sms-del` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 50 / 50 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 7 | 2026-12-11 22:57:37.335 | `[TEST] MuleSoft Application Notification: Successfully Completed Exception Tracking OnBase to nCino process (anb-ncino-del)` | `anb-ncino-del` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 13 / 13 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |
| 8 | 2026-12-11 22:56:40.864 | `[TEST] MuleSoft Application Notification: Successfully Completed Exception Tracking OnBase to nCino process (anb-ncino-del)` | `anb-ncino-del` | Unavailable | `MULESOFT_SUCCESS_NOTIFICATION` | 13 / 13 / 0 | PASS | PASS | MATCH | All records succeeded and the configured counts are consistent. |

Rows 7 and 8 have the same subject but different message fingerprints; both
were validated independently. No email body is included in this report.

## Business-rule comparison

- The alert had no extractable Error Code and correctly evaluated as UNKNOWN;
  no PASS was inferred.
- Each success notification had consistent counts with all records successful
  and zero failures, so each evaluated as PASS.
- The configured rules were not changed: alert codes 400/500 mean FAILURE,
  failed or inconsistent success counts mean FAILURE, and missing/invalid
  counts remain UNKNOWN.
- No live `0/0/0`, failed-record, or inconsistent-count notification was
  present in the selected TEST set. The offline test suite covers those cases,
  including `0/0/0` as UNKNOWN.

| Outcome | Count |
| --- | ---: |
| PASS | 7 |
| FAILURE | 0 |
| UNKNOWN | 1 |
| Expected/actual mismatches | 0 |
| Classification-critical extraction failures | 1 |
| Final validator errors | 0 |

Application identifiers were available from subject suffixes, but the
evaluator's Application field remained incomplete for the success messages.
The alert's missing Error Code is the classification-critical extraction
failure.

## Execution and safety notes

- **Metadata-only discovery:** confirmed by source inspection and the
  synthetic body-access tests; the live discovery path contains no `.Body`
  access.
- **Selected-body isolation:** confirmed by the fingerprint-selection logic,
  its identity recheck, and the synthetic body-access tests. Live evaluation
  used only the fingerprint-selected TEST item in each validator invocation.
- **Fingerprint verification:** each completed result returned the selected
  fingerprint, and the validator rechecked that fingerprint against exactly
  one item before reading its body.
- **Console capture retry:** the first formatted-output capture wrapped one
  subject and prevented the outer report parser from verifying that row. The
  validator itself exited successfully and reported unchanged production
  files. That same fingerprint was re-evaluated through the structured
  isolated function to complete verification; this caused a second body read
  for that selected email only.
- **Outlook modifications:** 0.
- **Emails sent:** 0.
- **Notifications or incidents triggered:** 0; the isolated evaluator invokes
  neither action.
- **Production state, logs, and reports:** hashes remained unchanged during
  discovery and validation. The requested Markdown report was created only
  after those checks.
- **Scratch cleanup:** passed after every validator invocation.
- **Lock/mutex controls:** discovery and validation acquired the existing
  mutex; no monitor lock remained at completion. Existing normal-monitor
  duplicate protection was not changed.
- **Production email validation:** 0; both `[PROD]` candidates were excluded.

## Final assessment

**Partially successful.** Seven TEST success notifications matched the
configured rules. The TEST application alert returned UNKNOWN because its
Error Code could not be extracted, so the live validation is not a complete
success. The subject application identifiers were recoverable, but the
evaluator did not populate its Application field for the success messages.
No configuration or Outlook message was changed to force a passing result.
