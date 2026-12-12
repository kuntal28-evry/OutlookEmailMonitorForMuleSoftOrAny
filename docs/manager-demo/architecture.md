# OutlookEmailMonitor
## Manager Demonstration Package — Architecture

## High-level architecture

The project has two distinct paths: regular sender-rule monitoring and
isolated MuleSoft email evaluation. The MuleSoft evaluator is not loaded by
the regular monitor.

```text
Regular monitoring
Classic Outlook Inbox
        |
        v
Outlook COM connector -> Email reader -> Main orchestration
                                          |
                            Duplicate check / sender rules
                                          |
                              Deterministic classifier
                                          |
                 Local state, logs, reports, dashboard data

MuleSoft evaluation
Outlook metadata discovery -> Selected-message fingerprint
                                          |
                               Isolated validator
                                          |
                         MuleSoft evaluator + JSON rules
                                          |
                         PASS / FAILURE / UNKNOWN result
```

The manager demonstration runs synthetic tests only. It does not execute
Outlook-connected discovery or validation scripts.

## Module responsibilities

| Component | Responsibility |
| --- | --- |
| `src/main.ps1` | Loads the regular monitoring modules, acquires runtime exclusivity, processes Inbox batches, and reports cycle results. |
| `src/outlook/outlookConnector.ps1` | Connects to Classic Outlook through COM and obtains the default Inbox. |
| `src/email/emailReader.ps1` | Creates oldest-first batches, reads message metadata and body, and captures InternetMessageId where available. |
| `src/engine/ruleEngine.ps1` | Loads sender and rule configuration and selects applicable rules. |
| `src/engine/classifier.ps1` | Applies deterministic rule conditions and returns `SUCCESS`, `FAILURE`, or `UNKNOWN`. |
| `src/engine/deduplication.ps1` | Generates, checks, and records reliable message identifiers in `state/processedEmails.json`. |
| `src/actions/notification.ps1` | Creates and tracks local failure-notification records; it does not send email. |
| `src/actions/flagEmail.ps1` | Previews flagging by default; applying a flag requires an explicit switch. |
| `src/logging/logger.ps1` | Writes structured monitoring records with sender redaction and no email body. |
| `src/reporting/` | Generates local summaries, incident records, failure-email tracking, and dashboard data. |
| `src/runtime/execution.ps1` | Provides the single-instance mutex, lock, heartbeat, and operational logging. |
| `src/email/muleSoftEmailEvaluator.ps1` | Evaluates a supplied email-like object using MuleSoft configuration; no Outlook connection is made by this module. |
| `scripts/discoverMuleSoftEmails.ps1` | Scans a bounded set of Inbox metadata for configured MuleSoft subject patterns and provides a fingerprint. |
| `scripts/validateMuleSoftInbox.ps1` | Selects one email by fingerprint, verifies its identity, and evaluates only that message body. |

## Email discovery and regular processing flow

1. The regular entry point loads configuration and establishes the runtime
   lock/mutex.
2. The connector opens the configured Classic Outlook Inbox.
3. The reader takes an oldest-first snapshot and fetches items in bounded
   batches. It captures the InternetMessageId property when available, along
   with StoreID and EntryID fallback identifiers. The regular reader also
   reads each MailItem body into memory.
4. For each email, the main loop checks duplicate state before applying sender
   rules. Duplicates are skipped. Emails without applicable rules are skipped.
5. Applicable rules are classified. Failures may create local notification
   history and incident/report records. The required monitoring log is written
   before the processed identifier is registered.
6. Successful processing is recorded in state; the execution summary includes
   duplicate counts and classification totals.

The regular monitor can write local operational files. It is not the
metadata-only MuleSoft discovery workflow.

## MuleSoft evaluation flow

### Metadata discovery

`scripts/discoverMuleSoftEmails.ps1` scans up to 500 newest Inbox items by
default (the limit is configurable in the script), checks configured subject
patterns and collects metadata. It does not read candidate bodies. It produces
a SHA-256 fingerprint based on the reliable message identity; discovery is not
a classification result.

### Fingerprint-selected evaluation

`scripts/validateMuleSoftInbox.ps1` accepts a fingerprint, requires exactly
one identity match, rechecks identity and MuleSoft format, then reads only the
selected email body for evaluation. Invalid, missing, or ambiguous targets
fail closed before body access. Evaluation scratch data is placed outside the
project and cleaned up. The validator checks that production state, logs, and
reports are unchanged.

The MuleSoft evaluator uses `config/muleSoftEmailEvaluation.json`:

- Application alert Error Code `400` or `500` gives `FAILURE`. Missing,
  malformed, or unconfigured codes give `UNKNOWN`; alerts do not become
  `PASS`.
- Success notifications require total, successful, and failed counts as
  non-negative integers. Missing or invalid values give `UNKNOWN`.
- Inconsistent totals or any failed records give `FAILURE`.
- `PASS` requires consistent counts, no failed records, and every record
  successful. `0/0/0` gives `UNKNOWN`.

The evaluator does not infer Error Code from a subject. Subject patterns may
provide an application identifier when the body omits it.

## Deduplication and state handling

Identifier priority is:

1. `InternetMessageId`, when present.
2. `StoreID + EntryID`, when InternetMessageId is unavailable.
3. If neither is reliable, fail safely and do not register the email.

Duplicate checking and registration use the same identifier-generation logic.
State is stored in `state/processedEmails.json`; legacy
`processedEntryIds` values are preserved but an unscoped legacy EntryID is not
treated as a reliable cross-store identifier. The runtime lock and mutex
prevent concurrent monitor executions from racing on shared state.

## Logging and reporting

Monitoring and operational logs are local JSON Lines files under `logs/`.
State and notification history are under `state/`; daily, incident, and
failure-email reports are under `reports/`. The dashboard reads local data and
has no web listener. Email bodies are not written to ordinary monitoring
logs, incident reports, or dashboard output; logs redact sender addresses.
State and reports can still contain identifiers or other email metadata and
must be treated as operational data.

## Safety boundaries

- This demonstration uses mocked Outlook objects and synthetic test fixtures;
  it does not start Outlook, send messages, or perform live Inbox validation.
- Discovery is metadata-only. The isolated validator reads one selected body;
  the regular monitor reads bodies for its batch.
- No email is sent automatically. Flagging is not applied unless the explicit
  `-ApplyFlagging` switch is supplied; it is excluded from this demonstration.
- The test evidence verifies selection, non-target body isolation, scratch
  cleanup, lock rejection, and unchanged synthetic production files.
- AI/Ollama and recurring-pattern analysis are disabled by default. Microsoft
  Graph is not implemented.
- Classic Outlook COM requires an interactive Windows session. There is no
  approved unattended production deployment, and this POC is not production
  ready.
