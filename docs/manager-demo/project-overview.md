# OutlookEmailMonitor
## Manager Demonstration Package — Project Overview

**Audience:** ANBTX management  
**Project status:** Proof of concept (POC), not production-ready

## Business problem

Operational teams may need to review recurring email notifications and alerts
to identify failures, understand execution outcomes, and avoid handling the
same message more than once. Manual review can make that process inconsistent
and difficult to summarize.

## Proposed solution

OutlookEmailMonitor is a Windows PowerShell POC that reads configured messages
from the default Inbox in Classic Outlook, applies configured rules, classifies
the results, prevents repeat processing, and records local operational
information for review. A separate MuleSoft evaluator demonstrates how
configured alert and success-notification fields can be interpreted without
connecting the evaluator itself to Outlook.

The POC supports evaluation of an approach. It is not an incident-response
service, remediation system, or approved unattended monitoring platform.

## Objectives and scope

The demonstration focuses on:

- Showing a modular PowerShell design for configured email monitoring.
- Demonstrating deterministic `SUCCESS`, `FAILURE`, and `UNKNOWN` outcomes.
- Showing repeat-processing protection and local operational records.
- Demonstrating MuleSoft alert and record-count evaluation with synthetic
  fixtures.
- Showing privacy and isolation controls without accessing the live Inbox.

The scope is limited to Windows PowerShell 5.1 and the configured sender/rule
model. The MuleSoft evaluator is isolated from the regular monitor. This
manager demonstration uses previously completed synthetic test evidence; it
does not send email or perform live Inbox validation.

## Key capabilities

- **Classic Outlook integration:** COM-based connection to the default Inbox
  for an explicitly approved interactive run.
- **Configurable rules:** Sender and classification rules are loaded from
  project JSON configuration.
- **Duplicate prevention:** Uses InternetMessageId, falling back to
  StoreID + EntryID, with local processed state.
- **MuleSoft evaluation:** Recognizes configured application alerts and
  success notifications; extracts configured fields and produces
  `PASS`, `FAILURE`, or `UNKNOWN`.
- **Isolated validation workflow:** Metadata discovery provides a fingerprint;
  a separate validator can read only the message selected by that fingerprint.
- **Local records and reports:** Structured logs, state, reports, and a local
  dashboard support review. Failure notification content is recorded locally;
  it is not sent by email.
- **Optional AI advisory:** Ollama-based analysis is disabled by default and
  runs only against the configured local service if explicitly enabled.

## Business value to evaluate

The POC can help stakeholders assess whether configured rules and consistent
classification could support more repeatable email triage, clearer visibility
of failures, and fewer duplicate processing attempts. These are potential
benefits to evaluate; no measured time savings, accuracy target, or operational
service level is claimed.

## Current limitations and open items

- The regular monitor depends on Classic Outlook COM and a compatible
  interactive Windows session. There is no approved unattended production
  deployment.
- Microsoft Graph is not implemented. Any future Graph integration requires
  separate organizational approval and review of permissions and
  authentication.
- The regular monitor reads message bodies into memory for its Inbox batch.
  MuleSoft discovery is metadata-only, while isolated validation reads only a
  fingerprint-selected message body.
- State, logs, and reports are local operational data and require appropriate
  access and retention controls.
- The optional Ollama feature is disabled by default. If enabled, email text
  may be sent to the configured local Ollama service for advisory analysis.
- A negative-count MuleSoft test email has been sent, but its isolated
  validation result has not yet been confirmed. It is not counted as a
  confirmed live result in this package.

This POC must not be presented as production-ready or as a guaranteed
unattended service.
