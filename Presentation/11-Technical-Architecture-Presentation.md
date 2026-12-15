# Technical Architecture Presentation

This script is for a **POC architecture discussion**, not a live operational
demo. Use synthetic evidence and do not start an Outlook scan unless separately
approved. Do not promise production readiness or measured business value.

## 1. Five-minute version

| Time | Topic | Speaker notes |
|---|---|---|
| 0:00–0:40 | Introduction and problem | “The POC explores a consistent way to identify configured operational email failures, avoid repeat processing, and keep a reviewable local record. Manual inbox review is the business problem being evaluated.” |
| 0:40–1:20 | Solution and boundaries | “A Windows PowerShell process reads the default Classic Outlook Inbox through COM, applies validated JSON configuration, and classifies eligible email as SUCCESS, FAILURE, or UNKNOWN. It does not remediate or send email.” |
| 1:20–2:10 | Architecture | Show the high-level diagram in [the architecture document](./02-Complete-Solution-Architecture.md). Explain the general monitor, separate MuleSoft evaluator, local files, and separate dashboards. |
| 2:10–3:00 | Processing and safety | “Metadata is collected first. The code checks time, duplicate identity, and configured source/rules before body access. A separate selected-email workflow also verifies an exact fingerprint immediately before its deferred body read.” |
| 3:00–3:45 | Persistence and review | “Failures and incidents are persisted locally. A reviewer enters a name in a loopback-served dashboard; the action is checked and saved to review state, so refresh does not just change the browser.” |
| 3:45–4:25 | Test evidence | “Offline scripts use synthetic emails and mocks. Earlier evidence recorded a 35-script offline pass; after the local timestamp change, the focused dashboard test recorded 17/17. The complete suite was not rerun after that change.” |
| 4:25–5:00 | Limitations and close | “Classic Outlook and an interactive Windows session are dependencies. There is no Graph integration, registered scheduler, central database, production SLA, or enterprise reviewer identity.” |

## 2. Fifteen-minute version

### 0:00–1:00 — Introduction

Say: “I will explain the current implementation, not a future-state design.
The project is a local POC. I will distinguish what is verified in code from
what would require further production evidence.”

### 1:00–2:15 — Business problem and objectives

Describe manual search, classification, repeat handling, and review tracking
as the problem under evaluation. The system aims to provide consistent rules
and a persisted view. Do not claim quantified time savings or classification
accuracy.

### 2:15–3:30 — Scope and outcomes

Explain `SUCCESS`, `FAILURE`, and `UNKNOWN`. Emphasize that `UNKNOWN` is not a
failure and that configured evidence decides the outcome. BUG detection is
detection-only. Application-specific identifiers are not automatically HTTP
failures.

### 3:30–5:00 — Architecture and technology

Show the component diagram. Cover Windows PowerShell, Classic Outlook COM,
MAPI, JSON configuration, JSON/JSONL local files, HTML, and a loopback
`HttpListener`. Explain that Graph, cloud services, and a database are not
implemented.

### 5:00–6:30 — Outlook and metadata-first workflow

Explain default Inbox access, MailItem class filtering, `EntryID`, `StoreID`,
`InternetMessageId`, and ReceivedTime. Show the sequence diagram. Metadata
eligibility and duplicate checks happen before the ordinary body read. For
persistent one-item processing, exact fingerprint verification is repeated
immediately before deferred body access.

### 6:30–8:00 — Configuration and classification

Show `email-sources.json` and `email-rules.json` with sender values hidden.
Explain schema validation, source allowlists, enabled rules, priority groups,
negation handling, and conflict-to-UNKNOWN behavior. The MuleSoft evaluator
has a separate config and separate PASS/FAILURE/UNKNOWN logic.

### 8:00–9:15 — Persistence and incidents

Show the conceptual data path: processed IDs, monitoring JSONL, failure
register, incident snapshots, re-evaluation audit, and notification history.
Explain that notification content is local; it is not an outbound email.

### 9:15–10:45 — Seven-day dashboard

Show a synthetic screenshot or offline generated HTML. Explain that the
General Dashboard uses persisted records and ReceivedTime in the inclusive
rolling `[now - 7 days, now]` interval. It includes all matching rows rather
than a five-row page limit and merges enabled MuleSoft persisted failures.
Older failures leave the active view while review records remain on disk.

### 10:45–12:00 — Manual review and local service

Demonstrate the design with a synthetic record only. Explain reviewer prompt,
same-origin POST, token and input checks, mutex, persisted review record, and
HTML regeneration. The reviewer name is local free text, not corporate
identity authentication. Review timestamps preserve an offset and display in
the configured local timezone; the general review action does not normalize
storage to UTC.

### 12:00–13:15 — Error handling and security

Discuss per-item errors, safe diagnostics, scan status and last successful
scan time. Cover redaction, HTML escaping, loopback-only binding, disabled
AI, and the explicit `[TEST]` MuleSoft guard. Note the separate flagging
helper has a mutating `-Apply` path, while the integrated main entry point
rejects `-ApplyFlagging`.

### 13:15–14:15 — QA evidence

Describe the 35 offline test scripts by area. State recorded evidence
carefully: earlier 35/35 complete offline scripts; later focused dashboard
test 17/17 after local-time formatting; no later full suite result. Tests use
synthetic objects and do not prove live Inbox completeness.

### 14:15–15:00 — Benefits, limitations, and next decisions

Potential benefits are hypotheses: more consistent triage, less duplicate
work, and clearer review visibility. Decisions before production would include
Outlook/Graph strategy, central persistence, enterprise auth, retention,
availability, monitoring, privacy approval, and measured acceptance targets.

## 3. Suggested synthetic demonstration

1. Use the existing offline end-to-end or focused dashboard test; do not
   connect to Outlook.
2. Show that a synthetic eligible failure becomes a persisted failure record.
3. Show a synthetic record outside the seven-day ReceivedTime interval is not
   active in the dashboard.
4. Show a pending review action and persistence assertions from the existing
   review tests.
5. Show a scan/body failure preserving earlier records and reporting an error.
6. If needed, show the fixture in `tests/fixtures/muleSoftEmails.json`, clearly
   labelled synthetic.

Do not use the checkpoint fixture as an email scenario; it tests a separate
checkpoint engine.

## 4. Benefits and future enhancements

**Potential benefit to validate:** configured, repeatable triage; better
visibility into recent failures; explicit human review state. No measured
benefits are currently available.

**Possible future work, not implemented:** enterprise identity for reviewers,
central database/retention, approved Outlook/Graph architecture, structured
health monitoring, service deployment, UTC-normalized review timestamps,
MuleSoft General-Dashboard category/description mapping, and a formal
production security/availability review.
