# Business Understanding and Mini BRD

## 1. Business problem

Operations teams receive email notifications from integration jobs and
services. A person may have to find relevant messages, decide whether each
represents a success, a confirmed failure, or an unclear result, avoid
handling the same message repeatedly, and keep a record of what was reviewed.
An inbox alone is not a durable, consolidated failure register.

This repository is a **proof of concept** for using configurable PowerShell
rules to read a configured set of messages from Classic Outlook and expose
persisted results in local reports and dashboards. It is not a replacement for
an incident-management platform and does not perform remediation.

## 2. Objectives

- Read configured Outlook Inbox messages through the installed Classic
  Outlook COM client.
- Classify eligible messages deterministically as `SUCCESS`, `FAILURE`, or
  `UNKNOWN`; do not turn uncertainty into a confirmed failure.
- Avoid processing a reliably identified message more than once.
- Keep operational logs, incident snapshots, failure-register records, and
  review history locally.
- Offer a seven-day General Failure Dashboard and a persisted human review
  action.
- Keep MuleSoft-specific evaluation separate from the general rule engine.
- Preserve a read-only Outlook workflow and provide offline synthetic tests.

These objectives are implemented in [src/main.ps1](../src/main.ps1#L189),
[src/engine/classifier.ps1](../src/engine/classifier.ps1#L360), and the
reporting modules. They do not amount to a claim of production reliability.

## 3. Stakeholders and users

| Stakeholder | Interest in the POC |
|---|---|
| Operations / support reviewer | See confirmed failures, inspect captured fields, mark a record reviewed. |
| QA engineer | Verify classification, duplicate handling, persistence, safe-read boundaries, and reports with synthetic fixtures. |
| Project manager | Understand scope, value hypotheses, risks, and demonstration status. |
| Solution / security architect | Review Outlook integration, local data handling, loopback service, configuration, and deployment limitations. |
| Maintainer | Change source allowlists or rules, run offline regression tests, and inspect persisted outcomes. |

## 4. Functional requirements and implementation status

| ID | Business requirement | Current implementation |
|---|---|---|
| FR-01 | Connect to the user's Classic Outlook profile and default Inbox. | Implemented through COM in `Connect-Outlook`; requires an interactive desktop profile. |
| FR-02 | Process configured senders/sources only. | Implemented by the active V2 source/rule configuration (`email-sources.json`, `email-rules.json`). MuleSoft's explicit `senderMatch.mode = "any"` is a configured exception. |
| FR-03 | Read metadata before body content. | Implemented for the regular batch workflow: metadata batches are created with `-MetadataOnly`; eligible items are body-read later. |
| FR-04 | Classify outcomes without treating unknown as failure. | Implemented in the general classifier and separate MuleSoft evaluator. |
| FR-05 | Prevent repeat processing where a reliable identifier exists. | Implemented using `InternetMessageId`, else `StoreID + EntryID`, in processed-email state. |
| FR-06 | Persist confirmed general failures and incident information. | Implemented in failure-register and incident reporting modules. |
| FR-07 | Review a failure and retain reviewer/time after refreshes. | Implemented with a local HTTP action host and JSON review state; the General Dashboard also projects MuleSoft review state. |
| FR-08 | Show recent failures by email-received time. | The General Dashboard applies an inclusive rolling `[now - 7 days, now]` window using `ReceivedTime`. |
| FR-09 | Refresh from Inbox on dashboard startup and on demand. | Implemented by the General Dashboard server startup scan and `/scan` action. |
| FR-10 | Preserve email read-only behavior. | The integrated `src/main.ps1` entry point rejects `-ApplyFlagging`; its production flow does not send, move, delete, or mark messages. |
| FR-11 | Make the process unattended and highly available. | Not established. Task Scheduler is preview-only; Classic Outlook COM and an interactive user session are dependencies. |
| FR-12 | Provide automatic email notifications or remediation. | Not implemented as external email delivery or remediation. Failure notification content/history is generated locally. |

## 5. Business workflow

1. A user starts the monitor or opens the General Dashboard.
2. The application connects to Classic Outlook and reads the default Inbox
   snapshot.
3. Source allowlists, folder configuration, duplicate state, and received-time
   bounds determine eligibility.
4. The eligible item's body is read and explicit fields are extracted.
5. Configured rules classify it. A failure is persisted; a success, unknown,
   duplicate, or unconfigured message follows its own path.
6. The General Dashboard reads persisted failure/incident records, combines
   enabled MuleSoft failure records, filters by received time, and displays a
   review action where needed.
7. A reviewer supplies a name. The local service validates and persists the
   review record; a later refresh renders the saved status.

See the sequence diagrams in [the architecture document](./02-Complete-Solution-Architecture.md).

## 6. Scope

### In scope

- Windows PowerShell modules, configuration-driven rules, local JSON/JSONL
  persistence, synthetic testing, Classic Outlook read-only integration,
  dashboards, and manual review.
- General source monitoring and a distinct MuleSoft evaluation path.
- Explicit safe re-evaluation of one previously processed email using a
  supplied SHA-256 identity fingerprint and a reason.

### Out of scope

- Outlook message mutation, sending messages, production incident remediation,
  Microsoft Graph, a shared database, multi-tenant deployment, enterprise
  identity federation, and a production availability commitment.
- Automatically changing a past `UNKNOWN` outcome during an ordinary scan.
  Re-evaluation is explicit and audited.
- Claiming all failure patterns or error identifiers are universal failure
  conditions. The active rules/configuration determine behavior.

## 7. Non-functional requirements and observed controls

- **Privacy:** ordinary logs/reports avoid the full body and redact sender
  addresses; reports also HTML-escape values. Local state still contains
  operational identifiers and must be access-controlled.
- **Integrity:** review state, scan state, and report files use temporary
  writes and replacement patterns; malformed state is rejected rather than
  treated as an empty successful result.
- **Availability:** continuous monitoring retries recoverable cycle errors,
  but depends on Outlook and an interactive Windows session.
- **Auditability:** incident snapshots, failure records, operational logs,
  notification history, and re-evaluation records are local artifacts.
- **Maintainability:** V2 sources/rules are validated before replacing an
  active configuration snapshot.

## 8. Assumptions and constraints

- A compatible Classic Outlook desktop is installed, configured, and available
  to the signed-in user.
- Mailbox and sender allowlists are approved and correctly configured.
- The project runs under Windows PowerShell 5.1; COM-dependent commands need
  `-STA`.
- Files under `state/`, `logs/`, and `reports/` are local data and not a
  substitute for a centrally administered archive.
- No project configuration or external service can guarantee that Outlook's
  Inbox collection is a transactional snapshot.

## 9. Risks and open questions

| Risk / question | Why it matters |
|---|---|
| Outlook COM disconnects or changes during a scan | Items can fail metadata/body access; errors must be visible and safely continued where possible. |
| Rule/configuration drift | An allowlist or condition can omit a relevant email or match an unintended one. |
| Local files can be lost, altered, or exposed | There is no central database, backup service, or enterprise retention system in this POC. |
| Email text can contain sensitive data | Extracted message/error fields are persisted and rendered after sanitization; local access still matters. |
| Interactive profile dependency | Desktop sign-out, sleep, Outlook profile changes, or restart can stop monitoring. |
| Scope of review history | General review records are stored separately and retained; retention policy/cleanup is not defined here. |
| Source-folder semantics | Configuration contains folder descriptors, while the general connector begins from the default Inbox; verify supported folder behavior before relying on non-default folders. |

## 10. Acceptance criteria for a controlled POC

- Synthetic tests verify configured source filtering, deterministic
  classification, duplicate protection, and no Outlook mutation.
- Persisted failure and review state survive a new process and dashboard
  regeneration.
- The active dashboard contains persisted failures received in its rolling
  seven-day interval, independent of processed time.
- Outlook/body-read failures are visible; old records remain available and are
  not represented as a successful fresh scan.
- General and MuleSoft paths and their distinct outcomes are explained
  correctly.
- No claim of production readiness, live correctness, or unattended operation
  is made without separate evidence and approval.

## 11. Expected business benefits (hypotheses)

The POC can help stakeholders assess whether consistent rules and a persisted
review view could reduce repetitive manual triage and make failure follow-up
more visible. No measured time savings, accuracy target, reduction in missed
incidents, or service-level improvement has been established.
