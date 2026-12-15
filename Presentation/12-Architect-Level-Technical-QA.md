# Architect-Level Technical Q&A

Answers describe the inspected implementation. Future-state ideas are labelled
as such and should not be presented as current capabilities.

## Business and scope

1. **What problem does this POC address?**  
   It evaluates whether configured operational email can be read, classified,
   deduplicated, persisted, and reviewed in a local dashboard. It is not an
   incident-management or remediation platform.

2. **Who are the primary users?**  
   Operations reviewers, QA engineers, maintainers, project stakeholders,
   and architects reviewing scope and controls.

3. **Is the application production-ready?**  
   No. The repository and existing docs explicitly describe a POC. It depends
   on interactive Classic Outlook and local files and has no production SLA.

4. **Does it guarantee that every failure email is captured?**  
   No. Completeness depends on Inbox access, correct source configuration,
   extractable fields/rules, Outlook behavior, and successful persistence.

5. **Does it send failure notification email?**  
   No. Notification content and status are generated and recorded locally.

6. **Does it remediate a failed job?**  
   No. It classifies and reports; it does not retry jobs or take operational
   corrective action.

7. **Does an UNKNOWN result mean a failure?**  
   No. UNKNOWN means the configured evidence did not establish a single
   outcome, including no match, conflict, or recovery without final status.

8. **Does an application-specific error number by itself imply failure?**  
   No. General rules classify a code as HTTP only when field label and value
   support that; a configured rule must match. MuleSoft has a separate
   configured error-code list.

## Architecture and technology

9. **Why PowerShell?**  
   The implementation is Windows-centric and uses Windows COM to access
   Classic Outlook. The repository does not document the original language
   selection rationale; “PowerShell fits the Windows/Outlook integration” is
   an implementation observation, not a measured design comparison.

10. **Why Outlook COM automation?**  
    The connector uses installed Classic Outlook, MAPI namespace, and default
    Inbox. Graph is not implemented. COM is a desktop integration and
    interactive-session dependency.

11. **What is the main entry point?**  
    `src/main.ps1`; when executed directly it calls
    `Start-OutlookEmailMonitor`.

12. **What is the main per-cycle function?**  
    `Invoke-MonitoringCycle` in `src/main.ps1`; it batches metadata, applies
    eligibility and deduplication, reads eligible bodies, classifies, and
    persists outputs.

13. **Why are general and MuleSoft paths separate?**  
    They use distinct configurations and evaluation rules. General rules use
    SUCCESS/FAILURE/UNKNOWN and rule priorities; MuleSoft uses alert codes or
    success-notification counts and PASS/FAILURE/UNKNOWN.

14. **Is the General Dashboard just the MuleSoft dashboard renamed?**  
    No. It uses general incident/failure persistence and projects MuleSoft
    persisted records into a common table when that source is enabled.

15. **Is `checkpointEngine.ps1` part of Outlook processing?**  
    No. It evaluates a separate checkpoint-results structure and has its own
    tests/fixture.

16. **What does `emailParser.ps1` do?**  
    In the inspected tree it is empty. General field extraction is in
    `emailReader.ps1`; MuleSoft field extraction is in its evaluator.

## Outlook and identity

17. **What Outlook folder is used?**  
    `Connect-Outlook` calls `GetDefaultFolder(6)`, which is the default Inbox.

18. **What is a MailItem in this code?**  
    Outlook item class `43`; the batch reader skips other item classes.

19. **What is EntryID?**  
    A store-specific Outlook item identifier. It is only a fallback component
    for canonical identity.

20. **What is StoreID?**  
    The identifier of the Outlook store containing an item; combined with
    EntryID when InternetMessageId is unavailable.

21. **What is InternetMessageId?**  
    A message-level Internet identifier, read with a MAPI property tag and
    preferred for duplicate processing identity.

22. **How is a duplicate identified?**  
    `Get-EmailProcessingIdentifier` returns `InternetMessageId:<value>` or
    `StoreID:<value>|EntryID:<value>`. Processed state compares that canonical
    string.

23. **How is a fingerprint generated?**  
    SHA-256 over UTF-8 bytes of the canonical identifier, returned as hex. It
    is used for exact-target selection and review linkage, not as the stored
    canonical processed identifier.

24. **Why metadata-first processing?**  
    It allows received-time, duplicate, sender/source, and rule eligibility
    checks before accessing the body. It reduces unnecessary content reads.

25. **How does batching work?**  
    The reader snapshots the current `Items.Count`, sorts by ReceivedTime, and
    advances an offset in batches. `-Limit` is batch size, not total count.

26. **Is an Outlook snapshot transactional?**  
    No. Outlook COM does not provide a transactional Inbox snapshot; concurrent
    mailbox changes may affect item ordering/indexing.

27. **Does every body read verify a fingerprint?**  
    The persistent selected-email adapter does. The regular batch flow uses
    metadata eligibility before body access but does not use the same
    per-body fingerprint revalidation mechanism.

28. **How does the persistent getter work?**  
    A scriptblock closure captures the Outlook item, StoreID, and expected
    fingerprint. It invokes `Assert-PersistentEmailFingerprint` immediately
    before accessing the body property.

29. **What happens when Outlook disconnects?**  
    A cycle can fail; continuous mode records recovery status, clears the
    connection reference, and retries on a later interval. A dashboard scan
    records failure and retains its prior successful timestamp.

30. **What happens when body reading fails?**  
    The body reader wraps the underlying exception with safe context. The
    cycle increments processing errors and does not complete normal
    processed-state registration for that item.

## Classification and configuration

31. **How are sources selected?**  
    `Get-ApplicableMonitoringSource` considers enabled sources referenced by
    enabled rules and compares sender allowlists; a configured `any` mode skips
    the allowlist check.

32. **What happens when no source matches?**  
    No applicable rules are returned and the item is skipped before body
    access; it is not recorded as UNKNOWN just because it is unconfigured.

33. **What is configuration validation for?**  
    It checks schema shape, required/allowed properties, unique IDs, source
    references, fields, operators, outcomes, and regex validity before
    accepting a snapshot.

34. **How does precedence work?**  
    The classifier chooses the maximum priority among matching classification
    rules. If distinct outcomes tie at that maximum, it returns UNKNOWN.

35. **How are recovery phrases treated?**  
    A recovery group has its own higher priority than ordinary rules but
    returns UNKNOWN unless a higher-priority explicit final outcome matches.
    Recovery mention alone is not proof of final success.

36. **What is a detection-only rule?**  
    It reports a match without contributing a classification result. The BUG
    rule is detection-only and leaves overall classification UNKNOWN unless a
    separate classification rule matches.

37. **How does negation handling work?**  
    The literal condition matcher examines a bounded prefix for explicit
    negation phrases. It is not full natural-language analysis.

38. **How are HTTP codes extracted?**  
    Explicit labels such as HTTP Status Code, Status Code, Error Code, or
    Response Code are parsed. A valid HTTP status needs a three-digit value
    100–599 and a compatible label/category.

39. **Can an application-specific code like `CUSTOMER_SYNC_500` become HTTP 500?**  
    No. That identifier is not a valid three-digit HTTP status and does not
    alone imply HTTP failure.

40. **What does MuleSoft consider a failure?**  
    For configured application alerts, only listed error codes (`400` and
    `500` in current config) classify as failure. For success notifications,
    failed counts or inconsistent totals classify as failure.

41. **What does MuleSoft consider PASS?**  
    A configured success-notification subject with valid, consistent,
    nonzero counts where all records succeeded. PASS is not a general
    monitoring outcome.

42. **How are malformed/missing counts handled?**  
    They produce UNKNOWN rather than a guessed success or failure.

## Persistence and dashboards

43. **Where is processed state stored?**  
    `state/processedEmails.json`; local state contains canonical identifiers
    and legacy values.

44. **Where are failures persisted?**  
    General records are in date-partitioned `reports/failure-emails/*.jsonl`;
    incidents are under `reports/incidents/INC-*/`. MuleSoft dashboard state
    is separate.

45. **How are incident IDs created?**  
    The canonical email identifier is SHA-256 hashed and a shortened digest is
    prefixed with `INC-`.

46. **What does the General Dashboard use as its source of truth?**  
    Persisted failure-register records, incident snapshots, review state, and
    enabled MuleSoft dashboard state—not an in-memory test list.

47. **How is the seven-day window calculated?**  
    An inclusive interval from `Now.AddDays(-7)` through `Now`, compared with
    each record's ReceivedTime. ProcessedAt is displayed but not used for
    inclusion.

48. **Does the dashboard show only five records?**  
    No. The HTML report has no five-row cap; it uses all matching persisted
    records subject to the query's 50,000-record safety limit.

49. **What happens to an older reviewed failure?**  
    It leaves the active seven-day HTML view but its review record remains
    persisted.

50. **How does manual review reach disk?**  
    The browser posts to `/review`; the local host checks origin, content type,
    size, token, and IDs; a review handler locks and writes JSON state, then
    regenerates the report.

51. **Is reviewer identity authenticated?**  
    No. The reviewer name is user-entered local metadata. There is no corporate
    identity provider, role-based access, or audit principal verification.

52. **Does refresh reset review status?**  
    No. A scan updates the matching failure record while retaining review
    fields; dashboard regeneration joins persisted review state.

53. **Is the review timestamp stored in UTC?**  
    It is offset-aware ISO text. The general review action defaults to local
    `DateTimeOffset.Now` and serializes that offset; it is not normalized to
    UTC. The dashboard converts it to the configured display timezone.

54. **What happens if scan fails?**  
    The dashboard scan state shows Failed and an error, preserves the last
    successful scan timestamp and existing failure/review state, and may
    display those older records with a clear stale/error indicator.

55. **Does opening HTML on disk scan Outlook?**  
    No. Startup scanning occurs when the PowerShell dashboard launcher/server
    is started. A static HTML file by itself does not connect to Outlook.

56. **What are the two review-state files?**  
    General review is `state/generalFailureReviewState.json`; MuleSoft review
    is embedded in `state/muleSoftFailureDashboardState.json`.

## Security, operations, and future architecture

57. **How is concurrency controlled?**  
    The monitor uses a project-root-derived named mutex and lock file.
    Dashboard review/state updates use named mutexes. This is local process
    coordination, not distributed locking.

58. **Is the dashboard web service externally reachable?**  
    The actionable servers bind to `127.0.0.1`. They are intended for local
    browser actions and should remain local.

59. **What protects the local endpoints?**  
    Loopback binding, Origin/content-type/body-size checks, action tokens,
    identifier validation, no-store/security response headers, and HTML
    escaping. This is not a substitute for enterprise authentication.

60. **Does the system log the email body?**  
    Ordinary monitoring logs and dashboard output do not include the full
    body. Email-derived selected fields may be persisted; local files remain
    sensitive.

61. **Is AI part of the classification decision?**  
    Deterministic rules classify first. Optional local AI produces advice for
    configured UNKNOWN/failure cases and cannot override classification or
    take actions. It is disabled by default.

62. **Can Task Scheduler run this today?**  
    The repository provides a preview script only; it does not register a
    scheduled task. Unattended operation is not approved/established.

63. **How would it scale to multiple mailboxes?**  
    Not implemented. Future design would need explicit mailbox identity,
    per-mailbox permissions/configuration, distributed idempotency, central
    persistence, and concurrency controls.

64. **How could this integrate with MuleSoft?**  
    Current code evaluates MuleSoft notification emails; it does not call a
    MuleSoft API or alter MuleSoft workloads. An API integration would be a
    future, separately approved design.

65. **What would enterprise deployment require?**  
    Approved authentication and Outlook/Graph integration, central storage,
    retention and backup, managed secrets, reviewer identity/authorization,
    monitoring/alerting, availability targets, load tests, privacy review,
    deployment automation, and operational ownership.

66. **What is the main known dashboard gap?**  
    General Dashboard projection of MuleSoft records currently hardcodes
    ErrorCategory and ErrorDescription as Not captured. General records carry
    the extracted fields.

67. **What is the main timestamp gap?**  
    General review timestamps are preserved with a local offset, not
    normalized to UTC. The page renders configured local time.

68. **What is the strongest test evidence?**  
    Offline scripts include synthetic 1,000-email batching, duplicate scans,
    review persistence, seven-day filtering, body-read error retention, and
    isolated MuleSoft tests. They do not prove production mailbox accuracy.

69. **Does the MuleSoft-only dashboard expose correlation IDs?**  
    Yes. The current MuleSoft HTML renderer displays its extracted Correlation
    ID column. The General Dashboard omits it. This difference should be
    reviewed against the organization's privacy policy before sharing output.

70. **Can every row counted as pending necessarily be reviewed from the page?**  
    Normal persisted failures have a `Required` status and receive an action.
    In incomplete/historical data, the General Dashboard counts
    `Not captured` as pending but renders a button only for `Required`, so an
    edge-case row may count without an action.
