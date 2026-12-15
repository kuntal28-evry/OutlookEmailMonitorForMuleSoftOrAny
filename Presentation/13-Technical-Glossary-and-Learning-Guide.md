# Technical Glossary and Learning Guide

| Term | Simple definition | Why it is used here / practical example |
|---|---|---|
| PowerShell | Microsoft's command-line and scripting language. | Implements the monitor, rules, persistence, tests, and launch scripts. |
| Script | A `.ps1` file executed as a command. | `src/main.ps1` starts monitoring; `scripts/openGeneralFailureDashboard.ps1` starts the dashboard host. |
| Module file | A PowerShell script containing reusable functions. | `src/email/emailReader.ps1` defines batch/body helpers; files are dot-sourced into the caller's scope. |
| Function | A named block that performs work and can accept parameters. | `Invoke-MonitoringCycle` handles a monitoring cycle. |
| Parameter | An input to a script or function. | `-Limit 10` supplies batch size; `-TargetIdentifierSha256` selects one email. |
| `CmdletBinding` | An attribute that makes a function behave like an advanced PowerShell command. | Used for functions that benefit from standard common parameters and binding. |
| Variable | A named value, normally prefixed with `$`. | `$ProjectRoot` points to the repository; `$email` holds one proxy record. |
| Scope | The lifetime/visibility of a variable or function. | `$script:` stores module state; `$Global:` is used for the dashboard review cache. |
| Array | An ordered collection of values. | `@($batch.Emails)` safely handles one or many email objects. |
| Generic list | A typed .NET collection that can append efficiently. | `List[object]` collects batches, rows, and error summaries. |
| Hashtable | Key/value collection. | A map can associate a condition or field name with a value. |
| `PSCustomObject` | A simple object with named properties. | Email metadata can expose `EntryID`, `Subject`, `ReceivedTime`, and `Body`. |
| Pipeline | A way to pass command output into another command. | `Get-Content ... | ConvertFrom-Json` parses a local JSON file. |
| Scriptblock | Executable PowerShell code stored as a value. | `ScanAction` supports mocked scans; the persistent adapter stores deferred body getters. |
| Dot-sourcing | Loading a script's definitions into the current session scope. | `. $modulePath` makes module functions callable by `main.ps1`. |
| `try/catch/finally` | Structured exception handling with guaranteed cleanup. | `finally` releases mutexes, locks, or closes an HTTP listener. |
| Throw / exception | A terminating failure signal. | Invalid JSON, unmatched fingerprint, or missing reviewer name stops the unsafe action. |
| COM | Windows component-object interface used by applications. | `Outlook.Application` exposes Outlook through methods/properties. |
| Classic Outlook | The installed desktop Outlook client with COM automation. | The connector requires the configured interactive Outlook profile. |
| MAPI | Messaging API used by Outlook to access stores and properties. | The code obtains the namespace with `GetNamespace("MAPI")`. |
| Inbox | Outlook's default incoming-mail folder. | `GetDefaultFolder(6)` returns the default Inbox. |
| MailItem | Outlook object representing an email. | Class value `43` is accepted; other Outlook item types are skipped. |
| `EntryID` | Outlook's identifier for an item in a particular store. | Used with StoreID if InternetMessageId is unavailable. |
| `StoreID` | Identifier for the Outlook data store. | Prevents treating identical EntryIDs in different stores as the same item. |
| InternetMessageId | Email message identifier exposed by a MAPI property. | Preferred canonical identity for duplicate detection. |
| `ReceivedTime` | Time Outlook says the message was received. | Determines seven-day dashboard inclusion; not processing time. |
| Metadata-first | Read identifying/header data before reading the message body. | The monitor checks source, duplicate, and window before body access. |
| Deferred body getter | A function invoked later to retrieve body content. | Persistent processing verifies the selected fingerprint immediately before accessing `.Body`. |
| Closure | A scriptblock together with the variables it captured. | `GetNewClosure()` retains selected item, StoreID, and expected fingerprint. |
| Fingerprint | Compact digest derived from stable identity. | SHA-256 identifies the exact selected email without placing its raw ID in a URL. |
| SHA-256 | A cryptographic one-way hash algorithm. | Hashes canonical email identifiers to 64 hexadecimal characters. |
| Deduplication | Preventing the same logical item from being processed repeatedly. | Processed state checks InternetMessageId or StoreID+EntryID before body access. |
| Batch | A subset of a larger collection processed at a time. | `-Limit 10` reads ten items per batch, then the cycle continues. |
| Snapshot | A captured view/count of a collection at one time. | Reader captures Inbox item count; it is not a transactionally frozen Outlook view. |
| Allowlist | Explicit set of accepted senders. | CustomerSync and BUG sources use configured address allowlists. |
| Rule condition | A configured test against a source field. | `body.fields.ErrorCodeCategory equals Client Error` can match an HTTP failure. |
| Operator | Comparison method used in a rule. | `containsIgnoringNegation`, `equals`, `in`, `exists`, and regex are supported. |
| Rule priority | Number used to decide which matched classification rules take precedence. | Priority 300 final status outranks priority 100 ordinary failure/success. |
| Negation-aware matching | Avoiding a phrase match when nearby text explicitly negates it. | “Job did not fail” should not match a simple `Job failed` literal. |
| Classification | Assigning an outcome based on configured evidence. | CustomerSync general outcome is SUCCESS, FAILURE, or UNKNOWN. |
| `UNKNOWN` | Insufficient or conflicting evidence for a firm result. | A recovery mention without final status remains UNKNOWN. |
| Detection-only rule | A rule that records a signal without assigning a classification. | BUG subject detection alone does not classify the email as FAILURE. |
| HTTP status code | Numeric HTTP response status such as 400 or 500. | Extracted labels/categories feed the configured CustomerSync failure rule. |
| Application error code | Application-defined identifier that may not be HTTP. | `CUSTOMER_SYNC_500` is not assumed to be HTTP 500. |
| MuleSoft evaluator | Separate parser/classifier for configured MuleSoft email types. | Alert codes 400/500 and success-notification counts have separate logic. |
| JSON | Structured text format for objects and arrays. | Configuration, review state, processed IDs, and incident snapshots. |
| JSONL | JSON Lines: one JSON record per line. | Append-only monitoring logs and date-partitioned failure records. |
| Persistence | Keeping data on disk beyond the current process. | Review state survives dashboard regeneration/restart because it is stored in JSON. |
| Atomic write | Write a complete temporary file, then replace the target as one operation. | Review/scan state and dashboard HTML avoid exposing a partially written document. |
| Backup/recovery | Keeping or using a prior file if replacement fails. | Replacement helper creates a temporary backup while atomically changing state. |
| Incident | A durable record describing a confirmed failure. | `INC-<digest>` reference groups snapshots for one reliable email identity. |
| Incident lifecycle | Operational state separate from whether it has been reviewed. | A report can preserve lifecycle and human review independently. |
| Re-evaluation | Explicitly running classification again for one prior email. | Requires exact fingerprint, `-Reevaluate`, and a reason; creates an audit entry. |
| Audit history | Records describing what was re-evaluated and why. | Re-evaluation events are stored under `reports/email-reevaluations/`. |
| Review state | Whether a human has reviewed a failure and by whom/when. | General and MuleSoft review records are stored in separate state structures. |
| ISO-8601 timestamp | Standard date/time representation with optional offset. | `ToString("o")` preserves fractional time and `Z` or `+/-HH:mm`. |
| UTC | Coordinated Universal Time, a common zero-offset reference. | Some logs use UTC; General review actions currently store their local offset instead of normalizing to UTC. |
| Timezone offset | Difference from UTC at a particular instant. | `-07:00` or `+01:00` lets a timestamp preserve its local instant. |
| HTML | Markup used to render the browser report. | `general-failure-dashboard.html` contains the persisted failure table. |
| HTML escaping | Replacing special characters so data renders as text rather than markup. | Email-derived `<` and `&` are escaped before inclusion in dashboard cells. |
| HTTP | Request/response protocol used by the local dashboard action host. | Browser sends `POST /review` or `POST /scan`. |
| `HttpListener` | .NET class for a local HTTP server. | Dashboard server listens on `http://127.0.0.1:<port>/`. |
| Localhost / loopback | Address that refers to the same computer. | `127.0.0.1` keeps the actionable dashboard service local. |
| Origin validation | Checking which web origin initiated a browser request. | The action handler accepts requests only from its own dashboard origin. |
| Action token | Random value required to authorize a local form action. | Server-generated token is included in the served page and compared on POST. |
| Mutex | Operating-system synchronization primitive. | Prevents concurrent monitor or review writes within the same machine scope. |
| Heartbeat | Periodic/current process-status record. | `state/health.json` records runtime state and last successful polling cycle. |
| COM proxy lifetime | Period during which a live COM-backed object can be accessed. | Persistent body closures retain a selected Outlook item until invoked. |
| Synthetic fixture | Test-only sample data that does not represent a live mailbox. | `tests/fixtures/muleSoftEmails.json` contains synthetic alert/count examples. |
| Mock | Test object that imitates an external dependency. | Outlook-like test objects expose metadata/body getters without Outlook. |
| Regression test | Test that catches previously fixed behavior breaking again. | Duplicate scan/review persistence tests protect established behavior. |
| Task Scheduler preview | Printed proposed scheduled-task configuration. | `previewScheduledTask.ps1` does not register or start a task. |
| Ollama | Local model-serving application used by optional AI code. | AI config is disabled by default; local model output is advisory only. |
| Security boundary | Point where input or control crosses components. | Outlook COM, local files, browser HTTP actions, and optional AI endpoint are separate boundaries. |
