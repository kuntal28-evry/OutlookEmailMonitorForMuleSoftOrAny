# Complete Solution Architecture

## 1. Architecture overview

OutlookEmailMonitor is a local Windows PowerShell application. The general
monitor connects to the default Classic Outlook Inbox through COM, loads
validated JSON source/rule configuration, reads message metadata in batches,
and reads bodies only for eligible messages. It classifies and persists local
records. A separate MuleSoft evaluator consumes its own JSON configuration
and is called by separate validation/reporting workflows; the General
Dashboard can project persisted MuleSoft dashboard records when that source is
enabled.

There are no project database, Graph API, or remote dashboard services. The
general actionable dashboard uses a loopback-only `HttpListener` for browser
actions. The Windows Forms operational dashboard is a different local-file
view.

## 2. High-level architecture

```mermaid
flowchart LR
    User[Operator / reviewer]
    Config[config/*.json]
    Outlook[Classic Outlook COM<br/>default Inbox]
    Monitor[src/main.ps1<br/>monitoring cycle]
    General[General rules and classifier]
    Mule[MuleSoft evaluator]
    Files[(Local state, logs,<br/>reports and review history)]
    GeneralDash[General Failure Dashboard<br/>HTML + loopback actions]
    MuleDash[MuleSoft dashboard<br/>separate state and HTML]
    WinForms[Operational WinForms dashboard<br/>local files]

    Config --> Monitor
    Monitor -->|read-only COM requests| Outlook
    Outlook -->|item metadata and body values| Monitor
    Monitor --> General
    Monitor --> Mule
    General --> Files
    Mule --> Files
    Files --> GeneralDash
    Files --> MuleDash
    Files --> WinForms
    User --> GeneralDash
    User --> MuleDash
    User --> WinForms
```

### Diagram walkthrough

1. Configuration defines source eligibility, classification rules, optional
   features, and evaluator behavior.
2. The general monitoring entry point calls the read-only Outlook connector.
3. General classification and MuleSoft evaluation remain different
   components, with different configuration and result models.
4. Results and action state are local files. The browser reads generated HTML;
   review/scan actions are posted to a loopback listener.
5. The WinForms operational dashboard summarizes local records and does not
   serve HTTP.

## 3. Detailed component architecture

```mermaid
flowchart TB
    Entry[src/main.ps1<br/>Start-OutlookEmailMonitor]
    Cycle[Invoke-MonitoringCycle]
    Conn[src/outlook/outlookConnector.ps1<br/>Connect-Outlook]
    Reader[src/email/emailReader.ps1<br/>snapshot, batch, metadata/body]
    Loader[src/engine/configurationLoader.ps1<br/>schema validation]
    RuleLoad[src/engine/ruleEngine.ps1<br/>source and rule selection]
    Class[src/engine/classifier.ps1<br/>condition evaluation]
    Dedup[src/engine/deduplication.ps1<br/>identifier + processed state]
    Persistent[src/engine/persistentSingleEmail.ps1<br/>single exact-target adapter]
    Tracking[src/reporting/failureEmailTracking.ps1<br/>failure register]
    Incident[src/reporting/incidentReporting.ps1<br/>incidents, general dashboard]
    Scan[src/reporting/generalFailureDashboardScan.ps1<br/>startup / refresh scan state]
    MuleEval[src/email/muleSoftEmailEvaluator.ps1]
    MuleDash[src/reporting/muleSoftFailureDashboard.ps1]
    Actions[src/actions/*.ps1<br/>local notification / flag preview]
    Runtime[src/runtime/execution.ps1<br/>mutex, lock, heartbeat]

    Entry --> Conn
    Entry --> Loader --> RuleLoad
    Entry --> Cycle
    Cycle --> Reader
    Cycle --> RuleLoad
    Cycle --> Dedup
    Cycle --> Class
    Cycle --> Actions
    Entry --> Runtime
    Cycle --> Tracking --> Incident
    Cycle --> Incident
    Entry --> MuleDash
    MuleDash --> MuleEval
    Persistent --> Reader
    Persistent --> Dedup
    Scan --> Cycle
    Scan --> MuleDash
```

The diagram shows logical dependencies, not that every file is dot-sourced by
every entry point. `persistentSingleEmail.ps1` is invoked through the
persistent-processing script. `checkpointEngine.ps1` and the empty
`emailParser.ps1` are not part of this active Outlook email path.

## 4. Email processing sequence

```mermaid
sequenceDiagram
    participant U as User / launcher
    participant M as Invoke-MonitoringCycle
    participant O as Classic Outlook COM
    participant R as Email reader
    participant D as Deduplication
    participant C as Source/rule classifier
    participant P as Local persistence
    U->>M: Start one-time, continuous, or dashboard scan
    M->>O: Connect / use default Inbox
    M->>R: Capture sorted item snapshot
    loop Each configured batch and item
        R->>O: Read item class and metadata
        R-->>M: Metadata-only proxy and original item reference
        M->>M: Apply ReceivedTime range where requested
        M->>D: Build canonical identifier / check processed state
        M->>C: Match configured source and rules
        alt eligible and not duplicate
            M->>R: Read body only now
            R->>O: Access Body / BodyFormat
            R-->>M: Body content in memory
            M->>C: Extract fields and classify
            M->>P: Persist failure/incidents/logs and processed state
        else duplicate, unconfigured, or out of window
            M->>M: Skip body read
        end
    end
```

The regular monitor's metadata-first gate is visible in
[Get-OutlookEmailBatch](../src/email/emailReader.ps1#L34) and
[Invoke-MonitoringCycle](../src/main.ps1#L189). The separately selected-email
path adds immediate fingerprint revalidation before its deferred getter reads
the body; that stricter path is described in
[the email deep dive](./04-Outlook-and-Email-Processing.md).

## 5. Failure-classification flow

```mermaid
flowchart TD
    Metadata[Inbox metadata]
    Path{Evaluation path}
    Duplicate{Already processed?}
    Source{Configured general<br/>source and rules?}
    Body[Read eligible body]
    Extract[Extract explicitly labelled fields]
    Rules[Evaluate configured general rules]
    Priority[Keep highest matching priority]
    Outcome{One outcome or conflict?}
    Result{Winning outcome}
    Success[SUCCESS]
    Failure[FAILURE]
    Unknown[UNKNOWN]
    Skip[Skip before body access]
    MuleCandidate{MuleSoft subject and<br/>TEST guard pass?}
    MuleBody[Read selected MuleSoft body]
    MuleEval[Separate evaluator:<br/>alert codes / record counts]
    Persist[Persist according to path/outcome]

    Metadata --> Path
    Path -->|General| Duplicate
    Duplicate -->|Yes| Skip
    Duplicate -->|No| Source
    Source -->|No| Skip
    Source -->|Yes| Body
    Body --> Extract --> Rules --> Priority --> Outcome
    Outcome -->|No matching classification rule| Unknown
    Outcome -->|Conflicting highest outcomes| Unknown
    Outcome -->|One outcome| Result
    Result -->|SUCCESS| Success
    Result -->|FAILURE| Failure
    Result -->|UNKNOWN| Unknown
    Path -->|MuleSoft recent evaluator| MuleCandidate
    MuleCandidate -->|No| Skip
    MuleCandidate -->|Yes| MuleBody --> MuleEval
    Success --> Persist
    Failure --> Persist
    Unknown --> Persist
    MuleEval --> Persist
```

General rules use `SUCCESS`, `FAILURE`, and `UNKNOWN`. The MuleSoft-specific
evaluator uses `PASS`, `FAILURE`, and `UNKNOWN`; `PASS` is not a general
monitoring rule outcome. A numeric/application-specific identifier alone is
not enough to create a general failure unless an enabled configured rule
matches. See [classification details](./05-Configuration-and-Classification-Engine.md).

## 6. Persistence and review workflow

```mermaid
flowchart LR
    Email[Eligible message]
    Identifier[InternetMessageId<br/>or StoreID + EntryID]
    Processed[(state/processedEmails.json)]
    Failure[(reports/failure-emails/*.jsonl)]
    Incident[(reports/incidents/INC-*/)]
    Review[(state/generalFailureReviewState.json)]
    HTML[reports/general-failure-dashboard.html]
    Browser[Browser on 127.0.0.1]
    Handler[POST /review]
    Token[Origin / JSON-size / token<br/>and payload checks]
    Save[Atomic review-state write<br/>and incident snapshot]

    Email --> Identifier --> Processed
    Email -->|confirmed failure| Failure
    Email -->|confirmed failure| Incident
    Failure --> HTML
    Incident --> HTML
    Review --> HTML
    Browser --> Handler --> Token --> Save
    Save --> Review
    Save --> Incident
    Save --> HTML
```

The general review record stores an incident reference, the original email
fingerprint, received time when available, reviewer, review status, and an
offset-aware review timestamp. A reviewed record is not reset by repeated
monitoring. MuleSoft review records are persisted separately in
`state/muleSoftFailureDashboardState.json`.

## 7. Dashboard generation workflow

```mermaid
sequenceDiagram
    participant B as Browser / launcher
    participant S as General dashboard server
    participant Scan as General Inbox scanner
    participant Outlook as Outlook COM
    participant Store as Local persisted records
    participant HTML as HTML renderer
    B->>S: Launch openGeneralFailureDashboard.ps1
    S->>Scan: Startup scan
    Scan->>Outlook: Scan configured default Inbox in batches
    Scan->>Store: Persist confirmed results and scan status
    S->>Store: Read failure register, incidents, reviews, MuleSoft state
    S->>HTML: Apply ReceivedTime window and render
    HTML-->>B: Open 127.0.0.1 page
    B->>S: POST /scan (Refresh / Scan Inbox)
    S->>Scan: Run another scan
    Scan->>Store: Keep last-success time on failure; persist new state
    S->>HTML: Regenerate and return status
    B->>S: POST /review
    S->>Store: Validate then atomically persist review
    S->>HTML: Regenerate from persisted records
```

On a failed scan, the old persisted records remain, the last successful scan
timestamp is retained, and a failure status/message is shown. See
[dashboard behavior](./07-Dashboard-and-Reporting.md).

## 8. Outlook-to-dashboard end-to-end data flow

```mermaid
flowchart TD
    Start[Open general dashboard or run monitor]
    Connect[Connect-Outlook via Classic Outlook COM]
    Snapshot[Default Inbox item snapshot]
    Meta[Class / EntryID / StoreID / InternetMessageId / sender / subject / ReceivedTime]
    Gate[Window + source / sender + dedup checks]
    Body[Eligible body read]
    Fields[Explicit error/application fields]
    Class[Configured general classification]
    Outcomes{Outcome}
    Success[Log and processed-state path]
    Unknown[Log/review as UNKNOWN; not a failure]
    Fail[Failure register + incident snapshot]
    Mule[Optional separate MuleSoft recent scan]
    Persist[(Local files)]
    Window[Dashboard ReceivedTime window]
    Review[Reviewer action persisted]

    Start --> Connect --> Snapshot --> Meta --> Gate
    Gate -->|skip| Persist
    Gate -->|eligible| Body --> Fields --> Class --> Outcomes
    Outcomes -->|SUCCESS| Success --> Persist
    Outcomes -->|UNKNOWN| Unknown --> Persist
    Outcomes -->|FAILURE| Fail --> Persist
    Connect --> Mule --> Persist
    Persist --> Window --> Review
```

This is a logical outcome flow; the exact file writes and ordering are
described in the source walkthrough and persistence chapter. The General
Dashboard is generated from persisted records rather than transient
classification objects.

## 9. Integration and trust boundaries

- **Outlook:** local COM automation, default Inbox, interactive logged-on
  profile. No Microsoft Graph integration is present.
- **Configuration:** JSON loaded from the project `config/` directory.
  V2 schema validation rejects unknown or malformed fields.
- **Local persistence:** JSON, JSONL, CSV, and HTML files under `state/`,
  `logs/`, and `reports/`.
- **Browser actions:** HTTP listener bound to `127.0.0.1`, not a LAN interface.
  It validates the request origin, content type, size, action token, and
  identifier fields.
- **Optional AI:** local Ollama endpoint only, disabled by default; advisory
  output does not replace deterministic classification.

## 10. Error-handling architecture

The code uses explicit exceptions for invalid configuration/state, failed
Outlook connection, incomplete scan, persistence failures, and bad review
requests. `Invoke-MonitoringCycle` handles individual-item errors so safe later
items can continue; continuous monitoring catches recoverable cycle errors,
records status, and retries on a later interval. General dashboard scan state
separates the last attempt from the last successful scan. HTML and state writes
use a temporary file and atomic move/replacement pattern where implemented.

An exception may be wrapped with a safe message and inner exception. The
monitoring diagnostic reports the underlying type and HRESULT when available
without writing body content. For this reason, a displayed scan failure must
not be described as a successful refresh.

## 11. Documented design rationale versus inference

- **Documented/explicit:** Classic Outlook COM and a read-only integrated
  workflow; `InternetMessageId` preferred with `StoreID + EntryID` fallback;
  no automatic send/modify operation; default-disabled AI; local loopback
  service.
- **Implementation-derived:** atomic replacement reduces the chance of
  exposing partially written JSON/HTML; configuration validation and
  metadata-first gates reduce accidental processing and body reads.
- **Not established:** why PowerShell/COM was originally selected, enterprise
  availability design, measured business benefit, scale limits beyond local
  test coverage, or production suitability.
