# Configuration and Classification Engine

## 1. Active configuration path

The active general monitor loads:

- `config/email-sources.json` — enabled source definitions, sender matching,
  folders, and source/application labels.
- `config/email-rules.json` — fields, email types, conditions, outcome,
  priority, and classification group.

`Get-GeneralMonitoringConfiguration` in
[src/engine/ruleEngine.ps1](../src/engine/ruleEngine.ps1#L242) calls
`Import-EmailMonitorConfiguration`. The loader checks required/allowed
properties, JSON types, unique IDs, source references, rule fields, operators,
regex validity/timeouts, and allowed outcomes before accepting the candidate.
An invalid replacement does not replace the previous valid active snapshot.

`config/senders.json` and `config/rules.json` are legacy inputs consumed by
`Get-MonitoringConfiguration` and the legacy classifier shape. The main
monitoring entry point uses the V2 pair above, not those legacy files.

## 2. Source eligibility

`Get-ApplicableMonitoringSource` in `ruleEngine.ps1` selects enabled sources
referenced by enabled rules. Allowlist mode compares configured sender
addresses case-insensitively. A source configured with `senderMatch.mode =
"any"` does not check the sender list; this is explicitly used for the
MuleSoft source. Multiple matching sources are rejected as a configuration
ambiguity. No matching source means no applicable rules and the item is
skipped before body access.

Current source IDs are:

| Source ID | Match mode | What it means |
|---|---|---|
| `customer-sync` | `allowlist` | Configured CustomerSync sender path. |
| `bug-mail` | `allowlist` | Detection-only BUG subject path. |
| `mulesoft` | `any` | Broad source matching configured for a separate, test-gated evaluator path. |

The configured sender values are intentionally not reproduced in this
document. Review them locally before any approved live run.

The source schema contains folder descriptors and the loader validates their
shape. The active connector and scan paths shown here start from the default
Inbox; the inspected general reader does not traverse arbitrary folders or
apply a per-item folder selector. Treat non-default folder behavior as
unverified rather than assuming that a configured folder descriptor creates a
folder scan.

## 3. Rule condition language

Rules refer to fields such as `subject`, `email.content`, `body.text`,
`sender.address`, `source.id`, and extracted fields such as
`body.fields.ErrorCodeCategory`. Conditions can be combined with `all` or
`any`. Supported operators include exact/string tests, regex with a bounded
timeout, numeric comparisons, `exists`, `notExists`, `in`, and
`equalsField`. Unknown operators and invalid field references are rejected
during configuration validation.

The operator `containsIgnoringNegation` searches literal text while avoiding a
match whose nearby prefix contains a configured negation such as “not” or
“did not”. This is a local rule helper, not a natural-language understanding
system.

## 4. Actual configured rules

The current V2 rule IDs and precedence groups are:

| Rule ID | Source | Priority / group | Outcome | Purpose |
|---|---|---:|---|---|
| `bug-subject-detection` | `bug-mail` | 100 / detection | `UNKNOWN` | Reports BUG subject detection without turning it into a failure. |
| `customer-sync-ordinary-failure` | `customer-sync` | 100 / ordinary | `FAILURE` | Matches configured execution/job/retry/database failure phrases. |
| `customer-sync-ordinary-success` | `customer-sync` | 100 / ordinary | `SUCCESS` | Matches configured explicit success phrases. |
| `customer-sync-http-status-failure` | `customer-sync` | 100 / ordinary | `FAILURE` | Matches extracted HTTP `Client Error` or `Server Error` categories. |
| `customer-sync-recovery` | `customer-sync` | 200 / recovery | `UNKNOWN` | Records retry/recovery evidence without assuming final success. |
| `customer-sync-final-success` | `customer-sync` | 300 / final | `SUCCESS` | Matches configured final success labels. |
| `customer-sync-final-failure` | `customer-sync` | 300 / final | `FAILURE` | Matches configured final failed labels. |
| `customer-sync-explicit-failure-status` | `customer-sync` | 300 / final | `FAILURE` | Matches configured extracted status values. |
| `customer-sync-explicit-success-status` | `customer-sync` | 300 / final | `SUCCESS` | Matches configured extracted status values. |

The BUG rule is `type: detection`; detection results are separate from
classification results and do not themselves classify a message as failure.

## 5. Priority and classification

`Get-ConfiguredEmailClassification` evaluates all enabled rules and takes the
maximum priority among matched **classification** rules. One distinct outcome
at that priority determines the result. If the highest priority contains
conflicting outcomes, the result is `UNKNOWN`. A recovery-group match is
intentionally reported as `UNKNOWN` because the message does not prove a
final outcome. A detection-only match with no classification match also
leaves the status `UNKNOWN`.

| Result | Meaning |
|---|---|
| `SUCCESS` | A configured success outcome won at the highest matched priority. |
| `FAILURE` | A configured failure outcome won at the highest matched priority. |
| `UNKNOWN` | No classification rule matched, highest-priority outcomes conflict, or the result describes recovery without final status. |

The rule engine's three-valued result avoids forcing incomplete/conflicting
evidence into success or failure.

## 6. General error fields and HTTP code behavior

`Get-GeneralEmailExtractedFields` in
[src/email/emailReader.ps1](../src/email/emailReader.ps1#L199) extracts only
explicitly labelled fields (with configured label aliases), including
Application, Environment, Job Name, Flow Name, Status, Error Code, Error
Message, and Error Description. Numeric values remain strings. A code is
classified as a valid HTTP status only when the field label and a three-digit
value in the HTTP range support that interpretation. An application-specific
identifier is not promoted into an HTTP failure simply because it contains
digits.

The active CustomerSync rule treats extracted HTTP category `Client Error` or
`Server Error` as a failure. That means 400–499 and 500–599 statuses can match
the configured general rule when extracted as HTTP codes. A code alone does
not override higher-priority explicit final status, nor does an application
identifier alone imply failure. See the focused tests in
`tests/testCustomerSyncErrorClassification.ps1`.

## 7. MuleSoft-specific evaluation is separate

`src/email/muleSoftEmailEvaluator.ps1` selects either a configured application
alert or success notification from the subject, then extracts configured
labels from the body. It does not reuse the general rule-priority evaluator.

- Application alerts classify as `FAILURE` only when the extracted valid
  Error Code is in the configured list. The current list is `400` and `500`.
  A valid but unlisted code does not become `PASS`.
- Success notifications validate nonnegative integer record counts. Failed
  records or inconsistent totals are `FAILURE`; all nonzero records
  consistently successful is `PASS`; missing/invalid count evidence is
  `UNKNOWN`; zero/zero/zero is configured as `UNKNOWN`.
- `CorrelationId` can be extracted for the MuleSoft evaluation/reporting
  record. Privacy policy determines whether it may be displayed; the General
  Dashboard does not expose it.
- The candidate reader checks `[TEST]` immediately before body evaluation.

The general classifier uses `SUCCESS`, not `PASS`; configuration validation
rejects a general rule using `PASS`.

## 8. Adding a source or rule

No application code change is needed for a supported source/rule shape:

1. Back up the two V2 config files.
2. Add a unique source ID with an allowed sender-match mode and valid folder
   structure to `email-sources.json`.
3. Add one or more rules referencing that source ID to `email-rules.json`.
4. Use only a documented field/operator/outcome and an intentional priority
   group (`ordinary`, `recovery`, `final`, or `detection`).
5. Keep allowlists narrow; do not copy private sender values into shared docs.
6. Run `tests/testEmailConfiguration.ps1`,
   `tests/testConfigurationDrivenMonitoring.ps1`, relevant classification
   tests, and the offline regression suite with synthetic data.
7. For a live mailbox, seek approval and test in a controlled profile first.

The loader rejects unknown schema properties instead of executing arbitrary
configuration content. A source with no enabled classification rules is not
classified merely because it matches a sender.

## 9. References

- [config/email-sources.json](../config/email-sources.json)
- [config/email-rules.json](../config/email-rules.json)
- [config/muleSoftEmailEvaluation.json](../config/muleSoftEmailEvaluation.json)
- [src/engine/configurationLoader.ps1](../src/engine/configurationLoader.ps1)
- [src/engine/ruleEngine.ps1](../src/engine/ruleEngine.ps1)
- [src/engine/classifier.ps1](../src/engine/classifier.ps1)
- [src/email/emailReader.ps1](../src/email/emailReader.ps1)
- [src/email/muleSoftEmailEvaluator.ps1](../src/email/muleSoftEmailEvaluator.ps1)
