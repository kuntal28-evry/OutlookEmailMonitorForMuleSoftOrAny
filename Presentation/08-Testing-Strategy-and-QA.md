# Testing Strategy and Quality Assurance

## 1. Test architecture

The repository contains **35 `tests/test*.ps1` scripts**. Tests use synthetic
email objects, mocked Outlook-like collections, temporary project roots, and
sentinel files. The test scripts invoke PowerShell functions directly or
exercise a workflow using in-memory fakes. This is an offline test design;
the current documentation task did not run any test or connect to Outlook.

The tests are plain PowerShell scripts rather than a single external test
framework. Many use local assertion helpers and print a `PASS:` message for a
named behavior. `README.md` documents running the scripts in separate
PowerShell processes.

## 2. Test group inventory

| Area | Test scripts | Main purpose evidenced by test names/content |
|---|---|---|
| Reader / batching / bulk processing | [testEmailReader.ps1](../tests/testEmailReader.ps1), [testBulkMonitoring.ps1](../tests/testBulkMonitoring.ps1), [testBacklogProcessing.ps1](../tests/testBacklogProcessing.ps1) | Metadata-first behavior, batching/pagination, ReceivedTime boundaries, body access counts, large synthetic snapshots, continued processing after item errors. |
| General classification and rules | [testClassification.ps1](../tests/testClassification.ps1), [testClassifier.ps1](../tests/testClassifier.ps1), [testRuleEngine.ps1](../tests/testRuleEngine.ps1), [testCustomerSyncErrorClassification.ps1](../tests/testCustomerSyncErrorClassification.ps1) | Outcomes, precedence, negation, HTTP versus application codes, recovery and conflicting final statuses. |
| Sources and configuration | [testEmailConfiguration.ps1](../tests/testEmailConfiguration.ps1), [testConfigurationDrivenMonitoring.ps1](../tests/testConfigurationDrivenMonitoring.ps1) | Schema validation, duplicate IDs, source overlap, invalid operators, snapshot preservation, allowlist and no-body-read cases. |
| Identity and persistent processing | [testDeduplication.ps1](../tests/testDeduplication.ps1), [testPersistentSingleEmailProcessing.ps1](../tests/testPersistentSingleEmailProcessing.ps1), [testSingleEmailValidation.ps1](../tests/testSingleEmailValidation.ps1), [testMuleSoftInboxValidation.ps1](../tests/testMuleSoftInboxValidation.ps1) | Canonical identifiers, exact fingerprint selection, closure/body access, re-evaluation/audit, scratch isolation, and Outlook-like mocks. |
| End-to-end and continuous execution | [testEndToEnd.ps1](../tests/testEndToEnd.ps1), [testContinuousMonitoring.ps1](../tests/testContinuousMonitoring.ps1), [testDeploymentReadiness.ps1](../tests/testDeploymentReadiness.ps1) | Synthetic monitoring cycles, recovery/restart, no Outlook mutation, continuous retries, operational readiness gates. |
| Failure records and incidents | [testFailureEmailTracking.ps1](../tests/testFailureEmailTracking.ps1), [testIncidentReporting.ps1](../tests/testIncidentReporting.ps1), [testLogger.ps1](../tests/testLogger.ps1), [testErrorHandling.ps1](../tests/testErrorHandling.ps1) | JSONL persistence, duplicate prevention, privacy, pagination, timestamp handling, incident exports, malformed data and errors. |
| General dashboards and review | [testDashboard.ps1](../tests/testDashboard.ps1), [testGeneralFailureDashboardStartup.ps1](../tests/testGeneralFailureDashboardStartup.ps1), [testGeneralFailureHtmlReport.ps1](../tests/testGeneralFailureHtmlReport.ps1) | Local dashboard summary, startup scan, HTML columns/escaping, seven-day ReceivedTime window, scan error handling, review persistence and counts. |
| MuleSoft evaluator and reporting | [testMuleSoftEmailEvaluator.ps1](../tests/testMuleSoftEmailEvaluator.ps1), [testMuleSoftEvaluationReporting.ps1](../tests/testMuleSoftEvaluationReporting.ps1), [testMuleSoftFailureReader.ps1](../tests/testMuleSoftFailureReader.ps1), [testMuleSoftFailureDashboard.ps1](../tests/testMuleSoftFailureDashboard.ps1) | Alert code and count classification, extraction, test-candidate filtering, persistence, deduplication, seven-day view and review. |
| Notifications / optional AI | [testNotification.ps1](../tests/testNotification.ps1), [testNotificationHistory.ps1](../tests/testNotificationHistory.ps1), [testOllamaAI.ps1](../tests/testOllamaAI.ps1), [testFailureAnalysis.ps1](../tests/testFailureAnalysis.ps1), [testFailurePatterns.ps1](../tests/testFailurePatterns.ps1) | Local notification history, no email sending, optional model outage handling, output validation, human-review requirement, pattern privacy. |
| Flagging / legacy checkpoint / daily reporting | [testFlagEmail.ps1](../tests/testFlagEmail.ps1), [testCheckpointEngine.ps1](../tests/testCheckpointEngine.ps1), [testReporting.ps1](../tests/testReporting.ps1) | Preview versus explicit flag operation, isolated checkpoint rules, local daily reports. |

## 3. Requirements-to-test traceability

| Requirement | Primary test evidence | What to verify |
|---|---|---|
| Only configured sources proceed to body read | `testConfigurationDrivenMonitoring.ps1`, `testEmailReader.ps1` | Unmatched sender is filtered before body access. |
| Batch processing covers more than five messages | `testBulkMonitoring.ps1` | 1,000-email snapshot is processed across batches. |
| Duplicate scan does not reread or re-add failures | `testBulkMonitoring.ps1`, `testDeduplication.ps1`, `testFailureEmailTracking.ps1` | Duplicate state and failure register remain stable. |
| FAILURE/SUCCESS/UNKNOWN and precedence remain deterministic | `testCustomerSyncErrorClassification.ps1`, `testClassifier.ps1`, `testRuleEngine.ps1` | HTTP code category, application identifier distinction, recovery and tie conflicts. |
| Exact single-email fingerprint prevents wrong body read | `testPersistentSingleEmailProcessing.ps1`, `testSingleEmailValidation.ps1` | Match/mismatch and deferred body access behavior. |
| Re-evaluation is explicit and audited | `testPersistentSingleEmailProcessing.ps1`, `testSingleEmailValidation.ps1` | Reason/fingerprint requirements and prior processing guard. |
| Failure fields persist and survive reload | `testFailureEmailTracking.ps1`, `testIncidentReporting.ps1` | Labelled fields, received/processed times, no body/address leakage. |
| General dashboard uses ReceivedTime and more than five rows | `testGeneralFailureHtmlReport.ps1`, `testBulkMonitoring.ps1` | Rolling range, all matching rows, generated output. |
| Review is persistent/idempotent across scans | `testGeneralFailureHtmlReport.ps1`, `testBulkMonitoring.ps1`, `testMuleSoftFailureDashboard.ps1` | Saved reviewer/status/time survive repeated scans/report generation. |
| Dashboard startup and manual scan work | `testGeneralFailureDashboardStartup.ps1`, `testGeneralFailureHtmlReport.ps1` | Startup scan action and scan-button route behavior. |
| Scan/body failure does not corrupt previous records | `testBulkMonitoring.ps1`, `testGeneralFailureDashboardStartup.ps1` | Last-success timestamp and persisted record preservation. |
| MuleSoft TEST-only isolation remains | `testMuleSoftFailureReader.ps1`, `testMuleSoftInboxValidation.ps1` | Discovery is metadata-first and only selected `[TEST]` body is evaluated. |
| HTML and local data privacy | `testDashboard.ps1`, `testEndToEnd.ps1`, `testMuleSoftFailureDashboard.ps1` | Email bodies, addresses, tokens, and raw identifiers excluded/escaped. |
| No Outlook message mutation in integrated path | `testEndToEnd.ps1`, `testFlagEmail.ps1` | Synthetic messages remain unchanged; explicit mutation path is isolated. |
| Legacy checkpoint logic is independent | `testCheckpointEngine.ps1` | Configured checkpoint result matching, not email classification. |

## 4. Test execution command

The repository's `README.md` gives this pattern for the complete offline
regression suite (run from project root):

```powershell
$failedTests = [System.Collections.Generic.List[string]]::new()
Get-ChildItem ".\tests\test*.ps1" -File | Sort-Object Name | ForEach-Object {
    Write-Host "`n=== $($_.Name) ==="
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $_.FullName
    if ($LASTEXITCODE -ne 0) {
        $failedTests.Add($_.Name)
    }
}
if ($failedTests.Count -gt 0) {
    throw ("Failed test scripts: " + ($failedTests -join ", "))
}
Write-Host "All test scripts passed."
```

For a focused test, use its existing script, for example:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\tests\testGeneralFailureHtmlReport.ps1"
```

No new test runner or package is required.

## 5. Recorded results and limits of evidence

- Earlier task/session evidence recorded **35/35 offline regression scripts
  passing** before the later dashboard local-time formatting change.
- The focused General Failure HTML test was subsequently recorded as **17/17
  passing** after that formatting change.
- The complete offline regression suite was **not rerun after** the later
  formatting-only change for the documentation task.
- No tests were executed while writing this documentation.

These are historical outcomes, not an assertion that the current worktree has
just passed all tests. The older `docs/POC-release-checklist.md` and
`docs/manager-demo/test-evidence.md` report a prior 25/25 suite; that count is
historical and superseded by later task evidence. Do not mix the counts.

## 6. Known test gaps / verification boundaries

- Unit tests use mocks and cannot prove that every installed Outlook profile,
  COM version, add-in, or mailbox behaves identically.
- No test result proves production Inbox completeness or classification
  accuracy for all business email templates.
- The documentation task did not run a real Inbox scan, tests, or
  production-state comparisons.
- The General review timestamp is offset-aware but stored with a local offset
  rather than normalized to UTC; tests may validate formatting/round-trip,
  not compliance with a strict UTC-storage policy.
- Test coverage of configured features does not establish operational
  availability, central retention, or enterprise identity authentication.

## 7. Static inspection notes

The tests themselves define 35 files. The source contains synthetic fixtures
for MuleSoft alert 400/500, all-success/with-failures counts, and a distinct
checkpoint-results fixture. The checkpoint sample's `OPTIONAL-CACHE` result is
not an Outlook failure email and must not be used as evidence of mailbox
classification.
