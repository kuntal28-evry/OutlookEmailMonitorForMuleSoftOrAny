# Project File Inventory

## 1. Inventory method and counts

The inventory was prepared by listing files and parsing PowerShell abstract
syntax trees for function definitions; no files were executed to generate the
counts. The inspected repository contains:

- **25 PowerShell source modules/files under `src/`**
- **255 function definitions under `src/`**
- **11 PowerShell scripts under `scripts/`**
- **28 function definitions under `scripts/`**
- **35 `tests/test*.ps1` scripts**
- **10 JSON configuration files**
- **2 synthetic JSON fixture/data files**
- **6 existing Markdown documents under `docs/`**

“Actively used” below means that a current entry point or direct workflow
references the file. “Legacy/isolated” means it is present and may have tests
or compatibility value, but it is not part of the normal general monitoring
path. It does not mean the file should be deleted.

## 2. Source modules

The `Functions` column lists definitions discovered in each file. Related
tests are representative test scripts, not an exhaustive dependency graph.

| Relative path | Purpose and functions | Dependencies / use status | Related tests |
|---|---|---|---|
| `src/main.ps1` | Orchestration: `New-MonitoringCycleSummary`, `Get-SafeErrorDiagnostic`, `Write-MonitoringRuntimeWarning`, `Export-MonitoringIncidentReport`, `Invoke-MonitoringCycle`, `Test-OutlookConnection`, `Write-MonitoringCycleSummary`, `Start-ContinuousMonitoring`, `Start-OutlookEmailMonitor`. | **Active entry point.** Dot-sources connector, email reader, engine, actions, logging, runtime, and report modules. | `testEndToEnd`, `testBulkMonitoring`, `testContinuousMonitoring`, `testDeploymentReadiness`. |
| `src/outlook/outlookConnector.ps1` | Classic Outlook connection: `Connect-Outlook`. | **Active.** Uses Outlook COM/MAPI and default Inbox. | `testEndToEnd`, `testContinuousMonitoring`, dashboard startup tests. |
| `src/email/emailReader.ps1` | Inbox batches, metadata, body access and extraction: `New-OutlookEmailBatchContext`, `Get-OutlookEmailBatch`, `Get-GeneralEmailErrorCategory`, `Get-GeneralEmailExtractedFields`, `Get-OutlookEmailBody`, `Get-OutlookEmails`, `ConvertTo-OutlookReceivedTimeOffset`, `Get-OutlookRecentMuleSoftEmails`. | **Active.** Used by general monitor and MuleSoft recent scanner. | `testEmailReader`, `testBulkMonitoring`, `testCustomerSyncErrorClassification`, `testMuleSoftFailureReader`. |
| `src/email/emailParser.ps1` | Empty file; no function definitions in inspected tree. | **No active implementation identified.** | No dedicated parser test; extraction tests target `emailReader.ps1`/MuleSoft evaluator. |
| `src/email/muleSoftEmailEvaluator.ps1` | Separate evaluator: `Get-MuleSoftEmailProperty`, `Get-MuleSoftEmailConfiguration`, `Find-MuleSoftEmailType`, `Get-MuleSoftSubjectApplication`, `ConvertTo-MuleSoftNormalizedBody`, `Get-MuleSoftExtractedFields`, `New-MuleSoftEmailEvaluation`, `Test-MuleSoftNonNegativeInteger`, `Invoke-MuleSoftEmailEvaluation`, `Test-MuleSoftConfiguredValue`. | **Active in MuleSoft workflows.** Uses `config/muleSoftEmailEvaluation.json`. | `testMuleSoftEmailEvaluator`, `testMuleSoftEvaluationReporting`, `testMuleSoftFailureDashboard`. |
| `src/engine/configurationLoader.ps1` | Strict V2 schema validation: `Stop-EmailMonitorConfigurationValidation`, `Assert-EmailMonitorObjectShape`, `Assert-EmailMonitorString`, `Assert-EmailMonitorBoolean`, `Assert-EmailMonitorArray`, `Assert-EmailMonitorIdentifier`, `Assert-EmailMonitorUniqueIdentifier`, `Test-EmailMonitorEmailAddress`, `Read-EmailMonitorConfigurationFile`, `Assert-EmailMonitorSchemaVersion`, `Assert-EmailMonitorMailbox`, `Assert-EmailMonitorSources`, `Assert-EmailMonitorFieldReference`, `Assert-EmailMonitorRegex`, `Assert-EmailMonitorNumericText`, `Assert-EmailMonitorCondition`, `Assert-EmailMonitorRules`, `Import-EmailMonitorConfiguration`, `Get-CurrentEmailMonitorConfiguration`. | **Active V2 path.** Loads `email-sources.json` and `email-rules.json`. | `testEmailConfiguration`, `testConfigurationDrivenMonitoring`, `testRuleEngine`. |
| `src/engine/ruleEngine.ps1` | Source/rule selection and compatibility: `Get-MonitoringConfiguration`, `Get-ApplicableMonitoringSource`, `Get-ApplicableRules`, `Get-GeneralMonitoringConfiguration`. | **V2 functions active; legacy loader retained.** Legacy loader reads `senders.json`/`rules.json`. | `testRuleEngine`, `testConfigurationDrivenMonitoring`, `testEmailConfiguration`. |
| `src/engine/classifier.ps1` | Predicate and outcome logic: `Test-PositiveCondition`, `Get-LegacyEmailClassification`, `Get-EmailRuleFieldValue`, `Test-EmailRuleCondition`, `Get-ConfiguredEmailClassification`, `Get-EmailClassification`. | **Active.** Supports V2 and legacy rule shapes. | `testClassification`, `testClassifier`, `testCustomerSyncErrorClassification`, `testRuleEngine`. |
| `src/engine/deduplication.ps1` | Processed-state and IDs: `Resolve-DeduplicationProjectRoot`, `Get-ProcessedEmailStatePath`, `Get-ProcessedEmailState`, `Get-EmailProcessingIdentifier`, `Get-EmailIdentifierFingerprint`, `Test-ProcessedIdentifierExists`, `Test-IsEmailProcessed`, `Add-ProcessedEmail`. | **Active.** Reads/writes processed-email state. | `testDeduplication`, `testBulkMonitoring`, `testPersistentSingleEmailProcessing`. |
| `src/engine/persistentSingleEmail.ps1` | Selected email and deferred validation: `Connect-PersistentRunningOutlook`, `Get-PersistentExplorerActiveStatus`, `Get-PersistentExplorerSelectionSnapshot`, `Write-PersistentExplorerSelectionDiagnostic`, `Get-PersistentSelectedOutlookMailItem`, `Get-PersistentOutlookItemStoreId`, `Get-PersistentInboxTarget`, `Assert-PersistentEmailFingerprint`, `New-PersistentSelectedEmailAdapter`, `Invoke-PersistentSingleEmailProcessing`. | **Active only in persistent single-email workflow.** Uses reader, fingerprint helpers, main cycle, and runtime lock. | `testPersistentSingleEmailProcessing`, `testSingleEmailValidation`. |
| `src/engine/checkpointEngine.ps1` | Separate checkpoint evaluation: `Get-CheckpointPropertyValue`, `ConvertTo-CheckpointValueList`, `Get-CheckpointDefinitions`, `Test-CheckpointValueMatch`, `New-CheckpointEvaluationResult`, `Invoke-CheckpointEvaluation`. | **Isolated, not loaded by Outlook main path.** Do not describe fixture values as email outcomes. | `testCheckpointEngine`. |
| `src/actions/notification.ps1` | Local alert and status history: `Get-FailureAlertTemplateConfiguration`, `Get-NotificationHistoryPath`, `Get-NotificationHistory`, `Get-ReliableNotificationIdentifier`, `Save-NotificationHistory`, `Find-NotificationRecord`, `Start-FailureNotification`, `Complete-FailureNotification`, `Fail-FailureNotification`, `New-FailureAlert`. | **Active.** Writes local content/history; no outbound send. | `testNotification`, `testNotificationHistory`, `testEndToEnd`. |
| `src/actions/flagEmail.ps1` | Preview/optional flag operations: `Reset-EmailFlagPreviewCache`, `Test-ShouldFlagEmail`, `Get-EmailFlagIdentifier`, `Get-EmailFlagPreview`, `Set-OutlookEmailFlag`, `Invoke-EmailFlagging`. | **Preview active; explicit `-Apply` capability exists.** Main entry point rejects `-ApplyFlagging`. | `testFlagEmail`, `testEndToEnd`. |
| `src/logging/logger.ps1` | Structured monitoring log: `ConvertTo-MonitoringLogTimestamp`, `Write-MonitoringLog`. | **Active.** Writes daily JSONL with sender redaction. | `testLogger`, `testEndToEnd`. |
| `src/runtime/execution.ps1` | Runtime controls: `Get-ExecutionLockPath`, `Get-ExecutionMutexName`, `Test-LockOwnerRunning`, `Acquire-ExecutionLock`, `Release-ExecutionLock`, `Write-OperationalLog`, `Update-ApplicationHeartbeat`. | **Active.** Mutex/lock/heartbeat/operational log. | `testContinuousMonitoring`, `testDeploymentReadiness`, `testDashboard`. |
| `src/reporting/failureEmailTracking.ps1` | Failure register and re-evaluation: `Get-FailureEmailTrackingConfiguration`, `Get-FailureEmailDisplayTimeZone`, `ConvertTo-FailureEmailTimestamp`, `Get-FailureEmailSafeText`, `Get-FailureEmailRegisterHash`, `Get-FailureEmailRegisterIndex`, `Test-FailureEmailRegisterPartition`, `Add-FailureEmailRecord`, `Compare-FailureEmailTrackingRecord`, `Get-FailureEmailTrackingPageRaw`, `Get-FailureEmailReevaluationHistory`, `Get-LatestFailureEmailReevaluations`, `Get-FailureEmailPreviousClassification`, `New-FailureEmailReevaluationFailureRecord`, `Write-FailureEmailReevaluation`, `Get-FailureEmailTrackingPage`, `Export-FailureEmailTrackingCsv`. | **Active.** Date-partitioned JSONL and hashed index. | `testFailureEmailTracking`, `testPersistentSingleEmailProcessing`, `testBulkMonitoring`. |
| `src/reporting/incidentReporting.ps1` | Incident/report/general dashboard: `Resolve-IncidentProjectRoot`, `ConvertTo-IncidentSafeText`, `ConvertTo-IncidentUtcTimestamp`, `Get-IncidentStringArray`, `Get-IncidentReference`, `ConvertTo-IncidentConfidence`, `ConvertTo-IncidentAIInterpretation`, `ConvertTo-IncidentAIFailureAnalysis`, `ConvertTo-IncidentFailurePatternAnalysis`, `Update-IncidentUnavailableInformation`, `New-IncidentReport`, `Get-IncidentReportFiles`, `Read-IncidentReportFile`, `Get-LatestIncidentReport`, `ConvertTo-GeneralFailureHtmlText`, `Get-GeneralFailureHtmlValue`, `Get-GeneralFailureReviewStatePath`, `New-GeneralFailureReviewState`, `Get-GeneralFailureReviewState`, `Write-GeneralFailureReviewState`, `Set-GeneralFailureIncidentReviewed`, `ConvertTo-GeneralFailureDashboardRecord`, `Test-GeneralFailureDashboardMuleSoftSourceEnabled`, `ConvertTo-GeneralFailureDashboardMuleSoftRecord`, `Get-GeneralFailureDashboardRecords`, `Format-GeneralFailureDashboardTimestamp`, `New-GeneralFailureDashboardHtml`, `Write-GeneralFailureHtmlReport`, `Get-IncidentFingerprint`, `Write-IncidentUniqueFile`, `Assert-IncidentReportData`, `Get-IncidentSummaryRow`, `Get-IncidentDailySummary`, `Write-IncidentCsvSnapshot`, `Export-IncidentReport`, `Get-IncidentReport`, `Set-IncidentLifecycleState`, `Write-GeneralFailureDashboardHttpResponse`, `Start-GeneralFailureDashboardServer`. | **Active.** Also dot-sources general scan state module. | `testIncidentReporting`, `testGeneralFailureHtmlReport`, `testGeneralFailureDashboardStartup`, `testBulkMonitoring`. |
| `src/reporting/generalFailureDashboardScan.ps1` | Scan status and refresh: `Get-GeneralFailureDashboardScanStatePath`, `New-GeneralFailureDashboardScanState`, `Get-GeneralFailureDashboardScanState`, `Write-GeneralFailureDashboardScanState`, `Invoke-GeneralFailureDashboardInboxScan`. | **Active.** Calls general monitoring and optional MuleSoft refresh. | `testGeneralFailureDashboardStartup`, `testGeneralFailureHtmlReport`, `testBulkMonitoring`. |
| `src/reporting/muleSoftFailureDashboard.ps1` | Separate state/review/dashboard: `Get-MuleSoftFailureDashboardStatePath`, `Get-MuleSoftFailureDashboardMutexName`, `Enter-MuleSoftFailureDashboardStateLock`, `Exit-MuleSoftFailureDashboardStateLock`, `New-MuleSoftFailureDashboardActionToken`, `Test-MuleSoftDashboardTimestamp`, `Test-MuleSoftDashboardActionToken`, `New-MuleSoftFailureDashboardState`, `Read-MuleSoftFailureDashboardState`, `Write-MuleSoftFailureDashboardState`, `Move-MuleSoftFailureDashboardFileAtomically`, `ConvertTo-MuleSoftDashboardSafeText`, `ConvertTo-MuleSoftDashboardHtmlText`, `Get-MuleSoftFailureDashboardRows`, `New-MuleSoftFailureDashboardHtml`, `Write-MuleSoftFailureDashboardHtml`, `Update-MuleSoftFailureDashboard`, `Get-MuleSoftFailureDashboardView`, `Set-MuleSoftFailureReviewed`, `Get-MuleSoftFailureDashboardListenerPort`, `Write-MuleSoftFailureDashboardHttpResponse`, `Start-MuleSoftFailureDashboardServer`. | **Active separate workflow and General Dashboard projection.** | `testMuleSoftFailureDashboard`, `testMuleSoftFailureReader`, `testGeneralFailureHtmlReport`. |
| `src/reporting/muleSoftEvaluationReporting.ps1` | Isolated evaluator reports: `Get-MuleSoftReportProperty`, `ConvertTo-MuleSoftReportText`, `ConvertTo-MuleSoftReportFields`, `New-MuleSoftEvaluationRecordId`, `ConvertTo-MuleSoftReportRecord`, `Get-MuleSoftReportHistoryIds`, `Add-MuleSoftEvaluationHistoryAtomically`, `ConvertTo-MuleSoftCsvField`, `ConvertTo-MuleSoftHtmlText`, `New-MuleSoftEvaluationCsv`, `New-MuleSoftEvaluationHtml`, `Write-MuleSoftEvaluationReport`. | **Active in isolated MuleSoft validation/report workflow, not general classification.** | `testMuleSoftEvaluationReporting`, `testMuleSoftInboxValidation`. |
| `src/reporting/reporting.ps1` | Daily local reporting: `Resolve-ReportingProjectRoot`, `Read-MonitoringJsonl`, `Get-MatchedArray`, `Convert-ReportingTimestamp`, `Get-DailyMonitoringSummary`, `Get-FailureReport`, `Get-NotificationHistoryReport`, `Export-DailyMonitoringReports`. | **Active when report command is invoked.** Reads local logs/state. | `testReporting`. |
| `src/reporting/dashboard.ps1` | WinForms local operational view: `New-OperationalDashboardMetric`, `ConvertTo-DashboardSafeText`, `ConvertTo-DashboardTimestamp`, `Add-DashboardDataQualityIssue`, `Read-DashboardLogFileSummary`, `Get-CachedDashboardLogFileSummary`, `Get-DashboardMonitoringData`, `Get-DashboardIncidentData`, `Get-DashboardNotificationData`, `Get-DashboardProcessedEmailCount`, `Get-DashboardHeartbeatData`, `Get-OperationalDashboardData`, `Format-OperationalDashboardMetric`, `New-OperationalDashboardCard`, `New-OperationalDashboardGrid`, `Set-OperationalDashboardGridRows`, `Format-FailureEmailTrackingTimestamp`, `Update-OperationalDashboardView`, `Show-OperationalDashboard`. | **Active separate local GUI; not the HTML General Dashboard and has no web listener.** | `testDashboard`. |
| `src/ai/ollamaInterpreter.ps1` | Local AI config and interpretation: `Get-AIConfiguration`, `Invoke-OllamaLocalRequest`, `Get-OllamaModelNames`, `Test-OllamaConnection`, `Test-OllamaModelAvailable`, `ConvertFrom-OllamaInterpretation`, `Get-AIEmailInterpretation`. | **Optional, disabled by default.** Targets configured local Ollama. | `testOllamaAI`, `testFailureAnalysis`. |
| `src/ai/failureAnalysis.ps1` | Optional failure analysis: `Get-FailureAnalysisRootCauseCatalog`, `Get-FailureAnalysisInvestigationCatalog`, `Test-ExplicitRecoveryEvidence`, `ConvertFrom-OllamaFailureAnalysis`, `Get-AIFailureAnalysis`. | **Optional, advisory; not a classifier or remediation action.** | `testFailureAnalysis`. |
| `src/ai/failurePatternAnalysis.ps1` | Optional pattern grouping/advisory: `Get-FailurePatternConfiguration`, `ConvertTo-FailurePatternTimestamp`, `ConvertTo-FailurePatternSafeText`, `Get-FailurePatternJobName`, `Get-FailurePatternNormalizedText`, `Get-FailurePatternSimilarity`, `Get-FailurePatternEvidencePhrases`, `Add-FailurePatternRecordPhrase`, `Get-FailurePatternHistoricalRecords`, `Get-FailurePatternId`, `Get-FailurePatternAnalysis`, `Get-FailurePatternInvestigationCatalog`, `Get-FailurePatternMissingInformationCatalog`, `ConvertFrom-OllamaFailurePatternAdvisory`, `Get-AIFailurePatternAdvisory`. | **Optional, disabled by default.** Uses redacted historical evidence. | `testFailurePatterns`, `testEndToEnd`. |

## 3. Scripts

| Relative path | Purpose / functions | Use status and related tests |
|---|---|---|
| `scripts/openGeneralFailureDashboard.ps1` | General Dashboard dependency loading and server start; no function definitions. | Active UI entry point. `testGeneralFailureDashboardStartup`, `testGeneralFailureHtmlReport`. |
| `scripts/openMuleSoftFailureDashboard.ps1` | Starts MuleSoft dashboard server; no function definitions. | Active separate UI entry point. `testMuleSoftFailureDashboard`. |
| `scripts/openDashboard.ps1` | Resolves project root and invokes WinForms dashboard; no function definitions. | Active local GUI entry point. `testDashboard`. |
| `scripts/processSingleEmailPersistently.ps1` | CLI wrapper around persistent selected-email processing; no function definitions. | Active single-email entry point. `testPersistentSingleEmailProcessing`. |
| `scripts/runSingleEmailValidation.ps1` | Preview/isolated runner: `Get-SingleEmailIdentifierFingerprint`, `Get-SingleEmailItemMetadata`, `Get-SingleEmailReceivedTimeDetails`, `Get-SingleEmailCandidatePreview`, `Format-SingleEmailCandidatePreview`, `Find-SingleEmailByIdentifierFingerprint`, `New-SingleItemInboxAdapter`, `Assert-SingleEmailScratchRoot`, `Initialize-SingleEmailScratchProject`, `Invoke-SingleEmailValidationCore`, `Get-SingleEmailProductionSnapshot`, `Enter-SingleEmailValidationExclusivity`, `Compare-SingleEmailProductionSnapshots`, `Invoke-SingleEmailValidationRunner`. | Active for isolated preview/validation; test uses mocks/scratch. `testSingleEmailValidation`, `testPersistentSingleEmailProcessing`. |
| `scripts/discoverMuleSoftEmails.ps1` | `Get-MuleSoftRecentCandidatePreview`, metadata-only candidate discovery. | Active diagnostic; not classification. `testMuleSoftFailureReader`, `testMuleSoftInboxValidation`. |
| `scripts/validateMuleSoftInbox.ps1` | Isolated evaluation: `Get-MuleSoftIdentifierFingerprint`, `Get-MuleSoftInboxContext`, `Get-MuleSoftItemIdentity`, `Assert-MuleSoftTestEmailSubject`, `Get-MuleSoftSubjectMetadata`, `Get-MuleSoftCandidatePreview`, `Find-MuleSoftEmailByFingerprint`, `Get-MuleSoftProductionSnapshot`, `Compare-MuleSoftProductionSnapshots`, `Assert-MuleSoftScratchRoot`, `Remove-MuleSoftValidationScratch`, `Enter-MuleSoftValidationExclusivity`, `Invoke-MuleSoftIsolatedEmailEvaluation`. | Active only when explicitly invoked; TEST-only and scratch guards. `testMuleSoftInboxValidation`. |
| `scripts/previewScheduledTask.ps1` | Prints a Task Scheduler proposal; no function definitions. | Preview only; does not register a task. `testDeploymentReadiness`. |
| `scripts/readEmails.ps1` | Empty script in the inspected tree; no function definitions. | No active behavior identified. |
| `scripts/connectOUtlook.ps1` | Empty legacy-named script in inspected tree; no functions. | No active behavior identified. |
| `scripts/classfyEmail.ps1` | Empty legacy/misspelled script in inspected tree; no functions. | No active behavior identified. |

## 4. Configuration and template files

No sender email addresses are reproduced here.

| Relative path | Purpose / active status | Consumer, dependency, and related tests |
|---|---|---|
| `config/email-sources.json` | Active V2 source IDs, enablement, sender matching and folder descriptions. | `configurationLoader.ps1` / `ruleEngine.ps1`; `testEmailConfiguration`, `testConfigurationDrivenMonitoring`, `testRuleEngine`. |
| `config/email-rules.json` | Active V2 fields, email types, condition trees, outcomes, priorities and classification groups. | `configurationLoader.ps1` / `classifier.ps1`; `testEmailConfiguration`, `testConfigurationDrivenMonitoring`, classification tests. |
| `config/muleSoftEmailEvaluation.json` | Active separate MuleSoft alert/success types, labels and configured evaluation rules. | MuleSoft evaluator/reader/dashboard; `testMuleSoftEmailEvaluator`, `testMuleSoftFailureReader`, `testMuleSoftFailureDashboard`. |
| `config/failureEmailTracking.json` | Failure register privacy/display-timezone settings. | `failureEmailTracking.ps1` and General Dashboard; `testFailureEmailTracking`, `testGeneralFailureHtmlReport`. |
| `config/templates.json` | Local failure-alert content templates; not outbound mail configuration. | `actions/notification.ps1`; `testNotification`, `testNotificationHistory`, `testEndToEnd`. |
| `config/ai.json` | Optional local AI settings; disabled by default. | `ai/ollamaInterpreter.ps1` and main orchestration; `testOllamaAI`, `testFailureAnalysis`. |
| `config/failurePatterns.json` | Optional pattern analysis; disabled by default. | `ai/failurePatternAnalysis.ps1`; `testFailurePatterns`, `testEndToEnd`. |
| `config/checkpoints.json` | Separate checkpoint-engine configuration, not email-source configuration. | `engine/checkpointEngine.ps1`; `testCheckpointEngine`. |
| `config/senders.json` | Legacy sender configuration read by legacy loader. | `Get-MonitoringConfiguration`; `testErrorHandling`, legacy compatibility tests. |
| `config/rules.json` | Legacy rule configuration read by legacy loader. | `Get-MonitoringConfiguration` / legacy classifier; `testErrorHandling`, classifier/rule-engine tests. |
| `templates/failureAlert.txt` | Retained text template file; current local notification flow loads its active template through `config/templates.json`. | No direct consumer was identified in the active flow; usage outside inspected references is unverified. |

## 5. Tests and fixtures

| Relative path | Coverage focus |
|---|---|
| `tests/testBacklogProcessing.ps1` | Backlog/snapshot and batch processing. |
| `tests/testBulkMonitoring.ps1` | Large-scale synthetic batches, duplicate scans, review persistence, body errors, scan status. |
| `tests/testCheckpointEngine.ps1` | Separate checkpoint evaluation. |
| `tests/testClassification.ps1` | Classification outcomes. |
| `tests/testClassifier.ps1` | Configured/legacy classifier conditions and precedence. |
| `tests/testConfigurationDrivenMonitoring.ps1` | Source matching, body gates, errors, dedup and configured rules. |
| `tests/testContinuousMonitoring.ps1` | Continuous loop/reconnect behavior. |
| `tests/testCustomerSyncErrorClassification.ps1` | HTTP/application code and CustomerSync outcome boundaries. |
| `tests/testDashboard.ps1` | WinForms local dashboard data, privacy, missing/stale states. |
| `tests/testDeduplication.ps1` | Canonical IDs, state, duplicates. |
| `tests/testDeploymentReadiness.ps1` | Operational guards and deployment-readiness conditions. |
| `tests/testEmailConfiguration.ps1` | V2 schema validation and snapshot replacement. |
| `tests/testEmailReader.ps1` | Batching, metadata, body access and extraction. |
| `tests/testEndToEnd.ps1` | Synthetic full monitoring cycle and privacy/non-mutation assertions. |
| `tests/testErrorHandling.ps1` | Missing/corrupt config and state handling. |
| `tests/testFailureAnalysis.ps1` | Advisory output validation and model outage behavior. |
| `tests/testFailureEmailTracking.ps1` | Failure JSONL, indexes, query/pagination, timestamps, privacy, duplicates. |
| `tests/testFailurePatterns.ps1` | Optional pattern configuration and analysis. |
| `tests/testFlagEmail.ps1` | Preview/explicit flag behavior. |
| `tests/testGeneralFailureDashboardStartup.ps1` | Startup scanner and launcher behavior. |
| `tests/testGeneralFailureHtmlReport.ps1` | HTML contents, rolling window, scan/review actions and persistence. |
| `tests/testIncidentReporting.ps1` | Incident creation, lifecycle, report serialization. |
| `tests/testLogger.ps1` | Monitoring JSONL and redaction. |
| `tests/testMuleSoftEmailEvaluator.ps1` | Synthetic alert/count evaluation and extraction. |
| `tests/testMuleSoftEvaluationReporting.ps1` | MuleSoft evaluator history and report generation. |
| `tests/testMuleSoftFailureDashboard.ps1` | MuleSoft dashboard state, seven-day rows, review and actions. |
| `tests/testMuleSoftFailureReader.ps1` | Metadata-only recent candidate reader and test guard. |
| `tests/testMuleSoftInboxValidation.ps1` | Isolated selected-email body read and scratch protections. |
| `tests/testNotification.ps1` | Local alert template behavior. |
| `tests/testNotificationHistory.ps1` | Local notification history transitions/dedup. |
| `tests/testOllamaAI.ps1` | Optional local Ollama request and output handling. |
| `tests/testPersistentSingleEmailProcessing.ps1` | Exact target, deferred body access, fingerprint and re-evaluation. |
| `tests/testReporting.ps1` | Daily report generation. |
| `tests/testRuleEngine.ps1` | Configuration selection and rule applicability. |
| `tests/testSingleEmailValidation.ps1` | Synthetic single-email preview/validation and scratch safety. |
| `tests/fixtures/muleSoftEmails.json` | Synthetic MuleSoft alert and count scenarios; not live mailbox data. |
| `tests/data/checkpointResults.json` | Synthetic checkpoint results; not email messages. |

## 6. Existing documentation

Six Markdown files under `docs/` were inspected and preserved:

| Relative path | Purpose / relationship |
|---|---|
| `README.md` | Root overview, commands, privacy notes, test loop, and operational caveats. |
| `docs/POC-demonstration-guide.md` | Existing POC demonstration guidance. |
| `docs/POC-release-checklist.md` | Existing release/demo checklist and historical audit notes. |
| `docs/manager-demo/architecture.md` | Earlier manager-demo architecture description. |
| `docs/manager-demo/demonstration-script.md` | Earlier manager-demo script. |
| `docs/manager-demo/project-overview.md` | Earlier manager-demo project scope and capabilities. |
| `docs/manager-demo/test-evidence.md` | Earlier test-evidence narrative. |

These are documentation inputs rather than runtime dependencies; no
documentation tests were identified. Older docs refer to a historical 25/25
test audit and, in places, describe older architecture. Use current source
references and label historical evidence.

## 7. Legacy, isolated, duplicate, and unverified areas

- **Legacy configuration path:** `senders.json`/`rules.json`,
  `Get-MonitoringConfiguration`, and `Get-LegacyEmailClassification` remain
  for compatibility. The main entry point loads V2 source/rule files.
- **Empty parser:** `src/email/emailParser.ps1` is empty, while extraction is
  implemented in two separate source-specific readers.
- **Checkpoint engine:** independent from Outlook email monitoring. The
  `OPTIONAL-CACHE` sample is not a failure email.
- **Separate MuleSoft path:** dedicated evaluator, reader, report history,
  failure dashboard state, and review action; General Dashboard projects its
  persisted failures.
- **Separate general reporting/dashboard paths:** General Failure HTML
  dashboard, WinForms operational dashboard, daily reports, and incident
  snapshots serve different purposes.
- **Optional AI/pattern functions:** code exists but configuration defaults
  them off; their presence does not mean enabled use.
- **Flagging helper:** has a mutating explicit `-Apply` path, but integrated
  `src/main.ps1` rejects `-ApplyFlagging`.
- **Empty script artifacts:** `scripts/classfyEmail.ps1` and
  `scripts/connectOUtlook.ps1` and `scripts/readEmails.ps1` were empty in the
  inspected tree; no active invocation was found. Whether an operator uses
  them manually is unverified.
- **No dead-code conclusion:** this inventory is static. A file not referenced
  by the main path may still be called manually or by a workflow not observed.

## 8. Inventory validation

Function names/counts were derived by parsing source and script files; source
file/function count is 25/255. All paths in this inventory are relative to the
repository root. No application or data file was modified during this
documentation work.
